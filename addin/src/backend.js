/* global Word, Office, JSZip */
// The bridge between the panel and Word. The panel only talks to this object.

import * as W from "./word.js";
import { buildExportDocx } from "./docx.js";
import { span } from "./perf.js";

const SETTINGS_ACTIVE = "wta.activeId";
const SETTINGS_MODE = "wta.mode";

function setting(key, value) {
  const s = Office.context.document.settings;
  if (value === undefined) return s.get(key);
  s.set(key, value);
  return value;
}

// Word for Mac sometimes never calls back from saveAsync, so never wait on it for long.
function saveSettings() {
  return new Promise((resolve) => {
    const t = setTimeout(resolve, 1500);
    try {
      Office.context.document.settings.saveAsync(() => {
        clearTimeout(t);
        resolve();
      });
    } catch (e) {
      clearTimeout(t);
      resolve();
    }
  });
}

function getFile(type) {
  return new Promise((resolve, reject) => {
    Office.context.document.getFileAsync(type, { sliceSize: 4194304 }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) return reject(res.error);
      const file = res.value;
      const parts = [];
      let got = 0;
      const next = (i) =>
        file.getSliceAsync(i, (r) => {
          if (r.status !== Office.AsyncResultStatus.Succeeded) {
            file.closeAsync();
            return reject(r.error);
          }
          parts[i] = new Uint8Array(r.value.data);
          got++;
          if (got === file.sliceCount) {
            file.closeAsync();
            const total = parts.reduce((n, p) => n + p.length, 0);
            const out = new Uint8Array(total);
            let o = 0;
            for (const p of parts) {
              out.set(p, o);
              o += p.length;
            }
            resolve(out);
          } else next(i + 1);
        });
      next(0);
    });
  });
}

export function toBase64(bytes) {
  let s = "";
  for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  return btoa(s);
}

export function createWordBackend() {
  const canHide = Office.context.requirements.isSetSupported("WordApiDesktop", "1.2");
  const canOpenNew = Office.context.requirements.isSetSupported("WordApi", "1.3");
  const isMac = Office.context.platform === Office.PlatformType.Mac;
  const view = {
    mode: canHide ? setting(SETTINGS_MODE) || "single" : "all",
    activeId: setting(SETTINGS_ACTIVE) || null,
  };
  let tabs = [];

  async function persist() {
    setting(SETTINGS_ACTIVE, view.activeId);
    setting(SETTINGS_MODE, view.mode);
    // Reopen this panel automatically next time the document opens.
    setting("Office.AutoShowTaskpaneWithDocument", true);
    await saveSettings();
  }

  // Re-reads the document, repairs it, and shows the right tab(s).
  // `only` limits the show/hide work to a few tabs (fast tab switching).
  async function sync(context, opts, only) {
    const s = await span("ensureStructure", () => W.ensureStructure(context, opts));
    const before = tabs.map((t) => t.id).join();
    if (!s.tabs.some((t) => t.id === view.activeId)) view.activeId = s.tabs[0].id;
    const sameTabs = before === s.tabs.map((t) => t.id).join();
    await span("applyView", () => W.applyView(context, s, view, canHide, sameTabs ? only : null));
    tabs = s.tabs.map((t) => ({ id: t.id, name: t.name }));
    return s;
  }

  const snapshot = () => ({ tabs: tabs.slice(), activeId: view.activeId, mode: view.mode, canHide });

  return {
    canHide,
    _getFile: getFile,
    load: () =>
      span("load", async () => {
        await span("word", () => Word.run((c) => sync(c)));
        await span("persist", persist);
        return snapshot();
      }),
    select: (id) =>
      span("select", async () => {
        const prev = view.activeId;
        view.activeId = id;
        await span("word", () =>
          Word.run(async (c) => {
            const s = await sync(c, undefined, view.mode === "single" ? [prev, id] : null);
            await span("goToTab", () => W.goToTab(c, s, id));
          })
        );
        await span("persist", persist);
        return snapshot();
      }),
    add: (name) =>
      span("add", async () => {
        await span("word", () =>
          Word.run(async (c) => {
            await span("ensureStructure", () => W.ensureStructure(c));
            view.activeId = await span("addTab", () => W.addTab(c, name));
            const s = await span("sync", () => sync(c));
            await span("goToTab", () => W.goToTab(c, s, view.activeId));
          })
        );
        await span("persist", persist);
        return snapshot();
      }),
    async focus(id) {
      await Word.run(async (c) => {
        const s = await W.readTabs(c);
        await W.goToTab(c, s, id);
      });
      return null;
    },
    async rename(id, name) {
      await Word.run(async (c) => {
        await W.renameTab(c, id, name);
        const s = await sync(c);
        // Rebuilding the title page can move Word's cursor into hidden text.
        if (view.mode === "single") await W.goToTab(c, s, view.activeId);
      });
      return snapshot();
    },
    async duplicate(id, name) {
      await Word.run(async (c) => {
        await W.ensureStructure(c);
        const nid = await W.duplicateTab(c, id, name);
        if (nid) view.activeId = nid;
        const s = await sync(c);
        await W.goToTab(c, s, view.activeId);
      });
      await persist();
      return snapshot();
    },
    async remove(id) {
      await Word.run(async (c) => {
        const idx = tabs.findIndex((t) => t.id === id);
        await W.deleteTab(c, id);
        if (view.activeId === id) {
          const rest = tabs.filter((t) => t.id !== id);
          view.activeId = (rest[Math.min(idx, rest.length - 1)] || rest[0]).id;
        }
        const s = await sync(c);
        await W.goToTab(c, s, view.activeId);
      });
      await persist();
      return snapshot();
    },
    async move(id, toIndex) {
      await Word.run(async (c) => {
        await W.moveTab(c, id, toIndex);
        const s = await sync(c);
        await W.goToTab(c, s, view.activeId);
      });
      return snapshot();
    },
    async setMode(mode) {
      if (!canHide) return snapshot();
      view.mode = mode;
      await Word.run(async (c) => {
        const s = await sync(c);
        await W.goToTab(c, s, view.activeId);
      });
      await persist();
      return snapshot();
    },
    /** Panel closed: show the whole document, so that is what Word saves. Not remembered as a setting. */
    async revealAll() {
      if (!canHide) return null;
      await Word.run(async (c) => {
        const s = await W.ensureStructure(c);
        await W.applyView(c, s, { mode: "all" }, canHide);
      });
      return null;
    },
    /** Light check after the user edits/moves around; returns a snapshot or null if nothing changed. */
    async poll() {
      let changed = false;
      await Word.run(async (c) => {
        const s = await W.readTabs(c);
        const now = s.tabs.map((t) => t.id + "\u0000" + t.name).join("\u0001");
        const before = tabs.map((t) => t.id + "\u0000" + t.name).join("\u0001");
        if (now !== before || s.tabs.some((t) => t.dup) || s.tabs.length === 0) {
          await sync(c);
          changed = true;
        }
        const at = await W.tabAtSelection(c);
        if (view.mode === "all" || !canHide) {
          if (at && at !== view.activeId && tabs.some((t) => t.id === at)) {
            view.activeId = at;
            changed = true;
          }
        } else if (at !== view.activeId) {
          // Never let typing land in a hidden tab (or outside every tab): bring the cursor back.
          const s = await W.readTabs(c);
          await W.goToTab(c, s, view.activeId);
        }
      });
      return changed ? snapshot() : null;
    },
    /**
     * Exports one tab (by id) or "all".
     * Returns { how: "download" | "window", bytes?, filename }.
     */
    async exportAs(which, format) {
      const name = which === "all" ? null : (tabs.find((t) => t.id === which) || {}).name;
      const base = await documentBaseName();
      const filename = cleanFileName(name ? `${base} - ${name}` : base) + (format === "pdf" ? ".pdf" : ".docx");

      // On a Mac, add-ins can't save files to disk, so the export opens as a
      // new Word document instead; save it from there (as .docx or PDF).
      if (isMac && canOpenNew) {
        const full = await getFile(Office.FileType.Compressed);
        const bytes = await buildExportDocx(full, which, JSZip);
        await Word.run(async (c) => {
          c.application.createDocument(toBase64(bytes)).open();
          await c.sync();
        });
        return { how: "window", filename, format };
      }

      if (format === "docx") {
        const full = await getFile(Office.FileType.Compressed);
        return { how: "download", bytes: await buildExportDocx(full, which, JSZip), filename };
      }

      // PDF: show exactly what should be printed, let Word make the PDF, then put the view back.
      const saved = { ...view };
      try {
        await Word.run(async (c) => {
          const s = await W.ensureStructure(c);
          await W.applyView(c, s, which === "all" ? { mode: "all" } : { mode: "single", activeId: which }, canHide);
        });
        const bytes = await getFile(Office.FileType.Pdf);
        return { how: "download", bytes, filename };
      } finally {
        Object.assign(view, saved);
        await Word.run((c) => sync(c));
      }
    },
    onSelectionChanged(cb) {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, cb);
    },
  };
}

async function documentBaseName() {
  try {
    const url = Office.context.document.url || "";
    const last = decodeURIComponent(url.split(/[\\/]/).pop() || "");
    const n = last.replace(/\.(docx|docm|doc|dotx)$/i, "");
    if (n) return n;
  } catch (e) {
    /* ignore */
  }
  return "Document";
}

function cleanFileName(s) {
  return s.replace(/[\\/:*?"<>|]+/g, " ").replace(/\s+/g, " ").trim().slice(0, 120) || "Document";
}

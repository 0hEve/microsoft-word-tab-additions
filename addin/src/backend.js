/* global Word, Office */
// The bridge between the panel and Word. The panel only talks to this object.

import * as W from "./word.js";
import { buildExportDocx } from "./docx.js";
import { span } from "./perf.js";

const SETTINGS_ACTIVE = "wta.activeId";
const SETTINGS_MODE = "wta.mode";
const SETTINGS_TABS = "wta.tabs";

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

// JSZip is only needed for exports, so it is loaded the first time one runs.
let jszip = null;
export function loadJSZip() {
  if (globalThis.JSZip) return Promise.resolve(globalThis.JSZip);
  jszip ||= new Promise((resolve, reject) => {
    const el = document.createElement("script");
    el.src = "vendor/jszip.min.js";
    el.onload = () => resolve(globalThis.JSZip);
    el.onerror = () => {
      jszip = null;
      reject(new Error("Could not load the export helper."));
    };
    document.head.appendChild(el);
  });
  return jszip;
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
    // The tab list, so the panel can show it right away next time (see cached()).
    setting(SETTINGS_TABS, tabs);
    // Reopen this panel automatically next time the document opens.
    setting("Office.AutoShowTaskpaneWithDocument", true);
    await saveSettings();
  }

  /**
   * Re-reads the document, repairs it, and shows the right tab(s).
   *  - only:   the tabs whose show/hide state may have changed (fast path). Used only
   *            when the document has exactly the tabs in `expect` (default: the tabs
   *            we knew before); otherwise every tab is checked.
   *  - hidden: read the current show/hide state first and leave alone what is right.
   *  - goTo:   also put the cursor in the active tab (same round trip).
   *  - onRead: called with the tab list as soon as it is known, before the show/hide work.
   */
  async function sync(context, { renames, hidden = false, only = null, expect = null, goTo = false, onRead } = {}) {
    // Reading hidden text needs the same Word version as hiding it.
    const s = await span("ensureStructure", () => W.ensureStructure(context, { renames, hidden: hidden && canHide }));
    const ids = s.tabs.map((t) => t.id);
    const expected = (expect || tabs.map((t) => t.id)).join();
    const hadMany = tabs.length > 1;
    let limit = only && ids.join() === expected ? [...only, ...s.touched] : null;
    if (!ids.includes(view.activeId)) {
      view.activeId = ids[0];
      limit = null;
    }
    // In "all" mode title pages show only when there are several tabs.
    if (view.mode === "all" && hadMany !== ids.length > 1) limit = null;
    tabs = s.tabs.map((t) => ({ id: t.id, name: t.name }));
    onRead?.(snapshot());
    await span("applyView", () => W.applyView(context, s, view, canHide, limit, { goTo: goTo ? view.activeId : null }));
    return s;
  }

  const snapshot = () => ({ tabs: tabs.slice(), activeId: view.activeId, mode: view.mode, canHide });
  const ids = () => tabs.map((t) => t.id);
  // Show/hide work for switching from one tab to another.
  const switching = (prev, next) => (view.mode === "single" ? [prev, next] : []);

  return {
    canHide,
    newId: W.newId,
    _getFile: getFile,
    /** The tab list saved with the document last time, to draw before Word answers. */
    cached() {
      const saved = setting(SETTINGS_TABS);
      if (!Array.isArray(saved) || !saved.length) return null;
      const list = saved.filter((t) => t && typeof t.id === "string").map((t) => ({ id: t.id, name: String(t.name || "Untitled tab") }));
      if (!list.length) return null;
      const activeId = list.some((t) => t.id === view.activeId) ? view.activeId : list[0].id;
      return { tabs: list, activeId, mode: view.mode, canHide };
    },
    load: ({ onRead } = {}) =>
      span("load", async () => {
        await span("word", () => Word.run((c) => sync(c, { hidden: true, onRead })));
        await span("persist", persist);
        return snapshot();
      }),
    select: (id) =>
      span("select", async () => {
        const prev = view.activeId;
        view.activeId = id;
        await span("word", () => Word.run((c) => sync(c, { only: switching(prev, id), goTo: true })));
        await span("persist", persist);
        return snapshot();
      }),
    add: (name, id = W.newId()) =>
      span("add", async () => {
        await span("word", () =>
          Word.run(async (c) => {
            let s = await span("readTabs", () => W.readTabs(c));
            if (!s.tabs.length) s = await span("ensureStructure", () => W.ensureStructure(c));
            const prev = view.activeId;
            await span("addTab", () => W.addTab(c, s, name, id));
            view.activeId = id;
            const expect = [...s.tabs.map((t) => t.id), id];
            await span("sync", () => sync(c, { only: switching(prev, id).concat(id), expect, goTo: true }));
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
      // Rebuilding the title page can move Word's cursor into hidden text, hence goTo.
      await Word.run((c) => sync(c, { renames: { [id]: name }, only: [id], goTo: view.mode === "single" }));
      await persist();
      return snapshot();
    },
    async duplicate(id, name, copyId = W.newId()) {
      await Word.run(async (c) => {
        await W.ensureStructure(c);
        const prev = view.activeId;
        const nid = await W.duplicateTab(c, id, name, copyId);
        if (!nid) return sync(c, { goTo: true });
        view.activeId = nid;
        const expect = ids().flatMap((x) => (x === id ? [x, nid] : [x]));
        await sync(c, { only: switching(prev, nid).concat(nid), expect, goTo: true });
      });
      await persist();
      return snapshot();
    },
    async remove(id) {
      await Word.run(async (c) => {
        const idx = tabs.findIndex((t) => t.id === id);
        await W.deleteTab(c, id);
        const rest = ids().filter((x) => x !== id);
        if (view.activeId === id) view.activeId = rest[Math.min(idx, rest.length - 1)] || rest[0];
        await sync(c, { only: [view.activeId], expect: rest, goTo: true });
      });
      await persist();
      return snapshot();
    },
    async move(id, toIndex) {
      await Word.run(async (c) => {
        await W.moveTab(c, id, toIndex);
        const expect = ids().filter((x) => x !== id);
        expect.splice(toIndex, 0, id);
        // The moved tab keeps its look; only rebuilt title pages need hiding.
        await sync(c, { only: [], expect, goTo: true });
      });
      await persist();
      return snapshot();
    },
    async setMode(mode) {
      if (!canHide) return snapshot();
      view.mode = mode;
      await Word.run((c) => sync(c, { hidden: true, goTo: true }));
      await persist();
      return snapshot();
    },
    /** Panel closed: show the whole document, so that is what Word saves. Not remembered as a setting. */
    async revealAll() {
      if (!canHide) return null;
      await Word.run(async (c) => {
        const s = await W.ensureStructure(c, { hidden: true });
        await W.applyView(c, s, { mode: "all" }, canHide);
      });
      return null;
    },
    /** Light check after the user edits/moves around; returns a snapshot or null if nothing changed. */
    async poll() {
      let changed = false;
      await Word.run(async (c) => {
        let s = await W.readTabs(c);
        const now = s.tabs.map((t) => t.id + "\u0000" + t.name).join("\u0001");
        const before = tabs.map((t) => t.id + "\u0000" + t.name).join("\u0001");
        if (now !== before || s.tabs.some((t) => t.dup) || s.tabs.length === 0) {
          s = await sync(c, { hidden: true });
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
          await W.goToTab(c, s, view.activeId);
        }
      });
      if (changed) await persist();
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
        const bytes = await buildExportDocx(full, which, await loadJSZip());
        await Word.run(async (c) => {
          c.application.createDocument(toBase64(bytes)).open();
          await c.sync();
        });
        return { how: "window", filename, format };
      }

      if (format === "docx") {
        const full = await getFile(Office.FileType.Compressed);
        return { how: "download", bytes: await buildExportDocx(full, which, await loadJSZip()), filename };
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
        await Word.run((c) => sync(c, { hidden: true }));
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

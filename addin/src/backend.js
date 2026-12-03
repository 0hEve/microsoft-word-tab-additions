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
  // Showing one tab keeps the other tabs in custom XML parts (WordApi 1.4).
  const canHide = Office.context.requirements.isSetSupported("WordApi", "1.4");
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

  // Re-reads the document, repairs it, and puts the right tab(s) on the page.
  // `onRead` gets the tab list as soon as it is known, before the page is changed.
  async function sync(context, { onRead } = {}) {
    const m = await span("ensureModel", () => W.ensureModel(context, { useParts: canHide, activeId: view.activeId }));
    if (!m.order.some((t) => t.id === view.activeId)) view.activeId = m.order[0].id;
    tabs = m.order.map((t) => ({ id: t.id, name: t.name }));
    onRead?.(snapshot());
    await span("applyView", () => W.applyView(context, m, view));
    return m;
  }

  const model = (c) => W.ensureModel(c, { useParts: canHide, activeId: view.activeId });

  // Tab operations move content between the page and stored copies, so they must
  // never overlap (e.g. a startup load and a click): run them one at a time.
  let chain = Promise.resolve();
  let busy = 0;
  const exclusive = (fn) => {
    const r = chain.then(async () => {
      busy++;
      try {
        return await fn();
      } finally {
        busy--;
      }
    });
    chain = r.catch(() => {});
    return r;
  };

  const snapshot = () => ({ tabs: tabs.slice(), activeId: view.activeId, mode: view.mode, canHide });

  const api = {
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
        await span("word", () => Word.run((c) => sync(c, { onRead })));
        await span("persist", persist);
        return snapshot();
      }),
    select: (id) =>
      span("select", async () => {
        view.activeId = id;
        await span("word", () =>
          Word.run(async (c) => {
            await sync(c);
            await span("goToTab", () => W.goToTab(c, id));
          })
        );
        await span("persist", persist);
        return snapshot();
      }),
    add: (name, id = W.newId()) =>
      span("add", async () => {
        await span("word", () =>
          Word.run(async (c) => {
            const m = await span("ensureModel", () => model(c));
            view.activeId = await span("addTab", () => W.addTab(c, m, name, id));
            await span("sync", () => sync(c));
            await span("goToTab", () => W.goToTab(c, view.activeId));
          })
        );
        await span("persist", persist);
        return snapshot();
      }),
    async focus(id) {
      await Word.run((c) => W.goToTab(c, id));
      return null;
    },
    async rename(id, name) {
      await Word.run(async (c) => {
        await W.renameTab(c, await model(c), id, name);
        await sync(c);
      });
      await persist();
      return snapshot();
    },
    async duplicate(id, name, copyId = W.newId()) {
      await Word.run(async (c) => {
        const nid = await W.duplicateTab(c, await model(c), id, name, copyId);
        if (nid) view.activeId = nid;
        await sync(c);
        await W.goToTab(c, view.activeId);
      });
      await persist();
      return snapshot();
    },
    async remove(id) {
      await Word.run(async (c) => {
        const m = await model(c);
        const idx = m.order.findIndex((t) => t.id === id);
        if (view.activeId === id) {
          const rest = m.order.filter((t) => t.id !== id);
          view.activeId = (rest[Math.min(idx, rest.length - 1)] || rest[0]).id;
          // Put the next tab on the page first, so the page never goes empty.
          await W.applyView(c, m, view);
        }
        await W.deleteTab(c, m, id);
        await sync(c);
        await W.goToTab(c, view.activeId);
      });
      await persist();
      return snapshot();
    },
    async move(id, toIndex) {
      await Word.run(async (c) => {
        await W.moveTab(c, await model(c), id, toIndex);
        await sync(c);
        await W.goToTab(c, view.activeId);
      });
      await persist();
      return snapshot();
    },
    async setMode(mode) {
      if (!canHide) return snapshot();
      view.mode = mode;
      await Word.run(async (c) => {
        await sync(c);
        await W.goToTab(c, view.activeId);
      });
      await persist();
      return snapshot();
    },
    /** Panel closed: put every tab on the page, so that is what Word saves. Not remembered as a setting. */
    async revealAll() {
      if (!canHide) return null;
      await Word.run(async (c) => W.applyView(c, await model(c), { mode: "all" }));
      return null;
    },
    /**
     * Showing one tab: runs right after every selection change, so a click
     * outside the tab (e.g. on the empty line Word keeps below it) puts the
     * cursor back into it.
     */
    async keepSelection() {
      // Skipped while a tab operation runs (it puts the cursor where it belongs itself).
      if (view.mode === "all" || !canHide || !view.activeId || busy) return null;
      try {
        await Word.run((c) => W.keepSelectionInTab(c, view.activeId));
      } catch (e) {
        /* best effort; the next selection change tries again */
      }
      return null;
    },
    /** Light check after the user edits/moves around; returns a snapshot or null if nothing changed. */
    async poll() {
      let changed = false;
      await Word.run(async (c) => {
        const s = await W.readTabs(c);
        const now = s.tabs.map((t) => t.id + "\u0000" + t.name).join("\u0001");
        // What should be on the page: one tab, or all of them.
        const expect = (view.mode === "all" || !canHide ? tabs : tabs.filter((t) => t.id === view.activeId))
          .map((t) => t.id + "\u0000" + t.name)
          .join("\u0001");
        if (now !== expect || s.tabs.some((t) => t.dup) || s.tabs.length === 0) {
          await sync(c);
          changed = true;
        }
        if (view.mode === "all" || !canHide) {
          const at = await W.tabAtSelection(c);
          if (at && at !== view.activeId && tabs.some((t) => t.id === at)) {
            view.activeId = at;
            changed = true;
          }
        } else {
          await W.keepSelectionInTab(c, view.activeId).catch(() => false);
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

      // Exports are made from the whole document: put the tabs that are needed on
      // the page (every tab, or for a PDF of one tab just that tab), then put the
      // view back.
      const exportView = format === "pdf" && which !== "all" ? { mode: "single", activeId: which } : { mode: "all" };
      const show = (v) => Word.run(async (c) => W.applyView(c, await model(c), v));
      try {
        if (canHide) await show(exportView);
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
        return { how: "download", bytes: await getFile(Office.FileType.Pdf), filename };
      } finally {
        if (canHide) await Word.run((c) => sync(c));
      }
    },
    onSelectionChanged(cb) {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, cb);
    },
  };
  for (const k of ["load", "select", "add", "focus", "rename", "duplicate", "remove", "move", "setMode", "revealAll", "poll", "exportAs"]) {
    const f = api[k];
    api[k] = (...args) => exclusive(() => f(...args));
  }
  return api;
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

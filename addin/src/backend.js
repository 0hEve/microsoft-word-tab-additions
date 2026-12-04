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
  // Undo in Word can put an earlier page back: it undoes the add-in's changes to
  // the page, but not its stored copies. So the session remembers what it swapped
  // (and deleted), to tell which tab the page is.
  let deleted = []; // { id, name, index }
  let swaps = []; // { from, fromText, to, toText }: one tab's page replaced by another's

  async function persist() {
    setting(SETTINGS_ACTIVE, view.activeId);
    setting(SETTINGS_MODE, view.mode);
    // The tab list, so the panel can show it right away next time (see cached()).
    setting(SETTINGS_TABS, tabs);
    // Reopen this panel automatically next time the document opens.
    setting("Office.AutoShowTaskpaneWithDocument", true);
    await saveSettings();
  }

  const marked = (marks, id) => marks.some((n) => n.toLowerCase() === W.markerName(id).toLowerCase());
  // Undo brought back the page of a deleted tab: it is a tab again.
  const revive = (m, d) => {
    m.order.splice(Math.min(d.index, m.order.length), 0, { id: d.id, name: d.name });
    m.pageId = d.id;
    m.pageMarked = marked(m.marks, d.id);
    deleted = deleted.filter((x) => x !== d);
  };
  // Which tab is on the page, after Undo: its bookmark says so; without one, a
  // page that is exactly what a recent swap took off is that swap undone.
  const undone = (marks, text, onPage) => {
    const gone = deleted.find((d) => marked(marks, d.id));
    if (gone && !tabs.some((t) => t.id !== gone.id && marked(marks, t.id))) return { gone };
    if (marks.length) return null;
    const last = swaps[swaps.length - 1];
    if (last && last.to === onPage && text === last.fromText && last.fromText !== last.toText) return { swap: last };
    return null;
  };
  const resolve = (m) => {
    if (m.layout !== "single" || !canHide) return;
    const u = undone(m.marks, m.pageText, m.pageId);
    if (!u) return;
    if (u.swap) {
      swaps.pop();
      const d = deleted.find((x) => x.id === u.swap.from);
      if (m.order.some((e) => e.id === u.swap.from)) {
        m.pageId = u.swap.from;
        m.pageMarked = false;
      } else if (d) revive(m, d);
      else return;
    } else revive(m, u.gone);
    if (view.mode !== "all") view.activeId = m.pageId;
  };
  const model = (c) =>
    span("ensureModel", async () => {
      const m = await W.ensureModel(c, { useParts: canHide, activeId: view.activeId });
      resolve(m);
      return m;
    });
  const apply = (c, m, opts) =>
    span("applyView", async () => {
      const swap = await W.applyView(c, m, view, opts);
      if (swap) swaps = [...swaps.slice(-19), swap];
    });
  const remember = (m) => {
    tabs = m.order.map((t) => ({ id: t.id, name: t.name }));
    if (!m.order.some((t) => t.id === view.activeId)) view.activeId = m.order[0].id;
  };

  // Re-reads the document, repairs it, and puts the right tab(s) on the page.
  // `onRead` gets the tab list as soon as it is known, before the page is changed.
  async function sync(context, { onRead, cursor = false } = {}) {
    const m = await model(context);
    // One tab on the page: that is the tab you are in.
    if (view.mode !== "all" && m.layout === "single") view.activeId = m.pageId;
    remember(m);
    onRead?.(snapshot());
    await apply(context, m, { cursor });
    remember(m);
    return m;
  }

  // Tab operations move content between the page and stored copies, so they must
  // never overlap (e.g. a startup load and a click): run them one at a time.
  let chain = Promise.resolve();
  const exclusive = (fn) => {
    const r = chain.then(fn);
    chain = r.catch(() => {});
    return r;
  };

  const snapshot = () => ({ tabs: tabs.slice(), activeId: view.activeId, mode: view.mode, canHide });

  // Runs a change to the tab list in Word, then remembers the result.
  const change = (name, fn) =>
    span(name, async () => {
      await span("word", () =>
        Word.run(async (c) => {
          const m = await model(c);
          await fn(c, m);
          remember(m);
        })
      );
      await span("persist", persist);
      return snapshot();
    });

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
      change("select", async (c, m) => {
        view.activeId = id;
        await apply(c, m, { cursor: true });
      }),
    add: (name, id = W.newId()) =>
      change("add", async (c, m) => {
        view.activeId = await span("addTab", () => W.addTab(c, m, name, id));
        await apply(c, m, { cursor: true });
      }),
    rename: (id, name) =>
      change("rename", async (c, m) => {
        await W.renameTab(c, m, id, name);
        await apply(c, m);
      }),
    duplicate: (id, name, copyId = W.newId()) =>
      change("duplicate", async (c, m) => {
        const nid = await W.duplicateTab(c, m, id, name, copyId);
        if (nid) view.activeId = nid;
        await apply(c, m, { cursor: true });
      }),
    remove: (id) =>
      change("remove", async (c, m) => {
        const idx = m.order.findIndex((t) => t.id === id);
        if (idx < 0 || m.order.length <= 1) return;
        if (view.activeId === id) {
          const rest = m.order.filter((t) => t.id !== id);
          view.activeId = rest[Math.min(idx, rest.length - 1)].id;
        }
        deleted = [{ id, name: m.order[idx].name, index: idx }, ...deleted.slice(0, 9)];
        await W.deleteTab(c, m, id);
        await apply(c, m, { cursor: true });
      }),
    move: (id, toIndex) =>
      change("move", async (c, m) => {
        await W.moveTab(c, m, id, toIndex);
        await apply(c, m);
      }),
    setMode: (mode) =>
      change("setMode", async (c, m) => {
        if (canHide) view.mode = mode;
        await apply(c, m, { cursor: true });
      }),
    /** Panel closed: put every tab on the page, so that is what Word saves. Not remembered as a setting. */
    async revealAll() {
      if (!canHide) return null;
      await Word.run(async (c) => W.applyView(c, await model(c), { mode: "all" }));
      return null;
    },
    /**
     * A light look after the user typed or clicked (never moves the cursor).
     * Returns a snapshot if the tab list or the active tab changed, else null.
     */
    async poll() {
      let changed = false;
      try {
        await Word.run(async (c) => {
          if (view.mode !== "all" && canHide) {
            const p = await W.peek(c);
            // Undo put every tab back on the page (it undid leaving "Show all tabs").
            const allBack = p.wrapped.length && tabs.every((t) => p.wrapped.includes(t.id));
            // Undo (or Redo) brought another tab's page back.
            const other = !marked(p.marks, view.activeId) && tabs.some((t) => marked(p.marks, t.id));
            if (!allBack && !other && !undone(p.marks, p.text, view.activeId)) return;
            await sync(c);
            changed = true;
            return;
          }
          // Every tab on the page: follow the cursor, and notice tabs added or removed in Word.
          const s = await W.readTabs(c);
          const now = s.tabs.map((t) => t.id + "\u0000" + t.name).join("\u0001");
          const expect = tabs.map((t) => t.id + "\u0000" + t.name).join("\u0001");
          if (now !== expect || s.tabs.some((t) => t.dup) || s.tabs.length === 0) {
            await sync(c);
            changed = true;
          }
          const at = await W.tabAtSelection(c);
          if (at && at !== view.activeId && tabs.some((t) => t.id === at)) {
            view.activeId = at;
            changed = true;
          }
        });
      } catch (e) {
        // Word is busy (the user is typing); the next look tries again.
        return null;
      }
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

      // Exports are made from the whole document: put what is exported on the
      // page (every tab, or just that tab), then put the view back.
      const exportView = which === "all" ? { mode: "all" } : { mode: "single", activeId: which };
      const pick = which === "all" || !canHide ? which : "page";
      const show = (v) => Word.run(async (c) => W.applyView(c, await model(c), v));
      try {
        if (canHide) await show(exportView);
        // On a Mac, add-ins can't save files to disk, so the export opens as a
        // new Word document instead; save it from there (as .docx or PDF).
        if (isMac && canOpenNew) {
          const full = await getFile(Office.FileType.Compressed);
          const bytes = await buildExportDocx(full, pick, await loadJSZip());
          await Word.run(async (c) => {
            c.application.createDocument(toBase64(bytes)).open();
            await c.sync();
          });
          return { how: "window", filename, format };
        }
        if (format === "docx") {
          const full = await getFile(Office.FileType.Compressed);
          return { how: "download", bytes: await buildExportDocx(full, pick, await loadJSZip()), filename };
        }
        return { how: "download", bytes: await getFile(Office.FileType.Pdf), filename };
      } finally {
        // Back to the view from before the export (not the page-following sync():
        // the exported tab is on the page now, but it is not the tab you are in).
        if (canHide)
          await Word.run(async (c) => {
            const m = await model(c);
            await apply(c, m);
            remember(m);
          });
      }
    },
    onSelectionChanged(cb) {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, cb);
    },
  };
  for (const k of ["load", "select", "add", "rename", "duplicate", "remove", "move", "setMode", "revealAll", "poll", "exportAs"]) {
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

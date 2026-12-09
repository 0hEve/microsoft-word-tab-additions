/* global Word, Office */
// The bridge between the panel and Word. The panel only talks to this object.

import * as W from "./word.js";
import { buildExportDocx } from "./docx.js";
import { span } from "./perf.js";
import { devlog } from "./devlog.js";
import { sameStored } from "./ooxml.js";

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
  W.setLog((line) => devlog(line));
  // Showing one tab keeps the other tabs in custom XML parts (WordApi 1.4).
  const canHide = Office.context.requirements.isSetSupported("WordApi", "1.4");
  const canOpenNew = Office.context.requirements.isSetSupported("WordApi", "1.3");
  const canDesktop14 = Office.context.requirements.isSetSupported("WordApiDesktop", "1.4");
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
  let swaps = []; // { from, fromText, to, toText }: one tab's page replaced by another's (text fingerprints)
  // True once this session has changed which tab(s) sit on the page (so Undo
  // could bring another tab back). Before that, background polling does nothing.
  let canUndoSwitch = false;

  // The model after the last change, so the next change needs no fresh look at
  // the document (W.canQuick, W.quickSwitch). Dropped whenever something may
  // have changed it behind the add-in's back.
  let live = null;
  // Content that left the page and is not stored yet: tab id -> stored content.
  // Kept until it is stored, whatever happens in between.
  const unsaved = new Map();
  // Work that runs right after the current change, before the next one starts:
  // writing stored copies and the tab list, and saving the settings.
  const later = [];
  let onLaterError = null;

  // Remember what is already saved in document settings so opening an unchanged
  // document or merely switching tabs (activeId is already written to the index
  // custom XML part in the same batch as the page) does not call settings.saveAsync(),
  // which pauses Word's main thread (~100 ms) and triggers an extra AutoSave upload.
  const settingsKey = () => JSON.stringify([view.mode, tabs, true]);
  let lastPersisted = JSON.stringify([
    setting(SETTINGS_MODE) || null,
    setting(SETTINGS_TABS) || null,
    setting("Office.AutoShowTaskpaneWithDocument") === true,
  ]);
  let lastActivePersisted = setting(SETTINGS_ACTIVE) || null;
  let persisting = null;
  let persistAgain = false;
  function persistNow(forceActive = false) {
    const key = settingsKey();
    if (key === lastPersisted && (!forceActive || view.activeId === lastActivePersisted)) return Promise.resolve();
    lastPersisted = key;
    lastActivePersisted = view.activeId;
    setting(SETTINGS_ACTIVE, view.activeId);
    setting(SETTINGS_MODE, view.mode);
    // The tab list, so the panel can show it right away next time (see cached()).
    setting(SETTINGS_TABS, tabs);
    // Reopen this panel automatically next time the document opens.
    setting("Office.AutoShowTaskpaneWithDocument", true);
    return saveSettings();
  }
  const persist = (forceActive = false) => {
    if (settingsKey() === lastPersisted && (!forceActive || view.activeId === lastActivePersisted)) return;
    if (persisting) {
      persistAgain = true;
      return;
    }
    persisting = persistNow(forceActive).finally(() => {
      persisting = null;
      if (persistAgain) {
        persistAgain = false;
        persist();
      }
    });
  };

  const marked = (marks, id) => marks.some((n) => n.toLowerCase() === W.markerName(id).toLowerCase());
  // Undo brought back the page of a deleted tab: it is a tab again.
  const revive = (m, d) => {
    const at = m.order.findIndex((e) => e.id === d.id);
    if (at >= 0) m.order.splice(at, 1);
    m.order.splice(Math.min(d.index, m.order.length), 0, { id: d.id, name: d.name });
    m.gone = m.gone.filter((x) => x !== d.id);
    devlog("undo: deleted tab " + d.id + " is back on the page");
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
      devlog("undo: the page is " + u.swap.from + " again (by its text)");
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
      live = null;
      const m = await W.ensureModel(c, { useParts: canHide, activeId: view.activeId });
      resolve(m);
      // What left the page but was not stored yet is stored with this change.
      for (const [id, s] of unsaved) if (m.order.some((e) => e.id === id)) m.pending.set(id, s);
      return m;
    });
  const apply = (c, m, opts) =>
    span("applyView", async () => {
      const beforeLayout = m.layout;
      const beforePage = m.pageId;
      const swap = await W.applyView(c, m, view, { repaginate: canDesktop14, cleanProof: canDesktop14, ...opts });
      if (swap || m.layout !== beforeLayout || m.pageId !== beforePage) canUndoSwitch = true;
      if (swap) swaps = [...swaps.slice(-19), swap];
    });
  const remember = (m) => {
    tabs = m.order.map((t) => ({ id: t.id, name: t.name }));
    if (!m.order.some((t) => t.id === view.activeId)) view.activeId = m.order[0].id;
  };
  // The model is what the document is now: keep it for the next change.
  const settled = (m) => {
    for (const id of [...unsaved.keys()]) if (!m.pending.has(id)) unsaved.delete(id);
    live = m;
  };
  // Writes what the model still has to write, after the change (skips Word.run altogether when nothing is pending).
  const save = (m) => {
    if (!W.needsSave(m)) return;
    later.push(() =>
      span("save", async () => {
        if (live !== m || !W.needsSave(m)) return; // a later look at the document replaced it (and wrote it)
        try {
          await Word.run((c) => W.saveModel(c, m));
          settled(m);
        } catch (e) {
          live = null; // the next change takes the careful way, and stores what is unsaved
          throw e;
        }
      })
    );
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
    settled(m);
    return m;
  }

  // Tab operations move content between the page and stored copies, so they must
  // never overlap (e.g. a startup load and a click): run them one at a time,
  // each followed by the work it left for later.
  let chain = Promise.resolve();
  let quietUntil = 0;
  async function drain() {
    while (later.length) {
      const job = later.shift();
      try {
        await job();
      } catch (e) {
        devlog("later", "FAILED", e && e.message);
        onLaterError?.(e);
      }
    }
    // Word reports the add-in's own cursor moves as selection changes; don't look again for those.
    quietUntil = performance.now() + 300;
  }
  // A call into Word that takes very long (Word for Mac sometimes answers minutes
  // late, e.g. while a dialog is open) holds up every change after it: say so in the log.
  let op = "";
  let queuedOps = 0;
  const exclusive = (name, fn) => {
    queuedOps++;
    const r = chain.then(async () => {
      queuedOps--;
      quietUntil = Infinity;
      op = name;
      const t0 = Date.now();
      const slow = setTimeout(() => devlog("slow: " + name + " is still waiting for Word after 10 s"), 10000);
      try {
        return await fn();
      } finally {
        clearTimeout(slow);
        if (Date.now() - t0 > 10000) devlog("slow: " + name + " took " + (Date.now() - t0) + " ms");
      }
    });
    chain = r.catch(() => {}).then(drain);
    return r;
  };

  const snapshot = () => ({ tabs: tabs.slice(), activeId: view.activeId, mode: view.mode, canHide });

  // The careful way: a fresh look at the document, then the change.
  const careful = (fn) =>
    span("word", () =>
      Word.run(async (c) => {
        const m = await model(c);
        await fn(c, m);
        remember(m);
        settled(m);
      })
    ).then(() => {
      persist();
      return snapshot();
    });
  const change = (name, fn) => span(name, () => careful(fn));

  /**
   * A change while one tab shows, the quick way if it can be (one round trip, or
   * none), else the careful way (`fn`).
   * `plan(m)` returns null (use the careful way), { apply } (only the model changes;
   * Word is written after), or { target, content, apply, after } (a tab goes onto
   * the page: `content`, or null to keep the page). `apply(m)` changes the tab
   * list before the round trip (it is written with the page); `after(m, left)`
   * runs once the page changed. If the quick way backs out, the model is dropped
   * and the careful way starts from the document (which may have the new list).
   */
  const quickOr = (name, plan, fn) =>
    span(name, async () => {
      const m = canHide && view.mode !== "all" && W.canQuick(live) ? live : null;
      const p = m && plan(m);
      if (p && !p.target) {
        p.apply(m);
        remember(m);
        save(m);
        persist();
        return snapshot();
      }
      if (p) {
        const from = m.pageId;
        const leaving = W.cachedStored(m, from);
        p.apply(m);
        live = null; // until the page changed as planned
        // (If this throws, the page was put back and the next change takes a fresh look.)
        const r = await span("word", () =>
          Word.run((c) =>
            W.quickSwitch(c, m, p.target, p.content, {
              cursor: true,
              repaginate: canDesktop14,
              cleanProof: canDesktop14,
              leaving,
              check: (x) => !undone(x.marks.filter((n) => n.toLowerCase().startsWith("_wta_")), x.text, from),
            })
          )
        );
        if (r.ok) {
          live = m;
          p.after?.(m, r.left);
          // The tab that left is stored after, unless it didn't change (Word's
          // own ids aside: they are new after every round trip).
          if (m.order.some((e) => e.id === from) && !sameStored(r.left, W.cachedStored(m, from))) {
            m.pending.set(from, r.left);
            unsaved.set(from, r.left);
          }
          swaps = [...swaps.slice(-19), { from, fromText: r.fromText, to: p.target, toText: r.toText }];
          canUndoSwitch = true;
          view.activeId = p.target;
          remember(m);
          save(m);
          persist();
          return snapshot();
        }
      }
      return careful(fn);
    });

  // A tab's content, known without asking Word (or undefined).
  const known = (m, id) => W.cachedStored(m, id);

  const api = {
    canHide,
    newId: W.newId,
    _getFile: getFile,
    /** Whether background polling has anything to look for when returning to the panel. */
    needsPoll: () => view.mode === "all" || !canHide || canUndoSwitch,
    /** Only follow cursor movement in Word while every tab sits on the page ("all" mode). */
    needsSelectionPoll: () => view.mode === "all" || !canHide,
    /** Resolves when everything started so far is done, including the work left for after. */
    idle: () => chain,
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
        persist();
        // Read stored tabs gently one at a time, yielding immediately if the user clicks a tab.
        const m = live;
        if (W.canQuick(m))
          later.push(() =>
            span("prefetch", () =>
              Word.run((c) => W.prefetchStored(c, m, { shouldStop: () => queuedOps > 0 || live !== m }))
            )
          );
        return snapshot();
      }),
    select: (id) =>
      quickOr(
        "select",
        (m) => {
          if (id === m.pageId || !m.order.some((e) => e.id === id)) return null;
          const content = known(m, id);
          return content === undefined ? null : { target: id, content, apply: () => {} };
        },
        async (c, m) => {
          view.activeId = id;
          await apply(c, m, { cursor: true });
        }
      ),
    add: (name, id = W.newId()) =>
      quickOr(
        "add",
        (m) =>
          m.order.some((e) => e.id === id)
            ? null
            : {
                target: id,
                content: W.EMPTY,
                apply: (m) => m.order.push({ id, name }),
                after: (m) => m.pending.set(id, W.EMPTY),
              },
        async (c, m) => {
          view.activeId = await span("addTab", () => W.addTab(c, m, name, id));
          await apply(c, m, { cursor: true });
        }
      ),
    rename: (id, name) =>
      quickOr(
        "rename",
        (m) => (m.order.some((e) => e.id === id) ? { apply: (m) => W.renameTab(null, m, id, name) } : null),
        async (c, m) => {
          await W.renameTab(c, m, id, name);
          await apply(c, m);
        }
      ),
    duplicate: (id, name, copyId = W.newId()) =>
      quickOr(
        "duplicate",
        (m) => {
          const at = m.order.findIndex((e) => e.id === id);
          if (at < 0 || m.order.some((e) => e.id === copyId)) return null;
          const insert = (m) => m.order.splice(at + 1, 0, { id: copyId, name });
          // A copy of the tab on the page: the page stays, it just becomes the copy.
          if (id === m.pageId) return { target: copyId, content: null, apply: insert, after: (m, left) => m.pending.set(copyId, left) };
          const content = known(m, id);
          return content === undefined ? null : { target: copyId, content, apply: insert, after: (m) => m.pending.set(copyId, content) };
        },
        async (c, m) => {
          const nid = await W.duplicateTab(c, m, id, name, copyId);
          if (nid) view.activeId = nid;
          await apply(c, m, { cursor: true });
        }
      ),
    remove: (id) =>
      quickOr(
        "remove",
        (m) => {
          const idx = m.order.findIndex((t) => t.id === id);
          if (idx < 0 || m.order.length <= 1) return null;
          const name = m.order[idx].name;
          // Remembered once the page changed (before, the Undo check would take its marker for Undo).
          const remember = () => (deleted = [{ id, name, index: idx }, ...deleted.filter((d) => d.id !== id).slice(0, 9)]);
          const drop = (m) => W.deleteTab(null, m, id);
          if (id !== m.pageId) return { apply: (m) => (remember(), drop(m)) };
          const rest = m.order.filter((t) => t.id !== id);
          const next = rest[Math.min(idx, rest.length - 1)].id;
          const content = known(m, next);
          return content === undefined ? null : { target: next, content, apply: drop, after: remember };
        },
        async (c, m) => {
          const idx = m.order.findIndex((t) => t.id === id);
          if (idx < 0 || m.order.length <= 1) return;
          if (view.activeId === id) {
            const rest = m.order.filter((t) => t.id !== id);
            view.activeId = rest[Math.min(idx, rest.length - 1)].id;
          }
          deleted = [{ id, name: m.order[idx].name, index: idx }, ...deleted.filter((d) => d.id !== id).slice(0, 9)];
          await W.deleteTab(c, m, id);
          await apply(c, m, { cursor: true });
        }
      ),
    move: (id, toIndex) =>
      quickOr(
        "move",
        (m) => (m.order.some((e) => e.id === id) ? { apply: (m) => W.moveTab(null, m, id, toIndex) } : null),
        async (c, m) => {
          await W.moveTab(c, m, id, toIndex);
          await apply(c, m);
        }
      ),
    setMode: (mode) =>
      change("setMode", async (c, m) => {
        if (canHide) view.mode = mode;
        await apply(c, m, { cursor: true });
      }),
    /** Panel closed: put every tab on the page, so that is what Word saves. Not remembered as a setting. */
    async revealAll() {
      persist(true);
      if (!canHide) return null;
      await Word.run(async (c) => {
        const m = await model(c);
        await W.applyView(c, m, { mode: "all" }, { cleanProof: canDesktop14 });
        settled(m);
      });
      return null;
    },
    /**
     * A light look after the user typed or clicked (never moves the cursor).
     * Returns a snapshot if the tab list or the active tab changed, else null.
     */
    /** `deep`: after the user did something (a look at the whole page if it has no marker). */
    async poll({ deep = false } = {}) {
      if (view.mode !== "all" && canHide && !canUndoSwitch) return null;
      let changed = false;
      try {
        await Word.run(async (c) => {
          if (view.mode !== "all" && canHide) {
            const p = await W.peek(c, { deep: deep && swaps.length > 0 });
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
      if (changed) persist();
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
      const show = (v) =>
        Word.run(async (c) => {
          const m = await model(c);
          await W.applyView(c, m, v, { cleanProof: canDesktop14 });
          settled(m);
        });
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
            settled(m);
          });
      }
    },
    /** `cb(error)` when writing after a change failed (the change may not be kept). */
    onLaterError(cb) {
      onLaterError = cb;
    },
    onSelectionChanged(cb) {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, (e) => {
        if (performance.now() >= quietUntil) cb(e);
      });
    },
  };
  for (const k of ["load", "select", "add", "rename", "duplicate", "remove", "move", "setMode", "revealAll", "poll", "exportAs"]) {
    const f = api[k];
    api[k] = (...args) => exclusive(k, () => f(...args));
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

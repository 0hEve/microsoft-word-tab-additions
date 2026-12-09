/* global Word, DOMParser */
// Everything that reads or changes the Word document lives here.
//
// How tabs are stored (all inside the one .docx):
//
//   Showing one tab (the usual case): the page holds that tab's content and
//   nothing else: no wrapper, so select all, Delete, typing anywhere, find and
//   replace, word count and page count all simply work on the tab. A hidden
//   bookmark at the start of the page (_wta_<id>) says which tab it is.
//
//   Every tab also has a stored copy: Word's own OOXML in a custom XML part
//   (namespace STORE_NS + tab id). The copy of the tab on the page is refreshed
//   whenever it leaves the page. Copies are kept even for the tab on the page,
//   because Word's Undo can put a previous page back (Undo does not touch custom
//   XML parts); the bookmark then tells which tab came back, and nothing is lost.
//
//   Every tab on the page ("Show all tabs", or the panel is closed): each tab is
//   an invisible content control (tag "wta:tab:<id>", title = name) after its
//   title page (tag "wta:div:<id>:f|n"), so the file reads as one document anywhere.
//
//   The tab list (order, names, and what is on the page) is a small custom XML
//   part too (INDEX_NS).
//
// Safety rule: whatever leaves the page is kept. The careful way (render) stores
// it in the same batch; the quick way (quickSwitch) reads it in the batch that
// changes the page and stores it right after, before anything else happens.

import { TAB_PREFIX, DIV_PREFIX } from "./docx.js";
import { esc, toStored, forBody, wrapped, dividerXml, outsideText, pageMarks, textSignature, hasEmbeddedFonts, MARKER_PREFIX } from "./ooxml.js";

export const newId = () => Math.random().toString(36).slice(2, 10);

// Repairs and surprises go to the developer log (see backend.js), so a report of
// "a tab came back" or "the wrong tab showed" can be traced.
let note = () => {};
export const setLog = (fn) => (note = fn);

export const INDEX_NS = "urn:wordtabadditions:index:1";
export const STORE_NS = "urn:wordtabadditions:tab:2:"; // + tab id
export const LEGACY_NS = "urn:wordtabadditions:tab:1"; // stored tabs of version 1.2

const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

export function pkg(bodyXml) {
  return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>
</pkg:xmlData></pkg:part>
<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>
<w:document xmlns:w="${NS_W}" xmlns:w15="${NS_W15}"><w:body>${bodyXml}</w:body></w:document>
</pkg:xmlData></pkg:part></pkg:package>`;
}

/** The content of a new, empty tab. */
export const EMPTY = pkg("<w:p/>");

export const dividerSdt = dividerXml;

export const markerName = (id) => MARKER_PREFIX + String(id).replace(/[^A-Za-z0-9]/g, "_");

// ---- the tab list and stored tabs (custom XML parts) ------------------------------------------

// Deleted tabs the list remembers (newest first), so a stored copy of one that
// turns up again (AutoSave merging an older version of the file, an interrupted
// change) is dropped instead of coming back as a tab.
const GONE_MAX = 100;

export function indexXml(order, version = 0, shown = "", gone = []) {
  const t = order.map((e) => `<t id="${esc(e.id)}" name="${esc(e.name)}"/>`).join("");
  const d = gone.slice(0, GONE_MAX).map((id) => `<d id="${esc(id)}"/>`).join("");
  return `<tabs xmlns="${INDEX_NS}" v="${version}" shown="${esc(shown)}">${t}${d}</tabs>`;
}

/** { version, shown, list: [{ id, name, part? }], gone: [id] }. `part`: a stored copy of version 1.2; `shown` is missing there. */
export function parseIndex(xml) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const root = doc.documentElement;
  return {
    version: Number(root.getAttribute("v")) || 0,
    shown: root.hasAttribute("shown") ? root.getAttribute("shown") : null,
    list: Array.from(doc.getElementsByTagNameNS(INDEX_NS, "t")).map((t) => ({
      id: t.getAttribute("id"),
      name: t.getAttribute("name") || "Untitled tab",
      part: t.getAttribute("part") || undefined,
    })),
    gone: Array.from(doc.getElementsByTagNameNS(INDEX_NS, "d")).map((d) => d.getAttribute("id")),
  };
}

export function storeXml(id, name, stored) {
  return `<tab xmlns="${STORE_NS}${esc(id)}" id="${esc(id)}" name="${esc(name)}" at="${Date.now()}">${esc(stored)}</tab>`;
}

/** A stored tab (this version's or version 1.2's): { id, name, at, stored }. */
export function parseStore(xml) {
  const el = new DOMParser().parseFromString(xml, "application/xml").documentElement;
  return {
    id: el.getAttribute("id"),
    name: el.getAttribute("name") || "Recovered tab",
    at: Number(el.getAttribute("at")) || 0,
    stored: toStored(el.textContent),
  };
}

// ---- reading the page ---------------------------------------------------------------------------

/** The tab markers on the page, in document order, and the title pages. */
export async function readTabs(context, ccs) {
  if (!ccs) {
    ccs = context.document.body.contentControls;
    ccs.load("items/tag,items/title");
    await context.sync();
  }
  const tabs = [];
  const dividers = new Map();
  const order = []; // our controls in document order, for checking the layout
  const seen = new Set();
  for (const cc of ccs.items) {
    const tag = cc.tag || "";
    if (tag.startsWith(TAB_PREFIX)) {
      const id = tag.slice(TAB_PREFIX.length);
      const t = { id, name: cc.title || "Untitled tab", cc, dup: seen.has(id) };
      seen.add(id);
      tabs.push(t);
      order.push({ kind: "tab", id, cc, t });
    } else if (tag.startsWith(DIV_PREFIX)) {
      const [id, variant] = tag.slice(DIV_PREFIX.length).split(":");
      const d = { id, variant, cc, title: cc.title };
      order.push({ kind: "div", id, cc, d });
      if (!dividers.has(id)) dividers.set(id, []);
      dividers.get(id).push(d);
    }
  }
  return { tabs, dividers, order };
}

function deleteCc(cc) {
  cc.cannotEdit = false;
  cc.cannotDelete = false;
  cc.delete(false);
}

// Older versions hid tabs with hidden text and locks; nothing may stay hidden now.
async function unhideAll(context, s) {
  const all = [...s.tabs.map((t) => t.cc), ...[...s.dividers.values()].flat().map((d) => d.cc)];
  if (!all.length) return;
  for (const cc of all) {
    cc.cannotEdit = false;
    cc.cannotDelete = false;
    cc.font.hidden = false;
    cc.getRange("Whole").font.hidden = false;
  }
  // No sync of its own: this goes to Word with the next batch, which comes right
  // after (reads queued after it see the unhidden text).
}

function nextTabName(order) {
  for (let i = order.length + 1; ; i++) {
    const n = `Tab ${i}`;
    if (!order.some((t) => t.name.toLowerCase() === n.toLowerCase())) return n;
  }
}

// The tab list only changes when the add-in writes it, so it is read once and
// then remembered, as long as the same part is there.
let indexCache = null;

// The content of every stored copy the add-in has read or written, by part id.
// Parts are only changed by the add-in (Undo leaves them alone), so a part id
// always holds the same content. With it, a tab can go onto the page without
// first asking Word for its stored copy.
const storedCache = new Map();
export const cachedStored = (m, id) => (m.pending.has(id) ? m.pending.get(id) : m.store.has(id) ? storedCache.get(m.store.get(id)) : undefined);

/**
 * Reads and repairs the document. Returns the model:
 *   order    every tab, [{ id, name }]
 *   layout   "single": the page is one tab (pageId), unwrapped
 *            "all": tabs are on the page in their markers (s = readTabs)
 *   store    tab id -> custom XML part with its stored copy
 *   pending  tab id -> content still to be stored (new tabs, older versions' copies)
 * Fixes: a document without tabs yet, copied tabs that share an id, tabs pasted
 * onto the page, a page put back by Undo, lost or duplicate stored copies, and
 * documents from older versions.
 */
export async function ensureModel(context, { useParts = true, activeId = null } = {}) {
  const body = context.document.body;
  const ccs = body.contentControls;
  ccs.load("items/tag,items/title");
  let parts = null;
  let marks = null;
  if (useParts) {
    parts = context.document.customXmlParts;
    parts.load("items/id,items/namespaceUri");
    marks = body.getRange("Whole").getBookmarks(true, true);
  }
  await context.sync();
  // The page's text only matters when one tab shows without its marker (Undo may
  // have put another tab's page back); then it is read, as a fingerprint.
  let pageText = "";
  const pageMarkers = marks ? marks.value.filter((n) => n.toLowerCase().startsWith(MARKER_PREFIX)) : [];
  if (useParts && !pageMarkers.length && !ccs.items.some((c) => (c.tag || "").startsWith(TAB_PREFIX))) {
    const raw = body.getOoxml();
    await context.sync();
    pageText = textSignature(raw.value);
  }

  const m = {
    useParts,
    order: [],
    store: new Map(),
    pending: new Map(),
    dropParts: [],
    layout: "single",
    relayout: false, // every tab shows, but the page must be rebuilt (the order changed)
    pageId: null,
    s: await readTabs(context, ccs),
    indexId: null,
    version: 0,
    shown: null,
    gone: [], // deleted tabs (see GONE_MAX)
    indexText: "",
    // Page markers (bookmarks) on the page, and the page's text fingerprint (to recognise a page put back by Undo).
    marks: pageMarkers,
    pageText,
    rawLong: false, // true when body.getOoxml() itself is large (e.g. embedded fonts in the document)
  };

  // Copies of a tab on the page (e.g. copy/paste in Word) get their own id.
  if (m.s.tabs.some((t) => t.dup)) {
    note("repair: copies of a tab on the page get their own id");
    for (const t of m.s.tabs) if (t.dup) t.cc.tag = TAB_PREFIX + newId();
    await context.sync();
    m.s = await readTabs(context);
  }

  let list = [];
  const legacy = new Map(); // tab id -> { partId, stored }
  if (useParts) {
    const idx = parts.items.filter((p) => p.namespaceUri === INDEX_NS);
    const old = parts.items.filter((p) => p.namespaceUri === LEGACY_NS);
    const stores = new Map(); // tab id -> [part]
    for (const p of parts.items) {
      if (!p.namespaceUri || !p.namespaceUri.startsWith(STORE_NS)) continue;
      const id = p.namespaceUri.slice(STORE_NS.length);
      if (!stores.has(id)) stores.set(id, []);
      stores.get(id).push(p);
    }
    const cached = indexCache && idx.length === 1 && idx[0].id === indexCache.indexId ? indexCache : null;
    const dupStores = [...stores.values()].filter((ps) => ps.length > 1).flat();
    const reads = new Map();
    for (const p of [...(cached ? [] : idx), ...old, ...dupStores]) reads.set(p, p.getXml());
    if (reads.size) await context.sync();

    // Normally one list. It is replaced by writing a new one and then deleting the
    // old one, so if Word stopped in between, the newest (highest version) wins.
    let best = cached ? { ...cached, part: idx[0] } : null;
    if (!cached) {
      for (const p of idx) {
        const x = parseIndex(reads.get(p).value);
        if (!best || x.version > best.version) best = { ...x, part: p, indexId: p.id };
      }
    }
    for (const p of idx) if (best && p !== best.part) p.delete();
    if (idx.length > 1) note("repair: " + idx.length + " tab lists, the newest (v" + (best && best.version) + ") wins");
    if (best) {
      list = best.list.map((e) => ({ ...e }));
      m.indexId = best.indexId;
      m.version = best.version;
      m.shown = best.shown;
      m.gone = (best.gone || []).slice();
    }
    // Two stored copies of one tab: the newer one wins.
    for (const [id, ps] of stores) {
      let keep = ps[0];
      if (ps.length > 1) {
        const at = (p) => parseStore(reads.get(p).value).at;
        keep = ps.reduce((a, b) => (at(b) > at(a) ? b : a));
        for (const p of ps) if (p !== keep) m.dropParts.push(p.id);
        note("repair: " + ps.length + " stored copies of tab " + id + ", the newest wins");
      }
      m.store.set(id, keep.id);
    }
    // Stored copies of version 1.2 (converted to this version's copies on the next change).
    for (const p of old) {
      try {
        const x = parseStore(reads.get(p).value);
        if (x.id) legacy.set(x.id, { partId: p.id, stored: x.stored, name: x.name });
      } catch (e) {
        /* unreadable: leave it alone */
      }
    }
  }

  // A document from before custom XML parts (hidden text): make everything visible.
  if (useParts && m.indexId === null && m.s.tabs.length) unhideAll(context, m.s);

  const order = [];
  const seen = new Set();
  const add = (id, name, at = order.length) => {
    order.splice(at, 0, { id, name });
    seen.add(id);
  };
  const hasCopy = (id) => m.store.has(id) || legacy.has(id);
  let titlesFixed = false;

  // Tabs in their markers on the page: every tab is on the page ("Show all tabs",
  // the panel was closed, an older version). But with one tab showing, markers can
  // also come from pasting text copied with every tab showing: then they are just
  // part of that tab, unless every tab is there (Undo of going back to one tab).
  const inList = (id) => list.some((e) => e.id === id);
  const pageIds = new Set(m.s.tabs.map((t) => t.id));
  const oneShown = inList(m.shown);
  if (m.s.tabs.length && (!oneShown || list.every((e) => pageIds.has(e.id)))) {
    m.layout = "all";
    const onPage = new Map(m.s.tabs.map((t) => [t.id, t]));
    for (const e of list) {
      if (seen.has(e.id)) continue;
      const t = onPage.get(e.id);
      if (t) {
        // The name comes from the list (a tab renamed while stored comes back with its old title).
        if (t.name !== e.name) {
          t.cc.title = e.name;
          t.name = e.name;
          titlesFixed = true;
        }
        add(e.id, e.name);
      } else if (hasCopy(e.id) && m.shown !== "all") {
        add(e.id, e.name); // stored, not on the page (version 1.2 showed one tab like this)
      } else if (m.store.has(e.id)) {
        m.dropParts.push(m.store.get(e.id)); // deleted on the page while every tab showed
        m.store.delete(e.id);
      }
    }
    // Tabs on the page that the list doesn't know (new or pasted): after the tab before them.
    m.s.tabs.forEach((t, i) => {
      if (seen.has(t.id)) return;
      const prev = m.s.tabs.slice(0, i).reverse().find((x) => seen.has(x.id));
      add(t.id, t.name, prev ? order.findIndex((e) => e.id === prev.id) + 1 : 0);
    });
  } else {
    // One tab on the page, without a wrapper. Which one: its bookmark says it
    // (after Undo it can differ from the list), else the list does.
    const marked = new Set((marks ? marks.value : []).map((n) => n.toLowerCase()));
    const hasMark = (id) => marked.has(markerName(id).toLowerCase());
    let page = null;
    if (inList(m.shown) && hasMark(m.shown)) page = m.shown;
    else page = list.find((e) => hasMark(e.id))?.id || null;
    if (page && page !== m.shown) note("page: the marker says " + page + ", the list says " + m.shown);
    if (!page && inList(m.shown)) page = m.shown;
    if (!page && list.length) page = inList(activeId) ? activeId : list[0].id;
    m.pageMarked = !!page && hasMark(page);
    for (const e of list) if (!seen.has(e.id)) add(e.id, e.name);
    if (!page) {
      page = newId();
      add(page, nextTabName(order));
    }
    m.pageId = page;
  }

  // Stored copies nobody points to. A deleted tab's copy goes (it came back from
  // an older version of the file, or its deletion was interrupted); any other
  // is a tab whose list was lost, so it becomes a tab again.
  const gone = new Set(m.gone);
  const orphans = [];
  for (const [id, partId] of m.store) {
    if (seen.has(id)) continue;
    if (gone.has(id)) {
      note("repair: dropped a stored copy of deleted tab " + id);
      m.dropParts.push(partId);
      m.store.delete(id);
    } else orphans.push([id, partId, context.document.customXmlParts.getItem(partId).getXml()]);
  }
  if (orphans.length) {
    try {
      await context.sync();
    } catch (e) {
      /* read one by one below */
    }
    for (const [id, partId, x] of orphans) {
      try {
        add(id, parseStore(x.value).name);
        note("repair: a stored copy nobody listed is tab " + id + " again");
      } catch (e) {
        m.dropParts.push(partId);
        m.store.delete(id);
      }
    }
  }
  for (const [id, x] of legacy) {
    if (gone.has(id)) {
      m.dropParts.push(x.partId);
      continue;
    }
    if (!seen.has(id)) add(id, x.name);
    // Converted: stored again in this version's format at the next change.
    if (!m.store.has(id) && !(m.layout === "all" && pageIds.has(id))) m.pending.set(id, x.stored);
    m.dropParts.push(x.partId);
  }

  m.order = order;
  m.indexText = indexXml(list, 0, m.shown ?? "", m.gone);
  if (titlesFixed) await context.sync();
  return m;
}

// ---- writing --------------------------------------------------------------------------------------

/** What the list says is on the page: "all" or the id of the tab. */
function shownNow(m) {
  return m.layout === "all" ? "all" : m.pageId;
}

// Queues writing the tab list (Word for Mac can't change a part in place, so it is replaced).
// Returns a function to call after the next sync.
function queueIndex(context, m, shown = shownNow(m)) {
  if (!m.useParts) return () => {};
  const text = indexXml(m.order, 0, shown, m.gone);
  if (text === m.indexText && m.indexId) return () => {};
  const version = m.version + 1;
  const parts = context.document.customXmlParts;
  const added = parts.add(indexXml(m.order, version, shown, m.gone));
  added.load("id");
  if (m.indexId) parts.getItem(m.indexId).delete();
  return () => {
    m.indexId = added.id;
    m.version = version;
    m.shown = shown;
    m.indexText = text;
    indexCache = { indexId: added.id, version, shown, list: m.order.map((e) => ({ ...e })), gone: m.gone.slice() };
  };
}

// Queues storing tab contents; returns a function to call after the next sync.
function queueStore(context, m, contents /* Map id -> stored */) {
  if (!m.useParts) return () => {};
  const parts = context.document.customXmlParts;
  const added = [];
  const replaced = [];
  for (const [id, stored] of contents) {
    const e = m.order.find((x) => x.id === id);
    if (!e) continue;
    const p = parts.add(storeXml(id, e.name, stored));
    p.load("id");
    added.push([id, p, stored]);
    // The old copy goes only after the new one is in (same batch, in order).
    if (m.store.has(id)) {
      const oldPid = m.store.get(id);
      parts.getItem(oldPid).delete();
      replaced.push(oldPid);
    }
  }
  for (const pid of m.dropParts) {
    parts.getItem(pid).delete();
    storedCache.delete(pid);
  }
  m.dropParts = [];
  return () => {
    for (const pid of replaced) storedCache.delete(pid);
    for (const [id, p, stored] of added) {
      m.store.set(id, p.id);
      storedCache.set(p.id, stored);
      // Changed again since (a newer page went into pending): keep the newer one.
      if (m.pending.get(id) === stored) m.pending.delete(id);
    }
  };
}

/**
 * Puts the right tab(s) on the page: one tab (mode "single") or every tab (mode
 * "all"). With `cursor`, the cursor goes to the start of the active tab.
 */
export async function applyView(context, m, view, { cursor = false, repaginate = false, cleanProof = repaginate } = {}) {
  const target = view.mode === "all" ? "all" : view.activeId;
  const onPage = new Set(m.s.tabs.map((t) => t.id));
  // One tab: the cursor goes along with the change; with every tab it needs its own step.
  const here = cursor && target !== "all";
  let swap = null;
  if (target === "all" ? m.layout !== "all" || m.relayout || !m.order.every((e) => onPage.has(e.id)) : m.layout !== "single" || m.pageId !== target) {
    swap = await render(context, m, target, here, { repaginate, cleanProof });
  } else {
    // The right tab(s) are on the page already: only stored copies and the list to write.
    if (target === "all") await ensureDividers(context, m, m.order.length > 1);
    m.pending.delete(m.pageId); // the page wins
    const doneStore = queueStore(context, m, m.pending);
    // Undo can bring back an earlier page; its bookmark says which tab it is.
    if (target !== "all" && m.useParts && !m.pageMarked) {
      context.document.body.getRange("Start").insertBookmark(markerName(target));
      m.marks = [...m.marks, markerName(target)];
    }
    if (here) context.document.body.getRange("Start").select();
    const done = queueIndex(context, m);
    await context.sync();
    doneStore();
    done();
  }
  m.pageMarked = m.layout === "single";
  if (cursor && !here) await goToTab(context, m, view.activeId);
  return swap;
}

/** Rebuilds the page: reads what is on it, stores it, and puts `target` ("all" or a tab id) there. */
async function render(context, m, target, cursor, { repaginate = false, cleanProof = false } = {}) {
  const body = context.document.body;
  const parts = context.document.customXmlParts;
  // 1. Read: the page (it is stored again, it may have changed) and the stored tabs needed.
  const fromPage = new Map();
  const before = m.layout === "single" ? m.pageId : null;
  if (m.layout === "single") {
    if (m.pageId) fromPage.set(m.pageId, body.getOoxml());
  } else {
    for (const t of m.s.tabs) fromPage.set(t.id, t.cc.getRange("Whole").getOoxml());
  }
  // Every tab on the page: the whole page too, for anything outside the tab
  // markers (typed or pasted between them: text, pictures, tables).
  const whole = m.layout !== "single" && m.s.tabs.length ? body.getOoxml() : null;
  const need = target === "all" ? m.order.map((e) => e.id) : [target];
  const fromStore = new Map();
  const known = new Map();
  for (const id of need) {
    if (fromPage.has(id) || m.pending.has(id) || !m.store.has(id)) continue;
    const c = storedCache.get(m.store.get(id));
    if (c !== undefined) known.set(id, c);
    else fromStore.set(id, parts.getItem(m.store.get(id)).getXml());
  }
  if (fromPage.size || fromStore.size) await context.sync();
  // Fingerprints of what goes off the page and what comes on (not Word's text of the page: slow on long pages).
  const fromText = before && m.useParts && fromPage.has(before) ? textSignature(fromPage.get(before).value) : null;
  const content = new Map();
  const toStore = new Map(m.pending);
  for (const [id, r] of fromPage) {
    const s = toStored(r.value);
    content.set(id, s);
    if (m.order.some((e) => e.id === id)) toStore.set(id, s);
  }
  for (const [id, s] of m.pending) if (!content.has(id)) content.set(id, s);
  for (const [id, s] of known) content.set(id, s);
  for (const [id, r] of fromStore) {
    const s = parseStore(r.value).stored;
    storedCache.set(m.store.get(id), s);
    content.set(id, s);
  }
  const restore = new Map(content);
  if (whole) {
    // Content outside the markers goes with the tab before it, so nothing is lost.
    for (const [id, s] of outsideText(whole.value, content)) {
      if (!wellFormed(s)) continue; // keep the tab as it is rather than risk it
      content.set(id, s);
      if (m.order.some((e) => e.id === id)) toStore.set(id, s);
    }
  }

  // 2. Write, in one batch: stored copies first, then the page, then the list.
  const doneStore = queueStore(context, m, toStore);
  // Only the new page's marker stays (clearing the page does not remove bookmarks).
  for (const n of m.marks) context.document.deleteBookmark(n);
  body.clear();
  if (target === "all") {
    const many = m.order.length > 1;
    m.order.forEach((e, i) => {
      const x = wrapped(content.get(e.id) || EMPTY, e.id, e.name, many ? { first: i === 0 } : null);
      if (i === 0) body.insertOoxml(x, "Replace");
      // Word puts XML inserted at the end of the body inside the last tab, so each
      // tab goes into a new paragraph right after the one before it.
      else context.document.contentControls.getByTag(TAB_PREFIX + m.order[i - 1].id).getFirst().insertParagraph("", "After").insertOoxml(x, "Replace");
    });
    if (cleanProof) markProofClean(context.document);
    m.layout = "all";
    m.relayout = false;
    m.pageId = null;
  } else {
    const bodyContent = content.get(target) || EMPTY;
    body.insertOoxml(forBody(bodyContent), "Replace");
    if (cleanProof) markProofClean(context.document);
    if (repaginate && shouldRepaginate(bodyContent) && typeof context.document.repaginate === "function") context.document.repaginate();
    if (m.useParts) body.getRange("Start").insertBookmark(markerName(target));
    if (cursor) body.getRange("Start").select();
    m.layout = "single";
    m.pageId = target;
  }
  const doneIndex = queueIndex(context, m);
  try {
    await context.sync();
  } catch (e) {
    // Word stopped halfway (the page may be empty now): put back what was there.
    // (It is stored too, but an empty page would be stored over it next time.)
    await putBack(context, m, before, restore).catch(() => {});
    throw e;
  }
  doneStore();
  doneIndex();
  m.marks = m.layout === "single" && m.useParts ? [markerName(target)] : [];
  m.s = target === "all" ? await readTabs(context) : { tabs: [], dividers: new Map(), order: [] };
  // What went off the page and what came on (Undo in Word can swap them back).
  if (!(before && m.layout === "single" && m.useParts)) return null;
  m.pageText = textSignature(content.get(target) || EMPTY);
  return { from: before, fromText, to: target, toText: m.pageText };
}

function wellFormed(xml) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  return !doc.getElementsByTagName("parsererror").length;
}

// After a failed change: the page as it was (one tab, or every tab in its marker).
async function putBack(context, m, before, content) {
  const body = context.document.body;
  body.clear();
  if (before) {
    body.insertOoxml(forBody(content.get(before) || EMPTY), "Replace");
    if (m.useParts) body.getRange("Start").insertBookmark(markerName(before));
  } else {
    const ids = m.s.tabs.map((t) => t.id).filter((id) => content.has(id));
    ids.forEach((id, i) => {
      const name = (m.order.find((e) => e.id === id) || m.s.tabs.find((t) => t.id === id)).name;
      const x = wrapped(content.get(id), id, name, ids.length > 1 ? { first: i === 0 } : null);
      if (i === 0) body.insertOoxml(x, "Replace");
      else context.document.contentControls.getByTag(TAB_PREFIX + ids[i - 1]).getFirst().insertParagraph("", "After").insertOoxml(x, "Replace");
    });
  }
  await context.sync();
}

/**
 * Title pages: when every tab is on the page, each tab needs its own, correct
 * title page directly before it; otherwise there are none.
 */
async function ensureDividers(context, m, wanted) {
  let s = m.s;
  let changed = false;
  const names = new Map(m.order.map((e) => [e.id, e.name]));
  const tabIds = new Set(s.tabs.map((t) => t.id));
  for (const [id, list] of s.dividers) {
    list.forEach((d, i) => {
      if (!wanted || !tabIds.has(id) || i > 0) {
        deleteCc(d.cc);
        changed = true;
      }
    });
  }
  if (changed) {
    await context.sync();
    s = await readTabs(context);
    changed = false;
  }
  if (wanted) {
    for (let i = 0; i < s.order.length; i++) {
      const o = s.order[i];
      if (o.kind !== "tab") continue;
      const first = s.tabs.indexOf(o.t) === 0;
      const name = names.get(o.id) ?? o.t.name;
      const prev = s.order[i - 1];
      const good = prev && prev.kind === "div" && prev.id === o.id && prev.d.variant === (first ? "f" : "n") && prev.d.title === name;
      if (good) continue;
      (s.dividers.get(o.id) || []).forEach((d) => deleteCc(d.cc));
      const p = o.cc.insertParagraph("", "Before");
      p.styleBuiltIn = "Normal";
      p.insertOoxml(pkg(dividerXml(o.id, name, first)), "Replace");
      changed = true;
    }
    if (changed) {
      await context.sync();
      s = await readTabs(context);
    }
  }
  m.s = s;
}

// ---- the quick way: one round trip -----------------------------------------------------------
// Every call to Word is a round trip, and Word answers slowly (100-200 ms) when
// another call came just before. So while one tab shows, switching the page is a
// single batch: it reads what is on the page and puts the next tab there, and
// writes the (small) tab list. The stored copy of the tab that left is written
// right after (saveModel), without anyone waiting for it. Until then that tab is
// kept in memory (the caller keeps it until it is stored) and in Word's Undo.
// The batch also reads what it needs to check that the page was what the model
// says; if it wasn't (Undo in Word, not noticed yet), the page is put back as it
// was and the caller takes the careful way (ensureModel + applyView).

/** Can the quick way be used? One tab shows, and the model is the add-in's own. */
export const canQuick = (m) => !!m && m.useParts && m.layout === "single" && !!m.pageId && !!m.indexId && !m.relayout;

/**
 * Was the page what the model says, judging by what the batch read?
 * `r`: { tags: content control tags, parts: [{ id, ns }], marks: page marker names }.
 * Undo in Word changes the page, never the parts, but the parts are checked too.
 */
export function pageMatches(m, r) {
  const no = (why) => (note("quick: backed out, " + why), false);
  if (r.tags.some((t) => (t || "").startsWith(TAB_PREFIX))) return no("tab markers on the page");
  const marks = r.marks.filter((n) => n.toLowerCase().startsWith(MARKER_PREFIX)).map((n) => n.toLowerCase());
  if (marks.length > 1 || (marks.length === 1 && marks[0] !== markerName(m.pageId).toLowerCase()))
    return no("the page is marked " + marks.join(",") + ", expected " + m.pageId);
  let index = 0;
  const present = new Set();
  for (const p of r.parts) {
    const ns = p.ns || "";
    if (ns === INDEX_NS) {
      if (p.id !== m.indexId) return no("the tab list changed");
      index++;
    } else if (ns === LEGACY_NS) return no("old stored copies");
    else if (ns.startsWith(STORE_NS)) {
      // Each stored copy is the one the model knows (or one it is about to drop).
      if (m.store.get(ns.slice(STORE_NS.length)) !== p.id && !m.dropParts.includes(p.id)) return no("a stored copy changed");
      present.add(p.id);
    }
  }
  if (index !== 1) return no(index + " tab lists");
  if (![...m.store.values()].every((pid) => present.has(pid))) return no("a stored copy is missing");
  return true;
}

/**
 * One round trip: puts `target` on the page (`content`: its stored content), or,
 * with `content` null, keeps the page and only gives it `target`'s marker (a copy
 * of the tab on the page). `check(reads)` says whether the page was what the
 * model says; if not, the page is put back and this returns { ok: false }.
 * Returns { ok, left: stored content of what was on the page, fromText, toText }
 * (text fingerprints, see textSignature).
 * The caller changes the model's tab list first (it is written with the page);
 * the page itself (pageId, markers) changes in the model only when ok.
 * `leaving`: the last known content of the tab on the page (its size decides
 * whether the page is read and changed in one batch or two).
 */
export async function quickSwitch(context, m, target, content, { cursor = false, repaginate = false, cleanProof = repaginate, check = () => true, leaving = cachedStored(m, m.pageId) } = {}) {
  const doc = context.document;
  const body = doc.body;
  // Reads first: they see the page as it was. Everything about the page (its
  // markers, content controls, a fingerprint of its text) comes from its XML:
  // asking Word for a long page's text or bookmarks takes it far longer.
  const parts = doc.customXmlParts;
  parts.load("items/id,items/namespaceUri");
  const page = body.getOoxml();
  let doneIndex = () => {};
  const writePage = () => {
    // The tab list goes with the page (it is small): it always knows the tab on the
    // page. Big stored copies are written after (saveModel).
    doneIndex = queueIndex(context, m, target);
    for (const pid of m.dropParts) parts.getItem(pid).delete();
    for (const n of m.marks) doc.deleteBookmark(n);
    if (content !== null) {
      body.clear();
      // A cleared page is one empty Normal paragraph, the same as an empty tab
      // (checked in Word), so an empty tab needs no insert.
      if (content !== EMPTY) {
        body.insertOoxml(forBody(content), "Replace");
        if (cleanProof) markProofClean(doc);
        // Lay out pages while the tab's loading indicator is still showing (for
        // normal-sized tabs; huge tabs skip full repagination so they never hang).
        if (repaginate && shouldRepaginate(content) && typeof doc.repaginate === "function") doc.repaginate();
      }
    }
    body.getRange("Start").insertBookmark(markerName(target));
    if (cursor) body.getRange("Start").select();
  };
  // Reading a long page and inserting another in the same batch takes Word about
  // twice as long as the two batches apart (measured: 1000 ms vs 450 ms for 120
  // pages), so with a long page (or embedded fonts) on either side the page is read first, then changed.
  const split = content !== null && content !== EMPTY && (m.rawLong || isLong(leaving) || isLong(content));
  if (!split) writePage();
  let failed = null;
  try {
    await context.sync();
  } catch (e) {
    failed = e;
  }
  let reads = null;
  try {
    const onPage = pageMarks(page.value);
    reads = {
      tags: onPage.tags,
      parts: parts.items.map((p) => ({ id: p.id, ns: p.namespaceUri })),
      marks: onPage.markers,
      text: textSignature(page.value),
      raw: page.value,
    };
  } catch (e) {
    // A read failed, so nothing after it ran: the page is as it was.
    throw failed || e;
  }
  const ok = !failed && pageMatches(m, reads) && check(reads);
  if (split) {
    if (failed) throw failed; // only reads ran: nothing changed
    if (!ok) return { ok: false };
    writePage();
    try {
      await context.sync();
    } catch (e) {
      failed = e;
    }
  }
  if (failed || !ok) {
    // The page goes back as it was. If Word fails at that too, try again: the
    // page's content is only in this batch's read now (and in Word's Undo).
    for (let i = 0; ; i++) {
      try {
        await putPageBack(context, reads, target, content !== null);
        break;
      } catch (e) {
        if (i >= 4) throw e;
        await new Promise((r) => setTimeout(r, 300 * (i + 1)));
      }
    }
    if (failed) throw failed;
    return { ok: false };
  }
  doneIndex();
  if (reads.raw.length > LONG) m.rawLong = true;
  for (const pid of m.dropParts) storedCache.delete(pid);
  m.dropParts = [];
  m.marks = [markerName(target)];
  m.pageMarked = true;
  m.pageId = target;
  m.pageText = content === null ? reads.text : textSignature(content);
  return { ok: true, left: toStored(reads.raw), fromText: reads.text, toText: m.pageText };
}

// A page this long (its package, in characters; about 50 pages of text) is read
// and changed in two batches. Unknown counts as long.
const LONG = 200000;
const isLong = (stored) => stored === undefined || stored === null || stored.length > LONG;

// Pre-paginating a tab up to ~120 pages takes <=300 ms and prevents lazy page-by-page
// layout stutters while scrolling; larger tabs skip full repagination so multi-thousand-page
// documents never freeze on switch.
const REPAGINATE_MAX = 1200000;
const shouldRepaginate = (stored) => !!stored && stored !== EMPTY && stored.length <= REPAGINATE_MAX;

// WordApiDesktop 1.4: mark spelling & grammar already checked right after inserting
// an existing tab's OOXML so Word doesn't block the main thread re-checking the whole
// tab while the user scrolls or types. Any subsequent edit still proofs as normal.
function markProofClean(doc) {
  doc.isSpellingChecked = true;
  doc.isGrammarChecked = true;
}

// The page as the quick batch found it (its content and its markers).
async function putPageBack(context, reads, target, replaced) {
  const body = context.document.body;
  context.document.deleteBookmark(markerName(target));
  if (replaced) {
    body.clear();
    body.insertOoxml(reads.raw, "Replace");
  }
  for (const n of reads.marks) if (n.toLowerCase().startsWith(MARKER_PREFIX)) body.getRange("Start").insertBookmark(n);
  await context.sync();
}

/** True when the model still has stored copies, drops, or tab-list updates to write to Word. */
export const needsSave = (m) =>
  !!m && m.useParts && (m.pending.size > 0 || m.dropParts.length > 0 || indexXml(m.order, 0, shownNow(m), m.gone) !== m.indexText);

/** Writes what the model still has to write: stored copies (m.pending), parts to drop, the tab list. */
export async function saveModel(context, m) {
  if (!needsSave(m)) return;
  const doneStore = queueStore(context, m, m.pending);
  const doneIndex = queueIndex(context, m);
  await context.sync();
  doneStore();
  doneIndex();
}

/**
 * Reads the stored copies not known yet, so tabs can go onto the page in one round trip.
 * Reads one tab at a time (yielding briefly between tabs and stopping immediately if
 * `shouldStop()` returns true, e.g. the user clicked a tab), so opening the panel never
 * stalls scrolling or delays a click. Also shrinks older stored copies that still carry
 * duplicated embedded fonts, once.
 */
export async function prefetchStored(context, m, { shouldStop = () => false, yieldMs = 40 } = {}) {
  const todo = [];
  for (const [id, pid] of m.store) if (!storedCache.has(pid)) todo.push([id, pid]);
  if (!todo.length) return;
  let slimmed = 0;
  for (let i = 0; i < todo.length; i++) {
    if (shouldStop()) break;
    const [id, pid] = todo[i];
    if (storedCache.has(pid)) continue;
    const r = context.document.customXmlParts.getItem(pid).getXml();
    await context.sync();
    const raw = r.value;
    const stored = parseStore(raw).stored;
    storedCache.set(pid, stored);
    if (hasEmbeddedFonts(raw)) {
      m.rawLong = true;
      if (!m.pending.has(id)) {
        m.pending.set(id, stored);
        slimmed++;
      }
    }
    if (i + 1 < todo.length && yieldMs > 0 && !shouldStop()) {
      await new Promise((res) => setTimeout(res, yieldMs));
    }
  }
  if (slimmed) {
    note("slim: shrunk " + slimmed + " stored tab(s) (removed duplicated embedded fonts)");
    await saveModel(context, m);
  }
}

// ---- tab actions --------------------------------------------------------------------------------
// Each changes the model; applyView then puts the right tab(s) on the page.

/** Adds an empty tab at the end of the list. */
export async function addTab(context, m, name, id = newId()) {
  if (m.order.some((e) => e.id === id)) return id; // already there (a quick add that was backed out)
  m.order.push({ id, name });
  m.pending.set(id, EMPTY);
  if (m.layout === "all") {
    // Every tab shows: add it at the end of the page instead of rebuilding the page.
    const last = m.s.tabs[m.s.tabs.length - 1];
    const x = wrapped(EMPTY, id, name, null);
    if (last) last.cc.insertParagraph("", "After").insertOoxml(x, "Replace");
    else context.document.body.insertOoxml(x, "Replace");
    m.pending.delete(id);
    const doneStore = queueStore(context, m, new Map([[id, EMPTY]]));
    await context.sync();
    doneStore();
    m.s = await readTabs(context);
  }
  return id;
}

export async function renameTab(context, m, id, name) {
  const e = m.order.find((x) => x.id === id);
  if (!e) return;
  e.name = name;
  const t = m.s.tabs.find((x) => x.id === id);
  if (t) {
    t.cc.title = name;
    t.name = name;
  }
}

/** Copies a tab, right after the original. Returns the copy's id. */
export async function duplicateTab(context, m, id, name, nid = newId()) {
  const e = m.order.find((x) => x.id === id);
  if (!e) return null;
  let stored = m.pending.get(id);
  if (stored === undefined) {
    const t = m.s.tabs.find((x) => x.id === id);
    let r = null;
    if (m.layout === "single" && m.pageId === id) r = context.document.body.getOoxml();
    else if (t) r = t.cc.getRange("Whole").getOoxml();
    else if (m.store.has(id)) r = context.document.customXmlParts.getItem(m.store.get(id)).getXml();
    if (r) await context.sync();
    stored = !r ? EMPTY : t || m.pageId === id ? toStored(r.value) : parseStore(r.value).stored;
  }
  // Already listed (a quick duplicate that was backed out): it just gets its content.
  if (!m.order.some((x) => x.id === nid)) m.order.splice(m.order.indexOf(e) + 1, 0, { id: nid, name });
  if (!m.store.has(nid)) m.pending.set(nid, stored);
  return nid;
}

/** Deletes a tab. The tab on the page must not be this one (show another first), unless every tab shows. */
export async function deleteTab(context, m, id) {
  if (m.order.length <= 1) return;
  const e = m.order.find((x) => x.id === id);
  if (!e) return;
  m.order.splice(m.order.indexOf(e), 1);
  m.gone = [id, ...m.gone.filter((x) => x !== id)].slice(0, GONE_MAX);
  m.pending.delete(id);
  if (m.store.has(id)) {
    m.dropParts.push(m.store.get(id));
    m.store.delete(id);
  }
  const t = m.s.tabs.find((x) => x.id === id);
  if (t) {
    (m.s.dividers.get(id) || []).forEach((d) => deleteCc(d.cc));
    deleteCc(t.cc);
    await context.sync();
    m.s = await readTabs(context);
  }
}

/** Moves a tab so it ends up at position `toIndex`. */
export async function moveTab(context, m, id, toIndex) {
  const from = m.order.findIndex((x) => x.id === id);
  if (from < 0 || from === toIndex) return;
  const [e] = m.order.splice(from, 1);
  m.order.splice(toIndex, 0, e);
  // Every tab shows: the page is rebuilt in the new order.
  if (m.layout === "all") m.relayout = true;
}

/** Puts the cursor at the start of a tab (and Word scrolls there). */
export async function goToTab(context, m, id) {
  if (m.layout === "single") {
    context.document.body.getRange("Start").select();
    await context.sync();
    return;
  }
  // The tab's marker is known from the last look at the page: one round trip.
  const t = m.s.tabs.find((x) => x.id === id);
  if (t) {
    try {
      t.cc.getRange("Start").select();
      await context.sync();
      return;
    } catch (e) {
      /* the marker changed since: look it up */
    }
  }
  const cc = context.document.contentControls.getByTag(TAB_PREFIX + id).getFirstOrNullObject();
  cc.load("isNullObject");
  await context.sync();
  if (cc.isNullObject) return;
  cc.getRange("Start").select();
  await context.sync();
}

/** Which tab the cursor is in (every tab on the page), or null. */
export async function tabAtSelection(context) {
  const sel = context.document.getSelection();
  const ccs = sel.parentContentControlOrNullObject;
  ccs.load("tag,isNullObject");
  await context.sync();
  if (ccs.isNullObject) return null;
  // The cursor may sit in one of the user's own content controls inside a tab.
  let cc = ccs;
  for (let i = 0; i < 8 && !cc.isNullObject; i++) {
    const tag = cc.tag || "";
    if (tag.startsWith(TAB_PREFIX)) return tag.slice(TAB_PREFIX.length);
    if (tag.startsWith(DIV_PREFIX)) return tag.slice(DIV_PREFIX.length).split(":")[0];
    cc = cc.parentContentControlOrNullObject;
    cc.load("tag,isNullObject");
    await context.sync();
  }
  return null;
}

/**
 * A quick look at the page while one tab shows (after the user typed or clicked):
 * { marks: page bookmarks, wrapped: tab ids in markers on the page, text: fingerprint or null }.
 * It runs while the user reads, scrolls and types, so it asks Word for as little as
 * it can: the bookmarks at the start of the page (where the marker is) and the
 * first content control. More only when those look unusual: every bookmark, and,
 * with `deep` (after the user did something), the whole page for a fingerprint
 * of its text (reading a long page takes Word a while).
 */
export async function peek(context, { deep = false } = {}) {
  const body = context.document.body;
  let marks = body.getRange("Start").getBookmarks(true, true);
  const firstCc = body.contentControls.getFirstOrNullObject();
  firstCc.load("tag");
  await context.sync();
  const ours = (names) => names.filter((n) => n.toLowerCase().startsWith(MARKER_PREFIX));
  // Tab markers on the page (every tab back on the page after Undo): they come first.
  let wrapped = [];
  const firstTag = firstCc.isNullObject ? "" : firstCc.tag || "";
  if (firstTag.startsWith(TAB_PREFIX) || firstTag.startsWith(DIV_PREFIX)) {
    const ccs = body.contentControls;
    ccs.load("items/tag");
    await context.sync();
    wrapped = ccs.items.map((c) => c.tag || "").filter((t) => t.startsWith(TAB_PREFIX)).map((t) => t.slice(TAB_PREFIX.length));
  }
  let text = null;
  if (!ours(marks.value).length) {
    marks = body.getRange("Whole").getBookmarks(true, true);
    await context.sync();
    // Only read the full page XML when no marker exists anywhere on the page
    // (a moved marker still identifies the tab without paying for getOoxml()).
    if (!ours(marks.value).length && deep) {
      const raw = body.getOoxml();
      await context.sync();
      text = textSignature(raw.value);
    }
  }
  return { text, marks: ours(marks.value), wrapped };
}

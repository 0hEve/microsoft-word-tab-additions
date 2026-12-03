/* global Word, Office, DOMParser */
// Everything that reads or changes the Word document lives here.
//
// How tabs are stored (all inside the one .docx):
//   On the page, each tab is an invisible content control, tag "wta:tab:<id>",
//   title = tab name. When every tab is on the page ("Show all tabs", or the
//   panel is closed), each one starts with a title page (tag "wta:div:<id>:f|n").
//
//   Showing one tab: only that tab is on the page. Every other tab is kept, as
//   Word's own OOXML, in a custom XML part of the .docx (namespace TAB_NS), and
//   put back when it is shown. So select-all, Delete, find/replace, word count
//   and page count only ever see the tab you are in.
//
//   The tab list (order and names, and which part holds a stored tab) is a small
//   custom XML part too (INDEX_NS). Closing the panel puts every tab back on the
//   page, so the saved file reads as one document anywhere.
//
// Safety rule: a tab leaves the page only after Word has stored its copy, and a
// stored copy is deleted only after the tab is back on the page.

import { TAB_PREFIX, DIV_PREFIX } from "./docx.js";

export const newId = () => Math.random().toString(36).slice(2, 10);

export const INDEX_NS = "urn:wordtabadditions:index:1";
export const TAB_NS = "urn:wordtabadditions:tab:1";

const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

function esc(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

export function pkg(bodyXml) {
  return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>
</pkg:xmlData></pkg:part>
<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>
<w:document xmlns:w="${NS_W}" xmlns:w15="${NS_W15}"><w:body>${bodyXml}</w:body></w:document>
</pkg:xmlData></pkg:part></pkg:package>`;
}

// A title page. The first tab gets no leading break, so the document does not
// start with a blank page.
export function dividerSdt(id, name, first) {
  const br = `<w:r><w:br w:type="page"/></w:r>`;
  return `<w:sdt><w:sdtPr><w:alias w:val="${esc(name)}"/><w:tag w:val="${DIV_PREFIX}${id}:${first ? "f" : "n"}"/><w:lock w:val="contentLocked"/><w15:appearance w15:val="hidden"/></w:sdtPr><w:sdtContent>` +
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:ind w:left="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>${first ? "" : br}` +
    `<w:r><w:rPr><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="48"/><w:szCs w:val="48"/></w:rPr><w:t xml:space="preserve">${esc(name)}</w:t></w:r>${br}</w:p>` +
    `</w:sdtContent></w:sdt>`;
}

export function contentSdt(id, name) {
  return `<w:sdt><w:sdtPr><w:alias w:val="${esc(name)}"/><w:tag w:val="${TAB_PREFIX}${id}"/><w15:appearance w15:val="hidden"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>`;
}

/** Reads the tab structure. Returns tabs in document order plus loose dividers. */
export async function readTabs(context) {
  const ccs = context.document.body.contentControls;
  ccs.load("items/tag,items/title");
  await context.sync();
  const tabs = [];
  const dividers = new Map();
  const order = []; // our controls in document order, for checking the layout
  const seen = new Set();
  for (const cc of ccs.items) {
    const tag = cc.tag || "";
    if (tag.startsWith(TAB_PREFIX)) {
      let id = tag.slice(TAB_PREFIX.length);
      const dup = seen.has(id);
      seen.add(id);
      const t = { id, name: cc.title || "Untitled tab", cc, dup };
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

// Word merges inserted XML into the paragraph it lands next to, so we always
// insert an empty paragraph first and then replace exactly that paragraph.
// (Tested in Word for Mac: this keeps every tab and title page as whole paragraphs.)
function emptyParagraphNextTo(cc, where) {
  const p = cc.insertParagraph("", where);
  p.styleBuiltIn = "Normal";
  return p;
}

function insertDividerBefore(tabCc, id, name, first) {
  emptyParagraphNextTo(tabCc, "Before").insertOoxml(pkg(dividerSdt(id, name, first)), "Replace");
}

// ---- stored tabs and the tab list (custom XML parts) ------------------------------------------

export function indexXml(order, version = 0) {
  const t = order.map((e) => `<t id="${esc(e.id)}" name="${esc(e.name)}"${e.part ? ` part="${esc(e.part)}"` : ""}/>`).join("");
  return `<tabs xmlns="${INDEX_NS}" v="${version}">${t}</tabs>`;
}

export function indexVersion(xml) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  return Number(doc.documentElement.getAttribute("v")) || 0;
}

export function parseIndex(xml) {
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  return Array.from(doc.getElementsByTagNameNS(INDEX_NS, "t")).map((t) => ({
    id: t.getAttribute("id"),
    name: t.getAttribute("name") || "Untitled tab",
    part: t.getAttribute("part") || undefined,
  }));
}

export function tabPartXml(id, name, ooxml) {
  return `<tab xmlns="${TAB_NS}" id="${esc(id)}" name="${esc(name)}">${esc(ooxml)}</tab>`;
}

export function parseTabPart(xml) {
  const el = new DOMParser().parseFromString(xml, "application/xml").documentElement;
  return { id: el.getAttribute("id"), name: el.getAttribute("name") || "Recovered tab", ooxml: el.textContent };
}

// The tab's id and name inside a copy of its OOXML (for duplicates).
function retag(ooxml, oldId, newId_, name) {
  return ooxml
    .replace(`<w:tag w:val="${TAB_PREFIX}${oldId}"/>`, `<w:tag w:val="${TAB_PREFIX}${newId_}"/>`)
    .replace(/<w:alias w:val="[^"]*"\/>/, `<w:alias w:val="${esc(name)}"/>`);
}

/**
 * Reads everything: the tabs on the page (`s`), the tab list and the stored tabs.
 * `useParts` is false on Word versions without custom XML parts (all tabs stay on the page).
 */
async function readModel(context, useParts) {
  const s = await readTabs(context);
  if (!useParts) return { s, list: null, indexId: null, indexText: "", tabParts: new Map() };
  const parts = context.document.customXmlParts;
  const idx = parts.getByNamespace(INDEX_NS);
  const tp = parts.getByNamespace(TAB_NS);
  idx.load("items/id");
  tp.load("items/id");
  await context.sync();
  // Normally one list. The list is replaced by writing a new one and then deleting
  // the old one, so if Word stopped in between, the newest (highest version) wins.
  let indexPart = null;
  let list = null;
  let version = 0;
  if (idx.items.length) {
    const xs = idx.items.map((p) => p.getXml());
    await context.sync();
    let best = -1;
    idx.items.forEach((p, i) => {
      const v = indexVersion(xs[i].value);
      if (v > best) {
        best = v;
        indexPart = p;
        list = parseIndex(xs[i].value);
        version = v;
      }
    });
    idx.items.forEach((p) => p !== indexPart && p.delete());
  }
  return { s, list, indexId: indexPart ? indexPart.id : null, version, indexText: list ? indexXml(list) : "", tabParts: new Map(tp.items.map((p) => [p.id, p])) };
}

// (Word for Mac can't change a custom XML part in place, so it is replaced.)
async function writeIndex(context, m) {
  if (!m.useParts) return;
  if (indexXml(m.order) === m.indexText) return;
  m.version = (m.version || 0) + 1;
  // Parts are looked up by id each time: Word drops objects returned by add() after a sync.
  const parts = context.document.customXmlParts;
  const added = parts.add(indexXml(m.order, m.version));
  added.load("id");
  await context.sync();
  const old = m.indexId;
  m.indexId = added.id;
  if (old) {
    parts.getItem(old).delete();
    await context.sync();
  }
  m.indexText = indexXml(m.order);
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
  await context.sync();
}

// Puts everything on the page into one tab (a document without tabs yet, or a
// page whose tab was deleted, e.g. by select-all + Delete).
async function wrapBody(context, id, name) {
  const body = context.document.body;
  const ox = body.getOoxml();
  body.load("text");
  await context.sync();
  const inner = ox.value.slice(ox.value.indexOf("<w:body>"), ox.value.indexOf("</w:body>"));
  const blank =
    body.text.trim() === "" &&
    !/<w:(tbl|drawing|pict|object|sdt|vanish|fldSimple|instrText)\b/.test(inner) &&
    (inner.match(/<w:p\b/g) || []).length <= 2;
  if (blank) {
    // An empty page: put in an empty tab (wrapping nothing would show Word's
    // "Click or tap here to enter text" placeholder).
    body.paragraphs.getFirst().insertOoxml(pkg(contentSdt(id, name)), "Replace");
  } else {
    const cc = body.insertContentControl();
    cc.tag = TAB_PREFIX + id;
    cc.title = name;
    cc.appearance = "Hidden";
  }
  await context.sync();
}

function nextTabName(order) {
  for (let i = order.length + 1; ; i++) {
    const n = `Tab ${i}`;
    if (!order.some((t) => t.name.toLowerCase() === n.toLowerCase())) return n;
  }
}

/**
 * Reads and repairs the document. Returns the model:
 *   { order: [{ id, name, part? }], s, ... }   order = every tab, `part` = stored off the page
 * Fixes: a document without tabs yet, a page whose tab was deleted, copied tabs
 * that share an id, tabs pasted onto the page, stored copies left behind by an
 * interrupted switch, and documents from older versions (hidden text).
 */
export async function ensureModel(context, { useParts = true, activeId = null } = {}) {
  let m = await readModel(context, useParts);
  m.useParts = useParts;
  if (useParts && !m.indexId) await unhideAll(context, m.s);

  // Copies of a tab on the page (e.g. copy/paste in Word) get their own id.
  let dups = false;
  for (const t of m.s.tabs) {
    if (t.dup) {
      t.cc.tag = TAB_PREFIX + newId();
      dups = true;
    }
  }
  if (dups) {
    await context.sync();
    m.s = await readTabs(context);
  }

  const list = m.list || [];
  const onPage = new Map(m.s.tabs.map((t) => [t.id, t]));

  // No tab on the page: wrap the page into the tab that belongs there.
  if (onPage.size === 0) {
    const lost = list.filter((e) => !(e.part && m.tabParts.has(e.part)));
    const pick = lost.find((e) => e.id === activeId) || lost[0];
    if (pick) await wrapBody(context, pick.id, pick.name);
    else if (!list.length) await wrapBody(context, newId(), "Tab 1");
    else {
      // Every tab is stored; only wrap the page if something was typed there.
      const body = context.document.body;
      body.load("text");
      await context.sync();
      if (body.text.trim()) await wrapBody(context, newId(), nextTabName(list));
    }
    m.s = await readTabs(context);
    m.s.tabs.forEach((t) => onPage.set(t.id, t));
  }

  const order = [];
  const seen = new Set();
  const usedParts = new Set();
  for (const e of list) {
    if (seen.has(e.id)) continue;
    const t = onPage.get(e.id);
    if (t) {
      // On the page wins over a stored copy (a switch was interrupted). The name
      // comes from the list: a tab renamed while stored comes back with its old title.
      if (t.name !== e.name) {
        t.cc.title = e.name;
        t.name = e.name;
      }
      order.push({ id: e.id, name: e.name });
    } else if (e.part && m.tabParts.has(e.part)) {
      order.push({ id: e.id, name: e.name, part: e.part });
      usedParts.add(e.part);
    } else continue; // gone
    seen.add(e.id);
  }
  // Tabs on the page that the list doesn't know (new or pasted): after the tab before them.
  m.s.tabs.forEach((t, i) => {
    if (seen.has(t.id)) return;
    const prev = m.s.tabs.slice(0, i).reverse().find((x) => seen.has(x.id));
    const at = prev ? order.findIndex((e) => e.id === prev.id) + 1 : 0;
    order.splice(at, 0, { id: t.id, name: t.name });
    seen.add(t.id);
  });
  // Stored copies nobody points to: a tab whose switch was interrupted, or a stale copy.
  const orphans = [...m.tabParts].filter(([pid]) => !usedParts.has(pid));
  if (orphans.length) {
    const xs = orphans.map(([, p]) => p.getXml());
    await context.sync();
    orphans.forEach(([pid, p], i) => {
      let info = null;
      try {
        info = parseTabPart(xs[i].value);
      } catch (e) {
        /* unreadable: leave it alone */
      }
      if (!info || !info.id) return;
      if (seen.has(info.id)) p.delete();
      else {
        order.push({ id: info.id, name: info.name, part: pid });
        seen.add(info.id);
      }
    });
    await context.sync();
  }
  // (Stored copies of tabs that are on the page were among the orphans: deleted above.)
  m.order = order;
  await context.sync();
  await writeIndex(context, m);
  return m;
}

// Takes a tab off the page into a stored copy. (Reads the page first: Word may
// invalidate controls read before an earlier change.)
async function storeTab(context, m, id) {
  m.s = await readTabs(context);
  const t = m.s.tabs.find((x) => x.id === id);
  if (!t) return;
  const ox = t.cc.getRange("Whole").getOoxml();
  await context.sync();
  const part = context.document.customXmlParts.add(tabPartXml(t.id, t.name, ox.value));
  part.load("id");
  await context.sync();
  const e = m.order.find((x) => x.id === t.id);
  e.part = part.id;
  // Write the list first: if Word stops halfway, the copy is still found.
  await writeIndex(context, m);
  (m.s.dividers.get(t.id) || []).forEach((d) => deleteCc(d.cc));
  deleteCc(t.cc);
  await context.sync();
  m.s = await readTabs(context);
}

// Puts a stored tab back on the page, where it belongs in the tab order.
async function restoreTab(context, m, e) {
  const part = context.document.customXmlParts.getItem(e.part);
  const x = part.getXml();
  await context.sync();
  const { ooxml } = parseTabPart(x.value);
  m.s = await readTabs(context);
  const onPage = new Map(m.s.tabs.map((t) => [t.id, t]));
  const i = m.order.indexOf(e);
  const prev = m.order.slice(0, i).reverse().find((o) => onPage.has(o.id));
  const next = m.order.slice(i + 1).find((o) => onPage.has(o.id));
  if (prev) emptyParagraphNextTo(onPage.get(prev.id).cc, "After").insertOoxml(ooxml, "Replace");
  else if (next) {
    const d = (m.s.dividers.get(next.id) || [])[0];
    emptyParagraphNextTo(d ? d.cc : onPage.get(next.id).cc, "Before").insertOoxml(ooxml, "Replace");
  } else {
    const p = context.document.body.insertParagraph("", "Start");
    p.styleBuiltIn = "Normal";
    p.insertOoxml(ooxml, "Replace");
  }
  await context.sync();
  m.s = await readTabs(context);
  const back = m.s.tabs.find((t) => t.id === e.id);
  if (!back) throw new Error("Word could not show this tab.");
  if (back.name !== e.name) {
    back.cc.title = e.name; // renamed while stored
    back.name = e.name;
  }
  part.delete();
  delete e.part;
  await context.sync();
  await writeIndex(context, m);
}

/**
 * Puts the right tabs on the page: one tab (mode "single") or every tab (mode "all").
 */
export async function applyView(context, m, view) {
  const single = view.mode !== "all";
  const wanted = (id) => !single || id === view.activeId;
  if (m.useParts) {
    // Bring tabs in before taking any out, so the page always holds a tab.
    for (const e of m.order.slice()) if (e.part && wanted(e.id)) await restoreTab(context, m, e);
    for (const id of m.s.tabs.map((t) => t.id)) if (!wanted(id)) await storeTab(context, m, id);
  }
  await ensureDividers(context, m, !single && m.order.length > 1);
  return true;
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
      insertDividerBefore(o.cc, o.id, name, first);
      changed = true;
    }
    if (changed) {
      await context.sync();
      s = await readTabs(context);
    }
  }
  m.s = s;
}

// ---- tab actions --------------------------------------------------------------------------------

/** Adds an empty tab at the end of the list and puts it on the page. Returns its id. */
export async function addTab(context, m, name, id = newId()) {
  const last = m.s.tabs[m.s.tabs.length - 1];
  if (last) emptyParagraphNextTo(last.cc, "After").insertOoxml(pkg(contentSdt(id, name)), "Replace");
  else context.document.body.insertParagraph("", "Start").insertOoxml(pkg(contentSdt(id, name)), "Replace");
  await context.sync();
  m.order.push({ id, name });
  m.s = await readTabs(context);
  await writeIndex(context, m);
  return id; // its title page is added by applyView
}

export async function renameTab(context, m, id, name) {
  const e = m.order.find((x) => x.id === id);
  if (!e) return;
  e.name = name;
  const t = m.s.tabs.find((x) => x.id === id);
  if (t) {
    t.cc.title = name;
    t.name = name;
    await context.sync();
  }
  await writeIndex(context, m);
}

/** Copies a tab (stored, next to the original). Returns the copy's id. */
export async function duplicateTab(context, m, id, name, nid = newId()) {
  const e = m.order.find((x) => x.id === id);
  if (!e) return null;
  let ooxml;
  const t = m.s.tabs.find((x) => x.id === id);
  if (t) {
    const ox = t.cc.getRange("Whole").getOoxml();
    await context.sync();
    ooxml = ox.value;
  } else {
    const x = context.document.customXmlParts.getItem(e.part).getXml();
    await context.sync();
    ooxml = parseTabPart(x.value).ooxml;
  }
  if (m.useParts) {
    const part = context.document.customXmlParts.add(tabPartXml(nid, name, retag(ooxml, id, nid, name)));
    part.load("id");
    await context.sync();
    m.order.splice(m.order.indexOf(e) + 1, 0, { id: nid, name, part: part.id });
    await writeIndex(context, m);
  } else {
    emptyParagraphNextTo(t.cc, "After").insertOoxml(retag(ooxml, id, nid, name), "Replace");
    await context.sync();
    m.order.splice(m.order.indexOf(e) + 1, 0, { id: nid, name });
    m.s = await readTabs(context);
  }
  return nid;
}

export async function deleteTab(context, m, id) {
  if (m.order.length <= 1) return;
  const e = m.order.find((x) => x.id === id);
  if (!e) return;
  const t = m.s.tabs.find((x) => x.id === id);
  if (t) {
    (m.s.dividers.get(id) || []).forEach((d) => deleteCc(d.cc));
    deleteCc(t.cc);
  } else if (e.part) {
    context.document.customXmlParts.getItem(e.part).delete();
  }
  m.order.splice(m.order.indexOf(e), 1);
  await context.sync();
  m.s = await readTabs(context);
  await writeIndex(context, m);
}

/** Moves a tab so it ends up at position `toIndex` in the new order. */
export async function moveTab(context, m, id, toIndex) {
  const from = m.order.findIndex((x) => x.id === id);
  if (from < 0 || from === toIndex) return;
  const t = m.s.tabs.find((x) => x.id === id);
  // On the page with other tabs: take it off, and applyView puts it back in its new place.
  if (t && m.s.tabs.length > 1) {
    if (!m.useParts) throw new Error("This version of Word can't move tabs.");
    await storeTab(context, m, id);
  }
  const [e] = m.order.splice(from, 1);
  m.order.splice(toIndex, 0, e);
  await writeIndex(context, m);
}

/** Puts the cursor at the start of a tab and scrolls there. */
export async function goToTab(context, id) {
  const cc = context.document.contentControls.getByTag(TAB_PREFIX + id).getFirstOrNullObject();
  cc.load("isNullObject");
  await context.sync();
  if (cc.isNullObject) return;
  cc.getRange("Start").select();
  await context.sync();
}

const INSIDE = new Set(["Equal", "Inside", "InsideStart", "InsideEnd"]);
const BEFORE = new Set(["Before", "AdjacentBefore"]);
const AFTER = new Set(["After", "AdjacentAfter"]);

/**
 * Showing one tab: keeps the cursor and selection inside it.
 *  - a click before or after the tab (e.g. on the empty line Word keeps after
 *    the last tab) moves the cursor to the nearest end of the tab
 *  - a selection that reaches past the tab (e.g. select all) shrinks to the tab
 * Returns true if it moved the selection.
 */
export async function keepSelectionInTab(context, id) {
  // One round trip when nothing needs to change (the usual case); this races the next key.
  const cc = context.document.contentControls.getByTag(TAB_PREFIX + id).getFirst();
  const where = context.document.getSelection().compareLocationWith(cc.getRange("Whole"));
  await context.sync();
  const rel = where.value;
  if (INSIDE.has(rel)) return false;
  const content = cc.getRange("Content");
  if (BEFORE.has(rel)) content.select("Start");
  else if (AFTER.has(rel)) content.select("End");
  else content.select("Select"); // the selection covers more than this tab
  await context.sync();
  return true;
}

/** Which tab the cursor is in, or null. */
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

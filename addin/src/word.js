/* global Word, Office */
// Everything that reads or changes the Word document lives here.
//
// How tabs are stored (all inside the one .docx):
//   [title page of tab 1]  invisible content control, tag "wta:div:<id>:f"
//   [content of tab 1]     invisible content control, tag "wta:tab:<id>", title = tab name
//   [title page of tab 2]  tag "wta:div:<id>:n"
//   [content of tab 2]     ...
// Showing one tab = marking every other part as hidden text. Opened anywhere
// without the add-in (and with "All tabs" on), it is one long document where
// every tab starts with a page showing its name.

import { TAB_PREFIX, DIV_PREFIX } from "./docx.js";

export const newId = () => Math.random().toString(36).slice(2, 10);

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

// A title page. Page breaks are runs inside the paragraph (not "page break
// before"), because Word ignores hidden page-break runs but not hidden
// "page break before" settings. The first tab gets no leading break, so the
// document does not start with a blank page.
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

/**
 * Reads the tab structure. Returns tabs in document order plus loose dividers.
 * With `hidden`, also reads whether each part is hidden (in the same round trip),
 * so applyView can skip parts that already look right.
 */
export async function readTabs(context, { hidden = false } = {}) {
  const ccs = context.document.body.contentControls;
  ccs.load(hidden ? "items/tag,items/title,items/font/hidden" : "items/tag,items/title");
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
      const t = { id, name: cc.title || "Untitled tab", cc, dup, hidden: hidden ? cc.font.hidden : undefined };
      tabs.push(t);
      order.push({ kind: "tab", id, cc, t });
    } else if (tag.startsWith(DIV_PREFIX)) {
      const [id, variant] = tag.slice(DIV_PREFIX.length).split(":");
      const d = { id, variant, cc, title: cc.title, hidden: hidden ? cc.font.hidden : undefined };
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

/**
 * Makes sure the document has the expected shape. Fixes:
 *  - a document with no tabs yet (wraps everything in "Tab 1")
 *  - copied tabs that share an id
 *  - missing, misplaced, stale or orphaned title pages
 * `renames` ({id: name}) renames tabs in the same round trips.
 * Returns the fresh structure; `touched` lists tabs whose title page was (re)built.
 */
export async function ensureStructure(context, { renames = {}, hidden = false } = {}) {
  const read = () => readTabs(context, { hidden });
  const touched = new Set();
  let s = await read();

  if (s.tabs.length === 0) {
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
      // An empty document: put in an empty tab (wrapping nothing would show Word's
      // "Click or tap here to enter text" placeholder).
      body.paragraphs.getFirst().insertOoxml(pkg(contentSdt(newId(), "Tab 1")), "Replace");
    } else {
      const cc = body.insertContentControl();
      cc.tag = TAB_PREFIX + newId();
      cc.title = "Tab 1";
      cc.appearance = "Hidden";
    }
    await context.sync();
    // Old title pages without content are removed below.
    s = await read();
  }

  let changed = false;

  // Renames ride along with the next round trip (at the latest, the title page rebuild).
  let renamed = false;
  for (const t of s.tabs) {
    const name = renames[t.id];
    if (name != null && name !== t.name) {
      t.cc.title = name;
      t.name = name;
      renamed = true;
    }
  }

  // Copies of a tab (e.g. copy/paste in Word) get their own id.
  for (const t of s.tabs) {
    if (t.dup) {
      t.id = newId();
      t.cc.tag = TAB_PREFIX + t.id;
      changed = true;
    }
  }
  if (changed) {
    await context.sync();
    s = await read();
    changed = renamed = false;
  }

  const tabIds = new Set(s.tabs.map((t) => t.id));
  // Title pages with no tab, or extra ones.
  for (const [id, list] of s.dividers) {
    list.forEach((d, i) => {
      if (!tabIds.has(id) || i > 0) {
        deleteCc(d.cc);
        changed = true;
      }
    });
  }
  if (changed) {
    await context.sync();
    s = await read();
    changed = renamed = false;
  }

  // Each tab needs its own, correct title page directly before it.
  for (let i = 0; i < s.order.length; i++) {
    const o = s.order[i];
    if (o.kind !== "tab") continue;
    const tabIndex = s.tabs.indexOf(o.t);
    const first = tabIndex === 0;
    const name = renames[o.id] ?? o.t.name;
    const prev = s.order[i - 1];
    const good =
      prev && prev.kind === "div" && prev.id === o.id &&
      prev.d.variant === (first ? "f" : "n") && prev.d.title === name;
    if (good) continue;
    const existing = s.dividers.get(o.id);
    if (existing) existing.forEach((d) => deleteCc(d.cc));
    insertDividerBefore(o.cc, o.id, name, first);
    touched.add(o.id);
    changed = true;
  }
  if (changed) {
    await context.sync();
    s = await read();
  } else if (renamed) {
    await context.sync();
  }
  s.touched = [...touched];
  return s;
}

/**
 * Shows one tab (mode "single") or every tab (mode "all") by toggling hidden text.
 * `only` limits the work to some tabs. Parts already known to look right (read with
 * readTabs(..., { hidden: true })) are left alone, since every change makes Word
 * lay out the document again. `goTo` also moves the cursor to the start of that
 * tab, in the same round trip. Returns false if this version of Word can't hide text.
 */
export async function applyView(context, s, view, canHide, only = null, { goTo = null } = {}) {
  const many = s.tabs.length > 1;
  let queued = 0;
  const set = (cc, hide, locked) => {
    if (locked) cc.cannotEdit = false;
    cc.font.hidden = hide;
    // The content range can leave out the final paragraph mark; include it.
    cc.getRange("Whole").font.hidden = hide;
    if (locked) cc.cannotEdit = true;
    queued++;
  };
  if (canHide) {
    for (const t of s.tabs) {
      if (only && !only.includes(t.id)) continue;
      const show = view.mode === "all" || t.id === view.activeId;
      if (t.hidden !== !show) set(t.cc, !show, false);
      const showDiv = view.mode === "all" && many;
      for (const d of s.dividers.get(t.id) || []) if (d.hidden !== !showDiv) set(d.cc, !showDiv, true);
    }
  }
  const target = goTo && s.tabs.find((t) => t.id === goTo);
  if (target) {
    target.cc.getRange("Start").select();
    queued++;
  }
  if (queued) await context.sync();
  return canHide;
}

/** Adds a tab (with its title page, in one insert) after the last tab of `s`. */
export async function addTab(context, s, name, id = newId()) {
  const last = s.tabs[s.tabs.length - 1];
  emptyParagraphNextTo(last.cc, "After").insertOoxml(pkg(dividerSdt(id, name, false) + contentSdt(id, name)), "Replace");
  await context.sync();
  return id;
}

// Inserts a copy of a tab next to another control. Returns true only if the
// copy really arrived with its tab marker; callers never delete anything otherwise.
async function insertCopy(context, anchorCc, where, ooxml, id) {
  emptyParagraphNextTo(anchorCc, where).insertOoxml(ooxml, "Replace");
  await context.sync();
  const after = await readTabs(context);
  return after.tabs.filter((x) => x.id === id).length >= 2;
}

export async function duplicateTab(context, id, name, newTabId = newId()) {
  const s = await readTabs(context);
  const t = s.tabs.find((x) => x.id === id);
  if (!t) return null;
  const ox = t.cc.getRange("Whole").getOoxml();
  await context.sync();
  if (!(await insertCopy(context, t.cc, "After", ox.value, id))) throw new Error("Word could not copy this tab.");
  // The copy is the second control with this id; give it its own id and name.
  const after = await readTabs(context);
  const copies = after.tabs.filter((x) => x.id === id);
  if (copies.length < 2) return null;
  const copy = copies[copies.length - 1];
  copy.cc.tag = TAB_PREFIX + newTabId;
  copy.cc.title = name;
  await context.sync();
  return newTabId;
}

export async function deleteTab(context, id) {
  const s = await readTabs(context);
  if (s.tabs.length <= 1) return;
  const t = s.tabs.find((x) => x.id === id);
  if (!t) return;
  (s.dividers.get(id) || []).forEach((d) => deleteCc(d.cc));
  deleteCc(t.cc);
  await context.sync();
}

/** Moves a tab so it ends up at position `toIndex` in the new order. */
export async function moveTab(context, id, toIndex) {
  const s = await readTabs(context);
  const from = s.tabs.findIndex((x) => x.id === id);
  if (from < 0 || from === toIndex) return;
  const t = s.tabs[from];
  const others = s.tabs.filter((x) => x.id !== id);
  const ox = t.cc.getRange("Whole").getOoxml();
  await context.sync();
  let ok;
  if (toIndex >= others.length) {
    ok = await insertCopy(context, others[others.length - 1].cc, "After", ox.value, id);
  } else {
    const target = others[toIndex];
    const td = (s.dividers.get(target.id) || [])[0];
    ok = await insertCopy(context, td ? td.cc : target.cc, "Before", ox.value, id);
  }
  if (!ok) throw new Error("Word could not move this tab.");
  // Remove the original (these proxies still point at it) and its title page.
  (s.dividers.get(id) || []).forEach((d) => deleteCc(d.cc));
  deleteCc(t.cc);
  await context.sync();
}

/** Puts the cursor at the start of a tab and scrolls there. */
export async function goToTab(context, s, id) {
  const t = s.tabs.find((x) => x.id === id);
  if (!t) return;
  t.cc.getRange("Start").select();
  await context.sync();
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

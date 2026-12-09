// Text-only helpers for the OOXML packages Word hands out (body.getOoxml() and
// range.getOoxml()). Pure string work, so it runs in the panel and in Node tests.
//
// A tab's stored content is a whole package (so pictures, lists and styles come
// along), with the tab's body content plain: no wrapper content control, no
// title page, no page marker.

import { TAB_PREFIX, DIV_PREFIX, findSdts, parseTag } from "./docx.js";

export const MARKER_PREFIX = "_wta_";
const NS_W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

export function esc(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/** Splits a package at its <w:body>: { head, content, sectPr, tail }. */
export function splitBody(pkgXml) {
  const open = pkgXml.indexOf("<w:body>");
  const close = pkgXml.lastIndexOf("</w:body>");
  if (open < 0 || close < open) throw new Error("Word returned a document without a body.");
  const inner = pkgXml.slice(open + "<w:body>".length, close);
  // The body's own section properties are its last child. (Section breaks in the
  // text sit inside a paragraph, so they are never last; a tracked change nests a
  // sectPr inside the sectPr, hence the depth count.)
  let sectAt = inner.length;
  const end = inner.trimEnd().length;
  const re = /<w:sectPr\b[^>]*?(\/?)>|<\/w:sectPr>/g;
  let depth = 0;
  let start = -1;
  let m;
  while ((m = re.exec(inner))) {
    if (m[0] === "</w:sectPr>") {
      if (--depth === 0 && re.lastIndex === end) sectAt = start;
    } else if (m[1] === "/") {
      if (depth === 0 && re.lastIndex === end) sectAt = m.index;
    } else if (depth++ === 0) start = m.index;
  }
  return {
    head: pkgXml.slice(0, open + "<w:body>".length),
    content: inner.slice(0, sectAt),
    sectPr: inner.slice(sectAt),
    tail: pkgXml.slice(close),
  };
}

export function joinBody({ head, content, sectPr, tail }) {
  return head + content + sectPr + tail;
}

/** Removes the add-in's page markers (bookmarks named _wta_…). */
export function stripMarkers(xml) {
  const ids = new Set();
  let out = xml.replace(/<w:bookmarkStart\b[^>]*\/>/g, (tag) => {
    const name = (/w:name="([^"]*)"/.exec(tag) || [])[1] || "";
    if (!name.startsWith(MARKER_PREFIX)) return tag;
    const id = (/w:id="([^"]*)"/.exec(tag) || [])[1];
    if (id !== undefined) ids.add(id);
    return "";
  });
  if (ids.size) {
    out = out.replace(/<w:bookmarkEnd\b[^>]*\/>/g, (tag) => {
      const id = (/w:id="([^"]*)"/.exec(tag) || [])[1];
      return ids.has(id) ? "" : tag;
    });
  }
  return out;
}

/**
 * A short fingerprint of the text in a package's body (spaces, line breaks and
 * formatting ignored): the same text gives the same fingerprint. It recognises a
 * page put back by Undo without asking Word for the page's text, which takes
 * Word half a second and more on a long page.
 */
export function textSignature(pkgXml) {
  let content;
  try {
    content = splitBody(pkgXml).content;
  } catch (e) {
    content = pkgXml;
  }
  let h1 = 0x811c9dc5;
  let h2 = 0x2b992ddf;
  let n = 0;
  for (const m of content.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)) {
    const t = m[1];
    for (let i = 0; i < t.length; i++) {
      const c = t.charCodeAt(i);
      if (c <= 32 || c === 160) continue;
      h1 = Math.imul(h1 ^ c, 0x01000193);
      h2 = Math.imul(h2 ^ c, 0x5bd1e995) ^ (h2 >>> 15);
      n++;
    }
  }
  return `${n}:${(h1 >>> 0).toString(36)}${(h2 >>> 0).toString(36)}`;
}

// Word gives paragraphs new ids (w14:paraId, w:rsid...), refreshes fontKey GUIDs,
// updates zoom, and toggles proofState when content goes through it; they say nothing about the content.
const VOLATILE = / w14:(?:paraId|textId)="[^"]*"| w:rsid\w*="[^"]*"|<w:rsid w:val="[^"]*"\/>|<w:rsidRoot [^>]*\/>| w:fontKey="[^"]*"|<w:proofState\b[^>]*\/>|<w:zoom\b[^>]*\/>/g;

/** Normalizes line endings so XML read through DOMParser (\n) matches body.getOoxml() (\r\n). */
const normEol = (s) => (s.includes("\r") ? s.replace(/\r\n?/g, "\n") : s);

/** True when a package (or XML-escaped stored tab) carries embedded .odttf font binaries. */
export function hasEmbeddedFonts(xml) {
  return /\/word\/fonts\/|obfuscatedFont|(?:<|&lt;)w:embed(?:Regular|Bold|Italic|BoldItalic)\b/i.test(xml);
}

/**
 * Drops embedded font binaries from a body.getOoxml() package. When a document has
 * "Embed fonts in the file" enabled, Word duplicates all embedded .odttf fonts
 * (often 8-10 MB) into every body.getOoxml() call with fresh random fontKey GUIDs.
 * The host document already holds those fonts, so stored tabs only need the font
 * declarations in fontTable.xml, not the duplicated binaries or random fontKeys.
 */
export function stripEmbeddedFonts(pkgXml) {
  if (!hasEmbeddedFonts(pkgXml)) return pkgXml;
  return pkgXml
    .replace(/<pkg:part\b[^>]*?pkg:name="\/word\/fonts\/[^"]*"[^>]*>[\s\S]*?<\/pkg:part>/gi, "")
    .replace(/<pkg:part\b[^>]*?pkg:name="\/word\/_rels\/fontTable\.xml\.rels"[^>]*>[\s\S]*?<\/pkg:part>/gi, "")
    .replace(/<w:embed(?:Regular|Bold|Italic|BoldItalic)\b[^>]*\/>/g, "");
}

/** Is this the same stored content, apart from the ids Word renews on every round trip? */
export function sameStored(a, b) {
  if (a === b) return true;
  if (a == null || b == null) return false;
  return normEol(a).replace(VOLATILE, "") === normEol(b).replace(VOLATILE, "");
}

/**
 * What a page's package says about the add-in's marks on it, read from the XML
 * (cheaper than asking Word): page marker names, and content control tags.
 */
export function pageMarks(pkgXml) {
  const content = splitBody(pkgXml).content;
  const markers = [];
  for (const m of content.matchAll(/<w:bookmarkStart\b[^>]*?w:name="([^"]*)"/g)) {
    if (m[1].toLowerCase().startsWith(MARKER_PREFIX)) markers.push(m[1]);
  }
  return { markers, tags: findSdts(content).map((x) => x.tag) };
}

/**
 * Removes the add-in's own content controls from body XML: a tab keeps its
 * content, a title page goes. (Tabs pasted into a tab, and stored copies made
 * by older versions, which kept the wrapper.)
 */
export function unwrapOurs(xml) {
  for (let guard = 0; guard < 1000; guard++) {
    const s = findSdts(xml).find((x) => parseTag(x.tag));
    if (!s) return xml;
    const keep = parseTag(s.tag).kind === "tab" ? s.content : "";
    xml = xml.slice(0, s.start) + keep + xml.slice(s.end);
  }
  return xml;
}

// An empty paragraph (no runs; formatting only, no section break) at the very end.
const LAST_EMPTY_P = /<w:p\b[^>]*?(?:\/>|>(?:<w:pPr>(?:(?!<\/w:pPr>|<w:sectPr)[\s\S])*<\/w:pPr>)?<\/w:p>)\s*$/;

export function dropLastEmptyParagraph(content) {
  const m = LAST_EMPTY_P.exec(content);
  return m ? content.slice(0, m.index) : content;
}

/** A tab's content as stored: a package with plain body content, no duplicated embedded fonts. */
export function toStored(pkgXml) {
  const b = splitBody(normEol(stripEmbeddedFonts(pkgXml)));
  b.content = stripMarkers(unwrapOurs(b.content));
  return joinBody(b);
}

/**
 * Marks /word/settings.xml's proofing state clean in an OOXML package so
 * body.insertOoxml() does not trigger Word to synchronously re-run Grammar::CheckText
 * and SpellerCheck on every word of the tab on the main thread (which stalls
 * scrolling and typing for several seconds on long tabs). Newly typed edits still
 * dirty their paragraph and are spell/grammar-checked normally.
 */
export function withCleanProofState(pkgXml) {
  if (/<w:proofState\b[^>]*\/>/.test(pkgXml)) {
    return pkgXml.replace(/<w:proofState\b[^>]*\/>/, '<w:proofState w:spelling="clean" w:grammar="clean"/>');
  }
  if (/<w:zoom\b[^>]*\/>/.test(pkgXml)) {
    return pkgXml.replace(/<w:zoom\b[^>]*\/>/, '$&<w:proofState w:spelling="clean" w:grammar="clean"/>');
  }
  if (/<w:settings\b[^>]*[^/]>/.test(pkgXml)) {
    return pkgXml.replace(/<w:settings\b[^>]*[^/]>/, '$&<w:proofState w:spelling="clean" w:grammar="clean"/>');
  }
  return pkgXml;
}

/** The package as it goes onto the page in place of the whole body. */
export function forBody(stored) {
  const b = splitBody(stored);
  if (!/<w:p\b|<w:tbl\b/.test(b.content)) b.content = "<w:p/>";
  return withCleanProofState(joinBody(b));
}

export function dividerXml(id, name, first) {
  const br = `<w:r><w:br w:type="page"/></w:r>`;
  return `<w:sdt><w:sdtPr><w:alias w:val="${esc(name)}"/><w:tag w:val="${DIV_PREFIX}${id}:${first ? "f" : "n"}"/><w:lock w:val="contentLocked"/><w15:appearance w15:val="hidden"/></w:sdtPr><w:sdtContent>` +
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/><w:ind w:left="0" w:firstLine="0"/><w:jc w:val="left"/></w:pPr>${first ? "" : br}` +
    `<w:r><w:rPr><w:b w:val="0"/><w:i w:val="0"/><w:sz w:val="48"/><w:szCs w:val="48"/></w:rPr><w:t xml:space="preserve">${esc(name)}</w:t></w:r>${br}</w:p>` +
    `</w:sdtContent></w:sdt>`;
}

export function tabSdtXml(id, name, content) {
  return `<w:sdt><w:sdtPr><w:alias w:val="${esc(name)}"/><w:tag w:val="${TAB_PREFIX}${id}"/><w15:appearance w15:val="hidden"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
}

/**
 * A stored tab, ready to go onto the page with every tab ("Show all tabs"):
 * the tab's content inside its tab marker, after its title page (if any).
 * No section properties: the content goes into the document's own section.
 */
export function wrapped(stored, id, name, divider /* null | { first } */) {
  const b = splitBody(stored);
  // Word's getOoxml() always ends the body with one extra empty paragraph (on the
  // page it is merged away). Inside the marker it would be one more empty line
  // each time the tab goes back and forth, so it is dropped here.
  let content = dropLastEmptyParagraph(b.content);
  // A tab ends with a paragraph (Word needs one inside the marker).
  if (!/<w:p\b/.test(content) || /<\/w:tbl>\s*$/.test(content)) content += "<w:p/>";
  b.content = (divider ? dividerXml(id, name, divider.first) : "") + tabSdtXml(id, name, content);
  b.sectPr = "";
  if (!b.head.includes(`xmlns:w15=`)) b.head = b.head.replace("<w:document ", `<w:document xmlns:w15="${NS_W15}" `);
  return withCleanProofState(joinBody(b));
}

/**
 * With every tab on the page: content outside the tab markers (typed or pasted
 * between them, or before the first). Returns tab id -> stored content for each
 * tab that gets some: its own content followed by what comes after it (what comes
 * before the first tab goes to the first tab). Such a tab is stored in the whole
 * page's package, so pictures in the extra content come along.
 * @param {string} pagePkg  body.getOoxml() of the page
 * @param {Map<string,string>} content  tab id -> stored content (from its marker)
 */
export function outsideText(pagePkg, content) {
  const b = splitBody(pagePkg);
  const ours = [];
  for (const sd of findSdts(b.content)) {
    const info = parseTag(sd.tag);
    if (!info || ours.some((o) => sd.start >= o.start && sd.end <= o.end)) continue;
    // Only markers that stand between paragraphs split the page (Word can pull a
    // title page into a paragraph typed right before it; it then stays in that text).
    if (openParagraphs(b.content.slice(0, sd.start))) continue;
    ours.push({ ...sd, ...info });
  }
  const tabs = ours.filter((o) => o.kind === "tab");
  const out = new Map();
  if (!tabs.length) return out;
  const pre = new Map(); // before the first tab
  const post = new Map(); // after a tab, up to the next one
  let pos = 0;
  let owner = null;
  const take = (xml) => {
    const x = dropLastEmptyParagraph(xml);
    if (!/<w:(t|tbl|drawing|pict|object)\b/.test(x)) return; // nothing but empty paragraphs
    const [map, id] = owner ? [post, owner] : [pre, tabs[0].id];
    map.set(id, (map.get(id) || "") + x);
  };
  for (const o of ours) {
    take(b.content.slice(pos, o.start));
    pos = o.end;
    if (o.kind === "tab") owner = o.id;
  }
  take(b.content.slice(pos));
  for (const id of new Set([...pre.keys(), ...post.keys()])) {
    if (!content.has(id)) continue;
    const own = dropLastEmptyParagraph(splitBody(content.get(id)).content);
    out.set(id, toStored(joinBody({ ...b, content: (pre.get(id) || "") + own + (post.get(id) || "") + "<w:p/>" })));
  }
  return out;
}

// How many paragraphs are open at the end of this XML (0 = between paragraphs).
function openParagraphs(xml) {
  const opens = (xml.match(/<w:p(?=[\s>])[^>]*[^/]>|<w:p>/g) || []).length;
  return opens - (xml.match(/<\/w:p>/g) || []).length;
}

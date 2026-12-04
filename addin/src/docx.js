// Turns a full .docx (as produced by Word) into an export:
//  - "all":  every tab, each starting with its title page, no tab markers left behind
//  - a tab id: only that tab's content, no title page
// Works on the raw document.xml text, so it runs in the browser and in Node tests.


export const TAB_PREFIX = "wta:tab:";
export const DIV_PREFIX = "wta:div:";

/** Find every <w:sdt> element (content control) and its tag, including nested ones. */
export function findSdts(xml) {
  const re = /<w:sdt(?=[\s>])[^>]*>|<\/w:sdt>/g;
  const stack = [];
  const out = [];
  let m;
  while ((m = re.exec(xml))) {
    if (m[0] === "</w:sdt>") {
      const open = stack.pop();
      if (!open) continue;
      const end = m.index + m[0].length;
      const inner = xml.slice(open.start, end);
      const tag = (inner.match(/<w:sdtPr>[\s\S]*?<w:tag w:val="([^"]*)"/) || [])[1] || "";
      const cStart = inner.indexOf("<w:sdtContent>");
      const cEnd = inner.lastIndexOf("</w:sdtContent>");
      out.push({
        start: open.start,
        end,
        depth: stack.length,
        tag: decodeXml(tag),
        content: cStart >= 0 && cEnd > cStart ? inner.slice(cStart + "<w:sdtContent>".length, cEnd) : "",
      });
    } else {
      stack.push({ start: m.index });
    }
  }
  return out.sort((a, b) => a.start - b.start);
}

function decodeXml(s) {
  return s.replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
}

export function parseTag(tag) {
  if (tag.startsWith(TAB_PREFIX)) return { kind: "tab", id: tag.slice(TAB_PREFIX.length) };
  if (tag.startsWith(DIV_PREFIX)) return { kind: "div", id: tag.slice(DIV_PREFIX.length).split(":")[0] };
  return null;
}

// The add-in's page markers: bookmarks named _wta_<tab id>.
function stripPageMarkers(xml) {
  const ids = new Set();
  const out = xml.replace(/<w:bookmarkStart\b[^>]*\/>/g, (tag) => {
    if (!/w:name="_wta_/.test(tag)) return tag;
    ids.add((/w:id="([^"]*)"/.exec(tag) || [])[1]);
    return "";
  });
  return ids.size ? out.replace(/<w:bookmarkEnd\b[^>]*\/>/g, (tag) => (ids.has((/w:id="([^"]*)"/.exec(tag) || [])[1]) ? "" : tag)) : out;
}

function stripVanish(xml) {
  return xml.replace(/<w:vanish\/>|<w:vanish w:val="(true|1|on)"\/>/g, "");
}

/**
 * Rewrites document.xml for an export.
 * @param {string} xml  word/document.xml
 * @param {"all"|"page"|string} which  "all", "page" (one tab is on the page: keep
 *   everything, without markers), or the id of one tab
 */
export function rewriteDocumentXml(xml, which) {
  // Only touch our own outermost markers; anything the user made stays as it is.
  const ours = [];
  for (const s of findSdts(xml)) {
    const info = parseTag(s.tag);
    if (!info) continue;
    if (ours.some((o) => s.start >= o.start && s.end <= o.end)) continue;
    ours.push({ ...s, ...info });
  }
  const tabCount = ours.filter((o) => o.kind === "tab").length;
  let result = "";
  let pos = 0;
  for (const o of ours) {
    result += xml.slice(pos, o.start);
    pos = o.end;
    let keep = "";
    const content = o.content;
    if (which === "page") {
      if (o.kind === "tab") keep = stripVanish(content);
    } else if (which === "all") {
      // Title pages only make sense when there is more than one tab.
      if (o.kind === "tab") keep = stripVanish(content);
      else if (tabCount > 1) keep = stripVanish(o.content);
    } else if (o.kind === "tab" && o.id === which) {
      keep = stripVanish(content);
    }
    result += keep;
  }
  result += xml.slice(pos);
  return stripPageMarkers(result);
}

/**
 * Remove the add-in's own parts so exports are plain documents: the task pane /
 * settings parts, and the custom XML parts that hold the tab list and stored tabs.
 */
export async function cleanPackage(zip) {
  const names = Object.keys(zip.files);
  for (const n of names) {
    if (/^word\/webextensions\//i.test(n)) zip.remove(n);
  }
  const ours = [];
  for (const n of names) {
    const m = n.match(/^customXml\/item(\d+)\.xml$/i);
    if (!m) continue;
    const head = (await zip.file(n).async("string")).slice(0, 400);
    if (/urn:wordtabadditions:/.test(head)) ours.push(m[1]);
  }
  for (const i of ours) {
    zip.remove(`customXml/item${i}.xml`);
    zip.remove(`customXml/itemProps${i}.xml`);
    zip.remove(`customXml/_rels/item${i}.xml.rels`);
  }
  if (ours.length) {
    const re = new RegExp(`<Relationship\\b[^>]*Target="[^"]*customXml/item(${ours.join("|")})\\.xml"[^>]*/>`, "gi");
    const f = zip.file("word/_rels/document.xml.rels");
    if (f) zip.file("word/_rels/document.xml.rels", (await f.async("string")).replace(re, ""));
    const ct = zip.file("[Content_Types].xml");
    if (ct) {
      const re2 = new RegExp(`<Override\\b[^>]*PartName="/customXml/itemProps(${ours.join("|")})\\.xml"[^>]*/>`, "gi");
      zip.file("[Content_Types].xml", (await ct.async("string")).replace(re2, ""));
    }
  }
  for (const relsPath of ["_rels/.rels", "word/_rels/document.xml.rels"]) {
    const f = zip.file(relsPath);
    if (!f) continue;
    const rels = await f.async("string");
    zip.file(relsPath, rels.replace(/<Relationship\b[^>]*webextension[^>]*\/>/gi, ""));
  }
  const ct = zip.file("[Content_Types].xml");
  if (ct) {
    const types = await ct.async("string");
    zip.file("[Content_Types].xml", types.replace(/<Override\b[^>]*PartName="\/word\/webextensions\/[^"]*"[^>]*\/>/gi, ""));
  }
}

/**
 * @param {Uint8Array} bytes  the full .docx
 * @param {"all"|string} which
 * @param {any} JSZip  the JSZip constructor
 * @returns {Promise<Uint8Array>}
 */
export async function buildExportDocx(bytes, which, JSZip) {
  const zip = await JSZip.loadAsync(bytes);
  const main = zip.file("word/document.xml");
  if (!main) throw new Error("This file does not look like a Word document.");
  const xml = await main.async("string");
  zip.file("word/document.xml", rewriteDocumentXml(xml, which));
  await cleanPackage(zip);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

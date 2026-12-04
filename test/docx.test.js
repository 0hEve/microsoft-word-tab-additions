import { test } from "node:test";
import assert from "node:assert/strict";
import JSZip from "jszip";
import { findSdts, rewriteDocumentXml, buildExportDocx } from "../addin/src/docx.js";

const div = (id, name, first, hidden) =>
  `<w:sdt><w:sdtPr><w:alias w:val="${name}"/><w:tag w:val="wta:div:${id}:${first ? "f" : "n"}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:rPr>${hidden ? "<w:vanish/>" : ""}</w:rPr><w:t>${name}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
const tab = (id, text, hidden, inner = "") =>
  `<w:sdt><w:sdtPr><w:alias w:val="x"/><w:tag w:val="wta:tab:${id}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:rPr>${hidden ? "<w:vanish/>" : ""}</w:rPr><w:t>${text}</w:t></w:r></w:p>${inner}</w:sdtContent></w:sdt>`;
const userCc = `<w:sdt><w:sdtPr><w:tag w:val="mine"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>user control</w:t></w:r></w:p></w:sdtContent></w:sdt>`;

const body = (inner) => `<w:document><w:body>${inner}<w:p/><w:sectPr/></w:body></w:document>`;
const doc = body(div("a", "Alpha", true, true) + tab("a", "alpha text", true) + div("b", "Beta", false, true) + tab("b", "beta text", false, userCc) + div("c", "Gamma", false, true) + tab("c", "gamma text", true));

test("finds nested content controls", () => {
  const tags = findSdts(doc).map((s) => s.tag);
  assert.deepEqual(tags, ["wta:div:a:f", "wta:tab:a", "wta:div:b:n", "wta:tab:b", "mine", "wta:div:c:n", "wta:tab:c"]);
});

test("single tab export keeps only that tab, without its title page", () => {
  const out = rewriteDocumentXml(doc, "b");
  assert.match(out, /beta text/);
  assert.match(out, /user control/);
  assert.doesNotMatch(out, /alpha text|gamma text|Alpha|Beta<|Gamma/);
  assert.doesNotMatch(out, /wta:/);
  assert.match(out, /<w:sectPr\/>/);
});

test("single export of a hidden tab makes its text visible", () => {
  const out = rewriteDocumentXml(doc, "c");
  assert.match(out, /gamma text/);
  assert.doesNotMatch(out, /<w:vanish\/>/);
});

test("all-tabs export keeps every tab and title page, visible, in order", () => {
  const out = rewriteDocumentXml(doc, "all");
  const order = ["Alpha", "alpha text", "Beta", "beta text", "user control", "Gamma", "gamma text"].map((s) => out.indexOf(s));
  assert.ok(order.every((v, i) => v >= 0 && (i === 0 || v > order[i - 1])), "content in order");
  assert.doesNotMatch(out, /<w:vanish\/>/);
  assert.doesNotMatch(out, /wta:/);
  assert.match(out, /<w:tag w:val="mine"\/>/, "user's own controls stay");
});

test("all-tabs export of a one-tab document has no title page", () => {
  const one = body(div("a", "Only", true, true) + tab("a", "only text", false));
  const out = rewriteDocumentXml(one, "all");
  assert.match(out, /only text/);
  assert.doesNotMatch(out, /Only</);
});

test("builds a real .docx and drops add-in parts", async () => {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<Types><Override PartName="/word/webextensions/webextension1.xml" ContentType="x"/><Override PartName="/word/document.xml" ContentType="y"/></Types>`);
  zip.file("_rels/.rels", `<Relationships><Relationship Id="r1" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="word/webextensions/taskpanes.xml"/><Relationship Id="r2" Type="officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/document.xml", doc);
  zip.file("word/webextensions/taskpanes.xml", "<x/>");
  const bytes = await zip.generateAsync({ type: "uint8array" });
  const out = await JSZip.loadAsync(await buildExportDocx(bytes, "a", JSZip));
  assert.equal(out.file("word/webextensions/taskpanes.xml"), null);
  assert.doesNotMatch(await out.file("_rels/.rels").async("string"), /webextension/);
  assert.doesNotMatch(await out.file("[Content_Types].xml").async("string"), /webextension/);
  assert.match(await out.file("word/document.xml").async("string"), /alpha text/);
});

test("exports drop the add-in's stored tabs and tab list, keep other custom XML", async () => {
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<Types><Override PartName="/customXml/itemProps1.xml" ContentType="p"/><Override PartName="/customXml/itemProps2.xml" ContentType="p"/><Override PartName="/word/document.xml" ContentType="y"/></Types>`);
  zip.file("_rels/.rels", `<Relationships><Relationship Id="r2" Type="officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/_rels/document.xml.rels", `<Relationships><Relationship Id="c1" Type="customXml" Target="../customXml/item1.xml"/><Relationship Id="c2" Type="customXml" Target="../customXml/item2.xml"/></Relationships>`);
  zip.file("word/document.xml", doc);
  zip.file("customXml/item1.xml", `<tabs xmlns="urn:wordtabadditions:index:1"><t id="a" name="A"/></tabs>`);
  zip.file("customXml/itemProps1.xml", "<p/>");
  zip.file("customXml/_rels/item1.xml.rels", "<r/>");
  zip.file("customXml/item2.xml", `<other xmlns="urn:someone-else"/>`);
  zip.file("customXml/itemProps2.xml", "<p/>");
  const out = await JSZip.loadAsync(await buildExportDocx(await zip.generateAsync({ type: "uint8array" }), "all", JSZip));
  assert.equal(out.file("customXml/item1.xml"), null);
  assert.equal(out.file("customXml/itemProps1.xml"), null);
  assert.equal(out.file("customXml/_rels/item1.xml.rels"), null);
  assert.ok(out.file("customXml/item2.xml"), "someone else's part stays");
  const rels = await out.file("word/_rels/document.xml.rels").async("string");
  assert.doesNotMatch(rels, /item1\.xml/);
  assert.match(rels, /item2\.xml/);
  const types = await out.file("[Content_Types].xml").async("string");
  assert.doesNotMatch(types, /itemProps1/);
  assert.match(types, /itemProps2/);
});

test("page export keeps the tab's content and drops page markers and stray title pages", () => {
  const xml = body(`<w:p><w:bookmarkStart w:id="3" w:name="_wta_abc"/><w:bookmarkEnd w:id="3"/><w:bookmarkStart w:id="4" w:name="keep"/><w:r><w:t>page text</w:t></w:r><w:bookmarkEnd w:id="4"/></w:p>` + div("x", "Pasted title", false, false) + tab("x", "pasted tab", false));
  const out = rewriteDocumentXml(xml, "page");
  assert.match(out, /page text/);
  assert.match(out, /pasted tab/);
  assert.match(out, /w:name="keep"/);
  assert.doesNotMatch(out, /_wta_|wta:|Pasted title/);
});

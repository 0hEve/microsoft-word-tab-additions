import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import { splitBody, joinBody, stripMarkers, unwrapOurs, toStored, forBody, wrapped, dropLastEmptyParagraph, stripEmbeddedFonts, hasEmbeddedFonts, sameStored, withCleanProofState } from "../addin/src/ooxml.js";
import { findSdts } from "../addin/src/docx.js";

// A real package from Word for Mac's body.getOoxml(): two paragraphs, a table,
// and a page marker bookmark (_wta_abc) at the start.
const sample = fs.readFileSync(new URL("./fixtures/body-ooxml.xml", import.meta.url), "utf8");

test("splits a Word package at the body and puts it back together", () => {
  const b = splitBody(sample);
  assert.match(b.content, /^<w:p /);
  assert.match(b.sectPr, /^<w:sectPr [\s\S]*<\/w:sectPr>$/);
  assert.equal(joinBody(b), sample);
});

test("a section break inside the text is not the body's section", () => {
  const pkg = `<w:document><w:body><w:p><w:pPr><w:sectPr><w:pgSz/></w:sectPr></w:pPr></w:p><w:p/><w:sectPr><w:sectPrChange><w:sectPr/></w:sectPrChange></w:sectPr></w:body></w:document>`;
  const b = splitBody(pkg);
  assert.equal(b.content, "<w:p><w:pPr><w:sectPr><w:pgSz/></w:sectPr></w:pPr></w:p><w:p/>");
  assert.equal(b.sectPr, "<w:sectPr><w:sectPrChange><w:sectPr/></w:sectPrChange></w:sectPr>");
  const noSect = splitBody(`<w:document><w:body><w:p/></w:body></w:document>`);
  assert.equal(noSect.content, "<w:p/>");
  assert.equal(noSect.sectPr, "");
});

test("removes page markers but keeps the user's bookmarks", () => {
  const xml = `<w:p><w:bookmarkStart w:id="0" w:name="_wta_abc"/><w:bookmarkEnd w:id="0"/><w:bookmarkStart w:id="1" w:name="mine"/><w:r><w:t>x</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`;
  assert.equal(stripMarkers(xml), `<w:p><w:bookmarkStart w:id="1" w:name="mine"/><w:r><w:t>x</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>`);
  assert.doesNotMatch(toStored(sample), /_wta_/);
});

test("unwraps tab markers, drops title pages, keeps the user's content controls", () => {
  const xml =
    `<w:sdt><w:sdtPr><w:tag w:val="wta:div:a:f"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Title</w:t></w:r></w:p></w:sdtContent></w:sdt>` +
    `<w:sdt><w:sdtPr><w:tag w:val="wta:tab:a"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>one</w:t></w:r></w:p>` +
    `<w:sdt><w:sdtPr><w:tag w:val="mine"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>` +
    `<w:sdt><w:sdtPr><w:tag w:val="wta:tab:b"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>pasted</w:t></w:r></w:p></w:sdtContent></w:sdt>` +
    `</w:sdtContent></w:sdt>`;
  const out = unwrapOurs(xml);
  assert.doesNotMatch(out, /wta:|Title/);
  assert.match(out, /one[\s\S]*mine[\s\S]*pasted/);
});

test("wraps a stored tab for the all-tabs page, without section properties", () => {
  const stored = toStored(sample);
  const w = wrapped(stored, "abc", "Notes & more", { first: false });
  const b = splitBody(w);
  assert.equal(b.sectPr, "");
  const sdts = findSdts(b.content).map((s) => s.tag);
  assert.deepEqual(sdts, ["wta:div:abc:n", "wta:tab:abc"]);
  assert.match(b.content, /Notes &amp; more/);
  assert.match(b.content, /Hello bold[\s\S]*<w:tbl>[\s\S]*<\/w:tbl>/);
  // The package keeps its other parts (styles, theme...).
  assert.equal(w.length > 40000, true);
  // No title page for the first tab of a single-tab page.
  assert.deepEqual(findSdts(splitBody(wrapped(stored, "abc", "x", null)).content).map((s) => s.tag), ["wta:tab:abc"]);
});

test("an empty tab still gets a paragraph", () => {
  const empty = `<w:document><w:body><w:sectPr/></w:body></w:document>`;
  assert.equal(splitBody(forBody(empty)).content, "<w:p/>");
  assert.match(splitBody(wrapped(empty, "x", "X", null)).content, /<w:sdtContent><w:p\/><\/w:sdtContent>/);
});

test("drops only the extra empty paragraph Word adds at the end, never a section break or text", () => {
  assert.equal(dropLastEmptyParagraph(`<w:p><w:r><w:t>a</w:t></w:r></w:p><w:p w14:paraId="1"/>`), `<w:p><w:r><w:t>a</w:t></w:r></w:p>`);
  assert.equal(dropLastEmptyParagraph(`<w:p/><w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>`), `<w:p/>`);
  const sect = `<w:p><w:pPr><w:sectPr/></w:pPr></w:p>`;
  assert.equal(dropLastEmptyParagraph(sect), sect);
  const text = `<w:p><w:r><w:t>a</w:t></w:r></w:p>`;
  assert.equal(dropLastEmptyParagraph(text), text);
});

test("text outside the tab markers goes with the tab before it (or the first tab)", async () => {
  const { outsideText } = await import("../addin/src/ooxml.js");
  const p = (t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const sdt = (tag, inner) => `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const doc = (inner) => `<w:document><w:body>${inner}<w:sectPr/></w:body></w:document>`;
  const page = doc(p("before all") + sdt("wta:div:a:f", p("A")) + sdt("wta:tab:a", p("a text")) + p("typed between") + sdt("wta:div:b:n", p("B")) + sdt("wta:tab:b", p("b text")) + "<w:p/>");
  const content = new Map([
    ["a", doc(p("a text") + "<w:p/>")],
    ["b", doc(p("b text") + "<w:p/>")],
  ]);
  const out = outsideText(page, content);
  assert.deepEqual([...out.keys()], ["a"]);
  const a = splitBody(out.get("a")).content;
  assert.match(a, /before all[\s\S]*a text[\s\S]*typed between/);
  assert.doesNotMatch(a, /wta:|>A<|>B</);
  // Nothing outside (only the empty last paragraph): nothing to add.
  assert.equal(outsideText(doc(sdt("wta:tab:a", p("a text")) + "<w:p/>"), content).size, 0);
});

test("a title page pulled into a paragraph does not split the page", async () => {
  const { outsideText } = await import("../addin/src/ooxml.js");
  const p = (t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const doc = (inner) => `<w:document><w:body>${inner}<w:sectPr/></w:body></w:document>`;
  const inlineDiv = `<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:sdt><w:sdtPr><w:tag w:val="wta:div:a:f"/></w:sdtPr><w:sdtContent><w:r><w:t>A</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
  const page = doc(p("typed before") + inlineDiv + `<w:sdt><w:sdtPr><w:tag w:val="wta:tab:a"/></w:sdtPr><w:sdtContent>${p("a text")}</w:sdtContent></w:sdt>` + p("after"));
  const out = outsideText(page, new Map([["a", doc(p("a text") + "<w:p/>")]]));
  const a = splitBody(out.get("a")).content;
  // Whole paragraphs only: as many opened as closed.
  assert.equal((a.match(/<w:p>|<w:p [^>]*[^/]>/g) || []).length, (a.match(/<\/w:p>/g) || []).length);
  assert.match(a, /typed before[\s\S]*a text[\s\S]*after/);
  assert.doesNotMatch(a, /wta:/);
});

test("a picture between tabs (no text) is kept with the tab before it", async () => {
  const { outsideText } = await import("../addin/src/ooxml.js");
  const p = (t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const doc = (inner) => `<w:document><w:body>${inner}<w:sectPr/></w:body></w:document>`;
  const tab = (id, inner) => `<w:sdt><w:sdtPr><w:tag w:val="wta:tab:${id}"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
  const pic = `<w:p><w:r><w:drawing><wp:inline/></w:drawing></w:r></w:p>`;
  const out = outsideText(doc(tab("a", p("a")) + pic + tab("b", p("b")) + "<w:p/>"), new Map([["a", doc(p("a") + "<w:p/>")], ["b", doc(p("b") + "<w:p/>")]]));
  assert.deepEqual([...out.keys()], ["a"]);
  assert.match(splitBody(out.get("a")).content, /a<\/w:t>[\s\S]*<w:drawing>/);
});

test("reads the page's markers and content control tags from its XML", async () => {
  const { pageMarks } = await import("../addin/src/ooxml.js");
  const r = pageMarks(sample);
  assert.deepEqual(r.markers, ["_wta_abc"]);
  assert.deepEqual(r.tags, []);
  const xml = `<w:document><w:body><w:p><w:bookmarkStart w:id="1" w:name="_WTA_Up"/><w:bookmarkEnd w:id="1"/><w:bookmarkStart w:id="2" w:name="mine"/><w:bookmarkEnd w:id="2"/></w:p><w:sdt><w:sdtPr><w:tag w:val="wta:tab:x"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt><w:sectPr/></w:body></w:document>`;
  assert.deepEqual(pageMarks(xml), { markers: ["_WTA_Up"], tags: ["wta:tab:x"] });
});

test("a text fingerprint ignores how Word splits runs, spaces and line breaks", async () => {
  const { textSignature } = await import("../addin/src/ooxml.js");
  const doc = (body) => `<w:document><w:body>${body}<w:sectPr/></w:body></w:document>`;
  const a = textSignature(doc(`<w:p><w:r><w:t>Hello world</w:t></w:r></w:p><w:p/>`));
  const b = textSignature(doc(`<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Hello</w:t></w:r><w:r><w:t xml:space="preserve"> world</w:t></w:r></w:p>`));
  assert.equal(a, b);
  assert.notEqual(a, textSignature(doc(`<w:p><w:r><w:t>Hello word</w:t></w:r></w:p>`)));
  assert.equal(textSignature(doc(`<w:p><w:r><w:tab/></w:r></w:p>`)), textSignature(doc(`<w:p/>`)));
});

test("strips duplicated embedded font binaries and random fontKeys while keeping font declarations", () => {
  const withFonts =
    `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">\r\n` +
    `<pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document><w:body><w:p><w:r><w:t>Keep me</w:t></w:r></w:p><w:sectPr/></w:body></w:document></pkg:xmlData></pkg:part>\r\n` +
    `<pkg:part pkg:name="/word/fontTable.xml"><pkg:xmlData><w:fonts><w:font w:name="Times New Roman"><w:family w:val="roman"/><w:embedRegular r:id="rId1" w:fontKey="{1111-AAAA}"/><w:embedBold r:id="rId2" w:fontKey="{2222-BBBB}"/></w:font></w:fonts></pkg:xmlData></pkg:part>\r\n` +
    `<pkg:part pkg:name="/word/_rels/fontTable.xml.rels"><pkg:xmlData><Relationships><Relationship Id="rId1" Target="fonts/font1.odttf"/></Relationships></pkg:xmlData></pkg:part>\r\n` +
    `<pkg:part pkg:name="/word/fonts/font1.odttf" pkg:contentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"><pkg:binaryData>AAAAABBBBB</pkg:binaryData></pkg:part>\r\n` +
    `</pkg:package>`;
  assert.equal(hasEmbeddedFonts(withFonts), true);
  const slim = toStored(withFonts);
  assert.equal(hasEmbeddedFonts(slim), false);
  assert.doesNotMatch(slim, /odttf|fontTable\.xml\.rels|w:embedRegular|w:embedBold|w:fontKey/);
  assert.match(slim, /w:name="Times New Roman"/, "font declaration stays");
  assert.match(slim, /Keep me/, "body content stays");
  assert.doesNotMatch(slim, /\r/, "line endings normalized to \\n");
  assert.equal(stripEmbeddedFonts(sample), sample, "packages without embedded fonts are untouched");
});

test("sameStored ignores CRLF vs LF line-ending differences, renewed fontKeys, proofState, and zoom", () => {
  const a = `<pkg:package>\r\n<w:p w14:paraId="1"><w:r><w:t>Hi</w:t></w:r></w:p>\r\n<w:zoom w:percent="100"/><w:proofState w:grammar="clean"/><w:embedRegular r:id="rId1" w:fontKey="{AAAA}"/>\r\n</pkg:package>`;
  const b = `<pkg:package>\n<w:p w14:paraId="2"><w:r><w:t>Hi</w:t></w:r></w:p>\n<w:zoom w:percent="137"/><w:proofState w:spelling="clean" w:grammar="clean"/><w:embedRegular r:id="rId1" w:fontKey="{BBBB}"/>\n</pkg:package>`;
  assert.equal(sameStored(a, b), true);
  assert.equal(sameStored(a, b.replace("Hi", "Bye")), false);
});

test("forBody and withCleanProofState mark settings.xml proofing clean to avoid post-switch proofing storms", () => {
  const noProof = `<pkg:package><pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document><w:body><w:p><w:r><w:t>Hi</w:t></w:r></w:p><w:sectPr/></w:body></w:document></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/settings.xml"><pkg:xmlData><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:zoom w:percent="137"/><w:defaultTabStop w:val="720"/></w:settings></pkg:xmlData></pkg:part></pkg:package>`;
  const out = forBody(noProof);
  assert.match(out, /<w:zoom w:percent="137"\/><w:proofState w:spelling="clean" w:grammar="clean"\/>/);

  const partialProof = noProof.replace('<w:zoom w:percent="137"/>', '<w:proofState w:grammar="clean"/>');
  assert.match(withCleanProofState(partialProof), /<w:proofState w:spelling="clean" w:grammar="clean"\/>/);
  assert.equal((withCleanProofState(partialProof).match(/<w:proofState\b/g) || []).length, 1);

  const noZoom = noProof.replace('<w:zoom w:percent="137"/>', "");
  assert.match(withCleanProofState(noZoom), /<w:settings[^>]*><w:proofState w:spelling="clean" w:grammar="clean"\/>/);

  // Real fixture from Word also gets marked clean without corrupting body XML.
  assert.match(forBody(toStored(sample)), /<w:proofState w:spelling="clean" w:grammar="clean"\/>/);
});

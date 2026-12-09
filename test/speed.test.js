// Speed of tab actions, counted in round trips to Word (each costs 30-200 ms in
// Word for Mac, almost whatever it carries), with the panel's real backend
// running against a fake Word (test/fake-word.js). Also checks that the quick
// way never loses content: when Word's Undo changed the page unnoticed, when Word
// stops halfway, and when the panel stops before it has stored everything.
//
// Timings in real Word: npm run bench (see README).
import { test } from "node:test";
import assert from "node:assert/strict";
import { createFakeWord, MiniDOMParser, para } from "./fake-word.js";
import { createWordBackend } from "../addin/src/backend.js";
import { INDEX_NS, STORE_NS, parseIndex, parseStore } from "../addin/src/word.js";

globalThis.DOMParser = MiniDOMParser;

/** A document with one tab's worth of text, the panel loaded, and Word's round trips counted from here. */
async function setup(text = ["Alpha text"]) {
  const fake = createFakeWord({ content: text.map(para).join("") });
  globalThis.Word = fake.Word;
  globalThis.Office = fake.Office;
  const api = createWordBackend();
  const snap = await api.load();
  await api.idle();
  const counted = async (fn) => {
    const before = fake.state.syncs;
    const r = await fn();
    const blocking = fake.state.syncs - before;
    await api.idle();
    return { r, blocking, total: fake.state.syncs - before };
  };
  return { fake, api, first: snap.tabs[0].id, counted };
}

const index = (fake) => {
  const xml = [...fake.state.parts.values()].find((x) => x.includes(INDEX_NS));
  return parseIndex(xml);
};
const stored = (fake, id) => {
  const xml = [...fake.state.parts.values()].find((x) => x.includes(`xmlns="${STORE_NS}${id}"`));
  return xml ? parseStore(xml).stored : null;
};
// Typing at the end of the page (into its empty paragraph, if that is all there is).
const typeInPage = (fake, text) => {
  if (fake.text() === "") fake.state.content = fake.state.content.replace(/<w:p\/>$/, "");
  fake.state.content += para(text);
};

test("adding a tab: one round trip to Word, then everything is stored", async () => {
  const { fake, api, first, counted } = await setup();
  typeInPage(fake, "typed in tab 1");
  const { r, blocking, total } = await counted(() => api.add("Tab 2", "t2"));
  assert.equal(blocking, 1, "the user waits for one round trip");
  assert.equal(total, 2, "the stored copies and the list follow in one more");
  assert.deepEqual(r.tabs.map((t) => t.name), ["Tab 1", "Tab 2"]);
  assert.equal(r.activeId, "t2");
  assert.equal(fake.text(), "", "the new tab is on the page");
  assert.deepEqual(fake.bookmarkNames(), ["_wta_t2"]);
  assert.equal(fake.state.selection, "Start", "the cursor is in the new tab");
  assert.match(stored(fake, first), /typed in tab 1/, "the tab that left is stored with its edits");
  assert.ok(stored(fake, "t2") !== null, "the new tab has a stored copy too (Undo can take it off the page)");
  const idx = index(fake);
  assert.deepEqual(idx.list.map((e) => e.id), [first, "t2"]);
  assert.equal(idx.shown, "t2");
});

test("switching tabs: one round trip, and an unchanged tab is not stored again", async () => {
  const { fake, api, first, counted } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  typeInPage(fake, "beta");

  let c = await counted(() => api.select(first));
  assert.equal(c.blocking, 1);
  assert.equal(fake.text(), "Alpha text");
  assert.match(stored(fake, "t2"), /beta/);

  const partOf = (id) => [...fake.state.parts].find(([, x]) => x.includes(`xmlns="${STORE_NS}${id}"`))[0];
  const before = partOf(first);
  c = await counted(() => api.select("t2"));
  assert.equal(c.blocking, 1);
  assert.equal(c.total, 1, "no post-switch Word.run when leaving an unchanged tab");
  assert.equal(fake.text(), "beta");
  assert.equal(partOf(first), before, "Tab 1 did not change, so its stored copy is not written again");
  assert.equal(index(fake).shown, "t2", "the list says which tab is on the page");
});

test("rename, move and deleting another tab: no waiting on Word at all", async () => {
  const { fake, api, first, counted } = await setup();
  await api.add("Tab 2", "t2");
  await api.add("Tab 3", "t3");
  await api.idle();

  let c = await counted(() => api.rename(first, "Intro"));
  assert.equal(c.blocking, 0);
  assert.equal(c.total, 1);
  assert.deepEqual(index(fake).list.map((e) => e.name), ["Intro", "Tab 2", "Tab 3"]);

  c = await counted(() => api.move("t3", 0));
  assert.equal(c.blocking, 0);
  assert.deepEqual(index(fake).list.map((e) => e.id), ["t3", first, "t2"]);

  c = await counted(() => api.remove("t2"));
  assert.equal(c.blocking, 0);
  assert.deepEqual(index(fake).list.map((e) => e.id), ["t3", first]);
  assert.equal(stored(fake, "t2"), null, "its stored copy is gone");
  assert.equal(fake.text(), "", "the page (Tab 3) is untouched");
});

test("duplicate and delete the tab on the page: one round trip each", async () => {
  const { fake, api, first, counted } = await setup(["Alpha text", "second line"]);
  let c = await counted(() => api.duplicate(first, "Copy of Tab 1", "cp"));
  assert.equal(c.blocking, 1);
  assert.equal(fake.text(), "Alpha text\rsecond line", "the copy shows the same text");
  assert.deepEqual(fake.bookmarkNames(), ["_wta_cp"]);
  assert.match(stored(fake, "cp"), /second line/);
  assert.match(stored(fake, first), /second line/);

  typeInPage(fake, "only in the copy");
  c = await counted(() => api.remove("cp"));
  assert.equal(c.blocking, 1);
  assert.equal(fake.text(), "Alpha text\rsecond line", "the tab next to it shows");
  assert.deepEqual(index(fake).list.map((e) => e.id), [first]);
  assert.equal(stored(fake, "cp"), null);
});

test("Undo in Word that the panel hasn't noticed yet: the quick way backs out, nothing is lost", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  typeInPage(fake, "beta");
  await api.select(first);
  await api.idle();
  // Word's Undo puts Tab 2's page back (content and marker), and the panel
  // hasn't looked yet. Then the user clicks Tab 2.
  fake.state.content = `<w:bookmarkStart w:id="900" w:name="_wta_t2"/><w:bookmarkEnd w:id="900"/>` + para("beta") + para("typed after undo");
  const snap = await api.select("t2");
  await api.idle();
  assert.equal(snap.activeId, "t2");
  assert.equal(fake.text(), "beta\rtyped after undo", "Tab 2's page, with what was typed after Undo");
  await api.select(first);
  await api.idle();
  assert.equal(fake.text(), "Alpha text");
  assert.match(stored(fake, "t2"), /typed after undo/);
});

test("Word stops halfway through a switch: the page is put back", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  typeInPage(fake, "beta");
  let failed = false;
  fake.state.failOn = (name) => {
    if (name !== "Body.insertOoxml" || failed) return false;
    failed = true; // only the first insert, after the page was cleared
    return true;
  };
  await assert.rejects(() => api.select(first));
  await api.idle();
  assert.equal(fake.text(), "beta", "Tab 2 is back on the page, with its edits");
  fake.state.failOn = null;
  await api.select(first);
  await api.idle();
  assert.equal(fake.text(), "Alpha text");
  assert.match(stored(fake, "t2"), /beta/);
});

test("the panel stops before storing: opening it again finds the new tab and keeps the others", async () => {
  const { fake, api, first } = await setup();
  await api.select(first); // nothing to do
  await api.idle();
  // Storing the copies after the switch fails (the panel or Word went away).
  const storing = (name, xml) => name === "CustomXmlPartCollection.add" && xml.includes(STORE_NS);
  fake.state.failOn = storing;
  await api.add("Tab 2", "t2");
  await api.idle();
  fake.state.failOn = null;
  assert.deepEqual(fake.bookmarkNames(), ["_wta_t2"]);

  // A new panel (no memory of the session) opens the document.
  const again = createWordBackend();
  const snap = await again.load();
  await again.idle();
  assert.deepEqual(new Set(snap.tabs.map((t) => t.id)), new Set([first, "t2"]), "both tabs are there");
  assert.equal(snap.activeId, "t2", "the page is the new tab, not taken for Tab 1");
  assert.equal(fake.text(), "", "the new tab's page was not replaced");
});

test("a failed write is retried with the next change", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  typeInPage(fake, "beta edits");
  const errors = [];
  api.onLaterError((e) => errors.push(e));
  fake.state.failOn = (name, xml) => name === "CustomXmlPartCollection.add" && xml.includes(STORE_NS);
  await api.select(first); // the page switches; storing Tab 2 fails
  await api.idle();
  assert.equal(errors.length, 1, "the panel is told, so it can say so");
  assert.equal(fake.text(), "Alpha text");
  assert.doesNotMatch(stored(fake, "t2") || "", /beta edits/);
  fake.state.failOn = null;
  await api.rename(first, "Intro"); // the next change stores what is still unsaved
  await api.idle();
  assert.match(stored(fake, "t2"), /beta edits/);
  await api.select("t2");
  await api.idle();
  assert.equal(fake.text(), "beta edits");
});

test("the look while typing reads little: no page text when the page has its marker", async () => {
  const { fake, api } = await setup(["Alpha text"]);
  const reads = [];
  fake.state.failOn = (name) => (reads.push(name), false);
  assert.equal(await api.poll(), null, "nothing changed");
  assert.ok(!reads.includes("Body.load"), "no page text read: " + reads.join(", "));
  fake.state.failOn = null;
});

test("the look while typing still notices Undo bringing another tab's page back", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  typeInPage(fake, "beta");
  await api.select(first);
  await api.idle();
  fake.state.content = `<w:bookmarkStart w:id="901" w:name="_wta_t2"/><w:bookmarkEnd w:id="901"/>` + para("beta");
  const snap = await api.poll();
  assert.equal(snap?.activeId, "t2");
  await api.idle();
  await api.select(first);
  await api.idle();
  assert.equal(fake.text(), "Alpha text");
  assert.match(stored(fake, "t2"), /beta/);
});

test("Undo that brings another tab's page back without its marker is still recognised (by its text)", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  typeInPage(fake, "beta words");
  await api.select(first);
  await api.idle();
  // Undo put Tab 2's page back, but not its marker; Word split the text differently.
  fake.state.content = `<w:p><w:r><w:t>beta</w:t></w:r><w:r><w:t xml:space="preserve"> words</w:t></w:r></w:p>`;
  assert.equal(await api.poll(), null, "the look every few seconds doesn't read the whole page");
  const snap = await api.poll({ deep: true }); // after the user did something
  assert.equal(snap?.activeId, "t2", "the page is Tab 2 again");
  await api.idle();
  await api.select(first);
  await api.idle();
  assert.equal(fake.text(), "Alpha text", "Tab 1 was not overwritten with Tab 2's page");
  assert.match(stored(fake, "t2"), /beta/);
});

test("long tabs: read first, then switch (Word is much slower doing both in one batch)", async () => {
  const long = Array.from({ length: 3000 }, (_, i) => `Long tab paragraph ${i} with some words in it to make it long enough`);
  const { fake, api, first, counted } = await setup(long);
  let c = await counted(() => api.add("Tab 2", "t2"));
  assert.equal(c.blocking, 1, "a new tab: the page is only cleared, one batch even when the old page is long");
  typeInPage(fake, "short");
  c = await counted(() => api.select(first));
  assert.equal(c.blocking, 2, "a long tab coming on: read, then change the page");
  assert.match(fake.text(), /^Long tab paragraph 0/);
  c = await counted(() => api.select("t2"));
  assert.equal(c.blocking, 2, "a long tab leaving: the same");
  assert.equal(fake.text(), "short");

  // Undo (unnoticed) put Tab 1's long page back: the check fails before the page is touched.
  await api.select(first);
  await api.idle();
  fake.state.content = `<w:bookmarkStart w:id="902" w:name="_wta_t2"/><w:bookmarkEnd w:id="902"/>` + para("short") + para("after undo");
  const writes = [];
  fake.state.failOn = (name) => (/clear|insertOoxml/.test(name) && writes.push(name), false);
  await api.select("t2");
  await api.idle();
  fake.state.failOn = null;
  assert.equal(fake.text(), "short\rafter undo", "Tab 2's page (with what was typed after Undo) stays");
  assert.deepEqual(writes, [], "the page was not changed and put back: it was checked first");
});

test("an unchanged tab is not stored again, though Word renewed its paragraph ids", async () => {
  const { sameStored } = await import("../addin/src/ooxml.js");
  const a = `<w:document><w:body><w:p w14:paraId="039085EE" w14:textId="77777777" w:rsidR="00BD4B4D" w:rsidRDefault="00BD4B4D"><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document><w:settings><w:rsids><w:rsidRoot w:val="00BD4B4D"/><w:rsid w:val="00BD4B4D"/></w:rsids></w:settings>`;
  const b = `<w:document><w:body><w:p w14:paraId="0BCF9F59" w14:textId="77777777" w:rsidR="004C459C" w:rsidRDefault="004C459C"><w:r><w:t>x</w:t></w:r></w:p></w:body></w:document><w:settings><w:rsids><w:rsidRoot w:val="00BD4B4D"/><w:rsid w:val="00BD4B4D"/><w:rsid w:val="004C459C"/></w:rsids></w:settings>`;
  assert.ok(sameStored(a, b));
  assert.ok(!sameStored(a, b.replace("<w:t>x</w:t>", "<w:t>y</w:t>")));
  assert.ok(!sameStored(a, b.replace("<w:p ", "<w:p><w:pPr><w:jc w:val=\"center\"/></w:pPr></w:p><w:p ")));
});

test("no ghost tabs: a deleted tab's stored copy that comes back (AutoSave merge) is dropped, not a tab again", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.add("Tab 3", "t3");
  await api.idle();
  await api.select(first);
  await api.idle();
  const t2 = [...fake.state.parts].find(([, x]) => x.includes(`xmlns="${STORE_NS}t2"`));
  await api.remove("t2");
  await api.idle();
  assert.equal(stored(fake, "t2"), null);
  // An older version of the file brings the deleted tab's stored copy back.
  fake.state.parts.set(t2[0], t2[1]);
  const again = createWordBackend();
  const snap = await again.load();
  await again.idle();
  assert.deepEqual(snap.tabs.map((t) => t.name), ["Tab 1", "Tab 3"], "Tab 2 stays deleted");
  assert.equal(stored(fake, "t2"), null, "its copy is dropped");
});

test("no ghost tabs: a marker of an unknown tab on the page (pasted from elsewhere) makes no tab", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  await api.select(first);
  await api.idle();
  // Select all in Tab 1 and paste a page copied from another document (with its marker).
  fake.state.content = `<w:bookmarkStart w:id="903" w:name="_wta_zzzother"/><w:bookmarkEnd w:id="903"/>` + para("pasted page");
  const again = createWordBackend();
  const snap = await again.load();
  await again.idle();
  assert.deepEqual(snap.tabs.map((t) => t.name), ["Tab 1", "Tab 2"]);
  assert.equal(snap.activeId, first, "the page is still Tab 1 (with the pasted text)");
  await again.select("t2");
  await again.idle();
  await again.select(first);
  await again.idle();
  assert.equal(fake.text(), "pasted page");
});

test("polling makes zero calls to Word before any tab switch, and skips getOoxml when a moved marker is still on the page", async () => {
  const { fake, api, first } = await setup(["Alpha text"]);
  assert.equal(api.needsPoll(), false, "no undoable tab switch yet");
  const before = fake.state.syncs;
  assert.equal(await api.poll({ deep: true }), null);
  assert.equal(fake.state.syncs, before, "zero Word calls before any tab switch");

  await api.add("Tab 2", "t2");
  await api.idle();
  await api.select(first);
  await api.idle();
  assert.equal(api.needsPoll(), true, "now Undo could restore Tab 2");

  // Simulate user typing a paragraph above the page marker so Start has no bookmark,
  // but Whole still has _wta_<first>. peek({ deep: true }) must NOT call Body.getOoxml!
  fake.state.content = para("Inserted above") + fake.state.content;
  const calls = [];
  fake.state.failOn = (name) => (calls.push(name), false);
  assert.equal(await api.poll({ deep: true }), null);
  fake.state.failOn = null;
  assert.ok(!calls.includes("Body.getOoxml"), "must not serialize whole page when marker is still found: " + calls.join(", "));
});

test("reopening an unchanged document does not dirty settings (no surprise AutoSave on load)", async () => {
  const { fake, api, first } = await setup(["Alpha text"]);
  await api.add("Tab 2", "t2");
  await api.idle();
  await new Promise((r) => setTimeout(r, 20));
  const savesAfterSetup = fake.state.settingsSaves;
  assert.ok(savesAfterSetup > 0);

  // Reopen the same document with settings already saved.
  const again = createWordBackend();
  const snap = await again.load();
  await again.idle();
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(snap.activeId, "t2");
  assert.equal(fake.state.settingsSaves, savesAfterSetup, "unchanged load must not call settings.saveAsync()");
});

test("bloated stored tabs with embedded fonts are automatically slimmed once on load", async () => {
  const { fake, api, first } = await setup(["Alpha text"]);
  await api.add("Tab 2", "t2");
  await api.idle();
  // Inject a bloated stored copy under a fresh part id (like a document opened from disk
  // that was saved by an older version before font stripping).
  const [t1PartId, t1Xml] = [...fake.state.parts].find(([, x]) => x.includes(`xmlns="${STORE_NS}${first}"`));
  const bloatedId = "{part-legacy-fonts}";
  const bloatedPkg =
    `&lt;pkg:part pkg:name=&quot;/word/fonts/font1.odttf&quot; pkg:contentType=&quot;application/vnd.openxmlformats-officedocument.obfuscatedFont&quot;&gt;&lt;pkg:binaryData&gt;${"A".repeat(4000)}&lt;/pkg:binaryData&gt;&lt;/pkg:part&gt;` +
    `&lt;pkg:part pkg:name=&quot;/word/_rels/fontTable.xml.rels&quot;&gt;&lt;pkg:xmlData/&gt;&lt;/pkg:part&gt;`;
  fake.state.parts.delete(t1PartId);
  fake.state.parts.set(bloatedId, t1Xml.replace("&lt;/pkg:package&gt;", bloatedPkg + "&lt;/pkg:package&gt;"));

  // Opening the document in a fresh panel prefetches and automatically slims the bloated part.
  const again = createWordBackend();
  await again.load();
  await again.idle();
  const [newPartId, newXml] = [...fake.state.parts].find(([, x]) => x.includes(`xmlns="${STORE_NS}${first}"`));
  assert.notEqual(newPartId, bloatedId, "bloated part was replaced with a slimmed copy");
  assert.doesNotMatch(newXml, /odttf|fontTable\.xml\.rels/, "embedded font binaries removed");
  assert.match(stored(fake, first), /Alpha text/, "tab content preserved");

  // Reopening again: already slim, so no rewrite happens.
  const third = createWordBackend();
  await third.load();
  await third.idle();
  const [thirdPartId] = [...fake.state.parts].find(([, x]) => x.includes(`xmlns="${STORE_NS}${first}"`));
  assert.equal(thirdPartId, newPartId, "already-slim part is not rewritten again");
});

test("switching tabs pre-paginates in the same batch, skips settings.saveAsync(), and keeps selection polling off", async () => {
  const { fake, api, first, counted } = await setup(["Alpha text"]);
  await api.add("Tab 2", "t2");
  await api.idle();
  await new Promise((r) => setTimeout(r, 20));
  const repagsBefore = fake.state.repaginates;
  const savesBefore = fake.state.settingsSaves;

  const c = await counted(() => api.select(first));
  await new Promise((r) => setTimeout(r, 20));
  assert.equal(c.blocking, 1, "still one round trip with repaginate()");
  assert.equal(fake.state.repaginates, repagsBefore + 1, "non-empty tab is pre-paginated inside the switch batch");
  assert.equal(fake.state.settingsSaves, savesBefore, "switching tabs does not call settings.saveAsync()");
  assert.equal(api.needsSelectionPoll(), false, "no selection-change polling in single-tab mode");
});

test("huge tabs skip full repaginate so very large documents never freeze on switch", async () => {
  const huge = Array.from({ length: 16000 }, (_, i) => `Huge paragraph ${i} with plenty of text to cross the repaginate cap cleanly.`);
  const { fake, api, first } = await setup(huge);
  await api.add("Tab 2", "t2");
  await api.idle();
  const repagsBefore = fake.state.repaginates;
  await api.select(first);
  await api.idle();
  assert.equal(fake.state.repaginates, repagsBefore, "huge tab (>1.2 MB) skips full repaginate()");
  assert.equal(fake.state.spellingChecked, true, "proofing stays marked clean even on huge tabs");
  assert.equal(fake.state.grammarChecked, true, "grammar stays marked clean even on huge tabs");
  assert.match(fake.text(), /^Huge paragraph 0/);
});

test("switching tabs marks spelling and grammar clean in the same batch so Word does not stall scrolling", async () => {
  const { fake, api, first, counted } = await setup(["Alpha text"]);
  await api.add("Tab 2", "t2");
  await api.idle();
  const c = await counted(() => api.select(first));
  assert.equal(c.blocking, 1, "marking proofing clean adds zero extra round trips");
  assert.equal(fake.state.spellingChecked, true, "spelling marked clean right after insertOoxml");
  assert.equal(fake.state.grammarChecked, true, "grammar marked clean right after insertOoxml");
});

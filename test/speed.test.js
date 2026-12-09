// Tab actions with the panel's real backend against a fake Word (test/fake-word.js):
// how many round trips to Word each takes (each costs 30-200 ms in Word for Mac,
// almost whatever it carries), and that the quick way never loses content: when
// Undo in Word changed the page unnoticed, when Word stops halfway, and when the
// panel stops before it has stored everything. Timings in real Word: npm run bench.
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

const index = (fake) => parseIndex([...fake.state.parts.values()].find((x) => x.includes(INDEX_NS)));
const partOf = (fake, id) => [...fake.state.parts].find(([, x]) => x.includes(`xmlns="${STORE_NS}${id}"`));
const stored = (fake, id) => (partOf(fake, id) ? parseStore(partOf(fake, id)[1]).stored : null);
const marker = (id) => `<w:bookmarkStart w:id="900" w:name="_wta_${id}"/><w:bookmarkEnd w:id="900"/>`;
// Typing at the end of the page (into its empty paragraph, if that is all there is).
const typeInPage = (fake, text) => {
  if (fake.text() === "") fake.state.content = fake.state.content.replace(/<w:p\/>$/, "");
  fake.state.content += para(text);
};
/** Two tabs, Tab 2 edited ("beta"), Tab 1 on the page. */
async function twoTabs(text) {
  const t = await setup(text);
  await t.api.add("Tab 2", "t2");
  typeInPage(t.fake, "beta");
  await t.api.select(t.first);
  await t.api.idle();
  return t;
}

test("adding a tab: one round trip to Word, then everything is stored", async () => {
  const { fake, api, first, counted } = await setup();
  typeInPage(fake, "typed in tab 1");
  const { r, blocking, total } = await counted(() => api.add("Tab 2", "t2"));
  assert.equal(blocking, 1, "the user waits for one round trip");
  assert.equal(total, 2, "the stored copies follow in one more");
  assert.deepEqual(r.tabs.map((t) => t.name), ["Tab 1", "Tab 2"]);
  assert.equal(r.activeId, "t2");
  assert.equal(fake.text(), "", "the new tab is on the page");
  assert.deepEqual(fake.bookmarkNames(), ["_wta_t2"]);
  assert.equal(fake.state.selection, "Start", "the cursor is in the new tab");
  assert.match(stored(fake, first), /typed in tab 1/, "the tab that left is stored with its edits");
  assert.ok(stored(fake, "t2") !== null, "the new tab has a stored copy too (Undo can take it off the page)");
  assert.deepEqual(index(fake).list.map((e) => e.id), [first, "t2"]);
  assert.equal(index(fake).shown, "t2");
});

test("switching tabs: one round trip; the page is proofread and laid out; an unchanged tab is not stored again", async () => {
  const { fake, api, first, counted } = await twoTabs();
  assert.match(stored(fake, "t2"), /beta/);
  const saves = fake.state.settingsSaves;
  const layouts = fake.state.repaginates;
  const before = partOf(fake, first)[0];
  const c = await counted(() => api.select("t2"));
  assert.equal(c.blocking, 1);
  assert.equal(c.total, 1, "Tab 1 didn't change: nothing to write after");
  assert.equal(fake.text(), "beta");
  assert.equal(partOf(fake, first)[0], before, "Tab 1's stored copy is not written again");
  assert.equal(index(fake).shown, "t2", "the list says which tab is on the page");
  assert.equal(fake.state.spellingChecked && fake.state.grammarChecked, true, "marked as proofread (in the same batch)");
  assert.equal(fake.state.repaginates, layouts + 1, "laid out (in the same batch)");
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(fake.state.settingsSaves, saves, "no settings save (it pauses Word and starts AutoSave)");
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
});

test("duplicate and delete the tab on the page: one round trip each", async () => {
  const { fake, api, first, counted } = await setup(["Alpha text", "second line"]);
  let c = await counted(() => api.duplicate(first, "Copy of Tab 1", "cp"));
  assert.equal(c.blocking, 1);
  assert.equal(fake.text(), "Alpha text\rsecond line", "the copy shows the same text");
  assert.deepEqual(fake.bookmarkNames(), ["_wta_cp"]);
  assert.match(stored(fake, "cp"), /second line/);
  typeInPage(fake, "only in the copy");
  c = await counted(() => api.remove("cp"));
  assert.equal(c.blocking, 1);
  assert.equal(fake.text(), "Alpha text\rsecond line", "the tab next to it shows");
  assert.deepEqual(index(fake).list.map((e) => e.id), [first]);
});

test("Undo in Word that the panel hasn't noticed yet: the quick way backs out, nothing is lost", async () => {
  const { fake, api, first } = await twoTabs();
  // Undo puts Tab 2's page back (with its marker), then the user clicks Tab 2.
  fake.state.content = marker("t2") + para("beta") + para("typed after undo");
  assert.equal((await api.select("t2")).activeId, "t2");
  await api.idle();
  assert.equal(fake.text(), "beta\rtyped after undo");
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
  fake.state.failOn = (name) => name === "Body.insertOoxml" && !failed && (failed = true);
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
  fake.state.failOn = (name, xml) => name === "CustomXmlPartCollection.add" && xml.includes(STORE_NS);
  await api.add("Tab 2", "t2");
  await api.idle();
  fake.state.failOn = null;
  const again = createWordBackend(); // a new panel, no memory of the session
  const snap = await again.load();
  await again.idle();
  assert.deepEqual(new Set(snap.tabs.map((t) => t.id)), new Set([first, "t2"]));
  assert.equal(snap.activeId, "t2", "the page is the new tab, not taken for Tab 1");
  assert.equal(fake.text(), "");
});

test("a failed write is retried with the next change, and the panel is told", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  typeInPage(fake, "beta edits");
  const errors = [];
  api.onLaterError((e) => errors.push(e));
  fake.state.failOn = (name, xml) => name === "CustomXmlPartCollection.add" && xml.includes(STORE_NS);
  await api.select(first); // the page switches; storing Tab 2 fails
  await api.idle();
  assert.equal(errors.length, 1);
  assert.doesNotMatch(stored(fake, "t2") || "", /beta edits/);
  fake.state.failOn = null;
  await api.rename(first, "Intro");
  await api.idle();
  assert.match(stored(fake, "t2"), /beta edits/);
});

test("the background look is cheap: nothing before a switch, never the page's text or XML while its marker is there", async () => {
  const { fake, api } = await setup();
  const syncs = fake.state.syncs;
  assert.equal(await api.poll({ deep: true }), null);
  assert.equal(fake.state.syncs, syncs, "no call into Word before any tab switch");
  assert.equal(api.followsCursor(), false, "no look at each cursor move while one tab shows");

  const t = await twoTabs();
  const calls = [];
  t.fake.state.failOn = (name) => (calls.push(name), false);
  assert.equal(await t.api.poll({ deep: true }), null);
  t.fake.state.content = para("typed above the marker") + t.fake.state.content;
  assert.equal(await t.api.poll({ deep: true }), null);
  assert.deepEqual(calls.filter((n) => /Body\.(load|getOoxml)/.test(n)), [], "calls: " + calls.join(", "));
});

test("the background look notices Undo bringing another tab back, with or without its marker", async () => {
  let { fake, api, first } = await twoTabs();
  fake.state.content = marker("t2") + para("beta");
  assert.equal((await api.poll()).activeId, "t2");
  await api.idle();
  await api.select(first);
  await api.idle();
  assert.equal(fake.text(), "Alpha text");

  ({ fake, api, first } = await twoTabs());
  // No marker, and Word split the text differently: recognised by its text, after the user did something.
  fake.state.content = `<w:p><w:r><w:t>be</w:t></w:r><w:r><w:t>ta</w:t></w:r></w:p>`;
  assert.equal(await api.poll(), null, "a plain look doesn't read the whole page");
  assert.equal((await api.poll({ deep: true })).activeId, "t2");
  await api.idle();
  await api.select(first);
  await api.idle();
  assert.equal(fake.text(), "Alpha text", "Tab 1 was not overwritten with Tab 2's page");
});

test("long tabs: read first, then switch; a huge tab is not laid out at once", async () => {
  const long = Array.from({ length: 3000 }, (_, i) => `Long tab paragraph ${i} with some words in it to make it long enough`);
  const { fake, api, first, counted } = await twoTabs(long);
  let c = await counted(() => api.select("t2"));
  assert.equal(c.blocking, 2, "a long tab leaving: read, then change the page");
  c = await counted(() => api.add("Tab 3", "t3"));
  assert.equal(c.blocking, 1, "a new tab only clears the page: one batch");
  c = await counted(() => api.select(first));
  assert.equal(c.blocking, 2, "a long tab coming on: the same");
  assert.match(fake.text(), /^Long tab paragraph 0/);

  // Undo (unnoticed) put Tab 2's page back: the check comes before the page is touched.
  fake.state.content = marker("t2") + para("beta") + para("after undo");
  const writes = [];
  fake.state.failOn = (name) => (/clear|insertOoxml/.test(name) && writes.push(name), false);
  await api.select("t3");
  await api.idle();
  fake.state.failOn = null;
  assert.deepEqual(writes.slice(0, 1), ["Body.clear"], "only the careful way changed the page");
  assert.match(stored(fake, "t2"), /after undo/);

  const huge = Array.from({ length: 16000 }, (_, i) => `Huge paragraph ${i} with plenty of text to cross the layout limit.`);
  const h = await twoTabs(huge);
  const layouts = h.fake.state.repaginates;
  await h.api.select("t2");
  await h.api.select(h.first);
  await h.api.idle();
  assert.equal(h.fake.state.repaginates, layouts + 1, "the short tab is laid out, the huge one isn't");
  assert.equal(h.fake.state.spellingChecked, true, "but it is marked as proofread");
});

test("no ghost tabs: a deleted tab's copy that comes back is dropped; a pasted unknown marker makes no tab", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.add("Tab 3", "t3");
  await api.select(first);
  await api.idle();
  const t2 = partOf(fake, "t2");
  await api.remove("t2");
  await api.idle();
  fake.state.parts.set(t2[0], t2[1]); // an older version of the file (AutoSave merge) brings it back
  // Select all in Tab 1 and paste a page copied from another document, with its marker.
  fake.state.content = `<w:bookmarkStart w:id="903" w:name="_wta_zzzother"/><w:bookmarkEnd w:id="903"/>` + para("pasted page");
  const again = createWordBackend();
  const snap = await again.load();
  await again.idle();
  assert.deepEqual(snap.tabs.map((t) => t.name), ["Tab 1", "Tab 3"], "Tab 2 stays deleted, no new tab");
  assert.equal(snap.activeId, first, "the page is still Tab 1, with the pasted text");
  assert.equal(stored(fake, "t2"), null, "the deleted tab's copy is dropped");
});

test("opening: unchanged settings are not saved again; old copies with embedded fonts are slimmed once", async () => {
  const { fake, api, first } = await setup();
  await api.add("Tab 2", "t2");
  await api.idle();
  // A copy stored by an older version, with the document's embedded fonts in it.
  const [pid, xml] = partOf(fake, first);
  const font = `&lt;pkg:part pkg:name=&quot;/word/fonts/font1.odttf&quot;&gt;&lt;pkg:binaryData&gt;${"A".repeat(4000)}&lt;/pkg:binaryData&gt;&lt;/pkg:part&gt;`;
  fake.state.parts.delete(pid);
  fake.state.parts.set("{part-from-an-older-version}", xml.replace("&lt;/pkg:package&gt;", font + "&lt;/pkg:package&gt;"));
  await new Promise((r) => setTimeout(r, 10));
  const saves = fake.state.settingsSaves;

  await createWordBackend().load().then(() => new Promise((r) => setTimeout(r, 10)));
  assert.equal(fake.state.settingsSaves, saves, "no settings save on opening (it would start AutoSave)");
  await new Promise((r) => setTimeout(r, 10));
  const [slimId, slim] = partOf(fake, first);
  assert.notEqual(slimId, "{part-from-an-older-version}", "stored again");
  assert.doesNotMatch(slim, /odttf/, "without the fonts");
  assert.match(stored(fake, first), /Alpha text/);

  const third = createWordBackend();
  await third.load();
  await third.idle();
  assert.equal(partOf(fake, first)[0], slimId, "only once");
});

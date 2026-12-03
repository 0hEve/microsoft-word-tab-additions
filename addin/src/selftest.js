/* global Word, Office, JSZip */
// Developer check that runs every tab action against the open document.
// Only runs when the panel is opened with ?selftest in its address
// (see manifest.selftest.xml). Writes a result line at the end of the document.
import { buildExportDocx, findSdts } from "./docx.js";

export async function runSelfTest(api) {
  const log = [];
  const dump = () =>
    Word.run(async (c) => {
      const o = c.document.body.getOoxml();
      await c.sync();
      const xml = o.value.slice(o.value.indexOf("<w:body>"), o.value.indexOf("</w:body>"));
      // Outline: [depth tag] and paragraph texts in order
      const marks = [];
      for (const sd of findSdts(xml)) marks.push({ at: sd.start, s: "[" + sd.depth + " " + sd.tag.replace("wta:", "") + "]" });
      const re = /<w:p[ >][\s\S]*?<\/w:p>/g;
      let m;
      while ((m = re.exec(xml))) {
        const t = (m[0].match(/<w:t[^>]*>[^<]*/g) || []).map((x) => x.replace(/<w:t[^>]*>/, "")).join("");
        const hid = /<w:vanish\/>/.test(m[0]) ? "h" : "";
        marks.push({ at: m.index, s: "p" + hid + "'" + t.slice(0, 18) + "'" + (/w:br w:type="page"/.test(m[0]) ? "^" : "") });
      }
      return marks.sort((a, b) => a.at - b.at).map((x) => x.s).join(" ");
    });
  const step = async (name, fn) => {
    try {
      const r = await fn();
      let d = "";
      try { d = await dump(); } catch (e) { d = "dump failed " + e.message; }
      log.push({ name, ok: true, r, d });
      return r;
    } catch (e) {
      log.push({ name, ok: false, err: String((e && e.message) || e) });
      return null;
    }
  };
  const names = (s) => s && s.tabs.map((t) => t.name).join("|");
  await new Promise((r) => setTimeout(r, 1500));
  let s = await step("load", async () => names(await api.load()));
  s = await step("add", async () => names(await api.add("Tab 2")));
  const snap = await api.load();
  const second = snap.tabs[1];
  await step("type", () =>
    Word.run(async (c) => {
      const ccs = c.document.contentControls.getByTag("wta:tab:" + second.id);
      ccs.load("items");
      await c.sync();
      ccs.items[0].insertText("Second tab text", "Start");
      await c.sync();
      return "ok";
    })
  );
  await step("rename", async () => names(await api.rename(second.id, "Beta")));
  await step("duplicate", async () => names(await api.duplicate(second.id, "Copy of Beta")));
  const s3 = await api.load();
  await step("move", async () => names(await api.move(s3.tabs[2].id, 0)));
  await step("delete", async () => {
    const s4 = await api.load();
    return names(await api.remove(s4.tabs.find((t) => t.name === "Copy of Beta").id));
  });
  await step("all", async () => (await api.setMode("all")).mode);
  await step("single", async () => (await api.setMode("single")).mode);
  await step("select first", async () => {
    const s5 = await api.load();
    return (await api.select(s5.tabs[0].id)).activeId === s5.tabs[0].id;
  });
  await step("docx bytes", async () => {
    const full = await api._getFile(Office.FileType.Compressed);
    const out = await buildExportDocx(full, "all", JSZip);
    return full.length + "/" + out.length;
  });
  await step("pdf bytes", async () => (await api._getFile(Office.FileType.Pdf)).length);
  await step("blob download api", async () => typeof URL.createObjectURL + "/" + ("download" in document.createElement("a")));
  await step("structure", () =>
    Word.run(async (c) => {
      const ccs = c.document.body.contentControls;
      ccs.load("items/tag,items/title");
      await c.sync();
      return ccs.items.map((x) => x.tag + "=" + x.title).join(" ; ");
    })
  );
  const line = "WTA-SELFTEST " + JSON.stringify({ platform: Office.context.platform, canHide: api.canHide, log });
  await Word.run(async (c) => {
    c.document.body.insertParagraph(line, "End");
    await c.sync();
  });
}

/* global Word, Office */
// Developer check that runs every tab action against the open document.
// Only runs when the panel is opened with ?selftest in its address
// (see scripts/manifest.selftest.xml). Writes a result line at the end of the document.
import { buildExportDocx, findSdts } from "./docx.js";
import { devlog } from "./devlog.js";
import { loadJSZip } from "./backend.js";

// `inWindowOnly` skips the steps that open other windows or downloads (for the bench).
export async function runSelfTest(api, _app, { inWindowOnly = false } = {}) {
  const log = [];
  const trace = [];
  const rlog = (m) => {
    devlog(m);
    trace.push(String(m).slice(0, 400));
    try {
      Office.context.document.settings.set("wta.debug", trace.join("\n"));
      Office.context.document.settings.saveAsync(() => {});
    } catch (e) {
      /* ignore */
    }
  };
  rlog("selftest start");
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
    rlog("step " + name);
    try {
      const r = await fn();
      let d = "";
      try { d = await dump(); } catch (e) { d = "dump failed " + e.message; }
      log.push({ name, ok: true, r, d });
      rlog(" ok " + JSON.stringify(r) + " :: " + d);
      return r;
    } catch (e) {
      log.push({ name, ok: false, err: String((e && e.message) || e) });
      rlog(" ERR " + ((e && e.message) || e) + " " + JSON.stringify((e && e.debugInfo) || {}).slice(0, 300));
      return null;
    }
  };
  const names = (s) => s && s.tabs.map((t) => t.name).join("|");
  await new Promise((r) => setTimeout(r, 1500));
  const pdfPages = async () => {
    const b = await api._getFile(Office.FileType.Pdf);
    let str = "";
    for (let i = 0; i < b.length; i += 0x8000) str += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000));
    return (str.match(/\/Type\s*\/Page[^s]/g) || []).length;
  };
  const byName = (snap, n) => snap.tabs.find((t) => t.name === n);
  await step("load", async () => names(await api.load()));
  await step("add", async () => names(await api.add("Tab 2")));
  let snap = await api.load();
  const second = snap.tabs[1];
  // The page is the tab: typing anywhere on it goes into the tab.
  await step("type", () =>
    Word.run(async (c) => {
      c.document.body.insertText("Second tab text", "Start");
      c.document.body.insertParagraph("Second tab line two", "End");
      await c.sync();
      return "ok";
    })
  );
  const pageText = () =>
    Word.run(async (c) => {
      c.document.body.load("text");
      await c.sync();
      return c.document.body.text.replace(/\s+/g, " ").trim();
    });
  await step("rename", async () => names(await api.rename(second.id, "Beta")));
  await step("duplicate", async () => names(await api.duplicate(second.id, "Copy of Beta")));
  snap = await api.load();
  await step("move copy to top", async () => names(await api.move(byName(snap, "Copy of Beta").id, 0)));
  snap = await api.load();
  await step("move first to end", async () => names(await api.move(snap.tabs[0].id, 2)));
  snap = await api.load();
  await step("delete copy", async () => names(await api.remove(byName(snap, "Copy of Beta").id)));
  snap = await api.load();
  await step("select Tab 1", async () => (await api.select(byName(snap, "Tab 1").id)).activeId);
  await step("page is Tab 1 (want First tab text)", pageText);
  await step("select Beta and back", async () => {
    await api.select(byName(snap, "Beta").id);
    const beta = await pageText();
    await api.select(byName(snap, "Tab 1").id);
    return beta + " / " + (await pageText());
  });
  await step("pdf pages single (want 1)", pdfPages);
  await step("all", async () => (await api.setMode("all")).mode);
  await step("pdf pages all (want 4)", pdfPages);
  await step("export docx all", async () => {
    const full = await api._getFile(Office.FileType.Compressed);
    const JSZip = await loadJSZip();
    const z = await JSZip.loadAsync(await buildExportDocx(full, "all", JSZip));
    const x = await z.file("word/document.xml").async("string");
    return [/First tab text/.test(x), /Second tab text/.test(x), /wta:|_wta_/.test(x), /<w:vanish\/>/.test(x)].join(",") + " (want true,true,false,false)";
  });
  await step("single", async () => (await api.setMode("single")).mode);
  await step("export docx Beta", async () => {
    await api.select(byName(snap, "Beta").id);
    const full = await api._getFile(Office.FileType.Compressed);
    await api.select(byName(snap, "Tab 1").id);
    const JSZip = await loadJSZip();
    const z = await JSZip.loadAsync(await buildExportDocx(full, "page", JSZip));
    const x = await z.file("word/document.xml").async("string");
    return [/First tab text/.test(x), /Second tab text/.test(x), />Beta</.test(x)].join(",") + " (want false,true,false)";
  });
  await step("rename Tab 1 to Alpha", async () => names(await api.rename(byName(snap, "Tab 1").id, "Alpha")));
  if (!inWindowOnly) await step("download tries", async () => {
    const fire = (href, name) => {
      const a = document.createElement("a");
      a.href = href;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
    };
    fire(URL.createObjectURL(new Blob(["blob ok"], { type: "text/plain" })), "wta-dl-blob.txt");
    await new Promise((r) => setTimeout(r, 1500));
    fire("data:text/plain;base64," + btoa("data ok"), "wta-dl-data.txt");
    await new Promise((r) => setTimeout(r, 1500));
    return "fired";
  });
  if (!inWindowOnly) await step("export Beta via new window", async () => (await api.exportAs(byName(snap, "Beta").id, "docx")).how);
  await step("structure (want no markers on the page, 2 stored tabs)", () =>
    Word.run(async (c) => {
      const ccs = c.document.body.contentControls;
      ccs.load("items/tag,items/title");
      const parts = c.document.customXmlParts;
      parts.load("items/namespaceUri");
      await c.sync();
      const ours = parts.items.map((p) => p.namespaceUri).filter((n) => /wordtabadditions/.test(n));
      return ccs.items.map((x) => x.tag + "=" + x.title).join(" ; ") + " | parts: " + ours.map((n) => n.replace("urn:wordtabadditions:", "")).join(" ");
    })
  );
  devlog("SELFTEST DONE " + log.filter((x) => !x.ok).length + " failed");
  const line = "WTA-SELFTEST " + JSON.stringify({ platform: Office.context.platform, canHide: api.canHide, log });
  await Word.run(async (c) => {
    c.document.body.insertParagraph(line, "End");
    await c.sync();
  });
  return log;
}

// Developer check: closing the panel shows everything; reopening it (ribbon button) restores one tab.
export async function runPaneTest(api) {
  const vis = [];
  Office.addin.onVisibilityModeChanged((args) => vis.push(args.visibilityMode));
  const hidden = () =>
    Word.run(async (c) => {
      const o = c.document.body.getOoxml();
      await c.sync();
      return /<w:vanish\/>/.test(o.value);
    });
  await new Promise((r) => setTimeout(r, 2000));
  let s = await api.load();
  if (s.tabs.length < 2) s = await api.add("Tab 2");
  await api.select(s.tabs[0].id);
  devlog("PANE before hide: hidden text present =", await hidden());
  await Office.addin.hide();
  await new Promise((r) => setTimeout(r, 3000));
  devlog("PANE after hide: events", vis.join(","), "hidden text present =", await hidden());
  devlog("PANE WAITING FOR RIBBON CLICK");
  for (let i = 0; i < 120 && !vis.includes("Taskpane"); i++) await new Promise((r) => setTimeout(r, 500));
  await new Promise((r) => setTimeout(r, 5000));
  devlog("PANE after reopen: events", vis.join(","), "hidden text present =", await hidden());
  devlog("SELFTEST DONE");
}

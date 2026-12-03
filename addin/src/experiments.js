/* global Word */
// Developer experiments: how does this Word build place content controls?
import { findSdts } from "./docx.js";
import { pkg, dividerSdt, contentSdt } from "./word.js";

async function dump(c) {
  const o = c.document.body.getOoxml();
  await c.sync();
  const xml = o.value.slice(o.value.indexOf("<w:body>"), o.value.indexOf("</w:body>"));
  const marks = [];
  for (const sd of findSdts(xml)) marks.push({ at: sd.start, s: "[" + sd.depth + " " + (sd.tag.replace("wta:", "") || "-") + "]" });
  for (const sd of findSdts(xml)) marks.push({ at: sd.end - 1, s: "[/]" });
  const re = /<w:p(?=[ >])[^>]*>[\s\S]*?<\/w:p>/g;
  let m;
  while ((m = re.exec(xml))) {
    const t = (m[0].match(/<w:t[^>]*>[^<]*/g) || []).map((x) => x.replace(/<w:t[^>]*>/, "")).join("");
    marks.push({ at: m.index, s: "P(" + (/<w:vanish\/>/.test(m[0]) ? "h:" : "") + t.slice(0, 14) + (/w:br w:type="page"/.test(m[0]) ? "^" : "") + ")" });
  }
  return marks.sort((a, b) => a.at - b.at).map((x) => x.s).join(" ");
}

async function fresh(c, texts) {
  c.document.body.clear();
  await c.sync();
  const ps = c.document.body.paragraphs;
  ps.load("items");
  await c.sync();
  ps.items[0].insertText(texts[0], "Replace");
  for (const t of texts.slice(1)) c.document.body.insertParagraph(t, "End");
  await c.sync();
}

async function blockTab(c) {
  // Known-good: insert a whole tab via OOXML at the end.
  c.document.body.insertOoxml(pkg(contentSdt("A", "A")), "End");
  await c.sync();
  const cc = c.document.contentControls.getByTag("wta:tab:A").getFirst();
  cc.insertText("in A", "Start");
  await c.sync();
  return cc;
}

const EXPS = {
  wrap1para: async (c) => {
    await fresh(c, ["one"]);
    const cc = c.document.body.insertContentControl();
    cc.tag = "wta:tab:x";
    await c.sync();
  },
  wrap3para: async (c) => {
    await fresh(c, ["one", "two", "three"]);
    const cc = c.document.body.insertContentControl();
    cc.tag = "wta:tab:x";
    await c.sync();
  },
  wrapRangeExceptLast: async (c) => {
    await fresh(c, ["one", "two"]);
    c.document.body.insertParagraph("", "End");
    await c.sync();
    const ps = c.document.body.paragraphs;
    ps.load("items");
    await c.sync();
    const r = ps.items[0].getRange("Whole").expandTo(ps.items[ps.items.length - 2].getRange("Whole"));
    const cc = r.insertContentControl();
    cc.tag = "wta:tab:x";
    await c.sync();
  },
  wrap1paraExceptLast: async (c) => {
    await fresh(c, ["one"]);
    c.document.body.insertParagraph("", "End");
    await c.sync();
    const p = c.document.body.paragraphs.getFirst();
    const cc = p.getRange("Whole").insertContentControl();
    cc.tag = "wta:tab:x";
    await c.sync();
  },
  paraInsertCc: async (c) => {
    await fresh(c, ["one"]);
    c.document.body.insertParagraph("", "End");
    await c.sync();
    const cc = c.document.body.paragraphs.getFirst().insertContentControl();
    cc.tag = "wta:tab:x";
    await c.sync();
  },
  ooxmlBodyStart: async (c) => {
    await fresh(c, ["one"]);
    await blockTab(c);
    c.document.body.insertOoxml(pkg(dividerSdt("A", "A", true)), "Start");
    await c.sync();
  },
  ooxmlBeforeCc: async (c) => {
    await fresh(c, ["one"]);
    const cc = await blockTab(c);
    cc.getRange("Whole").insertOoxml(pkg(dividerSdt("A", "A", false)), "Before");
    await c.sync();
  },
  ooxmlAfterCc: async (c) => {
    await fresh(c, ["one"]);
    const cc = await blockTab(c);
    cc.getRange("Whole").insertOoxml(pkg(dividerSdt("B", "B", false) + contentSdt("B", "B")), "After");
    await c.sync();
  },
  paraBeforeThenReplace: async (c) => {
    await fresh(c, ["one"]);
    const cc = await blockTab(c);
    const p = cc.insertParagraph("", "Before");
    await c.sync();
    p.insertOoxml(pkg(dividerSdt("A", "A", false)), "Replace");
    await c.sync();
  },
  paraBeforeThenCc: async (c) => {
    await fresh(c, ["one"]);
    const cc = await blockTab(c);
    const p = cc.insertParagraph("Title", "Before");
    await c.sync();
    const d = p.insertContentControl();
    d.tag = "wta:div:A:n";
    await c.sync();
  },
  hiddenText: async (c) => {
    await fresh(c, ["visible", "secret"]);
    const ps = c.document.body.paragraphs;
    ps.load("items");
    await c.sync();
    ps.items[1].font.hidden = true;
    await c.sync();
    ps.load("items/text");
    await c.sync();
    return "texts=" + JSON.stringify(ps.items.map((p) => p.text));
  },
  copyCcOoxml: async (c) => {
    await fresh(c, ["one"]);
    const cc = await blockTab(c);
    const ox = cc.getRange("Whole").getOoxml();
    await c.sync();
    cc.getRange("Whole").insertOoxml(ox.value, "After");
    await c.sync();
  },
};

/* global Office */
const lines = [];
const rlog = (msg) => {
  lines.push(String(msg));
  try {
    Office.context.document.settings.set("wta.debug", lines.join("\n"));
    Office.context.document.settings.saveAsync(() => {});
  } catch (e) {
    /* ignore */
  }
};

export async function runExperiments() {
  rlog("start " + navigator.userAgent);
  window.addEventListener("error", (e) => rlog("error " + e.message));
  window.addEventListener("unhandledrejection", (e) => rlog("rejection " + (e.reason && e.reason.message)));
  const out = [];
  for (const [name, fn] of Object.entries(EXPS)) {
    let r = "";
    try {
      r = await Word.run(async (c) => {
        const extra = await fn(c);
        return (extra ? extra + " | " : "") + (await dump(c));
      });
    } catch (e) {
      r = "ERR " + (e.message || e) + " " + JSON.stringify(e.debugInfo || {}).slice(0, 200);
    }
    out.push(name + ": " + r);
    rlog(name + ": " + r);
  }
  await Word.run(async (c) => {
    c.document.body.clear();
    await c.sync();
    c.document.body.insertParagraph("WTA-SELFTEST " + JSON.stringify({ platform: "exp", canHide: true, log: out.map((x) => ({ ok: true, name: x, r: "" })) }), "End");
    await c.sync();
  });
}

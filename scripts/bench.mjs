#!/usr/bin/env node
// Speed benchmark in real Word for Mac.
//
//   npm run bench -- --setup      once: adds the "Tabs Bench" add-in to Word, then restart Word
//   npm run bench                 measures; prints a summary and compares with the baseline
//   npm run bench -- --baseline   ...and saves this run as the new baseline
//
// How it works: this script serves addin/ from this folder on https://localhost:47914
// (the installed add-in on :47913 is left alone), writes a test document that opens
// the bench add-in by itself, opens it in Word, and waits for the panel to post its
// timings (addin/src/bench.js). Then it closes the document without saving. Repeat.
//
// Options: --runs 5  --tabs 3  --paras 30  --adds 5  --selects 4  --gap 1200
//          --cached (the document already remembers its tab list, like one used with the panel before)
//          --keep-open (leave the last document open)  --verbose (print the panel's log)
//          --screen (also measure when the page really changes on screen: watches the test
//                      document's window, even behind other windows, with scripts/wincap.swift;
//                      needs Xcode's command line tools and Screen Recording permission)
//          --selftest (instead of measuring, run the full self-test of addin/src/selftest.js
//                      on this checkout's code, in a one-tab document)
//          --script file.js (instead of measuring, run that module's default export in the panel:
//                      it gets { api, app, osa, log } and its return value is printed; `osa(src)`
//                      runs AppleScript here, e.g. to type into Word. --raw: the panel itself does not start)
import https from "node:https";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { execFile, spawn } from "node:child_process";
import { promisify } from "node:util";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import { dividerSdt } from "../addin/src/word.js";
import { TAB_PREFIX } from "../addin/src/docx.js";

const run = promisify(execFile);
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const WWW = path.join(ROOT, "addin");
const APP = path.join(os.homedir(), "Library", "Application Support", "WordTabAdditions");
const PORT = 47914;
const MANIFEST = path.join(ROOT, "scripts", "manifest.bench.xml");
const ADDIN_ID = "6b1f0c2e-7d4a-4c1e-9a53-b3e2f0d1a7c4";
const OUT = path.join(ROOT, ".bench");
// Bump when what is measured changes, so old baselines are not compared with new numbers.
const BENCH_VERSION = 2;
const WEF = path.join(os.homedir(), "Library", "Containers", "com.microsoft.Word", "Data", "Documents", "wef");

// ---- options -------------------------------------------------------------------------------
const argv = process.argv.slice(2);
const flag = (n) => argv.includes("--" + n);
const num = (n, d) => {
  const i = argv.indexOf("--" + n);
  return i >= 0 ? Number(argv[i + 1]) : d;
};
const opt = {
  runs: num("runs", 5),
  tabs: num("tabs", 3),
  paras: num("paras", 30),
  adds: num("adds", 5),
  selects: num("selects", 4),
  gapMs: num("gap", 1200),
  timeoutMs: num("timeout", 120) * 1000,
  cached: flag("cached"),
};
if (flag("selftest")) Object.assign(opt, { runs: 1, tabs: 1 });
const scriptArg = (() => {
  const i = argv.indexOf("--script");
  return i >= 0 ? path.resolve(argv[i + 1]) : null;
})();
if (scriptArg) opt.runs = 1;

// ---- AppleScript ------------------------------------------------------------------------------
// Runs AppleScript from stdin, with arguments.
async function osaRun(script, ...args) {
  return new Promise((resolve, reject) => {
    const p = execFile("osascript", ["-", ...args], (err, stdout, stderr) =>
      err ? reject(new Error("AppleScript failed: " + (stderr || err.message).trim())) : resolve(stdout.trim())
    );
    p.stdin.end(script);
  });
}

// ---- setup: put the bench manifest into Word's add-in folder ----------------------------------
async function setup() {
  const dest = path.join(WEF, "word-tab-additions-bench.xml");
  try {
    fs.mkdirSync(WEF, { recursive: true });
    fs.copyFileSync(MANIFEST, dest);
  } catch (e) {
    // macOS may not let this process write into Word's folder; Word can write it itself.
    await osaRun(
      `on run argv
  set theText to read (POSIX file (item 1 of argv)) as «class utf8»
  tell application "Microsoft Word"
    set d to make new document
    set content of text object of d to theText
    save as d file name (item 2 of argv) file format format text
    try
      close active document saving no
    end try
  end tell
end run`,
      MANIFEST,
      dest
    );
  }
  console.log("Added the Tabs Bench add-in to Word. Quit Word completely and open it again, then run: npm run bench");
}

// ---- the test document ----------------------------------------------------------------------
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const LOREM =
  "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris.";

async function makeDocument(file) {
  const base = await JSZip.loadAsync(fs.readFileSync(path.join(ROOT, "test", "fixtures", "three-tabs-beta-showing.docx")));
  const xml = await base.file("word/document.xml").async("string");
  const head = xml.slice(0, xml.indexOf("<w:body>") + "<w:body>".length);
  const tail = xml.slice(xml.indexOf("<w:sectPr"));
  const ids = [];
  let body = "";
  for (let i = 0; i < opt.tabs; i++) {
    const id = "bench" + i;
    const name = `Tab ${i + 1}`;
    ids.push(id);
    let paras = "";
    for (let p = 0; p < opt.paras; p++) paras += `<w:p><w:r><w:t>${esc(`${name}, paragraph ${p + 1}. ${LOREM}`)}</w:t></w:r></w:p>`;
    if (flag("selftest")) paras = `<w:p><w:r><w:t>First tab text</w:t></w:r></w:p>`;
    body +=
      dividerSdt(id, name, i === 0) +
      `<w:sdt><w:sdtPr><w:alias w:val="${esc(name)}"/><w:tag w:val="${TAB_PREFIX}${id}"/><w15:appearance w15:val="hidden"/></w:sdtPr><w:sdtContent>${paras}</w:sdtContent></w:sdt>`;
  }
  base.file("word/document.xml", head + body + "<w:p/>" + tail);

  // Make the document open the bench add-in's panel by itself.
  const prop = (n, v) => `<we:property name="${n}" value="${esc(JSON.stringify(v))}"/>`;
  base.file(
    "word/webextensions/webextension1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{5F4379C9-375E-4E3A-BFAA-56043AF50D02}"><we:reference id="${ADDIN_ID}" version="1.0.0.0" store="developer" storeType="Registry"/><we:alternateReferences/><we:properties>${opt.cached ? prop("wta.tabs", ids.map((id, i) => ({ id, name: `Tab ${i + 1}` }))) : ""}${prop("wta.activeId", ids[0])}${prop("wta.mode", "single")}${prop("Office.AutoShowTaskpaneWithDocument", true)}</we:properties><we:bindings/><we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></we:webextension>`
  );
  base.file(
    "word/webextensions/taskpanes.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"><wetp:taskpane dockstate="right" visibility="1" width="350" row="0"><wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>`
  );
  base.file(
    "word/webextensions/_rels/taskpanes.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"/></Relationships>`
  );
  let types = await base.file("[Content_Types].xml").async("string");
  types = types.replace(
    "</Types>",
    `<Override PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/><Override PartName="/word/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/></Types>`
  );
  base.file("[Content_Types].xml", types);
  let rels = await base.file("_rels/.rels").async("string");
  rels = rels.replace(
    "</Relationships>",
    `<Relationship Id="rIdWta" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="word/webextensions/taskpanes.xml"/></Relationships>`
  );
  base.file("_rels/.rels", rels);
  fs.writeFileSync(file, await base.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
}

// ---- the local server ---------------------------------------------------------------------------
const TYPES = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".png": "image/png", ".json": "application/json", ".xml": "application/xml" };
let waiting = null; // resolves with the next posted result

function send(res, code, body, type = "text/plain") {
  res.writeHead(code, { "Content-Type": type, "Cache-Control": "no-store" });
  res.end(body);
}

function serveFile(res, root, rel) {
  const p = path.resolve(root, "." + path.posix.normalize("/" + rel));
  if (!p.startsWith(root + path.sep) || !fs.existsSync(p) || !fs.statSync(p).isFile()) return send(res, 404, "not found");
  send(res, 200, fs.readFileSync(p), TYPES[path.extname(p)] || "application/octet-stream");
}

async function serveOffice(res, rel) {
  const local = path.resolve(APP, "office-cache", "." + path.posix.normalize("/" + rel));
  if (!local.startsWith(path.join(APP, "office-cache") + path.sep)) return send(res, 404, "not found");
  if (!fs.existsSync(local)) {
    try {
      const r = await fetch("https://appsforoffice.microsoft.com/lib/1/hosted/" + rel);
      if (!r.ok) return send(res, r.status, "not found");
      fs.mkdirSync(path.dirname(local), { recursive: true });
      fs.writeFileSync(local, Buffer.from(await r.arrayBuffer()));
    } catch (e) {
      return send(res, 502, "Office.js not available offline");
    }
  }
  send(res, 200, fs.readFileSync(local), "text/javascript");
}

function startServer() {
  const certs = path.join(APP, "certs");
  if (!fs.existsSync(path.join(certs, "localhost.pem"))) {
    throw new Error(`No local certificate in ${certs}. Install the add-in first (./install.sh --from-source).`);
  }
  const server = https.createServer(
    { key: fs.readFileSync(path.join(certs, "localhost-key.pem")), cert: fs.readFileSync(path.join(certs, "localhost.pem")) },
    async (req, res) => {
      const url = new URL(req.url, "https://localhost");
      const p = url.pathname;
      if (p === "/api/bench/config")
        return send(res, 200, JSON.stringify({ adds: opt.adds, selects: opt.selects, gapMs: opt.gapMs, selftest: flag("selftest"), script: !!scriptArg, raw: flag("raw"), screen: flag("screen") }), "application/json");
      if (req.method === "POST" && p === "/api/bench/capture") {
        startCapture();
        return send(res, 204, "");
      }
      if (p === "/api/bench/script.js" && scriptArg) return send(res, 200, fs.readFileSync(scriptArg), "text/javascript");
      if (req.method === "POST" && p === "/api/bench/osa") {
        let body = "";
        for await (const chunk of req) body += chunk;
        try {
          return send(res, 200, await osaRun(body));
        } catch (e) {
          return send(res, 500, e.message);
        }
      }
      if (req.method === "POST" && (p === "/api/bench/result" || p === "/api/log")) {
        let body = "";
        for await (const chunk of req) body += chunk;
        send(res, 204, "");
        if (p === "/api/log") {
          if (flag("verbose")) console.log("  [panel]", body);
        } else if (waiting) waiting(JSON.parse(body));
        return;
      }
      if (p.startsWith("/office/")) return serveOffice(res, p.slice("/office/".length));
      serveFile(res, WWW, p === "/" ? "taskpane.html" : decodeURIComponent(p.slice(1)));
    }
  );
  return new Promise((resolve, reject) => {
    server.once("error", (e) => reject(e.code === "EADDRINUSE" ? new Error(`Port ${PORT} is busy (another bench running?)`) : e));
    server.listen(PORT, "127.0.0.1", () => resolve(server));
  });
}

// ---- one run ------------------------------------------------------------------------------------
// ---- --screen: when the page really changes ---------------------------------------------------
// scripts/wincap.swift watches the test document's window and prints a line for
// every frame Word draws: wall-clock ms, how many of 20 bands of the page changed
// (3+ is the page changing; 1 is the blinking cursor), and whether the pane did.
const WINCAP = path.join(OUT, "wincap");
let capture = null; // { proc, frames: [{ t, bands, pane }], title }
let currentDoc = null;

async function buildWincap() {
  const src = path.join(ROOT, "scripts", "wincap.swift");
  if (fs.existsSync(WINCAP) && fs.statSync(WINCAP).mtimeMs >= fs.statSync(src).mtimeMs) return;
  fs.mkdirSync(OUT, { recursive: true });
  console.log("Building scripts/wincap.swift (once)...");
  await run("swiftc", ["-O", src, "-o", WINCAP]);
}

function startCapture() {
  stopCapture();
  const frames = [];
  const proc = spawn(WINCAP, ["600", "350", path.basename(currentDoc, ".docx")]);
  let buf = "";
  proc.stdout.on("data", (d) => {
    buf += d;
    let nl;
    while ((nl = buf.indexOf("\n")) >= 0) {
      const line = buf.slice(0, nl);
      buf = buf.slice(nl + 1);
      const m = /^([\d.]+) (\d+) (\S+)/.exec(line);
      if (m) frames.push({ t: Number(m[1]), bands: Number(m[2]), pane: m[3] === "PANE" });
      else if (/ERROR|NO WORD/.test(line)) console.warn("  screen capture: " + line);
    }
  });
  capture = { proc, frames };
}

function stopCapture() {
  if (capture) capture.proc.kill();
  const c = capture;
  capture = null;
  return c;
}

// For each add and switch: ms from the click until the page changed on screen
// (null when nothing visible changed, e.g. adding a tab after an empty one).
function screenTimes(r, frames) {
  const acts = [...(r.add || []), ...(r.select || [])].filter((a) => a.at).sort((a, b) => a.at - b.at);
  acts.forEach((a, i) => {
    const end = acts[i + 1]?.at ?? Infinity;
    const f = frames.find((x) => x.bands >= 3 && x.t >= a.at && x.t < end);
    a.screenMs = f ? Math.round(f.t - a.at) : null;
  });
}

async function oneRun(i, dir) {
  const file = path.join(dir, `wta-bench-${Date.now()}-${i}.docx`);
  currentDoc = file;
  await makeDocument(file);
  const result = new Promise((resolve, reject) => {
    const t = setTimeout(
      () => reject(new Error(`No result after ${opt.timeoutMs / 1000}s. Did you run --setup and restart Word? Is the Tabs Bench panel open?`)),
      opt.timeoutMs
    );
    waiting = (r) => {
      clearTimeout(t);
      resolve(r);
    };
  });
  const openedAt = Date.now();
  await run("open", ["-a", "Microsoft Word", file]);
  try {
    const r = await result;
    // macOS slows Word down when it is not the front app (Word then answers the
    // panel in ~100 ms steps), so such numbers are not what a user in Word sees.
    r.wordInFront = await osaRun('tell application "System Events" to get name of first process whose frontmost is true')
      .then((n) => n === "Microsoft Word")
      .catch(() => undefined);
    if (r.selftest || flag("selftest") || scriptArg) return r;
    if (!r.load) throw new Error("The panel did not load: " + r.errors.join("; "));
    r.load.openToTabsShown = Math.round(r.load.tabsShownEpoch - openedAt);
    r.load.openToPanelStart = Math.round(r.startedAt - openedAt);
    const cap = stopCapture();
    if (flag("screen")) {
      if (cap) screenTimes(r, cap.frames);
      else r.errors.push("--screen: no capture (is Screen Recording allowed for this terminal?)");
    }
    return r;
  } finally {
    stopCapture();
    waiting = null;
    if (!(flag("keep-open") && i === opt.runs - 1)) {
      await osaRun(
        `on run argv
  tell application "Microsoft Word"
    close document (item 1 of argv) saving no
  end tell
end run`,
        path.basename(file)
      ).catch((e) => console.warn("  could not close the test document:", e.message));
      fs.rmSync(file, { force: true });
    }
  }
}

// ---- summary ------------------------------------------------------------------------------------
const median = (xs) => {
  const s = xs.filter((x) => typeof x === "number" && !Number.isNaN(x)).sort((a, b) => a - b);
  if (!s.length) return undefined;
  const m = s.length >> 1;
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
};
const r1 = (x) => (x === undefined ? undefined : Math.round(x));

function summarize(runs) {
  const metrics = {};
  const put = (k, xs) => {
    const v = median(xs);
    if (v !== undefined) metrics[k] = r1(v);
  };
  // Headline numbers (lower is better).
  put("load.tabsShown", runs.map((r) => r.load.marks["tabs-shown"]));
  put("load.openToTabsShown", runs.map((r) => r.load.openToTabsShown));
  const okAdds = (r) => r.add.filter((a) => a.ok);
  const okSelects = (r) => r.select.filter((a) => a.ok);
  put("add.ms", runs.flatMap((r) => okAdds(r).map((a) => a.ms)));
  put("select.ms", runs.flatMap((r) => okSelects(r).map((a) => a.ms)));
  // Until Word has stored everything as well (the next change waits for this).
  put("add.settledMs", runs.flatMap((r) => okAdds(r).map((a) => a.settledMs ?? a.ms)));
  put("select.settledMs", runs.flatMap((r) => okSelects(r).map((a) => a.settledMs ?? a.ms)));
  // --screen: until the page really changed on screen.
  put("add.screenMs", runs.flatMap((r) => okAdds(r).map((a) => a.screenMs)));
  put("select.screenMs", runs.flatMap((r) => okSelects(r).map((a) => a.screenMs)));
  // Where the time goes.
  for (const k of ["htmlReceived", "domContentLoaded", "main-js", "office-ready"]) put("load.mark." + k, runs.map((r) => r.load.marks[k]));
  const keys = (pick) => [...new Set(runs.flatMap(pick))];
  for (const k of keys((r) => Object.keys(r.load.spans))) put("load.span." + k, runs.map((r) => r.load.spans[k]));
  for (const k of keys((r) => okAdds(r).flatMap((a) => Object.keys(a.spans)))) put("add.span." + k, runs.flatMap((r) => okAdds(r).map((a) => a.spans[k])));
  for (const k of keys((r) => okSelects(r).flatMap((a) => Object.keys(a.spans)))) put("select.span." + k, runs.flatMap((r) => okSelects(r).map((a) => a.spans[k])));
  for (const k of keys((r) => r.load.resources.map((x) => x.name))) {
    put("load.res." + k, runs.map((r) => (r.load.resources.find((x) => x.name === k) || {}).end));
  }
  // How adding scales with the number of tabs.
  const byCount = {};
  for (const r of runs) for (const a of okAdds(r)) (byCount[a.tabsBefore] ||= []).push(a.ms);
  for (const [n, xs] of Object.entries(byCount)) put(`add.withTabs.${n}`, xs);
  return metrics;
}

function printTable(metrics, baseline) {
  const rows = Object.entries(metrics).map(([k, v]) => {
    const b = baseline?.[k];
    let delta = "";
    if (typeof b === "number" && b > 0) {
      const d = v - b;
      delta = `${d >= 0 ? "+" : ""}${d} ms (${d >= 0 ? "+" : ""}${Math.round((d / b) * 100)}%)`;
    }
    return [k, String(v), b === undefined ? "" : String(b), delta];
  });
  const w = [0, 1, 2].map((i) => Math.max(...rows.map((r) => r[i].length), ["metric", "ms", "baseline"][i].length));
  console.log(["metric".padEnd(w[0]), "ms".padStart(w[1]), "baseline".padStart(w[2]), "change"].join("  "));
  for (const r of rows) console.log([r[0].padEnd(w[0]), r[1].padStart(w[1]), r[2].padStart(w[2]), r[3]].join("  "));
}

// ---- main ---------------------------------------------------------------------------------------
async function selftest() {
  const server = await startServer();
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wta-bench-"));
  try {
    const r = await oneRun(0, dir);
    for (const s of r.selftest || []) {
      console.log(`${s.ok ? "ok  " : "FAIL"} ${s.name}: ${s.ok ? JSON.stringify(s.r) : s.err}`);
      if (s.d && flag("verbose")) console.log("       " + s.d);
    }
    for (const e of r.errors) console.log("ERROR " + e);
    console.log(r.ok ? "\nSelf-test passed." : "\nSelf-test FAILED.");
    if (!r.ok) process.exitCode = 1;
  } finally {
    server.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

async function script() {
  const server = await startServer();
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wta-bench-"));
  try {
    const r = await oneRun(0, dir);
    console.log(JSON.stringify(r.script, null, 2));
    for (const e of r.errors) console.log("ERROR " + e);
    if (!r.ok) process.exitCode = 1;
  } finally {
    server.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

async function main() {
  if (flag("setup")) return setup();
  if (flag("selftest")) return selftest();
  if (scriptArg) return script();
  if (flag("screen")) await buildWincap();
  const server = await startServer();
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "wta-bench-"));
  console.log(`Bench: ${opt.runs} runs, ${opt.tabs} tabs x ${opt.paras} paragraphs, ${opt.adds} adds, ${opt.selects} tab switches per run${opt.cached ? ", cached tab list" : ""}`);
  const runs = [];
  try {
    for (let i = 0; i < opt.runs; i++) {
      const r = await oneRun(i, dir);
      runs.push(r);
      const adds = r.add.map((a) => a.ms).join(", ");
      console.log(
        `  run ${i + 1}: tabs shown ${r1(r.load.marks["tabs-shown"])} ms after panel start (${r.load.openToTabsShown} ms after opening the file); add: ${adds} ms` +
          (r.ok ? "" : `  ERRORS: ${r.errors.join("; ")}`)
      );
    }
  } finally {
    server.close();
    fs.rmSync(dir, { recursive: true, force: true });
  }

  const metrics = summarize(runs);
  fs.mkdirSync(OUT, { recursive: true });
  const basePath = path.join(OUT, "baseline.json");
  const saved = fs.existsSync(basePath) ? JSON.parse(fs.readFileSync(basePath, "utf8")) : null;
  const workload = (o, v) => JSON.stringify([v, o.tabs, o.paras, o.adds, o.selects, o.gapMs, ...(o.cached ? ["cached"] : [])]);
  const baseline = saved && workload(saved.options, saved.version) === workload(opt, BENCH_VERSION) ? saved.metrics : null;
  const record = { version: BENCH_VERSION, at: new Date().toISOString(), options: opt, metrics, runs };
  fs.writeFileSync(path.join(OUT, "last.json"), JSON.stringify(record, null, 2));
  console.log("");
  printTable(metrics, baseline);
  if (saved && !baseline) console.log("\n(Not compared: the baseline was made with other options or an older version of this bench.)");
  if (runs.some((r) => r.wordInFront === false))
    console.log("\nWord was not the front app during some runs: macOS slows it down then, so these numbers are higher than in use. Keep Word in front while measuring.");
  const failed = runs.some((r) => !r.ok);
  if (failed) console.log("\nSome steps failed (see the errors above); the numbers are not reliable.");
  if (flag("baseline") && failed) console.log("Baseline not saved.");
  else if (flag("baseline")) {
    fs.writeFileSync(basePath, JSON.stringify(record, null, 2));
    console.log(`\nSaved as baseline: ${path.relative(ROOT, basePath)}`);
  }
  console.log(`\nAll numbers are medians. Full results: ${path.relative(ROOT, path.join(OUT, "last.json"))}`);
  if (failed) process.exitCode = 1;
}

main().catch((e) => {
  console.error(e.message || e);
  process.exit(1);
});

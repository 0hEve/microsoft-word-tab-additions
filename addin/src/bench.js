// Speed benchmark that runs inside real Word. Only loaded when the panel's
// address has ?bench (see scripts/manifest.bench.xml); scripts/bench.mjs
// serves this page, opens a test document, and collects what this posts.
//
// Measures:
//   load:   panel page start -> tab list shown (and the steps in between)
//   add:    "+" clicked -> Word shows the new tab (the list shows it instantly)
//   select: clicking a tab -> Word shows it (the list itself updates instantly)
//   ...settledMs: until Word has also stored the tab that left (the next change waits for it)
//   ...screenMs (--screen): until the page really changed on screen
import * as perf from "./perf.js";

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const round = (n) => Math.round(n * 10) / 10;

async function waitFor(check, ms) {
  const end = Date.now() + ms;
  while (!check()) {
    if (Date.now() > end) throw new Error("timed out");
    await sleep(20);
  }
}

// Spans recorded since `from`, as { "add/word/sync/applyView": ms, ... } (summed if repeated).
function spansSince(from) {
  const out = {};
  for (const r of perf.list(from)) if (r.ms != null) out[r.name] = round((out[r.name] || 0) + r.ms);
  return out;
}

function loadTimeline() {
  const marks = {};
  for (const r of perf.list()) if (r.ms == null && !(r.name in marks)) marks[r.name] = round(r.at);
  const nav = performance.getEntriesByType("navigation")[0];
  const resources = performance
    .getEntriesByType("resource")
    .filter((e) => e.startTime < (marks["tabs-shown"] ?? Infinity) && !/bench/.test(e.name))
    .map((e) => ({
      name: new URL(e.name, location.href).pathname,
      start: round(e.startTime),
      end: round(e.responseEnd),
      kb: e.transferSize ? round(e.transferSize / 1024) : undefined,
    }));
  return {
    marks: {
      htmlReceived: nav ? round(nav.responseEnd) : undefined,
      domContentLoaded: nav ? round(nav.domContentLoadedEventEnd) : undefined,
      ...marks,
    },
    spans: Object.fromEntries(Object.entries(spansSince(0)).filter(([k]) => k.startsWith("load"))),
    resources,
  };
}

export const benchConfig = async () => {
  try {
    return await (await fetch("api/bench/config", { cache: "no-store" })).json();
  } catch (e) {
    return {};
  }
};

// Developer experiments (`npm run bench -- --script file.js`).
async function runScript(api, app) {
  const result = { ok: true, errors: [] };
  const osa = async (src) => {
    const r = await fetch("api/bench/osa", { method: "POST", body: src });
    const text = await r.text();
    if (!r.ok) throw new Error(text);
    return text;
  };
  const lines = [];
  const log = (...xs) => lines.push(xs.map((x) => (typeof x === "string" ? x : JSON.stringify(x))).join(" "));
  try {
    const mod = await import(new URL("api/bench/script.js?t=" + Date.now(), location.href).href);
    result.script = { value: await mod.default({ api, app, osa, log, sleep }), log: lines };
  } catch (e) {
    result.ok = false;
    result.script = { log: lines };
    result.errors.push(String((e && e.stack) || e));
  }
  await fetch("api/bench/result", { method: "POST", body: JSON.stringify(result) }).catch(() => {});
}

export async function runBench(api, app) {
  const result = { ok: true, errors: [], startedAt: performance.timeOrigin };
  let cfg = { adds: 5, selects: 4, gapMs: 1200, ...(await benchConfig()) };
  if (cfg.script) return runScript(api, app);
  if (cfg.selftest) {
    // Run the full self-test on this checkout's code instead of measuring.
    try {
      const { runSelfTest } = await import("./selftest.js");
      result.selftest = await runSelfTest(api, app, { inWindowOnly: true });
      result.ok = result.selftest.every((x) => x.ok);
    } catch (e) {
      result.ok = false;
      result.errors.push(String((e && e.message) || e));
    }
    await fetch("api/bench/result", { method: "POST", body: JSON.stringify(result) }).catch(() => {});
    return;
  }
  try {
    await waitFor(() => app.state.tabs.length > 0, 60000);
    // The list shows before loading finishes; wait for it, so every load step is recorded.
    await waitFor(() => perf.list().some((r) => r.name === "load" && r.ms != null), 60000);
    result.load = loadTimeline();
    result.load.tabsShownEpoch = performance.timeOrigin + result.load.marks["tabs-shown"];
    result.load.tabCount = app.state.tabs.length;

    // Let the selection-change check that follows loading finish first.
    await sleep(cfg.gapMs);

    // --screen: the bench watches Word's window from now on, to see when a tab really shows.
    if (cfg.screen) {
      await fetch("api/bench/capture", { method: "POST" }).catch(() => {});
      await sleep(1500);
    }

    result.add = [];
    for (let i = 0; i < cfg.adds; i++) {
      const n = app.state.tabs.length;
      const from = perf.count();
      const t = perf.now();
      await app.actions.add();
      const ms = perf.now() - t;
      // Done for the user; then Word finishes storing (the next change waits for that).
      await api.idle();
      const settledMs = perf.now() - t;
      const ok = app.state.tabs.length === n + 1;
      if (!ok) result.errors.push(`add #${i + 1}: tab count ${n} -> ${app.state.tabs.length}`);
      result.add.push({ ms: round(ms), settledMs: round(settledMs), at: performance.timeOrigin + t, tabsBefore: n, ok, spans: spansSince(from) });
      await sleep(cfg.gapMs);
    }

    result.select = [];
    for (let i = 0; i < cfg.selects; i++) {
      const tabs = app.state.tabs;
      const target = tabs[i % 2 === 0 ? 0 : tabs.length - 1];
      const from = perf.count();
      const t = perf.now();
      await app.actions.select(target.id);
      const ms = perf.now() - t;
      await api.idle();
      const settledMs = perf.now() - t;
      const spans = spansSince(from);
      // The list switches before Word does; Word finished only if it was asked to.
      const ok = spans["select/word"] != null && app.state.activeId === target.id;
      if (!ok) result.errors.push(`select #${i + 1}: Word did not switch`);
      result.select.push({ ms: round(ms), settledMs: round(settledMs), at: performance.timeOrigin + t, tabs: tabs.length, ok, spans });
      await sleep(cfg.gapMs);
    }
  } catch (e) {
    result.ok = false;
    result.errors.push(String((e && e.message) || e));
  }
  result.ok = result.ok && result.errors.length === 0;
  await fetch("api/bench/result", { method: "POST", body: JSON.stringify(result) }).catch(() => {});
}

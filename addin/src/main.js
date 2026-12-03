/* global Office */
import { startApp } from "./app.js";
import { createWordBackend } from "./backend.js";
import { applyTheme } from "./theme.js";
import { mark } from "./perf.js";

mark("main-js");

Office.onReady((info) => {
  mark("office-ready");
  applyTheme();
  if (info.host !== Office.HostType.Word) {
    document.getElementById("app").textContent = "This add-in works in Microsoft Word.";
    return;
  }
  const api = createWordBackend();
  const app = startApp(api, { platform: String(Office.context.platform || "") });
  try {
    Office.addin.onVisibilityModeChanged((args) => app.paneVisibility(args.visibilityMode));
  } catch (e) {
    /* needs the shared runtime (Word 2021+ / Microsoft 365) */
  }
  const params = new URLSearchParams(location.search);
  if (params.has("bench")) {
    import("./bench.js").then((m) => m.runBench(api, app, params.get("bench")));
  } else if (params.get("selftest") === "pane") {
    import("./selftest.js").then((m) => m.runPaneTest(api));
  } else if (params.has("selftest")) {
    import("./selftest.js").then((m) => m.runSelfTest(api, app));
  }
});

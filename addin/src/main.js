/* global Office */
import { startApp } from "./app.js";
import { createWordBackend } from "./backend.js";
import { applyTheme } from "./theme.js";

Office.onReady((info) => {
  applyTheme();
  if (info.host !== Office.HostType.Word) {
    document.getElementById("app").textContent = "This add-in works in Microsoft Word.";
    return;
  }
  if (new URLSearchParams(location.search).get("selftest") === "exp") {
    import("./experiments.js").then((m) => m.runExperiments());
    return;
  }
  const api = createWordBackend();
  const app = startApp(api, { platform: String(Office.context.platform || "") });
  if (new URLSearchParams(location.search).has("selftest")) {
    import("./selftest.js").then((m) => m.runSelfTest(api, app));
  }
});

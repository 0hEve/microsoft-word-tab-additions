/* global Office */
// Match Word: use Office's theme colours when Word shares them, otherwise follow the system.
function luminance(hex) {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex || "");
  if (!m) return null;
  const n = parseInt(m[1], 16);
  const [r, g, b] = [(n >> 16) & 255, (n >> 8) & 255, n & 255].map((v) => v / 255);
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

export function applyTheme() {
  const root = document.documentElement;
  const set = () => {
    let theme = null;
    try {
      const t = Office.context.officeTheme;
      const l = t && luminance(t.bodyBackgroundColor);
      if (l !== null && l !== undefined) theme = l < 0.5 ? "dark" : "light";
    } catch (e) {
      /* not available here */
    }
    if (theme) root.dataset.theme = theme;
    else delete root.dataset.theme; // CSS falls back to the system setting
  };
  set();
  try {
    Office.context.document.addHandlerAsync(Office.EventType.OfficeThemeChanged, set);
  } catch (e) {
    /* not supported in this host */
  }
  window.matchMedia?.("(prefers-color-scheme: dark)").addEventListener?.("change", set);
}

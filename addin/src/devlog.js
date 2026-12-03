// Sends a line to the local helper's debug log (developer checks only).
export function devlog(...parts) {
  const line = parts.map((p) => (typeof p === "string" ? p : JSON.stringify(p))).join(" ");
  try {
    fetch("api/log", { method: "POST", body: line }).catch(() => {});
  } catch (e) {
    /* ignore */
  }
}

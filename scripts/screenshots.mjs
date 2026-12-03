// Makes the panel screenshots used in the README. Run: npm run screenshots
// Needs a Chromium for Playwright (set CHROMIUM_PATH, or `npx playwright install chromium`).
import { createServer } from "node:http";
import { readFile } from "node:fs/promises";
import { extname, join, resolve } from "node:path";
import { chromium } from "playwright-core";

const root = resolve(".");
const types = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".png": "image/png" };
const server = createServer(async (req, res) => {
  try {
    const p = join(root, decodeURIComponent(new URL(req.url, "http://x").pathname));
    const body = await readFile(p);
    res.writeHead(200, { "content-type": types[extname(p)] || "application/octet-stream" });
    res.end(body);
  } catch {
    res.writeHead(404).end();
  }
}).listen(0);
const base = `http://127.0.0.1:${server.address().port}/scripts/shots/`;

const browser = await chromium.launch({ executablePath: process.env.CHROMIUM_PATH || undefined });
const shot = async (file, { theme, html = "panel.html", w = 300, h = 360, act } = {}) => {
  const page = await browser.newPage({ viewport: { width: w, height: h }, deviceScaleFactor: 2, colorScheme: theme || "light" });
  await page.goto(base + html + (theme ? `?theme=${theme}` : ""));
  await page.waitForSelector(".tab");
  if (act) await act(page);
  await page.waitForTimeout(250);
  await page.screenshot({ path: `docs/images/${file}` });
  await page.close();
  console.log("wrote docs/images/" + file);
};

const openTabMenu = async (p) => {
  await p.hover('.tab[data-id="t2"]');
  await p.click('.tab[data-id="t2"] .tab-more');
};
const openDocMenu = async (p) => p.click('[data-act="doc-menu"]');
const rename = async (p) => {
  await p.dblclick('.tab[data-id="t3"] .tab-name');
  await p.keyboard.press("Meta+A");
  await p.keyboard.type("Meeting notes – March");
};
const drag = async (p) => {
  const b = await p.locator('.tab[data-id="t4"]').boundingBox();
  await p.mouse.move(b.x + 60, b.y + b.height / 2);
  await p.mouse.down();
  await p.mouse.move(b.x + 60, b.y - 20, { steps: 4 });
  await p.mouse.move(b.x + 60, b.y - 52, { steps: 6 });
};

await shot("panel-light.png", { theme: "light" });
await shot("panel-dark.png", { theme: "dark" });
await shot("tab-menu-light.png", { theme: "light", act: openTabMenu, h: 400 });
await shot("tab-menu-dark.png", { theme: "dark", act: openTabMenu, h: 400 });
await shot("doc-menu-light.png", { theme: "light", act: openDocMenu, h: 260 });
await shot("rename-light.png", { theme: "light", act: rename, h: 260 });
await shot("drag-light.png", { theme: "light", act: drag, h: 260 });
await browser.close();
server.close();

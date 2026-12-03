# Tabs for Microsoft Word

Google Docs–style tabs for Word on Mac. Split one document into tabs and switch between them from a panel at the side of Word. Everything stays in one normal `.docx` file, and the add-in runs on your Mac, so it works without internet.

![Word with the Tabs panel on the right](docs/images/word-with-tabs.png)

## What you can do

- **Switch tabs**: click a tab name. Word shows only that tab.
- **Add a tab**: click **+**.
- **Rename**: double-click a tab, or use **⋯ › Rename**.
- **Reorder**: drag a tab up or down.
- **Duplicate** or **delete**: use **⋯** next to the tab.
- **Export one tab** as PDF or Word (.docx): **⋯ › Export as…**. The export contains just that tab.
- **Export all tabs**: use **⋯** at the top of the panel. Each tab starts with a page that shows its name, like Google Docs.
- **See everything at once**: **⋯ › Show all tabs**.
- **Hide the panel**: click the **×** in its corner. Bring it back with the **Tabs** button on the **Home** tab.

The panel follows Word's light or dark look.

<p>
  <img src="docs/images/tab-menu-light.png" width="300" alt="Menu of one tab: Rename, Duplicate, Delete, Export as PDF, Export as Word">
  <img src="docs/images/panel-dark.png" width="300" alt="The tab panel in dark mode">
</p>

## Install (Mac)

You need Word for Mac from Microsoft 365, or Word 2021 or newer.

1. Open the **Terminal** app, paste this line, and press Return:

   ```bash
   curl -fsSL https://github.com/0hEve/microsoft-word-tab-additions/releases/latest/download/install.sh | bash
   ```

   - macOS asks for your password once. This lets Word trust the add-in's small local "website", which only works on your own Mac.
   - If macOS asks whether Terminal may access data from other apps, click **Allow**.

2. Quit Word completely (**Word › Quit Word**) and open it again.
3. **First time only:** go to **Home › Add-ins** and click **Tabs**. After that, the **Tabs** button stays on the **Home** tab.

### What the installer sets up

| What | Where |
| --- | --- |
| The add-in and a small helper app | `~/Library/Application Support/WordTabAdditions` |
| Starts the helper when you log in | `~/Library/LaunchAgents/com.wordtabadditions.helper.plist` |
| A certificate that only this Mac trusts (for `localhost`) | your login keychain |
| The add-in's entry in Word | Word's add-in folder (`…/com.microsoft.Word/Data/Documents/wef`) |

The helper hands the add-in to Word from your own Mac, so tabs work offline. It also keeps a copy of Microsoft's Office.js library, which every Word add-in needs.

### Updates

The helper checks for a new version **once a day** and installs it by itself. Your documents are never touched. Updates need internet; everything else works offline.

## How saving works

All your tabs live in **one ordinary .docx file**. There are no extra files.

- Each tab is a section of the document. In front of each tab sits a title page with the tab's name.
- **While the Tabs panel is open**, the other tabs are hidden on screen, using Word's own *hidden text* setting. Nothing is moved or deleted.
- **When you close the panel**, the whole document appears again: every tab, each starting with its title page. That is also what AutoSave saves from then on.
- When you open the panel again (or reopen the document), you're back on the tab you were using.

![All tabs: each tab starts with a page showing its name](docs/images/export-all-pages.png)

**Tip:** close the panel (×) before you share a file or open it on a computer without the add-in. Then the saved file shows every tab. **Export all as Word** also makes a clean copy that shows everything.

<details>
<summary>Why "close the panel" and not automatic?</summary>

Word has no way for an add-in to hide text only on screen. Whatever is hidden is also hidden in the saved file. So while you work in one tab, the other tabs are saved as hidden text. They're still there, and you can see them by turning on **Show formatting marks** (¶). Closing the panel is the moment the add-in can make everything visible again.
</details>

## Exporting

Microsoft doesn't let add-ins on a Mac save files straight to your Downloads folder. So an export opens as a **new Word window** that contains just what you exported:

- To keep it as a Word file, press **⌘S**.
- To make a PDF, choose **File › Save As…** and pick **PDF**.

## Good to know

- A document always keeps at least one tab.
- If you open a document that has no tabs yet, the whole document becomes **Tab 1**.
- After clicking in the panel, click into the page to keep typing.
- Keyboard in the panel: use ↑/↓ to move between tabs, Enter to open one, F2 to rename, and Option + ↑/↓ to move a tab.
- If you formatted some of your own text as hidden, switching tabs makes it visible again.

## Uninstall

Run this in Terminal, then restart Word:

```bash
curl -fsSL https://github.com/0hEve/microsoft-word-tab-additions/releases/latest/download/uninstall.sh | bash
```

This removes the helper, the certificate and the add-in. Your documents stay as they are.

---

## For developers

| Path | What it does |
| --- | --- |
| `addin/` | The panel (plain HTML, CSS and JavaScript, no build step). |
| `addin/src/app.js` | Panel behaviour: list, menus, rename, drag and drop. |
| `addin/src/backend.js` | Connects the panel to Word: views, settings, exports. |
| `addin/src/word.js` | Reads and changes the document: tabs, title pages, hiding. |
| `addin/src/docx.js` | Builds exported .docx files from the document's XML. |
| `addin/src/selftest.js` | Runs every action inside real Word (developer check). |
| `helper/` | The local helper (Go): https server on `localhost:47913`, certificate, Office.js cache, daily updates. |
| `manifest.xml` | Tells Word the add-in's name, ribbon button and address. |
| `install.sh`, `uninstall.sh` | Installers. |

**How a tab is stored:** each tab is a block content control tagged `wta:tab:<id>`, with the tab name as its title. The title page in front of it is a content control tagged `wta:div:<id>:f|n` (`f` = first tab, which gets no page break in front). The page breaks are runs inside the title-page paragraph, because Word skips hidden page-break runs but still applies a hidden "page break before" setting. The add-in uses Word's shared runtime, so it notices when the panel closes and shows the whole document.

```bash
npm install
npm test                        # export tests
./install.sh --from-source      # install this folder instead of the latest release (needs Go)
npm run screenshots             # redo the panel images (needs a Chromium for Playwright)
```

**Releasing:** push a tag such as `v1.2.0`. GitHub Actions builds the helper for Apple silicon and Intel, packages everything and publishes the release. Installed copies update within a day.

**Measuring speed inside Word:** `npm run bench -- --setup` adds a "Tabs Bench" add-in to Word (restart Word once). After that, `npm run bench` opens test documents in Word, then measures how long the panel takes to show the tabs, how long adding a tab takes, and how long switching tabs takes, with a breakdown per step. It serves this folder on `localhost:47914`, so the installed add-in is not touched. `--baseline` saves the run to compare later runs against (`.bench/baseline.json`). Word's timings vary from run to run, so compare medians over several runs (`--runs 10`). `--cached` measures a document that was used with the panel before (it remembers its tab list, so the panel shows it right away). `--selftest` runs the full self-test (every tab action, checking what is hidden after each one) on this checkout's code instead of measuring.

**Testing inside Word:** put `scripts/manifest.selftest.xml` into Word's add-in folder, then open a document that loads that add-in. The panel runs every action and writes the results to `~/Library/Application Support/WordTabAdditions/debug.log`.

## License

MIT

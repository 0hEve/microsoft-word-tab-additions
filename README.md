# Tabs for Microsoft Word

Google Docs–style tabs for Word on Mac. Split one document into tabs and switch between them from a panel at the side of Word. Everything stays in one normal `.docx` file, and the add-in runs on your Mac, so it works without internet.

![Word with the Tabs panel on the right](docs/images/word-with-tabs.png)

## What you can do

- **Switch tabs**: click a tab name. Word shows only that tab. While Word is still putting a long tab on the page, the tab shows a small spinner.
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

- **While the Tabs panel is open**, the page is just the tab you're in. The other tabs are kept inside the same .docx, out of the page, and come back when you open them. So select all, Delete, find & replace, word count and page count only touch the tab you're in, and you can click and type anywhere on the page.
- **Undo** works as usual. If Undo brings back the page of another tab (for example right after switching or deleting a tab), the panel switches to that tab, so nothing gets mixed up.
- **When you close the panel**, the whole document appears again: every tab, each starting with a title page with its name. That is also what AutoSave saves from then on.
- When you open the panel again (or reopen the document), you're back on the tab you were using.

![All tabs: each tab starts with a page showing its name](docs/images/export-all-pages.png)

**Tip:** close the panel (×) before you share a file or open it on a computer without the add-in. Then the saved file shows every tab. **Export all as Word** also makes a clean copy that shows everything.

<details>
<summary>Why "close the panel" and not automatic?</summary>

Word has no way for an add-in to show a tab only on screen. While you work in one tab, the other tabs are saved in the file too, but off the page, where only the add-in can see them. Closing the panel is the moment the add-in can put everything back on the page.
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
| `addin/src/word.js` | Reads and changes the document: tabs, title pages, stored tabs. |
| `addin/src/ooxml.js` | Text-only helpers for Word's OOXML: unwrap, wrap and clean a tab's content. |
| `addin/src/docx.js` | Builds exported .docx files from the document's XML. |
| `addin/src/selftest.js` | Runs every action inside real Word (developer check). |
| `helper/` | The local helper (Go): https server on `localhost:47913`, certificate, Office.js cache, daily updates. |
| `manifest.xml` | Tells Word the add-in's name, ribbon button and address. |
| `install.sh`, `uninstall.sh` | Installers. |

**How a tab is stored:** while one tab is showing, the page holds that tab's content and nothing else (no wrapper), plus a hidden bookmark `_wta_<id>` at its start that says which tab it is. Every tab also has a stored copy: Word's own OOXML in a custom XML part (namespace `urn:wordtabadditions:tab:2:<id>`); the copy of the tab on the page is refreshed whenever it leaves the page, and kept while it shows, because Word's Undo can put an earlier page back (Undo does not touch custom XML parts). The bookmark, or else the text the last switch took off the page, tells which tab came back. The tab list (order, names, what is on the page, and the last 100 deleted tabs, so a stored copy of a deleted tab that comes back, e.g. when AutoSave merges an older version of the file, is dropped instead of reappearing as a tab) is a custom XML part too (`urn:wordtabadditions:index:1`). With every tab on the page ("Show all tabs", or the panel is closed), each tab is a block content control tagged `wta:tab:<id>` with the tab name as its title, after a title page tagged `wta:div:<id>:f|n` (`f` = first tab, which gets no page break in front). Whatever leaves the page is kept: a tab switch reads the page and puts the next tab there in one batch (with a long page, in two: Word is much slower doing both at once on a long page), and the stored copy of the tab that left (plus the tab list) is written right after, before anything else happens (until then it is in the panel's memory and in Word's Undo). If the page turns out not to be the tab the panel expected (for example after Undo in Word), it is put back as it was and the panel takes a fresh look first. The add-in uses Word's shared runtime, so it notices when the panel closes and puts every tab back on the page. Documents from older versions (hidden text, or stored tabs in `urn:wordtabadditions:tab:1`) are converted when the panel opens.

```bash
npm install
npm test                        # export tests, and how many round trips to Word each tab action takes (with a fake Word)
./install.sh --from-source      # install this folder instead of the latest release (needs Go)
npm run screenshots             # redo the panel images (needs a Chromium for Playwright)
```

**Releasing:** push a tag such as `v1.2.0`. GitHub Actions builds the helper for Apple silicon and Intel, packages everything and publishes the release. Installed copies update within a day.

**Measuring speed inside Word:** `npm run bench -- --setup` adds a "Tabs Bench" add-in to Word (restart Word once). After that, `npm run bench` opens test documents in Word, then measures how long the panel takes to show the tabs, how long adding a tab takes, and how long switching tabs takes, with a breakdown per step. `add.ms` and `select.ms` are the user's wait (until Word shows the tab); `settledMs` is until Word has also stored the tab that left, which the next action waits for. Those are when Word answers the panel; `--screen` also measures when the page really changes on screen (`screenMs`), by watching the test document's window, even behind other windows (`scripts/wincap.swift`, built with Xcode's command line tools; the terminal needs Screen Recording permission). Long tabs: `--paras 2000` (about 120 pages each). It serves this folder on `localhost:47914`, so the installed add-in is not touched. `--baseline` saves the run to compare later runs against (`.bench/baseline.json`). Word's timings vary from run to run, so compare medians over several runs (`--runs 10`). `--cached` measures a document that was used with the panel before (it remembers its tab list, so the panel shows it right away). `--selftest` runs the full self-test (every tab action, checking the page after each one) on this checkout's code instead of measuring. `--script file.js` runs a module of your own in the panel instead (its default export gets `{ api, app, osa, log, sleep }`; `osa` runs AppleScript, e.g. `tell application "Microsoft Word" to type text selection text "hi"` to type like a user); add `--raw` to run it without the panel starting.

**Testing inside Word:** put `scripts/manifest.selftest.xml` into Word's add-in folder, then open a document that loads that add-in. The panel runs every action and writes the results to `~/Library/Application Support/WordTabAdditions/debug.log`.

## License

MIT

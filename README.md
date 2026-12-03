# Tabs for Microsoft Word

Google Docs–style tabs for Word. You can split one document into tabs and switch between them from a panel at the side of Word. Everything stays in one normal `.docx` file.

<p>
  <img src="docs/images/panel-light.png" width="300" alt="The tab panel in light mode">
  <img src="docs/images/panel-dark.png" width="300" alt="The tab panel in dark mode">
</p>

## What you can do

- **Switch tabs**: click a tab name. Word shows only that tab.
- **Add a tab**: click **+** at the top of the panel. You can type the new tab's name right away.
- **Rename**: double-click a tab, or use **⋯ › Rename**.
- **Reorder**: drag a tab up or down.
- **Duplicate** or **delete**: use **⋯** next to the tab.
- **Export one tab** as PDF or Word (.docx): **⋯ › Export as…**. The export contains only that tab, with no title page.
- **Export all tabs**: use **⋯** at the top of the panel. Each tab starts with a page that shows its name, like Google Docs does.
- **See the whole document at once**: **⋯ › Show all tabs**.
- **Hide the panel**: close it with the **×** in its corner. Open it again with the **Tabs** button on the **Home** tab.

The panel follows Word's light or dark look.

<p>
  <img src="docs/images/tab-menu-light.png" width="300" alt="Menu of one tab: Rename, Duplicate, Delete, Export as PDF, Export as Word">
  <img src="docs/images/doc-menu-light.png" width="300" alt="Panel menu: Show all tabs, Export all as PDF, Export all as Word">
</p>

## Install

You need Word for Mac or Windows from Microsoft 365, or Word 2021 or newer.

### Mac

1. Open the **Terminal** app and paste this line, then press Return:

   ```bash
   curl -fsSL https://0heve.github.io/microsoft-word-tab-additions/install.sh | bash
   ```

   If your Mac asks whether Terminal may access data from other apps, click **Allow**. The installer only puts one small file into Word's add-in folder.

2. Quit Word completely (**Word › Quit Word**) and open it again.
3. **First time only:** go to **Home › Add-ins** and click **Tabs**. After that, the **Tabs** button stays on the **Home** tab.

### Windows

1. Open **PowerShell** and paste this line, then press Enter:

   ```powershell
   irm https://0heve.github.io/microsoft-word-tab-additions/install.ps1 | iex
   ```

2. Restart Word. Then click **Home › Add-ins › Tabs**.

### Word on the web

Download [manifest.xml](https://0heve.github.io/microsoft-word-tab-additions/manifest.xml). In Word, go to **Home › Add-ins › More Add-ins › My Add-ins › Upload My Add-in** and choose that file.

### Updates

You don't have to do anything. The add-in loads from this project's website each time it opens, so you always get the newest version.

## How your tabs are saved

All your tabs are stored in **one ordinary .docx file**. There are no extra files or folders.

- Every tab is a section of the document, and an invisible title page with the tab's name sits in front of each tab.
- When you pick a tab, the add-in hides the other tabs and the title pages. It uses Word's own *hidden text* setting, so nothing gets moved or deleted.
- With **Show all tabs** on, you see the whole document. Each tab starts on a new page with its name at the top, as in the picture below.

![All tabs exported: each tab starts with a page showing its name](docs/images/export-all-pages.png)

**Opening the file somewhere without the add-in** (another computer, a colleague's Word, Word on the web): Word shows the document the way it was when you last saved it.

- If **Show all tabs** was on, everyone sees the full document with a title page before each tab.
- If you were looking at a single tab, the other tabs are still in the file, but they're hidden. To see them in Word, turn on **Show formatting marks** (¶) or **Hidden text**.

**Before you send a file to someone**, turn on **⋯ › Show all tabs** and save. Or use **Export all as Word**, which makes a clean copy that shows everything.

## Exporting on a Mac

Microsoft doesn't let add-ins on a Mac save files directly to your Downloads folder. So on a Mac, an export opens as a **new Word window** that contains just what you exported:

- To keep it as a Word file, press **⌘S**.
- To make a PDF, choose **File › Save As…** and set **File Format** to **PDF**.

On Windows and in Word on the web, exports download straight away as a PDF or .docx file.

## Good to know

- A document always keeps at least one tab.
- If you open a document that has no tabs yet, the whole document becomes **Tab 1**.
- Keyboard: use ↑/↓ to move between tabs, Enter to open one, F2 to rename, and Option/Alt + ↑/↓ to move a tab up or down.
- Word on the web can't hide text, so there the panel shows all tabs and jumps to the one you click.
- If you formatted some of your own text as hidden, switching tabs will make it visible again.

## Uninstall

On a Mac, run this in Terminal, then restart Word:

```bash
curl -fsSL https://0heve.github.io/microsoft-word-tab-additions/uninstall.sh | bash
```

On Windows, delete the value `90e021f8-3d82-4a67-8107-1c806419ba67` under `HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\WEF\Developer` in the Registry Editor.

Uninstalling doesn't change your documents.

---

## For developers

The add-in is plain JavaScript with no build step. GitHub Pages hosts the `addin/` folder (see `.github/workflows/pages.yml`).

| Path | What it does |
| --- | --- |
| `manifest.xml` | Tells Word the add-in's name, ribbon button and web address. |
| `addin/taskpane.html`, `taskpane.css` | The panel. |
| `addin/src/app.js` | Panel behaviour: list, menus, rename, drag and drop. |
| `addin/src/backend.js` | Connects the panel to Word: views, settings, exports. |
| `addin/src/word.js` | Reads and changes the document: tabs, title pages, hiding. |
| `addin/src/docx.js` | Builds the exported .docx files from the document's XML. |
| `addin/src/selftest.js` | Runs every action inside real Word (developer check). |
| `install.sh`, `install.ps1`, `uninstall.sh` | Installers. |

**How a tab is stored:** each tab is a block content control tagged `wta:tab:<id>`, with the tab name as its title. The title page in front of it is a content control tagged `wta:div:<id>:f|n` (`f` = first tab, which gets no page break in front). The page breaks are runs inside the title-page paragraph. Word ignores a hidden page-break run, but it still applies a hidden "page break before" setting, which would leave blank pages. The add-in saves the open tab and the "show all" choice in the document's add-in settings.

```bash
npm install
npm test               # export tests
npm run icons          # redraw the icons
npm run screenshots    # redo the README images (needs a Chromium for Playwright)
```

**Testing inside Word:** put `scripts/manifest.selftest.xml` into Word's add-in folder. Then open a document that loads that add-in. The panel runs every action and writes a result line at the end of the document.

## License

MIT

# Doc Studio on the Web: Plan

Plan approved 2026-12-10 (decisions at the end). Nothing here is built yet.

## Goal

Two ways to get Doc Studio:

1. **Doc Studio for Windows**: the downloadable app, unchanged, works with no internet.
2. **Doc Studio on the web**: the same program in a web page. Nothing to download; open a file and work on it.

Both are built from **one copy of the code**, so a fix or feature lands in both and they can't drift apart.

## How It Works Today

- Everything you see (viewers, editors, toolbars, menus) is plain web code in `renderer/` (about 40 scripts). It
  already runs in a browser engine (Electron's Chromium), and the libraries it uses (docx-preview, SheetJS, JSZip,
  mammoth, marked, chart.js, onnxruntime-web) are browser libraries.
- The Windows-only parts are behind one object, `desk` (`preload.js`): 95 functions that the page calls and
  `main.js` answers (74 handlers). That is the one seam the web version has to replace.

So the web version is mostly **a second implementation of `desk`** for the browser, plus a build step, rather than a
rewrite.

## What Each `desk` Function Becomes on the Web

| Group | Desktop (today) | Web |
|---|---|---|
| Open and save | Windows file dialogs, read/write any path | Chrome and Edge: the browser's own open/save dialogs, saving back to the same file (File System Access). Firefox and Safari: open by picking a file, save as a download. |
| Recent, starred, places, document list | Files and folders on the PC | Kept in the browser (IndexedDB): recent files (Chrome/Edge can reopen them with one permission click), starred, templates. No "Documents folder" browsing. |
| Crash recovery, backups, versions | Files in the app's data folder | Kept in the browser's private storage (OPFS). Same features, limited by the browser's storage space. |
| Templates | Templates folder | Kept in the browser; New From Template can also pick any .dotx/.docx. |
| Print, print preview, Save as PDF | Electron's print and PDF engine | The browser's Print box (which also has Save as PDF). Print preview stays. |
| Fonts | Every installed font, plus font measurements from Office's font cache | Chrome/Edge: installed fonts after the user allows it (Local Font Access). Others: a fixed list of common fonts. The built-in measurements for Aptos and Avenir Next stay. |
| Spell check, dictionary | Electron spell checker | The browser's own spell check; added words kept in the browser. |
| Image editor, AI background removal | Runs in the page already | Same (model files downloaded when first used). |
| OCR (scan to text) | Windows' own OCR | Either an open-source OCR engine downloaded when first used (Tesseract.js, Apache 2.0, about 10-15 MB per language), or left out at first. |
| Convert (Word ↔ PDF, .doc, .xls, .ppt and others) | Drives Microsoft Office or LibreOffice installed on the PC | Only the conversions Doc Studio does itself (for example Word ↔ Markdown, HTML, text; spreadsheets ↔ CSV; anything → PDF through Print). The ones that need Office or LibreOffice show "Use Doc Studio for Windows for this". |
| Scan (scanner) | Windows scanner support | Left out (browsers can't reach scanners). |
| Phone link | Phone opens a page served by the PC | Left out: on a phone, you just open the web version. |
| AI assistants (MCP bridge) | Local bridge for Claude, Gemini, Codex | Left out. |
| Default apps, file icons, Explorer menu | Windows registry and icon handler | When installed from Chrome/Edge as an app, it can register as a handler for document files (PWA file handlers). Otherwise left out. |
| Pop-out windows, split across windows, tiling | Several Electron windows | Split view inside one tab stays; pop-out opens a new browser tab. Cross-window tab moving is left out. |
| Find in page, full screen, theme, version | Electron | Browser equivalents. |

## How the Code Changes

1. **A platform layer.** Every place the page calls `desk` stays the same. A new `desk-web.js` provides the same
   functions with browser APIs. Each one either works, works in a simpler way, or reports "not available here".
2. **Capabilities, not checks for "web".** `desk.can('scan')`, `desk.can('convert-office')` and so on. Menus,
   toolbar, the Home page and the Tools panel hide or explain what isn't available, so the web version has no dead
   buttons.
3. **A web build** (`tools/build-web.js`, run by `npm run build:web`): copies `renderer/` and the libraries into
   `dist-web/`, adds the web `desk`, a web `index.html` with its own security rules (CSP), an app manifest and a
   service worker (so it opens offline after the first visit and can be installed as an app).
4. **Loading only what's needed.** The renderer folder is about 24 MB (mostly the AI background-removal model and
   fonts). The web version loads the editor for the file type you open, and the heavy parts (AI model, OCR) only
   when you use them.
5. **The desktop app keeps working exactly as now**, with its own tests passing at every step.

## Privacy and Hosting

- **Files never leave the computer.** The site serves the program; documents are opened, edited and saved inside
  the browser. Nothing is uploaded. That keeps the privacy story the same as the desktop app and means no server
  storage to pay for or protect.
- **No accounts** in the first version, so no sign-in, no admin area and no account data. (Accounts would only be
  needed for cloud storage or syncing between devices, which could be a later step.)
- **Address**: like the other web apps, its own subdomain on griffith.software, served by the website from
  `public/sites/<slug>/`. The website chat sets that up from a WEBSITE.md handoff; this chat never edits the
  website.
- **Private beta first** (noindex, not on the product page), then public.

## Browsers

| | Chrome, Edge | Firefox | Safari (iPhone, iPad, Mac) |
|---|---|---|---|
| Open and view | Yes | Yes | Yes |
| Edit | Yes | Yes | Yes (needs checking; you have no Apple devices to test on) |
| Save back to the same file | Yes | No, saves a copy as a download | No, saves a copy as a download |
| Installed fonts | Yes, with permission | Common fonts only | Common fonts only |
| Install as an app, open files from Explorer | Yes | No | Add to Home Screen only |

Phones and tablets: viewing should work; editing large documents on a phone screen needs its own look later.

## Steps

| # | Step | What's done at the end | Size |
|---|---|---|---|
| 1 | Audit | Every one of the 95 `desk` functions and every renderer call to them sorted into keep / replace / leave out, with the web replacement chosen. Written into this file. | Small |
| 2 | Platform layer in the desktop app | `desk.can()`, menus and Home driven by capabilities, Electron-only code moved behind the layer. No visible change; all desktop tests pass. | Medium |
| 3 | First web build | `npm run build:web`, a local preview, open / view / edit / save for Word, spreadsheets, presentations, PDF, Markdown and text in Chrome and Edge. | Large |
| 4 | Web storage | Recent, starred, templates, crash recovery and versions in the browser; settings. | Medium |
| 5 | Web-only polish | Firefox/Safari open-and-download saving, unavailable features explained, installable app with file handlers, offline, loading only what's needed. | Medium |
| 6 | Tests | The web build checked by an automated suite (the existing kind of tests, run against the web build with no desktop `desk`), plus checks in the browser pane. Desktop suites keep passing. | Medium |
| 7 | Release | Private beta at the subdomain (release folder, WEBSITE.md handoff, privacy text for the web version), your testing, then public and the product page updated. | Small |

Steps 2-6 change shared code, so they would all go into one release of both versions (1.3.0, unless you want a
different number).

## Owner Decisions (2026-12-10)

1. Release 1.2.0 for Windows first, before the web work starts.
2. The web version is free, like the desktop app (Support This App banner).
3. No accounts: files stay on the computer, nothing to sign in to.
4. OCR on the web: download the open-source OCR engine (Tesseract.js) the first time it's used.
5. Address: `doc-studio.griffith.software` (served from the website's `public/sites/doc-studio/`, set up by the
   website chat from a WEBSITE.md handoff).

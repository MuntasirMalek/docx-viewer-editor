# DOCX Reader & Editor — PDF-Style Page Viewer

A fast, zero-server, 100% browser-based **PDF-style paginated DOCX viewer and lossless editor**. Built especially for reading and annotating multi-chapter study books (including Bengali + English typography, structured tables, diagrams, and continuous page numbering across book chunks).

**Live App (GitHub Pages):** https://muntasirmalek.github.io/docx-viewer-editor/

## Features

- **True Continuous Page Numbering (`w:pgNumType w:start`)**: Respects section starting page numbers defined in Word XML (for example, opening Chapter 11 starting at page `487` shows `487, 488, 489…` in both the footer and top navigation bar instead of resetting to `1`).
- **Book Folder Mode + Sync Continuous Page #s**: Open an entire folder of `.docx` chapters, navigate chapters from the sidebar, and click **Sync Continuous Page #s** to compute exact rendered page counts across all chapters and write updated continuous page numbers back to every `.docx`.
- **Single-Page Book Mode + Continuous Scroll**: Reads like a physical book by default with crisp **Left/Right (`←`/`→`) arrow buttons** and bottom page indicator, or switch anytime to continuous scroll.
- **Real Dark Mode & Clean PDF Viewport**: Full dark theme (`Moon`/`Sun` toggle) across all toolbars, sidebar, and A4 pages (high-contrast charcoal paper), plus `Print / Save PDF`.
- **Simple On-Top Edit Bar**: Toggle **View | Edit** at the top right for Bold, Italic, Underline, Strikethrough, Text Colors, Highlighter (`<w:highlight>`), `+ Note` study boxes, live Start Page `#` override, Undo/Redo, and clickable checkboxes (`☐` ↔ `☑`).
- **Lossless Surgical `.docx` Save (`Ctrl/Cmd + S`)**: Only edited paragraphs are patched back into `word/document.xml`; tables, styles, borders, fonts, headers, footers, and embedded images remain untouched. Uses the File System Access API for in-place saving in Chromium browsers (and automatic `.docx` download in Safari/Firefox).
- **100% Private**: Everything runs locally in your browser; no documents ever leave your device.

## Open `.docx` on Double-Click (macOS Finder / Windows)

Because this app registers a PWA `.docx` File Handler (`manifest.webmanifest` + `launchQueue`) and offline Service Worker:

1. Open **https://muntasirmalek.github.io/docx-viewer-editor/** in **Google Chrome** or **Brave**.
2. Click **Install App** (or the `⊕` install icon in the address bar).
3. On macOS: right-click any `.docx` file → **Get Info** → **Open with:** choose **DOCX Reader & Editor** → click **Change All…**.

From then on, double-clicking any `.docx` file opens it directly in its own standalone window (even offline), and `Cmd + S` saves straight back to the file.

## Keyboard Shortcuts

- `Ctrl / Cmd + S` — Save / Export `.docx`
- `Ctrl / Cmd + F` — Search in document (English & Bengali)
- `Ctrl / Cmd + Z` / `Ctrl / Cmd + Shift + Z` — Undo / Redo (in Edit mode)

## Local Development

```bash
npm install
npm run dev
```

Build for production:

```bash
npm run build
```

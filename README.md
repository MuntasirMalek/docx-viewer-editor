<br />

<p align="center">
  <a href="https://muntasirmalek.github.io/docx-viewer-editor/">
    <img src="./readme-cta.svg" height="82" alt="Launch DOCX Reader & Editor" />
  </a>
</p>

<h2 align="center">
  Use it live: <a href="https://muntasirmalek.github.io/docx-viewer-editor/">🔗 DOCX Reader &amp; Editor (GitHub Pages)</a>
</h2>

<p align="center">
  <b>✨ 100% Client-Side &amp; Private • Book Mode • Google Docs-Style Editor • Works Offline ✨</b>
</p>

<p align="center">
  <a href="https://muntasirmalek.github.io/docx-viewer-editor/">
    <img src="https://img.shields.io/badge/Open%20Live%20App-2563EB?style=for-the-badge&logo=githubpages&logoColor=white" alt="Open Live App" />
  </a>
  <img src="https://img.shields.io/badge/100%25%20Private-No%20Server%20Upload-0F766E?style=for-the-badge" alt="100% Private" />
  <img src="https://img.shields.io/badge/Offline%20PWA-macOS%20%26%20Desktop-7C3AED?style=for-the-badge" alt="Offline PWA" />
</p>

---

# DOCX Reader &amp; Editor

A fast, zero-server, 100% browser-based **PDF-style paginated Word (`.docx`) reader and lossless editor** with full Light &amp; Dark themes.

## Key Features

- **Distraction-Free Book Mode &amp; Fit-to-Screen**: Automatically fits the full page to your viewport, with crisp **Left/Right (`←`/`→`) arrow navigation**, collapsible Top Bar (`H` / `Esc`), and an optional Continuous Scroll toggle.
- **Google Docs-Style Edit Bar**: Toggle **View | Edit** anytime for Undo/Redo, Text Styles, Fonts, Font Size stepper, **B / I / U**, Text Color, Highlighter (`<w:highlight>`), **Insert Image** (`word/media/`), Alignment, Line Spacing, Checklists (`☐` ↔ `☑`), Bulleted/Numbered lists, and Clear Formatting.
- **Session Persistence Across Refresh**: Your opened document, inline edits, active page, zoom, and theme state are saved locally in IndexedDB + `localStorage`, so refreshing the browser picks up right where you left off.
- **Lossless Surgical `.docx` Save (`⌘/Ctrl + S`)**: Patches edits directly back into OOXML (`word/document.xml`, relationships, and embedded images) while preserving tables, borders, fonts, headers, and footers.
- **Exact PDF Export (Direct `.pdf` &amp; Vector PDF)**: Open **Save / Export ▾** for **Download `.pdf` (Direct)** — an instant 1-click `.pdf` file download matching the rendered pages 1:1 (exact page size, colors, highlights, tables, headers/footers, and Bengali/Unicode text) — or **Vector PDF / Print (`⌘/Ctrl + P`)** for crisp selectable/searchable vector PDFs.
- **Dark Mode**: Full dark theme across toolbars and pages (PDF exports always render cleanly on white paper).
- **Folder &amp; Double-Click Desktop Support**: Open multi-file folders or install as a PWA to open `.docx` files directly from macOS Finder.

## Open `.docx` Directly on Double-Click (macOS / Desktop)

1. Open **https://muntasirmalek.github.io/docx-viewer-editor/** in **Google Chrome** or **Brave**.
2. Click **Install App** (or the install icon in the address bar).
3. On macOS: right-click any `.docx` file → **Get Info** → **Open with:** choose **DOCX Reader &amp; Editor** → click **Change All…**.

## Keyboard Shortcuts

- `Ctrl / Cmd + S` — Save / Export `.docx`
- `Ctrl / Cmd + P` — Exact Vector PDF / Print
- `Ctrl / Cmd + F` — Search in document
- `Ctrl / Cmd + +` / `-` / `0` (or trackpad pinch) — Zoom **DOCX page only** in / out / Fit to Screen
- `Ctrl / Cmd + Z` / `Shift + Z` — Undo / Redo (in Edit mode)
- `←` / `→` — Previous / Next page (in Book mode)
- `H` / `Esc` — Hide / Show top bar

## Local Development

```bash
npm install
npm run dev
```

Build for production:

```bash
npm run build
```

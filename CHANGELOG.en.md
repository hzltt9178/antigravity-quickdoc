# Changelog

[简体中文](./CHANGELOG.md) · **English**

This project follows [Semantic Versioning](https://semver.org/).

## [1.3.1] - 2026-12-21

### Added
- **New-version notice and one-click update**:
  - The sidecar server checks GitHub Releases for the latest stable SemVer version (asynchronously after startup, then cached and re-checked silently every 6 hours). Drafts and pre-releases are ignored, and being offline or hitting network errors is completely silent and never blocks the main features.
  - A restrained update capsule (a small dot plus `New version vX.Y.Z`) sits at the right of the QuickDoc top bar. Expand it to see a changelog summary, "Install now", "Remind me later" (24 hours) and "Ignore this version"; the empty state also has a manual "Check for updates" button.
  - One-click install streams the `antigravity-quickdoc.tar.gz` download (fits the 384 MB memory limit), verifies it against `SHA256SUMS.txt` / the GitHub asset SHA-256 digest, extracts it with a pure-Node streaming extractor (no symlinks, path-traversal protected), derives the plugin install folder at runtime and keeps user data and settings, rolls back to the old version automatically on failure, and can restart the sidecar in one click so the update takes effect.

### Changed
- **Docs and banner revamp**: redesigned bilingual `README.md` / `README.en.md` with a 1400×600 `assets/banner.svg`, badges and language switch; added `CHANGELOG.en.md` cross-linked with the Chinese changelog; documented the update notifier, `QUICKDOC_UPDATE_CHECK=0` and FAQ entries.

---

## [1.3.0] - 2026-12-19

### Added
- **Basic PPTX editing and slide management (lossless OOXML write-back)**: edit mode for `.pptx` gets a top toolbar and a per-slide toolbar. You can add, duplicate, delete and reorder slides, add text boxes and delete paragraphs. `presentation.xml`, `.rels` and `[Content_Types].xml` are updated automatically.
- **Excel / CSV / TSV selection, row and column operations, sorting and filtering**:
  - Click or drag to select ranges, click a row number or column letter to select the whole row or column, select all, arrow-key navigation, `Ctrl+C` to copy the selection as TSV, live count / sum / average, and a formula bar for editing.
  - Insert rows above or below, delete rows, insert columns left or right, delete columns, sort a column ascending or descending, and filter by column header with a multi-select popup (keyword search, select all / invert, clear). `.xlsx` sheets can be added, renamed by double-click and deleted (lossless OOXML write-back).
- **Persistent split-pane outline handle**: every format with an outline or thumbnails now shows a blue handle on the left (with a hover animation). Opening the outline pushes the document to the right instead of covering it; closing restores the original width. Layout adapts for all formats.
- **Find highlighting for all formats, with a mirrored highlight layer in source editors**: code, Markdown, HTML and SVG source boxes get a highlight layer pixel-aligned with the scrollbar (yellow for all matches, orange for the current one), visible even when focus is in the find box. Spreadsheet matches are highlighted too, and very long single lines scroll horizontally to the match.
- **Safe HTML preview bridge and SVG image canvas**: a read-only `/api/file/html-preview` bridge keeps the strict sandbox while supporting in-page `Ctrl+F` highlighting and scrolling, zoom, anchor jumps and scroll restoration. `.svg` now uses an image canvas with rotate `↻`, background toggle `◐` and "Preview | Source" editing.
- **Open dropped files that have no `File.path`**: a new `/api/file/open-drop` channel writes them to a temporary file first (the executable-extension block still applies).

### Fixed
- **Table of contents, outline and jumps in long PDF and Office-to-PDF documents**: jumps no longer stop halfway because lazy-load placeholders were too short; smart TOC matching no longer hits the TOC page itself for low page numbers; the outline drawer opens again (a stray `hidden` was not removed) and keeps child entries; PDF double zoom is gone; the first jump no longer resets the page counter to `1/—`; Word COM PDF export now includes heading bookmarks as an outline.
- **Accurate positioning in Word (`.docx`)**: headers and footers no longer steal heading IDs from the body; native TOC jumps work for `<w:bookmarkStart>` outside paragraphs; dotted or tab-leader TOC lines in unstyled Chinese documents no longer end up in the outline or get mistaken for body text; narrow-sidebar zoom overflow and lost zoom level after jumping back across files are fixed.
- **PPTX slide order, multiple links and scroll page number**: slides are resolved in the real order of `<p:sldIdLst>` in `ppt/presentation.xml`, so internal jumps are correct after deleting slides; an empty link no longer swallows later links in the same paragraph and bare URLs are clickable; scrolling updates the page number in the top bar; external links in same-origin iframes no longer trigger an invalid sidecar IPC call.
- **Spreadsheet and Markdown positioning**: find and jump now work beyond 500 rows / 80 columns; plain `#SheetName` links work; the blue selection no longer stays on `A1` after a jump; expanded rows are kept when going back across files. In Markdown, `#` comments in code blocks no longer appear in the outline; jumps work with no blank line, bold, formulas and duplicate headings; repeated underscore anchors (`#foo_bar-1`) and multi-line or ordered-list references work; find offsets inside very long `<pre>` blocks and stale find state after switching modes are fixed.
- **Large images and dark mode**: oversized images fit the window by default, and zooming plus 90° rotation no longer clips at negative coordinates; low-contrast text in preview dropdown menus and top banners in dark mode is fixed.

---

## [1.2.0] - 2026-12-16

### Added
- **`Ctrl+Click` (macOS `⌘+Click`) jump and reference navigation for all formats**:
  - A modifier key is required so reading, selecting text and double-click editing are not triggered by accident. Hovering shows a hand cursor and a small tooltip with a badge that tells the document's own **"original link"** from a **"smart match"** found in plain text.
  - **PDF / Office exact view**: a native PDF link-annotation layer (in-page jumps and external links), plus smart page and reference lookup with hover previews for plain-text TOC lines and `[1]`-style citations. Fixes a 1-page offset in PDF outline page numbers (0-based).
  - **Word (`.docx`)**: native `<a href>` and `_Toc` bookmark jumps, smart matching for plain-text TOCs, `[1]` academic citation lookup and bare-URL recognition.
  - **Markdown / PPTX / Excel / code**: heading anchors and local relative documents (opened in QuickDoc and added to history); native `<a:hlinkClick>` slide and external links in PPTX; cell hyperlinks and `#Sheet!A1` cross-sheet jumps in Excel; bare URLs in plain text.
  - **Antigravity built-in browser**: `Ctrl+Click` on an `http(s)://` link opens it in the right-hand browser tab through the official `window.sidecar.ui.toggleAuxPane({ tabType: 'browserView', uri })` (falls back gracefully when running standalone).
  - **Navigation history**: `←` / `→` buttons in the top bar, plus `Alt+←` / `Alt+→`, to go back and forward across positions and files.
  - **Server-side safety endpoints**: `POST /api/open-url` (only `http:`, `https:` and `mailto:`) and `POST /api/file/resolve-link` (local relative paths and anchors validated through `path-guard.mjs`).

### Fixed
- **Saving `.xlsx` no longer loses formulas, data types or styles (Ref #1)**:
  - `sheet-editor.mjs` now reads exact 0-based Excel coordinates with `sheetStubs: true`, which also fixes the offset for sheets that do not start at `A1` (such as `B2:C3`). It extracts a `formulas` map, so double-clicking a formula cell edits the real `=formula`.
  - Write-back was rebuilt as a lossless, incremental **OOXML ZIP patch** based on `JSZip`: only the `<c>` cells you changed are updated. Formulas in untouched cells (cross-sheet, named ranges, shared and array formulas), data types, styles (`xl/styles.xml`), hyperlinks, merged cells, charts and comments are preserved byte for byte.
  - Edited cells keep their original `s` style and are encoded correctly as number / boolean / formula / `inlineStr` (long numbers over 15 digits are not turned into scientific notation). The `_xlfn.` / `_xlfn._xlws.` prefix is added for Excel 2010–365 functions (80+ such as `IFS`, `XLOOKUP`, `TEXTJOIN`, `FILTER`, `SORT`, `UNIQUE`) to avoid `#NAME?`. Editing the master or a dependent cell of a shared formula materializes the whole group as separate formulas. Stale cached `<v>` values are cleared, `fullCalcOnLoad="1"` is set and the stale `xl/calcChain.xml` is removed, so Excel, WPS, LibreOffice and Numbers recalculate on open.
- **Double-clicking Markdown and saving no longer removes blank lines between paragraphs (Ref #2)**:
  - The Markdown block model in `app.js` was rebuilt as lossless `{ text, sep }` (`splitMdBlocks` / `joinMdBlocks`). The old code split on `'\n'` and rejoined with `''`, which ate block-boundary newlines. Multiple blank lines, blank lines inside fenced code and CRLF now round-trip byte for byte.
  - `Esc` or blurring without changes no longer triggers `markDirty()` in Markdown, table and code double-click editing; switching Markdown source mode back to preview now syncs `mdBlocks`; source and inline edits keep the file's original CRLF/LF line endings.
- **Same fidelity fixes for Word and PPTX lossless editing**:
  - `docx-editor.mjs`: paragraphs with no real change are not rewritten, which protects mixed multi-run formatting; multi-line edits clear old `<w:br/>` / `<w:cr/>` / `<w:tab/>` to avoid trailing blank lines, while page and column breaks are kept.
  - `pptx-editor.mjs`: multi-line text is split into sibling `<a:r>...</a:r><a:br/><a:r>...</a:r>` as DrawingML requires, placed before `<a:endParaRPr>`; `<a:tab/>` is parsed as `\t`; no-op rewrites are skipped.
- **Opening files in the system default app (`.md` and other Electron-associated apps) and the risk of executing `.js`**:
  - New `cleanDesktopLaunchEnv()` strips the host's `ELECTRON_RUN_AS_NODE`, `NODE_OPTIONS` and `ANTIGRAVITY_*_TOKEN` when launching the default app. This fixes silent exits when `.md` is associated with Electron apps such as VS Code, Typora, Obsidian or Cursor, and prevents token leaks.
  - On Windows, when the default `open` command for a script extension such as `.js`, `.py` or `.sh` points to an interpreter (for example `WScript.exe`), QuickDoc uses the `edit` verb or shows the system "Open with" dialog, so code is never run by mistake.
  - New `validateExternalOpenPath()` lets ordinary files outside the preview allowlist (such as `.zip` and `.xmind`) open in the system default app via `↗`, and blocks more risky extensions: `.hta`, `.wsf`, `.wsh`, `.jse`, `.vbe`, `.reg` and `.lnk`. Fixes unwrapping of PowerShell's `Win32 1155` error and sets `WindowStyle = Normal` explicitly.
- **Recent-files menu in the top bar** is a vertical list again: `.menu .menu-item` style precedence fixed, with filename and path on two lines and vertical scrolling.

---

## [1.1.1] - 2026-12-11

### Fixed
- **Files hanging on an endless spinner with multiple tabs or sessions**: Antigravity keeps several sidebar tabs alive in the background, and each held a permanent `/api/file/watch` SSE connection. Together they used up Chromium's limit of 6 HTTP/1.1 connections per origin and blocked new tabs from loading their first HTML. QuickDoc now uses an on-demand `GET /api/file/stat` poll with no persistent connection. A `ResizeObserver` plus `visibilitychange` detects tabs hidden by CSS and pauses polling completely, then checks immediately when the tab becomes visible again. The legacy SSE route is capped at 2 connections globally with FIFO eviction.

### Changed
- **Much faster and more stable file opening**: a new single-round-trip `GET /api/file/open` cuts the network round trips for opening a document from 3 to 1 and skips COM detection for non-Office formats. Office registry capability detection is now asynchronous and non-blocking, and warmed up in the background after startup. `/vendor/*` static libraries use `ETag` / `304` and strong caching. Resolving relative paths against the workspace has a 1.5 s timeout to avoid hangs.
- **More stress and cache tests**: `smoke.test.mjs` adds tests for `/api/file/open`, `/api/file/stat`, `ETag 304`, SSE connection-limit eviction, and 12 concurrent opens.

---

## [1.1.0] - 2026-12-11

### Added
- **Bottom multi-quote bar**: after selecting text and clicking "Quote", a compact card bar appears at the bottom centre of the document. You can stack up to 12 quotes from one or several documents, remove them one by one or clear them all.
- **Send to the current main conversation**: type an extra question in the quote bar and press `Enter` to send it to the current Antigravity main conversation (`Shift+Enter` for a new line; works with IME composition). The server calls `agentapi send-message --as-user` through `/_sidecar/send-message`, so it appears as a real user message instead of relying on `addArtifactComment`, which is limited for external documents.
- **Review after saving**: after `Ctrl+S`, clicking "send to AI for review?" within 3.5 seconds uses the same sending channel.
- **More automated smoke tests**: `HEAD /`, `/_sidecar/get-conversation-metadata`, `/_sidecar/send-message`, parameter validation for `/api/file/open-external`, and the `/api/file/watch` SSE channel. Host environment variables are isolated so tests are reproducible.

### Fixed
- **The top-right "open in system default app (`↗`)" button did nothing**: removed the `cmd.exe /c start` call, which had quoting and special-character problems on Windows. It now uses PowerShell `ProcessStartInfo` (`UseShellExecute = $true`, `-EncodedCommand` and environment-variable arguments), fully supporting Chinese paths, spaces and `&`, `()`, `[]`. When there is no file association (Win32 `1155`), the system "Open with" dialog appears. macOS `open` and Linux `xdg-open` are supported as well.
- **The right-hand aux panel sometimes spun forever**: fixed `HEAD` handling in the static file route, removed a variable ordering error during `/api/file/watch` SSE setup, added `res.flushHeaders()`, and release connections when the page unloads.
- **More reliable "Quote" clicks on selected text**: the button now triggers on the primary-button `mousedown` with a debounce lock, so losing the selection no longer swallows the click.
- **Documents under plugin and skill folders could not be previewed**: the `~/.gemini/config/` path policy is now finer-grained. Sensitive files such as `config.json` and `mcp_config.json` and internal runtime folders stay blocked, while user plugin and skill workspaces (`plugins/`, `skills/`, `rules/`, `workflows/`) are allowed. Error-message contrast and button display in dark mode were also improved.

---

## [1.0.0] - 2026-12-09

### Added
- First stable release: cross-project offline preview and lossless in-place editing and saving for Word / PPT / Excel / PDF / Markdown / HTML / code / images / audio and video.
- A compact 36 px dynamic top bar, a hidden left-edge outline / slide thumbnail drawer, `Ctrl+H` find and replace for all formats, automatic backup of 10 versions before saving, and `mtimeMs` optimistic locking against overwrites.
- Install and uninstall scripts for Windows / macOS / Linux, and an out-of-the-box offline bundle with all `node_modules` included.

<div align="center">

<img src="assets/banner.svg" alt="QuickDoc" width="100%">

<p>
  <a href="https://github.com/hzltt9178/antigravity-quickdoc/releases/latest"><img alt="Release" src="https://img.shields.io/github/v/release/hzltt9178/antigravity-quickdoc?style=flat-square&color=2563EB&label=release"></a>
  <a href="./LICENSE"><img alt="License: MIT" src="https://img.shields.io/github/license/hzltt9178/antigravity-quickdoc?style=flat-square&color=10B981"></a>
  <img alt="Platform" src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-475569?style=flat-square">
  <img alt="Antigravity Plugin" src="https://img.shields.io/badge/Antigravity%20Plugin-%E2%89%A5%202.0-2563EB?style=flat-square">
  <a href="https://github.com/biTQ-m/awesome-antigravity-plugins"><img alt="Mentioned in Awesome Antigravity Plugins" src="https://img.shields.io/badge/Awesome-Antigravity%20Plugins-6366f1?style=flat-square&logo=google&logoColor=white"></a>
  <a href="https://github.com/azwosile/agy-market-catalog/blob/main/data/plugins/hzltt9178__antigravity-quickdoc.yml"><img alt="Listed on AGY Market" src="https://img.shields.io/badge/AGY%20Market-listed-F59E0B?style=flat-square"></a>
  <img alt="Node.js 20+" src="https://img.shields.io/badge/node-%E2%89%A5%2020-339933?style=flat-square&logo=nodedotjs&logoColor=white">
</p>

<p>
  <a href="./README.md">简体中文</a> · <b>English</b> ·
  <a href="https://github.com/hzltt9178/antigravity-quickdoc/releases/latest">Download</a> ·
  <a href="./CHANGELOG.en.md">Changelog</a> ·
  <a href="https://github.com/hzltt9178/antigravity-quickdoc/issues">Issues</a>
</p>

<p>
  A document viewer and editor for the side panel of <b>Google Antigravity 2.0</b>.<br>
  Open Word, PPT, Excel, PDF, Markdown, code and media files from any project, edit them in place, save, and send selected text straight to the AI.
</p>

</div>

## 🧭 Contents

| Category | Sections |
| :--- | :--- |
| About | [Highlights](#features) · [Supported formats](#formats) |
| Getting started | [Requirements](#requirements) · [Install](#install) · [Shortcuts](#shortcuts) |
| Maintenance | [Uninstall](#uninstall) · [FAQ](#faq) · [Development](#development) |

<a id="features"></a>

## ✨ Highlights

| | Feature | Details |
| :---: | :--- | :--- |
| 🗂️ | **Cross-project access** | Not limited to the current workspace. Open, edit and `Ctrl+S` files in ordinary project and document folders. System folders, Antigravity internals and executables are blocked. |
| ✍️ | **Preview first, double-click to edit** | Read-only by default to avoid accidents. Double-click a paragraph, cell or code line to edit in place; `Esc` returns to preview. |
| 🧬 | **Lossless saving** | `.docx` / `.pptx` / `.xlsx` are patched at the OOXML level. Only the parts you changed are rewritten; styles, formulas, charts and the rest stay as they were. |
| 📊 | **PPT slide management and editing** | `.pptx`: add, duplicate, delete and reorder slides, add text boxes, delete paragraphs; edit text boxes, tables and speaker notes directly. |
| 🧮 | **Spreadsheet selection and row/column tools** | `.xlsx` / `.csv` / `.tsv`: drag-select ranges, select whole rows or columns, copy as TSV with `Ctrl+C`, live count / sum / average, formula bar editing; insert / delete rows and columns, sort by column, multi-value column filters. `.xlsx` sheets can also be added, renamed and deleted. |
| 🖱️ | **Drag-and-drop, web and SVG** | Drag a file into the panel to open it. HTML preview stays in a strict sandbox with in-page find and anchor jumps; `.svg` can be rotated, given a different background, and edited in preview / source mode. |
| 💬 | **Quote to AI** | Select text and click "Quote". Stack up to 12 quotes, type a question and press `Enter` to send it to the current main conversation. After saving, "send to AI for review?" appears for 3.5 seconds. |
| 🔗 | **`Ctrl+Click` navigation** | Jump to table-of-contents entries, bookmarks, heading anchors, references like `[1]`, cells, slides, local relative documents and web links. `Alt+←` / `Alt+→` go back and forward. |
| 🔍 | **Find and replace** | `Ctrl+H` in every editable format, with case matching and replace one / replace all. `.docx` matches text that spans multiple Word runs. |
| 📑 | **Outline and thumbnail drawer** | A persistent handle on the left opens the Word / Markdown / PDF outline or PPT thumbnails. The document shifts right instead of being covered. |
| 🛟 | **Write protection** | Before overwriting an Office file, the last 10 versions are backed up to the plugin data folder (never next to your files). An mtime-based optimistic lock prevents overwrites, and external changes refresh within about a second. |
| ↗️ | **Open in default app** | The `↗` button opens the file in your system default (Word, WPS, PowerPoint, Excel, VS Code, Typora and so on). Script files such as `.js` open in an editor instead of being executed. |
| 🔔 | **Update notice and one-click update** | Checks GitHub Releases for the latest stable version at startup and every 6 hours. When there is one, a "New version vX.Y.Z" notice appears at the right of the top bar with a changelog summary, and you can choose "Install now", "Remind me later" (24 hours) or "Ignore this version". The download is verified with SHA-256, a failed install rolls back automatically, and "Restart now" applies the update. |
| 📴 | **Offline rendering** | All rendering engines ship with the plugin, and your document content is never uploaded. The only network use is the update check (GitHub only), which is skipped silently when offline and can be [turned off](#faq). External links open only when you `Ctrl+Click` them. |

<a id="formats"></a>

## 📄 Supported formats

| Type | Extensions | Preview | Edit |
| :--- | :--- | :---: | :---: |
| 📝 Word | `.docx` | ✅ | ✅ |
| 📝 Word (legacy) | `.doc` `.rtf` `.odt` | ✅ | — |
| 📊 Presentations | `.pptx` `.ppsx` `.potx` | ✅ | ✅ |
| 📊 Presentations (legacy) | `.ppt` `.pps` `.pot` `.odp` | ✅ | — |
| 📈 Spreadsheets | `.xlsx` `.csv` `.tsv` | ✅ | ✅ |
| 📈 Spreadsheets (legacy) | `.xls` `.ods` | ✅ | — |
| 📕 PDF | `.pdf` | ✅ | — |
| 📘 Markdown | `.md` `.markdown` | ✅ (with KaTeX math) | ✅ |
| 🌐 Web and vector | `.html` `.htm` `.svg` | ✅ (sandboxed) | ✅ source |
| 💻 Code and text | `.js` `.ts` `.py` `.go` `.rs` `.java` `.c` `.cpp` `.sh` `.sql` `.json` `.yaml` `.toml` `.xml` `.css` `.txt` `.log` and more | ✅ (highlighted) | ✅ |
| 🖼️ Images | `.png` `.jpg` `.gif` `.webp` `.ico` and more | ✅ (zoom / rotate / background) | — |
| 🎬 Audio and video | `.mp4` `.webm` `.mp3` `.wav` `.ogg` `.m4a` | ✅ (streaming) | — |

> [!NOTE]
> Legacy-format preview and the "Office exact view" for Word / PowerPoint need Microsoft Office installed on Windows. Without it, every other format still previews and edits normally.

<a id="requirements"></a>

## 📦 Requirements

- **Google Antigravity 2.0** desktop
- **Node.js ≥ 20.0.0** (check with `node -v`)
- Optional: Microsoft Office (Word / PowerPoint) on Windows, for the Office exact view and legacy-format preview

<a id="install"></a>

## 🚀 Install

### Option 1: offline bundle (recommended)

The bundle includes every `node_modules` dependency. No network and no `npm install` needed.

1. Download `antigravity-quickdoc-vX.Y.Z-offline.zip` from [Releases](https://github.com/hzltt9178/antigravity-quickdoc/releases/latest).
2. Extract it into the global Antigravity plugin folder:
   - **Windows**: `%USERPROFILE%\.gemini\config\plugins\`
   - **macOS / Linux**: `~/.gemini/config/plugins/`
3. Check that the folder is a single level, with no nested same-name folder:
   ```text
   ~/.gemini/config/plugins/antigravity-quickdoc/
   ├── plugin.json
   ├── assets/
   ├── rules/
   └── sidecars/viewer/
       ├── sidecar.json
       ├── server.mjs
       └── node_modules/
   ```
4. Restart Antigravity and confirm **QuickDoc** is enabled on the Plugins page.

### Option 2: install from source

The script copies the project into the plugin folder (replacing an existing copy) and runs `npm install` if `node_modules` is missing, so it needs network access.

**Windows (PowerShell)**

```powershell
git clone https://github.com/hzltt9178/antigravity-quickdoc.git antigravity-quickdoc
cd antigravity-quickdoc
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

**macOS / Linux (Bash)**

```bash
git clone https://github.com/hzltt9178/antigravity-quickdoc.git antigravity-quickdoc
cd antigravity-quickdoc
chmod +x ./install.sh && ./install.sh
```

Restart Antigravity once afterwards. Later versions can be installed in one click from the panel.

<a id="shortcuts"></a>

## ⌨️ Shortcuts

On macOS, use `⌘` in place of `Ctrl`.

| Shortcut | Action |
| :--- | :--- |
| Double-click text / cell / code line | Edit in place |
| `Ctrl` + click | Jump to TOC entries, anchors, references, cells, local documents; web links open in the built-in browser tab |
| `Alt` + `←` / `→` | Navigation history back / forward |
| `Ctrl` + `S` | Save (for 3.5 seconds you can click "send to AI for review?") |
| `Esc` | Leave edit mode back to preview, or close popovers and the drawer |
| `Ctrl` + `F` | Find in page (`Enter` / `Shift+Enter` for next / previous) |
| `Ctrl` + `H` | Find and replace (editable formats switch to edit mode; `Ctrl+Alt+Enter` replaces all) |
| `Ctrl` + `O` | Toggle the outline / thumbnail drawer |
| `Ctrl` + `P` | Switch between recent files across projects |
| `Ctrl` + scroll | Zoom |

<a id="uninstall"></a>

## 🗑️ Uninstall

Disable or remove **QuickDoc** on the Antigravity Plugins page first, then run the uninstall script:

- **Windows**: `powershell -ExecutionPolicy Bypass -File .\uninstall.ps1`
- **macOS / Linux**: `./uninstall.sh`

The script deletes `~/.gemini/config/plugins/antigravity-quickdoc` and the plugin data folder `~/.gemini/antigravity/plugin_data/antigravity-quickdoc`, which holds the automatic backups. Copy them out first if you want to keep them.

<a id="faq"></a>

## ❓ FAQ

<details>
<summary><b>Will saving damage the original formatting?</b></summary>

No. `.docx` / `.pptx` / `.xlsx` are written back losslessly, touching only the nodes you edited. In Excel, formulas, styles, merged cells, charts and comments in untouched cells stay as they were. The last 10 versions are also backed up before each save, by default under `~/.gemini/antigravity/plugin_data/antigravity-quickdoc/backups/`.

</details>

<details>
<summary><b>Why can't some files be opened?</b></summary>

For safety, QuickDoc refuses Windows system folders, Antigravity internal folders, sensitive files under `~/.gemini/config/` (such as `config.json` and `mcp_config.json`), and executables like `.exe`, `.dll` and `.bat`. The `plugins/`, `skills/`, `rules/` and `workflows/` folders under `~/.gemini/config/` are not affected.

</details>

<details>
<summary><b>Does it work without Microsoft Office?</b></summary>

Yes. `.docx` / `.pptx` / `.xlsx`, PDF, Markdown, code and media are all handled by the bundled pure-JS engines. Without Office you only lose the Office exact view and the preview of legacy formats such as `.doc` and `.ppt`.

</details>

<details>
<summary><b>Why does navigation need Ctrl instead of a plain click?</b></summary>

Plain clicks are kept for selecting text and double-click editing. The `Ctrl` (macOS `⌘`) modifier avoids accidental jumps. Hovering shows a hand cursor and tells you whether the link is the document's own ("original link") or recognized from text ("smart match").

</details>

<details>
<summary><b>Does QuickDoc pick up changes made by the AI or by Office?</b></summary>

Yes, within about a second. If you have unsaved edits in QuickDoc, the optimistic lock reports a conflict on save instead of silently overwriting.

</details>

<details>
<summary><b>The "↗" button does nothing, or opens the wrong app.</b></summary>

`↗` uses the system default for that extension. If none is set, Windows shows the "Open with" dialog. If a script type such as `.js` is associated with a script interpreter, it opens in an editor instead so the code is not run.

</details>

<details>
<summary><b>Does QuickDoc go online? How do I turn off update checks?</b></summary>

Previewing and editing happen entirely on your machine. The only network use is checking for and downloading new versions, and it only talks to GitHub (`api.github.com` and its download hosts). To turn off the automatic check, set the environment variable `QUICKDOC_UPDATE_CHECK=0` for the QuickDoc server, for example in the `env` field of `sidecars/viewer/sidecar.json`, then restart Antigravity. That file ships with the plugin and is overwritten when you upgrade, so add the setting again afterwards.

</details>

<details>
<summary><b>What if a one-click update fails?</b></summary>

A failed install rolls back to the previous version automatically. The panel shows "Update failed" with the reason; click "Retry install". If it keeps failing, download the offline bundle from [Releases](https://github.com/hzltt9178/antigravity-quickdoc/releases/latest) and install it manually as in Option 1.

</details>

<a id="development"></a>

## 🛠️ Development

```bash
cd sidecars/viewer
npm install
npm test        # run the smoke and updater tests
```

Layout:

| Path | Purpose |
| :--- | :--- |
| `plugin.json` | Plugin manifest |
| `sidecars/viewer/server.mjs` | Local server (listens on `127.0.0.1` only) |
| `sidecars/viewer/public/` | Front-end UI |
| `sidecars/viewer/lib/` | Lossless Word / PPT / Excel editing, backups, path guard, update check and install |
| `install.*` / `uninstall.*` | Install and uninstall scripts |

Bug reports and suggestions are welcome in [Issues](https://github.com/hzltt9178/antigravity-quickdoc/issues).

## 📝 Changelog and license

- Release history: [CHANGELOG.en.md](./CHANGELOG.en.md) (the original [Chinese changelog](./CHANGELOG.md) is the source of truth).
- Released under the [MIT License](./LICENSE).

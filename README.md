<div align="center">
  <img src="assets/logo.svg" alt="Antigravity Office Viewer Logo" width="84" height="84" />
  <h1>Antigravity Office Viewer Plugin</h1>
  <p><strong>Native MCP App plugin for Google Antigravity — click-to-preview Word, Excel, CSV &amp; PowerPoint right in the side pane</strong></p>
  <p>
    <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-16a34a" alt="MIT License" /></a>
    <img src="https://img.shields.io/badge/Antigravity-MCP%20App%20Plugin-2563eb" alt="Antigravity MCP App" />
    <img src="https://img.shields.io/badge/Node.js-%3E%3D22-339933" alt="Node.js >= 22" />
    <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-475569" alt="Cross Platform" />
    <img src="https://img.shields.io/badge/Zero%20DLL%20%2F%20CDP-100%25%20Official%20Protocol-0f766e" alt="Official Protocol" />
  </p>
  <p>
    <strong>English</strong> · <a href="./README.zh-CN.md">简体中文</a>
  </p>
  <p>
    <a href="#highlights">Highlights</a> ·
    <a href="#supported-formats">Supported Formats</a> ·
    <a href="#quick-install">Quick Install</a> ·
    <a href="#shortcuts--controls">Shortcuts</a> ·
    <a href="#mcp-tools">MCP Tools</a>
  </p>
</div>

---

> **100% Official Antigravity Plugin + MCP Apps (SEP-1865) Architecture** — no `winmm.dll` injection, no CDP port patching, no client binary modifications, and zero external network requests. All rendering happens locally inside Antigravity's sandboxed iframe (`default-src 'none'`).

## Highlights

- **Native Click-to-Preview (`type: "file"` Entrypoint)**  
  Left-click any `.docx`, `.doc`, `.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods`, `.pptx`, or `.ppt` link in chat or the project file tree to preview it directly in Antigravity's side pane — with automatic **>10 MiB local file locator fallback** when a file exceeds Antigravity's resource proxy limit.
- **Word Academic & Document Ergonomics**
  - **Native OMML-to-MathML Equation Engine (`src/omml.js`)**: Renders Microsoft Word equations (`m:oMath` / `m:oMathPara` — fractions, roots, integrals, matrices, accents, sub/superscripts) into native Chromium MathML completely offline.
  - **Dual Reading Modes**: **Original Layout** (`docx-preview` with MIME-typed CSP-safe image loading & `content-visibility: auto` chunking) and **Clean Reader** (`mammoth` with light/dark theme sync).
  - **Heading Outline, Stats, `Ctrl+F` Find & Print**: Jump to any heading (including Chinese chapter patterns), view page/word/equation counts, search & highlight matches (`Enter` / `Shift+Enter`), and print/export clean PDFs (`@media print`).
- **Excel Native OOXML Style Fidelity (`src/xlsx-styles.js`) & Data Tools**
  - Toggle between **Original Style** (fills, theme colors + tints, rich-text runs, borders, merged perimeter frames, alignments, column widths, row heights, hidden rows/cols) and **Plain Mode**.
  - **Click-to-Sort Columns**, **Formula & Cell Inspector Bar** with 1-click copy, live row filter, **Copy Sheet (TSV)**, and **Export CSV**.
- **PowerPoint Native Aspect Ratio & Speaker Notes**
  - Reads exact slide dimensions from `presentation.xml` (`16:9`, `4:3`, `A4`, custom sizes), supports **Continuous Scroll** & **Single-Slide** modes, zoom controls, and collapsible **Speaker Notes**.
- **Built for Iterative AI Document Workflows**
  - **Auto-Preview Global Rule (`rules/AGENTS.md`)**, **Sibling Version Quick-Switch Bar** (with per-tab close, Close Others, Close All, Restore), **Live Auto-Follow**, **Conversation Document Scoping** (`[Project] ProjectName - SubConversation`), **Cross-Conversation Guard**, **Cite-to-Chat** (attaches file path + selected text excerpt), **External Open (`↗`)**, **File Manager Reveal (`🔍`)**, and **`read_office_text`** MCP tool.

## Supported Formats

| Category | Extensions | Rendering & Interactive Features |
| :--- | :--- | :--- |
| **Word** | `.docx`, `.doc` | Original Layout + Clean Reader, OMML→MathML equations, Heading Outline, `Ctrl+F` search, word/page stats, Print/PDF export, `Ctrl+Wheel` zoom |
| **Excel / Tables** | `.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods` | Native OOXML Style / Plain mode toggle, multi-sheet tabs, column header sorting, formula inspector bar, row filter, Copy TSV / Export CSV, UTF-8 & GB18030 CSV auto-decode |
| **PowerPoint** | `.pptx`, `.ppt` | Exact aspect ratio from `presentation.xml`, Continuous Scroll & Single-Slide (`←` / `→`), zoom controls, collapsible Speaker Notes |
| **Legacy Binary** | `.doc`, `.ppt` | Silent local conversion & disk caching via WPS Office / Microsoft Office COM (Windows) or LibreOffice (`soffice`) |

## Requirements

- **Google Antigravity** (Desktop App 2.0+, recommended `v2.34+` for native `type: "file"` tab support)
- **Node.js 22+**
- *(Optional)* WPS Office, Microsoft Office (Windows), or LibreOffice (`soffice`) only if you need legacy `.doc` / `.ppt` conversion

## Quick Install

### Windows (PowerShell)

```powershell
git clone https://github.com/cyth01/antigravity-office-viewer-plugin.git
cd antigravity-office-viewer-plugin
.\install.ps1
```

To uninstall:
```powershell
.\uninstall.ps1
```

### macOS / Linux

```bash
git clone https://github.com/cyth01/antigravity-office-viewer-plugin.git
cd antigravity-office-viewer-plugin
chmod +x ./install.sh ./uninstall.sh
./install.sh
```

To uninstall:
```bash
./uninstall.sh
```

## Shortcuts & Controls

| Shortcut / Action | Behavior |
| :--- | :--- |
| **Left-click Office link** | Opens directly in native Antigravity file tab (`view_office_file`) |
| **`Ctrl + F`** | Open in-document search & highlight (Word) |
| **`Ctrl + Mouse Wheel`** | Smooth zoom (`40%–250%`) on Word, Excel & PowerPoint |
| **`Ctrl + +` / `Ctrl + -` / `Ctrl + 0`** | Zoom in / out / reset |
| **`←` / `→` / `PgUp` / `PgDn`** | Previous / Next slide in PowerPoint Single-Slide mode |
| **`Ctrl + V`** | Paste a local Office file path anywhere in the viewer to open immediately |
| **Drag & Drop** | Drop Office files from Windows Explorer / Finder directly onto the viewer |

## MCP Tools

| Tool | Visibility | Purpose |
| :--- | :--- | :--- |
| `view_office_file` | Host (`file` entrypoint) | Automatically invoked when clicking any supported Office file link in chat or workspace |
| `open_office_file` | Model + App (`aux_pane` / `global`) | Opens or updates the side-pane viewer with a file, related versions, or conversation directory |
| `read_office_text` | Model | Extracts readable Word text, Excel sheet CSVs, or PowerPoint slide text & speaker notes |

## Architecture

```text
antigravity-office-viewer-plugin/
├── plugin.json                  # Antigravity plugin manifest
├── mcp_config.json              # Local MCP server config
├── assets/logo.svg              # Plugin icon
├── rules/AGENTS.md              # Global auto-preview workflow rule
├── skills/office-viewer/        # Agent skill instructions
├── server/index.mjs             # MCP server (file entrypoint, aux_pane viewer, read_office_text, converter, conversation scanner)
├── src/                         # MCP App UI source (app.js, omml.js, xlsx-styles.js, styles.css, template.html)
├── scripts/build-ui.mjs         # esbuild single-file offline HTML bundler (~2.7 MiB)
├── install.ps1 / install.sh     # One-click installers
├── uninstall.ps1 / uninstall.sh # One-click uninstallers
└── LICENSE                      # MIT License
```

## License

[MIT](./LICENSE) © [cyth01](https://github.com/cyth01)

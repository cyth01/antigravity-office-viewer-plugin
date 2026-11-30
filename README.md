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
  Left-click any `.docx`, `.doc`, `.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods`, `.pptx`, or `.ppt` link in chat or the project file tree to preview it directly in Antigravity's side pane — just like `.md`, `.png`, and `.pdf`.
- **Built for Iterative AI Document Workflows**
  - **Auto-Preview Global Rule (`rules/AGENTS.md`)**: Whenever an agent creates or edits an Office document, it automatically pushes the newest version to the side pane.
  - **Sibling Version Quick-Switch Bar**: Rapidly compare multiple versions in the same directory with per-tab close (`×`), **Close Others**, **Close All**, and **Restore**.
  - **Live Auto-Follow**: Automatically refreshes modified documents or switches to newly generated versions in the same folder.
  - **Conversation Document Scoping**: Aggregates Office files per conversation newest-first (`[Project] ProjectName - SubConversation` / `[Conversation] Title`), defaults the drawer directory to the active conversation, collapses **Recent** by default, and protects against background conversations overwriting your current view.
- **Smooth Reading & Productivity Controls**
  - **`Ctrl + Wheel` Smooth Zoom** (`40%–250%`), `Ctrl + +` / `Ctrl + -`, and `Ctrl + 0` fit-to-width across Word and PowerPoint.
  - **One-Click External Open (`↗`) & File Manager Reveal (`🔍`)**: Launch the document in WPS / Microsoft Office or highlight it directly in Windows Explorer / macOS Finder.
  - **Built-in `read_office_text` MCP Tool**: Agents can directly extract Word text, Excel sheets, and PowerPoint slide text + speaker notes without writing throwaway scripts.

## Supported Formats

| Category | Extensions | Rendering & Interactive Features |
| :--- | :--- | :--- |
| **Word** | `.docx`, `.doc` | **Original Layout** (`docx-preview` pagination, tables, images) & **Clean Reader** (`mammoth`, light/dark theme sync), `Ctrl + Wheel` zoom, auto-fit width |
| **Excel / Tables** | `.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods` | Multi-sheet tabs, sticky row/column headers, merged cells, clickable **Formula & Cell Inspector Bar** with 1-click copy, live row filter, progressive loading for large sheets, auto UTF-8 / GB18030 CSV decoding |
| **PowerPoint** | `.pptx`, `.ppt` | **Continuous Scroll** (PDF-like fast browsing) & **Single-Slide** (`←` / `→` keyboard navigation), responsive resize, zoom controls, collapsible **Speaker Notes** panel |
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

### Manual Installation

1. Copy the repository into `~/.gemini/config/plugins/office-viewer/`.
2. Install dependencies and build the single-file MCP App UI (`dist/app.html`):
   ```bash
   cd ~/.gemini/config/plugins/office-viewer
   npm install --no-audit --no-fund
   npm run build
   ```
3. Antigravity automatically discovers plugins in `~/.gemini/config/plugins/`. Manage, toggle, or inspect it anytime under **Customizations → Office Viewer**.

## Shortcuts & Controls

| Shortcut / Action | Behavior |
| :--- | :--- |
| **Left-click Office link** | Opens directly in native Antigravity file tab (`view_office_file`) |
| **`Ctrl + Mouse Wheel`** | Smooth zoom (`40%–250%`) on Word & PowerPoint |
| **`Ctrl + +` / `Ctrl + -`** | Zoom in / out |
| **`Ctrl + 0`** | Reset to fit side-pane width |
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
├── src/                         # MCP App UI source (app.js, styles.css, template.html)
├── scripts/build-ui.mjs         # esbuild single-file offline HTML bundler (~2.7 MiB)
├── install.ps1 / install.sh     # One-click installers
├── uninstall.ps1 / uninstall.sh # One-click uninstallers
└── LICENSE                      # MIT License
```

## License

[MIT](./LICENSE) © [cyth01](https://github.com/cyth01)

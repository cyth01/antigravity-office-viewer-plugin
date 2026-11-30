# Antigravity Office Viewer Plugin

[简体中文](./README.zh-CN.md) | English

A native **MCP App plugin** for **Google Antigravity (Antigravity 2.0 Desktop App)** that lets you preview and read **Word (`.docx`, `.doc`)**, **Excel / Spreadsheets (`.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods`)**, and **PowerPoint (`.pptx`, `.ppt`)** files directly inside the right-hand side pane and native file tabs — with zero DLL injection, zero CDP patching, and 100% local offline rendering.

## What's New in v2.0.0

- **Native Click-to-Preview (`type: "file"` Entrypoint)**: Left-click any `.docx`, `.doc`, `.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods`, `.pptx`, or `.ppt` link in chat or the workspace file tree to render it directly in the Antigravity side pane — just like `.md`, `.png`, and `.pdf`!
- **`Ctrl + Wheel` Smooth Zoom & Shortcuts**: `Ctrl + Mouse Wheel` (`40%–250%`), `Ctrl + +` / `Ctrl + -`, and `Ctrl + 0` (fit width) across Word and PowerPoint.
- **Excel Formula & Cell Inspector Bar**: Click any cell to inspect its coordinate, formula (`=SUM(...)`) or raw value, with one-click copy — plus `.xlsm`, `.tsv`, and `.ods` support.
- **PowerPoint Speaker Notes**: Automatically extracts and displays slide speaker notes with a collapsible notes drawer synced to the active slide.
- **One-Click External Open & File Manager Reveal**: Open the active document in WPS / Microsoft Office (`↗`) or reveal/select it in Windows Explorer / macOS Finder (`🔍`) right from the toolbar.
- **`read_office_text` MCP Tool**: Lets Antigravity agents directly read Word text, Excel sheets, and PowerPoint slides + speaker notes without writing throwaway scripts.

## Full Feature Set

- **Word (`.docx`, `.doc`)**: Dual modes — **Original Layout** (`docx-preview`) & **Clean Reader** (`mammoth` with native light/dark theme sync), plus `Ctrl + Wheel` zoom and auto-fit width.
- **Excel & Spreadsheets (`.xlsx`, `.xls`, `.xlsm`, `.csv`, `.tsv`, `.ods`)**: Multi-sheet tabs, sticky row/column headers, merged cells, formula inspector bar with copy, instant row filtering, progressive loading for huge tables, and automatic UTF-8 / GB18030 Chinese CSV decoding.
- **PowerPoint (`.pptx`, `.ppt`)**: **Continuous Scroll** & **Single-Slide** (`←` / `→` keyboard navigation) modes, responsive resize, zoom controls, and speaker notes viewer.
- **Legacy `.doc` / `.ppt` Support**: Silent local conversion via WPS Office / Microsoft Office COM (Windows) or LibreOffice (`soffice`) with local disk caching.
- **Built for Iterative AI Document Workflows**:
  - **Global Auto-Preview Rule (`rules/AGENTS.md`)**: Automatically pushes newly generated/updated Office files to the side pane.
  - **Sibling Version Quick-Switch Bar**: One-click switching across versions in the same directory with per-tab close (`×`), **Close Others**, **Close All**, and **Restore**.
  - **Live Auto-Follow**: Automatically refreshes modified documents or switches to newly generated versions.
  - **Conversation Document Scoping**: Groups documents per conversation newest-first (`[Project] ProjectName - SubConversation` / `[Conversation] Title`), defaults the folder browser to the conversation's directory, keeps **Recent** collapsed by default, and guards against cross-conversation overwrites.
- **100% Local & Privacy-First**: Self-contained single-file HTML bundle (`~2.7 MiB`), zero external network requests under Antigravity's strict `default-src 'none'` CSP.

## Requirements

- **Google Antigravity** (Desktop App 2.0+, recommended 2.34+)
- **Node.js 22+**
- Optional: WPS Office, Microsoft Office (Windows), or LibreOffice (`soffice`) for legacy `.doc` / `.ppt` conversion.

## Quick Install & Uninstall

### Windows (PowerShell)

```powershell
.\install.ps1
# To uninstall:
.\uninstall.ps1
```

### macOS / Linux

```bash
chmod +x ./install.sh ./uninstall.sh
./install.sh
# To uninstall:
./uninstall.sh
```

### Manual Installation

1. Copy this repository into `~/.gemini/config/plugins/office-viewer/`.
2. Install dependencies and build the single-file UI:
   ```bash
   cd ~/.gemini/config/plugins/office-viewer
   npm install --no-audit --no-fund
   npm run build
   ```
3. Antigravity discovers `~/.gemini/config/plugins/office-viewer/` automatically — manage it anytime in **Customizations**.

## Project Structure

```text
antigravity-office-viewer-plugin/
├── plugin.json                 # Antigravity plugin manifest
├── mcp_config.json             # Local MCP server definition
├── assets/logo.svg             # Plugin icon
├── rules/AGENTS.md             # Global auto-preview rule
├── skills/office-viewer/       # Agent skill instructions
├── server/index.mjs            # MCP server (file entrypoint, aux_pane viewer, read_office_text, converter, conversation scanner)
├── src/                        # MCP App frontend (app.js, styles.css, template.html)
├── scripts/build-ui.mjs        # esbuild single-file HTML bundler
├── install.ps1 / install.sh    # One-click installers
├── uninstall.ps1 / uninstall.sh# One-click uninstallers
└── LICENSE                     # MIT
```

## License

[MIT](./LICENSE)

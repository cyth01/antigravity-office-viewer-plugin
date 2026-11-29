# Antigravity Office Viewer Plugin

[简体中文](./README.zh-CN.md) | English

A native **MCP App plugin** for **Google Antigravity (Antigravity 2.0 Desktop App)** that lets you preview **Word (`.docx`, `.doc`)**, **Excel (`.xlsx`, `.xls`, `.csv`)**, and **PowerPoint (`.pptx`, `.ppt`)** files directly inside the right-hand side pane — with zero binary patching, zero DLL injection, and 100% local offline rendering.

## Why This Plugin?

Antigravity natively previews Markdown (`.md`), images, PDFs, and code in the side pane, but not Microsoft Office files. Unlike DLL-injection workarounds built for the IDE, this plugin strictly follows the **official Antigravity Plugin + MCP Apps (SEP-1865) specification** and is designed around iterative AI document workflows (resumes, recommendation letters, reports, spreadsheets, and slide decks).

## Features

- **Word (`.docx`, `.doc`)**
  - Dual rendering modes: **Original Layout** (`docx-preview` with pagination, tables, images, and auto-fit width / zoom) and **Clean Reader** (`mammoth` adapting to Antigravity's light/dark theme).
- **Excel & CSV (`.xlsx`, `.xls`, `.csv`)**
  - Multi-sheet bottom tabs, sticky column letters & row numbers, merged cells, instant row search/filter, progressive loading for large sheets, and automatic UTF-8 / GB18030 Chinese CSV decoding.
- **PowerPoint (`.pptx`, `.ppt`)**
  - **Continuous Scroll** mode (PDF-like fast browsing) and **Single-Slide** mode (`←` / `→` keyboard navigation), responsive to side-pane resizing.
- **Legacy `.doc` / `.ppt` Support**
  - Automatically converts `.doc` / `.ppt` silently via local WPS Office / Microsoft Office COM (Windows) or LibreOffice (`soffice`), with local disk caching.
- **Built for Iterative AI Workflows**
  - **Auto-Preview Global Rule (`rules/AGENTS.md`)**: Whenever an agent creates or edits an Office document, it automatically pushes the newest version to the side pane.
  - **Sibling Version Quick-Switch Bar**: One-click switching across all Office versions in the same directory, with per-tab close (`×`), **Close Others**, **Close All**, and **Restore**.
  - **Live Auto-Follow**: Automatically refreshes modified documents or switches to newly generated versions in the same folder.
  - **Conversation Document Scoping**: Lists Office files belonging to a conversation newest-first, distinguishes `[Project] ProjectName - SubConversation` vs `[Conversation] Title`, defaults the folder browser to the conversation's directory, and keeps **Recent** collapsed by default.
  - **Cross-Conversation Protection**: Prevents background conversations from silently overwriting a document you are currently reading in another conversation.
- **100% Local & Privacy-First**
  - Bundles all rendering libraries into a single self-contained HTML file (no external network requests under Antigravity's strict `default-src 'none'` CSP).

## Requirements

- **Google Antigravity** (Desktop App 2.0+)
- **Node.js 22+** (uses built-in `node:sqlite` for read-only conversation metadata lookup)
- Optional: WPS Office, Microsoft Office (Windows), or LibreOffice (`soffice`) only if you need legacy `.doc` / `.ppt` conversion.

## Quick Install

### Windows (PowerShell)

```powershell
# Clone or download this repository, then run inside the repository folder:
.\install.ps1
```

### macOS / Linux

```bash
chmod +x ./install.sh
./install.sh
```

### Manual Installation

1. Copy this repository into `~/.gemini/config/plugins/office-viewer/`.
2. Install dependencies and build the single-file MCP App UI:
   ```bash
   cd ~/.gemini/config/plugins/office-viewer
   npm install --no-audit --no-fund
   npm run build
   ```
3. Antigravity automatically discovers plugins in `~/.gemini/config/plugins/` — no app restart required. You can manage, enable, or disable **Office Viewer** in **Customizations**.

## Usage

- **Automatic Preview**: Ask any Antigravity agent to create or modify a `.docx`, `.xlsx`, `.csv`, or `.pptx` file — the bundled rule automatically opens/updates the side pane.
- **Manual Open**: Click **`+`** in the right side pane (or **Office Viewer** in the left sidebar) to browse conversation documents, pick local files, drag files from your OS file manager, or paste a file path (`Ctrl+V`).

## Project Structure

```text
antigravity-office-viewer-plugin/
├── plugin.json                 # Antigravity plugin manifest
├── mcp_config.json             # Local MCP server definition
├── assets/logo.svg             # Plugin icon
├── rules/AGENTS.md             # Global auto-preview rule
├── skills/office-viewer/       # Agent skill instructions
├── server/index.mjs            # MCP server (tools, resources, legacy converter, conversation scanner)
├── src/                        # MCP App frontend (app.js, styles.css, template.html)
├── scripts/build-ui.mjs        # esbuild single-file HTML bundler
├── install.ps1 / install.sh    # One-click local installers
└── LICENSE                     # MIT
```

## Known Platform Limitations

These stem from Antigravity's current MCP App sandbox design rather than the plugin itself:
- Clicking a native `file:///...docx` link inside a chat message is handled by Antigravity's built-in `fileView` and cannot be intercepted by plugins.
- Dragging a chat-message file chip directly into the isolated MCP App iframe is blocked by the host window (dragging from Windows Explorer / Finder works normally).
- When opened manually via `+`, the host does not currently expose the foreground tab's `conversationId` in `hostContext`; use the conversation dropdown inside the drawer or let the agent call `open_office_file` to bind accurately.

## License

[MIT](./LICENSE)

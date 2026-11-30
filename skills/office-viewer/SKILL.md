---
name: office-viewer
description: >-
  Preview and read Word (.docx, .doc), Excel (.xlsx, .xls, .xlsm, .csv, .tsv,
  .ods), and PowerPoint (.pptx, .ppt) files directly inside the Antigravity side
  pane and native file tabs using the Office Viewer MCP App. Always call
  `open_office_file` right after creating or modifying any Office file, and use
  `read_office_text` when you need to extract readable text from Office files.
---

# Office Viewer

Use the `office-viewer_office_viewer` MCP server to preview and inspect local
Word, Excel, and PowerPoint files in Antigravity.

## Tools

- **`view_office_file`** (`type: "file"` entrypoint): Automatically invoked by
  Antigravity when the user clicks any `.docx`, `.doc`, `.xlsx`, `.xls`,
  `.xlsm`, `.csv`, `.tsv`, `.ods`, `.pptx`, or `.ppt` link in chat or the file
  tree.
- **`open_office_file`** (`aux_pane` / `global` entrypoint): Call automatically
  after creating or updating any Office file with:
  - `filePath`: absolute path of the primary/newest Office file
  - `conversationId`: current Conversation ID (from `<user_information>`)
  - `workspaceDir`: active workspace root path (if working inside a project)
  - `relatedFiles`: optional array of companion/version Office files
- **`read_office_text`**: Extract readable text, spreadsheet CSV tables, or
  slide text + speaker notes directly from local Word, Excel, and PowerPoint
  documents without writing ad-hoc scripts.

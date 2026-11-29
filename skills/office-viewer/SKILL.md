---
name: office-viewer
description: >-
  Preview Word (.docx, .doc), Excel (.xlsx, .xls, .csv), and PowerPoint (.pptx,
  .ppt) files directly inside the Antigravity side pane using the Office Viewer
  MCP App. Always call `open_office_file` automatically right after creating or
  modifying any Word, Excel, or PowerPoint file, or whenever the user asks to
  view/preview one.
---

# Office Viewer

Use the `open_office_file` tool from the `office-viewer_office_viewer` MCP
server to automatically display Word, Excel, and PowerPoint files in the
Antigravity side pane.

## Automatic Preview Workflow

- **After creating or updating any Office file** (`.docx`, `.doc`, `.xlsx`,
  `.xls`, `.csv`, `.pptx`, `.ppt`): ALWAYS call `open_office_file` with:
  - `filePath`: absolute path of the primary/newest Office file
  - `conversationId`: current Conversation ID (from `<user_information>`)
  - `workspaceDir`: active workspace root path (if working inside a project)
  - `relatedFiles`: optional array of other companion/version Office files created or updated in the same turn
- **When opening to browse this conversation's Office files**: call `open_office_file` with `conversationId` (and `workspaceDir` if in a project).
- Calling `open_office_file` again updates the open side pane immediately, keeping the conversation document list and preview synced in real time.

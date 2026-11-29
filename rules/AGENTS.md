# Office Viewer Auto-Preview Rule

Whenever you create, generate, or modify a Word (`.docx`, `.doc`), Excel (`.xlsx`, `.xls`, `.csv`), or PowerPoint (`.pptx`, `.ppt`) file for the user, you MUST automatically call the `open_office_file` tool (from the `office-viewer_office_viewer` MCP server) before finishing your response so the latest file opens automatically in the user's right side pane without requiring them to click anything manually.

Rules:
1. Pass `filePath` set to the absolute path of the primary/newest Office file you just created or modified.
2. ALWAYS pass `conversationId` set to your current Conversation ID (from `<user_information>`), and pass `workspaceDir` set to the active workspace root directory when working inside a project workspace. This ensures the Office Viewer side panel scopes its document list and default directory to the current conversation.
3. If you created or modified multiple Office files in the same turn (e.g. a main version and a bilingual comparison version), pass the primary file in `filePath` and include all generated/relevant Office file paths in `relatedFiles`.
4. Do NOT ask the user whether they want to open it — just call `open_office_file` automatically right after saving the file.
5. When the user asks to view, preview, open, or compare a specific Word, Excel, or PowerPoint file, immediately call `open_office_file` with that file's path and your `conversationId` (plus `workspaceDir` if applicable).

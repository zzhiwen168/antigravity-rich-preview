When creating, editing, or asked to preview local OR remote SSH `.html`, `.htm`, `.pptx`, `.ppt`, `.docx`, `.doc`, `.xlsx`, `.xls`, `.csv`, `.pdf`, `.md`, or image files in Antigravity Desktop:

- Push the file to the Rich File Preview side pane by calling `preview_file` on the `rich-preview_rich_preview` MCP server (when available). For files on a remote SSH server (e.g. `myserver-sz`), pass `sshHost` with the POSIX `path` (or pass `myserver-sz:/path/to/file` / `ssh://host/path`) so it is securely fetched and rendered locally.
- Surface the clickable side-pane pill `[File Preview](sidecar://rich-preview/file_preview/)` when the `rich-preview/file_preview` sidecar is running so the user can inspect the rendered result immediately without leaving Antigravity.

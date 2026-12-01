---
name: rich-preview
description: Preview local OR remote SSH server HTML pages, web PPT decks, PowerPoint (.pptx/.ppt), Word (.docx/.doc), Excel (.xlsx/.xls/.csv), PDF, Markdown, and image files directly inside Antigravity's side pane using the Rich File Preview sidecar panel. Use whenever the user wants to preview, inspect, or render local or SSH remote HTML/PPT/Word/Excel/PDF files, or right after generating or updating one of these files.
---

# Rich File Preview

Use this skill to render rich local documents inside Antigravity Desktop's side pane (`AUX_PANE`) or full-width sidebar (`SIDEBAR`) instead of raw source code.

## Supported Formats & Engines

- **HTML / Web PPT (`.html`, `.htm`)**: Interactive full-document HTML preview by default in the MCP App file viewer (with 1-click switch to DOMPurify safe-static preview or isolated opaque-origin Sidecar sandbox), local directory-confined asset inlining, hot-reload on save, and scaled deck modes designed for narrow side panes.
- **PowerPoint (`.pptx`, `.ppt`)**: Hybrid engine — macro-disabled (`AutomationSecurity=3`) local Microsoft PowerPoint COM (atomic cached PNG slides + speaker notes) or LibreOffice when available, with automatic fallback to a zero-dependency pure-JS OOXML slide renderer.
- **Word (`.docx`, `.doc`, `.rtf`)**: Instant `.docx` rendering via `docx-preview` with auto-fit side-pane scaling, plus 1-click switch to high-fidelity Office/LibreOffice PDF rendering (used automatically for `.doc`/`.rtf`).
- **Excel & CSV (`.xlsx`, `.xlsm`, `.csv`, `.tsv`)**: Multi-sheet spreadsheet viewer powered by **ExcelJS** with compact paginated 50-row default layout, generous 2-axis scrolling space, single-line ellipsis + optional bounded wrap, expandable formula/cell inspector, merged cells, and UTF-8/GB18030 Chinese CSV auto-detection.
- **PDF / Markdown / SVG / Images**: Lazy-rendered offline PDF.js, DOMPurify-sanitized GFM Markdown renderer, and zoomable image/SVG viewer.

- **Remote SSH Server Preview**: Directly preview files stored on any SSH server configured in `~/.ssh/config` (e.g. `myserver-sz:/path/to/report.html` or `ssh://user@host:port/path`). Uses non-interactive `BatchMode=yes` OpenSSH transport with symlink/sensitive-path guards, 64 MB cap, and mtime-verified local cache so remote HTML, Office, PDF, CSV/Excel, Markdown, and image files render locally with full fidelity.

## Workflow

1. Call the MCP tool `preview_file` (on server `rich-preview_rich_preview`):
   - Local file: pass `path` (absolute path).
   - Remote SSH file: pass `path` as `"myserver-sz:/path/to/file.html"` / `"ssh://host/path/to/file.pdf"`, OR pass `sshHost: "myserver-sz"` with POSIX `path: "/path/to/file.html"` (optional `sshUser`, `sshPort`, `refresh: true`).
   - `mode`: `"auto"` (default), `"office"` (force high-fidelity Office conversion), or `"fast"` (force instant pure-JS rendering).
2. To list previewable files in a local or remote SSH directory, call `list_previewable_files` (with `root` and optional `sshHost`).
3. To adjust the maximum simultaneous preview windows/tabs (1–8, default `3`) or default layout (`"tabs"` vs `"split"`), call `configure_preview`.
3. If the `rich-preview/file_preview` sidecar is enabled and running, include a single clickable pill in your response to open or focus the side pane:

   [File Preview](sidecar://rich-preview/file_preview/)

4. If the sidecar is not enabled yet, guide the user to enable the plugin and its **Rich File Preview** sidecar on [Rich File Preview](customization://rich-preview).

---
name: universal-preview
description: >-
  Open and preview Office documents (.pptx, .docx, .xlsx, .wps, .dps, .et), PDFs,
  HTML pages, SVGs, EPUBs, ZIP archives, audio/video files, fonts, Markdown, and
  code files in the Universal File Preview multi-tab panel. Use when the user
  asks to preview a local file, inspect large (>10 MiB) documents, or open the
  multi-tab file preview workspace.
---

# Universal File Preview (`universal-preview`)

`universal-preview` provides a persistent multi-tab file previewer inside Antigravity via MCP Apps (`ui://universal-preview/viewer.html`).

## Two Ways Files Open

1. **Direct Click on `file://` Links (`preview_file` `file` entrypoint)**:
   - Clicking any supported file link in chat (`.pdf`, `.ppt`, `.pptx`, `.odp`, `.ppsx`, `.dps`, `.doc`, `.docx`, `.odt`, `.rtf`, `.wps`, `.xls`, `.xlsx`, `.ods`, `.csv`, `.tsv`, `.et`, `.html`, `.htm`, `.xhtml`, `.svg`, `.epub`, `.zip`, `.mp3`, `.wav`, `.ogg`, `.flac`, `.m4a`, `.aac`, `.mp4`, `.webm`, `.mov`, `.ttf`, `.otf`, `.woff`, `.woff2`) opens `Universal File Preview` directly in the right-hand pane and pins it into the persistent server-backed multi-tab bar so earlier files are never lost.
2. **Side Panel / Full-Page / Large Files (`open_preview_panel` tool)**:
   - Call `mcp_universal-preview_preview_open_preview_panel` (or `call_mcp_tool` on server `universal-preview_preview`, tool `open_preview_panel`) with `{ "path": "D:/..." }` to open any local file (including files `>10 MiB`, Markdown, JSON, or source code) in the persistent multi-tab side panel, or call `{}` to open the directory browser and multi-tab workspace.

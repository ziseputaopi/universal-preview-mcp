# Universal File Preview MCP (`universal-preview-mcp`)

A local **Model Context Protocol (MCP) App** plugin that brings a persistent, multi-tab, high-fidelity file preview workspace to AI coding IDEs and agent environments.

Preview **PDF, Office/WPS/ODF documents (`.pptx`, `.docx`, `.xlsx`, `.wps`, `.dps`, `.et`), CSV/TSV, HTML, SVG, Markdown, code, EPUB, ZIP archives, audio/video, and font files** directly inside a side panel—with 512 KB chunked binary streaming for files larger than 10 MiB and zero cloud uploads.

## Key Features

- **MCP Apps Architecture (`@modelcontextprotocol/sdk` + `@modelcontextprotocol/ext-apps`)**: Exposes both an interactive side-panel entrypoint (`open_preview_panel`) and direct `file://` preview tool (`preview_file`), keeping opened tabs persisted across sessions in `open-tabs.json`.
- **512 KB Chunked Binary Streaming**: Streams large local files (>10 MiB) safely from the Node.js MCP server to the browser viewer without exceeding MCP message payload limits.
- **High-Fidelity Offline Renderers**:
  - **PDF**: Bundled `pdfjs-dist` with main-thread fake worker and offline CJK CMap / standard font support.
  - **Presentations & Word Docs (`.pptx`, `.ppt`, `.dps`, `.docx`, `.doc`, `.wps`, `.odt`, `.rtf`)**: Headless LibreOffice (`soffice`) conversion using an isolated user profile + SHA-256 PDF cache, with instant `docx-preview` fallback.
  - **Spreadsheets (`.xlsx`, `.xls`, `.et`, `.ods`, `.csv`, `.tsv`)**: Interactive multi-sheet `SheetJS` table viewer with live search/filtering plus a one-click toggle to **LibreOffice Print Layout**.
  - **HTML & SVG**: Shadow DOM preview with light/dark canvas toggle, one-click headless Chromium/Edge PDF render (`--headless=new --print-to-pdf`), and copyable source view.
  - **Archives, EPUB, Media & Fonts**: `JSZip` archive tree inspector, EPUB chapter reader, HTML5 Blob URL audio/video playback, and interactive `.ttf`/`.otf`/`.woff2` font specimen tester.
- **Cross-Platform Native Open / Reveal**: Opens files in the default system application or reveals them in Explorer / Finder / file manager.

## Architecture

```text
universal-preview-mcp/
├── plugin.json                      # Plugin manifest
├── mcp_config.json                  # Stdio MCP server wiring
├── scripts/build.mjs                # esbuild bundler (inlines viewer UI into dist/viewer.html)
├── src/
│   ├── server.mjs                   # MCP stdio server, tab state, LibreOffice/Edge converters, chunked reader
│   ├── viewer.js                    # Multi-tab frontend renderer (PDF.js, SheetJS, docx-preview, JSZip, Marked)
│   ├── viewer.css                   # Responsive theme-aware viewer styles
│   └── template.html                # Single-file HTML app shell
└── skills/universal-preview/SKILL.md # Agent skill instructions
```

## Quick Start

```bash
npm install
npm run build
```

Run the MCP server directly over stdio:

```bash
node dist/server.mjs --cache-dir=./.cache
```

Optional environment variables:
- `UNIVERSAL_PREVIEW_ROOTS`: Semicolon-separated (Windows) or colon-separated (macOS/Linux) workspace root paths used when resolving filenames.

## License

MIT

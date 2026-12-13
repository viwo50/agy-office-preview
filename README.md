# antigravity-doc-preview

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](./LICENSE)
[![Platform: Windows | macOS](https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-lightgrey.svg)](#prerequisites)
[![Protocol: MCP Apps](https://img.shields.io/badge/Protocol-MCP%20Apps-green.svg)](https://github.com/modelcontextprotocol/ext-apps)

A [Google Antigravity](https://antigravity.google) **MCP App** plugin (`doc-preview`) that renders local **PDF, Word, PowerPoint, and Excel** documents natively in the Antigravity side pane — with zoom controls, per-conversation document history, one-click PDF export, native app launch, and file manager reveal, all with **zero multimodal image token overhead**.

---

## Key Features

- **ChatGPT-Style Native Spreadsheet Grid**: `.xlsx`, `.xlsm`, `.xls`, `.csv`, and `.tsv` files render directly in an interactive grid with original fill/font colors, merged cells, frozen rows/columns, formula bar (`A1 | fx`), bottom sheet tabs, and cell range selection — **zero LibreOffice or Excel dependency required**.
- **Native PDF & Office Preview**: `.pdf` renders via bundled [PDF.js](https://mozilla.github.io/pdf.js/). `.docx` / `.doc` and `.pptx` / `.ppt` convert on demand via headless LibreOffice (or Microsoft Office COM fallback on Windows) and cache locally.
- **Zero Multimodal Token Cost**: Parsed spreadsheet grids and PDF bytes stream through app-only tools (`visibility: ["app"]`) without feeding screenshots into the model context.
- **Ask for Changes & In-Pane File Browser**: Select any cell range in a spreadsheet and click **Ask for changes** to send or attach the exact sheet coordinates and values to chat; switch between recent files and workspace folder documents directly from the top file dropdown.
- **Quick Actions**: Zoom presets (`75%–150%` / `Fit width`), one-click file/PDF download, open in default app, and reveal in Explorer / Finder.
- **Bundled Agent Rules**: Ships with `rules/AGENTS.md` so Antigravity automatically opens the side-pane preview whenever it creates or updates a spreadsheet, office document, or PDF.

---

## Prerequisites

Supports **Windows** and **macOS**.

1. **Node.js 18+** *(required to run the MCP server)*
   - **Windows**: `winget install OpenJS.NodeJS.LTS` (or download from [nodejs.org](https://nodejs.org))
   - **macOS**: `brew install node`

2. **LibreOffice or Microsoft Office** *(optional — required only for Word and PowerPoint conversion; **Excel/CSV grid and native PDF preview work out of the box**)*
   - **Windows**: `winget install TheDocumentFoundation.LibreOffice` (if LibreOffice is not installed, Word/PowerPoint automatically falls back to Microsoft Office COM when Word/PowerPoint is installed)
   - **macOS**: `brew install --cask libreoffice`
   - Or download from [libreoffice.org](https://www.libreoffice.org/download/).

---

## Installation

### Windows (PowerShell)

Clone the repository and run the Windows installer:

```powershell
git clone https://github.com/viwo50/antigravity-doc-preview.git
cd antigravity-doc-preview
powershell -ExecutionPolicy Bypass -File .\install.ps1
```

### macOS / Linux

```bash
git clone https://github.com/viwo50/antigravity-doc-preview.git
cd antigravity-doc-preview
chmod +x install.sh && ./install.sh
```

Once installed, open **Antigravity → Customizations → Installed** and verify that **Document Preview (`doc-preview`)** is listed and enabled. Plugins are discovered automatically; if it does not appear immediately, restart Antigravity once.

---

## Usage

- **Automatic**: Ask Antigravity to create or edit a `.pdf`, `.docx`, `.pptx`, or `.xlsx` file. Once generated, Antigravity invokes `preview_document` and displays the rendered document in the right-hand **Document Preview** pane.
- **Manual**: Click the **`+`** button in the Antigravity side pane and select **Document Preview** to reopen and switch between recent documents.
- **Disable or Uninstall**: Manage the plugin anytime under **Customizations → Installed → Document Preview**.

---

## Architecture

```text
Antigravity Agent ──(preview_document)──▶ MCP Server (src/server.mjs)
                                              │  ├─ Reuses up-to-date sibling PDF or local cache
                                              │  └─ Converts Office docs via headless LibreOffice
                                              ▼
Antigravity Side Pane ◀──(get_pdf_chunk)── Self-Contained HTML Viewer (dist/viewer.html)
  (isolated iframe,       app-only tool       └─ PDF.js in-memory worker (CSP-compliant)
   0 model tokens)
```

---

## Project Structure

```text
antigravity-doc-preview/
├── install.ps1                   # Windows PowerShell installer
├── install.sh                    # macOS/Linux Bash installer
├── LICENSE                       # MIT License
├── README.md
└── doc-preview/                  # Plugin bundle installed to ~/.gemini/config/plugins/doc-preview
    ├── plugin.json               # Plugin manifest
    ├── mcp_config.json           # MCP server configuration (runs `node` cross-platform)
    ├── package.json
    ├── bin/
    │   └── run-server.sh         # Legacy macOS/Linux Node.js wrapper
    ├── dist/
    │   └── viewer.html           # Pre-bundled single-file PDF.js MCP App UI
    ├── rules/
    │   └── AGENTS.md             # Agent rules for automatic document preview & versioning
    ├── scripts/
    │   └── build-ui.mjs          # esbuild single-file HTML bundler
    └── src/
        ├── server.mjs            # MCP server (PDF conversion, caching, chunked streaming)
        └── viewer.js             # Frontend viewer logic and PDF.js renderer
```

---

## Development

To modify the viewer UI (`doc-preview/src/viewer.js`) and rebuild the single-file bundle:

```bash
cd doc-preview
npm install
npm run build
```

Then run `.\install.ps1` (Windows) or `./install.sh` (macOS/Linux) from the repository root (or copy `doc-preview/` into `~/.gemini/config/plugins/doc-preview/`) and reload the MCP server in Antigravity.

---

## License & Attribution

[MIT](./LICENSE) © 2026 [viwo50](https://github.com/viwo50) (forked and extended for Windows & native spreadsheet grid preview from [Leizi-Raylan/antigravity-doc-preview](https://github.com/Leizi-Raylan/antigravity-doc-preview), © 2026 Leizi-Raylan).

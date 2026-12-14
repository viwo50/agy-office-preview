import esbuild from "esbuild";
import fsp from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, "..");

const result = await esbuild.build({
  entryPoints: [path.join(ROOT, "src", "viewer.js")],
  bundle: true,
  minify: true,
  format: "esm",
  target: ["es2022"],
  write: false,
  define: {
    "process.env.NODE_ENV": '"production"',
  },
});

const jsCode = result.outputFiles[0].text.replace(/<\/script>/gi, "<\\/script>");

const html = `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Office Preview</title>
  <style>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 0;
      width: 100%;
      height: 100%;
      overflow: hidden;
      background: var(--color-background-primary, #ffffff);
      color: var(--color-text-primary, #0d0d0d);
      font-family: var(--font-sans, -apple-system, BlinkMacSystemFont, "Segoe UI", "Microsoft YaHei", sans-serif);
      font-size: 13px;
    }
    .shell {
      display: flex;
      flex-direction: column;
      width: 100%;
      height: 100%;
      position: relative;
    }

    /* Top Toolbar (ChatGPT style) */
    .toolbar {
      flex: 0 0 auto;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      padding: 6px 12px;
      background: var(--color-background-primary, #ffffff);
      border-bottom: 1px solid var(--color-border-primary, #e5e7eb);
      min-height: 44px;
      position: relative;
      z-index: 30;
    }
    .group {
      display: flex;
      align-items: center;
      gap: 6px;
      min-width: 0;
    }
    .btn {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      height: 30px;
      padding: 0 10px;
      border-radius: 8px;
      border: 1px solid transparent;
      background: transparent;
      color: var(--color-text-primary, #0d0d0d);
      font-size: 12.5px;
      font-weight: 500;
      cursor: pointer;
      white-space: nowrap;
      transition: background 0.14s ease, border-color 0.14s ease;
    }
    .btn:hover:not(:disabled) {
      background: var(--color-background-secondary, #f3f4f6);
    }
    .btn:disabled {
      opacity: 0.4;
      cursor: not-allowed;
    }
    .btn-outline {
      border-color: var(--color-border-primary, #e2e8f0);
      background: var(--color-background-primary, #ffffff);
    }
    .btn-outline:hover:not(:disabled) {
      background: var(--color-background-secondary, #f8fafc);
    }
    .btn-icon {
      width: 30px;
      padding: 0;
    }
    .file-trigger {
      max-width: 240px;
      font-weight: 600;
      padding: 0 8px;
    }
    .file-trigger-name {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
    }
    .file-icon {
      width: 18px;
      height: 18px;
      border-radius: 4px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      font-size: 10px;
      font-weight: 700;
      flex: 0 0 auto;
      color: #ffffff;
      background: #107c41;
    }
    .file-icon.pdf { background: #d9383a; }
    .file-icon.word { background: #185abd; }
    .file-icon.ppt { background: #c43e1c; }

    .page-info {
      display: none;
      font-size: 12px;
      font-variant-numeric: tabular-nums;
      color: var(--color-text-secondary, #6b7280);
      padding: 0 4px;
      white-space: nowrap;
    }

    /* Popovers */
    .popover {
      position: absolute;
      top: 42px;
      background: var(--color-background-primary, #ffffff);
      border: 1px solid var(--color-border-primary, #e5e7eb);
      border-radius: 12px;
      box-shadow: 0 10px 28px rgba(0, 0, 0, 0.14);
      z-index: 60;
      display: none;
      flex-direction: column;
      overflow: hidden;
    }
    .popover.open { display: flex; }
    .file-popover {
      left: 12px;
      width: min(360px, calc(100vw - 24px));
      max-height: 420px;
    }
    .zoom-popover {
      right: 78px;
      width: 132px;
      padding: 4px;
    }
    .more-popover {
      right: 12px;
      width: 230px;
      padding: 6px;
    }
    .ask-popover {
      left: 12px;
      width: min(400px, calc(100vw - 24px));
      padding: 12px;
      gap: 8px;
    }
    .popover-search {
      padding: 8px 10px;
      border-bottom: 1px solid var(--color-border-primary, #e5e7eb);
      display: flex;
      gap: 6px;
    }
    .input {
      width: 100%;
      height: 30px;
      padding: 0 10px;
      border-radius: 8px;
      border: 1px solid var(--color-border-primary, #d1d5db);
      background: var(--color-background-primary, #ffffff);
      color: var(--color-text-primary, #111827);
      font-size: 12px;
      outline: none;
    }
    .input:focus, .textarea:focus {
      border-color: #2563eb;
    }
    .textarea {
      width: 100%;
      min-height: 68px;
      padding: 8px 10px;
      border-radius: 8px;
      border: 1px solid var(--color-border-primary, #d1d5db);
      background: var(--color-background-primary, #ffffff);
      color: var(--color-text-primary, #111827);
      font-family: inherit;
      font-size: 12.5px;
      resize: vertical;
      outline: none;
    }
    .popover-scroll {
      overflow-y: auto;
      padding: 6px;
      display: flex;
      flex-direction: column;
      gap: 2px;
    }
    .popover-section-label {
      font-size: 11px;
      font-weight: 600;
      color: var(--color-text-secondary, #6b7280);
      padding: 6px 8px 3px;
    }
    .menu-item {
      display: flex;
      align-items: center;
      gap: 8px;
      width: 100%;
      padding: 7px 10px;
      border: none;
      border-radius: 8px;
      background: transparent;
      color: var(--color-text-primary, #111827);
      font-size: 12.5px;
      text-align: left;
      cursor: pointer;
    }
    .menu-item:hover {
      background: var(--color-background-secondary, #f3f4f6);
    }
    .menu-item.active {
      background: #eff6ff;
      color: #1d4ed8;
      font-weight: 600;
    }
    .menu-item-meta {
      margin-left: auto;
      font-size: 11px;
      color: var(--color-text-secondary, #6b7280);
      flex: 0 0 auto;
    }
    .menu-item-text {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      min-width: 0;
    }
    .menu-divider {
      height: 1px;
      background: var(--color-border-primary, #e5e7eb);
      margin: 4px 2px;
    }
    .menu-header {
      display: flex;
      align-items: center;
      gap: 8px;
      padding: 6px 10px 8px;
      font-size: 12px;
      font-weight: 600;
      color: var(--color-text-primary, #111827);
    }

    /* Formula Bar (Spreadsheet Mode) */
    .formula-bar {
      flex: 0 0 auto;
      display: none;
      align-items: flex-start;
      background: #ffffff;
      color: #1f2328;
      border-bottom: 1px solid #e1e4e8;
      min-height: 32px;
      font-size: 12.5px;
    }
    .formula-bar.active { display: flex; }
    .cell-ref-box {
      flex: 0 0 76px;
      padding: 6px 10px;
      text-align: center;
      font-weight: 600;
      font-variant-numeric: tabular-nums;
      color: #1f2328;
      border-right: 1px solid #e1e4e8;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }
    .fx-badge {
      flex: 0 0 auto;
      padding: 6px 8px;
      font-style: italic;
      font-weight: 600;
      color: #6b7280;
      user-select: none;
    }
    .formula-text {
      flex: 1 1 auto;
      padding: 6px 10px 6px 2px;
      max-height: 68px;
      overflow-y: auto;
      white-space: pre-wrap;
      word-break: break-word;
      line-height: 1.4;
      color: #111827;
    }

    /* Main Viewport */
    .viewport {
      flex: 1 1 auto;
      overflow: auto;
      scrollbar-gutter: stable;
      position: relative;
      background: var(--color-background-secondary, #f3f4f6);
    }
    .viewport.sheet-mode {
      background: #ffffff;
    }

    /* Spreadsheet Grid */
    .grid-wrap {
      display: none;
      min-width: 100%;
      min-height: 100%;
      background: #ffffff;
    }
    .grid-wrap.active { display: block; }
    table.sheet-grid {
      border-collapse: separate;
      border-spacing: 0;
      table-layout: fixed;
      background: #ffffff;
      color: #111111;
      user-select: text;
    }
    table.sheet-grid th,
    table.sheet-grid td {
      box-sizing: border-box;
      border-right: 1px solid #e1e4e8;
      border-bottom: 1px solid #e1e4e8;
      padding: 4px 7px;
      vertical-align: top;
      text-align: left;
      overflow-wrap: break-word;
      word-break: break-word;
      white-space: pre-wrap;
      line-height: 1.38;
    }
    .col-hdr {
      position: sticky;
      top: 0;
      z-index: 15;
      height: 24px;
      background: #f6f8fa !important;
      color: #57606a !important;
      font-size: 11.5px;
      font-weight: 600;
      text-align: center !important;
      vertical-align: middle !important;
      padding: 0 4px !important;
      user-select: none;
    }
    .corner-hdr {
      position: sticky;
      top: 0;
      left: 0;
      z-index: 25;
      width: 42px;
      min-width: 42px;
      height: 24px;
      background: #f6f8fa !important;
      border-right: 1px solid #d0d7de !important;
      border-bottom: 1px solid #d0d7de !important;
    }
    .row-hdr {
      position: sticky;
      left: 0;
      z-index: 12;
      width: 42px;
      min-width: 42px;
      background: #f6f8fa !important;
      color: #57606a !important;
      font-size: 11.5px;
      font-weight: 500;
      text-align: center !important;
      vertical-align: middle !important;
      padding: 2px 4px !important;
      user-select: none;
    }
    .hdr-active {
      background: #e8f0fe !important;
      color: #1967d2 !important;
      font-weight: 700;
    }
    .frozen-row-cell {
      position: sticky;
      z-index: 10;
    }
    .frozen-col-cell {
      position: sticky;
      left: 42px;
      z-index: 11;
    }
    .frozen-both-cell {
      position: sticky;
      left: 42px;
      z-index: 14;
    }
    .freeze-bottom {
      border-bottom: 1.5px solid #9aa0a6 !important;
    }
    .freeze-right {
      border-right: 1.5px solid #9aa0a6 !important;
    }
    td.grid-cell {
      cursor: cell;
    }
    td.cell-selected {
      outline: 2px solid #1a73e8;
      outline-offset: -2px;
    }
    td.grid-cell:not(.frozen-row-cell):not(.frozen-col-cell):not(.frozen-both-cell).cell-selected {
      position: relative;
      z-index: 5;
    }
    td.cell-in-range {
      box-shadow: inset 0 0 0 9999px rgba(26, 115, 232, 0.12);
    }

    /* Bottom Sheet Tabs */
    .sheet-tabs-bar {
      flex: 0 0 auto;
      display: none;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      height: 36px;
      padding: 0 10px;
      background: #f8f9fa;
      border-top: 1px solid #d0d7de;
      color: #374151;
    }
    .sheet-tabs-bar.active { display: flex; }
    .sheet-tabs-scroll {
      display: flex;
      align-items: center;
      gap: 2px;
      overflow-x: auto;
      min-width: 0;
      flex: 1 1 auto;
      scrollbar-width: thin;
    }
    .sheet-tab {
      flex: 0 0 auto;
      height: 28px;
      padding: 0 12px;
      border: 1px solid transparent;
      border-radius: 6px;
      background: transparent;
      color: #4b5563;
      font-size: 12px;
      font-weight: 500;
      cursor: pointer;
      white-space: nowrap;
    }
    .sheet-tab:hover {
      background: #e9ecef;
      color: #111827;
    }
    .sheet-tab.active {
      background: #ffffff;
      color: #107c41;
      font-weight: 600;
      border-color: #d0d7de;
      box-shadow: 0 1px 2px rgba(0, 0, 0, 0.06);
    }
    .sheet-meta {
      flex: 0 0 auto;
      font-size: 11px;
      color: #6b7280;
      white-space: nowrap;
    }

    /* PDF Pages */
    .pages {
      display: none;
      flex-direction: column;
      align-items: center;
      gap: 14px;
      padding: 16px;
    }
    .pages.active { display: flex; }
    .page-wrap {
      line-height: 0;
      background: #ffffff;
      box-shadow: 0 2px 10px rgba(0, 0, 0, 0.12);
      border-radius: 2px;
      overflow: hidden;
    }
    .page-canvas { display: block; }

    /* Status & Toast */
    .status-box {
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      min-height: 280px;
      text-align: center;
      padding: 24px;
      gap: 8px;
    }
    .status-title {
      font-size: 14px;
      font-weight: 600;
      color: var(--color-text-primary, #111827);
    }
    .status-sub {
      font-size: 12px;
      color: var(--color-text-secondary, #6b7280);
      max-width: 440px;
      line-height: 1.5;
    }
    .ask-badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 3px 8px;
      border-radius: 6px;
      background: #eff6ff;
      color: #1d4ed8;
      font-size: 11.5px;
      font-weight: 600;
      align-self: flex-start;
    }
    .ask-actions {
      display: flex;
      justify-content: flex-end;
      gap: 8px;
    }
    .btn-primary {
      background: #111827;
      color: #ffffff;
      border-color: #111827;
    }
    .btn-primary:hover:not(:disabled) {
      background: #1f2937;
    }
    .toast {
      position: fixed;
      bottom: 46px;
      left: 50%;
      transform: translateX(-50%) translateY(10px);
      background: #111827;
      color: #ffffff;
      padding: 6px 14px;
      border-radius: 999px;
      font-size: 12px;
      opacity: 0;
      pointer-events: none;
      z-index: 100;
      transition: opacity 0.2s ease, transform 0.2s ease;
    }
    .toast.show {
      opacity: 0.95;
      transform: translateX(-50%) translateY(0);
    }
  </style>
</head>
<body>
  <div class="shell">
    <div class="toolbar">
      <div class="group" style="min-width: 0; flex: 1 1 auto;">
        <button id="btnFileSwitch" class="btn file-trigger" type="button" title="Switch or browse document">
          <span id="fileIcon" class="file-icon">X</span>
          <span id="fileTitle" class="file-trigger-name">Office Preview</span>
          <span style="font-size: 10px; opacity: 0.65;">▾</span>
        </button>
        <button id="btnAskChanges" class="btn btn-outline" type="button" style="display: none;" title="Ask AI to modify selected cells or document">
          <span>✦</span>
          <span>Ask for changes</span>
        </button>
      </div>
      <div class="group">
        <span id="pageInfo" class="page-info">- / -</span>
        <button id="btnZoom" class="btn btn-outline" type="button" title="Zoom">
          <span id="zoomLabel">100%</span>
          <span style="font-size: 10px; opacity: 0.65;">▾</span>
        </button>
        <button id="btnDownload" class="btn btn-icon" type="button" title="Download">↓</button>
        <button id="btnMore" class="btn btn-icon" type="button" title="More actions">•••</button>
      </div>
    </div>

    <!-- File Switcher Popover -->
    <div id="filePopover" class="popover file-popover">
      <div class="popover-search">
        <input id="fileFilterInput" class="input" type="text" placeholder="Filter files or paste full path + Enter..." />
      </div>
      <div id="fileListContainer" class="popover-scroll"></div>
    </div>

    <!-- Ask for changes Popover -->
    <div id="askPopover" class="popover ask-popover">
      <div id="askSelectionBadge" class="ask-badge">Selection</div>
      <textarea id="askInput" class="textarea" placeholder="Describe what you want changed (e.g. 把选中单元格改得更精简，或补充例题)..."></textarea>
      <div class="ask-actions">
        <button id="btnAskCancel" class="btn btn-outline" type="button">Cancel</button>
        <button id="btnAskAttach" class="btn btn-outline" type="button">Attach context</button>
        <button id="btnAskSend" class="btn btn-primary" type="button">Send</button>
      </div>
    </div>

    <!-- Zoom Popover -->
    <div id="zoomPopover" class="popover zoom-popover"></div>

    <!-- More Actions Popover -->
    <div id="morePopover" class="popover more-popover">
      <div class="menu-header">
        <span id="moreFileIcon" class="file-icon">X</span>
        <span id="moreFileName" class="menu-item-text">Document</span>
      </div>
      <div class="menu-divider"></div>
      <button id="actDefaultApp" class="menu-item" type="button">Default app</button>
      <button id="actRevealFolder" class="menu-item" type="button">Open in folder</button>
      <button id="actSaveSource" class="menu-item" type="button">Save as...</button>
      <button id="actDownloadPdf" class="menu-item" type="button" style="display: none;">Download PDF</button>
    </div>

    <!-- Formula Bar -->
    <div id="formulaBar" class="formula-bar">
      <div id="cellRefBox" class="cell-ref-box">A1</div>
      <div class="fx-badge">fx</div>
      <div id="formulaText" class="formula-text"></div>
    </div>

    <!-- Main Viewport -->
    <div id="viewport" class="viewport">
      <div id="statusBox" class="status-box">
        <div class="status-title">Office Preview is ready</div>
        <div class="status-sub">Click the filename dropdown above to open a local file, or ask Antigravity to preview any .xlsx, .xls, .csv, .pdf, .docx, or .pptx.</div>
      </div>
      <div id="gridWrap" class="grid-wrap"></div>
      <div id="pages" class="pages"></div>
    </div>

    <!-- Bottom Sheet Tabs -->
    <div id="sheetTabsBar" class="sheet-tabs-bar">
      <div id="sheetTabsScroll" class="sheet-tabs-scroll"></div>
      <div id="sheetMeta" class="sheet-meta"></div>
    </div>
  </div>
  <div id="toast" class="toast"></div>
  <script type="module">${jsCode}</script>
</body>
</html>`;

const outPath = path.join(ROOT, "dist", "viewer.html");
await fsp.mkdir(path.dirname(outPath), { recursive: true });
await fsp.writeFile(outPath, html, "utf8");
const stat = await fsp.stat(outPath);
console.log(`Built ${outPath} (${(stat.size / (1024 * 1024)).toFixed(2)} MiB)`);

import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import * as pdfjsLib from "pdfjs-dist/build/pdf.min.mjs";
import * as pdfjsWorker from "pdfjs-dist/build/pdf.worker.min.mjs";

globalThis.pdfjsWorker = pdfjsWorker;

const app = new App({ name: "office-preview", version: "2.0.0" }, {});

const el = {
  btnFileSwitch: document.getElementById("btnFileSwitch"),
  fileIcon: document.getElementById("fileIcon"),
  fileTitle: document.getElementById("fileTitle"),
  btnAskChanges: document.getElementById("btnAskChanges"),
  pageInfo: document.getElementById("pageInfo"),
  btnZoom: document.getElementById("btnZoom"),
  zoomLabel: document.getElementById("zoomLabel"),
  btnDownload: document.getElementById("btnDownload"),
  btnMore: document.getElementById("btnMore"),
  filePopover: document.getElementById("filePopover"),
  fileFilterInput: document.getElementById("fileFilterInput"),
  fileListContainer: document.getElementById("fileListContainer"),
  askPopover: document.getElementById("askPopover"),
  askSelectionBadge: document.getElementById("askSelectionBadge"),
  askInput: document.getElementById("askInput"),
  btnAskCancel: document.getElementById("btnAskCancel"),
  btnAskAttach: document.getElementById("btnAskAttach"),
  btnAskSend: document.getElementById("btnAskSend"),
  zoomPopover: document.getElementById("zoomPopover"),
  morePopover: document.getElementById("morePopover"),
  moreFileIcon: document.getElementById("moreFileIcon"),
  moreFileName: document.getElementById("moreFileName"),
  actDefaultApp: document.getElementById("actDefaultApp"),
  actRevealFolder: document.getElementById("actRevealFolder"),
  actSaveSource: document.getElementById("actSaveSource"),
  actDownloadPdf: document.getElementById("actDownloadPdf"),
  formulaBar: document.getElementById("formulaBar"),
  cellRefBox: document.getElementById("cellRefBox"),
  formulaText: document.getElementById("formulaText"),
  viewport: document.getElementById("viewport"),
  statusBox: document.getElementById("statusBox"),
  gridWrap: document.getElementById("gridWrap"),
  pages: document.getElementById("pages"),
  sheetTabsBar: document.getElementById("sheetTabsBar"),
  sheetTabsScroll: document.getElementById("sheetTabsScroll"),
  sheetMeta: document.getElementById("sheetMeta"),
  toast: document.getElementById("toast"),
};

const state = {
  doc: null,
  recent: [],
  workspaceDocs: [],
  workspaceRoot: null,
  conversationId: null,
  // PDF state
  pdfDoc: null,
  pdfBytes: null,
  zoomMode: "fit", // "fit" | "manual"
  scale: 1.0,
  renderToken: 0,
  lastFitWidth: 0,
  activeRenderTask: null,
  observer: null,
  // Spreadsheet state
  sheetCache: new Map(), // sheetIndex -> sheetData
  activeSheetIndex: 0,
  sheetScale: 1.0,
  selection: { r1: 1, c1: 1, r2: 1, c2: 1 },
  anchor: null,
  isDragging: false,
};

function colLetter(n) {
  let s = "";
  let x = n;
  while (x > 0) {
    const rem = (x - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    x = Math.floor((x - 1) / 26);
  }
  return s;
}

function formatRangeLabel(sel) {
  if (!sel) return "A1";
  const a = `${colLetter(sel.c1)}${sel.r1}`;
  if (sel.r1 === sel.r2 && sel.c1 === sel.c2) return a;
  return `${a}:${colLetter(sel.c2)}${sel.r2}`;
}

function showToast(msg) {
  el.toast.textContent = msg;
  el.toast.classList.add("show");
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => el.toast.classList.remove("show"), 2200);
}

function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, (c) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  }[c]));
}

function setStatus(title, subtitle = "") {
  el.gridWrap.classList.remove("active");
  el.gridWrap.innerHTML = "";
  el.pages.classList.remove("active");
  el.pages.innerHTML = "";
  el.statusBox.style.display = "flex";
  el.statusBox.innerHTML = `
    <div class="status-title">${escapeHtml(title)}</div>
    ${subtitle ? `<div class="status-sub">${escapeHtml(subtitle)}</div>` : ""}
  `;
}

function clearStatus() {
  el.statusBox.style.display = "none";
  el.statusBox.innerHTML = "";
}

function closeAllPopovers(except = null) {
  for (const p of [el.filePopover, el.askPopover, el.zoomPopover, el.morePopover]) {
    if (p !== except) p.classList.remove("open");
  }
}

function getFileBadgeInfo(extUpper) {
  const ext = (extUpper || "").toUpperCase();
  if (ext === "PDF") return { cls: "pdf", label: "P" };
  if (ext === "DOCX" || ext === "DOC") return { cls: "word", label: "W" };
  if (ext === "PPTX" || ext === "PPT") return { cls: "ppt", label: "S" };
  return { cls: "", label: "X" };
}

function base64ToUint8Array(base64) {
  const bin = atob(base64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

async function fetchStreamedBytes(toolName, pathArgKey, filePath) {
  const CHUNK_SIZE = 393216;
  let offset = 0;
  let totalBytes = 0;
  const chunks = [];

  while (true) {
    const res = await app.callServerTool({
      name: toolName,
      arguments: { [pathArgKey]: filePath, offset, length: CHUNK_SIZE },
    });
    const sc = res?.structuredContent;
    if (!sc || !sc.ok) {
      throw new Error(sc?.error || "Failed to read file stream.");
    }
    totalBytes = sc.totalBytes;
    if (sc.bytesRead > 0) {
      chunks.push(base64ToUint8Array(sc.base64));
      offset += sc.bytesRead;
    }
    if (sc.done || sc.bytesRead === 0) break;
  }

  const combined = new Uint8Array(totalBytes);
  let pos = 0;
  for (const c of chunks) {
    combined.set(c, pos);
    pos += c.length;
  }
  return combined;
}

function triggerBrowserDownload(bytes, filename, mimeType = "application/octet-stream") {
  const blob = new Blob([bytes], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function updateToolbar() {
  const doc = state.doc;
  const hasDoc = Boolean(doc);
  const isSheet = doc?.kind === "spreadsheet";

  el.btnDownload.disabled = !hasDoc;
  el.btnZoom.disabled = !hasDoc || (!isSheet && !state.pdfDoc);
  el.btnMore.disabled = !hasDoc;

  if (hasDoc) {
    const badge = getFileBadgeInfo(doc.ext);
    el.fileIcon.className = `file-icon ${badge.cls}`;
    el.fileIcon.textContent = badge.label;
    el.fileTitle.textContent = doc.title || doc.fileName;
    el.moreFileIcon.className = `file-icon ${badge.cls}`;
    el.moreFileIcon.textContent = badge.label;
    el.moreFileName.textContent = doc.fileName;
  } else {
    el.fileIcon.className = "file-icon";
    el.fileIcon.textContent = "X";
    el.fileTitle.textContent = "Office Preview";
  }

  const caps = app.getHostCapabilities?.() || {};
  const canAsk = hasDoc && (Boolean(caps.message) || Boolean(caps.updateModelContext));
  el.btnAskChanges.style.display = canAsk ? "inline-flex" : "none";
  el.btnAskSend.style.display = caps.message ? "inline-flex" : "none";
  el.btnAskAttach.style.display = caps.updateModelContext ? "inline-flex" : "none";

  el.pageInfo.style.display = hasDoc && !isSheet && state.pdfDoc ? "inline-block" : "none";
  el.actDownloadPdf.style.display = hasDoc && !isSheet && state.pdfBytes ? "flex" : "none";

  el.formulaBar.classList.toggle("active", isSheet);
  el.sheetTabsBar.classList.toggle("active", isSheet);
  el.viewport.classList.toggle("sheet-mode", isSheet);

  if (isSheet) {
    el.zoomLabel.textContent = `${Math.round(state.sheetScale * 100)}%`;
  } else if (state.pdfDoc) {
    const pct = Math.round(state.scale * 100);
    el.zoomLabel.textContent = state.zoomMode === "fit" ? `Fit (${pct}%)` : `${pct}%`;
  } else {
    el.zoomLabel.textContent = "100%";
  }
}

function buildCellLookup(sheetData) {
  const cellMap = new Map();
  for (const [r, rowCells] of sheetData.rows || []) {
    for (const tuple of rowCells) {
      const [c, v, sIdx, f] = tuple;
      cellMap.set(`${r}:${c}`, { v: v ?? "", sIdx: sIdx || 0, f: f || null });
    }
  }
  return cellMap;
}

function getSelectedSummary(sheetData) {
  const sel = state.selection;
  const sheetName = sheetData.sheetName || `Sheet${state.activeSheetIndex + 1}`;
  const rangeStr = `${sheetName}!${formatRangeLabel(sel)}`;
  const lookup = buildCellLookup(sheetData);
  const lines = [];
  const maxShowRows = Math.min(sel.r2, sel.r1 + 9);
  const maxShowCols = Math.min(sel.c2, sel.c1 + 7);
  for (let r = sel.r1; r <= maxShowRows; r++) {
    const vals = [];
    for (let c = sel.c1; c <= maxShowCols; c++) {
      const cell = lookup.get(`${r}:${c}`);
      vals.push(cell ? cell.v : "");
    }
    lines.push(vals.join(" | "));
  }
  return { rangeStr, preview: lines.join("\n") };
}

function updateFormulaAndSelectionVisuals() {
  const sheetData = state.sheetCache.get(state.activeSheetIndex);
  if (!sheetData) return;

  const sel = state.selection;
  el.cellRefBox.textContent = formatRangeLabel(sel);

  const lookup = buildCellLookup(sheetData);
  const activeCell = lookup.get(`${sel.r1}:${sel.c1}`);
  if (activeCell) {
    el.formulaText.textContent = activeCell.f
      ? `${activeCell.f}   →   ${activeCell.v}`
      : activeCell.v;
  } else {
    el.formulaText.textContent = "";
  }

  for (const td of el.gridWrap.querySelectorAll("td.grid-cell")) {
    const r1 = Number(td.dataset.r1);
    const c1 = Number(td.dataset.c1);
    const r2 = Number(td.dataset.r2);
    const c2 = Number(td.dataset.c2);
    const isPrimary = sel.r1 >= r1 && sel.r1 <= r2 && sel.c1 >= c1 && sel.c1 <= c2;
    const inRange = !(r2 < sel.r1 || r1 > sel.r2 || c2 < sel.c1 || c1 > sel.c2);
    td.classList.toggle("cell-selected", isPrimary);
    td.classList.toggle("cell-in-range", inRange && !isPrimary);
  }

  for (const th of el.gridWrap.querySelectorAll("th.col-hdr")) {
    const c = Number(th.dataset.col);
    th.classList.toggle("hdr-active", c >= sel.c1 && c <= sel.c2);
  }
  for (const th of el.gridWrap.querySelectorAll("th.row-hdr")) {
    const r = Number(th.dataset.row);
    th.classList.toggle("hdr-active", r >= sel.r1 && r <= sel.r2);
  }
}

function renderSpreadsheetSheet(sheetData) {
  clearStatus();
  el.pages.classList.remove("active");
  el.pages.innerHTML = "";
  el.gridWrap.classList.add("active");

  const zoom = state.sheetScale;
  const colLimit = Math.max(sheetData.colLimit || 1, 1);
  const rowLimit = Math.max(sheetData.rowLimit || 1, 1);
  const frozenRows = sheetData.frozenRows || 0;
  const frozenCols = sheetData.frozenCols || 0;
  const styles = sheetData.styles || [{}];
  const lookup = buildCellLookup(sheetData);

  const mergeTop = new Map();
  const mergeSkip = new Set();
  for (const m of sheetData.merges || []) {
    mergeTop.set(`${m.r1}:${m.c1}`, { rs: m.r2 - m.r1 + 1, cs: m.c2 - m.c1 + 1 });
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        if (r !== m.r1 || c !== m.c1) mergeSkip.add(`${r}:${c}`);
      }
    }
  }

  // Column widths in px
  const colPx = [];
  for (let c = 1; c <= colLimit; c++) {
    const w = sheetData.colWidths?.[c - 1] || 12;
    const px = Math.round(Math.max(52, Math.min(480, w * 9.0 + 18)) * zoom);
    colPx.push(px);
  }

  // Compute sticky left offsets for frozen columns
  const colLeftPx = [0];
  let accLeft = 42;
  for (let c = 1; c <= colLimit; c++) {
    colLeftPx[c] = accLeft;
    accLeft += colPx[c - 1];
  }

  // Estimate initial min row heights
  const rowPx = {};
  for (let r = 1; r <= rowLimit; r++) {
    const hPt = sheetData.rowHeights?.[r] || 19;
    rowPx[r] = Math.round(Math.max(24, hPt * 1.33) * zoom);
  }

  let colgroup = '<col style="width:42px;">';
  for (let c = 0; c < colLimit; c++) {
    colgroup += `<col style="width:${colPx[c]}px;">`;
  }

  let thead = '<tr><th class="corner-hdr"></th>';
  for (let c = 1; c <= colLimit; c++) {
    const cls = ["col-hdr"];
    if (c <= frozenCols) cls.push("frozen-both-cell");
    if (c === frozenCols) cls.push("freeze-right");
    const extraStyle = c <= frozenCols ? `style="left:${colLeftPx[c]}px; z-index:22;"` : "";
    thead += `<th class="${cls.join(" ")}" data-col="${c}" ${extraStyle}>${colLetter(c)}</th>`;
  }
  thead += "</tr>";

  const bodyParts = [];
  for (let r = 1; r <= rowLimit; r++) {
    const hPx = rowPx[r];
    const rowHdrCls = ["row-hdr"];
    if (r <= frozenRows) rowHdrCls.push("frozen-row-hdr");
    if (r === frozenRows) rowHdrCls.push("freeze-bottom");
    let tr = `<tr data-row-idx="${r}" style="min-height:${hPx}px;"><th class="${rowHdrCls.join(" ")}" data-row="${r}">${r}</th>`;
    for (let c = 1; c <= colLimit; c++) {
      const key = `${r}:${c}`;
      if (mergeSkip.has(key)) continue;

      const merge = mergeTop.get(key);
      const rs = merge ? merge.rs : 1;
      const cs = merge ? merge.cs : 1;
      const r2 = r + rs - 1;
      const c2 = c + cs - 1;

      const cell = lookup.get(key);
      const st = styles[cell?.sIdx || 0] || {};

      const css = [];
      css.push(`min-height:${hPx}px`);
      if (st.bg) css.push(`background-color:${st.bg}`);
      if (st.fg) css.push(`color:${st.fg}`);
      if (st.bold) css.push("font-weight:700");
      if (st.italic) css.push("font-style:italic");
      if (st.sz) css.push(`font-size:${Math.round(st.sz * 1.28 * zoom * 10) / 10}px`);
      else css.push(`font-size:${Math.round(13 * zoom * 10) / 10}px`);

      if (st.ha) css.push(`text-align:${st.ha}`);
      if (st.va) {
        const vaMap = { middle: "middle", center: "middle", top: "top", bottom: "bottom" };
        css.push(`vertical-align:${vaMap[st.va] || "top"}`);
      }

      const cls = ["grid-cell"];
      const isFrozenR = r <= frozenRows && rs === 1;
      const isFrozenC = c <= frozenCols && cs === 1;
      if (isFrozenR && isFrozenC) {
        cls.push("frozen-both-cell");
        css.push(`left:${colLeftPx[c]}px`);
      } else if (isFrozenR) {
        cls.push("frozen-row-cell");
      } else if (isFrozenC) {
        cls.push("frozen-col-cell");
        css.push(`left:${colLeftPx[c]}px`);
      }
      if (frozenRows > 0 && r2 === frozenRows) cls.push("freeze-bottom");
      if (frozenCols > 0 && c2 === frozenCols) cls.push("freeze-right");

      const spans = `${rs > 1 ? ` rowspan="${rs}"` : ""}${cs > 1 ? ` colspan="${cs}"` : ""}`;
      const text = cell ? escapeHtml(cell.v) : "";
      tr += `<td class="${cls.join(" ")}" data-r1="${r}" data-c1="${c}" data-r2="${r2}" data-c2="${c2}"${spans} style="${css.join(";")}">${text}</td>`;
    }
    tr += "</tr>";
    bodyParts.push(tr);
  }

  el.gridWrap.innerHTML = `<table class="sheet-grid"><colgroup>${colgroup}</colgroup><thead>${thead}</thead><tbody>${bodyParts.join("")}</tbody></table>`;

  // Measure actual rendered frozen row heights so sticky offsets never overlap
  if (frozenRows > 0) {
    const tableEl = el.gridWrap.querySelector("table.sheet-grid");
    const hdrTr = tableEl?.querySelector("thead tr");
    let topOffset = hdrTr ? hdrTr.getBoundingClientRect().height : 24;
    for (let r = 1; r <= frozenRows; r++) {
      const trEl = tableEl?.querySelector(`tbody tr[data-row-idx="${r}"]`);
      if (!trEl) continue;
      const rowHdr = trEl.querySelector("th.row-hdr");
      if (rowHdr) {
        rowHdr.style.top = `${topOffset}px`;
        rowHdr.style.zIndex = "20";
      }
      for (const stickyCell of trEl.querySelectorAll("td.frozen-row-cell, td.frozen-both-cell")) {
        stickyCell.style.top = `${topOffset}px`;
      }
      topOffset += trEl.getBoundingClientRect().height;
    }
  }

  const truncNote = sheetData.truncated ? ` (showing ${rowLimit}×${colLimit})` : "";
  el.sheetMeta.textContent = `${sheetData.totalRows} rows × ${sheetData.totalCols} cols${truncNote}`;
  updateFormulaAndSelectionVisuals();
}

function renderSheetTabs() {
  const names = state.doc?.sheetNames || [];
  el.sheetTabsScroll.innerHTML = "";
  names.forEach((name, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "sheet-tab" + (idx === state.activeSheetIndex ? " active" : "");
    btn.textContent = name;
    btn.addEventListener("click", () => switchSheet(idx));
    el.sheetTabsScroll.appendChild(btn);
  });
}

async function switchSheet(index) {
  if (!state.doc || state.doc.kind !== "spreadsheet") return;
  state.activeSheetIndex = index;
  state.selection = { r1: 1, c1: 1, r2: 1, c2: 1 };
  renderSheetTabs();

  const cached = state.sheetCache.get(index);
  if (cached) {
    renderSpreadsheetSheet(cached);
    return;
  }

  setStatus("Loading worksheet...", state.doc.sheetNames?.[index] || "");
  try {
    const res = await app.callServerTool({
      name: "get_spreadsheet_sheet",
      arguments: { filePath: state.doc.sourcePath, sheetIndex: index },
    });
    const sc = res?.structuredContent;
    if (!sc || !sc.ok) {
      throw new Error(sc?.error || "Failed to load sheet.");
    }
    state.sheetCache.set(index, sc);
    if (state.activeSheetIndex === index) {
      renderSpreadsheetSheet(sc);
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setStatus("Failed to load worksheet", msg);
  }
}

async function renderAllPdfPages() {
  if (!state.pdfDoc) return;
  const token = ++state.renderToken;
  if (state.activeRenderTask) {
    try {
      state.activeRenderTask.cancel();
    } catch {}
    state.activeRenderTask = null;
  }

  clearStatus();
  el.gridWrap.classList.remove("active");
  el.gridWrap.innerHTML = "";
  el.pages.classList.add("active");

  if (state.observer) {
    state.observer.disconnect();
    state.observer = null;
  }

  const numPages = state.pdfDoc.numPages;
  el.pageInfo.textContent = `1 / ${numPages}`;

  const firstPage = await state.pdfDoc.getPage(1);
  if (token !== state.renderToken) return;

  const baseVp = firstPage.getViewport({ scale: 1 });
  const vpWidth = el.viewport.clientWidth;
  state.lastFitWidth = vpWidth;
  const availWidth = Math.max(240, vpWidth - 32);
  let effectiveScale = state.scale;
  if (state.zoomMode === "fit") {
    effectiveScale = availWidth / baseVp.width;
    state.scale = effectiveScale;
  }
  updateToolbar();

  const dpr = Math.min(window.devicePixelRatio || 1, 2.5);
  const existingWraps = Array.from(el.pages.querySelectorAll(".page-wrap"));
  let wrappers;
  if (existingWraps.length === numPages) {
    wrappers = existingWraps;
  } else {
    el.pages.innerHTML = "";
    wrappers = [];
    for (let p = 1; p <= numPages; p++) {
      const wrap = document.createElement("div");
      wrap.className = "page-wrap";
      wrap.dataset.page = String(p);
      el.pages.appendChild(wrap);
      wrappers.push(wrap);
    }
  }

  state.observer = new IntersectionObserver(
    (entries) => {
      let best = null;
      for (const entry of entries) {
        if (entry.isIntersecting && (!best || entry.intersectionRatio > best.intersectionRatio)) {
          best = entry;
        }
      }
      if (best) el.pageInfo.textContent = `${best.target.dataset.page} / ${numPages}`;
    },
    { root: el.viewport, threshold: [0.2, 0.5, 0.8] }
  );
  for (const w of wrappers) state.observer.observe(w);

  for (let p = 1; p <= numPages; p++) {
    if (token !== state.renderToken) return;
    const page = p === 1 ? firstPage : await state.pdfDoc.getPage(p);
    if (token !== state.renderToken) return;

    const vp = page.getViewport({ scale: effectiveScale });
    const canvas = document.createElement("canvas");
    canvas.className = "page-canvas";
    canvas.width = Math.floor(vp.width * dpr);
    canvas.height = Math.floor(vp.height * dpr);
    canvas.style.width = `${Math.floor(vp.width)}px`;
    canvas.style.height = `${Math.floor(vp.height)}px`;

    const ctx = canvas.getContext("2d", { alpha: false });
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    const task = page.render({ canvasContext: ctx, viewport: vp });
    state.activeRenderTask = task;
    try {
      await task.promise;
    } catch (err) {
      if (err?.name === "RenderingCancelledException" || token !== state.renderToken) return;
      throw err;
    } finally {
      if (state.activeRenderTask === task) state.activeRenderTask = null;
    }
    if (token !== state.renderToken) return;

    const wrap = wrappers[p - 1];
    wrap.replaceChildren(canvas);
  }
}

async function loadDocumentPayload(payload) {
  if (!payload) return;
  if (payload.ok === false) {
    setStatus("Preview failed", payload.error || "Unknown error");
    updateToolbar();
    return;
  }
  state.recent = payload.recent || state.recent || [];
  if (payload.conversationId) state.conversationId = payload.conversationId;
  state.doc = payload.doc || null;
  state.pdfDoc = null;
  state.pdfBytes = null;
  state.sheetCache.clear();
  state.activeSheetIndex = state.doc?.defaultSheetIndex || 0;
  state.selection = { r1: 1, c1: 1, r2: 1, c2: 1 };
  updateToolbar();

  if (!state.doc) {
    setStatus("Office Preview is ready", "Click the filename dropdown above to open a local file.");
    return;
  }

  if (state.doc.kind === "spreadsheet") {
    renderSheetTabs();
    await switchSheet(state.activeSheetIndex);
    updateToolbar();
    return;
  }

  try {
    setStatus("Loading document...", state.doc.fileName);
    const bytes = await fetchStreamedBytes("get_pdf_chunk", "pdfPath", state.doc.pdfPath);
    state.pdfBytes = bytes;
    const loadingTask = pdfjsLib.getDocument({
      data: bytes.slice(),
      isEvalSupported: false,
      useSystemFonts: true,
    });
    state.pdfDoc = await loadingTask.promise;
    state.zoomMode = "fit";
    updateToolbar();
    await renderAllPdfPages();
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setStatus("PDF rendering failed", msg);
  }
}

async function openFileByPath(filePath) {
  closeAllPopovers();
  const name = String(filePath).split(/[\\/]/).pop();
  setStatus("Opening document...", name);
  try {
    const res = await app.callServerTool({
      name: "select_recent_doc",
      arguments: {
        filePath,
        conversationId: state.conversationId || undefined,
      },
    });
    await loadDocumentPayload(res?.structuredContent);
  } catch (e) {
    setStatus("Failed to open document", String(e));
  }
}

function renderFileList() {
  const filter = el.fileFilterInput.value.trim().toLowerCase();
  const parts = [];

  const recentMatches = (state.recent || []).filter(
    (d) => !filter || d.fileName.toLowerCase().includes(filter) || d.sourcePath.toLowerCase().includes(filter)
  );
  if (recentMatches.length > 0) {
    parts.push('<div class="popover-section-label">Recent in this conversation</div>');
    for (const item of recentMatches) {
      const active = state.doc && item.sourcePath === state.doc.sourcePath ? " active" : "";
      const b = getFileBadgeInfo(item.ext);
      parts.push(
        `<button class="menu-item${active}" type="button" data-open-path="${escapeHtml(item.sourcePath)}">` +
        `<span class="file-icon ${b.cls}">${b.label}</span>` +
        `<span class="menu-item-text">${escapeHtml(item.title || item.fileName)}</span>` +
        `<span class="menu-item-meta">${escapeHtml(item.ext)}</span></button>`
      );
    }
  }

  const wsMatches = (state.workspaceDocs || []).filter(
    (d) => !filter || d.fileName.toLowerCase().includes(filter) || d.relPath.toLowerCase().includes(filter)
  );
  if (wsMatches.length > 0) {
    parts.push(`<div class="popover-section-label">Folder: ${escapeHtml(state.workspaceRoot || "")}</div>`);
    for (const item of wsMatches) {
      const active = state.doc && item.sourcePath === state.doc.sourcePath ? " active" : "";
      const b = getFileBadgeInfo(item.ext);
      parts.push(
        `<button class="menu-item${active}" type="button" data-open-path="${escapeHtml(item.sourcePath)}" title="${escapeHtml(item.sourcePath)}">` +
        `<span class="file-icon ${b.cls}">${b.label}</span>` +
        `<span class="menu-item-text">${escapeHtml(item.relPath || item.fileName)}</span>` +
        `<span class="menu-item-meta">${escapeHtml(item.ext)}</span></button>`
      );
    }
  }

  if (parts.length === 0) {
    parts.push('<div class="popover-section-label">No matching files. Paste an absolute file path above and press Enter.</div>');
  }
  el.fileListContainer.innerHTML = parts.join("");
}

async function refreshWorkspaceDocs() {
  let dirPath;
  if (state.doc?.sourcePath) {
    const idx = Math.max(state.doc.sourcePath.lastIndexOf("\\"), state.doc.sourcePath.lastIndexOf("/"));
    if (idx > 0) dirPath = state.doc.sourcePath.slice(0, idx);
  }
  try {
    const res = await app.callServerTool({
      name: "list_workspace_docs",
      arguments: { dirPath },
    });
    const sc = res?.structuredContent;
    if (sc?.ok) {
      state.workspaceRoot = sc.root;
      state.workspaceDocs = sc.docs || [];
      renderFileList();
    }
  } catch {
    // non-fatal
  }
}

function renderZoomMenu() {
  const isSheet = state.doc?.kind === "spreadsheet";
  const presets = [0.75, 0.9, 1.0, 1.25, 1.5];
  let html = "";
  if (!isSheet) {
    const activeFit = state.zoomMode === "fit" ? " active" : "";
    html += `<button class="menu-item${activeFit}" type="button" data-zoom="fit">Fit width</button>`;
  }
  for (const s of presets) {
    const cur = isSheet ? state.sheetScale : state.scale;
    const active = (isSheet || state.zoomMode === "manual") && Math.abs(cur - s) < 0.02 ? " active" : "";
    html += `<button class="menu-item${active}" type="button" data-zoom="${s}">${Math.round(s * 100)}%</button>`;
  }
  el.zoomPopover.innerHTML = html;
}

// Grid pointer selection
el.gridWrap.addEventListener("mousedown", (e) => {
  const td = e.target.closest("td.grid-cell");
  if (!td) return;
  const r1 = Number(td.dataset.r1);
  const c1 = Number(td.dataset.c1);
  const r2 = Number(td.dataset.r2);
  const c2 = Number(td.dataset.c2);
  if (e.shiftKey && state.anchor) {
    state.selection = {
      r1: Math.min(state.anchor.r1, r1),
      c1: Math.min(state.anchor.c1, c1),
      r2: Math.max(state.anchor.r2, r2),
      c2: Math.max(state.anchor.c2, c2),
    };
  } else {
    state.anchor = { r1, c1, r2, c2 };
    state.selection = { r1, c1, r2, c2 };
    state.isDragging = true;
  }
  updateFormulaAndSelectionVisuals();
});

el.gridWrap.addEventListener("mouseover", (e) => {
  if (!state.isDragging || !state.anchor) return;
  const td = e.target.closest("td.grid-cell");
  if (!td) return;
  const r1 = Number(td.dataset.r1);
  const c1 = Number(td.dataset.c1);
  const r2 = Number(td.dataset.r2);
  const c2 = Number(td.dataset.c2);
  state.selection = {
    r1: Math.min(state.anchor.r1, r1),
    c1: Math.min(state.anchor.c1, c1),
    r2: Math.max(state.anchor.r2, r2),
    c2: Math.max(state.anchor.c2, c2),
  };
  updateFormulaAndSelectionVisuals();
});

window.addEventListener("mouseup", () => {
  state.isDragging = false;
});

// Popover triggers
el.btnFileSwitch.addEventListener("click", (e) => {
  e.stopPropagation();
  const open = !el.filePopover.classList.contains("open");
  closeAllPopovers(open ? el.filePopover : null);
  el.filePopover.classList.toggle("open", open);
  if (open) {
    el.fileFilterInput.value = "";
    renderFileList();
    refreshWorkspaceDocs();
    el.fileFilterInput.focus();
  }
});

el.fileFilterInput.addEventListener("input", renderFileList);
el.fileFilterInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    const val = el.fileFilterInput.value.trim().replace(/^["']|["']$/g, "");
    if (val && (val.includes(":\\") || val.startsWith("/"))) {
      openFileByPath(val);
    }
  }
});

el.fileListContainer.addEventListener("click", (e) => {
  const btn = e.target.closest("[data-open-path]");
  if (!btn) return;
  openFileByPath(btn.dataset.openPath);
});

el.btnZoom.addEventListener("click", (e) => {
  e.stopPropagation();
  const open = !el.zoomPopover.classList.contains("open");
  closeAllPopovers(open ? el.zoomPopover : null);
  if (open) renderZoomMenu();
  el.zoomPopover.classList.toggle("open", open);
});

el.zoomPopover.addEventListener("click", (e) => {
  const btn = e.target.closest("[data-zoom]");
  if (!btn) return;
  const val = btn.dataset.zoom;
  closeAllPopovers();
  if (state.doc?.kind === "spreadsheet") {
    state.sheetScale = Number(val) || 1.0;
    const sheetData = state.sheetCache.get(state.activeSheetIndex);
    if (sheetData) renderSpreadsheetSheet(sheetData);
    updateToolbar();
  } else {
    if (val === "fit") {
      state.zoomMode = "fit";
    } else {
      state.zoomMode = "manual";
      state.scale = Number(val) || 1.0;
    }
    renderAllPdfPages();
  }
});

el.btnMore.addEventListener("click", (e) => {
  e.stopPropagation();
  const open = !el.morePopover.classList.contains("open");
  closeAllPopovers(open ? el.morePopover : null);
  el.morePopover.classList.toggle("open", open);
});

el.btnAskChanges.addEventListener("click", (e) => {
  e.stopPropagation();
  const open = !el.askPopover.classList.contains("open");
  closeAllPopovers(open ? el.askPopover : null);
  el.askPopover.classList.toggle("open", open);
  if (open) {
    if (state.doc?.kind === "spreadsheet") {
      const sd = state.sheetCache.get(state.activeSheetIndex);
      if (sd) {
        const { rangeStr } = getSelectedSummary(sd);
        el.askSelectionBadge.textContent = `${state.doc.fileName} · ${rangeStr}`;
      }
    } else if (state.doc) {
      el.askSelectionBadge.textContent = state.doc.fileName;
    }
    el.askInput.focus();
  }
});

el.btnAskCancel.addEventListener("click", () => closeAllPopovers());

async function buildAskPayloadText(userPrompt) {
  const doc = state.doc;
  if (!doc) return userPrompt;
  if (doc.kind === "spreadsheet") {
    const sd = state.sheetCache.get(state.activeSheetIndex);
    if (sd) {
      const { rangeStr, preview } = getSelectedSummary(sd);
      return `关于 ${doc.sourcePath}（${rangeStr}）：\n当前内容：\n${preview}\n\n修改要求：${userPrompt}`;
    }
  }
  return `关于 ${doc.sourcePath}：\n修改要求：${userPrompt}`;
}

el.btnAskSend.addEventListener("click", async () => {
  const prompt = el.askInput.value.trim();
  if (!prompt) {
    showToast("Please enter what to change");
    return;
  }
  const text = await buildAskPayloadText(prompt);
  try {
    await app.sendMessage({ role: "user", content: [{ type: "text", text }] });
    el.askInput.value = "";
    closeAllPopovers();
    showToast("Sent change request");
  } catch (err) {
    showToast("Failed to send message");
  }
});

el.btnAskAttach.addEventListener("click", async () => {
  const prompt = el.askInput.value.trim() || "请根据此选区调整表格";
  const text = await buildAskPayloadText(prompt);
  try {
    const label = el.askSelectionBadge.textContent || "Document selection";
    await app.updateModelContext({
      content: [
        {
          type: "text",
          text,
          _meta: { "com.google.antigravity/ui": { label } },
        },
      ],
    });
    closeAllPopovers();
    showToast("Attached selection to chat");
  } catch {
    showToast("Failed to attach context");
  }
});

async function downloadSourceFile() {
  if (!state.doc) return;
  try {
    showToast(`Preparing ${state.doc.fileName}...`);
    const bytes = await fetchStreamedBytes("get_file_chunk", "filePath", state.doc.sourcePath);
    triggerBrowserDownload(bytes, state.doc.fileName);
  } catch {
    showToast("Download failed");
  }
}

el.btnDownload.addEventListener("click", () => {
  if (!state.doc) return;
  if (state.doc.kind === "pdf" && state.pdfBytes) {
    triggerBrowserDownload(state.pdfBytes, state.doc.pdfFileName || "document.pdf", "application/pdf");
    showToast(`Downloading ${state.doc.pdfFileName || "document.pdf"}`);
  } else {
    downloadSourceFile();
  }
});

el.actSaveSource.addEventListener("click", () => {
  closeAllPopovers();
  downloadSourceFile();
});

el.actDownloadPdf.addEventListener("click", () => {
  closeAllPopovers();
  if (!state.pdfBytes || !state.doc) return;
  triggerBrowserDownload(state.pdfBytes, state.doc.pdfFileName || "document.pdf", "application/pdf");
  showToast(`Downloading ${state.doc.pdfFileName || "document.pdf"}`);
});

el.actDefaultApp.addEventListener("click", async () => {
  closeAllPopovers();
  if (!state.doc) return;
  try {
    await app.callServerTool({
      name: "open_native",
      arguments: { filePath: state.doc.sourcePath, mode: "open" },
    });
    showToast(`Opened ${state.doc.fileName}`);
  } catch {
    showToast("Failed to open file");
  }
});

el.actRevealFolder.addEventListener("click", async () => {
  closeAllPopovers();
  if (!state.doc) return;
  try {
    await app.callServerTool({
      name: "open_native",
      arguments: { filePath: state.doc.sourcePath, mode: "reveal" },
    });
    showToast("Revealed in folder");
  } catch {
    showToast("Failed to reveal file");
  }
});

document.addEventListener("click", (e) => {
  if (!e.target.closest(".popover") && !e.target.closest(".toolbar")) {
    closeAllPopovers();
  }
});

let resizeTimer = null;
const ro = new ResizeObserver(() => {
  if (state.doc?.kind === "pdf" && state.zoomMode === "fit" && state.pdfDoc) {
    const nextWidth = el.viewport.clientWidth;
    if (Math.abs(nextWidth - state.lastFitWidth) < 24) return;
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (state.doc?.kind === "pdf" && state.zoomMode === "fit" && state.pdfDoc) {
        renderAllPdfPages();
      }
    }, 200);
  }
});
ro.observe(document.body);

app.ontoolinput = ({ arguments: args }) => {
  const name = args?.filePath ? String(args.filePath).split(/[\\/]/).pop() : "";
  setStatus("Preparing document preview...", name);
};

app.ontoolresult = (result) => {
  loadDocumentPayload(result?.structuredContent);
};

app.onhostcontextchanged = (ctx) => {
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};

await app.connect();
const ctx = app.getHostContext();
if (ctx?.theme) applyDocumentTheme(ctx.theme);
if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
updateToolbar();

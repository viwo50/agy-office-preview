import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  registerAppTool,
  registerAppResource,
  RESOURCE_MIME_TYPE,
} from "@modelcontextprotocol/ext-apps/server";
import { z } from "zod";
import ExcelJS from "exceljs";
import XLSX from "xlsx";
import fs from "node:fs";
import fsp from "node:fs/promises";
import path from "node:path";
import os from "node:os";
import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { fileURLToPath, pathToFileURL } from "node:url";

const execFileAsync = promisify(execFile);
const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, "..");
const VIEWER_HTML_PATH = path.join(PLUGIN_ROOT, "dist", "viewer.html");
const APP_URI = "ui://office-preview/viewer.html";

const SPREADSHEET_EXTS = new Set([".xlsx", ".xlsm", ".xls", ".csv", ".tsv"]);
const PDF_CONVERTIBLE_EXTS = new Set([".pdf", ".docx", ".doc", ".pptx", ".ppt"]);
const SUPPORTED_EXTS = new Set([...SPREADSHEET_EXTS, ...PDF_CONVERTIBLE_EXTS]);

const THEME_COLORS = [
  "FFFFFF", // 0: lt1
  "000000", // 1: dk1
  "E7E6E6", // 2: lt2
  "44546A", // 3: dk2
  "4472C4", // 4: accent1
  "ED7D31", // 5: accent2
  "A5A5A5", // 6: accent3
  "FFC000", // 7: accent4
  "5B9BD5", // 8: accent5
  "70AD47", // 9: accent6
];

function parseDataDir() {
  const arg = process.argv.find((a) => a.startsWith("--data-dir="));
  if (arg) return arg.slice("--data-dir=".length);
  return path.join(os.homedir(), ".gemini", "antigravity", "plugin_data", "office-preview");
}

const DATA_DIR = parseDataDir();
const CACHE_DIR = path.join(DATA_DIR, "pdf-cache");
const RECENT_FILE = path.join(DATA_DIR, "recent-by-conv.json");
const MAX_CACHED_PDFS = 30;
const MAX_WORKBOOK_CACHE = 8;

const workbookCache = new Map();

function cacheGetWorkbook(key) {
  if (!workbookCache.has(key)) return null;
  const val = workbookCache.get(key);
  workbookCache.delete(key);
  workbookCache.set(key, val);
  return val;
}

function cacheSetWorkbook(key, val) {
  if (workbookCache.has(key)) workbookCache.delete(key);
  workbookCache.set(key, val);
  while (workbookCache.size > MAX_WORKBOOK_CACHE) {
    const oldest = workbookCache.keys().next().value;
    workbookCache.delete(oldest);
  }
}

async function prunePdfCache(maxFiles = MAX_CACHED_PDFS) {
  try {
    const names = await fsp.readdir(CACHE_DIR);
    const pdfs = names.filter((n) => n.toLowerCase().endsWith(".pdf"));
    if (pdfs.length <= maxFiles) return;
    const entries = await Promise.all(
      pdfs.map(async (name) => {
        const full = path.join(CACHE_DIR, name);
        const st = await fsp.stat(full).catch(() => null);
        return st ? { full, mtimeMs: st.mtimeMs } : null;
      })
    );
    const valid = entries.filter(Boolean).sort((a, b) => b.mtimeMs - a.mtimeMs);
    for (const stale of valid.slice(maxFiles)) {
      await fsp.unlink(stale.full).catch(() => {});
    }
  } catch {
    // Non-fatal cache cleanup error
  }
}

function findSoffice() {
  const candidates = [];
  if (process.env.SOFFICE_PATH) {
    candidates.push(process.env.SOFFICE_PATH);
  }
  if (process.platform === "win32") {
    const pf = process.env.PROGRAMFILES || "C:\\Program Files";
    const pf86 = process.env["PROGRAMFILES(X86)"] || "C:\\Program Files (x86)";
    const localApp = process.env.LOCALAPPDATA;
    candidates.push(
      path.join(pf, "LibreOffice", "program", "soffice.exe"),
      path.join(pf86, "LibreOffice", "program", "soffice.exe")
    );
    if (localApp) {
      candidates.push(path.join(localApp, "Programs", "LibreOffice", "program", "soffice.exe"));
    }
  } else {
    candidates.push(
      "/opt/homebrew/bin/soffice",
      "/Applications/LibreOffice.app/Contents/MacOS/soffice",
      "/usr/local/bin/soffice",
      "/usr/bin/soffice"
    );
  }

  for (const c of candidates) {
    if (c && fs.existsSync(c)) return c;
  }

  const binName = process.platform === "win32" ? "soffice.exe" : "soffice";
  for (const dir of (process.env.PATH || "").split(path.delimiter)) {
    if (!dir) continue;
    const candidate = path.join(dir, binName);
    if (fs.existsSync(candidate)) return candidate;
  }
  return null;
}

async function convertWithWindowsOffice(resolved, outPdf, ext) {
  const psScript = `
$ErrorActionPreference = "Stop"
$src = $env:OFFICE_PREVIEW_SRC
$dst = $env:OFFICE_PREVIEW_DST
$ext = $env:OFFICE_PREVIEW_EXT

if ($ext -eq ".doc" -or $ext -eq ".docx") {
  $app = $null; $doc = $null
  try {
    $app = New-Object -ComObject Word.Application
    $app.Visible = $false
    $app.DisplayAlerts = 0
    $doc = $app.Documents.Open($src, $false, $true)
    $doc.ExportAsFixedFormat($dst, 17)
  } finally {
    if ($doc) { try { $doc.Close(0) } catch {} ; try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {} }
    if ($app) { try { $app.Quit(0) } catch {} ; try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {} }
  }
} elseif ($ext -eq ".ppt" -or $ext -eq ".pptx") {
  $app = $null; $pres = $null
  try {
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $app.Presentations.Open($src, $true, $false, $false)
    $pres.SaveAs($dst, 32)
  } finally {
    if ($pres) { try { $pres.Close() } catch {} ; try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {} }
    if ($app) { try { $app.Quit() } catch {} ; try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch {} }
  }
} else {
  throw "Unsupported Office extension: $ext"
}
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
`;
  await execFileAsync(
    "powershell.exe",
    ["-NoProfile", "-NonInteractive", "-Command", psScript],
    {
      timeout: 120_000,
      maxBuffer: 10 * 1024 * 1024,
      env: {
        ...process.env,
        OFFICE_PREVIEW_SRC: resolved,
        OFFICE_PREVIEW_DST: outPdf,
        OFFICE_PREVIEW_EXT: ext,
      },
    }
  );
}

async function ensureDirs() {
  await fsp.mkdir(CACHE_DIR, { recursive: true });
}

async function loadRecentMap() {
  try {
    const raw = await fsp.readFile(RECENT_FILE, "utf8");
    const data = JSON.parse(raw);
    if (data && typeof data === "object" && !Array.isArray(data)) {
      return data;
    }
    return {};
  } catch {
    return {};
  }
}

async function loadRecent(conversationId) {
  const map = await loadRecentMap();
  const bucketKey = conversationId || map.__lastConv || "default";
  const list = Array.isArray(map[bucketKey]) ? map[bucketKey] : [];
  const existing = [];
  for (const item of list) {
    if (item && item.sourcePath && fs.existsSync(item.sourcePath)) {
      existing.push(item);
    }
  }
  return existing.slice(0, 20);
}

async function saveRecent(entry, conversationId) {
  await ensureDirs();
  const map = await loadRecentMap();
  const bucketKey = conversationId || "default";
  const prev = Array.isArray(map[bucketKey]) ? map[bucketKey] : [];
  const existing = prev.filter(
    (i) => i && i.sourcePath && i.sourcePath !== entry.sourcePath && fs.existsSync(i.sourcePath)
  );
  existing.unshift(entry);
  const trimmed = existing.slice(0, 20);
  map[bucketKey] = trimmed;
  map.__lastConv = bucketKey;
  await fsp.writeFile(RECENT_FILE, JSON.stringify(map, null, 2), "utf8");
  return trimmed;
}

function applyTint(hex, tint) {
  if (!tint || Math.abs(tint) < 0.001) return hex;
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  const adjust = (c) => {
    if (tint < 0) return Math.round(c * (1 + tint));
    return Math.round(c * (1 - tint) + 255 * tint);
  };
  const toHex = (n) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, "0").toUpperCase();
  return `${toHex(adjust(r))}${toHex(adjust(g))}${toHex(adjust(b))}`;
}

function resolveColor(colorObj) {
  if (!colorObj || typeof colorObj !== "object") return null;
  if (typeof colorObj.argb === "string" && colorObj.argb.length >= 6) {
    const clean = colorObj.argb.trim().toUpperCase();
    const hex6 = clean.length === 8 ? clean.slice(2) : clean.slice(0, 6);
    if (/^[0-9A-F]{6}$/.test(hex6)) return `#${hex6}`;
  }
  if (typeof colorObj.theme === "number" && colorObj.theme >= 0 && colorObj.theme < THEME_COLORS.length) {
    const base = THEME_COLORS[colorObj.theme];
    const tinted = applyTint(base, typeof colorObj.tint === "number" ? colorObj.tint : 0);
    return `#${tinted}`;
  }
  return null;
}

function parseCellRef(ref) {
  const m = /^([A-Za-z]+)(\d+)$/.exec(String(ref).trim());
  if (!m) return { r: 1, c: 1 };
  let col = 0;
  for (const ch of m[1].toUpperCase()) {
    col = col * 26 + (ch.charCodeAt(0) - 64);
  }
  return { r: parseInt(m[2], 10), c: col };
}

function parseRangeRef(rangeStr) {
  const parts = String(rangeStr).split(":");
  if (parts.length !== 2) return null;
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1]);
  return {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c),
  };
}

function formatDate(d) {
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, "0");
  const day = String(d.getUTCDate()).padStart(2, "0");
  const hh = d.getUTCHours();
  const mm = d.getUTCMinutes();
  const ss = d.getUTCSeconds();
  if (hh === 0 && mm === 0 && ss === 0) return `${y}-${m}-${day}`;
  return `${y}-${m}-${day} ${String(hh).padStart(2, "0")}:${String(mm).padStart(2, "0")}`;
}

function extractExcelJsCellValue(cell) {
  const v = cell.value;
  if (v === null || v === undefined) return { v: "", f: null };
  if (typeof v === "string" || typeof v === "number" || typeof v === "boolean") {
    return { v: String(v), f: null };
  }
  if (v instanceof Date) {
    return { v: formatDate(v), f: null };
  }
  if (typeof v === "object") {
    if (Array.isArray(v.richText)) {
      return { v: v.richText.map((part) => part?.text || "").join(""), f: null };
    }
    if ("formula" in v || "sharedFormula" in v) {
      const f = v.formula ? `=${v.formula}` : null;
      const res = v.result;
      let text = "";
      if (res instanceof Date) text = formatDate(res);
      else if (res !== null && res !== undefined && typeof res === "object" && "error" in res) text = String(res.error);
      else if (res !== null && res !== undefined) text = String(res);
      else text = f || "";
      return { v: text, f };
    }
    if ("text" in v) {
      return { v: String(v.text ?? ""), f: null };
    }
    if ("error" in v) {
      return { v: String(v.error), f: null };
    }
  }
  try {
    return { v: cell.text || String(v), f: null };
  } catch {
    return { v: "", f: null };
  }
}

function extractExcelJsStyle(cell) {
  const s = {};
  const fill = cell.fill;
  if (fill && fill.type === "pattern" && fill.pattern && fill.pattern !== "none") {
    const bg = resolveColor(fill.fgColor);
    if (bg) s.bg = bg;
  }
  const font = cell.font;
  if (font) {
    if (font.bold) s.bold = true;
    if (font.italic) s.italic = true;
    if (typeof font.size === "number") s.sz = font.size;
    const fg = resolveColor(font.color);
    if (fg) s.fg = fg;
  }
  const align = cell.alignment;
  if (align) {
    if (align.horizontal) s.ha = align.horizontal;
    if (align.vertical) s.va = align.vertical;
    if (align.wrapText) s.wrap = true;
  }
  const border = cell.border;
  if (border && (border.top || border.bottom || border.left || border.right)) {
    s.bd = true;
  }
  return s;
}

async function loadSpreadsheetWorkbook(resolved) {
  const stat = await fsp.stat(resolved);
  const key = `${resolved}|${stat.mtimeMs}|${stat.size}`;
  const cached = cacheGetWorkbook(key);
  if (cached) return { workbook: cached, stat };

  const ext = path.extname(resolved).toLowerCase();
  let parsed;

  if (ext === ".xlsx" || ext === ".xlsm") {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(resolved);
    parsed = { kind: "exceljs", wb, sheetNames: wb.worksheets.map((ws) => ws.name) };
  } else {
    const wb = XLSX.readFile(resolved, {
      cellStyles: true,
      cellDates: true,
      raw: false,
      codepage: 65001,
    });
    parsed = { kind: "sheetjs", wb, sheetNames: wb.SheetNames || [] };
  }

  cacheSetWorkbook(key, parsed);
  return { workbook: parsed, stat };
}

function buildSheetDataExcelJs(ws, sheetIndex, maxRows, maxCols) {
  const totalRows = Math.max(ws.rowCount || 0, ws.actualRowCount || 0);
  const totalCols = Math.max(ws.columnCount || 0, ws.actualColumnCount || 0);
  const rowLimit = Math.min(Math.max(totalRows, 1), maxRows);
  const colLimit = Math.min(Math.max(totalCols, 1), maxCols);

  const mergesRaw = Array.isArray(ws.model?.merges) ? ws.model.merges : [];
  const merges = [];
  const mergeSlaveSet = new Set();
  for (const mStr of mergesRaw) {
    const m = parseRangeRef(mStr);
    if (!m) continue;
    if (m.r1 > rowLimit || m.c1 > colLimit) continue;
    const clamped = {
      r1: m.r1,
      c1: m.c1,
      r2: Math.min(m.r2, rowLimit),
      c2: Math.min(m.c2, colLimit),
    };
    merges.push(clamped);
    for (let r = clamped.r1; r <= clamped.r2; r++) {
      for (let c = clamped.c1; c <= clamped.c2; c++) {
        if (r !== clamped.r1 || c !== clamped.c1) {
          mergeSlaveSet.add(`${r}:${c}`);
        }
      }
    }
  }

  let frozenRows = 0;
  let frozenCols = 0;
  const view0 = Array.isArray(ws.views) ? ws.views[0] : null;
  if (view0 && view0.state === "frozen") {
    frozenRows = Math.min(view0.ySplit || 0, rowLimit);
    frozenCols = Math.min(view0.xSplit || 0, colLimit);
  }

  const colWidths = [];
  for (let c = 1; c <= colLimit; c++) {
    const colObj = ws.getColumn(c);
    const w = typeof colObj?.width === "number" && colObj.width > 0 ? colObj.width : 12;
    colWidths.push(Math.round(w * 10) / 10);
  }

  const rowHeights = {};
  const styles = [{}];
  const styleMap = new Map([["{}", 0]]);
  const rows = [];

  for (let r = 1; r <= rowLimit; r++) {
    const rowObj = ws.getRow(r);
    if (typeof rowObj?.height === "number" && rowObj.height > 0) {
      rowHeights[r] = Math.round(rowObj.height * 10) / 10;
    }
    const rowCells = [];
    for (let c = 1; c <= colLimit; c++) {
      if (mergeSlaveSet.has(`${r}:${c}`)) continue;
      const cell = rowObj.getCell(c);
      const { v, f } = extractExcelJsCellValue(cell);
      const st = extractExcelJsStyle(cell);
      const stKey = JSON.stringify(st);
      let sIdx = styleMap.get(stKey);
      if (sIdx === undefined) {
        sIdx = styles.length;
        styles.push(st);
        styleMap.set(stKey, sIdx);
      }
      if (v !== "" || f !== null || sIdx !== 0) {
        rowCells.push(f ? [c, v, sIdx, f] : [c, v, sIdx]);
      }
    }
    if (rowCells.length > 0 || rowHeights[r] !== undefined) {
      rows.push([r, rowCells]);
    }
  }

  return {
    sheetIndex,
    sheetName: ws.name,
    totalRows,
    totalCols,
    rowLimit,
    colLimit,
    truncated: totalRows > rowLimit || totalCols > colLimit,
    frozenRows,
    frozenCols,
    colWidths,
    rowHeights,
    merges,
    styles,
    rows,
  };
}

function buildSheetDataSheetJs(wb, sheetIndex, maxRows, maxCols) {
  const sheetName = wb.SheetNames[sheetIndex];
  const ws = wb.Sheets[sheetName];
  const ref = ws?.["!ref"];
  if (!ref) {
    return {
      sheetIndex,
      sheetName,
      totalRows: 0,
      totalCols: 0,
      rowLimit: 0,
      colLimit: 0,
      truncated: false,
      frozenRows: 0,
      frozenCols: 0,
      colWidths: [],
      rowHeights: {},
      merges: [],
      styles: [{}],
      rows: [],
    };
  }
  const range = XLSX.utils.decode_range(ref);
  const totalRows = range.e.r + 1;
  const totalCols = range.e.c + 1;
  const rowLimit = Math.min(Math.max(totalRows, 1), maxRows);
  const colLimit = Math.min(Math.max(totalCols, 1), maxCols);

  const merges = [];
  const mergeSlaveSet = new Set();
  for (const m of ws["!merges"] || []) {
    const r1 = m.s.r + 1;
    const c1 = m.s.c + 1;
    const r2 = Math.min(m.e.r + 1, rowLimit);
    const c2 = Math.min(m.e.c + 1, colLimit);
    if (r1 > rowLimit || c1 > colLimit) continue;
    merges.push({ r1, c1, r2, c2 });
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        if (r !== r1 || c !== c1) mergeSlaveSet.add(`${r}:${c}`);
      }
    }
  }

  const colsMeta = ws["!cols"] || [];
  const colWidths = [];
  for (let c = 1; c <= colLimit; c++) {
    const cm = colsMeta[c - 1];
    const w = cm?.wch ? cm.wch : 14;
    colWidths.push(Math.round(w * 10) / 10);
  }

  const rowsMeta = ws["!rows"] || [];
  const rowHeights = {};
  const styles = [{}];
  const styleMap = new Map([["{}", 0]]);
  const rows = [];

  for (let r = 1; r <= rowLimit; r++) {
    const rm = rowsMeta[r - 1];
    if (rm?.hpt) rowHeights[r] = rm.hpt;
    const rowCells = [];
    for (let c = 1; c <= colLimit; c++) {
      if (mergeSlaveSet.has(`${r}:${c}`)) continue;
      const addr = XLSX.utils.encode_cell({ r: r - 1, c: c - 1 });
      const cell = ws[addr];
      if (!cell) continue;
      let v = "";
      if (cell.w !== undefined && cell.w !== null) v = String(cell.w);
      else if (cell.v instanceof Date) v = formatDate(cell.v);
      else if (cell.v !== undefined && cell.v !== null) v = String(cell.v);
      const f = cell.f ? `=${cell.f}` : null;

      const st = {};
      if (cell.s?.fgColor?.rgb) {
        const hex = String(cell.s.fgColor.rgb).slice(-6).toUpperCase();
        if (/^[0-9A-F]{6}$/.test(hex)) st.bg = `#${hex}`;
      }
      if (cell.s?.font?.bold) st.bold = true;
      const stKey = JSON.stringify(st);
      let sIdx = styleMap.get(stKey);
      if (sIdx === undefined) {
        sIdx = styles.length;
        styles.push(st);
        styleMap.set(stKey, sIdx);
      }
      if (v !== "" || f !== null || sIdx !== 0) {
        rowCells.push(f ? [c, v, sIdx, f] : [c, v, sIdx]);
      }
    }
    if (rowCells.length > 0 || rowHeights[r] !== undefined) {
      rows.push([r, rowCells]);
    }
  }

  return {
    sheetIndex,
    sheetName,
    totalRows,
    totalCols,
    rowLimit,
    colLimit,
    truncated: totalRows > rowLimit || totalCols > colLimit,
    frozenRows: 0,
    frozenCols: 0,
    colWidths,
    rowHeights,
    merges,
    styles,
    rows,
  };
}

async function ensurePdf(sourcePath) {
  await ensureDirs();
  const resolved = path.resolve(sourcePath);
  const stat = await fsp.stat(resolved);
  const ext = path.extname(resolved).toLowerCase();

  if (ext === ".pdf") {
    return {
      sourcePath: resolved,
      pdfPath: resolved,
      ext,
      converted: false,
      reusedSiblingPdf: false,
      sourceSize: stat.size,
      pdfSize: stat.size,
      modifiedAt: stat.mtime.toISOString(),
    };
  }

  const baseNoExt = path.basename(resolved, ext);
  const siblingPdf = path.join(path.dirname(resolved), `${baseNoExt}.pdf`);
  if (fs.existsSync(siblingPdf)) {
    const sibStat = await fsp.stat(siblingPdf);
    if (sibStat.mtimeMs >= stat.mtimeMs - 1000) {
      return {
        sourcePath: resolved,
        pdfPath: siblingPdf,
        ext,
        converted: false,
        reusedSiblingPdf: true,
        sourceSize: stat.size,
        pdfSize: sibStat.size,
        modifiedAt: stat.mtime.toISOString(),
      };
    }
  }

  const key = crypto
    .createHash("sha256")
    .update(`${resolved}|${stat.mtimeMs}|${stat.size}`)
    .digest("hex")
    .slice(0, 16);
  const cachedPdf = path.join(CACHE_DIR, `${key}.pdf`);
  if (fs.existsSync(cachedPdf)) {
    const cStat = await fsp.stat(cachedPdf);
    await prunePdfCache();
    return {
      sourcePath: resolved,
      pdfPath: cachedPdf,
      ext,
      converted: false,
      reusedSiblingPdf: false,
      sourceSize: stat.size,
      pdfSize: cStat.size,
      modifiedAt: stat.mtime.toISOString(),
    };
  }

  const tmpOut = await fsp.mkdtemp(path.join(os.tmpdir(), "office-preview-out-"));
  const tmpProfile = await fsp.mkdtemp(path.join(os.tmpdir(), "office-preview-lo-"));
  const soffice = findSoffice();
  try {
    const outPdf = path.join(tmpOut, `${baseNoExt}.pdf`);
    if (soffice) {
      await execFileAsync(
        soffice,
        [
          `-env:UserInstallation=${pathToFileURL(tmpProfile).href}`,
          "--headless",
          "--nologo",
          "--nodefault",
          "--norestore",
          "--convert-to",
          "pdf",
          "--outdir",
          tmpOut,
          resolved,
        ],
        { timeout: 120_000, maxBuffer: 10 * 1024 * 1024 }
      );
    } else if (process.platform === "win32") {
      try {
        await convertWithWindowsOffice(resolved, outPdf, ext);
      } catch (officeErr) {
        const reason = officeErr instanceof Error ? officeErr.message : String(officeErr);
        throw new Error(
          `Office conversion requires LibreOffice or Microsoft Office on Windows. Install LibreOffice (winget install TheDocumentFoundation.LibreOffice) and retry. Details: ${reason}`
        );
      }
    } else {
      throw new Error(
        "LibreOffice (soffice) was not found. Please install LibreOffice to preview Word and PowerPoint files."
      );
    }

    if (!fs.existsSync(outPdf)) {
      const files = await fsp.readdir(tmpOut);
      const anyPdf = files.find((f) => f.toLowerCase().endsWith(".pdf"));
      if (!anyPdf) {
        throw new Error("PDF conversion did not produce a PDF file.");
      }
      await fsp.copyFile(path.join(tmpOut, anyPdf), cachedPdf);
    } else {
      await fsp.copyFile(outPdf, cachedPdf);
    }
    const cStat = await fsp.stat(cachedPdf);
    await prunePdfCache();
    return {
      sourcePath: resolved,
      pdfPath: cachedPdf,
      ext,
      converted: true,
      reusedSiblingPdf: false,
      sourceSize: stat.size,
      pdfSize: cStat.size,
      modifiedAt: stat.mtime.toISOString(),
    };
  } finally {
    await fsp.rm(tmpOut, { recursive: true, force: true }).catch(() => {});
    await fsp.rm(tmpProfile, { recursive: true, force: true }).catch(() => {});
  }
}

function formatBytes(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

async function prepareDocPayload(filePath, customTitle, conversationId) {
  const resolved = path.resolve(filePath);
  const ext = path.extname(resolved).toLowerCase();

  if (!SUPPORTED_EXTS.has(ext)) {
    throw new Error(
      `Unsupported file format: ${ext || "(no extension)"}. Supported formats: .xlsx, .xlsm, .xls, .csv, .tsv, .pdf, .docx, .doc, .pptx, .ppt.`
    );
  }

  const fileName = path.basename(resolved);
  if (SPREADSHEET_EXTS.has(ext)) {
    const { workbook, stat } = await loadSpreadsheetWorkbook(resolved);
    const entry = {
      kind: "spreadsheet",
      title: customTitle || fileName,
      fileName,
      sourcePath: resolved,
      ext: ext.replace(".", "").toUpperCase(),
      sourceSize: stat.size,
      modifiedAt: stat.mtime.toISOString(),
      sheetNames: workbook.sheetNames,
      defaultSheetIndex: 0,
    };
    const recent = await saveRecent(entry, conversationId);
    return { doc: entry, recent, conversationId: conversationId || "default" };
  }

  const info = await ensurePdf(resolved);
  const pdfFileName = `${path.basename(info.sourcePath, info.ext)}.pdf`;
  const entry = {
    kind: "pdf",
    title: customTitle || fileName,
    fileName,
    pdfFileName,
    sourcePath: info.sourcePath,
    pdfPath: info.pdfPath,
    ext: info.ext.replace(".", "").toUpperCase(),
    sourceSize: info.sourceSize,
    pdfSize: info.pdfSize,
    modifiedAt: info.modifiedAt,
    converted: info.converted,
    reusedSiblingPdf: info.reusedSiblingPdf,
  };
  const recent = await saveRecent(entry, conversationId);
  return { doc: entry, recent, conversationId: conversationId || "default" };
}

async function scanWorkspaceDocs(baseDir, query = "", maxResults = 100) {
  const root = baseDir ? path.resolve(baseDir) : os.homedir();
  const q = query.trim().toLowerCase();
  const found = [];

  async function walk(dir, depth) {
    if (depth > 3 || found.length >= maxResults * 2) return;
    let entries;
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const ent of entries) {
      const name = ent.name;
      if (
        name.startsWith(".") ||
        name.startsWith("~$") ||
        name === "node_modules" ||
        name === "__pycache__"
      ) {
        continue;
      }
      const full = path.join(dir, name);
      if (ent.isDirectory()) {
        await walk(full, depth + 1);
      } else if (ent.isFile()) {
        const ext = path.extname(name).toLowerCase();
        if (!SUPPORTED_EXTS.has(ext)) continue;
        if (q && !full.toLowerCase().includes(q)) continue;
        try {
          const st = await fsp.stat(full);
          found.push({
            fileName: name,
            sourcePath: full,
            relPath: path.relative(root, full) || name,
            ext: ext.replace(".", "").toUpperCase(),
            kind: SPREADSHEET_EXTS.has(ext) ? "spreadsheet" : "pdf",
            size: st.size,
            mtimeMs: st.mtimeMs,
          });
        } catch {
          // ignore unreadable file
        }
      }
    }
  }

  await walk(root, 0);
  found.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return { root, docs: found.slice(0, maxResults) };
}

const server = new McpServer({
  name: "office-preview",
  version: "2.0.0",
});

// 1. Model-facing & side-pane entrypoint tool
registerAppTool(
  server,
  "preview_document",
  {
    title: "Office Preview",
    description:
      "Preview local spreadsheets (.xlsx, .xlsm, .xls, .csv) as an interactive ChatGPT-style grid with sheet tabs, original colors, and formula bar, or preview .pdf/.docx/.pptx in the Antigravity side pane at zero multimodal token cost.",
    inputSchema: z.object({
      filePath: z
        .string()
        .optional()
        .describe("Absolute path to the local document (.xlsx/.xls/.csv/.pdf/.docx/.pptx). Omit to show the most recent document."),
      title: z.string().optional().describe("Optional display title."),
      conversationId: z
        .string()
        .optional()
        .describe("Current Conversation ID used to scope the side-pane document dropdown to this conversation."),
    }),
    _meta: {
      ui: { resourceUri: APP_URI },
      "com.google.antigravity/ui": {
        entrypoints: [
          { type: "aux_pane", title: "Office Preview", hideFloatingComposer: true },
        ],
      },
    },
  },
  async ({ filePath, title, conversationId }) => {
    try {
      if (!filePath) {
        const recent = await loadRecent(conversationId);
        if (recent.length > 0) {
          const latest = recent[0];
          const refreshed = await prepareDocPayload(latest.sourcePath, latest.title, conversationId);
          return {
            content: [
              {
                type: "text",
                text: `Opened recent document in the Office Preview side pane: ${refreshed.doc.fileName}`,
              },
            ],
            structuredContent: { ok: true, ...refreshed },
          };
        }
        return {
          content: [{ type: "text", text: "Office Preview pane is ready. No recent documents yet." }],
          structuredContent: { ok: true, doc: null, recent: [], conversationId: conversationId || "default" },
        };
      }

      const payload = await prepareDocPayload(filePath, title, conversationId);
      if (payload.doc.kind === "spreadsheet") {
        const sheetsInfo = `${payload.doc.sheetNames.length} sheet(s): ${payload.doc.sheetNames.join(", ")}`;
        return {
          content: [
            {
              type: "text",
              text: `Opened ${payload.doc.fileName} in the Office Preview side pane (native spreadsheet grid, ${sheetsInfo}, ${formatBytes(payload.doc.sourceSize)}).`,
            },
          ],
          structuredContent: { ok: true, ...payload },
        };
      }

      const modeHint =
        payload.doc.ext === "PDF"
          ? "native PDF"
          : payload.doc.reusedSiblingPdf
            ? "reused up-to-date sibling PDF"
            : payload.doc.converted
              ? "converted to PDF"
              : "cached PDF";
      return {
        content: [
          {
            type: "text",
            text: `Opened ${payload.doc.fileName} in the Office Preview side pane (${modeHint}, ${formatBytes(payload.doc.pdfSize)}).`,
          },
        ],
        structuredContent: { ok: true, ...payload },
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `Preview failed: ${msg}` }],
        structuredContent: { ok: false, error: msg },
      };
    }
  }
);

// 2. App-only: read parsed spreadsheet sheet data
registerAppTool(
  server,
  "get_spreadsheet_sheet",
  {
    title: "Read Spreadsheet Sheet",
    description: "Internal app-only tool to fetch grid cells, styles, merges, and dimensions for a worksheet.",
    inputSchema: z.object({
      filePath: z.string(),
      sheetIndex: z.number().int().min(0).default(0),
      maxRows: z.number().int().min(1).max(2000).default(500),
      maxCols: z.number().int().min(1).max(200).default(100),
    }),
    _meta: { ui: { visibility: ["app"] } },
  },
  async ({ filePath, sheetIndex, maxRows, maxCols }) => {
    try {
      const resolved = path.resolve(filePath);
      const ext = path.extname(resolved).toLowerCase();
      if (!SPREADSHEET_EXTS.has(ext)) {
        return {
          isError: true,
          content: [{ type: "text", text: "Not a spreadsheet file" }],
          structuredContent: { ok: false, error: "File is not a supported spreadsheet." },
        };
      }
      const { workbook } = await loadSpreadsheetWorkbook(resolved);
      const safeIndex = Math.max(0, Math.min(sheetIndex, workbook.sheetNames.length - 1));
      const sheetData =
        workbook.kind === "exceljs"
          ? buildSheetDataExcelJs(workbook.wb.worksheets[safeIndex], safeIndex, maxRows, maxCols)
          : buildSheetDataSheetJs(workbook.wb, safeIndex, maxRows, maxCols);

      return {
        content: [{ type: "text", text: "ok" }],
        structuredContent: { ok: true, ...sheetData },
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: msg }],
        structuredContent: { ok: false, error: msg },
      };
    }
  }
);

// 3. App-only: stream PDF bytes in base64 chunks
registerAppTool(
  server,
  "get_pdf_chunk",
  {
    title: "Read PDF Chunk",
    description: "Internal app-only tool to stream PDF bytes to the viewer.",
    inputSchema: z.object({
      pdfPath: z.string(),
      offset: z.number().int().min(0),
      length: z.number().int().min(1).max(524288).default(393216),
    }),
    _meta: { ui: { visibility: ["app"] } },
  },
  async ({ pdfPath, offset, length }) => {
    const resolved = path.resolve(pdfPath);
    if (!resolved.toLowerCase().endsWith(".pdf")) {
      return {
        isError: true,
        content: [{ type: "text", text: "Invalid PDF path" }],
        structuredContent: { ok: false, error: "Only PDF files can be streamed." },
      };
    }
    const stat = await fsp.stat(resolved);
    const totalBytes = stat.size;
    const toRead = Math.max(0, Math.min(length, totalBytes - offset));
    const buf = Buffer.alloc(toRead);
    if (toRead > 0) {
      const fh = await fsp.open(resolved, "r");
      try {
        await fh.read(buf, 0, toRead, offset);
      } finally {
        await fh.close();
      }
    }
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: {
        ok: true,
        base64: buf.toString("base64"),
        offset,
        bytesRead: toRead,
        totalBytes,
        done: offset + toRead >= totalBytes,
      },
    };
  }
);

// 4. App-only: stream any supported file for Download / Save as
registerAppTool(
  server,
  "get_file_chunk",
  {
    title: "Read File Chunk",
    description: "Internal app-only tool to stream supported document bytes for download.",
    inputSchema: z.object({
      filePath: z.string(),
      offset: z.number().int().min(0),
      length: z.number().int().min(1).max(524288).default(393216),
    }),
    _meta: { ui: { visibility: ["app"] } },
  },
  async ({ filePath, offset, length }) => {
    const resolved = path.resolve(filePath);
    const ext = path.extname(resolved).toLowerCase();
    if (!SUPPORTED_EXTS.has(ext)) {
      return {
        isError: true,
        content: [{ type: "text", text: "Unsupported file extension" }],
        structuredContent: { ok: false, error: "Unsupported file type." },
      };
    }
    const stat = await fsp.stat(resolved);
    const totalBytes = stat.size;
    const toRead = Math.max(0, Math.min(length, totalBytes - offset));
    const buf = Buffer.alloc(toRead);
    if (toRead > 0) {
      const fh = await fsp.open(resolved, "r");
      try {
        await fh.read(buf, 0, toRead, offset);
      } finally {
        await fh.close();
      }
    }
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: {
        ok: true,
        base64: buf.toString("base64"),
        offset,
        bytesRead: toRead,
        totalBytes,
        done: offset + toRead >= totalBytes,
      },
    };
  }
);

// 5. App-only: list supported documents in directory for in-pane file browser
registerAppTool(
  server,
  "list_workspace_docs",
  {
    title: "List Workspace Documents",
    description: "Internal app-only tool to list supported local documents in the active folder.",
    inputSchema: z.object({
      dirPath: z.string().optional(),
      query: z.string().optional(),
    }),
    _meta: { ui: { visibility: ["app"] } },
  },
  async ({ dirPath, query }) => {
    try {
      const result = await scanWorkspaceDocs(dirPath, query || "");
      return {
        content: [{ type: "text", text: "ok" }],
        structuredContent: { ok: true, ...result },
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: msg }],
        structuredContent: { ok: false, error: msg },
      };
    }
  }
);

// 6. App-only: open original file or reveal in file manager
registerAppTool(
  server,
  "open_native",
  {
    title: "Open Native File",
    description: "Internal app-only tool to open a file with the system default app or reveal it in the file manager.",
    inputSchema: z.object({
      filePath: z.string(),
      mode: z.enum(["open", "reveal"]).default("open"),
    }),
    _meta: { ui: { visibility: ["app"] } },
  },
  async ({ filePath, mode }) => {
    const resolved = path.resolve(filePath);
    if (!fs.existsSync(resolved)) {
      return {
        isError: true,
        content: [{ type: "text", text: "File not found" }],
        structuredContent: { ok: false, error: "File not found." },
      };
    }
    if (process.platform === "win32") {
      if (mode === "reveal") {
        try {
          await execFileAsync("explorer.exe", [`/select,${resolved}`]);
        } catch {
          // explorer.exe often returns exit code 1 even when opening the folder succeeds
        }
      } else {
        await execFileAsync("cmd.exe", ["/c", "start", "", resolved]);
      }
    } else if (process.platform === "darwin") {
      const args = mode === "reveal" ? ["-R", resolved] : [resolved];
      await execFileAsync("open", args);
    } else {
      const target = mode === "reveal" ? path.dirname(resolved) : resolved;
      await execFileAsync("xdg-open", [target]);
    }
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: { ok: true },
    };
  }
);

// 7. App-only: switch to another document directly in the side pane
registerAppTool(
  server,
  "select_recent_doc",
  {
    title: "Select Recent Document",
    description: "Internal app-only tool to switch documents inside the preview pane.",
    inputSchema: z.object({
      filePath: z.string(),
      conversationId: z.string().optional(),
    }),
    _meta: { ui: { visibility: ["app"] } },
  },
  async ({ filePath, conversationId }) => {
    try {
      const payload = await prepareDocPayload(filePath, undefined, conversationId);
      return {
        content: [{ type: "text", text: "ok" }],
        structuredContent: { ok: true, ...payload },
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: msg }],
        structuredContent: { ok: false, error: msg },
      };
    }
  }
);

// 8. Register the self-contained MCP App HTML resource
registerAppResource(
  server,
  "Office Previewer",
  APP_URI,
  {
    description: "ChatGPT-style spreadsheet grid and PDF/Office document previewer",
    mimeType: RESOURCE_MIME_TYPE,
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const html = await fsp.readFile(VIEWER_HTML_PATH, "utf8");
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
        },
      ],
    };
  }
);

const transport = new StdioServerTransport();
await server.connect(transport);

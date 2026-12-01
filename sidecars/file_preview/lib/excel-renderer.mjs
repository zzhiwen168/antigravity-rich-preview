import fs from "node:fs";
import path from "node:path";
import ExcelJS from "exceljs";
import {
  DEFAULT_CSV_PAGE_SIZE,
  MAX_CSV_COLS,
  decodeBytesSmart,
  detectDelimiter,
  encodeColLetter,
  parseDelimitedFast,
  parseNumericSortValue,
  queryDelimitedPage,
} from "./csv-fast.mjs";

const DEFAULT_PAGE_SIZE = DEFAULT_CSV_PAGE_SIZE;
const MAX_PAGE_SIZE = 300;
const MAX_COLS = MAX_CSV_COLS;
const MAX_CELLS_PER_PAGE = 25000;
const MAX_FILE_BYTES = 35 * 1024 * 1024;
const MAX_WORKBOOK_CACHE = 5;

const workbookCache = new Map();

function decodeCellRef(ref) {
  const m = String(ref || "").match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  const letters = m[1].toUpperCase();
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  return { r: Number(m[2]) - 1, c: col - 1 };
}

function estimateDisplayChars(str) {
  let len = 0;
  const s = String(str || "");
  const limit = Math.min(s.length, 64);
  for (let i = 0; i < limit; i++) {
    const code = s.charCodeAt(i);
    if (code === 10 || code === 13) break;
    len += code > 255 ? 1.85 : 1;
  }
  return len;
}

function formatExcelJsCell(cell) {
  if (!cell || cell.value === null || cell.value === undefined) return null;
  const val = cell.value;
  let text = "";
  let type = "s";
  let formula;

  if (typeof val === "number") {
    type = "n";
    text = cell.text ?? String(val);
  } else if (typeof val === "boolean") {
    type = "b";
    text = val ? "TRUE" : "FALSE";
  } else if (val instanceof Date) {
    type = "d";
    text = val.toISOString().slice(0, 19).replace("T", " ");
  } else if (typeof val === "string") {
    text = val;
  } else if (typeof val === "object") {
    if (val.formula || val.sharedFormula) {
      formula = `=${val.formula || val.sharedFormula}`;
      const r = val.result;
      if (typeof r === "number") {
        type = "n";
        text = String(r);
      } else if (r instanceof Date) {
        type = "d";
        text = r.toISOString().slice(0, 19).replace("T", " ");
      } else if (r && typeof r === "object" && "error" in r) {
        text = String(r.error);
      } else if (r !== undefined && r !== null) {
        text = String(r);
      }
    } else if (Array.isArray(val.richText)) {
      text = val.richText.map((part) => part.text || "").join("");
    } else if ("text" in val) {
      text = String(val.text || "");
    } else if ("error" in val) {
      text = String(val.error || "");
    } else {
      text = String(cell.text || "");
    }
  }

  return { t: type, w: text, ...(formula ? { f: formula } : {}) };
}

// Lazily extract & cache a single ExcelJS worksheet only when requested
function getExtractedWorksheet(entry, sheetName) {
  if (entry.extractedSheets.has(sheetName)) {
    return entry.extractedSheets.get(sheetName);
  }
  const ws = entry.excelWb.getWorksheet(sheetName);
  if (!ws) return null;

  const rawRows = ws.rowCount || 0;
  const rawCols = Math.min(MAX_COLS, ws.columnCount || 0);

  // Extract merges first
  const merges = [];
  const rawMerges = ws.model?.merges || [];
  for (const rangeStr of rawMerges) {
    const [a, b] = String(rangeStr).split(":");
    const s = decodeCellRef(a);
    const e = decodeCellRef(b || a);
    if (s && e) merges.push({ s, e });
  }

  // Find true trailing non-empty bounds without eagerly formatting 50k rows unless needed
  let lastNonEmptyRow = 0;
  let lastNonEmptyCol = 0;
  for (let r = rawRows; r >= 1; r--) {
    const xlRow = ws.getRow(r);
    if (xlRow.hasValues) {
      lastNonEmptyRow = r;
      break;
    }
  }
  const colProbeLimit = Math.min(lastNonEmptyRow, 200);
  for (let r = 1; r <= colProbeLimit; r++) {
    const xlRow = ws.getRow(r);
    if (!xlRow.hasValues) continue;
    for (let c = rawCols; c > lastNonEmptyCol; c--) {
      const v = xlRow.getCell(c)?.value;
      if (v !== null && v !== undefined && v !== "") {
        lastNonEmptyCol = c;
        break;
      }
    }
  }
  if (lastNonEmptyCol === 0 && lastNonEmptyRow > 0) {
    lastNonEmptyCol = rawCols;
  }

  const totalRows = lastNonEmptyRow;
  const totalCols = Math.min(MAX_COLS, lastNonEmptyCol);

  // Compute smart column widths from explicit Excel widths or first 40 sample rows
  const sampleLimit = Math.min(totalRows, 40);
  const colWidths = [];
  for (let c = 1; c <= totalCols; c++) {
    const exp = ws.getColumn(c)?.width;
    if (typeof exp === "number" && exp > 0) {
      colWidths.push(Math.max(92, Math.min(250, Math.round(exp * 8 + 20))));
      continue;
    }
    let maxChars = 6;
    for (let r = 1; r <= sampleLimit; r++) {
      const cell = formatExcelJsCell(ws.getRow(r).getCell(c));
      if (!cell || !cell.w) continue;
      const chars = estimateDisplayChars(cell.w);
      if (chars > maxChars) maxChars = chars;
    }
    colWidths.push(Math.max(96, Math.min(240, Math.round(maxChars * 7.6 + 28))));
  }

  const meta = {
    ws,
    totalRows,
    totalCols,
    merges,
    colWidths,
    allRowsCache: null, // lazily populated ONLY if user performs global search or sort on XLSX
  };
  entry.extractedSheets.set(sheetName, meta);
  return meta;
}

function getAllRowsForQuery(sheetMeta) {
  if (sheetMeta.allRowsCache) return sheetMeta.allRowsCache;
  const { ws, totalRows, totalCols } = sheetMeta;
  const all = new Array(totalRows);
  for (let r = 1; r <= totalRows; r++) {
    const xlRow = ws.getRow(r);
    const cells = new Array(totalCols);
    for (let c = 1; c <= totalCols; c++) {
      cells[c - 1] = formatExcelJsCell(xlRow.getCell(c));
    }
    all[r - 1] = { rowNumber: r, cells };
  }
  sheetMeta.allRowsCache = all;
  return all;
}

function formatXlsxRowSlice(sheetMeta, startZero, endZeroInclusive) {
  if (sheetMeta.allRowsCache) {
    return sheetMeta.allRowsCache.slice(startZero, endZeroInclusive + 1);
  }
  const { ws, totalCols } = sheetMeta;
  const out = [];
  for (let r = startZero + 1; r <= endZeroInclusive + 1; r++) {
    const xlRow = ws.getRow(r);
    const cells = new Array(totalCols);
    for (let c = 1; c <= totalCols; c++) {
      cells[c - 1] = formatExcelJsCell(xlRow.getCell(c));
    }
    out.push({ rowNumber: r, cells });
  }
  return out;
}

async function loadWorkbookCached(filePath, delimiterOpt = "auto") {
  const st = fs.statSync(filePath);
  if (st.size > MAX_FILE_BYTES) {
    throw new Error(`表格文件超过 ${Math.round(MAX_FILE_BYTES / 1024 / 1024)} MB 限制。`);
  }

  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".xls" || ext === ".ods") {
    throw new Error(
      `当前安全解析器（ExcelJS）原生支持 .xlsx / .xlsm / .csv / .tsv；旧版 ${ext} 格式请另存为 .xlsx 后预览。`
    );
  }

  const isDelimited = ext === ".csv" || ext === ".tsv";
  const cacheKey = `${filePath.toLowerCase()}|${st.size}|${Math.floor(st.mtimeMs)}|${
    isDelimited ? delimiterOpt : "xlsx"
  }`;

  if (workbookCache.has(cacheKey)) {
    const hit = workbookCache.get(cacheKey);
    workbookCache.delete(cacheKey);
    workbookCache.set(cacheKey, hit);
    return hit;
  }

  const buf = await fs.promises.readFile(filePath);
  let entry;

  if (isDelimited) {
    const text = decodeBytesSmart(buf);
    const chosenDelim =
      delimiterOpt && delimiterOpt !== "auto" && delimiterOpt.length === 1
        ? delimiterOpt
        : detectDelimiter(text, ext);
    const parsed = parseDelimitedFast(text, chosenDelim, MAX_COLS);
    entry = {
      type: "delimited",
      sheetName: ext === ".tsv" ? "TSV" : "CSV",
      parsed,
    };
  } else {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    const sheetNames = wb.worksheets.map((ws) => ws.name);
    entry = {
      type: "xlsx",
      sheetNames,
      excelWb: wb,
      extractedSheets: new Map(),
    };
  }

  workbookCache.set(cacheKey, entry);
  while (workbookCache.size > MAX_WORKBOOK_CACHE) {
    const oldest = workbookCache.keys().next().value;
    workbookCache.delete(oldest);
  }

  return entry;
}

export async function renderSpreadsheet(filePath, options = {}) {
  const delimiterOpt = options.delimiter || "auto";
  const entry = await loadWorkbookCached(filePath, delimiterOpt);

  // Fast path for CSV / TSV
  if (entry.type === "delimited") {
    return queryDelimitedPage(entry.parsed, {
      sheetName: entry.sheetName,
      page: options.page ?? 0,
      pageSize: options.pageSize ?? DEFAULT_PAGE_SIZE,
      hasHeader: options.hasHeader !== false,
      search: options.search || "",
      sortCol: options.sortCol ?? -1,
      sortDir: options.sortDir || "none",
    });
  }

  // ExcelJS (.xlsx / .xlsm) path with lazy per-sheet & per-page extraction
  const sheetNames = entry.sheetNames || [];
  const reqPageSize = Number.isInteger(Number(options.pageSize))
    ? Number(options.pageSize)
    : DEFAULT_PAGE_SIZE;
  const pageSize = Math.max(20, Math.min(MAX_PAGE_SIZE, reqPageSize));

  if (sheetNames.length === 0) {
    return {
      kind: "excel",
      isDelimited: false,
      sheetNames: [],
      activeSheet: "",
      hasHeader: false,
      headers: [],
      totalRows: 0,
      matchedRows: 0,
      totalCols: 0,
      page: 0,
      totalPages: 1,
      pageSize,
      startRowNumber: 1,
      colLetters: [],
      colWidths: [],
      merges: [],
      rows: [],
      sortCol: -1,
      sortDir: "none",
      search: "",
    };
  }

  const activeSheet =
    options.sheet && sheetNames.includes(options.sheet) ? options.sheet : sheetNames[0];
  const sheet = getExtractedWorksheet(entry, activeSheet);

  if (!sheet || sheet.totalRows === 0 || sheet.totalCols === 0) {
    return {
      kind: "excel",
      isDelimited: false,
      sheetNames,
      activeSheet,
      hasHeader: false,
      headers: [],
      totalRows: 0,
      matchedRows: 0,
      totalCols: 0,
      page: 0,
      totalPages: 1,
      pageSize,
      startRowNumber: 1,
      colLetters: [],
      colWidths: [],
      merges: [],
      rows: [],
      sortCol: -1,
      sortDir: "none",
      search: "",
    };
  }

  const colLetters = [];
  for (let c = 0; c < sheet.totalCols; c++) colLetters.push(encodeColLetter(c));

  const useHeader = Boolean(options.hasHeader) && sheet.totalRows >= 1;
  const kw = String(options.search || "").trim().toLowerCase();
  const validSortCol =
    Number.isInteger(Number(options.sortCol)) &&
    Number(options.sortCol) >= 0 &&
    Number(options.sortCol) < sheet.totalCols
      ? Number(options.sortCol)
      : -1;
  const sortDir = options.sortDir === "asc" || options.sortDir === "desc" ? options.sortDir : "none";
  const hasQuery = Boolean(kw) || (validSortCol >= 0 && sortDir !== "none");

  let headers = [];
  if (useHeader) {
    const firstRow = formatXlsxRowSlice(sheet, 0, 0)[0];
    headers = (firstRow?.cells || []).map((cell) => (cell ? cell.w : ""));
  }

  const effectivePageSize = Math.max(
    10,
    Math.min(pageSize, Math.floor(MAX_CELLS_PER_PAGE / Math.max(1, sheet.totalCols)))
  );

  // Fast lazy path: no search & no sort -> ONLY format the visible 50 rows!
  if (!hasQuery) {
    const dataStart = useHeader ? 1 : 0;
    const totalDataRows = Math.max(0, sheet.totalRows - dataStart);
    const totalPages = Math.max(1, Math.ceil(totalDataRows / effectivePageSize));
    const rawPage = Number(options.page);
    const page = Number.isInteger(rawPage) ? Math.max(0, Math.min(totalPages - 1, rawPage)) : 0;

    const startR = dataStart + page * effectivePageSize;
    const endR = Math.min(sheet.totalRows - 1, startR + effectivePageSize - 1);
    const pageRows = startR <= endR ? formatXlsxRowSlice(sheet, startR, endR) : [];

    // Clip merges to current page slice
    const merges = [];
    const endC = sheet.totalCols - 1;
    for (const m of sheet.merges) {
      if (m.e.r < startR || m.s.r > endR || m.e.c < 0 || m.s.c > endC) continue;
      const sr = Math.max(m.s.r, startR) - startR;
      const er = Math.min(m.e.r, endR) - startR;
      const sc = Math.max(m.s.c, 0);
      const ec = Math.min(m.e.c, endC);
      if (er >= sr && ec >= sc) {
        merges.push({ s: { r: sr, c: sc }, e: { r: er, c: ec } });
      }
    }

    return {
      kind: "excel",
      isDelimited: false,
      sheetNames,
      activeSheet,
      hasHeader: useHeader,
      headers,
      totalRows: totalDataRows,
      matchedRows: totalDataRows,
      totalCols: sheet.totalCols,
      page,
      totalPages,
      pageSize: effectivePageSize,
      startRowNumber: pageRows.length > 0 ? pageRows[0].rowNumber : 1,
      colLetters,
      colWidths: sheet.colWidths,
      merges,
      rows: pageRows,
      sortCol: -1,
      sortDir: "none",
      search: "",
    };
  }

  // Global search / sort path (cached across subsequent pagination)
  const allRows = getAllRowsForQuery(sheet);
  const dataStart = useHeader ? 1 : 0;
  let filtered = [];
  for (let r = dataStart; r < allRows.length; r++) {
    const row = allRows[r];
    if (!kw) {
      filtered.push(row);
    } else {
      const hit = row.cells.some((c) => c && c.w && c.w.toLowerCase().includes(kw));
      if (hit) filtered.push(row);
    }
  }

  if (validSortCol >= 0 && sortDir !== "none" && filtered.length > 1) {
    const mult = sortDir === "asc" ? 1 : -1;
    filtered.sort((ra, rb) => {
      const a = ra.cells[validSortCol]?.w ?? "";
      const b = rb.cells[validSortCol]?.w ?? "";
      if (a === b) return ra.rowNumber - rb.rowNumber;
      if (a === "") return 1;
      if (b === "") return -1;
      const na = parseNumericSortValue(a);
      const nb = parseNumericSortValue(b);
      if (!Number.isNaN(na) && !Number.isNaN(nb)) {
        return na === nb ? ra.rowNumber - rb.rowNumber : (na - nb) * mult;
      }
      return a.localeCompare(b, "zh-CN", { numeric: true }) * mult;
    });
  }

  const matchedRows = filtered.length;
  const totalPages = Math.max(1, Math.ceil(matchedRows / effectivePageSize));
  const rawPage = Number(options.page);
  const page = Number.isInteger(rawPage) ? Math.max(0, Math.min(totalPages - 1, rawPage)) : 0;
  const startOff = page * effectivePageSize;
  const pageRows = filtered.slice(startOff, startOff + effectivePageSize);

  return {
    kind: "excel",
    isDelimited: false,
    sheetNames,
    activeSheet,
    hasHeader: useHeader,
    headers,
    totalRows: Math.max(0, sheet.totalRows - dataStart),
    matchedRows,
    totalCols: sheet.totalCols,
    page,
    totalPages,
    pageSize: effectivePageSize,
    startRowNumber: pageRows.length > 0 ? pageRows[0].rowNumber : 1,
    colLetters,
    colWidths: sheet.colWidths,
    merges: [], // merges disabled while rows are filtered/reordered
    rows: pageRows,
    sortCol: sortDir === "none" ? -1 : validSortCol,
    sortDir,
    search: kw ? String(options.search) : "",
  };
}

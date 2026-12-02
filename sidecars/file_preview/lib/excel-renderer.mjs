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
const MAX_FILE_BYTES = 50 * 1024 * 1024;
import {
  BASE_IGNORE_NODES,
  FALLBACK_IGNORE_NODES,
  MAX_WORKSHEET_ROWS,
  MAX_WORKSHEET_COLS,
  sanitizeXlsxZipForTablePreview,
} from "./xlsx-sanitizer.mjs";
export { sanitizeXlsxZipForTablePreview };

const MAX_WORKBOOK_CACHE = 2;
const MAX_WORKBOOK_CACHE_INFLATED_BYTES = 48 * 1024 * 1024;
const PRELOAD_EVICT_LARGE_BYTES = 16 * 1024 * 1024;
const MAX_QUERY_ROWS = 100_000;
const MAX_QUERY_CELLS = 2_000_000;
const MAX_QUERY_CACHE_BYTES = 32 * 1024 * 1024;
const workbookCache = new Map();

function clearCachedWorkbook(entry) {
  if (!entry) return;
  if (entry.extractedSheets) {
    for (const meta of entry.extractedSheets.values()) {
      meta.sparseRowsCache = null;
      meta.ws = null;
    }
    entry.extractedSheets.clear();
  }
  if (entry.excelWb?.worksheets) {
    for (const ws of entry.excelWb.worksheets) {
      if (ws) {
        ws._rows = [];
        ws._columns = null;
        ws._merges = {};
      }
    }
  }
  entry.excelWb = null;
  entry.parsed = null;
}

function getWorkbookCacheBytes() {
  let total = 0;
  for (const e of workbookCache.values()) total += e.estimatedBytes || 0;
  return total;
}

async function loadExcelJsWorkbook(buf) {
  // Stage 1: Pure-Node canonical ZIP validation + W3C saxes@5.0.1 streaming XML & model-budget check
  // + raw-copy strip of non-cell drawings/charts/VML (fixes openpyxl default-namespace <wsDr> "anchors" crashes).
  let stage1;
  let stage1Err = null;
  try {
    stage1 = await sanitizeXlsxZipForTablePreview(buf, { stripExtraNonCellParts: false });
  } catch (err) {
    // Only fall back to Stage 2 for non-security lexical corruption inside auxiliary tables/theme/calcChain!
    // All security, ZIP-structure, encoding, DTD, CRC-32, and model-budget violations fail closed immediately!
    if (!err?.auxiliaryXmlError) throw err;
    stage1Err = err;
  }

  if (stage1) {
    try {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(stage1.buf, {
        ignoreNodes: BASE_IGNORE_NODES,
        maxRows: MAX_WORKSHEET_ROWS,
        maxCols: MAX_WORKSHEET_COLS,
      });
      return { wb, loadStage: 1, totalActualInflated: stage1.totalActualInflated || buf.length };
    } catch (err) {
      stage1Err = err;
    }
  }

  // Stage 2: Compatibility fallback stripping auxiliary tables/theme/calcChain while preserving all cell values,
  // formulas, merges, and hyperlinks (same security & model-budget gates enforced!).
  try {
    const stage2 = await sanitizeXlsxZipForTablePreview(buf, { stripExtraNonCellParts: true });
    const wbFallback = new ExcelJS.Workbook();
    await wbFallback.xlsx.load(stage2.buf, {
      ignoreNodes: FALLBACK_IGNORE_NODES,
      maxRows: MAX_WORKSHEET_ROWS,
      maxCols: MAX_WORKSHEET_COLS,
    });
    return { wb: wbFallback, loadStage: 2, totalActualInflated: stage2.totalActualInflated || buf.length };
  } catch {
    throw stage1Err;
  }
}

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
  let hyperlink;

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
      if (typeof val.hyperlink === "string" && val.hyperlink) {
        hyperlink = val.hyperlink;
      }
    } else if ("error" in val) {
      text = String(val.error || "");
    } else {
      text = String(cell.text || "");
    }
  }

  return { t: type, w: text, ...(formula ? { f: formula } : {}), ...(hyperlink ? { h: hyperlink } : {}) };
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

  // Extract merges directly from internal ws._merges (NEVER call ws.model getter, which clones all rows & cells!)
  const merges = [];
  const rawMergeEntries = ws._merges ? Object.values(ws._merges) : [];
  for (const m of rawMergeEntries) {
    const rangeStr = typeof m === "string" ? m : m?.range;
    if (!rangeStr) continue;
    const [a, b] = String(rangeStr).split(":");
    const s = decodeCellRef(a);
    const e = decodeCellRef(b || a);
    if (s && e) merges.push({ s, e });
  }

  // Derive true row & column bounds across ALL populated rows/cells (never misses late columns and never allocates sparse rows!)
  let lastNonEmptyRow = 0;
  let lastNonEmptyCol = 0;
  ws.eachRow({ includeEmpty: false }, (xlRow, rowNumber) => {
    if (!xlRow.hasValues) return;
    if (rowNumber > lastNonEmptyRow) lastNonEmptyRow = rowNumber;
    xlRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      if (colNumber <= MAX_COLS && colNumber > lastNonEmptyCol) {
        const v = cell?.value;
        if (v !== null && v !== undefined && v !== "") {
          lastNonEmptyCol = colNumber;
        }
      }
    });
  });
  if (lastNonEmptyCol === 0 && lastNonEmptyRow > 0) {
    lastNonEmptyCol = rawCols;
  }

  const totalRows = lastNonEmptyRow;
  const totalCols = Math.min(MAX_COLS, lastNonEmptyCol);

  // Compute smart column widths from explicit Excel widths or first 40 sample rows (non-allocating)
  const sampleLimit = Math.min(totalRows, 40);
  const colWidths = [];
  for (let c = 1; c <= totalCols; c++) {
    const exp = ws._columns?.[c - 1]?.width;
    if (typeof exp === "number" && exp > 0) {
      colWidths.push(Math.max(92, Math.min(250, Math.round(exp * 8 + 20))));
      continue;
    }
    let maxChars = 6;
    for (let r = 1; r <= sampleLimit; r++) {
      const xlRow = ws.findRow(r);
      if (!xlRow) continue;
      const cell = formatExcelJsCell(xlRow.findCell(c));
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
    sparseRowsCache: null, // lazily populated ONLY on search/sort; strictly sparse & bounded!
  };
  entry.extractedSheets.set(sheetName, meta);
  return meta;
}

// Strictly sparse & byte-bounded query index: stores ONLY populated rows and populated cells,
// caps rows/cells AND estimated byte footprint (32 MiB), and retains only one active queried sheet per workbook!
function getSparseRowsForQuery(entry, sheetMeta) {
  if (sheetMeta.sparseRowsCache) return sheetMeta.sparseRowsCache;
  // Evict prior queried sheets in this workbook so multiple sheets never accumulate query caches simultaneously
  if (entry?.extractedSheets) {
    for (const meta of entry.extractedSheets.values()) {
      if (meta !== sheetMeta) meta.sparseRowsCache = null;
    }
  }
  const { ws, totalCols } = sheetMeta;
  const sparseRows = [];
  let cachedCells = 0;
  let cachedBytes = 0;
  ws.eachRow({ includeEmpty: false }, (xlRow, rowNumber) => {
    if (!xlRow.hasValues) return;
    if (sparseRows.length >= MAX_QUERY_ROWS) {
      throw new Error(`工作表有效行数超过全表搜索/排序上限（${MAX_QUERY_ROWS} 行），请翻页浏览。`);
    }
    const cellMap = new Map();
    cachedBytes += 96;
    xlRow.eachCell({ includeEmpty: false }, (xlCell, colNumber) => {
      if (colNumber < 1 || colNumber > totalCols) return;
      const formatted = formatExcelJsCell(xlCell);
      if (!formatted) return;
      cachedCells++;
      if (cachedCells > MAX_QUERY_CELLS) {
        throw new Error(`工作表有效单元格数超过全表搜索/排序上限（${MAX_QUERY_CELLS} 格），请翻页浏览。`);
      }
      cachedBytes +=
        64 +
        (formatted.w ? formatted.w.length * 2 : 0) +
        (formatted.f ? formatted.f.length * 2 : 0) +
        (formatted.h ? formatted.h.length * 2 : 0);
      if (cachedBytes > MAX_QUERY_CACHE_BYTES) {
        throw new Error(`工作表搜索/排序索引内存超过安全上限（${Math.round(MAX_QUERY_CACHE_BYTES / 1024 / 1024)} MB），请翻页浏览。`);
      }
      cellMap.set(colNumber - 1, formatted);
    });
    if (cellMap.size > 0) {
      sparseRows.push({ rowNumber, cellMap });
    }
  });
  sheetMeta.sparseRowsCache = sparseRows;
  return sparseRows;
}

function materializeSparseRow(sparseRow, totalCols) {
  const cells = new Array(totalCols).fill(null);
  for (const [colIdx, cell] of sparseRow.cellMap.entries()) {
    if (colIdx >= 0 && colIdx < totalCols) cells[colIdx] = cell;
  }
  return { rowNumber: sparseRow.rowNumber, cells };
}

function formatXlsxRowSlice(sheetMeta, startZero, endZeroInclusive) {
  const { ws, totalCols } = sheetMeta;
  const out = [];
  for (let r = startZero + 1; r <= endZeroInclusive + 1; r++) {
    const xlRow = ws.findRow(r);
    const cells = new Array(totalCols);
    for (let c = 1; c <= totalCols; c++) {
      cells[c - 1] = xlRow ? formatExcelJsCell(xlRow.findCell(c)) : null;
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
      estimatedBytes: buf.length,
    };
  } else {
    // Proactively evict older or large cached workbooks BEFORE allocating a new ExcelJS workbook
    // so two large multi-hundred-thousand-cell workbooks NEVER coexist in V8 heap simultaneously!
    for (const [k, existing] of [...workbookCache.entries()]) {
      if (
        workbookCache.size >= MAX_WORKBOOK_CACHE ||
        (existing.estimatedBytes || 0) >= PRELOAD_EVICT_LARGE_BYTES ||
        getWorkbookCacheBytes() + buf.length * 6 > MAX_WORKBOOK_CACHE_INFLATED_BYTES
      ) {
        workbookCache.delete(k);
        clearCachedWorkbook(existing);
      }
    }
    const { wb, loadStage, totalActualInflated } = await loadExcelJsWorkbook(buf);
    const sheetNames = wb.worksheets.map((ws) => ws.name);
    entry = {
      type: "xlsx",
      sheetNames,
      excelWb: wb,
      loadStage,
      estimatedBytes: totalActualInflated || buf.length,
      extractedSheets: new Map(),
    };
  }

  // Strict cache admission: NEVER admit a single entry that exceeds MAX_WORKBOOK_CACHE_INFLATED_BYTES (48 MiB)!
  // Oversized workbooks are served directly and released immediately in renderSpreadsheet's finally block.
  if ((entry.estimatedBytes || 0) > MAX_WORKBOOK_CACHE_INFLATED_BYTES) {
    entry.uncached = true;
    return entry;
  }

  entry.uncached = false;
  workbookCache.set(cacheKey, entry);
  while (workbookCache.size > MAX_WORKBOOK_CACHE || getWorkbookCacheBytes() > MAX_WORKBOOK_CACHE_INFLATED_BYTES) {
    const oldestKey = workbookCache.keys().next().value;
    const oldest = workbookCache.get(oldestKey);
    workbookCache.delete(oldestKey);
    clearCachedWorkbook(oldest);
  }

  return entry;
}

export async function renderSpreadsheet(filePath, options = {}) {
  const delimiterOpt = options.delimiter || "auto";
  const entry = await loadWorkbookCached(filePath, delimiterOpt);
  try {
    return renderLoadedSpreadsheetEntry(entry, options);
  } finally {
    if (entry?.uncached) {
      clearCachedWorkbook(entry);
    }
  }
}

function renderLoadedSpreadsheetEntry(entry, options = {}) {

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
      loadStage: entry.loadStage || 1,
      cacheRetained: !entry.uncached,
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

  // Global search / sort path (strictly sparse & byte-bounded; materializes ONLY the final visible page!)
  const sparseRows = getSparseRowsForQuery(entry, sheet);
  const dataStart = useHeader ? 1 : 0;
  let filtered = [];
  for (let r = 0; r < sparseRows.length; r++) {
    const row = sparseRows[r];
    if (useHeader && row.rowNumber === 1) continue;
    if (!kw) {
      filtered.push(row);
    } else {
      let hit = false;
      for (const c of row.cellMap.values()) {
        if (c && c.w && c.w.toLowerCase().includes(kw)) {
          hit = true;
          break;
        }
      }
      if (hit) filtered.push(row);
    }
  }

  if (validSortCol >= 0 && sortDir !== "none" && filtered.length > 1) {
    const mult = sortDir === "asc" ? 1 : -1;
    filtered.sort((ra, rb) => {
      const a = ra.cellMap.get(validSortCol)?.w ?? "";
      const b = rb.cellMap.get(validSortCol)?.w ?? "";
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
  const pageRows = filtered
    .slice(startOff, startOff + effectivePageSize)
    .map((sr) => materializeSparseRow(sr, sheet.totalCols));

  return {
    kind: "excel",
    isDelimited: false,
    loadStage: entry.loadStage || 1,
    cacheRetained: !entry.uncached,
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

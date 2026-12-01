import fs from "node:fs";
import path from "node:path";
import ExcelJS from "exceljs";

const DEFAULT_PAGE_SIZE = 50;
const MAX_PAGE_SIZE = 300;
const MAX_COLS = 200;
const MAX_CELLS_PER_PAGE = 25000;
const MAX_FILE_BYTES = 35 * 1024 * 1024;
const MAX_WORKBOOK_CACHE = 5;

const workbookCache = new Map(); // cacheKey -> { sheets: Map<string, SheetData>, sheetNames: string[] }

function encodeCol(colZeroBased) {
  let n = colZeroBased + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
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

function decodeTextSmart(buffer) {
  if (buffer.length >= 3 && buffer[0] === 0xef && buffer[1] === 0xbb && buffer[2] === 0xbf) {
    return buffer.subarray(3).toString("utf8");
  }
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buffer);
  } catch {
    try {
      return new TextDecoder("gb18030").decode(buffer);
    } catch {
      return buffer.toString("utf8");
    }
  }
}

// Clean RFC-4180 CSV / TSV parser (zero regex ReDoS risk)
function parseDelimitedText(text, delimiter = ",") {
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;
  let maxCols = 0;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"' && field.length === 0) {
      inQuotes = true;
    } else if (ch === delimiter) {
      row.push(field);
      field = "";
    } else if (ch === "\r" || ch === "\n") {
      if (ch === "\r" && text[i + 1] === "\n") i++;
      row.push(field);
      field = "";
      if (row.length > 1 || row[0] !== "") {
        rows.push(row);
        if (row.length > maxCols) maxCols = row.length;
      }
      row = [];
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
    if (row.length > maxCols) maxCols = row.length;
  }

  const parsedRows = rows.map((vals, idx) => ({
    rowNumber: idx + 1,
    cells: vals.slice(0, MAX_COLS).map((v) => {
      const trimmed = v.trim();
      const isNum = trimmed !== "" && /^-?\d+(?:\.\d+)?$/.test(trimmed);
      return { t: isNum ? "n" : "s", w: v };
    }),
  }));

  const totalCols = Math.min(MAX_COLS, maxCols);
  const colWidths = computeSmartColWidths(parsedRows, totalCols, []);
  return {
    sheetNames: ["Sheet1"],
    sheets: new Map([
      [
        "Sheet1",
        {
          totalRows: parsedRows.length,
          totalCols,
          rows: parsedRows,
          merges: [],
          colWidths,
        },
      ],
    ]),
  };
}

function estimateDisplayChars(str) {
  let len = 0;
  const s = String(str || "").split(/\r?\n/)[0];
  for (let i = 0; i < Math.min(s.length, 60); i++) {
    len += s.charCodeAt(i) > 255 ? 1.85 : 1;
  }
  return len;
}

function computeSmartColWidths(rows, totalCols, explicitWidths = []) {
  const sampleLimit = Math.min(rows.length, 40);
  const widths = [];
  for (let c = 0; c < totalCols; c++) {
    const exp = explicitWidths[c];
    if (typeof exp === "number" && exp > 0) {
      widths.push(Math.max(84, Math.min(260, Math.round(exp * 8 + 20))));
      continue;
    }
    let maxChars = 6;
    for (let r = 0; r < sampleLimit; r++) {
      const cell = rows[r]?.cells?.[c];
      if (!cell || !cell.w) continue;
      const chars = estimateDisplayChars(cell.w);
      if (chars > maxChars) maxChars = chars;
    }
    const px = Math.round(maxChars * 7.6 + 26);
    widths.push(Math.max(92, Math.min(240, px)));
  }
  return widths;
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

async function loadWorkbookCached(filePath) {
  const st = fs.statSync(filePath);
  if (st.size > MAX_FILE_BYTES) {
    throw new Error(`表格文件超过 ${Math.round(MAX_FILE_BYTES / 1024 / 1024)} MB 限制。`);
  }

  const cacheKey = `${filePath.toLowerCase()}|${st.size}|${Math.floor(st.mtimeMs)}`;
  if (workbookCache.has(cacheKey)) {
    const hit = workbookCache.get(cacheKey);
    // Refresh LRU position
    workbookCache.delete(cacheKey);
    workbookCache.set(cacheKey, hit);
    return hit;
  }

  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".xls" || ext === ".ods") {
    throw new Error(
      `当前安全解析器（ExcelJS）原生支持 .xlsx / .xlsm / .csv / .tsv；旧版 ${ext} 格式请另存为 .xlsx 后预览。`
    );
  }

  const buf = await fs.promises.readFile(filePath);
  let parsed;

  if (ext === ".csv" || ext === ".tsv") {
    const text = decodeTextSmart(buf);
    parsed = parseDelimitedText(text, ext === ".tsv" ? "\t" : ",");
  } else {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);

    const sheetNames = [];
    const sheets = new Map();

    for (const ws of wb.worksheets) {
      sheetNames.push(ws.name);
      const rawRows = ws.rowCount || 0;
      const rawCols = Math.min(MAX_COLS, ws.columnCount || 0);

      let lastNonEmptyRow = 0;
      let lastNonEmptyCol = 0;
      const rows = [];
      for (let r = 1; r <= rawRows; r++) {
        const xlRow = ws.getRow(r);
        const cells = [];
        let rowHasData = false;
        for (let c = 1; c <= rawCols; c++) {
          const formatted = formatExcelJsCell(xlRow.getCell(c));
          if (formatted && formatted.w !== "") {
            rowHasData = true;
            if (c > lastNonEmptyCol) lastNonEmptyCol = c;
          }
          cells.push(formatted);
        }
        if (rowHasData) lastNonEmptyRow = r;
        rows.push({ rowNumber: r, cells });
      }

      const totalRows = lastNonEmptyRow;
      const totalCols = lastNonEmptyCol;
      const trimmedRows = rows.slice(0, totalRows).map((row) => ({
        rowNumber: row.rowNumber,
        cells: row.cells.slice(0, totalCols),
      }));

      // Extract merged ranges safely
      const merges = [];
      const rawMerges = ws.model?.merges || [];
      for (const rangeStr of rawMerges) {
        const [a, b] = String(rangeStr).split(":");
        const s = decodeCellRef(a);
        const e = decodeCellRef(b || a);
        if (s && e) merges.push({ s, e });
      }

      const explicitWidths = [];
      for (let c = 1; c <= totalCols; c++) {
        explicitWidths.push(ws.getColumn(c)?.width);
      }
      const colWidths = computeSmartColWidths(trimmedRows, totalCols, explicitWidths);

      sheets.set(ws.name, { totalRows, totalCols, rows: trimmedRows, merges, colWidths });
    }

    parsed = { sheetNames, sheets };
  }

  workbookCache.set(cacheKey, parsed);
  while (workbookCache.size > MAX_WORKBOOK_CACHE) {
    const oldest = workbookCache.keys().next().value;
    workbookCache.delete(oldest);
  }

  return parsed;
}

export async function renderSpreadsheet(filePath, options = {}) {
  const wb = await loadWorkbookCached(filePath);
  const sheetNames = wb.sheetNames || [];

  const reqPageSize = Number.isInteger(Number(options.pageSize))
    ? Number(options.pageSize)
    : DEFAULT_PAGE_SIZE;
  const pageSize = Math.max(20, Math.min(MAX_PAGE_SIZE, reqPageSize));

  if (sheetNames.length === 0) {
    return {
      kind: "excel",
      sheetNames: [],
      activeSheet: "",
      totalRows: 0,
      totalCols: 0,
      page: 0,
      totalPages: 1,
      pageSize,
      startRowNumber: 1,
      colLetters: [],
      colWidths: [],
      merges: [],
      rows: [],
    };
  }

  const activeSheet =
    options.sheet && wb.sheets.has(options.sheet) ? options.sheet : sheetNames[0];
  const sheet = wb.sheets.get(activeSheet);

  if (!sheet || sheet.totalRows === 0 || sheet.totalCols === 0) {
    return {
      kind: "excel",
      sheetNames,
      activeSheet,
      totalRows: 0,
      totalCols: 0,
      page: 0,
      totalPages: 1,
      pageSize,
      startRowNumber: 1,
      colLetters: [],
      colWidths: [],
      merges: [],
      rows: [],
    };
  }

  // Cap rows per page by total cell budget so wide tables never explode payload size
  const effectivePageSize = Math.max(
    10,
    Math.min(pageSize, Math.floor(MAX_CELLS_PER_PAGE / Math.max(1, sheet.totalCols)))
  );
  const totalPages = Math.max(1, Math.ceil(sheet.totalRows / effectivePageSize));
  const rawPage = Number(options.page);
  const page = Number.isInteger(rawPage) ? Math.max(0, Math.min(totalPages - 1, rawPage)) : 0;

  const startR = page * effectivePageSize;
  const endR = Math.min(sheet.totalRows - 1, startR + effectivePageSize - 1);
  const endC = sheet.totalCols - 1;

  const pageRows = sheet.rows.slice(startR, endR + 1);

  // Clip merged cell rectangles strictly to [startR..endR, 0..endC]
  const merges = [];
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

  const colLetters = [];
  for (let c = 0; c < sheet.totalCols; c++) colLetters.push(encodeCol(c));

  return {
    kind: "excel",
    sheetNames,
    activeSheet,
    totalRows: sheet.totalRows,
    totalCols: sheet.totalCols,
    page,
    totalPages,
    pageSize: effectivePageSize,
    startRowNumber: startR + 1,
    colLetters,
    colWidths: sheet.colWidths,
    merges,
    rows: pageRows,
  };
}

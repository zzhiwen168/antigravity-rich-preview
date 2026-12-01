import fs from "node:fs";
import path from "node:path";
import XLSX from "xlsx";

const DEFAULT_PAGE_SIZE = 300;
const MAX_COLS = 200;

function decodeTextSmart(buffer) {
  // Strip UTF-8 BOM if present
  if (buffer.length >= 3 && buffer[0] === 0xef && buffer[1] === 0xbb && buffer[2] === 0xbf) {
    return buffer.slice(3).toString("utf8");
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

export function renderSpreadsheet(filePath, options = {}) {
  const ext = path.extname(filePath).toLowerCase();
  const buf = fs.readFileSync(filePath);
  let wb;

  if (ext === ".csv" || ext === ".tsv") {
    const text = decodeTextSmart(buf);
    wb = XLSX.read(text, {
      type: "string",
      FS: ext === ".tsv" ? "\t" : undefined,
      cellDates: true,
    });
  } else {
    wb = XLSX.read(buf, {
      type: "buffer",
      cellFormula: true,
      cellDates: true,
      cellNF: true,
    });
  }

  const sheetNames = wb.SheetNames || [];
  if (sheetNames.length === 0) {
    return {
      kind: "excel",
      sheetNames: [],
      activeSheet: "",
      totalRows: 0,
      totalCols: 0,
      page: 0,
      pageSize: DEFAULT_PAGE_SIZE,
      rows: [],
      merges: [],
      colWidths: [],
    };
  }

  const requestedSheet = options.sheet;
  const activeSheet =
    requestedSheet && sheetNames.includes(requestedSheet) ? requestedSheet : sheetNames[0];
  const ws = wb.Sheets[activeSheet];
  const ref = ws["!ref"];

  if (!ref) {
    return {
      kind: "excel",
      sheetNames,
      activeSheet,
      totalRows: 0,
      totalCols: 0,
      page: 0,
      pageSize: DEFAULT_PAGE_SIZE,
      rows: [],
      merges: [],
      colWidths: [],
    };
  }

  const range = XLSX.utils.decode_range(ref);
  const totalRows = range.e.r - range.s.r + 1;
  const totalCols = Math.min(MAX_COLS, range.e.c - range.s.c + 1);
  const pageSize = Math.max(50, Math.min(1000, Number(options.pageSize) || DEFAULT_PAGE_SIZE));
  const totalPages = Math.max(1, Math.ceil(totalRows / pageSize));
  const page = Math.max(0, Math.min(totalPages - 1, Number(options.page) || 0));

  const startR = range.s.r + page * pageSize;
  const endR = Math.min(range.e.r, startR + pageSize - 1);
  const startC = range.s.c;
  const endC = startC + totalCols - 1;

  const rows = [];
  for (let r = startR; r <= endR; r++) {
    const rowCells = [];
    for (let c = startC; c <= endC; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (!cell) {
        rowCells.push(null);
        continue;
      }
      let text = "";
      if (typeof cell.w === "string") {
        text = cell.w;
      } else if (cell.v instanceof Date) {
        text = cell.v.toISOString().slice(0, 19).replace("T", " ");
      } else if (cell.v !== undefined && cell.v !== null) {
        text = String(cell.v);
      }
      rowCells.push({
        t: cell.t || "s",
        w: text,
        f: cell.f ? `=${cell.f}` : undefined,
      });
    }
    rows.push({
      rowNumber: r + 1,
      cells: rowCells,
    });
  }

  const merges = (ws["!merges"] || [])
    .filter((m) => m.e.r >= startR && m.s.r <= endR && m.s.c <= endC)
    .map((m) => ({
      s: { r: Math.max(m.s.r, startR) - startR, c: m.s.c - startC },
      e: { r: Math.min(m.e.r, endR) - startR, c: Math.min(m.e.c, endC) - startC },
    }));

  const rawCols = ws["!cols"] || [];
  const colWidths = [];
  for (let i = 0; i < totalCols; i++) {
    const colMeta = rawCols[startC + i];
    const px = colMeta?.wpx || (colMeta?.wch ? Math.round(colMeta.wch * 8.2 + 16) : 110);
    colWidths.push(Math.max(56, Math.min(360, px)));
  }

  const colLetters = [];
  for (let c = startC; c <= endC; c++) {
    colLetters.push(XLSX.utils.encode_col(c));
  }

  return {
    kind: "excel",
    sheetNames,
    activeSheet,
    totalRows,
    totalCols,
    page,
    totalPages,
    pageSize,
    startRowNumber: startR + 1,
    colLetters,
    colWidths,
    merges,
    rows,
  };
}

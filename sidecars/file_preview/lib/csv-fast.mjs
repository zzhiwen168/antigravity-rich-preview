// Isomorphic high-speed RFC-4180 CSV/TSV parser & query engine (works in both Node.js & Browser)

export const DEFAULT_CSV_PAGE_SIZE = 50;
export const MAX_CSV_COLS = 200;
const MAX_CELLS_PER_PAGE = 25000;

export function encodeColLetter(colZeroBased) {
  let n = colZeroBased + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function decodeBytesSmart(bytes) {
  if (!bytes || bytes.length === 0) return "";
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);

  // UTF-8 BOM
  if (u8.length >= 3 && u8[0] === 0xef && u8[1] === 0xbb && u8[2] === 0xbf) {
    return new TextDecoder("utf-8").decode(u8.subarray(3));
  }
  // UTF-16LE BOM
  if (u8.length >= 2 && u8[0] === 0xff && u8[1] === 0xfe) {
    try {
      return new TextDecoder("utf-16le").decode(u8.subarray(2));
    } catch {
      // fall through
    }
  }
  // UTF-16BE BOM
  if (u8.length >= 2 && u8[0] === 0xfe && u8[1] === 0xff) {
    try {
      return new TextDecoder("utf-16be").decode(u8.subarray(2));
    } catch {
      // fall through
    }
  }
  // Try strict UTF-8 first, then GB18030 (Windows Excel / WPS Chinese CSVs)
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(u8);
  } catch {
    try {
      return new TextDecoder("gb18030").decode(u8);
    } catch {
      return new TextDecoder("utf-8", { fatal: false }).decode(u8);
    }
  }
}

export function detectDelimiter(text, ext = ".csv") {
  if (ext === ".tsv") return "\t";
  if (!text) return ",";

  const sample = text.slice(0, 16384);
  const lines = [];
  let inQuotes = false;
  let start = 0;
  for (let i = 0; i < sample.length && lines.length < 15; i++) {
    const ch = sample.charCodeAt(i);
    if (ch === 34) {
      inQuotes = !inQuotes;
    } else if (!inQuotes && (ch === 10 || ch === 13)) {
      const line = sample.slice(start, i);
      if (line.trim()) lines.push(line);
      if (ch === 13 && sample.charCodeAt(i + 1) === 10) i++;
      start = i + 1;
    }
  }
  if (lines.length < 15 && start < sample.length) {
    const tail = sample.slice(start);
    if (tail.trim()) lines.push(tail);
  }
  if (lines.length === 0) return ",";

  const candidates = [",", "\t", ";", "|"];
  let bestDelim = ",";
  let bestScore = -1;

  for (const d of candidates) {
    const dCode = d.charCodeAt(0);
    const counts = [];
    for (const line of lines) {
      let q = false;
      let count = 0;
      for (let i = 0; i < line.length; i++) {
        const c = line.charCodeAt(i);
        if (c === 34) q = !q;
        else if (!q && c === dCode) count++;
      }
      counts.push(count);
    }
    const nonZero = counts.filter((c) => c > 0);
    if (nonZero.length === 0) continue;
    const first = counts[0];
    const consistent = counts.filter((c) => c === first && c > 0).length;
    const avg = nonZero.reduce((a, b) => a + b, 0) / counts.length;
    // Favor consistent column counts across lines; slight preference for comma on exact ties
    const score = consistent * 10 + Math.min(avg, 20) + (d === "," ? 0.5 : 0);
    if (score > bestScore) {
      bestScore = score;
      bestDelim = d;
    }
  }

  return bestDelim;
}

export function parseNumericSortValue(str) {
  if (str === null || str === undefined) return NaN;
  const s = String(str).trim();
  if (!s || s.length > 32) return NaN;
  // Fast reject if first char can't start a number/sign/currency
  const c0 = s.charCodeAt(0);
  if (
    !(
      (c0 >= 48 && c0 <= 57) ||
      c0 === 45 ||
      c0 === 43 ||
      c0 === 36 ||
      c0 === 165 ||
      c0 === 8364 ||
      c0 === 163 ||
      c0 === 65509
    )
  ) {
    return NaN;
  }
  const cleaned = s.replace(/^[¥￥$€£+]/, "").replace(/,/g, "").replace(/%$/, "");
  if (!/^-?\d+(?:\.\d+)?$/.test(cleaned)) return NaN;
  return Number(cleaned);
}

export function classifyCellText(raw) {
  if (raw === null || raw === undefined || raw === "") {
    return { t: "s", w: "" };
  }
  const str = String(raw);
  const trimmed = str.trim();
  if (!trimmed) return { t: "s", w: str };
  if (trimmed === "TRUE" || trimmed === "FALSE" || trimmed === "true" || trimmed === "false") {
    return { t: "b", w: trimmed.toUpperCase() };
  }
  if (!Number.isNaN(parseNumericSortValue(trimmed))) {
    return { t: "n", w: str };
  }
  return { t: "s", w: str };
}

function estimateDisplayChars(str) {
  if (!str) return 0;
  const s = String(str);
  let len = 0;
  const limit = Math.min(s.length, 64);
  for (let i = 0; i < limit; i++) {
    const code = s.charCodeAt(i);
    if (code === 10 || code === 13) break;
    len += code > 255 ? 1.85 : 1;
  }
  return len;
}

export function computeColumnWidthsFromRawRows(rawRows, totalCols) {
  const sampleLimit = Math.min(rawRows.length, 48);
  const widths = new Array(totalCols);
  for (let c = 0; c < totalCols; c++) {
    let maxChars = 6;
    for (let r = 0; r < sampleLimit; r++) {
      const val = rawRows[r]?.[c];
      if (!val) continue;
      const chars = estimateDisplayChars(val);
      if (chars > maxChars) maxChars = chars;
    }
    const px = Math.round(maxChars * 7.6 + 30);
    widths[c] = Math.max(96, Math.min(250, px));
  }
  return widths;
}

// High-speed slice-based RFC-4180 parser (zero char-by-char string concat, zero per-cell object alloc)
export function parseDelimitedFast(text, delimiter = ",", maxCols = MAX_CSV_COLS) {
  if (!text) {
    return { rows: [], totalRows: 0, totalCols: 0, delimiter, colWidths: [] };
  }
  const delimCode = delimiter.charCodeAt(0);
  const len = text.length;
  const rows = [];
  let row = [];
  let maxObservedCols = 0;
  let i = 0;

  while (i < len) {
    let val;
    if (text.charCodeAt(i) === 34) {
      // Quoted field
      i++;
      let start = i;
      let parts = null;
      while (i < len) {
        const c = text.charCodeAt(i);
        if (c === 34) {
          if (i + 1 < len && text.charCodeAt(i + 1) === 34) {
            if (!parts) parts = [];
            parts.push(text.slice(start, i), '"');
            i += 2;
            start = i;
          } else {
            const tail = text.slice(start, i);
            val = parts ? (parts.push(tail), parts.join("")) : tail;
            i++;
            break;
          }
        } else {
          i++;
        }
      }
      if (val === undefined) {
        const tail = text.slice(start, i);
        val = parts ? (parts.push(tail), parts.join("")) : tail;
      }
      // Consume any trailing whitespace until delimiter or newline
      while (i < len) {
        const c = text.charCodeAt(i);
        if (c === delimCode || c === 10 || c === 13) break;
        i++;
      }
    } else {
      // Unquoted field — fast slice scan
      const start = i;
      while (i < len) {
        const c = text.charCodeAt(i);
        if (c === delimCode || c === 10 || c === 13) break;
        i++;
      }
      val = text.slice(start, i);
    }

    if (row.length < maxCols) {
      row.push(val);
    }

    if (i < len && text.charCodeAt(i) === delimCode) {
      i++;
      if (i === len && row.length < maxCols) {
        row.push("");
      }
    } else {
      if (i < len && text.charCodeAt(i) === 13 && text.charCodeAt(i + 1) === 10) {
        i += 2;
      } else if (i < len) {
        i++;
      }
      if (row.length > 1 || (row.length === 1 && row[0] !== "")) {
        rows.push(row);
        if (row.length > maxObservedCols) maxObservedCols = row.length;
      }
      row = [];
    }
  }

  if (row.length > 0 && (row.length > 1 || row[0] !== "")) {
    rows.push(row);
    if (row.length > maxObservedCols) maxObservedCols = row.length;
  }

  const totalCols = Math.min(maxCols, maxObservedCols);
  const colWidths = computeColumnWidthsFromRawRows(rows, totalCols);

  return {
    rows,
    totalRows: rows.length,
    totalCols,
    delimiter,
    colWidths,
  };
}

export function queryDelimitedPage(parsed, options = {}) {
  const {
    sheetName = "CSV",
    page: rawPage = 0,
    pageSize: rawPageSize = DEFAULT_CSV_PAGE_SIZE,
    hasHeader = true,
    search = "",
    sortCol = -1,
    sortDir = "none", // "none" | "asc" | "desc"
  } = options;

  const reqPageSize = Number.isInteger(Number(rawPageSize))
    ? Number(rawPageSize)
    : DEFAULT_CSV_PAGE_SIZE;
  const clampedPageSize = Math.max(20, Math.min(300, reqPageSize));
  const totalCols = parsed.totalCols || 0;
  const colLetters = [];
  for (let c = 0; c < totalCols; c++) colLetters.push(encodeColLetter(c));

  if (!parsed || parsed.totalRows === 0 || totalCols === 0) {
    return {
      kind: "excel",
      isDelimited: true,
      delimiter: parsed?.delimiter || ",",
      sheetNames: [sheetName],
      activeSheet: sheetName,
      hasHeader: Boolean(hasHeader),
      headers: [],
      totalRows: 0,
      matchedRows: 0,
      totalCols: 0,
      page: 0,
      totalPages: 1,
      pageSize: clampedPageSize,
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

  const useHeader = Boolean(hasHeader) && parsed.totalRows >= 1;
  const headerRaw = useHeader ? parsed.rows[0] : [];
  const headers = [];
  if (useHeader) {
    for (let c = 0; c < totalCols; c++) {
      headers.push(headerRaw[c] !== undefined ? String(headerRaw[c]) : "");
    }
  }

  const dataStartIdx = useHeader ? 1 : 0;
  const totalDataRows = Math.max(0, parsed.totalRows - dataStartIdx);
  const kw = String(search || "").trim().toLowerCase();

  // Build row index list (avoids copying row arrays!)
  let indices = [];
  if (kw) {
    for (let r = dataStartIdx; r < parsed.totalRows; r++) {
      const cols = parsed.rows[r];
      for (let c = 0; c < cols.length; c++) {
        if (cols[c] && cols[c].toLowerCase().includes(kw)) {
          indices.push(r);
          break;
        }
      }
    }
  } else {
    indices = new Array(totalDataRows);
    for (let k = 0; k < totalDataRows; k++) indices[k] = dataStartIdx + k;
  }

  // Optional numeric-aware column sorting
  const validSortCol =
    Number.isInteger(Number(sortCol)) && Number(sortCol) >= 0 && Number(sortCol) < totalCols
      ? Number(sortCol)
      : -1;
  const dir = sortDir === "asc" || sortDir === "desc" ? sortDir : "none";
  if (validSortCol >= 0 && dir !== "none" && indices.length > 1) {
    const mult = dir === "asc" ? 1 : -1;
    const rowsRef = parsed.rows;
    indices.sort((ia, ib) => {
      const a = rowsRef[ia][validSortCol] ?? "";
      const b = rowsRef[ib][validSortCol] ?? "";
      if (a === b) return ia - ib;
      if (a === "") return 1;
      if (b === "") return -1;
      const na = parseNumericSortValue(a);
      const nb = parseNumericSortValue(b);
      if (!Number.isNaN(na) && !Number.isNaN(nb)) {
        return na === nb ? ia - ib : (na - nb) * mult;
      }
      return a.localeCompare(b, "zh-CN", { numeric: true }) * mult;
    });
  }

  const matchedRows = indices.length;
  const effectivePageSize = Math.max(
    10,
    Math.min(clampedPageSize, Math.floor(MAX_CELLS_PER_PAGE / Math.max(1, totalCols)))
  );
  const totalPages = Math.max(1, Math.ceil(matchedRows / effectivePageSize));
  const parsedPage = Number(rawPage);
  const page = Number.isInteger(parsedPage) ? Math.max(0, Math.min(totalPages - 1, parsedPage)) : 0;

  const startOffset = page * effectivePageSize;
  const endOffset = Math.min(matchedRows, startOffset + effectivePageSize);

  // Format ONLY the visible page's cells (50 rows -> < 0.5 ms!)
  const pageRows = [];
  for (let k = startOffset; k < endOffset; k++) {
    const origIdx = indices[k];
    const rawRow = parsed.rows[origIdx];
    const cells = new Array(totalCols);
    for (let c = 0; c < totalCols; c++) {
      cells[c] = classifyCellText(rawRow[c] ?? "");
    }
    pageRows.push({
      rowNumber: origIdx + 1,
      cells,
    });
  }

  return {
    kind: "excel",
    isDelimited: true,
    delimiter: parsed.delimiter,
    sheetNames: [sheetName],
    activeSheet: sheetName,
    hasHeader: useHeader,
    headers,
    totalRows: totalDataRows,
    matchedRows,
    totalCols,
    page,
    totalPages,
    pageSize: effectivePageSize,
    startRowNumber: pageRows.length > 0 ? pageRows[0].rowNumber : 1,
    colLetters,
    colWidths: parsed.colWidths,
    merges: [],
    rows: pageRows,
    sortCol: dir === "none" ? -1 : validSortCol,
    sortDir: dir,
    search: kw ? String(search) : "",
  };
}

import path from "node:path";
import zlib from "node:zlib";
import { SaxesParser } from "saxes";

const MAX_REPACKED_ZIP_BYTES = 64 * 1024 * 1024;
const MAX_ZIP_ENTRIES = 2500;
const MAX_ENTRY_INFLATED_BYTES = 128 * 1024 * 1024;
const MAX_TOTAL_INFLATED_BYTES = 250 * 1024 * 1024;
const MAX_METADATA_XML_BYTES = 4 * 1024 * 1024;
const MAX_WORKSHEETS = 100;
const MAX_WORKSHEET_ROWS = 500_000;
const MAX_TOTAL_ROWS = 1_000_000;
const MAX_WORKSHEET_COLS = 16_384;
const MAX_TOTAL_EXPANDED_COLS = 100_000;
const MAX_TOTAL_CELLS = 3_000_000;
const MAX_MERGE_RANGE_CELLS = 50_000;
const MAX_TOTAL_MERGED_CELLS = 200_000;
const MAX_MERGE_COUNT = 5_000;
const MAX_SHARED_STRINGS = 1_000_000;
const MAX_XML_NESTING_DEPTH = 256;
const OPC_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const OPC_CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

const NON_CELL_REL_TYPE_RE =
  /\/(?:drawing|vmlDrawing|comments|threadedComment|chart|control|oleObject|image|activeXControl|customProperty)$/i;
const EXTRA_FALLBACK_REL_TYPE_RE = /\/(?:table|theme|calcChain)$/i;
const BASE_IGNORE_NODES = [
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "picture",
  "controls",
  "oleObjects",
  "extLst",
  "dataValidations",
  "conditionalFormatting",
];
const FALLBACK_IGNORE_NODES = [...BASE_IGNORE_NODES, "tableParts"];

const CRC32_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[i] = c >>> 0;
  }
  return t;
})();

function crc32Update(crc, buf) {
  let c = crc >>> 0;
  for (let i = 0; i < buf.length; i++) {
    c = CRC32_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return c >>> 0;
}

function crc32Buf(buf) {
  return (crc32Update(0xffffffff, buf) ^ 0xffffffff) >>> 0;
}

const STRICT_UTF8_NAME_DECODER = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });

// Rejects ANY non-canonical ZIP member name (UTF-8 BOM, backslashes, leading slash, repeated slashes,
// `.` or `..` segments, control chars, invalid UTF-8, or non-empty dir entries) so JSZip >=3.8 utils.resolve(name) === name!
function validateCanonicalZipMemberName(nameBuf, { compSize, uncompSize }) {
  if (nameBuf.length >= 3 && nameBuf[0] === 0xef && nameBuf[1] === 0xbb && nameBuf[2] === 0xbf) {
    throw new Error("表格压缩包条目路径包含非法 UTF-8 BOM 前缀，已拒绝解析。");
  }
  let name;
  try {
    name = STRICT_UTF8_NAME_DECODER.decode(nameBuf);
  } catch {
    throw new Error("表格压缩包包含非法 UTF-8 编码的条目路径，已拒绝解析。");
  }
  if (!name || /[\x00-\x1f\x7f\ufeff]/.test(name)) {
    throw new Error("表格压缩包包含空路径、BOM 或控制字符路径，已拒绝解析。");
  }
  if (name.includes("\\") || name.startsWith("/") || name.includes("//")) {
    throw new Error(`表格压缩包包含非规范路径分隔符（${name}），已拒绝解析。`);
  }
  const isTrailingSlash = name.endsWith("/");
  const trimmed = isTrailingSlash ? name.slice(0, -1) : name;
  if (!trimmed) {
    throw new Error("表格压缩包包含非法根目录条目，已拒绝解析。");
  }
  for (const seg of trimmed.split("/")) {
    if (!seg || seg === "." || seg === "..") {
      throw new Error(`表格压缩包包含非规范路径段（${name}），已拒绝解析。`);
    }
  }
  if (isTrailingSlash && (compSize !== 0 || uncompSize !== 0)) {
    throw new Error(`表格压缩包目录条目包含非空载荷（${name}），已拒绝解析。`);
  }
  return {
    name,
    canonicalNameBuf: Buffer.from(name, "utf8"),
    norm: trimmed.toLowerCase(),
    isDir: isTrailingSlash,
  };
}

// Exact CASE-SENSITIVE OOXML table-preview allowlist matching ExcelJS 4.4.0's case-sensitive xlsx.js dispatch!
function isAllowedTablePreviewEntry(name, stripExtraNonCellParts) {
  if (
    name === "[Content_Types].xml" ||
    name === "_rels/.rels" ||
    name === "xl/workbook.xml" ||
    name === "xl/_rels/workbook.xml.rels" ||
    name === "xl/sharedStrings.xml" ||
    name === "xl/styles.xml" ||
    /^xl\/worksheets\/sheet\d+\.xml$/.test(name) ||
    /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(name)
  ) {
    return true;
  }
  if (!stripExtraNonCellParts) {
    if (
      /^xl\/tables\/table\d+\.xml$/.test(name) ||
      /^xl\/theme\/theme\d+\.xml$/.test(name) ||
      name === "xl/calcChain.xml"
    ) {
      return true;
    }
  }
  return false;
}

function isMetadataEntryName(name) {
  return (
    name === "[Content_Types].xml" ||
    name === "_rels/.rels" ||
    name === "xl/workbook.xml" ||
    name === "xl/_rels/workbook.xml.rels" ||
    /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(name)
  );
}

function normalizeZipPath(name) {
  return String(name || "")
    .replace(/\\/g, "/")
    .replace(/^\/+/, "")
    .toLowerCase();
}

function resolveOpcTarget(relsEntryPath, target) {
  const raw = String(target || "").trim().replace(/\\/g, "/");
  if (!raw) return "";
  if (raw.startsWith("/")) {
    return path.posix.normalize(raw).replace(/^\/+/, "").toLowerCase();
  }
  const normRels = normalizeZipPath(relsEntryPath);
  const relsDir = path.posix.dirname(normRels);
  const baseDir = path.posix.basename(relsDir) === "_rels" ? path.posix.dirname(relsDir) : relsDir;
  const joined = baseDir && baseDir !== "." ? path.posix.join(baseDir, raw) : raw;
  return path.posix.normalize(joined).replace(/^\/+/, "").toLowerCase();
}

function parseZipDirectoryEntries(buf, { maxEntries = MAX_ZIP_ENTRIES } = {}) {
  if (!Buffer.isBuffer(buf) || buf.length < 22) {
    throw new Error("无法解析该表格文件：不是有效的 .xlsx ZIP 压缩包。");
  }
  let eocd = -1;
  const minEocd = Math.max(0, buf.length - 65557);
  for (let i = buf.length - 22; i >= minEocd; i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      const commentLen = buf.readUInt16LE(i + 20);
      if (i + 22 + commentLen === buf.length) {
        eocd = i;
        break;
      }
    }
  }
  if (eocd < 0) {
    throw new Error("无法解析该表格文件：缺少 ZIP 目录尾（文件可能已损坏或加密）。");
  }
  const diskNum = buf.readUInt16LE(eocd + 4);
  const cdDisk = buf.readUInt16LE(eocd + 6);
  const diskEntries = buf.readUInt16LE(eocd + 8);
  const totalEntries = buf.readUInt16LE(eocd + 10);
  const cdSize = buf.readUInt32LE(eocd + 12);
  const cdOff = buf.readUInt32LE(eocd + 16);
  if (diskNum !== 0 || cdDisk !== 0 || diskEntries !== totalEntries) {
    throw new Error("不支持多分卷或计数不一致的 .xlsx 压缩包。");
  }
  if (totalEntries === 0xffff || cdSize === 0xffffffff || cdOff === 0xffffffff) {
    throw new Error("不支持超过标准 ZIP 上限的 ZIP64 表格压缩包。");
  }
  if (totalEntries > maxEntries) {
    throw new Error(`表格压缩包条目数量（${totalEntries}）超过安全上限（${maxEntries}）。`);
  }
  if (cdOff + cdSize !== eocd) {
    throw new Error("表格压缩包中央目录与目录尾之间存在异常间隙或越界，已拒绝解析。");
  }

  const entries = [];
  let parsedTotal = 0;
  const seenNormNames = new Set();
  const localRanges = [];
  let p = cdOff;
  const cdEnd = cdOff + cdSize;
  while (p < cdEnd) {
    if (p + 46 > cdEnd || buf.readUInt32LE(p) !== 0x02014b50) {
      throw new Error("表格压缩包中央目录签名损坏。");
    }
    const flags = buf.readUInt16LE(p + 8);
    const method = buf.readUInt16LE(p + 10);
    const crc32 = buf.readUInt32LE(p + 16);
    const compSize = buf.readUInt32LE(p + 20);
    const uncompSize = buf.readUInt32LE(p + 24);
    const nameLen = buf.readUInt16LE(p + 28);
    const extraLen = buf.readUInt16LE(p + 30);
    const commentLen = buf.readUInt16LE(p + 32);
    const localOff = buf.readUInt32LE(p + 42);
    if (p + 46 + nameLen + extraLen + commentLen > cdEnd) {
      throw new Error("表格压缩包条目元信息越界。");
    }
    if (flags & 0x01) {
      throw new Error("该 .xlsx 文件已加密，暂不支持直接预览受密码保护的表格。");
    }
    if (method !== 0 && method !== 8) {
      throw new Error(`表格压缩包使用了不受支持的压缩算法（method=${method}）。`);
    }
    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOff === 0xffffffff) {
      throw new Error("表格压缩包包含超出安全限制的 ZIP64 条目。");
    }
    const nameBuf = buf.subarray(p + 46, p + 46 + nameLen);
    const { name, canonicalNameBuf, norm, isDir } = validateCanonicalZipMemberName(nameBuf, { compSize, uncompSize });
    if (seenNormNames.has(norm)) {
      throw new Error(`表格压缩包包含重复条目名（${name}），已拒绝解析。`);
    }
    seenNormNames.add(norm);

    if (localOff + 30 > cdOff || buf.readUInt32LE(localOff) !== 0x04034b50) {
      throw new Error("表格压缩包本地文件头损坏。");
    }
    const localNameLen = buf.readUInt16LE(localOff + 26);
    const localExtraLen = buf.readUInt16LE(localOff + 28);
    const dataStart = localOff + 30 + localNameLen + localExtraLen;
    const dataEnd = dataStart + compSize;
    if (dataEnd > cdOff) {
      throw new Error("表格压缩包条目数据区越界。");
    }
    localRanges.push({ start: localOff, end: dataEnd });
    parsedTotal++;
    if (parsedTotal > maxEntries) {
      throw new Error(`表格压缩包条目数量超过安全上限（${maxEntries}）。`);
    }
    if (!isDir) {
      entries.push({
        name,
        norm,
        nameBuf: canonicalNameBuf,
        flags: flags & ~0x08,
        method,
        crc32,
        compSize,
        uncompSize,
        compSlice: buf.subarray(dataStart, dataEnd),
      });
    }
    p += 46 + nameLen + extraLen + commentLen;
  }

  if (parsedTotal !== totalEntries) {
    throw new Error(`表格压缩包目录条目数（${parsedTotal}）与目录尾声明（${totalEntries}）不一致，已拒绝解析。`);
  }
  localRanges.sort((a, b) => a.start - b.start || a.end - b.end);
  for (let i = 1; i < localRanges.length; i++) {
    if (localRanges[i].start < localRanges[i - 1].end) {
      throw new Error("表格压缩包存在重叠或别名的本地数据区，已拒绝解析。");
    }
  }
  return entries;
}

function parseStrictPosInt(raw) {
  const s = String(raw ?? "").trim();
  if (!/^\d+$/.test(s)) return null;
  const n = Number(s);
  return Number.isSafeInteger(n) && n >= 1 ? n : null;
}

function decodeStrictCellCoords1Based(ref) {
  const m = String(ref || "").trim().match(/^\$?([A-Z]{1,3})\$?(\d{1,7})$/i);
  if (!m) return null;
  const letters = m[1].toUpperCase();
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    col = col * 26 + (letters.charCodeAt(i) - 64);
  }
  const row = Number(m[2]);
  if (col < 1 || col > MAX_WORKSHEET_COLS || row < 1 || row > MAX_WORKSHEET_ROWS) return null;
  return { row, col };
}

function getUnprefixedAttrValue(tag, localName) {
  const attr = tag.attributes[localName];
  return attr && attr.prefix === "" ? attr.value : null;
}

function assertAllowedXmlEncoding(encoding) {
  if (encoding && !/^(?:utf-?8|us-ascii|ascii)$/i.test(String(encoding).trim())) {
    throw new Error(`表格 XML 声明了不受支持的编码（${encoding}），已拒绝解析。`);
  }
}

// W3C XML 1.0 + Namespaces 1.0 streaming validator (saxes@5.0.1 — identical parser engine to ExcelJS 4.4.0!):
// Enforces fatal UTF-8, zero UTF-16 BOM/NUL, UTF-8/ASCII XML declaration, zero DTD/ENTITY, valid XML Names,
// attribute uniqueness, single root, zero outer text/CDATA, depth <= 256, AND pre-ExcelJS model budgets!
function createSaxesStreamValidator(mode, budget) {
  const isAuxiliary = mode === "auxiliary";
  const decoder = new TextDecoder("utf-8", { fatal: true });
  const parser = new SaxesParser({ xmlns: true, position: false });
  let firstTwo = [];
  let depth = 0;
  let sheetRows = 0;
  let sheetMaxCol = 0;

  parser.on("error", (err) => {
    const out = new Error(`表格 XML 格式不符合规范：${err?.message || err}`);
    if (isAuxiliary) out.auxiliaryXmlError = true;
    throw out;
  });
  parser.on("doctype", () => {
    throw new Error("表格 XML 包含被禁止的 DTD/ENTITY 声明，已拒绝解析。");
  });
  parser.on("xmldecl", (decl) => {
    assertAllowedXmlEncoding(decl?.encoding);
  });
  parser.on("opentag", (tag) => {
    depth++;
    if (depth > MAX_XML_NESTING_DEPTH) {
      throw new Error(`表格 XML 嵌套深度超过安全上限（${MAX_XML_NESTING_DEPTH}），已拒绝解析。`);
    }
    if (mode === "sharedStrings") {
      if (tag.local === "si") {
        budget.sharedStrings++;
        if (budget.sharedStrings > MAX_SHARED_STRINGS) {
          throw new Error(`表格共享字符串数量超过安全上限（${MAX_SHARED_STRINGS}），已拒绝解析。`);
        }
      }
      return;
    }
    if (mode !== "worksheet") return;

    if (tag.local === "c") {
      budget.totalCells++;
      if (budget.totalCells > MAX_TOTAL_CELLS) {
        throw new Error(`表格单元格总数超过安全上限（${MAX_TOTAL_CELLS}），已拒绝解析。`);
      }
      const refVal = getUnprefixedAttrValue(tag, "r");
      if (refVal !== null && !decodeStrictCellCoords1Based(refVal)) {
        throw new Error(`工作表单元格坐标（${refVal}）越界或无效，已拒绝解析。`);
      }
      return;
    }

    if (tag.local === "row") {
      sheetRows++;
      budget.totalRows++;
      if (sheetRows > MAX_WORKSHEET_ROWS) {
        throw new Error(`工作表行数超过安全上限（${MAX_WORKSHEET_ROWS}），已拒绝解析。`);
      }
      if (budget.totalRows > budget.maxTotalRows) {
        throw new Error(`工作簿总行数超过安全上限（${budget.maxTotalRows}），已拒绝解析。`);
      }
      const rVal = getUnprefixedAttrValue(tag, "r");
      if (rVal !== null) {
        const rNum = parseStrictPosInt(rVal);
        if (!rNum || rNum > MAX_WORKSHEET_ROWS) {
          throw new Error(`工作表行号（${rVal}）超出安全上限（${MAX_WORKSHEET_ROWS}），已拒绝解析。`);
        }
      }
      return;
    }

    if (tag.local === "col") {
      const minRaw = getUnprefixedAttrValue(tag, "min");
      const maxRaw = getUnprefixedAttrValue(tag, "max");
      const minCol = parseStrictPosInt(minRaw);
      const maxCol = parseStrictPosInt(maxRaw);
      if (!minCol || !maxCol || maxCol < minCol || maxCol > MAX_WORKSHEET_COLS) {
        throw new Error(`工作表列范围（min=${minRaw}, max=${maxRaw}）超出安全上限，已拒绝解析。`);
      }
      if (maxCol > sheetMaxCol) sheetMaxCol = maxCol;
      if (budget.totalExpandedCols + sheetMaxCol > MAX_TOTAL_EXPANDED_COLS) {
        throw new Error(`工作表列定义展开总数超过安全上限（${MAX_TOTAL_EXPANDED_COLS}），已拒绝解析。`);
      }
      return;
    }

    if (tag.local === "mergeCell") {
      budget.mergeCount++;
      if (budget.mergeCount > MAX_MERGE_COUNT) {
        throw new Error(`工作簿合并单元格条目数超过安全上限（${MAX_MERGE_COUNT}），已拒绝解析。`);
      }
      const refVal = getUnprefixedAttrValue(tag, "ref") || "";
      const parts = refVal.trim().split(":");
      if (parts.length < 1 || parts.length > 2) {
        throw new Error(`工作表合并单元格范围无效（${refVal}），已拒绝解析。`);
      }
      const a = decodeStrictCellCoords1Based(parts[0]);
      const b = parts.length === 2 ? decodeStrictCellCoords1Based(parts[1]) : a;
      if (!a || !b) {
        throw new Error(`工作表合并单元格范围越界或无效（${refVal}），已拒绝解析。`);
      }
      const area = (Math.abs(b.row - a.row) + 1) * (Math.abs(b.col - a.col) + 1);
      if (area > MAX_MERGE_RANGE_CELLS) {
        throw new Error(`单个合并单元格范围过大（${refVal}，${area} 格 > ${MAX_MERGE_RANGE_CELLS}），已拒绝解析。`);
      }
      budget.totalMergedCells += area;
      if (budget.totalMergedCells > MAX_TOTAL_MERGED_CELLS) {
        throw new Error(`工作簿合并单元格累计规模超过安全上限（${MAX_TOTAL_MERGED_CELLS}），已拒绝解析。`);
      }
    }
  });
  parser.on("closetag", () => {
    depth--;
  });

  return {
    pushChunk(bufChunk) {
      if (!bufChunk || bufChunk.length === 0) return;
      if (firstTwo.length < 2) {
        for (let k = 0; k < bufChunk.length && firstTwo.length < 2; k++) firstTwo.push(bufChunk[k]);
        if (
          firstTwo.length === 2 &&
          ((firstTwo[0] === 0xff && firstTwo[1] === 0xfe) || (firstTwo[0] === 0xfe && firstTwo[1] === 0xff))
        ) {
          throw new Error("表格 XML 使用了不受支持的非 UTF-8 编码（UTF-16 BOM），已拒绝解析。");
        }
      }
      if (bufChunk.includes(0x00)) {
        throw new Error("表格 XML 包含非法 NUL 字节或非 UTF-8 编码，已拒绝解析。");
      }
      let decoded;
      try {
        decoded = decoder.decode(bufChunk, { stream: true });
      } catch {
        throw new Error("表格 XML 包含非法 UTF-8 字节序列，已拒绝解析。");
      }
      if (decoded) parser.write(decoded);
    },
    finish() {
      let tail;
      try {
        tail = decoder.decode();
      } catch {
        throw new Error("表格 XML 尾部包含非法 UTF-8 字节序列，已拒绝解析。");
      }
      if (tail) parser.write(tail);
      parser.close();
      if (mode === "worksheet") {
        budget.totalExpandedCols += sheetMaxCol;
        if (budget.totalExpandedCols > MAX_TOTAL_EXPANDED_COLS) {
          throw new Error(`工作簿列定义展开总数超过安全上限（${MAX_TOTAL_EXPANDED_COLS}），已拒绝解析。`);
        }
      }
    },
  };
}

// Streams EVERY retained entry (~64 KiB buffer for BOTH STORE & DEFLATE, zero peak-RAM amplification!):
// enforces metadata cap BEFORE inspection, actual inflated size & declared reconciliation, CRC-32, and W3C XML validation.
function inspectEntryStreamAndBudget(entry, remainingTotalBudget, perEntryCap, xmlMode, budget) {
  const limit = Math.min(perEntryCap, remainingTotalBudget);
  if (entry.uncompSize > limit) {
    return Promise.reject(new Error("表格压缩包解压体积超过安全上限，已拒绝解析。"));
  }
  const validator = xmlMode ? createSaxesStreamValidator(xmlMode, budget) : null;

  if (entry.method === 0) {
    const actual = entry.compSlice.length;
    if (actual > limit) {
      return Promise.reject(new Error("表格压缩包实际解压体积超过安全上限，已拒绝解析。"));
    }
    if (actual !== entry.uncompSize) {
      return Promise.reject(new Error("表格压缩包条目实际解压大小与声明大小不一致，已拒绝解析。"));
    }
    try {
      let crc = 0xffffffff;
      const CHUNK = 64 * 1024;
      for (let off = 0; off < actual; off += CHUNK) {
        const slice = entry.compSlice.subarray(off, Math.min(actual, off + CHUNK));
        crc = crc32Update(crc, slice);
        if (validator) validator.pushChunk(slice);
      }
      if (((crc ^ 0xffffffff) >>> 0) !== (entry.crc32 >>> 0)) {
        throw new Error(`表格压缩包条目 CRC-32 校验失败（${entry.name}），已拒绝解析。`);
      }
      if (validator) validator.finish();
      return Promise.resolve(actual);
    } catch (err) {
      return Promise.reject(err);
    }
  }

  return new Promise((resolve, reject) => {
    const inf = zlib.createInflateRaw({ chunkSize: 64 * 1024 });
    let total = 0;
    let crc = 0xffffffff;
    let settled = false;
    const fail = (err) => {
      if (settled) return;
      settled = true;
      try {
        inf.destroy();
      } catch {
        // ignore
      }
      reject(err);
    };
    inf.on("data", (chunk) => {
      if (settled) return;
      total += chunk.length;
      if (total > limit) {
        fail(new Error("表格压缩包实际解压体积超过安全上限（检测到异常高压缩比或 ZIP 炸弹），已拒绝解析。"));
        return;
      }
      crc = crc32Update(crc, chunk);
      if (validator) {
        try {
          validator.pushChunk(chunk);
        } catch (err) {
          fail(err);
        }
      }
    });
    inf.on("error", (err) => fail(new Error(`表格压缩包解压校验失败：${err?.message || err}`)));
    inf.on("end", () => {
      if (settled) return;
      if (total !== entry.uncompSize) {
        fail(new Error("表格压缩包条目实际解压大小与声明大小不一致，已拒绝解析。"));
        return;
      }
      if (((crc ^ 0xffffffff) >>> 0) !== (entry.crc32 >>> 0)) {
        fail(new Error(`表格压缩包条目 CRC-32 校验失败（${entry.name}），已拒绝解析。`));
        return;
      }
      if (validator) {
        try {
          validator.finish();
        } catch (err) {
          fail(err);
          return;
        }
      }
      settled = true;
      resolve(total);
    });
    inf.end(entry.compSlice);
  });
}

function inflateMetadataText(entry, maxBytes = MAX_METADATA_XML_BYTES) {
  let rawBuf;
  if (entry.method === 0) {
    if (entry.compSlice.length > maxBytes) {
      throw new Error(`表格元数据 XML 超过安全大小限制（${Math.round(maxBytes / 1024 / 1024)} MB）。`);
    }
    rawBuf = entry.compSlice;
  } else {
    try {
      rawBuf = zlib.inflateRawSync(entry.compSlice, { maxOutputLength: maxBytes });
    } catch (err) {
      if (err?.code === "ERR_BUFFER_TOO_LARGE") {
        throw new Error(`表格元数据 XML 解压体积超过安全限制（${Math.round(maxBytes / 1024 / 1024)} MB）。`);
      }
      throw err;
    }
  }
  const text = new TextDecoder("utf-8", { fatal: true }).decode(rawBuf);
  return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
}

function escapeXmlAttr(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function escapeXmlText(str) {
  return String(str).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

// Root-verified, direct-child-scoped, post-rewrite saxes-validated OPC XML filter:
// - Requires exact expected OPC document root (e.g. <Relationships xmlns="..."> or <Types xmlns="...">)
// - Filters ONLY direct children (depth === 2) matching (expectedNsUri, targetChildLocal)
// - Re-validates any rewritten output with a fresh SaxesParser({ xmlns: true }) before repacking!
function filterOpcMetadataXml(xmlText, { expectedRootLocal, expectedNsUri, targetChildLocal, shouldDrop }) {
  const parser = new SaxesParser({ xmlns: true, position: false });
  const out = [];
  let depth = 0;
  let dropDepth = 0;
  let changed = false;
  let sawExpectedRoot = false;

  parser.on("error", (err) => {
    throw new Error(`表格元数据 XML 格式错误：${err?.message || err}`);
  });
  parser.on("doctype", () => {
    throw new Error("表格元数据 XML 包含被禁止的 DTD/ENTITY 声明，已拒绝解析。");
  });
  parser.on("xmldecl", (decl) => {
    assertAllowedXmlEncoding(decl?.encoding);
  });
  parser.on("opentag", (tag) => {
    depth++;
    if (depth > MAX_XML_NESTING_DEPTH) {
      throw new Error(`表格元数据 XML 嵌套深度超过安全上限（${MAX_XML_NESTING_DEPTH}），已拒绝解析。`);
    }
    if (depth === 1) {
      if (tag.local !== expectedRootLocal || tag.uri !== expectedNsUri) {
        throw new Error(`表格元数据 XML 根元素不符合 OPC 规范（期望 ${expectedRootLocal}，实际 ${tag.name}）。`);
      }
      sawExpectedRoot = true;
    }
    if (dropDepth > 0) return;

    if (depth === 2 && tag.local === targetChildLocal && tag.uri === expectedNsUri) {
      const unprefixed = new Map();
      for (const attr of Object.values(tag.attributes)) {
        if (attr.prefix === "" && attr.name !== "xmlns") {
          unprefixed.set(attr.local, attr.value);
        }
      }
      if (shouldDrop(unprefixed)) {
        dropDepth = depth;
        changed = true;
        return;
      }
    }

    let attrStr = "";
    for (const attr of Object.values(tag.attributes)) {
      attrStr += ` ${attr.name}="${escapeXmlAttr(attr.value)}"`;
    }
    out.push(tag.isSelfClosing ? `<${tag.name}${attrStr}/>` : `<${tag.name}${attrStr}>`);
  });
  parser.on("text", (txt) => {
    if (dropDepth === 0 && depth > 0) out.push(escapeXmlText(txt));
  });
  parser.on("cdata", (cd) => {
    if (dropDepth === 0 && depth > 0) out.push(`<![CDATA[${cd}]]>`);
  });
  parser.on("processinginstruction", (pi) => {
    if (dropDepth === 0 && depth > 0) out.push(pi.body ? `<?${pi.target} ${pi.body}?>` : `<?${pi.target}?>`);
  });
  parser.on("closetag", (tag) => {
    if (dropDepth > 0) {
      if (depth === dropDepth) dropDepth = 0;
    } else if (!tag.isSelfClosing) {
      out.push(`</${tag.name}>`);
    }
    depth--;
  });

  parser.write(xmlText).close();
  if (!sawExpectedRoot) {
    throw new Error(`表格元数据 XML 缺少必需根元素 ${expectedRootLocal}，已拒绝解析。`);
  }
  if (!changed) return { xml: xmlText, changed: false };

  const rebuilt = `<?xml version="1.0" encoding="UTF-8"?>\n${out.join("")}`;
  // Re-validate rewritten XML before repacking to guarantee well-formed, DTD-free OPC output!
  const verify = new SaxesParser({ xmlns: true, position: false });
  let verifiedRoot = false;
  let vDepth = 0;
  verify.on("error", (err) => {
    throw new Error(`重写的表格元数据 XML 校验失败：${err?.message || err}`);
  });
  verify.on("doctype", () => {
    throw new Error("重写的表格元数据 XML 包含非法 DTD，已拒绝。");
  });
  verify.on("opentag", (t) => {
    vDepth++;
    if (vDepth === 1 && t.local === expectedRootLocal && t.uri === expectedNsUri) verifiedRoot = true;
  });
  verify.on("closetag", () => {
    vDepth--;
  });
  verify.write(rebuilt).close();
  if (!verifiedRoot) {
    throw new Error("重写的表格元数据 XML 根元素校验失败，已拒绝。");
  }
  return { xml: rebuilt, changed: true };
}

function packRawZipEntries(entries, maxOutputBytes = MAX_REPACKED_ZIP_BYTES) {
  let projectedBytes = 22;
  for (const e of entries) {
    const nameLen = e.nameBuf.length;
    projectedBytes += 30 + nameLen + e.compSlice.length + 46 + nameLen;
    if (projectedBytes > maxOutputBytes) {
      throw new Error(`表格重打包体积超过安全上限（${Math.round(maxOutputBytes / 1024 / 1024)} MB）。`);
    }
  }
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  for (const e of entries) {
    const nameBuf = e.nameBuf;
    const dataBuf = e.compSlice;
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(e.flags & 0x0800, 6);
    local.writeUInt16LE(e.method, 8);
    local.writeUInt32LE(e.crc32 >>> 0, 14);
    local.writeUInt32LE(dataBuf.length, 18);
    local.writeUInt32LE(e.uncompSize >>> 0, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    local.writeUInt16LE(0, 28);
    localParts.push(local, nameBuf, dataBuf);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(e.flags & 0x0800, 8);
    central.writeUInt16LE(e.method, 10);
    central.writeUInt32LE(e.crc32 >>> 0, 16);
    central.writeUInt32LE(dataBuf.length, 20);
    central.writeUInt32LE(e.uncompSize >>> 0, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centralParts.push(central, nameBuf);

    offset += local.length + nameBuf.length + dataBuf.length;
  }
  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...localParts, centralBuf, eocd], projectedBytes);
}

export async function sanitizeXlsxZipForTablePreview(
  buf,
  {
    stripExtraNonCellParts = false,
    maxEntries = MAX_ZIP_ENTRIES,
    maxEntryInflatedBytes = MAX_ENTRY_INFLATED_BYTES,
    maxTotalInflatedBytes = MAX_TOTAL_INFLATED_BYTES,
    maxRepackedBytes = MAX_REPACKED_ZIP_BYTES,
    maxTotalRows = MAX_TOTAL_ROWS,
  } = {}
) {
  // 1. Authoritative Central Directory validation BEFORE JSZip/ExcelJS allocates anything:
  //    canonical BOM-free POSIX UTF-8 names, EOCD/CD exact bounds, unique names, non-overlapping local ranges.
  const parsedEntries = parseZipDirectoryEntries(buf, { maxEntries });

  // 2. Exact CASE-SENSITIVE OOXML table-preview allowlist matching ExcelJS 4.4.0's dispatch.
  const keptEntries = [];
  const removedNormalized = new Set();
  let worksheetCount = 0;
  for (const e of parsedEntries) {
    if (isAllowedTablePreviewEntry(e.name, stripExtraNonCellParts)) {
      if (/^xl\/worksheets\/sheet\d+\.xml$/.test(e.name)) {
        worksheetCount++;
        if (worksheetCount > MAX_WORKSHEETS) {
          throw new Error(`工作簿工作表数量超过安全上限（${MAX_WORKSHEETS}），已拒绝解析。`);
        }
      }
      keptEntries.push(e);
    } else {
      removedNormalized.add(e.norm);
    }
  }

  // 3. Stream EVERY retained entry (~64 KiB buffer for STORE & DEFLATE) through W3C-conformant saxes@5.0.1:
  //    enforces 4 MiB metadata cap BEFORE inspection, measured inflation & declared reconciliation, CRC-32,
  //    strict UTF-8/DTD-free/well-formed XML, depth <= 256, and pre-ExcelJS workbook model budgets!
  const modelBudget = {
    totalRows: 0,
    maxTotalRows,
    totalCells: 0,
    mergeCount: 0,
    totalMergedCells: 0,
    totalExpandedCols: 0,
    sharedStrings: 0,
  };
  let totalActualInflated = 0;
  for (const e of keptEntries) {
    const remaining = maxTotalInflatedBytes - totalActualInflated;
    if (remaining < 0) {
      throw new Error("表格压缩包实际解压体积超过安全上限，已拒绝解析。");
    }
    const perEntryCap = isMetadataEntryName(e.name)
      ? Math.min(maxEntryInflatedBytes, MAX_METADATA_XML_BYTES)
      : maxEntryInflatedBytes;
    const xmlMode = /^xl\/worksheets\/sheet\d+\.xml$/.test(e.name)
      ? "worksheet"
      : e.name === "xl/sharedStrings.xml"
        ? "sharedStrings"
        : /^xl\/(?:tables\/table\d+\.xml|theme\/theme\d+\.xml)$/.test(e.name) || e.name === "xl/calcChain.xml"
          ? "auxiliary"
          : "xml";
    const actualBytes = await inspectEntryStreamAndBudget(e, remaining, perEntryCap, xmlMode, modelBudget);
    totalActualInflated += actualBytes;
  }

  // 4. Root-verified, child-scoped, post-rewrite saxes-validated OPC metadata filtering;
  //    untouched DEFLATE payloads (worksheets, sharedStrings, styles) are copied verbatim!
  let modifiedAny = removedNormalized.size > 0;
  const outputEntries = [];
  for (const e of keptEntries) {
    const isWsRels = /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(e.name);
    const isWbRels = e.name === "xl/_rels/workbook.xml.rels";
    const isRootRels = e.name === "_rels/.rels";
    const isContentTypes = e.name === "[Content_Types].xml";

    if (isWsRels || isWbRels || isRootRels) {
      const xml = inflateMetadataText(e, MAX_METADATA_XML_BYTES);
      const shouldFilter = isWsRels || removedNormalized.size > 0 || (stripExtraNonCellParts && isWbRels);
      const res = filterOpcMetadataXml(xml, {
        expectedRootLocal: "Relationships",
        expectedNsUri: OPC_RELS_NS,
        targetChildLocal: "Relationship",
        shouldDrop: shouldFilter
          ? (attrs) => {
              if ((attrs.get("TargetMode") || "").toLowerCase() === "external") return false;
              const relType = attrs.get("Type") || "";
              const target = attrs.get("Target") || "";
              const resolvedTarget = target ? resolveOpcTarget(e.name, target) : "";
              return (
                Boolean(resolvedTarget && removedNormalized.has(resolvedTarget)) ||
                NON_CELL_REL_TYPE_RE.test(relType) ||
                (stripExtraNonCellParts && EXTRA_FALLBACK_REL_TYPE_RE.test(relType))
              );
            }
          : () => false,
      });
      if (res.changed) {
        const rawOut = Buffer.from(res.xml, "utf8");
        const metaCap = Math.min(maxEntryInflatedBytes, MAX_METADATA_XML_BYTES);
        if (rawOut.length > metaCap) {
          throw new Error(`重写后的表格元数据 XML 超过安全大小限制（${Math.round(metaCap / 1024 / 1024)} MB）。`);
        }
        const deflated = zlib.deflateRawSync(rawOut);
        outputEntries.push({
          ...e,
          method: 8,
          crc32: crc32Buf(rawOut),
          compSize: deflated.length,
          uncompSize: rawOut.length,
          compSlice: deflated,
        });
        modifiedAny = true;
        continue;
      }
    } else if (isContentTypes) {
      const xml = inflateMetadataText(e, MAX_METADATA_XML_BYTES);
      const res = filterOpcMetadataXml(xml, {
        expectedRootLocal: "Types",
        expectedNsUri: OPC_CONTENT_TYPES_NS,
        targetChildLocal: "Override",
        shouldDrop:
          removedNormalized.size > 0
            ? (attrs) => {
                const partNorm = normalizeZipPath(attrs.get("PartName") || "");
                return Boolean(partNorm && removedNormalized.has(partNorm));
              }
            : () => false,
      });
      if (res.changed) {
        const rawOut = Buffer.from(res.xml, "utf8");
        const metaCap = Math.min(maxEntryInflatedBytes, MAX_METADATA_XML_BYTES);
        if (rawOut.length > metaCap) {
          throw new Error(`重写后的表格元数据 XML 超过安全大小限制（${Math.round(metaCap / 1024 / 1024)} MB）。`);
        }
        const deflated = zlib.deflateRawSync(rawOut);
        outputEntries.push({
          ...e,
          method: 8,
          crc32: crc32Buf(rawOut),
          compSize: deflated.length,
          uncompSize: rawOut.length,
          compSlice: deflated,
        });
        modifiedAny = true;
        continue;
      }
    }
    outputEntries.push(e);
  }

  // Enforce per-entry & aggregate inflated byte ceilings across the ACTUAL emitted entries (including rewritten metadata!)
  let emittedTotalInflated = 0;
  for (const outEntry of outputEntries) {
    const entryCap = isMetadataEntryName(outEntry.name)
      ? Math.min(maxEntryInflatedBytes, MAX_METADATA_XML_BYTES)
      : maxEntryInflatedBytes;
    if (outEntry.uncompSize > entryCap) {
      throw new Error("重打包后的表格条目解压体积超过安全上限，已拒绝解析。");
    }
    emittedTotalInflated += outEntry.uncompSize;
    if (emittedTotalInflated > maxTotalInflatedBytes) {
      throw new Error("重打包后的表格压缩包总解压体积超过安全上限，已拒绝解析。");
    }
  }

  const outBuf = packRawZipEntries(outputEntries, maxRepackedBytes);
  return {
    buf: outBuf,
    sanitized: modifiedAny,
    removedCount: removedNormalized.size,
    totalActualInflated: emittedTotalInflated,
    modelBudget,
  };
}

export {
  BASE_IGNORE_NODES,
  FALLBACK_IGNORE_NODES,
  MAX_WORKSHEET_ROWS,
  MAX_WORKSHEET_COLS,
  MAX_REPACKED_ZIP_BYTES,
};

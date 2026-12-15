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
const MAX_OPEN_TAG_BYTES = 1 * 1024 * 1024;
const MAX_TEXT_CDATA_BYTES = 1 * 1024 * 1024;
const MAX_DEFLATOR_QUEUE_BYTES = 8 * 1024 * 1024;
const OPC_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const OPC_CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const SPREADSHEETML_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const SPREADSHEETML_STRICT_NS = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const OFFICE_RELS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OFFICE_RELS_STRICT_NS = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const OFFICE_RELS_STRICT_PREFIX = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
const OFFICE_RELS_TRANSITIONAL_PREFIX = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const XSI_NS = "http://www.w3.org/2001/XMLSchema-instance";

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

function isSpreadsheetMlPartName(name) {
  return (
    name === "xl/workbook.xml" ||
    name === "xl/styles.xml" ||
    name === "xl/sharedStrings.xml" ||
    name === "xl/calcChain.xml" ||
    /^xl\/worksheets\/sheet\d+\.xml$/.test(name) ||
    /^xl\/tables\/table\d+\.xml$/.test(name)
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

// Streaming RAW UTF-8 BYTE XML 1.0 token-size guard (operates directly on Uint8Array bytes BEFORE TextDecoder/saxes!):
// - Counts EXACT UTF-8 bytes (not UTF-16 code units — catches multibyte CJK/emoji tags, PIs, comments, text & CDATA!)
// - Rejects ANY single <tag ...> or <?pi ...?> > maxOpenTagBytes (1 MiB) AND ANY single text, <!-- ... --> comment,
//   or <![CDATA[...]]> node > maxTextCdataBytes (1 MiB) BEFORE saxes@5.0.1 accumulates it in parser.text!
function createXmlTokenByteGuard(maxOpenTagBytes = MAX_OPEN_TAG_BYTES, maxTextCdataBytes = MAX_TEXT_CDATA_BYTES) {
  const S_TEXT = 0;
  const S_LT = 1;
  const S_BANG = 2;
  const S_BANG_DASH = 3;
  const S_COMMENT = 4;
  const S_CDATA_HEAD = 5;
  const S_CDATA = 6;
  const S_TAG = 7;
  const S_PI = 8;
  const CDATA_PREFIX = [67, 68, 65, 84, 65, 91]; // "CDATA["

  let state = S_TEXT;
  let tagBytes = 0;
  let textBytes = 0;
  let cdataBytes = 0;
  let commentBytes = 0;
  let quote = 0;
  let dashCount = 0;
  let bracketCount = 0;
  let cdataIdx = 0;
  let prevQ = false;

  const bumpTag = (n = 1) => {
    tagBytes += n;
    if (tagBytes > maxOpenTagBytes) {
      throw new Error(`表格 XML 单个标签或属性超过安全大小限制（${Math.round(maxOpenTagBytes / 1024 / 1024)} MB），已拒绝解析。`);
    }
  };
  const bumpText = (n = 1) => {
    textBytes += n;
    if (textBytes > maxTextCdataBytes) {
      throw new Error(`表格 XML 单个文本或 CDATA 节点超过安全大小限制（${Math.round(maxTextCdataBytes / 1024 / 1024)} MB），已拒绝解析。`);
    }
  };
  const bumpCdata = (n = 1) => {
    cdataBytes += n;
    if (cdataBytes > maxTextCdataBytes) {
      throw new Error(`表格 XML 单个文本或 CDATA 节点超过安全大小限制（${Math.round(maxTextCdataBytes / 1024 / 1024)} MB），已拒绝解析。`);
    }
  };
  const bumpComment = (n = 1) => {
    commentBytes += n;
    if (commentBytes > maxTextCdataBytes) {
      throw new Error(`表格 XML 单个注释节点超过安全大小限制（${Math.round(maxTextCdataBytes / 1024 / 1024)} MB），已拒绝解析。`);
    }
  };

  return function pushBytes(bufChunk) {
    for (let i = 0; i < bufChunk.length; i++) {
      const b = bufChunk[i];
      if (state === S_TEXT) {
        if (b === 60 /* '<' */) {
          state = S_LT;
          textBytes = 0;
          tagBytes = 1;
          quote = 0;
        } else {
          bumpText(1);
        }
      } else if (state === S_LT) {
        bumpTag(1);
        if (b === 33 /* '!' */) {
          state = S_BANG;
        } else if (b === 63 /* '?' */) {
          state = S_PI;
          prevQ = false;
        } else if (b === 62 /* '>' */) {
          state = S_TEXT;
          tagBytes = 0;
        } else {
          state = S_TAG;
          if (b === 34 || b === 39) quote = b;
        }
      } else if (state === S_BANG) {
        bumpTag(1);
        if (b === 45 /* '-' */) {
          state = S_BANG_DASH;
        } else if (b === 91 /* '[' */) {
          state = S_CDATA_HEAD;
          cdataIdx = 0;
        } else {
          // In W3C XML 1.0, every valid `<!` construct is either `<!--` (comment), `<![CDATA[`,
          // or a prohibited DTD/markup declaration (`<!DOCTYPE`, `<!ENTITY`, `<!ELEMENT`, `<!ATTLIST`, `<!NOTATION`).
          // Reject immediately BEFORE TextDecoder/saxes can buffer an internal DTD subset!
          throw new Error("表格 XML 包含被禁止的 DTD/ENTITY 声明，已拒绝解析。");
        }
      } else if (state === S_BANG_DASH) {
        if (b === 45 /* '-' */) {
          state = S_COMMENT;
          tagBytes = 0;
          commentBytes = 0;
          dashCount = 0;
        } else {
          throw new Error("表格 XML 包含非法声明或被禁止的 DTD 语法，已拒绝解析。");
        }
      } else if (state === S_COMMENT) {
        // Defer counting up to two trailing '-' bytes until we know they are NOT part of closing "-->"!
        if (b === 45 /* '-' */) {
          if (dashCount === 2) {
            bumpComment(1);
          } else {
            dashCount++;
          }
        } else if (b === 62 /* '>' */ && dashCount === 2) {
          state = S_TEXT;
          commentBytes = 0;
          dashCount = 0;
        } else {
          if (dashCount > 0) {
            bumpComment(dashCount);
            dashCount = 0;
          }
          bumpComment(1);
        }
      } else if (state === S_CDATA_HEAD) {
        if (b === CDATA_PREFIX[cdataIdx]) {
          cdataIdx++;
          if (cdataIdx === CDATA_PREFIX.length) {
            state = S_CDATA;
            tagBytes = 0;
            cdataBytes = 0;
            bracketCount = 0;
          }
        } else {
          // Reject non-CDATA `<![...` constructs (such as DTD conditional sections `<![INCLUDE[` / `<![IGNORE[`)!
          throw new Error("表格 XML 包含被禁止的 DTD/ENTITY 声明，已拒绝解析。");
        }
      } else if (state === S_CDATA) {
        // Defer counting up to two trailing ']' bytes until we know they are NOT part of closing "]]>"!
        if (b === 93 /* ']' */) {
          if (bracketCount === 2) {
            bumpCdata(1);
          } else {
            bracketCount++;
          }
        } else if (b === 62 /* '>' */ && bracketCount === 2) {
          state = S_TEXT;
          cdataBytes = 0;
          bracketCount = 0;
        } else {
          if (bracketCount > 0) {
            bumpCdata(bracketCount);
            bracketCount = 0;
          }
          bumpCdata(1);
        }
      } else if (state === S_PI) {
        bumpTag(1);
        if (prevQ && b === 62 /* '>' */) {
          state = S_TEXT;
          tagBytes = 0;
          prevQ = false;
        } else {
          prevQ = b === 63 /* '?' */;
        }
      } else {
        // S_TAG
        bumpTag(1);
        if (quote) {
          if (b === quote) quote = 0;
        } else if (b === 34 || b === 39) {
          quote = b;
        } else if (b === 62 /* '>' */) {
          state = S_TEXT;
          tagBytes = 0;
        }
      }
    }
  };
}

// W3C XML 1.0 + Namespaces 1.0 streaming validator (saxes@5.0.1 — identical parser engine to ExcelJS 4.4.0!):
// Enforces fatal UTF-8, zero UTF-16 BOM/NUL, UTF-8/ASCII XML declaration, zero DTD/ENTITY, valid XML Names,
// attribute uniqueness, single root, zero outer text/CDATA, depth <= 256, raw UTF-8 token bounds (1 MiB tag/PI &
// 1 MiB text/CDATA), AND pre-ExcelJS model budgets!
function createSaxesStreamValidator(mode, budget, entrySignals = null) {
  const isAuxiliary = mode === "auxiliary";
  const decoder = new TextDecoder("utf-8", { fatal: true });
  const parser = new SaxesParser({ xmlns: true, position: false });
  const checkTokenBytes = createXmlTokenByteGuard(MAX_OPEN_TAG_BYTES, MAX_TEXT_CDATA_BYTES);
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
    if (entrySignals && !entrySignals.needsSpreadsheetMlNorm) {
      if (
        (tag.uri === SPREADSHEETML_MAIN_NS && tag.prefix !== "") ||
        tag.uri === SPREADSHEETML_STRICT_NS
      ) {
        entrySignals.needsSpreadsheetMlNorm = true;
      } else {
        for (const attrKey in tag.attributes) {
          if (attrKey.indexOf(":") === -1) continue;
          const attr = tag.attributes[attrKey];
          if (
            (attr.uri === OFFICE_RELS_NS && attr.prefix !== "" && attr.prefix !== "r") ||
            attr.uri === OFFICE_RELS_STRICT_NS
          ) {
            entrySignals.needsSpreadsheetMlNorm = true;
            break;
          }
        }
      }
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
      checkTokenBytes(bufChunk);
      let decoded;
      try {
        decoded = decoder.decode(bufChunk, { stream: true });
      } catch {
        throw new Error("表格 XML 包含非法 UTF-8 字节序列，已拒绝解析。");
      }
      if (decoded) {
        parser.write(decoded);
      }
    },
    finish() {
      let tail;
      try {
        tail = decoder.decode();
      } catch {
        throw new Error("表格 XML 尾部包含非法 UTF-8 字节序列，已拒绝解析。");
      }
      if (tail) {
        parser.write(tail);
      }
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
function inspectEntryStreamAndBudget(entry, remainingTotalBudget, perEntryCap, xmlMode, budget, entrySignals = null) {
  const limit = Math.min(perEntryCap, remainingTotalBudget);
  if (entry.uncompSize > limit) {
    return Promise.reject(new Error("表格压缩包解压体积超过安全上限，已拒绝解析。"));
  }
  const validator = xmlMode ? createSaxesStreamValidator(xmlMode, budget, entrySignals) : null;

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

// W3C XML 1.0 round-trip-safe escaping:
// - Attributes: also escape \t, \n, \r as numeric char refs so XML §3.3.3 attribute-value normalization never alters them!
// - Text: also escape \r as &#xD; so XML §2.11 end-of-line normalization never turns literal/referenced CR into LF!
function escapeXmlAttr(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;")
    .replace(/\t/g, "&#x9;")
    .replace(/\n/g, "&#xA;")
    .replace(/\r/g, "&#xD;");
}

function escapeXmlText(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/\r/g, "&#xD;");
}

const XML_RESERVED_NS = "http://www.w3.org/XML/1998/namespace";

// Verify BOTH unprefixed AND prefixed xsi:type QName attributes resolve to the exact expected namespace URI
// after any default-namespace or prefix rebinding performed by the active rewrite path!
function assertXsiTypeQNamePreserved(
  tag,
  { inDefaultNs, outDefaultNs, inPrefixMap, outPrefixMap, mapDefaultUri, mapPrefixUri, errorLabel }
) {
  for (const attr of Object.values(tag.attributes)) {
    if (attr.uri !== XSI_NS || attr.local !== "type") continue;
    const raw = String(attr.value || "").trim();
    if (!raw) continue;
    const colon = raw.indexOf(":");
    if (colon < 0) {
      const expectedDefault = mapDefaultUri(inDefaultNs);
      if (outDefaultNs !== expectedDefault) {
        throw new Error(`${errorLabel}包含依赖默认命名空间的 QName 属性（xsi:type="${raw}"），无法安全重绑定命名空间，已拒绝解析。`);
      }
    } else {
      const pfx = raw.slice(0, colon);
      const inUri = pfx === "xml" ? XML_RESERVED_NS : inPrefixMap.get(pfx) || "";
      const outUri = pfx === "xml" ? XML_RESERVED_NS : outPrefixMap.get(pfx) || "";
      const expectedUri = inUri ? mapPrefixUri(inUri, pfx) : "";
      if (outUri !== expectedUri) {
        throw new Error(`${errorLabel}包含受命名空间前缀变更影响的 QName 属性（xsi:type="${raw}"），无法安全重绑定命名空间，已拒绝解析。`);
      }
    }
  }
}

// Root-verified, direct-child-scoped, mid-parse byte-capped, post-rewrite saxes-validated OPC XML filter:
// - Requires exact expected OPC document root (e.g. <Relationships xmlns="..."> or <Types xmlns="...">)
// - Filters ONLY direct children (depth === 2) matching (expectedNsUri, targetChildLocal)
// - Normalizes prefixed OPC elements (<rel:Relationships>, <ct:Types>) & ISO-Strict relationship Type URIs
// - Enforces maxOutputBytes DURING serialization (never builds an unbounded string first!)
// - Re-validates any rewritten output with a fresh SaxesParser({ xmlns: true }) before repacking!
function filterOpcMetadataXml(
  xmlText,
  { expectedRootLocal, expectedNsUri, targetChildLocal, shouldDrop, maxOutputBytes = MAX_METADATA_XML_BYTES }
) {
  const parser = new SaxesParser({ xmlns: true, position: false });
  const headerPrefix = `<?xml version="1.0" encoding="UTF-8"?>\n`;
  const out = [headerPrefix];
  let outBytes = Buffer.byteLength(headerPrefix, "utf8");
  const checkOutTokenBytes = createXmlTokenByteGuard(MAX_OPEN_TAG_BYTES, MAX_TEXT_CDATA_BYTES);
  checkOutTokenBytes(Buffer.from(headerPrefix, "utf8"));
  let outTokenErr = null;
  const outDefaultNsStack = [""];
  const inDefaultNsStack = [""];
  const inPrefixStack = [new Map()];
  const outPrefixStack = [new Map()];
  const emittedTagNames = [];
  let depth = 0;
  let dropDepth = 0;
  let changed = false;
  let sawExpectedRoot = false;
  let byteLimitExceeded = false;

  const pushOut = (str) => {
    if (!str) return;
    const bufChunk = Buffer.from(str, "utf8");
    outBytes += bufChunk.length;
    if (outBytes > maxOutputBytes) {
      byteLimitExceeded = true;
      if (changed) {
        throw new Error(`重写后的表格元数据 XML 超过安全大小限制（${Math.round(maxOutputBytes / 1024 / 1024)} MB）。`);
      }
      return;
    }
    if (changed) {
      checkOutTokenBytes(bufChunk);
    } else if (!outTokenErr) {
      try {
        checkOutTokenBytes(bufChunk);
      } catch (err) {
        outTokenErr = err;
      }
    }
    out.push(str);
  };
  const markChanged = () => {
    changed = true;
    if (byteLimitExceeded) {
      throw new Error(`重写后的表格元数据 XML 超过安全大小限制（${Math.round(maxOutputBytes / 1024 / 1024)} MB）。`);
    }
    if (outTokenErr) {
      throw outTokenErr;
    }
  };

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

    const isDirectTargetChild = depth === 2 && tag.local === targetChildLocal && tag.uri === expectedNsUri;
    if (isDirectTargetChild) {
      const unprefixed = new Map();
      for (const attr of Object.values(tag.attributes)) {
        if (attr.prefix === "" && attr.name !== "xmlns") {
          unprefixed.set(attr.local, attr.value);
        }
      }
      if (shouldDrop(unprefixed)) {
        dropDepth = depth;
        markChanged();
        return;
      }
    }

    const parentDefaultNs = outDefaultNsStack[outDefaultNsStack.length - 1];
    const parentInDefaultNs = inDefaultNsStack[inDefaultNsStack.length - 1];
    const nextInDefaultNs = tag.attributes.xmlns ? tag.attributes.xmlns.value : parentInDefaultNs;
    const isExpectedOpcTag = tag.uri === expectedNsUri;
    const outTagName = isExpectedOpcTag ? tag.local : tag.name;
    if (isExpectedOpcTag && tag.prefix !== "") {
      markChanged();
    }

    const outAttrs = new Map();
    for (const attr of Object.values(tag.attributes)) {
      let val = attr.value;
      if (
        expectedRootLocal === "Relationships" &&
        isDirectTargetChild &&
        attr.prefix === "" &&
        attr.local === "Type" &&
        val.startsWith(OFFICE_RELS_STRICT_PREFIX)
      ) {
        val = OFFICE_RELS_TRANSITIONAL_PREFIX + val.slice(OFFICE_RELS_STRICT_PREFIX.length);
        markChanged();
      }
      outAttrs.set(attr.name, val);
    }

    let nextDefaultNs;
    if (isExpectedOpcTag) {
      if (outAttrs.has("xmlns") || parentDefaultNs !== expectedNsUri) {
        outAttrs.set("xmlns", expectedNsUri);
      }
      nextDefaultNs = expectedNsUri;
    } else if (tag.prefix === "") {
      if (outAttrs.has("xmlns") || parentDefaultNs !== tag.uri) {
        outAttrs.set("xmlns", tag.uri);
      }
      nextDefaultNs = tag.uri;
    } else {
      nextDefaultNs = outAttrs.has("xmlns") ? outAttrs.get("xmlns") : parentDefaultNs;
    }

    const parentInPrefixes = inPrefixStack[inPrefixStack.length - 1];
    const parentOutPrefixes = outPrefixStack[outPrefixStack.length - 1];
    let nextInPrefixes = parentInPrefixes;
    let nextOutPrefixes = parentOutPrefixes;
    for (const attr of Object.values(tag.attributes)) {
      if (attr.prefix === "xmlns") {
        if (nextInPrefixes === parentInPrefixes) nextInPrefixes = new Map(parentInPrefixes);
        nextInPrefixes.set(attr.local, attr.value);
      }
    }
    for (const [k, v] of outAttrs.entries()) {
      if (k.startsWith("xmlns:")) {
        if (nextOutPrefixes === parentOutPrefixes) nextOutPrefixes = new Map(parentOutPrefixes);
        nextOutPrefixes.set(k.slice(6), v);
      }
    }
    assertXsiTypeQNamePreserved(tag, {
      inDefaultNs: nextInDefaultNs,
      outDefaultNs: nextDefaultNs,
      inPrefixMap: nextInPrefixes,
      outPrefixMap: nextOutPrefixes,
      mapDefaultUri: (u) => u,
      mapPrefixUri: (u) => u,
      errorLabel: "表格元数据 XML ",
    });

    inDefaultNsStack.push(nextInDefaultNs);
    outDefaultNsStack.push(nextDefaultNs);
    inPrefixStack.push(nextInPrefixes);
    outPrefixStack.push(nextOutPrefixes);
    emittedTagNames.push(outTagName);

    let attrStr = "";
    for (const [k, v] of outAttrs.entries()) {
      attrStr += ` ${k}="${escapeXmlAttr(v)}"`;
    }
    pushOut(tag.isSelfClosing ? `<${outTagName}${attrStr}/>` : `<${outTagName}${attrStr}>`);
  });
  parser.on("text", (txt) => {
    if (dropDepth === 0 && depth > 0) pushOut(escapeXmlText(txt));
  });
  parser.on("cdata", (cd) => {
    if (dropDepth === 0 && depth > 0) pushOut(`<![CDATA[${cd}]]>`);
  });
  parser.on("processinginstruction", (pi) => {
    if (dropDepth === 0 && depth > 0) pushOut(pi.body ? `<?${pi.target} ${pi.body}?>` : `<?${pi.target}?>`);
  });
  parser.on("closetag", (tag) => {
    if (dropDepth > 0) {
      if (depth === dropDepth) dropDepth = 0;
    } else {
      const outTagName = emittedTagNames.pop();
      outDefaultNsStack.pop();
      inDefaultNsStack.pop();
      inPrefixStack.pop();
      outPrefixStack.pop();
      if (!tag.isSelfClosing) {
        pushOut(`</${outTagName}>`);
      }
    }
    depth--;
  });

  parser.write(xmlText).close();
  if (!sawExpectedRoot) {
    throw new Error(`表格元数据 XML 缺少必需根元素 ${expectedRootLocal}，已拒绝解析。`);
  }
  if (!changed) return { xml: xmlText, changed: false };
  if (byteLimitExceeded || outBytes > maxOutputBytes) {
    throw new Error(`重写后的表格元数据 XML 超过安全大小限制（${Math.round(maxOutputBytes / 1024 / 1024)} MB）。`);
  }

  const rebuilt = out.join("");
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
    if (vDepth === 1 && t.local === expectedRootLocal && t.uri === expectedNsUri && t.prefix === "") {
      verifiedRoot = true;
    }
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

function waitStreamDrain(stream, checkSettled) {
  return new Promise((resolve, reject) => {
    if (checkSettled() || stream.destroyed || stream.writableEnded) {
      resolve();
      return;
    }
    const cleanup = () => {
      stream.off("drain", onDrain);
      stream.off("error", onErr);
      stream.off("close", onClose);
    };
    const onDrain = () => {
      cleanup();
      resolve();
    };
    const onErr = (err) => {
      cleanup();
      reject(err);
    };
    const onClose = () => {
      cleanup();
      resolve();
    };
    stream.once("drain", onDrain);
    stream.once("error", onErr);
    stream.once("close", onClose);
  });
}

// Streaming, backpressure-paced, byte-budgeted, post-rewrite saxes-validated SpreadsheetML normalizer:
// - Processes BOTH STORE (method=0) and DEFLATE (method=8) in small 16 KiB chunks via async loop, awaiting
//   deflator drain between chunks (single drain listener, zero unbounded output buffering!).
// - Preserves all XML 1.0 attribute/text whitespace & CR values round-trip via numeric char refs.
// - Fails closed explicitly on relationship prefix `r` conflicts instead of silently leaving IDs uncanonicalized.
// - Enforces per-entry (4 MiB metadata / 128 MiB sheet), aggregate (250 MiB), and remaining whole-ZIP compressed
//   byte caps mid-stream while verifying every emitted byte with a fresh SaxesParser({ xmlns: true }).
async function normalizeSpreadsheetMlEntryStream(
  entry,
  { perEntryCap, aggregateEntryAllowance, maxCompBytesForEntry, maxRepackedBytes = MAX_REPACKED_ZIP_BYTES, isAuxiliary = false }
) {
  if (maxCompBytesForEntry < 0) {
    throw new Error(`表格流式标准化阶段剩余压缩包体积超出安全上限（${Math.round(maxRepackedBytes / 1024 / 1024)} MB），已提前中止解析。`);
  }
  const decoder = new TextDecoder("utf-8", { fatal: true });
  const inParser = new SaxesParser({ xmlns: true, position: false });
  const verifyParser = new SaxesParser({ xmlns: true, position: false });
  const deflator = zlib.createDeflateRaw({ chunkSize: 16 * 1024, highWaterMark: 16 * 1024 });

  const outDefaultNsStack = [""];
  const inDefaultNsStack = [""];
  const inPrefixStack = [new Map()];
  const outPrefixStack = [new Map()];
  const outRPrefixStack = [""];
  const emittedTagNames = [];
  const compChunks = [];
  let compBytes = 0;
  let outUncompBytes = 0;
  let outCrc = 0xffffffff;
  let inDepth = 0;
  let vDepth = 0;
  let sawVerifiedRoot = false;
  let needsDrain = false;
  let deflatorErr = null;
  let settled = false;
  const checkTokenBytes = createXmlTokenByteGuard(MAX_OPEN_TAG_BYTES, MAX_TEXT_CDATA_BYTES);
  const checkOutTokenBytes = createXmlTokenByteGuard(MAX_OPEN_TAG_BYTES, MAX_TEXT_CDATA_BYTES);

  const deflatorDone = new Promise((resolve, reject) => {
    deflator.on("data", (chunk) => {
      if (settled) return;
      compBytes += chunk.length;
      if (compBytes > maxCompBytesForEntry) {
        const err = new Error(
          `表格流式标准化阶段剩余压缩包体积超出安全上限（${Math.round(maxRepackedBytes / 1024 / 1024)} MB），已提前中止解析。`
        );
        deflatorErr = err;
        settled = true;
        deflator.destroy(err);
        reject(err);
        return;
      }
      compChunks.push(chunk);
    });
    deflator.on("error", (err) => {
      if (!deflatorErr) deflatorErr = err instanceof Error ? err : new Error(`表格标准化压缩失败：${err}`);
      if (!settled) {
        settled = true;
        reject(deflatorErr);
      }
    });
    deflator.on("end", () => {
      if (!settled) {
        settled = true;
        resolve();
      }
    });
  });

  verifyParser.on("error", (err) => {
    throw new Error(`标准化后的表格 XML 校验失败：${err?.message || err}`);
  });
  verifyParser.on("doctype", () => {
    throw new Error("标准化后的表格 XML 包含非法 DTD，已拒绝。");
  });
  verifyParser.on("opentag", () => {
    vDepth++;
    if (vDepth === 1) sawVerifiedRoot = true;
    if (vDepth > MAX_XML_NESTING_DEPTH) {
      throw new Error(`标准化后的表格 XML 嵌套深度超过安全上限（${MAX_XML_NESTING_DEPTH}），已拒绝。`);
    }
  });
  verifyParser.on("closetag", () => {
    vDepth--;
  });

  const emitUtf8 = (str) => {
    if (!str) return;
    if (deflatorErr) throw deflatorErr;
    const bufChunk = Buffer.from(str, "utf8");
    outUncompBytes += bufChunk.length;
    if (outUncompBytes > perEntryCap) {
      throw new Error(
        isMetadataEntryName(entry.name)
          ? `重写后的表格元数据 XML 超过安全大小限制（${Math.round(perEntryCap / 1024 / 1024)} MB）。`
          : "重打包后的表格条目解压体积超过安全上限，已拒绝解析。"
      );
    }
    if (outUncompBytes > aggregateEntryAllowance) {
      throw new Error("重打包后的表格压缩包总解压体积超过安全上限，已拒绝解析。");
    }
    // Enforce output token byte ceiling across serialized writes (catches coalesced adjacent CDATA/text,
    // stripped-comment text merges, and entity/quote escaping expansion) BEFORE verifyParser & deflator!
    checkOutTokenBytes(bufChunk);
    verifyParser.write(str);
    outCrc = crc32Update(outCrc, bufChunk);
    // Strict PRE-WRITE queue capacity check: reject BEFORE enqueueing if deflator.writableLength + bufChunk.length > 8 MiB!
    if (deflator.writableLength + bufChunk.length > MAX_DEFLATOR_QUEUE_BYTES) {
      throw new Error(`表格流式标准化待压缩队列超过安全上限（${Math.round(MAX_DEFLATOR_QUEUE_BYTES / 1024 / 1024)} MB），已拒绝解析。`);
    }
    if (!deflator.write(bufChunk)) {
      needsDrain = true;
    }
  };

  inParser.on("error", (err) => {
    const outErr = new Error(`表格 XML 标准化解析失败：${err?.message || err}`);
    if (isAuxiliary) outErr.auxiliaryXmlError = true;
    throw outErr;
  });
  inParser.on("doctype", () => {
    throw new Error("表格 XML 包含被禁止的 DTD/ENTITY 声明，已拒绝解析。");
  });
  inParser.on("xmldecl", (decl) => {
    assertAllowedXmlEncoding(decl?.encoding);
  });
  inParser.on("opentag", (tag) => {
    inDepth++;
    if (inDepth > MAX_XML_NESTING_DEPTH) {
      throw new Error(`表格 XML 嵌套深度超过安全上限（${MAX_XML_NESTING_DEPTH}），已拒绝解析。`);
    }
    const parentDefaultNs = outDefaultNsStack[outDefaultNsStack.length - 1];
    const parentInDefaultNs = inDefaultNsStack[inDefaultNsStack.length - 1];
    const rawInXmlns = tag.attributes.xmlns ? tag.attributes.xmlns.value : null;
    const nextInDefaultNs = rawInXmlns !== null ? rawInXmlns : parentInDefaultNs;
    const parentRNs = outRPrefixStack[outRPrefixStack.length - 1];
    const isMainSml = tag.uri === SPREADSHEETML_MAIN_NS || tag.uri === SPREADSHEETML_STRICT_NS;
    const outTagName = isMainSml ? tag.local : tag.name;

    let declaredRUri = null;
    const explicitRAttrLocals = new Set();
    for (const attr of Object.values(tag.attributes)) {
      if (attr.name === "xmlns:r") {
        declaredRUri = attr.value;
      } else if (attr.prefix === "r") {
        explicitRAttrLocals.add(attr.local);
      }
    }
    const effectiveRUriBefore = declaredRUri !== null ? declaredRUri : parentRNs;
    const rBoundToForeignNs =
      effectiveRUriBefore !== "" &&
      effectiveRUriBefore !== OFFICE_RELS_NS &&
      effectiveRUriBefore !== OFFICE_RELS_STRICT_NS;

    const outAttrs = new Map();
    let needDeclareR = false;
    for (const attr of Object.values(tag.attributes)) {
      if (attr.name === "xmlns") {
        const normVal = attr.value === SPREADSHEETML_STRICT_NS ? SPREADSHEETML_MAIN_NS : attr.value;
        outAttrs.set("xmlns", normVal);
      } else if (attr.prefix === "xmlns") {
        let normVal = attr.value;
        if (normVal === SPREADSHEETML_STRICT_NS) normVal = SPREADSHEETML_MAIN_NS;
        else if (attr.local === "r" && normVal === OFFICE_RELS_STRICT_NS) normVal = OFFICE_RELS_NS;
        outAttrs.set(attr.name, normVal);
      } else if ((attr.uri === OFFICE_RELS_NS || attr.uri === OFFICE_RELS_STRICT_NS) && attr.prefix !== "" && attr.prefix !== "r") {
        if (rBoundToForeignNs || explicitRAttrLocals.has(attr.local) || outAttrs.has(`r:${attr.local}`)) {
          throw new Error("表格 XML 存在命名空间前缀 r 冲突，无法安全标准化关系引用，已拒绝解析。");
        }
        outAttrs.set(`r:${attr.local}`, attr.value);
        needDeclareR = true;
      } else {
        if (attr.prefix === "r" && attr.uri === OFFICE_RELS_STRICT_NS) {
          needDeclareR = true;
        }
        outAttrs.set(attr.name, attr.value);
      }
    }

    let nextDefaultNs;
    if (isMainSml) {
      if (outAttrs.has("xmlns") || parentDefaultNs !== SPREADSHEETML_MAIN_NS) {
        outAttrs.set("xmlns", SPREADSHEETML_MAIN_NS);
      }
      nextDefaultNs = SPREADSHEETML_MAIN_NS;
    } else if (tag.prefix === "") {
      if (outAttrs.has("xmlns") || parentDefaultNs !== tag.uri) {
        outAttrs.set("xmlns", tag.uri);
      }
      nextDefaultNs = tag.uri;
    } else {
      nextDefaultNs = outAttrs.has("xmlns") ? outAttrs.get("xmlns") : parentDefaultNs;
    }

    let nextRNs = outAttrs.has("xmlns:r") ? outAttrs.get("xmlns:r") : parentRNs;
    if (needDeclareR && nextRNs !== OFFICE_RELS_NS) {
      outAttrs.set("xmlns:r", OFFICE_RELS_NS);
      nextRNs = OFFICE_RELS_NS;
    }

    const parentInPrefixes = inPrefixStack[inPrefixStack.length - 1];
    const parentOutPrefixes = outPrefixStack[outPrefixStack.length - 1];
    let nextInPrefixes = parentInPrefixes;
    let nextOutPrefixes = parentOutPrefixes;
    for (const attr of Object.values(tag.attributes)) {
      if (attr.prefix === "xmlns") {
        if (nextInPrefixes === parentInPrefixes) nextInPrefixes = new Map(parentInPrefixes);
        nextInPrefixes.set(attr.local, attr.value);
      }
    }
    for (const [k, v] of outAttrs.entries()) {
      if (k.startsWith("xmlns:")) {
        if (nextOutPrefixes === parentOutPrefixes) nextOutPrefixes = new Map(parentOutPrefixes);
        nextOutPrefixes.set(k.slice(6), v);
      }
    }
    assertXsiTypeQNamePreserved(tag, {
      inDefaultNs: nextInDefaultNs,
      outDefaultNs: nextDefaultNs,
      inPrefixMap: nextInPrefixes,
      outPrefixMap: nextOutPrefixes,
      mapDefaultUri: (u) => (u === SPREADSHEETML_STRICT_NS ? SPREADSHEETML_MAIN_NS : u),
      mapPrefixUri: (u, pfx) =>
        u === SPREADSHEETML_STRICT_NS
          ? SPREADSHEETML_MAIN_NS
          : pfx === "r" && u === OFFICE_RELS_STRICT_NS
            ? OFFICE_RELS_NS
            : u,
      errorLabel: "表格 XML ",
    });

    inDefaultNsStack.push(nextInDefaultNs);
    outDefaultNsStack.push(nextDefaultNs);
    inPrefixStack.push(nextInPrefixes);
    outPrefixStack.push(nextOutPrefixes);
    outRPrefixStack.push(nextRNs);
    emittedTagNames.push(outTagName);

    let attrStr = "";
    for (const [k, v] of outAttrs.entries()) {
      attrStr += ` ${k}="${escapeXmlAttr(v)}"`;
    }
    emitUtf8(tag.isSelfClosing ? `<${outTagName}${attrStr}/>` : `<${outTagName}${attrStr}>`);
  });
  inParser.on("text", (txt) => {
    if (inDepth > 0) emitUtf8(escapeXmlText(txt));
  });
  inParser.on("cdata", (cd) => {
    if (inDepth > 0) emitUtf8(escapeXmlText(cd));
  });
  inParser.on("processinginstruction", (pi) => {
    if (inDepth > 0) emitUtf8(pi.body ? `<?${pi.target} ${pi.body}?>` : `<?${pi.target}?>`);
  });
  inParser.on("closetag", (tag) => {
    const outTagName = emittedTagNames.pop();
    outDefaultNsStack.pop();
    inDefaultNsStack.pop();
    inPrefixStack.pop();
    outPrefixStack.pop();
    outRPrefixStack.pop();
    if (!tag.isSelfClosing) {
      emitUtf8(`</${outTagName}>`);
    }
    inDepth--;
  });

  let inf = null;
  try {
    emitUtf8(`<?xml version="1.0" encoding="UTF-8"?>\n`);
    const IN_CHUNK = 16 * 1024;

    if (entry.method === 0) {
      for (let off = 0; off < entry.compSlice.length; off += IN_CHUNK) {
        if (deflatorErr) throw deflatorErr;
        const slice = entry.compSlice.subarray(off, Math.min(entry.compSlice.length, off + IN_CHUNK));
        checkTokenBytes(slice);
        const decoded = decoder.decode(slice, { stream: true });
        if (decoded) {
          inParser.write(decoded);
        }
        if (needsDrain) {
          await waitStreamDrain(deflator, () => settled || Boolean(deflatorErr));
          needsDrain = false;
        }
      }
    } else {
      inf = zlib.createInflateRaw({ chunkSize: IN_CHUNK });
      inf.end(entry.compSlice);
      for await (const chunk of inf) {
        if (deflatorErr) throw deflatorErr;
        for (let off = 0; off < chunk.length; off += IN_CHUNK) {
          const slice = chunk.subarray(off, Math.min(chunk.length, off + IN_CHUNK));
          checkTokenBytes(slice);
          const decoded = decoder.decode(slice, { stream: true });
          if (decoded) {
            inParser.write(decoded);
          }
          if (needsDrain) {
            await waitStreamDrain(deflator, () => settled || Boolean(deflatorErr));
            needsDrain = false;
          }
        }
      }
    }

    if (deflatorErr) throw deflatorErr;
    const tail = decoder.decode();
    if (tail) {
      inParser.write(tail);
    }
    inParser.close();
    verifyParser.close();
    if (!sawVerifiedRoot) {
      throw new Error("标准化后的表格 XML 缺少有效根元素，已拒绝解析。");
    }
    if (needsDrain) {
      await waitStreamDrain(deflator, () => settled || Boolean(deflatorErr));
      needsDrain = false;
    }
    deflator.end();
    await deflatorDone;
    return {
      ...entry,
      method: 8,
      crc32: (outCrc ^ 0xffffffff) >>> 0,
      compSize: compBytes,
      uncompSize: outUncompBytes,
      compSlice: Buffer.concat(compChunks, compBytes),
    };
  } catch (err) {
    settled = true;
    try {
      inf?.destroy();
    } catch {
      // ignore
    }
    try {
      deflator.destroy();
    } catch {
      // ignore
    }
    deflatorDone.catch(() => {});
    throw err;
  }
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
  const entriesNeedingSpreadsheetMlNorm = new Set();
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
    const signals = isSpreadsheetMlPartName(e.name) ? { needsSpreadsheetMlNorm: false } : null;
    const actualBytes = await inspectEntryStreamAndBudget(e, remaining, perEntryCap, xmlMode, modelBudget, signals);
    totalActualInflated += actualBytes;
    if (signals?.needsSpreadsheetMlNorm) {
      entriesNeedingSpreadsheetMlNorm.add(e.name);
    }
  }

  // 4. Root-verified, child-scoped, mid-parse byte-capped, post-rewrite saxes-validated OPC metadata filtering
  //    AND backpressure-paced streaming SpreadsheetML prefix normalization ONLY for entries that used prefixed/Strict XML;
  //    track BOTH running inflated total AND running whole-ZIP compressed byte budget across all entries!
  let modifiedAny = removedNormalized.size > 0;
  let runningEmittedTotal = totalActualInflated;
  let runningRepackedZipBytes = 22;
  for (const e of keptEntries) {
    runningRepackedZipBytes += 76 + e.nameBuf.length * 2 + e.compSlice.length;
  }
  const outputEntries = [];
  let themeXml = "";
  for (const e of keptEntries) {
    if (!themeXml && !stripExtraNonCellParts && /^xl\/theme\/theme\d+\.xml$/.test(e.name)) {
      try {
        themeXml = inflateMetadataText(e, 512 * 1024);
      } catch {
        themeXml = "";
      }
    }
    const isWsRels = /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(e.name);
    const isWbRels = e.name === "xl/_rels/workbook.xml.rels";
    const isRootRels = e.name === "_rels/.rels";
    const isContentTypes = e.name === "[Content_Types].xml";
    const metaCap = Math.min(maxEntryInflatedBytes, MAX_METADATA_XML_BYTES);

    if (isWsRels || isWbRels || isRootRels) {
      const xml = inflateMetadataText(e, MAX_METADATA_XML_BYTES);
      const shouldFilter = isWsRels || removedNormalized.size > 0 || (stripExtraNonCellParts && isWbRels);
      const res = filterOpcMetadataXml(xml, {
        expectedRootLocal: "Relationships",
        expectedNsUri: OPC_RELS_NS,
        targetChildLocal: "Relationship",
        maxOutputBytes: metaCap,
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
        if (rawOut.length > metaCap) {
          throw new Error(`重写后的表格元数据 XML 超过安全大小限制（${Math.round(metaCap / 1024 / 1024)} MB）。`);
        }
        const deflated = zlib.deflateRawSync(rawOut);
        const maxCompForEntry = maxRepackedBytes - (runningRepackedZipBytes - e.compSlice.length);
        if (deflated.length > maxCompForEntry) {
          throw new Error(`表格重打包体积超过安全上限（${Math.round(maxRepackedBytes / 1024 / 1024)} MB）。`);
        }
        runningEmittedTotal += rawOut.length - e.uncompSize;
        runningRepackedZipBytes += deflated.length - e.compSlice.length;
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
        maxOutputBytes: metaCap,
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
        if (rawOut.length > metaCap) {
          throw new Error(`重写后的表格元数据 XML 超过安全大小限制（${Math.round(metaCap / 1024 / 1024)} MB）。`);
        }
        const deflated = zlib.deflateRawSync(rawOut);
        const maxCompForEntry = maxRepackedBytes - (runningRepackedZipBytes - e.compSlice.length);
        if (deflated.length > maxCompForEntry) {
          throw new Error(`表格重打包体积超过安全上限（${Math.round(maxRepackedBytes / 1024 / 1024)} MB）。`);
        }
        runningEmittedTotal += rawOut.length - e.uncompSize;
        runningRepackedZipBytes += deflated.length - e.compSlice.length;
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
    } else if (entriesNeedingSpreadsheetMlNorm.has(e.name)) {
      const perEntryCap = isMetadataEntryName(e.name) ? metaCap : maxEntryInflatedBytes;
      const rawAllowance = maxTotalInflatedBytes - (runningEmittedTotal - e.uncompSize);
      if (rawAllowance < 0) {
        throw new Error("重打包后的表格压缩包总解压体积超过安全上限，已拒绝解析。");
      }
      const maxCompBytesForEntry = maxRepackedBytes - (runningRepackedZipBytes - e.compSlice.length);
      if (maxCompBytesForEntry < 0) {
        throw new Error(`表格流式标准化阶段剩余压缩包体积超出安全上限（${Math.round(maxRepackedBytes / 1024 / 1024)} MB），已提前中止解析。`);
      }
      const isAuxiliary = /^xl\/tables\/table\d+\.xml$/.test(e.name) || e.name === "xl/calcChain.xml";
      const normalizedEntry = await normalizeSpreadsheetMlEntryStream(e, {
        perEntryCap,
        aggregateEntryAllowance: rawAllowance,
        maxCompBytesForEntry,
        maxRepackedBytes,
        isAuxiliary,
      });
      runningEmittedTotal += normalizedEntry.uncompSize - e.uncompSize;
      runningRepackedZipBytes += normalizedEntry.compSize - e.compSlice.length;
      outputEntries.push(normalizedEntry);
      modifiedAny = true;
      continue;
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
    themeXml,
  };
}

export {
  BASE_IGNORE_NODES,
  FALLBACK_IGNORE_NODES,
  MAX_WORKSHEET_ROWS,
  MAX_WORKSHEET_COLS,
  MAX_REPACKED_ZIP_BYTES,
};

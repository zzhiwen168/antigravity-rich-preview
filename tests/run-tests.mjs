#!/usr/bin/env node
import assert from "node:assert/strict";
import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import net from "node:net";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { spawn, spawnSync } from "node:child_process";
import { fileURLToPath, pathToFileURL } from "node:url";

import {
  HOST_RESOURCE_READ_LIMIT_BYTES,
  MAX_MCP_APP_BYTES,
  MAX_MCP_INLINE_BYTES,
  formatByteCount,
  formatOverLimitMessage,
  formatResourceReadFailure,
  isHostOversizeFailure,
  normalizeResourceError,
  parseHostOversizeBytes,
  shouldProbeHostLargeFile,
} from "../mcp/app/resource-error.mjs";
import {
  assertReadablePreviewFile,
  isBlockedExecutable,
  isSensitivePath,
  parseSafeRelativeLocalHref,
} from "../sidecars/file_preview/lib/path-auth.mjs";
import { renderHtmlFile, rewriteHtmlSrcdocHead } from "../sidecars/file_preview/lib/html-renderer.mjs";
import {
  getDataPaths,
  getViewState,
  normalizeViewKey,
  parseSafeExternalHttpUrl,
  pruneMcpBlobs,
  publishTempContentAddressedFile,
  revealFileInOsManager,
  sanitizeViewState,
  saveUploadedFileFromFd,
  saveViewState,
  snapshotFdToContentAddressedFile,
  withSyncFileLock,
  withAsyncFileLock,
} from "../sidecars/file_preview/lib/shared-state.mjs";
import {
  detectDelimiter,
  parseDelimitedFast,
  queryDelimitedPage,
} from "../sidecars/file_preview/lib/csv-fast.mjs";
import {
  REQUIRED_BUNDLE_FILES,
  assertAllowedDownloadUrl,
  assertRequiredRegularFiles,
  checkForUpdates,
  compareSemver,
  getRecoveryJournalPath,
  isValidSemver,
  performPluginUpdate,
  pruneLegacyPreBundleArtifacts,
  recoverInterruptedUpdateIfNeeded,
  safeExtractZipBuffer,
} from "../sidecars/file_preview/lib/plugin-updater.mjs";
import {
  assertAuthorizedSshTarget,
  assertSafeRemotePath,
  buildRemoteCanonicalKey,
  isSensitiveRemotePath,
  normalizeValidatedSpec,
  parseRemotePathSpec,
  parseSshConfigText,
} from "../sidecars/file_preview/lib/ssh-remote.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, "..");

let passed = 0;
let failed = 0;

async function test(name, fn) {
  if (process.env.RICH_PREVIEW_START_LOG) {
    fs.appendFileSync(process.env.RICH_PREVIEW_START_LOG, `STAGE1_TEST:${name}\n`, "utf8");
  }
  try {
    await fn();
    passed++;
    console.log(`  [PASS] ${name}`);
  } catch (err) {
    failed++;
    console.error(`  [FAIL] ${name}`);
    console.error(`         ${err instanceof Error ? err.stack || err.message : String(err)}`);
  }
}

function httpRequest(port, { method = "GET", reqPath = "/", headers = {}, body = null }) {
  return new Promise((resolve, reject) => {
    const payload = body !== null ? (typeof body === "string" ? body : JSON.stringify(body)) : null;
    const reqHeaders = {
      Host: `127.0.0.1:${port}`,
      ...headers,
    };
    if (payload !== null && !reqHeaders["Content-Length"]) {
      reqHeaders["Content-Length"] = Buffer.byteLength(payload);
    }
    const req = http.request(
      {
        host: "127.0.0.1",
        port,
        method,
        path: reqPath,
        headers: reqHeaders,
      },
      (res) => {
        const chunks = [];
        res.on("data", (c) => chunks.push(c));
        res.on("end", () => {
          const text = Buffer.concat(chunks).toString("utf8");
          let json = null;
          try {
            json = JSON.parse(text);
          } catch {
            // non-json response
          }
          resolve({ status: res.statusCode, headers: res.headers, text, json });
        });
      }
    );
    req.on("error", reject);
    if (payload !== null) req.write(payload);
    req.end();
  });
}

// Create a minimal valid stored ZIP archive in pure Node.js (zero deps) for synthetic PPTX testing
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c ^= buf[i];
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makeStoredZip(entries) {
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const { name, data, deflate = false, unixMode = 0, hostOs = 3 } of entries) {
    const nameBuf = Buffer.from(name, "utf8");
    const rawBuf = Buffer.isBuffer(data) ? data : Buffer.from(data, "utf8");
    const dataBuf = deflate ? zlib.deflateRawSync(rawBuf) : rawBuf;
    const method = deflate ? 8 : 0;
    const crc = crc32(rawBuf);

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0, 6);
    local.writeUInt16LE(method, 8);
    local.writeUInt16LE(0, 10);
    local.writeUInt16LE(0, 12);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(dataBuf.length, 18);
    local.writeUInt32LE(rawBuf.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    local.writeUInt16LE(0, 28);
    localParts.push(local, nameBuf, dataBuf);

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE((hostOs << 8) | 20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0, 8);
    central.writeUInt16LE(method, 10);
    central.writeUInt16LE(0, 12);
    central.writeUInt16LE(0, 14);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(dataBuf.length, 20);
    central.writeUInt32LE(rawBuf.length, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt16LE(0, 30);
    central.writeUInt16LE(0, 32);
    central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36);
    central.writeUInt32LE(unixMode ? ((unixMode << 16) >>> 0) : 0, 38);
    central.writeUInt32LE(offset, 42);
    centralParts.push(central, nameBuf);

    offset += local.length + nameBuf.length + dataBuf.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, centralBuf, eocd]);
}

function buildSyntheticPptxWithBgImage() {
  // 1x1 transparent PNG
  const png1x1 = Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=",
    "base64"
  );
  return makeStoredZip([
    {
      name: "ppt/presentation.xml",
      data: `<?xml version="1.0" encoding="UTF-8"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
</p:presentation>`,
    },
    {
      name: "ppt/_rels/presentation.xml.rels",
      data: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`,
    },
    {
      name: "ppt/slides/slide1.xml",
      data: `<?xml version="1.0" encoding="UTF-8"?>
<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:cSld>
    <p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdBg"/></a:blipFill></p:bgPr></p:bg>
    <p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="9144000" cy="914400"/></a:xfrm></p:spPr>
        <p:txBody><a:p><a:r><a:t>Regression Slide Title</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`,
    },
    {
      name: "ppt/slides/_rels/slide1.xml.rels",
      data: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdBg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/bg.png"/>
</Relationships>`,
    },
    {
      name: "ppt/media/bg.png",
      data: png1x1,
    },
  ]);
}

function buildSyntheticOpenpyxlChartXlsx({
  includeBrokenTable = false,
  includeDtd = false,
  includeDtdInContentTypesOnly = false,
  includeDrawings = true,
  utf16Rels = false,
  longEncodingDecl = false,
  malformedRels = false,
  malformedWorkbookXml = false,
  mergeBomb = false,
  manyMergesBomb = false,
  colBomb = false,
  badCellCoord = false,
  sparseLateCol = false,
  nonCanonicalSheetName = null,
  bomPrefixSheetName = false,
  corruptSheetCrc = false,
  deepNestingDepth = 0,
  extraEntryCount = 0,
} = {}) {
  // Reproduces exact openpyxl workbook structure that crashes stock ExcelJS with:
  // "TypeError: Cannot read properties of undefined (reading 'anchors')"
  // Also tests adjacent self-closing + paired sibling elements, namespace-prefixed tags & attributes
  // (other:Target must NOT overwrite unprefixed Target!), comment-wrapped <!DOCTYPE> (must NOT false-positive!),
  // and unconditional DTD rejection in [Content_Types].xml even when zero drawing parts are removed!
  const deepOpen =
    deepNestingDepth > 0
      ? Array.from({ length: deepNestingDepth }, (_, k) => `<x xmlns:n${k % 16}="urn:d:${k}">`).join("")
      : "";
  const deepClose = deepNestingDepth > 0 ? "</x>".repeat(deepNestingDepth) : "";
  const entries = [
    {
      name: "[Content_Types].xml",
      data: `<?xml version="1.0" encoding="UTF-8"?>
${includeDtdInContentTypesOnly ? '<!DOCTYPE Types [<!ENTITY xxe "ct_boom">]>' : ""}
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types" xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>
  ${deepOpen}${includeDrawings ? '<Override PartName="&#x2f;xl&#47;drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' : ""}${deepClose}<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"></Override>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  ${includeDrawings ? '<ct:Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' : ""}
  ${includeDrawings ? '<Override PartName="/xl/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>' : ""}
  ${includeBrokenTable ? '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' : ""}
</Types>`,
    },
    {
      name: "_rels/.rels",
      data: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
    },
    {
      name: "xl/workbook.xml",
      data: malformedWorkbookXml
        ? `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets><sheet name="Broken" sheetId="1"/></workbook>`
        : `<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Polarity" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
    },
    {
      name: "xl/_rels/workbook.xml.rels",
      data: `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>`,
    },
    {
      name: bomPrefixSheetName
        ? "\ufeffxl/worksheets/sheet1.xml"
        : nonCanonicalSheetName || "xl/worksheets/sheet1.xml",
      data: `<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  ${colBomb ? '<cols><col min="1" max="10000000" width="12"/></cols>' : ""}
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Gene</t></is></c><c r="B1" t="inlineStr"><is><t>Score</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>GeneA</t></is></c><c r="B2"><v>42</v></c></row>
    <row r="3"><c r="A3" t="inlineStr"><is><t>Total</t></is></c><c r="B3"><f>SUM(B2:B2)</f><v>42</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>MergedFooter</t></is></c></row>
    ${badCellCoord ? '<row r="5"><c r="A999999"><v>1</v></c></row>' : ""}
    ${sparseLateCol ? '<row r="250"><c r="E250" t="inlineStr"><is><t>LateCol250</t></is></c></row>' : ""}
  </sheetData>
  <mergeCells count="${manyMergesBomb ? 5100 : mergeBomb ? 2 : 1}"><mergeCell ref="A4:B4"/>${mergeBomb ? '<mergeCell ref="A1:XFD1048576"/>' : ""}${manyMergesBomb ? Array.from({ length: 5100 }, (_, k) => `<mergeCell ref="A${k + 10}:B${k + 10}"/>`).join("") : ""}</mergeCells>
  <hyperlinks><hyperlink ref="A2" r:id="rIdLink"/></hyperlinks>
  ${includeDrawings ? '<drawing r:id="rIdDraw"/><legacyDrawing r:id="rIdVml"/>' : ""}
  ${includeBrokenTable ? '<tableParts count="1"><tablePart r:id="rIdTbl"/></tableParts>' : ""}
</worksheet>`,
    },
    {
      name: "xl/worksheets/_rels/sheet1.xml.rels",
      data: (() => {
        const xmlDecl = longEncodingDecl
          ? `<?xml version="1.0"${" ".repeat(360)}encoding="ISO-8859-1"?>`
          : `<?xml version="1.0" encoding="UTF-8"?>`;
        const xmlStr = `${xmlDecl}
<!-- Harmless comment mentioning <!DOCTYPE fake> and <!ENTITY fake> MUST NOT trigger false-positive DTD rejection -->
${includeDtd ? '<!DOCTYPE Relationships [<!ENTITY xxe "boom">]>' : ""}
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:r="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:other="urn:example:other">
  ${includeDrawings ? '<Relationship Id="rIdDraw" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="&#x2f;xl&#47;drawings/drawing1.xml"/>' : ""}<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.org/geneA" other:Target="/xl/drawings/drawing1.xml" TargetMode="External"><?pi a > b </Relationship>?></Relationship>
  ${includeDrawings ? '<r:Relationship Id="rIdVml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="/xl/drawings/commentsDrawing1.vml"/>' : ""}
  ${includeDrawings ? '<Relationship Id="rIdComm" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="/xl/comments/comment1.xml"/>' : ""}
  ${includeBrokenTable ? '<Relationship Id="rIdTbl" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>' : ""}
  ${malformedRels ? '<Relationship Id="rIdBroken" Target="unclosed' : ""}
</Relationships>`;
        return utf16Rels ? Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from(xmlStr, "utf16le")]) : xmlStr;
      })(),
    },
  ];
  if (includeDrawings) {
    entries.push(
      {
        name: "xl/drawings/drawing1.xml",
        data: `<wsDr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><oneCellAnchor><from><col>7</col><colOff>0</colOff><row>10</row><rowOff>0</rowOff></from><ext cx="9360000" cy="3240000"/><graphicFrame><nvGraphicFramePr><cNvPr id="1" name="Chart 1"/><cNvGraphicFramePr/></nvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></graphicFrame><clientData/></oneCellAnchor></wsDr>`,
      },
      {
        name: "xl/drawings/_rels/drawing1.xml.rels",
        data: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>`,
      },
      {
        name: "xl/charts/chart1.xml",
        data: `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>`,
      },
      {
        name: "xl/comments/comment1.xml",
        data: `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Reviewer</author></authors><commentList><comment ref="A2" authorId="0"><text><t>Blue review</t></text></comment></commentList></comments>`,
      },
      {
        name: "xl/drawings/commentsDrawing1.vml",
        data: `<xml xmlns:ns0="urn:schemas-microsoft-com:office:office" xmlns:ns1="urn:schemas-microsoft-com:vml" xmlns:ns2="urn:schemas-microsoft-com:office:excel"><ns1:shape id="_x0000_s1025" type="#_x0000_t202"/></xml>`,
      }
    );
  }
  if (includeBrokenTable) {
    entries.push({
      name: "xl/tables/table1.xml",
      data: `<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="BrokenTable" displayName="BrokenTable" ref="INVALID_REF_NO_COLON"><<<BROKEN_XML`,
    });
  }
  for (let i = 0; i < extraEntryCount; i++) {
    entries.push({ name: `xl/junk/f_${i}.txt`, data: "x" });
  }
  const zipBuf = makeStoredZip(entries);
  if (corruptSheetCrc) {
    const needle = Buffer.from("xl/worksheets/sheet1.xml", "utf8");
    const lastIdx = zipBuf.lastIndexOf(needle);
    if (lastIdx >= 30) {
      zipBuf[lastIdx - 30] ^= 0xff;
    }
  }
  return zipBuf;
}

function buildForgedHeaderDeflateBombXlsx({
  entryMb = 132,
  entryBytes = null,
  forgedUncompSize = 100,
  entryCount = 1,
  forgeLastOnly = false,
  method = 8,
  aliasOverlap = false,
  cdGapBytes = 0,
  eocdCountOverride = null,
} = {}) {
  // Craft valid ASCII-XML DEFLATE/STORE stream(s) with real CRC-32 and controlled header forging
  // so UTF-8/CRC checks pass cleanly and the EXACT targeted ZIP security gate is exercised!
  const rawLen = entryBytes !== null ? entryBytes : entryMb * 1024 * 1024;
  const rawBuf = Buffer.alloc(rawLen, 0x20);
  if (rawLen >= 14) {
    // Pad using chunked <= 512 KiB XML comments so every single comment obeys the 1 MiB token cap while
    // reaching exact rawLen bytes to exercise the targeted per-entry/aggregate ZIP inflation gates!
    rawBuf.write("<w>", 0, "ascii");
    let pos = 3;
    const endPos = rawLen - 4;
    const MAX_CMT_CHUNK = 512 * 1024;
    while (endPos - pos >= 7) {
      const rem = endPos - pos;
      let segLen = rem <= MAX_CMT_CHUNK ? rem : MAX_CMT_CHUNK;
      if (rem > MAX_CMT_CHUNK && rem - segLen < 7) segLen = rem - 7;
      rawBuf.write("<!--", pos, "ascii");
      rawBuf.write("-->", pos + segLen - 3, "ascii");
      pos += segLen;
    }
    rawBuf.write("</w>", endPos, "ascii");
  } else if (rawLen >= 7) {
    rawBuf.write("<w>", 0, "ascii");
    rawBuf.write("</w>", rawLen - 4, "ascii");
  }
  const crc = crc32(rawBuf);
  const payload = method === 8 ? zlib.deflateRawSync(rawBuf, { level: 9 }) : rawBuf;
  const localParts = [];
  const centralParts = [];
  let offset = 0;
  for (let i = 0; i < entryCount; i++) {
    const nameBuf = Buffer.from(`xl/worksheets/sheet${i + 1}.xml`, "utf8");
    const entryUncomp = forgeLastOnly ? (i === entryCount - 1 ? forgedUncompSize : rawLen) : forgedUncompSize;
    const entryOffset = aliasOverlap ? 0 : offset;
    if (!aliasOverlap || i === 0) {
      const local = Buffer.alloc(30);
      local.writeUInt32LE(0x04034b50, 0);
      local.writeUInt16LE(20, 4);
      local.writeUInt16LE(method, 8);
      local.writeUInt32LE(crc, 14);
      local.writeUInt32LE(payload.length, 18);
      local.writeUInt32LE(entryUncomp, 22);
      local.writeUInt16LE(nameBuf.length, 26);
      localParts.push(local, nameBuf, payload);
      offset += local.length + nameBuf.length + payload.length;
    }
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(method, 10);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(payload.length, 20);
    central.writeUInt32LE(entryUncomp, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(entryOffset, 42);
    centralParts.push(central, nameBuf);
  }
  const cdOff = offset;
  const centralBuf = Buffer.concat(centralParts);
  const gapBuf = cdGapBytes > 0 ? Buffer.alloc(cdGapBytes, 0x41) : Buffer.alloc(0);
  const eocdCount = eocdCountOverride !== null ? eocdCountOverride : entryCount;
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(eocdCount, 8);
  eocd.writeUInt16LE(eocdCount, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(cdOff, 16);
  return Buffer.concat([...localParts, centralBuf, gapBuf, eocd]);
}

function startMcpClient(env, opts = {}) {
  const proc = spawn(process.execPath, [path.join(REPO_ROOT, "mcp", "dist", "server.mjs")], {
    stdio: ["pipe", "pipe", "pipe"],
    env: { ...process.env, ...env },
  });

  let nextId = 1;
  let buf = "";
  const pending = new Map();
  const stdoutDecoder = new TextDecoder("utf-8");

  proc.stdout.on("data", (chunk) => {
    buf += stdoutDecoder.decode(chunk, { stream: true });
    const lines = buf.split(/\r?\n/);
    buf = lines.pop() || "";
    for (const line of lines) {
      if (!line.trim()) continue;
      try {
        const msg = JSON.parse(line);
        if (msg.method && msg.id !== undefined && typeof opts.onServerRequest === "function") {
          Promise.resolve(opts.onServerRequest(msg.method, msg.params || {}))
            .then((result) => {
              proc.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", id: msg.id, result: result ?? {} })}\n`);
            })
            .catch((err) => {
              proc.stdin.write(
                `${JSON.stringify({
                  jsonrpc: "2.0",
                  id: msg.id,
                  error: { code: -32603, message: err instanceof Error ? err.message : String(err) },
                })}\n`
              );
            });
          continue;
        }
        if (msg.id && pending.has(msg.id)) {
          const { resolve } = pending.get(msg.id);
          pending.delete(msg.id);
          resolve(msg);
        }
      } catch {
        // ignore
      }
    }
  });

  const rpc = (method, params = {}, timeoutMs = 60000) =>
    new Promise((resolve, reject) => {
      const id = nextId++;
      const timer = setTimeout(() => {
        pending.delete(id);
        reject(new Error(`MCP RPC timeout: ${method}`));
      }, timeoutMs);
      pending.set(id, {
        resolve: (msg) => {
          clearTimeout(timer);
          resolve(msg);
        },
      });
      proc.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", id, method, params })}\n`);
    });

  const close = () => {
    try {
      proc.kill();
    } catch {
      // ignore
    }
  };

  return { proc, rpc, close };
}

function startSidecarStandalone(env) {
  return new Promise((resolve, reject) => {
    const proc = spawn(
      process.execPath,
      [path.join(REPO_ROOT, "sidecars", "file_preview", "dist", "main.mjs"), "--standalone-port=0"],
      {
        stdio: ["ignore", "pipe", "pipe"],
        env: { ...process.env, ...env },
      }
    );

    let out = "";
    let errOut = "";
    let port = null;
    let token = null;

    const timer = setTimeout(() => {
      try {
        proc.kill();
      } catch {}
      reject(new Error(`Sidecar startup timed out. stdout=${out} stderr=${errOut}`));
    }, 15000);

    proc.stderr.on("data", (c) => {
      errOut += c.toString("utf8");
    });
    proc.stdout.on("data", (c) => {
      out += c.toString("utf8");
      const mPort = out.match(/http:\/\/127\.0\.0\.1:(\d+)/);
      const mTok = out.match(/RICH_PREVIEW_TOKEN=([a-f0-9]+)/i);
      if (mPort) port = Number(mPort[1]);
      if (mTok) token = mTok[1];
      if (port && token) {
        clearTimeout(timer);
        resolve({
          proc,
          port,
          token,
          close: () => {
            try {
              proc.kill();
            } catch {}
          },
        });
      }
    });
  });
}

// =========================================================================
// Test Execution
// =========================================================================

const tmpBase = fs.mkdtempSync(path.join(os.tmpdir(), "rp-test-"));
const dataDir = path.join(tmpBase, "data");
const wsDir = path.join(tmpBase, "workspace");
const outsideDir = path.join(tmpBase, "outside");
fs.mkdirSync(dataDir, { recursive: true });
fs.mkdirSync(wsDir, { recursive: true });
fs.mkdirSync(outsideDir, { recursive: true });
process.env.RICH_PREVIEW_DATA_DIR = dataDir;

const pluginJson = JSON.parse(fs.readFileSync(path.join(REPO_ROOT, "plugin.json"), "utf8"));

console.log(`\nRunning Rich File Preview v${pluginJson.version} regression suite...`);
const DIST_ARTIFACTS = ["mcp/dist/file-viewer.html", "mcp/dist/server.mjs", "sidecars/file_preview/dist/main.mjs"];
const manifestArg = process.argv.find((a) => a === "--require-manifest" || a.startsWith("--require-manifest="));
let pinnedDistSha = null;
if (manifestArg !== undefined) {
  const manifestPath = manifestArg.includes("=") ? manifestArg.slice("--require-manifest=".length).trim() : "";
  assert.ok(manifestPath && fs.existsSync(manifestPath), `Fail-closed: required manifest missing (${manifestPath || "empty"})`);
  pinnedDistSha = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
  assert.ok(
    pinnedDistSha !== null && typeof pinnedDistSha === "object" && !Array.isArray(pinnedDistSha),
    "Fail-closed: manifest JSON must be a non-null plain object"
  );
  for (const rel of DIST_ARTIFACTS) {
    assert.equal(typeof pinnedDistSha[rel], "string", `Fail-closed: manifest missing required key ${rel}`);
    assert.match(pinnedDistSha[rel], /^[a-f0-9]{64}$/, `Fail-closed: invalid sha256 in manifest for ${rel}`);
  }
}
for (const rel of DIST_ARTIFACTS) {
  const fp = path.join(REPO_ROOT, rel);
  assert.ok(fs.existsSync(fp), `Fail-closed: missing required prebuilt bundle: ${rel}`);
}
const actualDistSha = {};
for (const rel of DIST_ARTIFACTS) {
  const fp = path.join(REPO_ROOT, rel);
  actualDistSha[rel] = crypto.createHash("sha256").update(fs.readFileSync(fp)).digest("hex");
  if (pinnedDistSha) {
    assert.equal(
      actualDistSha[rel],
      pinnedDistSha[rel],
      `Fail-closed: pinned SHA-256 mismatch for ${rel}: expected ${pinnedDistSha[rel]}, got ${actualDistSha[rel]}`
    );
  }
}
for (const rel of DIST_ARTIFACTS) {
  console.log(`  [SHA256] ${rel}: ${actualDistSha[rel]}`);
}
console.log("");

try {
  // 1. Manifest, packaging & static security assertions
  await test("plugin.json matches v1 schema & repo has zero node_modules", () => {
    assert.equal(pluginJson.name, "rich-preview");
    assert.equal(typeof pluginJson.version, "string");
    assert.match(pluginJson.version, /^\d+\.\d+\.\d+$/);
    assert.equal(typeof pluginJson.repository, "string");
    assert.ok(pluginJson.repository.startsWith("https://"));
    assert.equal(fs.existsSync(path.join(REPO_ROOT, "node_modules")), false);
    assert.equal(fs.existsSync(path.join(REPO_ROOT, "mcp", "node_modules")), false);
    assert.equal(fs.existsSync(path.join(REPO_ROOT, "sidecars", "file_preview", "node_modules")), false);
  });

  await test("all 5 sidecar classic vendor bundles and prebuilt dist files exist (no type=module in index.html)", () => {
    const vendors = [
      "jszip.min.js",
      "docx-preview.min.js",
      "pdf-bundle.js",
      "marked.min.js",
      "purify.min.js",
    ];
    for (const v of vendors) {
      assert.ok(
        fs.existsSync(path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "vendor", v)),
        `Missing vendor: ${v}`
      );
    }
    const indexHtml = fs.readFileSync(
      path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "index.html"),
      "utf8"
    );
    assert.ok(!indexHtml.includes('type="module"'), "Sidecar index.html must use classic scripts, never type=module");
    assert.ok(indexHtml.includes('for="filePicker"'), "Empty state pick button must bind directly to #filePicker");
    const viewerPath = path.join(REPO_ROOT, "mcp", "dist", "file-viewer.html");
    assert.ok(fs.existsSync(viewerPath), "Missing mcp/dist/file-viewer.html");
    assert.ok(fs.statSync(viewerPath).size < 10 * 1024 * 1024, "Viewer bundle exceeds 10 MiB limit");
    assert.ok(fs.existsSync(path.join(REPO_ROOT, "mcp", "dist", "server.mjs")));
    assert.ok(fs.existsSync(path.join(REPO_ROOT, "sidecars", "file_preview", "dist", "main.mjs")));
  });

  await test("Sidecar UI sandbox never combines allow-scripts with allow-same-origin & sanitizes Markdown", () => {
    const appJs = fs.readFileSync(path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "app.js"), "utf8");
    const noComments = appJs.replace(/\/\*[\s\S]*?\*\/|\/\/.*$/gm, "");
    assert.ok(!noComments.includes("allow-same-origin"), "allow-same-origin must not appear in Sidecar UI code");
    assert.ok(!noComments.includes("allow-forms"), "allow-forms must not be granted to preview iframes");
    assert.ok(!noComments.includes("allow-top-navigation"), "allow-top-navigation must not appear in Sidecar UI code");
    assert.ok(!noComments.includes("allow-popups-to-escape-sandbox"), "allow-popups-to-escape-sandbox must not be granted");
    assert.ok(
      noComments.includes("allow-scripts allow-popups allow-modals allow-downloads"),
      "Isolated local interactive sandbox token missing"
    );
    assert.ok(noComments.includes('? "allow-scripts"'), "Remote HTML opt-in must use minimal sandbox='allow-scripts'");
    assert.ok(noComments.includes("htmlAllowScripts: !isRemote"), "Remote HTML must default to scriptless sandbox");
    assert.ok(noComments.includes("DOMPurify.sanitize") || noComments.includes("dp.sanitize("), "Markdown/HTML rendering must sanitize via DOMPurify");
    assert.ok(!noComments.includes("ALLOWED_URI_REGEXP"), "Sidecar UI must NOT pass narrow ALLOWED_URI_REGEXP that strips inline SVG geometry attributes");
    assert.ok(noComments.includes('addHook("uponSanitizeAttribute"'), "Sidecar UI must enforce URI/SVG restrictions via uponSanitizeAttribute hook");
    assert.ok(noComments.includes('removeHook("uponSanitizeAttribute"'), "Sidecar UI must remove DOMPurify hook in finally");
    assert.ok(noComments.includes('"animate"') && noComments.includes('"set"'), "Sidecar static HTML sanitizer must forbid SVG SMIL animation tags");
    assert.ok(noComments.includes("excel-grid-canvas"), "Compact scrollable spreadsheet canvas missing");
    assert.ok(noComments.includes("复制绝对路径"), "Right-click Copy Path menu missing");
    assert.ok(noComments.includes("复制相对路径"), "Right-click Copy Relative Path menu missing");
    assert.ok(noComments.includes("在资源管理器中显示"), "Right-click Show in Explorer menu missing");
    assert.ok(noComments.includes("/api/ssh/hosts"), "Sidecar SSH host discovery wiring missing");
    const sidecarCss = fs.readFileSync(path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "styles.css"), "utf8");
    const viewerCss = fs.readFileSync(path.join(REPO_ROOT, "mcp", "app", "viewer.css"), "utf8");
    assert.match(sidecarCss, /\.pdf-page-wrap\s*\{[^}]*flex-shrink:\s*0/, ".pdf-page-wrap must set flex-shrink: 0");
    assert.match(viewerCss, /\.rp-pdf-page\s*\{[^}]*flex-shrink:\s*0/, ".rp-pdf-page must set flex-shrink: 0");
  });

  await test("MCP App bundle defaults host-verified local HTML to isolated interactive mode (configurable), bridges links & clipboard safely, & preserves Safe Static fallback", () => {
    const src = fs.readFileSync(path.join(REPO_ROOT, "mcp", "app", "viewer.mjs"), "utf8");
    const srcNoComments = src.replace(/\/\*[\s\S]*?\*\/|\/\/.*$/gm, "");
    assert.ok(srcNoComments.includes("defaultTrustHtmlInteractive: true"), "MCP App HTML viewer must default defaultTrustHtmlInteractive to true");
    assert.ok(srcNoComments.includes("canEnterInteractiveHtml"), "Host-verified + configurable interactive gate missing");
    assert.ok(srcNoComments.includes("isCurrentLoadHostVerified"), "Interactive execution must still require direct host read verification");
    assert.ok(!srcNoComments.includes("trustedLocal"), "MCP App viewer must NOT rely on unverified server trustedLocal heuristics");
    assert.ok(!srcNoComments.includes("preserveOptIn"), "Saving edited HTML must always re-verify via hostWriteVerified");
    assert.ok(!srcNoComments.includes("与外网完全隔离"), "Interactive opt-in tooltip must not overclaim full outbound network isolation");
    assert.ok(srcNoComments.includes("hasExplicitUserInteractiveOptIn"), "Explicit per-doc user opt-in guard missing");
    assert.ok(srcNoComments.includes("e.isTrusted"), "Interactive opt-in click must verify event.isTrusted");
    assert.ok(!srcNoComments.includes("allow-same-origin"), "MCP App viewer must NEVER grant allow-same-origin to untrusted HTML");
    assert.ok(!srcNoComments.includes("allow-top-navigation"), "MCP App viewer must NEVER grant allow-top-navigation");
    assert.ok(!srcNoComments.includes("allow-forms"), "MCP App viewer must NEVER grant allow-forms");
    assert.ok(!srcNoComments.includes("allow-popups"), "MCP App viewer must NEVER grant allow-popups");
    assert.ok(!srcNoComments.includes("allow-downloads"), "MCP App viewer must NEVER grant allow-downloads");
    assert.ok(
      srcNoComments.includes('sandbox", "allow-scripts"'),
      "Interactive HTML must run inside minimal sandbox='allow-scripts'"
    );
    assert.ok(
      srcNoComments.includes('allow", "clipboard-write"'),
      "Interactive HTML iframe must request clipboard-write feature policy"
    );
    assert.ok(
      srcNoComments.includes('sandbox", ""'),
      "Safe static HTML must run inside scriptless sandbox='' iframe"
    );
    assert.ok(srcNoComments.includes("connect-src 'none'"), "Interactive MCP App HTML must restrict subresource/Fetch CSP");
    assert.ok(srcNoComments.includes("injectInteractiveOpaqueShim"), "Opaque storage/history/link/clipboard shim missing");
    assert.ok(srcNoComments.includes("app.openLink") && srcNoComments.includes("app_open_external_url"), "External link bridge (host openLink + fallback) missing");
    assert.ok(srcNoComments.includes("app_write_clipboard") && srcNoComments.includes("copyTextReliably"), "3-tier clipboard bridge missing");
    assert.ok(srcNoComments.includes("__rpReply") && srcNoComments.includes("document.activeElement === iframe"), "One-way replyToken isolation & iframe focus guard missing");
    assert.ok(srcNoComments.includes("if (!state.settingsHydrated) return false"), "Settings hydration must fail closed before auto-enabling Interactive");
    assert.ok(srcNoComments.includes("parseSafeExternalHttpUrl"), "Parent external URL validator missing");
    assert.ok(srcNoComments.includes("formatResourceReadFailure"), "MCP App viewer must preserve and surface real host resource-read errors");
    assert.ok(srcNoComments.includes("normalizeResourceError"), "MCP App viewer must preserve structured host rejection objects");
    assert.equal(MAX_MCP_INLINE_BYTES, 12 * 1024 * 1024, "MCP App inline base64 limit must stay at 12 MiB");
    assert.equal(MAX_MCP_APP_BYTES, 50 * 1024 * 1024, "MCP App large-file & chunk upload limit must align with 50 MiB server cap");
    assert.ok(!srcNoComments.includes("ALLOWED_URI_REGEXP"), "MCP App viewer must NOT pass narrow ALLOWED_URI_REGEXP that strips inline SVG geometry attributes");
    assert.ok(srcNoComments.includes('addHook("uponSanitizeAttribute"'), "MCP App viewer must enforce URI/SVG restrictions via uponSanitizeAttribute hook");
    assert.ok(srcNoComments.includes('removeHook("uponSanitizeAttribute"'), "MCP App viewer must remove DOMPurify hook in finally");
    assert.ok(srcNoComments.includes('"animate"') && srcNoComments.includes('"set"'), "MCP App static HTML sanitizer must forbid SVG SMIL animation tags");
    assert.ok(!srcNoComments.includes("hud-tabs-row"), "Redundant HUD tab bar must be removed from MCP App viewer");
    const bundle = fs.readFileSync(path.join(REPO_ROOT, "mcp", "dist", "file-viewer.html"), "utf8");
    assert.ok(bundle.includes("安全静态"), "Safe static HTML toggle missing from MCP App bundle");
    assert.ok(bundle.includes("信任并启用交互"), "Explicit per-doc interactive opt-in button missing");
    assert.ok(bundle.includes("默认交互:"), "Persistent defaultTrustHtmlInteractive toggle missing from MCP App bundle");
    assert.ok(bundle.includes("隔离沙箱打开"), "Sidecar isolated sandbox handoff button missing");
    assert.ok(bundle.includes("rp-xl-canvas"), "Scrollable Excel canvas missing");
    assert.ok(bundle.includes("50行/页"), "50-row pagination option missing");
    assert.ok(bundle.includes("首行表头"), "Sticky header toggle missing");
    assert.ok(bundle.includes("本地零延迟引擎"), "Zero-round-trip local CSV engine missing");
    assert.ok(bundle.includes("rp-col-resizer"), "Drag column resizer missing");
    assert.ok(!bundle.includes('id="rp-tabbar"'), "Redundant #rp-tabbar must be removed from MCP App bundle");
    assert.ok(!bundle.includes("hud-tabs-row"), "Redundant HUD tab strip must be removed from MCP App bundle");

    // Verify parseSafeExternalHttpUrl strictly allows http/https and rejects dangerous protocols/credentials
    assert.equal(
      parseSafeExternalHttpUrl("https://docs.google.com/document/d/abc123/edit?tab=t.m8o83z11bb7o#heading=h.1"),
      "https://docs.google.com/document/d/abc123/edit?tab=t.m8o83z11bb7o#heading=h.1"
    );
    assert.equal(parseSafeExternalHttpUrl("javascript:alert(1)"), null);
    assert.equal(parseSafeExternalHttpUrl("file:///C:/Windows/win.ini"), null);
    assert.equal(parseSafeExternalHttpUrl("data:text/html,<script>alert(1)</script>"), null);
    assert.equal(parseSafeExternalHttpUrl("vbscript:msgbox(1)"), null);
    assert.equal(parseSafeExternalHttpUrl("https://docs.google.com@evil.example/"), null);
    assert.equal(parseSafeExternalHttpUrl("https://example.com/\r\nbad"), null);
    assert.equal(parseSafeExternalHttpUrl("https://example.com/" + "a".repeat(5000)), null);
  });

  await test("MCP App resource-error classifier preserves structured objects, prioritizes status codes over text, and blocks filename false positives", () => {
    const f = { name: "bench.xlsx" };
    const miss = new Error("该标签页缓存内容已过期，请重新点击文件打开。");

    // 1. Plain-object errors keep structured fields & never stringify to "[object Object]"
    const obj413 = normalizeResourceError({ status: 413, message: "Request failed" });
    const msg413 = formatResourceReadFailure(f, obj413, miss);
    assert.ok(msg413.includes("超出宿主单次读取上限"), "Plain-object status 413 must classify as oversize");
    assert.ok(msg413.includes("Request failed") && !msg413.includes("[object Object]"));

    const obj413Bare = formatResourceReadFailure(f, normalizeResourceError({ status: 413 }), miss);
    assert.ok(obj413Bare.includes("超出宿主单次读取上限") && obj413Bare.includes("HTTP 413") && !obj413Bare.includes("[object Object]"));

    // 2. Structured 404 / 413 / ENOENT (number, numeric string, nested error.code, empty-status shadow) ALWAYS take precedence
    const conflict404 = formatResourceReadFailure(
      f,
      normalizeResourceError({ status: 404, message: "payload too large / exceeds size limit" }),
      miss
    );
    assert.ok(conflict404.includes("宿主文件句柄已失效"), "Structured 404 must override oversize text");
    assert.ok(!conflict404.includes("超出宿主单次读取上限"));

    const strCode404 = formatResourceReadFailure(
      f,
      normalizeResourceError({ code: "404", message: "payload too large" }),
      miss
    );
    assert.ok(strCode404.includes("宿主文件句柄已失效"), "String numeric code '404' must override oversize text");
    assert.ok(!strCode404.includes("超出宿主单次读取上限"));

    const nestedCode413 = formatResourceReadFailure(
      f,
      normalizeResourceError({ error: { code: 413 }, message: "Request failed" }),
      miss
    );
    assert.ok(nestedCode413.includes("超出宿主单次读取上限"), "Nested error.code 413 must classify as oversize");
    assert.ok(nestedCode413.includes("Request failed"));

    const shadowedStatus = formatResourceReadFailure(
      f,
      normalizeResourceError({ status: "", statusCode: 404, message: "payload too large" }),
      miss
    );
    assert.ok(shadowedStatus.includes("宿主文件句柄已失效"), "Empty status string must not shadow valid statusCode 404");
    assert.ok(!shadowedStatus.includes("超出宿主单次读取上限"));

    const conflictEnoent = formatResourceReadFailure(
      f,
      normalizeResourceError({ code: "ENOENT", message: "file exceeds size limit" }),
      miss
    );
    assert.ok(conflictEnoent.includes("宿主文件句柄已失效"), "Structured ENOENT must override oversize text");
    assert.ok(!conflictEnoent.includes("超出宿主单次读取上限"));

    // 2b. No-message conflict: matched classifying field MUST be displayed (never shadowed by unrelated earlier string)
    const noMsgConflict413 = formatResourceReadFailure(
      f,
      normalizeResourceError({ status: "UNKNOWN", code: 413 }),
      miss
    );
    assert.ok(noMsgConflict413.includes("超出宿主单次读取上限") && noMsgConflict413.includes("宿主返回：HTTP 413"));
    assert.ok(!noMsgConflict413.includes("UNKNOWN"));

    const noMsgConflictEnoent = formatResourceReadFailure(
      f,
      normalizeResourceError({ status: "UNKNOWN", code: "ENOENT" }),
      miss
    );
    assert.ok(noMsgConflictEnoent.includes("宿主文件句柄已失效") && noMsgConflictEnoent.includes("宿主返回：ENOENT"));
    assert.ok(!noMsgConflictEnoent.includes("UNKNOWN"));

    // 3. Opaque plain object with unknown status or empty fields never renders "[object Object]"
    const obj500 = formatResourceReadFailure(f, normalizeResourceError({ status: 500 }), miss);
    assert.ok(obj500.includes("HTTP 500") && !obj500.includes("[object Object]"));
    const objEmpty = formatResourceReadFailure(f, normalizeResourceError({ foo: "bar" }), miss);
    assert.ok(objEmpty.includes("宿主未返回文件内容") && !objEmpty.includes("[object Object]"));

    // 4. Filename, path (including dotted+spaced directory names), URI path, and request-ID false positives MUST stay generic
    for (const genericErr of [
      "Could not read /reports/too large.xlsx",
      "Could not read /reports/file too large.xlsx",
      "Could not read /reports.v2 archive/file too large.xlsx",
      "Could not read C:\\docs.v2 archive\\payload too large.xlsx",
      "Could not read /reports/size limit.xlsx",
      "Could not read antigravity-file://reports/expired.xlsx",
      "Could not read antigravity-file://reports/doc.xlsx:expired/child",
      "Could not read antigravity-file://reports/doc.xlsx?ref=report.txt:expired",
      "Could not read https://example.com/doc.xlsx?ref=report.txt:expired",
      "Could not read https://example.com/doc.xlsx#sec.txt:expired",
      "Invalid payload (request 413)",
      "Unknown internal error: /reports/404.xlsx",
      "Failed to parse 10MB_report.xlsx",
    ]) {
      const out = formatResourceReadFailure(f, new Error(genericErr), miss);
      assert.ok(out.includes(`宿主读取「bench.xlsx」失败：${genericErr}`), `Expected generic branch for: ${genericErr}`);
      assert.ok(!out.includes("超出宿主单次读取上限"), `False oversize on: ${genericErr}`);
      assert.ok(!out.includes("宿主文件句柄已失效"), `False expired-handle on: ${genericErr}`);
    }

    // 4b. Real oversize & expired-handle predicates OUTSIDE paths/URIs (with or without space after ":") MUST classify positively!
    for (const posOversize of [
      "Could not read /reports/big.xlsx: file is too large",
      "Could not read /reports.v2 archive/big.xlsx: file is too large",
      "File /a/b.xlsx is too large compared to /c/d.xlsx",
      "antigravity-file://reports/doc.xlsx:file is too large",
    ]) {
      const out = formatResourceReadFailure(f, new Error(posOversize), miss);
      assert.ok(out.includes("超出宿主单次读取上限"), `Expected oversize for: ${posOversize}`);
    }
    for (const posExpired of [
      "antigravity-file://reports/doc.xlsx expired",
      "antigravity-file://reports/doc.xlsx: expired",
      "antigravity-file://reports/doc.xlsx:expired",
      "antigravity-file://reports/doc.xlsx:handle expired",
      "http://127.0.0.1:8080/reports/doc.xlsx: expired",
    ]) {
      const out = formatResourceReadFailure(f, new Error(posExpired), miss);
      assert.ok(out.includes("宿主文件句柄已失效"), `Expected expired-handle for: ${posExpired}`);
    }

    // 4c. Real Antigravity host 10 MiB error parser & probe gate (structured 404 or non-10MiB limit MUST NOT trigger probe!)
    const realHostErr = new Error(
      "MCP error -32603: antigravity-file://650b8a2b-1445-4048-bcf9-24ef4da2dbdd/Submodule_database_benchmark_v2.1_rebuilt_BLUE_REVIEW.xlsx is 11433187 bytes, exceeds limit of 10485760"
    );
    assert.deepEqual(
      parseHostOversizeBytes(realHostErr, "Submodule_database_benchmark_v2.1_rebuilt_BLUE_REVIEW.xlsx"),
      { actualBytes: 11433187, limitBytes: 10485760 }
    );
    assert.deepEqual(
      shouldProbeHostLargeFile({ name: "Submodule_database_benchmark_v2.1_rebuilt_BLUE_REVIEW.xlsx" }, realHostErr),
      { actualBytes: 11433187, limitBytes: HOST_RESOURCE_READ_LIMIT_BYTES }
    );
    assert.equal(
      shouldProbeHostLargeFile(
        f,
        normalizeResourceError({ status: 404, message: "is 11433187 bytes, exceeds limit of 10485760" })
      ),
      null,
      "Structured 404 carrying oversize text MUST NOT trigger workspace probe"
    );
    assert.equal(
      shouldProbeHostLargeFile(f, new Error("is 11433187 bytes, exceeds limit of 5242880")),
      null,
      "Non-10MiB limit MUST NOT trigger workspace probe"
    );
    // Exact 10 MiB / 50 MiB / 50 MiB+1 boundary alignment between shouldProbeHostLargeFile and MAX_MCP_APP_BYTES
    assert.equal(
      shouldProbeHostLargeFile(f, new Error(`is ${HOST_RESOURCE_READ_LIMIT_BYTES} bytes, exceeds limit of ${HOST_RESOURCE_READ_LIMIT_BYTES}`)),
      null,
      "Exact 10 MiB (not > 10 MiB) MUST NOT trigger workspace probe"
    );
    assert.deepEqual(
      shouldProbeHostLargeFile(f, new Error(`is ${MAX_MCP_APP_BYTES} bytes, exceeds limit of ${HOST_RESOURCE_READ_LIMIT_BYTES}`)),
      { actualBytes: MAX_MCP_APP_BYTES, limitBytes: HOST_RESOURCE_READ_LIMIT_BYTES },
      "Exact 50 MiB MUST parse cleanly for probe"
    );
    assert.deepEqual(
      shouldProbeHostLargeFile(f, new Error(`is ${MAX_MCP_APP_BYTES + 1} bytes, exceeds limit of ${HOST_RESOURCE_READ_LIMIT_BYTES}`)),
      { actualBytes: MAX_MCP_APP_BYTES + 1, limitBytes: HOST_RESOURCE_READ_LIMIT_BYTES },
      "50 MiB + 1 B parses actualBytes so viewer skips probe and shows over-50MiB message"
    );
    assert.equal(isHostOversizeFailure({ name: "Submodule_database_benchmark_v2.1_rebuilt_BLUE_REVIEW.xlsx" }, realHostErr), true);
    assert.equal(
      parseHostOversizeBytes(
        new Error("Could not read /reports/11433187 bytes exceeds limit of 10485760.xlsx"),
        "bench.xlsx"
      ),
      null
    );

    // 5. >320 char prefix classifies BEFORE display truncation
    const longOversize = formatResourceReadFailure(f, new Error("X".repeat(350) + " Resource exceeds 10MB limit"), miss);
    assert.ok(longOversize.includes("超出宿主单次读取上限") && longOversize.includes("…"));

    // 6. Over-limit message uses MiB + approximate 2-decimal ceiling + fixed en-US literal byte counts (independent of prod helper)
    const overMsg = formatOverLimitMessage(MAX_MCP_APP_BYTES + 1);
    assert.ok(overMsg.includes("约 50.01 MiB"), `Expected '约 50.01 MiB', got: ${overMsg}`);
    assert.ok(overMsg.includes("精确 52,428,801 字节"), `Expected literal '精确 52,428,801 字节', got: ${overMsg}`);
    assert.ok(overMsg.includes("50 MiB（52,428,800 字节）"), `Expected literal '50 MiB（52,428,800 字节）', got: ${overMsg}`);
    assert.equal(formatByteCount(52428801), "52,428,801");

    // 7. Generic host read failure (e.g. renamed/moved/deleted file or restarted handle) MUST explain likely cause
    //    AND NEVER advertise a nonexistent "选择本地文件直接渲染" button unless allowLocalPicker is actually true!
    const failedToReadErr = new Error(
      "MCP error -32603: Failed to read antigravity-file://649f4b9a-f60c-4959-8be2-8490e36654f8/Supplementary_Table_S9_Subgroup_Performance.xlsx"
    );
    const genericNoPicker = formatResourceReadFailure(
      { name: "Supplementary_Table_S9_Subgroup_Performance.xlsx" },
      failedToReadErr,
      miss
    );
    assert.ok(genericNoPicker.includes("原文件可能已被重命名、移动或删除"), `Got: ${genericNoPicker}`);
    assert.ok(!genericNoPicker.includes("选择本地文件直接渲染"), `Ghost button text on default generic failure: ${genericNoPicker}`);

    const genericWithPicker = formatResourceReadFailure(
      { name: "Supplementary_Table_S9_Subgroup_Performance.xlsx" },
      failedToReadErr,
      miss,
      { allowLocalPicker: true }
    );
    assert.ok(genericWithPicker.includes("原文件可能已被重命名、移动或删除"), `Got: ${genericWithPicker}`);
    assert.ok(genericWithPicker.includes("点击下方「选择本地文件直接渲染」"), `Expected picker hint when button rendered: ${genericWithPicker}`);

    const over50WithPickerFlag = formatResourceReadFailure(
      f,
      new Error(`is ${MAX_MCP_APP_BYTES + 1024} bytes, exceeds limit of ${HOST_RESOURCE_READ_LIMIT_BYTES}`),
      miss,
      { overLocalCapBytes: MAX_MCP_APP_BYTES + 1024, allowLocalPicker: true }
    );
    assert.ok(over50WithPickerFlag.includes("超出内置 50 MiB 预览上限"));
    assert.ok(!over50WithPickerFlag.includes("选择本地文件直接渲染"), `Over-50MiB error MUST NOT advertise local picker: ${over50WithPickerFlag}`);

    const expiredNoPicker = formatResourceReadFailure(f, new Error("antigravity-file://reports/doc.xlsx: expired"), miss);
    assert.ok(!expiredNoPicker.includes("选择本地文件直接渲染"));
    const expiredWithPicker = formatResourceReadFailure(f, new Error("antigravity-file://reports/doc.xlsx: expired"), miss, {
      allowLocalPicker: true,
    });
    assert.ok(expiredWithPicker.includes("点击下方「选择本地文件直接渲染」"));

    // scanIncomplete advice MUST also obey allowLocalPicker gating!
    const scanIncNoPicker = formatResourceReadFailure(f, realHostErr, miss, {
      scanIncomplete: true,
      allowLocalPicker: false,
    });
    assert.ok(scanIncNoPicker.includes("无法确认候选文件唯一性"));
    assert.ok(!scanIncNoPicker.includes("请手动选择本地文件"), `scanIncomplete leaked picker advice: ${scanIncNoPicker}`);
    assert.ok(!scanIncNoPicker.includes("选择本地文件直接渲染"), `scanIncomplete leaked picker button hint: ${scanIncNoPicker}`);
  });

  await test("SSH remote parser, path security guards, config parser & remote HTML asset confinement", () => {
    // Windows local paths & non-SSH URLs must NEVER be parsed as SSH specs
    assert.equal(parseRemotePathSpec("C:\\Users\\demo\\report.html"), null);
    assert.equal(parseRemotePathSpec("D:/work/slides.pptx"), null);
    assert.equal(parseRemotePathSpec("https://example.com/a.html"), null);
    assert.equal(parseRemotePathSpec("file:///D:/work/a.html"), null);

    // Supported SSH formats
    const s1 = parseRemotePathSpec("myserver-sz:/home/zhangzhiwen/report.html");
    assert.equal(s1.host, "myserver-sz");
    assert.equal(s1.remotePath, "/home/zhangzhiwen/report.html");
    assert.equal(s1.displayUri, "myserver-sz:/home/zhangzhiwen/report.html");

    const s2 = parseRemotePathSpec("myserver-sz:~/agent_tmp/demo.pdf");
    assert.equal(s2.host, "myserver-sz");
    assert.equal(s2.remotePath, "~/agent_tmp/demo.pdf");

    const s3 = parseRemotePathSpec("ssh://alice@192.168.11.100:1022/~/out/deck.pptx");
    assert.equal(s3.user, "alice");
    assert.equal(s3.host, "192.168.11.100");
    assert.equal(s3.port, 1022);
    assert.equal(s3.remotePath, "~/out/deck.pptx");

    const s4 = parseRemotePathSpec("/var/data/a.csv", { sshHost: "myserver-sz" });
    assert.equal(s4.host, "myserver-sz");
    assert.equal(s4.remotePath, "/var/data/a.csv");

    // Host conflict, SSH flag injection & control characters must throw
    assert.throws(() => parseRemotePathSpec("other:/a.html", { sshHost: "myserver-sz" }), /冲突/);
    assert.throws(() => parseRemotePathSpec("/a.html", { sshHost: "-oProxyCommand=id" }), /无效的 SSH 主机名/);
    assert.throws(() => parseRemotePathSpec("myserver-sz:/a.html\nrm -rf /"), /非法控制字符/);

    // Remote sensitive & executable path guards
    assert.equal(isSensitiveRemotePath("/home/u/.ssh/id_rsa"), true);
    assert.equal(isSensitiveRemotePath("/etc/shadow"), true);
    assert.equal(isSensitiveRemotePath("/proc/self/environ"), true);
    assert.equal(isSensitiveRemotePath("/dev/zero"), true);
    assert.equal(isSensitiveRemotePath("/home/u/proj/.env.production"), true);
    assert.equal(isSensitiveRemotePath("/home/u/cert.pem"), true);
    assert.throws(() => assertSafeRemotePath("/home/u/deploy.sh"), /可执行/);
    assert.equal(assertSafeRemotePath("~/results/report.html"), "~/results/report.html");

    // ~/.ssh/config parsing: skips wildcards and never leaks IdentityFile
    const parsedHosts = parseSshConfigText(`
      # comment
      Host *
        ServerAliveInterval 60
      Host myserver-sz
        HostName 192.168.11.100
        Port 1022
        User zhangzhiwen
        IdentityFile ~/.ssh/id_ed25519
      Host prod-? gpu-node
        HostName 10.0.0.5
        User ops
    `);
    assert.equal(parsedHosts.length, 2);
    assert.deepEqual(parsedHosts[0], {
      alias: "myserver-sz",
      hostName: "192.168.11.100",
      user: "zhangzhiwen",
      port: 1022,
    });
    assert.equal(parsedHosts[1].alias, "gpu-node");
    assert.equal("identityFile" in parsedHosts[0], false);

    // Remote cached HTML must NOT inline sibling files when allowLocalAssetInlining: false
    const remoteHtmlDir = path.join(wsDir, "remote_cache_sim");
    fs.mkdirSync(remoteHtmlDir, { recursive: true });
    fs.writeFileSync(path.join(remoteHtmlDir, "sibling.css"), "body{background:red}", "utf8");
    const remHtml = path.join(remoteHtmlDir, "cached.html");
    fs.writeFileSync(remHtml, '<!doctype html><html><head><link rel="stylesheet" href="sibling.css"></head><body>Hi</body></html>', "utf8");
    const renderedNoInline = renderHtmlFile(remHtml, { allowLocalAssetInlining: false });
    assert.equal(renderedNoInline.inlinedAssets, 0);
    assert.ok(!renderedNoInline.html.includes("background:red"), "Remote cached HTML must not inline sibling cache files");
    // Object-entry validation, canonical case preservation & strict configured-host + user/port binding
    assert.throws(() => normalizeValidatedSpec({ host: "-oProxyCommand=id", remotePath: "/a.html" }), /无效的 SSH 主机名/);
    const tmpSshCfg = path.join(tmpBase, "test_ssh_config");
    fs.writeFileSync(
      tmpSshCfg,
      "Host test-srv\n  HostName 10.0.0.1\n  User alice\n  Port 2222\n",
      "utf8"
    );
    assert.throws(
      () => assertAuthorizedSshTarget(normalizeValidatedSpec({ host: "unlisted-evil-host-99999.invalid", remotePath: "/a.html" }), { sshConfigPath: tmpSshCfg }),
      /未在 ~\/\.ssh\/config 中配置/
    );
    assert.throws(
      () => assertAuthorizedSshTarget(normalizeValidatedSpec({ host: "test-srv", user: "root", remotePath: "/a.html" }), { sshConfigPath: tmpSshCfg }),
      /禁止覆盖.*用户名/
    );
    assert.throws(
      () => assertAuthorizedSshTarget(normalizeValidatedSpec({ host: "test-srv", port: 22, remotePath: "/a.html" }), { sshConfigPath: tmpSshCfg }),
      /禁止覆盖.*端口/
    );
    assert.equal(
      assertAuthorizedSshTarget(normalizeValidatedSpec({ host: "test-srv", remotePath: "/a.html" }), { sshConfigPath: tmpSshCfg }).alias,
      "test-srv"
    );
    const kUpper = buildRemoteCanonicalKey({ host: "MyServer-SZ", user: "Alice", remotePath: "/Home/Report.html" });
    const kLower = buildRemoteCanonicalKey({ host: "myserver-sz", user: "Alice", remotePath: "/Home/report.html" });
    assert.notEqual(kUpper, kLower, "POSIX remote path case MUST be preserved in canonical keys");
    assert.equal(
      buildRemoteCanonicalKey({ host: "MyServer-SZ", user: "Alice", remotePath: "/Home/Report.html" }),
      buildRemoteCanonicalKey({ host: "myserver-sz", user: "Alice", remotePath: "/Home/Report.html" }),
      "SSH host alias case should normalize cleanly"
    );

    // Tag-aware HTML srcdoc rewriter: strips real <base> tags, skips <template>/<textarea>/<script>, injects default-src 'none' remote CSP
    const trickyHtml = `<!doctype html><html><head><base href="http://127.0.0.1:9999/" /><base target="_self"><!-- <base href="ignored"> --><template><head><base href="inert"></head></template><textarea><base href="kept-in-ta"></textarea><script>var s = "<base href=kept-in-js>";</script></head><body>Hi</body></html>`;
    const rewrittenRemote = rewriteHtmlSrcdocHead(trickyHtml, { includeShim: true, isRemote: true, allowScripts: true });
    assert.ok(!rewrittenRemote.includes("http://127.0.0.1:9999/"), "Real author <base href> must be stripped");
    assert.ok(!rewrittenRemote.includes('target="_self"'), "Real author <base target> must be stripped");
    assert.ok(rewrittenRemote.includes('<base href="about:srcdoc" />'), "Trusted about:srcdoc base must be injected");
    assert.ok(rewrittenRemote.includes("default-src 'none'") && rewrittenRemote.includes("connect-src 'none'"), "Remote HTML must inject zero-network default-src 'none' CSP");
    assert.ok(rewrittenRemote.includes("form-action 'none'"), "HTML must block form submissions via CSP");
    assert.ok(rewrittenRemote.includes("kept-in-ta") && rewrittenRemote.includes("kept-in-js"), "Fake <base> inside raw-text tags must stay untouched");
    const rewrittenRemoteDefault = rewriteHtmlSrcdocHead(trickyHtml, { isRemote: true });
    assert.ok(rewrittenRemoteDefault.includes("script-src 'none'"), "Direct rewriteHtmlSrcdocHead({ isRemote: true }) must default to script-src 'none'");

    // Fail-closed: renderHtmlFile WITHOUT explicit source="local" & allowLocalAssetInlining=true MUST NOT inline sibling files AND MUST default to script-src 'none'!
    const renderedDefault = renderHtmlFile(remHtml);
    assert.equal(renderedDefault.inlinedAssets, 0, "Omitting source='local' must fail closed with zero asset inlining");
    assert.ok(renderedDefault.html.includes("default-src 'none'"), "Omitting source='local' must default to strict remote CSP");
    assert.ok(renderedDefault.html.includes("script-src 'none'"), "Remote HTML must default to script-src 'none' when inlineScripts is omitted");

    assert.ok(renderedNoInline.html.startsWith("<!doctype html>"), "Injected preamble must never precede DOCTYPE");
    assert.ok(renderedNoInline.html.includes('<base href="about:srcdoc" />'), "HTML srcdoc must isolate base URI to prevent recursive Sidecar nesting on #anchor links");
    const renderedInteractiveLocal = renderHtmlFile(remHtml, { source: "local", allowLocalAssetInlining: false, inlineScripts: true });
    assert.ok(renderedInteractiveLocal.html.includes("scrollIntoView"), "Interactive HTML opaque shim must handle in-page #anchor scrolling");
  });

  await test("Office COM PowerShell scripts enforce AutomationSecurity=3 and PID ownership", () => {
    const pptPs1 = fs.readFileSync(
      path.join(REPO_ROOT, "sidecars", "file_preview", "lib", "scripts", "export-ppt.ps1"),
      "utf8"
    );
    const wordPs1 = fs.readFileSync(
      path.join(REPO_ROOT, "sidecars", "file_preview", "lib", "scripts", "export-word-pdf.ps1"),
      "utf8"
    );
    for (const [label, src] of [
      ["export-ppt.ps1", pptPs1],
      ["export-word-pdf.ps1", wordPs1],
    ]) {
      const secIdx = src.indexOf("AutomationSecurity = 3");
      const openIdx = src.indexOf(".Open(");
      assert.ok(secIdx > 0 && openIdx > secIdx, `${label} must set AutomationSecurity = 3 BEFORE Open()`);
      assert.ok(src.includes("$prePids"), `${label} must snapshot pre-existing PIDs`);
    }
    const wordCodeOnly = wordPs1.replace(/#.*$/gm, "");
    assert.ok(!wordCodeOnly.includes("[Type]::Missing"), "export-word-pdf.ps1 must not pass [Type]::Missing to late-bound Word COM Open()");
  });

  // 2. Unit tests: path-auth, locks, html-renderer
  await test("path-auth blocks sensitive credentials, executables, and outside-root paths", () => {
    const envFile = path.join(wsDir, ".env");
    const exeFile = path.join(wsDir, "calc.exe");
    const okFile = path.join(wsDir, "notes.md");
    const outFile = path.join(outsideDir, "other.md");
    fs.writeFileSync(envFile, "SECRET=1");
    fs.writeFileSync(exeFile, "MZ");
    fs.writeFileSync(okFile, "# Hello");
    fs.writeFileSync(outFile, "# Outside");

    assert.equal(isSensitivePath(envFile), true);
    assert.equal(isSensitivePath(path.join(wsDir, ".ssh", "id_rsa")), true);
    assert.equal(isBlockedExecutable(exeFile), true);
    assert.equal(isBlockedExecutable(path.join(wsDir, "run.ps1")), true);

    assert.throws(() => assertReadablePreviewFile(envFile, { allowedRoots: [wsDir] }), /敏感/);
    assert.throws(() => assertReadablePreviewFile(exeFile, { allowedRoots: [wsDir] }), /可执行/);
    assert.throws(() => assertReadablePreviewFile(outFile, { allowedRoots: [wsDir] }), /范围/);

    const ok = assertReadablePreviewFile(okFile, { allowedRoots: [wsDir] });
    assert.equal(ok.stat.isFile(), true);
  });

  await test("html-renderer confines relative assets to baseDir and blocks ../ traversal", () => {
    const pageDir = path.join(wsDir, "deck");
    fs.mkdirSync(pageDir, { recursive: true });
    fs.writeFileSync(path.join(pageDir, "ok.css"), "body { color: #123456; }");
    fs.writeFileSync(path.join(wsDir, "parent-secret.css"), "body { content: 'LEAKED'; }");
    const htmlPath = path.join(pageDir, "index.html");
    fs.writeFileSync(
      htmlPath,
      `<!doctype html><html><head>
        <link rel="stylesheet" href="./ok.css">
        <link rel="stylesheet" href="../parent-secret.css">
        <link rel="stylesheet" href="../.env">
      </head><body><h1>Deck</h1></body></html>`
    );

    const rendered = renderHtmlFile(htmlPath, { source: "local", allowLocalAssetInlining: true });
    assert.ok(rendered.html.includes("#123456"), "Same-dir CSS should be inlined");
    assert.ok(!rendered.html.includes("LEAKED"), "Parent-dir CSS traversal must be blocked");
    assert.ok(!rendered.html.includes("SECRET=1"), ".env must never be inlined");
    assert.ok(rendered.html.includes('data-rp-shim="1"'), "Opaque-origin storage shim must be injected");
    assert.ok(rendered.blockedAssets >= 2);
  });

  await test("HTML horizontal overflow guards, sticky bottom dock, flex-start sizing & presentation protection work across MCP App and Sidecar", () => {
    const viewerCss = fs.readFileSync(path.join(REPO_ROOT, "mcp", "app", "viewer.css"), "utf8");
    const sidecarCss = fs.readFileSync(path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "styles.css"), "utf8");
    const viewerJs = fs.readFileSync(path.join(REPO_ROOT, "mcp", "app", "viewer.mjs"), "utf8");
    const sidecarAppJs = fs.readFileSync(path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "app.js"), "utf8");

    // 1. Scroll containers must NEVER use flexbox justify-content: center (which clips left edge on overflow)
    assert.match(viewerCss, /\.rp-html-outer\s*\{[^}]*justify-content:\s*flex-start/, ".rp-html-outer must use justify-content: flex-start");
    assert.doesNotMatch(viewerCss, /\.rp-html-outer\s*\{[^}]*justify-content:\s*center/, ".rp-html-outer must NOT use justify-content: center");
    assert.match(viewerCss, /\.rp-html-sizer\s*\{/, ".rp-html-sizer wrapper missing from viewer.css");
    assert.match(viewerCss, /\.rp-html-outer::-webkit-scrollbar/, ".rp-html-outer scrollbar styling missing");

    assert.match(sidecarCss, /\.html-viewport-wrap\s*\{[^}]*justify-content:\s*flex-start/, ".html-viewport-wrap must use justify-content: flex-start");
    assert.doesNotMatch(sidecarCss, /\.html-viewport-wrap\s*\{[^}]*justify-content:\s*center/, ".html-viewport-wrap must NOT use justify-content: center");
    assert.match(sidecarCss, /\.html-iframe-sizer\s*\{/, ".html-iframe-sizer wrapper missing from styles.css");
    assert.match(sidecarCss, /\.html-viewport-wrap::-webkit-scrollbar/, ".html-viewport-wrap scrollbar styling missing");

    // 2. Both viewers provide Safe Static table-flow/scroll classification, separate guard <style>, Interactive sticky dock, and 1:1 desktop zoom
    assert.ok(viewerJs.includes('data-rp-table-flow') && viewerJs.includes('data-rp-table-scroll'), "MCP App Safe Static must distinguish safe table-flow vs clipping-ancestor table-scroll");
    assert.ok(viewerJs.includes('[data-rp-table-scroll="1"] { overflow: auto !important; }'), "MCP App Safe Static must enforce overflow: auto !important on bounded table-scroll wrappers to prevent vertical truncation on overflow:hidden cards");
    assert.ok(viewerJs.includes('<style data-rp-overflow-guard="1">'), "MCP App Safe Static must isolate overflow guard in its own <style> block");
    assert.ok(viewerJs.includes("__rp_hscroll_host__") && viewerJs.includes("rp-hscroll-host"), "MCP App interactive shim must inject custom-tag Shadow-DOM horizontal scroll dock");
    assert.ok(viewerJs.includes('querySelectorAll("table,pre,pre > code")'), "MCP App scanScrollers must exclude bare inline <code> tags to prevent scan starvation");
    assert.ok(viewerJs.includes("rpStaticZoom100") && viewerJs.includes("hudZoom100"), "MCP App must expose 1:1 scrollable desktop zoom in both Safe Static and Interactive modes");
    assert.ok(sidecarAppJs.includes('data-rp-table-flow') && sidecarAppJs.includes('data-rp-table-scroll'), "Sidecar Safe Remote Static must distinguish safe table-flow vs clipping-ancestor table-scroll");
    assert.ok(sidecarAppJs.includes('[data-rp-table-scroll="1"] { overflow: auto !important; }'), "Sidecar Safe Remote Static must enforce overflow: auto !important on bounded table-scroll wrappers");
    assert.ok(sidecarAppJs.includes('<style data-rp-overflow-guard="1">'), "Sidecar Safe Remote Static must isolate overflow guard in its own <style> block");
    assert.ok(sidecarAppJs.includes('data-hz="100"'), "Sidecar must expose 1:1 scrollable desktop zoom");

    // 3. html-renderer shim & scriptless overflow guard respect presentation vs standard scrolling reports (incl. hyphenated classes, @media print & descendant CSS selectors)
    const wideReport = `<!doctype html><html><head><style>html{height:100%;overflow-y:scroll}@media print{body{overflow:hidden}}.modal-open body{overflow:hidden}body{margin:0}.table-wrap{overflow-x:auto}</style></head><body><div class="slide-in scroll-reveal card-deck"><div class="table-wrap"><table><tr><td>Wide</td></tr></table></div></div></body></html>`;
    const localInteractive = rewriteHtmlSrcdocHead(wideReport, { isRemote: false, allowScripts: true });
    assert.ok(localInteractive.includes("__rp_hscroll_host__"), "Local interactive HTML must include sticky horizontal scrollbar dock");
    assert.ok(localInteractive.includes('querySelectorAll("table,pre,pre > code")'), "Sidecar scanScrollers must exclude bare inline <code> tags");
    assert.ok(!localInteractive.includes('data-rp-overflow-guard="1"'), "Interactive HTML relies on runtime dock rather than static overflow guard");

    const localStatic = rewriteHtmlSrcdocHead(wideReport, { isRemote: false, allowScripts: false });
    assert.ok(localStatic.includes('data-rp-overflow-guard="1"'), "Non-presentation HTML with hyphenated classes (slide-in/scroll-reveal/card-deck), @media print, and .modal-open body must receive overflow guard");
    assert.ok(localStatic.includes(") { overflow: auto !important; }"), "Local scriptless overflow guard must enforce overflow: auto !important so overflow:hidden table cards never vertically truncate");
    assert.ok(localStatic.indexOf('data-rp-overflow-guard="1"') > localStatic.indexOf("</style>"), "Local scriptless overflow guard must be emitted AFTER author styles");
    assert.ok(!localStatic.includes('data-rp-shim="1"'), "Scriptless local HTML must not inject script shim");

    const slideDeck = `<!doctype html><html><head><style>html,body{height:100vh;overflow:hidden}</style></head><body><div class="slide-stage"><div class="slide">1</div></div></body></html>`;
    const deckStatic = rewriteHtmlSrcdocHead(slideDeck, { isRemote: false, allowScripts: false });
    assert.ok(!deckStatic.includes('data-rp-overflow-guard="1"'), "Presentation slide decks must NOT receive overflow-x:auto override");

    const splitOverflowDeck = `<!doctype html><html><head><style>html,body{height:100svh;overflow-x:hidden;overflow-y:hidden}</style></head><body><div>Deck</div></body></html>`;
    assert.ok(!rewriteHtmlSrcdocHead(splitOverflowDeck, { isRemote: false, allowScripts: false }).includes('data-rp-overflow-guard="1"'), "100svh + overflow-y:hidden deck must be recognized as presentation");

    const remoteStatic = rewriteHtmlSrcdocHead(wideReport, { isRemote: true, allowScripts: false });
    assert.ok(!remoteStatic.includes('data-rp-shim="1"'), "Remote scriptless HTML must never inject scripts");
    assert.ok(remoteStatic.includes("script-src 'none'"), "Remote scriptless HTML must enforce script-src 'none'");
  });

  await test("cross-process sync and async file locks use OS-kernel crash-released mutexes with zero lost updates", async () => {
    const r1 = withSyncFileLock("unit_sync", () => 42);
    assert.equal(r1, 42);
    const r2 = await withAsyncFileLock("unit_async", async () => "ok");
    assert.equal(r2, "ok");

    // Reentrancy & invalid-timeout validation guards
    assert.throws(
      () => withSyncFileLock("reentrant_guard", () => withSyncFileLock("reentrant_guard", () => 1)),
      /Reentrant sync lock acquisition rejected/
    );
    assert.throws(() => withSyncFileLock("bad_timeout", () => 1, { timeoutMs: NaN }), RangeError);
    assert.throws(() => withSyncFileLock("bad_timeout", () => 1, { timeoutMs: 0 }), RangeError);
    await assert.rejects(() => withAsyncFileLock("bad_timeout", async () => 1, { timeoutMs: -5 }), RangeError);

    const lockDataDir = getDataPaths().dataDir;
    const sharedStateUrl = new URL("../sidecars/file_preview/lib/shared-state.mjs", import.meta.url).href;

    // 1. Real 2-process live contention test with explicit stdin handshake & pre-registered exit promise (zero timing flake!):
    // Child holds sync lock until parent signals release via stdin; parent MUST time out on BOTH sync & async,
    // MUST NOT break live lock, MUST NOT execute callback, and MUST NOT overwrite child's committed state!
    const stateOutPath = path.join(tmpBase, "lock_contend_out.txt");
    const childCode = `
      import fs from "node:fs";
      import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      withSyncFileLock("contend_two_proc", () => {
        process.stdout.write("LOCKED\\n");
        const b = Buffer.alloc(1);
        try { fs.readSync(0, b, 0, 1, null); } catch {}
        fs.writeFileSync(${JSON.stringify(stateOutPath)}, "child_committed", "utf8");
      }, { timeoutMs: 3000 });
    `;
    const child = spawn(process.execPath, ["--input-type=module", "-e", childCode], {
      env: { ...process.env, RICH_PREVIEW_DATA_DIR: lockDataDir },
      stdio: ["pipe", "pipe", "pipe"],
    });
    const childExited = new Promise((resolve) => child.once("exit", resolve));
    await new Promise((resolve, reject) => {
      let out = "";
      const t = setTimeout(() => reject(new Error("Lock holder child did not acquire lock in time")), 8000);
      child.stdout.on("data", (d) => {
        out += d.toString("utf8");
        if (out.includes("LOCKED")) {
          clearTimeout(t);
          resolve();
        }
      });
      child.once("exit", (code) => {
        if (!out.includes("LOCKED")) {
          clearTimeout(t);
          reject(new Error(`Lock holder exited early with code ${code}`));
        }
      });
    });

    let parentRan = false;
    assert.throws(
      () =>
        withSyncFileLock(
          "contend_two_proc",
          () => {
            parentRan = true;
            fs.writeFileSync(stateOutPath, "parent_clobber", "utf8");
          },
          { timeoutMs: 150 }
        ),
      /Timed out waiting for sync file lock/,
      "Contended withSyncFileLock MUST throw on timeout and MUST NOT break live holder's lock"
    );
    assert.equal(parentRan, false, "Timed-out waiter MUST NOT execute callback");

    // Also verify withAsyncFileLock contends on the EXACT SAME OS-kernel lock as withSyncFileLock!
    await assert.rejects(
      () => withAsyncFileLock("contend_two_proc", async () => "bad", { timeoutMs: 120 }),
      /Timed out waiting for cross-process lock/,
      "withAsyncFileLock MUST serialize on the exact same OS-kernel lock as withSyncFileLock"
    );

    // Signal child to commit & release, then await pre-registered exit promise
    child.stdin.end("G\n");
    await childExited;
    assert.equal(
      fs.readFileSync(stateOutPath, "utf8"),
      "child_committed",
      "Child's committed state MUST remain intact without clobbering"
    );

    // 2. Real OS-kernel SIGKILL crash recovery for BOTH sync AND async holders:
    const runWorker = (code) =>
      new Promise((resolve, reject) => {
        const p = spawn(process.execPath, ["--input-type=module", "-e", code], {
          env: { ...process.env, RICH_PREVIEW_DATA_DIR: lockDataDir },
          stdio: "pipe",
        });
        let err = "";
        p.stderr.on("data", (d) => (err += d.toString("utf8")));
        p.once("exit", (codeExit) => (codeExit === 0 ? resolve() : reject(new Error(`Worker exited ${codeExit}: ${err}`))));
      });

    // 2a. Sync holder killed with SIGKILL -> 2 concurrent waiters recover cleanly (counter 0 -> 1 -> 2)
    const crashSyncCode = `
      import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      withSyncFileLock("crash_sigkill_sync", () => {
        process.stdout.write("HELD\\n");
        const arr = new Int32Array(new SharedArrayBuffer(4));
        Atomics.wait(arr, 0, 0, 30000);
      }, { timeoutMs: 3000 });
    `;
    const crashSyncHolder = spawn(process.execPath, ["--input-type=module", "-e", crashSyncCode], {
      env: { ...process.env, RICH_PREVIEW_DATA_DIR: lockDataDir },
      stdio: ["ignore", "pipe", "pipe"],
    });
    const syncCrashExit = new Promise((resolve) => crashSyncHolder.once("exit", (code, signal) => resolve({ code, signal })));
    await new Promise((resolve, reject) => {
      let out = "";
      const t = setTimeout(() => reject(new Error("Sync crash holder did not acquire lock")), 8000);
      crashSyncHolder.stdout.on("data", (d) => {
        out += d.toString("utf8");
        if (out.includes("HELD")) { clearTimeout(t); resolve(); }
      });
      crashSyncHolder.once("exit", (code) => {
        if (!out.includes("HELD")) { clearTimeout(t); reject(new Error(`Sync crash holder exited early: ${code}`)); }
      });
    });
    crashSyncHolder.kill("SIGKILL");
    const syncExitInfo = await syncCrashExit;
    assert.ok(
      syncExitInfo.signal === "SIGKILL" || syncExitInfo.code !== 0,
      `Expected forced SIGKILL termination of sync holder, got code=${syncExitInfo.code} signal=${syncExitInfo.signal}`
    );

    const counterPath = path.join(tmpBase, "crash_recover_counter.txt");
    fs.writeFileSync(counterPath, "0", "utf8");
    const syncWorkerCode = `
      import fs from "node:fs";
      import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      withSyncFileLock("crash_sigkill_sync", () => {
        const cur = Number(fs.readFileSync(${JSON.stringify(counterPath)}, "utf8").trim());
        const arr = new Int32Array(new SharedArrayBuffer(4));
        Atomics.wait(arr, 0, 0, 80);
        fs.writeFileSync(${JSON.stringify(counterPath)}, String(cur + 1), "utf8");
      }, { timeoutMs: 4000 });
    `;
    await Promise.all([runWorker(syncWorkerCode), runWorker(syncWorkerCode)]);
    assert.equal(
      fs.readFileSync(counterPath, "utf8").trim(),
      "2",
      "After SIGKILL crash of sync holder, two concurrent waiters MUST immediately recover and serialize (counter=2)"
    );

    // 2b. Bidirectional: Async holder blocks Sync waiter -> Async holder killed with SIGKILL -> Sync + Async waiters recover (0 -> 1 -> 2)
    const crashAsyncCode = `
      import { withAsyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      await withAsyncFileLock("crash_sigkill_async", async () => {
        process.stdout.write("ASYNC_HELD\\n");
        await new Promise((r) => setTimeout(r, 30000));
      }, { timeoutMs: 3000 });
    `;
    const crashAsyncHolder = spawn(process.execPath, ["--input-type=module", "-e", crashAsyncCode], {
      env: { ...process.env, RICH_PREVIEW_DATA_DIR: lockDataDir },
      stdio: ["ignore", "pipe", "pipe"],
    });
    const asyncCrashExit = new Promise((resolve) => crashAsyncHolder.once("exit", (code, signal) => resolve({ code, signal })));
    await new Promise((resolve, reject) => {
      let out = "";
      const t = setTimeout(() => reject(new Error("Async crash holder did not acquire lock")), 8000);
      crashAsyncHolder.stdout.on("data", (d) => {
        out += d.toString("utf8");
        if (out.includes("ASYNC_HELD")) { clearTimeout(t); resolve(); }
      });
      crashAsyncHolder.once("exit", (code) => {
        if (!out.includes("ASYNC_HELD")) { clearTimeout(t); reject(new Error(`Async crash holder exited early: ${code}`)); }
      });
    });
    assert.throws(
      () => withSyncFileLock("crash_sigkill_async", () => "bad", { timeoutMs: 120 }),
      /Timed out waiting for sync file lock/,
      "withSyncFileLock MUST block while withAsyncFileLock holds the same OS-kernel lock"
    );
    crashAsyncHolder.kill("SIGKILL");
    const asyncExitInfo = await asyncCrashExit;
    assert.ok(
      asyncExitInfo.signal === "SIGKILL" || asyncExitInfo.code !== 0,
      `Expected forced SIGKILL termination of async holder, got code=${asyncExitInfo.code} signal=${asyncExitInfo.signal}`
    );

    const asyncCounterPath = path.join(tmpBase, "crash_async_recover_counter.txt");
    fs.writeFileSync(asyncCounterPath, "0", "utf8");
    const recoverSyncAfterAsync = `
      import fs from "node:fs";
      import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      withSyncFileLock("crash_sigkill_async", () => {
        const cur = Number(fs.readFileSync(${JSON.stringify(asyncCounterPath)}, "utf8").trim());
        const arr = new Int32Array(new SharedArrayBuffer(4));
        Atomics.wait(arr, 0, 0, 60);
        fs.writeFileSync(${JSON.stringify(asyncCounterPath)}, String(cur + 1), "utf8");
      }, { timeoutMs: 4000 });
    `;
    const recoverAsyncAfterAsync = `
      import fs from "node:fs";
      import { withAsyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      await withAsyncFileLock("crash_sigkill_async", async () => {
        const cur = Number(fs.readFileSync(${JSON.stringify(asyncCounterPath)}, "utf8").trim());
        await new Promise((r) => setTimeout(r, 60));
        fs.writeFileSync(${JSON.stringify(asyncCounterPath)}, String(cur + 1), "utf8");
      }, { timeoutMs: 4000 });
    `;
    await Promise.all([runWorker(recoverSyncAfterAsync), runWorker(recoverAsyncAfterAsync)]);
    assert.equal(
      fs.readFileSync(asyncCounterPath, "utf8").trim(),
      "2",
      "After SIGKILL crash of async holder, mixed sync+async waiters MUST recover and serialize (counter=2)"
    );

    // 3. Mixed 2-sync + 2-async 4-process rapid release/reacquire stress test: 4 x 5 = exact 20!
    const stressPath = path.join(tmpBase, "rapid_handoff_counter.txt");
    fs.writeFileSync(stressPath, "0", "utf8");
    const stressSyncCode = `
      import fs from "node:fs";
      import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      for (let i = 0; i < 5; i++) {
        withSyncFileLock("rapid_handoff_mixed", () => {
          const cur = Number(fs.readFileSync(${JSON.stringify(stressPath)}, "utf8").trim());
          const arr = new Int32Array(new SharedArrayBuffer(4));
          Atomics.wait(arr, 0, 0, 12);
          fs.writeFileSync(${JSON.stringify(stressPath)}, String(cur + 1), "utf8");
        }, { timeoutMs: 12000 });
      }
    `;
    const stressAsyncCode = `
      import fs from "node:fs";
      import { withAsyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      for (let i = 0; i < 5; i++) {
        await withAsyncFileLock("rapid_handoff_mixed", async () => {
          const cur = Number(fs.readFileSync(${JSON.stringify(stressPath)}, "utf8").trim());
          await new Promise((r) => setTimeout(r, 12));
          fs.writeFileSync(${JSON.stringify(stressPath)}, String(cur + 1), "utf8");
        }, { timeoutMs: 12000 });
      }
    `;
    await Promise.all([
      runWorker(stressSyncCode),
      runWorker(stressSyncCode),
      runWorker(stressAsyncCode),
      runWorker(stressAsyncCode),
    ]);
    assert.equal(
      fs.readFileSync(stressPath, "utf8").trim(),
      "20",
      "2 sync + 2 async concurrent processes x 5 rapid handoffs MUST produce exact counter=20 (zero lost updates)"
    );

    // 4. Nested outer lock A + inner lock B TIMEOUT regression + stray peer socket drain test:
    // Child holds nested_inner_b -> Parent holds nested_outer_a -> inner B times out -> while STILL inside outer A,
    // verify ANOTHER process attempting nested_outer_a STILL times out (outer A was NEVER dropped!)!
    const innerHolderCode = `
      import fs from "node:fs";
      import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
      withSyncFileLock("nested_inner_b", () => {
        process.stdout.write("INNER_HELD\\n");
        const b = Buffer.alloc(1);
        try { fs.readSync(0, b, 0, 1, null); } catch {}
      }, { timeoutMs: 3000 });
    `;
    const innerHolder = spawn(process.execPath, ["--input-type=module", "-e", innerHolderCode], {
      env: { ...process.env, RICH_PREVIEW_DATA_DIR: lockDataDir },
      stdio: ["pipe", "pipe", "pipe"],
    });
    const innerHolderExited = new Promise((resolve) => innerHolder.once("exit", resolve));
    await new Promise((resolve, reject) => {
      let out = "";
      const t = setTimeout(() => reject(new Error("Inner lock holder did not acquire nested_inner_b")), 8000);
      innerHolder.stdout.on("data", (d) => {
        out += d.toString("utf8");
        if (out.includes("INNER_HELD")) { clearTimeout(t); resolve(); }
      });
      innerHolder.once("exit", (code) => {
        if (!out.includes("INNER_HELD")) { clearTimeout(t); reject(new Error(`Inner holder exited early: ${code}`)); }
      });
    });
    try {
      const outerProbeCode = `
        import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
        try {
          withSyncFileLock("nested_outer_a", () => { process.exit(2); }, { timeoutMs: 120 });
        } catch (err) {
          if (/Timed out waiting for sync file lock/.test(String(err))) process.exit(0);
          process.exit(3);
        }
      `;
      let innerTimedOut = false;
      withSyncFileLock("nested_outer_a", () => {
        assert.throws(
          () => withSyncFileLock("nested_inner_b", () => "bad", { timeoutMs: 120 }),
          /Timed out waiting for sync file lock/,
          "Inner nested_inner_b MUST time out while held by child"
        );
        innerTimedOut = true;
        // Synchronously probe nested_outer_a from a separate OS process while we STILL hold outer A!
        const probeRes = spawnSync(process.execPath, ["--input-type=module", "-e", outerProbeCode], {
          env: { ...process.env, RICH_PREVIEW_DATA_DIR: lockDataDir },
          timeout: 8000,
        });
        assert.equal(probeRes.status, 0, "External process MUST remain excluded from nested_outer_a after inner B timeout");
      }, { timeoutMs: 2000 });
      assert.equal(innerTimedOut, true);
    } finally {
      innerHolder.stdin.end("G\n");
      await innerHolderExited;
    }

    // 4b. Deterministic stray peer socket connection test:
    // Child holds stray_peer_lock via stdin handshake -> parent actively connects to the live OS pipe/socket,
    // observes connect + proactive server-side destroy/close BEFORE release is even signaled -> then signals release
    // and confirms prompt completion (<500ms)!
    if (process.platform === "win32" || process.platform === "linux") {
      const peerScopeHash = crypto
        .createHash("sha256")
        .update(`${path.resolve(getDataPaths().locksDir).toLowerCase()}|stray_peer_lock`)
        .digest("hex")
        .slice(0, 32);
      const peerSockTarget =
        process.platform === "win32"
          ? `\\\\.\\pipe\\antigravity-rich-preview-${peerScopeHash}`
          : `\0antigravity-rich-preview-${peerScopeHash}`;
      const peerHolderCode = `
        import fs from "node:fs";
        import { withSyncFileLock } from ${JSON.stringify(sharedStateUrl)};
        withSyncFileLock("stray_peer_lock", () => {
          process.stdout.write("PEER_LOCK_HELD\\n");
          const b = Buffer.alloc(1);
          try { fs.readSync(0, b, 0, 1, null); } catch {}
        }, { timeoutMs: 3000 });
        process.stdout.write("PEER_LOCK_RELEASED\\n");
      `;
      const peerHolder = spawn(process.execPath, ["--input-type=module", "-e", peerHolderCode], {
        env: { ...process.env, RICH_PREVIEW_DATA_DIR: lockDataDir },
        stdio: ["pipe", "pipe", "pipe"],
      });
      const peerHolderExited = new Promise((resolve) => peerHolder.once("exit", (code) => resolve(code)));
      let holderOut = "";
      let resolveHeld;
      let resolveReleased;
      const heldP = new Promise((r) => (resolveHeld = r));
      const releasedP = new Promise((r) => (resolveReleased = r));
      peerHolder.stdout.on("data", (d) => {
        holderOut += d.toString("utf8");
        if (holderOut.includes("PEER_LOCK_HELD")) resolveHeld();
        if (holderOut.includes("PEER_LOCK_RELEASED")) resolveReleased();
      });
      try {
        await Promise.race([
          heldP,
          new Promise((_, rej) => setTimeout(() => rej(new Error("Peer lock holder did not acquire lock")), 8000)),
        ]);
        // Actively connect to the live kernel pipe/socket while holder still holds the lock, WITHOUT client self-close!
        const peerResult = await new Promise((resolve, reject) => {
          const t = setTimeout(() => reject(new Error("Stray peer was not proactively closed by lock server")), 4000);
          let connected = false;
          const sock = net.connect(peerSockTarget, () => {
            connected = true;
          });
          sock.on("error", () => {
            // ECONNRESET after server destroys socket is expected
          });
          sock.once("close", () => {
            clearTimeout(t);
            resolve({ connected });
          });
        });
        assert.equal(peerResult.connected, true, "Stray peer MUST establish real connection to live lock socket before release");
        const tRel = Date.now();
        peerHolder.stdin.end("G\n");
        await Promise.race([
          releasedP,
          new Promise((_, rej) => setTimeout(() => rej(new Error("Lock release stalled after stray peer")), 4000)),
        ]);
        assert.ok(Date.now() - tRel < 1000, "Release MUST complete promptly after stray peer connection");
        assert.equal(await peerHolderExited, 0);
      } finally {
        try { peerHolder.stdin.end(); } catch {}
        try { peerHolder.kill("SIGKILL"); } catch {}
      }
    }

    // 5. Reacquisition succeeds cleanly and zero reclaim/tmp markers exist on ALL platforms
    // (on darwin, flock intentionally keeps the stable .lock inode file; on win32/linux, zero lockfiles exist!)
    assert.equal(withSyncFileLock("crash_sigkill_sync", () => "reacquired"), "reacquired");
    const badMarkers = fs
      .readdirSync(getDataPaths().locksDir)
      .filter((f) => f.includes("reclaim") || f.startsWith(".tmp_lock_"));
    assert.deepEqual(badMarkers, [], "OS-kernel locks MUST NEVER create reclaim or tmp lock markers");
    if (process.platform === "win32" || process.platform === "linux") {
      const socketLeftovers = fs
        .readdirSync(getDataPaths().locksDir)
        .filter((f) => f.includes("contend_two_proc") || f.includes("crash_sigkill_") || f.includes("rapid_handoff_"));
      assert.deepEqual(socketLeftovers, [], "Windows/Linux kernel socket locks MUST leave zero lockfiles on disk");
    }
  });

  await test("csv-fast auto-detects delimiters, parses 20k rows rapidly, and supports global search + numeric sort", () => {
    assert.equal(detectDelimiter("a;b;c\n1;2;3\n4;5;6", ".csv"), ";");
    assert.equal(detectDelimiter("a\tb\tc\n1\t2\t3", ".csv"), "\t");
    assert.equal(detectDelimiter("a|b|c\n1|2|3", ".csv"), "|");

    const lines = ["ID,Name,Amount,Note"];
    for (let i = 1; i <= 20000; i++) {
      lines.push(`${i},"Item ""${i}""",${i * 10},"Note, with comma #${i}"`);
    }
    const t0 = performance.now();
    const parsed = parseDelimitedFast(lines.join("\r\n"), ",");
    const page0 = queryDelimitedPage(parsed, { page: 0, pageSize: 50, hasHeader: true });
    const elapsed = performance.now() - t0;

    assert.equal(parsed.totalRows, 20001);
    assert.deepEqual(page0.headers, ["ID", "Name", "Amount", "Note"]);
    assert.equal(page0.totalRows, 20000);
    assert.equal(page0.rows.length, 50);
    assert.equal(page0.rows[0].cells[1].w, 'Item "1"');
    assert.ok(elapsed < 250, `Expected 20k-row CSV parse+page < 250ms, took ${elapsed.toFixed(1)}ms`);

    // Global search across all 20,000 rows
    const found = queryDelimitedPage(parsed, { search: "#19999", hasHeader: true });
    assert.equal(found.matchedRows, 1);
    assert.equal(found.rows[0].cells[0].w, "19999");

    // Numeric descending sort (200000 > 90000, not lexicographical)
    const sorted = queryDelimitedPage(parsed, { sortCol: 2, sortDir: "desc", hasHeader: true });
    assert.equal(sorted.rows[0].cells[2].w, "200000");
  });

  await test("View-state store sanitizes fields, supports dual-key & Windows path casing, enforces 60-entry LRU, and escapes HTML script breakout", () => {
    // 1. sanitizeViewState clamps numbers, rejects control chars & invalid enums
    const clean = sanitizeViewState({
      scrollY: 9_999_999,
      scrollX: -50,
      ratioY: 1.8,
      pageIdx: 4.9,
      pageFrac: 0.34567,
      slideIdx: 7,
      zoomMode: "fit",
      zoom: 1.25,
      htmlMode: "w1440",
      hash: "#sec-4</script><img src=x>",
      xlSheet: "Sheet2",
      xlPage: 3,
      xlPageSize: 100,
      xlSortCol: 2,
      xlSortDir: "desc",
      xlSearch: "marker\u0000x",
      xlHasHeader: true,
      xlWrapCells: false,
      pptShowThumbs: true,
      pptShowNotes: false,
      evilKey: "should-be-dropped",
    });
    assert.equal(clean.scrollY, 5_000_000);
    assert.equal(clean.scrollX, 0);
    assert.equal(clean.ratioY, 1);
    assert.equal(clean.pageIdx, 5);
    assert.equal(clean.pageFrac, 0.3457);
    assert.equal(clean.slideIdx, 7);
    assert.equal(clean.zoomMode, "fit");
    assert.equal(clean.zoom, 1.25);
    assert.equal(clean.htmlMode, "w1440");
    assert.equal(clean.hash, undefined, "Hash with spaces must be rejected by strict regex");
    assert.equal(clean.xlSheet, "Sheet2");
    assert.equal(clean.xlPage, 3);
    assert.equal(clean.xlPageSize, 100);
    assert.equal(clean.xlSortDir, "desc");
    assert.equal(clean.xlSearch, undefined, "Control chars in xlSearch must be rejected");
    assert.equal(clean.evilKey, undefined);
    assert.equal(sanitizeViewState({ zoomMode: "custom", zoom: 1.5 })?.zoomMode, "custom");
    // Strict numeric validation: never coerce booleans, arrays, or whitespace strings!
    assert.equal(sanitizeViewState({ scrollY: true, zoom: "   ", pageIdx: [42], slideIdx: false }), null);

    // 2. HTML initialViewState script-breakout defense (hash containing </script> without whitespace)
    const xssHash = "#p1</script><script>alert(1)</script>";
    const rewritten = rewriteHtmlSrcdocHead("<!doctype html><html><body><h1>Test</h1></body></html>", {
      isRemote: false,
      bridgeToken: "bt1",
      replyToken: "rt1",
      initialViewState: { scrollY: 1350, scrollX: 20, ratioY: 0.42, hash: xssHash },
    });
    assert.ok(rewritten.includes("initRpViewState"), "Shim must embed initRpViewState");
    assert.ok(rewritten.includes("restore-view-state"), "Shim must listen for restore-view-state");
    assert.ok(rewritten.includes("e&&e.isTrusted"), "Shim must gate pagehide/visibilitychange/resize on e.isTrusted");
    assert.ok(rewritten.includes('"scrollY":1350'), "Shim must embed sanitized scrollY");
    assert.ok(!rewritten.includes("</script><script>alert(1)"), "Must escape '<' in initialViewState JSON so </script> cannot break out");
    assert.ok(rewritten.includes("\\u003c/script\\u003e"), "Must escape both '<' and '>' inside script block");

    // 3. Prototype-special key rejection + Windows path normalization + primary/fallback dual-key persistence
    for (const badKey of ["__proto__", "constructor", "prototype", "toString", "hasOwnProperty", "valueOf"]) {
      assert.equal(normalizeViewKey(badKey), "", `normalizeViewKey must reject reserved key ${badKey}`);
    }
    const prevDataDir = process.env.RICH_PREVIEW_DATA_DIR;
    const vsDataDir = path.join(tmpBase, "vs_unit_data");
    fs.mkdirSync(vsDataDir, { recursive: true });
    process.env.RICH_PREVIEW_DATA_DIR = vsDataDir;
    try {
      assert.equal(saveViewState("__proto__", { scrollY: 999 }), null, "saveViewState must reject __proto__");
      assert.equal(saveViewState("constructor", { scrollY: 999 }), null, "saveViewState must reject constructor");
      assert.equal(normalizeViewKey("D:\\Reports\\Demo.html"), normalizeViewKey("d:/reports/demo.html"));
      saveViewState("antigravity-file://uuid-old/report.html", { scrollY: 1420, ratioY: 0.55 }, { fallbackKey: "ck_txt:report.html|999|abcd" });
      assert.equal(getViewState("antigravity-file://uuid-old/report.html")?.scrollY, 1420);
      // Identical second save skips redundant disk rewrite
      const mtimeBefore = fs.statSync(getDataPaths().stateFile).mtimeMs;
      saveViewState("antigravity-file://uuid-old/report.html", { scrollY: 1420, ratioY: 0.55 }, { fallbackKey: "ck_txt:report.html|999|abcd" });
      assert.equal(fs.statSync(getDataPaths().stateFile).mtimeMs, mtimeBefore, "Identical saveViewState must skip redundant disk write");
      assert.equal(
        getViewState("antigravity-file://uuid-new-reminted/report.html", "ck_txt:report.html|999|abcd")?.scrollY,
        1420,
        "Fallback contentKey must restore reading position when host re-mints UUID"
      );

      // 4. 60-entry LRU eviction cap
      for (let i = 0; i < 65; i++) {
        saveViewState(`file://lru-item-${i}`, { scrollY: i * 10 });
      }
      const persisted = JSON.parse(fs.readFileSync(getDataPaths().stateFile, "utf8"));
      assert.ok(Object.keys(persisted.viewStates || {}).length <= 60, "viewStates LRU must stay <= 60 entries");
      assert.equal(getViewState("file://lru-item-64")?.scrollY, 640);
      assert.equal(getViewState("file://lru-item-0"), null, "Oldest entry beyond 60 must be evicted");
    } finally {
      if (prevDataDir === undefined) delete process.env.RICH_PREVIEW_DATA_DIR;
      else process.env.RICH_PREVIEW_DATA_DIR = prevDataDir;
    }
  });

  // Prepare fixture files for bundled server E2E tests
  const csvLines = ["编号,项目名称,详细说明,预算金额"];
  for (let i = 1; i <= 119; i++) {
    csvLines.push(
      `${i},"AI 临床研究子项目 ${i}","这是一段很长的中文描述信息用于验证单行紧凑省略与平滑横向纵向滚动布局第 ${i} 条",${i * 1000}`
    );
  }
  const bigCsvPath = path.join(wsDir, "projects_120.csv");
  fs.writeFileSync(bigCsvPath, "\uFEFF" + csvLines.join("\r\n"), "utf8");

  const sampleHtmlPath = path.join(wsDir, "sample.html");
  fs.writeFileSync(sampleHtmlPath, "<!doctype html><html><body><h1>Hi</h1><script>window.x=1</script></body></html>");

  const synthPptxPath = path.join(wsDir, "bg-test.pptx");
  const synthPptxBuf = buildSyntheticPptxWithBgImage();
  fs.writeFileSync(synthPptxPath, synthPptxBuf);

  // 3. Bundled Sidecar Standalone Server E2E tests
  const sidecar = await startSidecarStandalone({ RICH_PREVIEW_DATA_DIR: dataDir });
  try {
    await test("Sidecar /api/health reports synced version from plugin.json", async () => {
      const res = await httpRequest(sidecar.port, { reqPath: "/api/health" });
      assert.equal(res.status, 200);
      assert.equal(res.json.ok, true);
      assert.equal(res.json.version, pluginJson.version);
    });

    await test("Sidecar standalone blocks unauthenticated /api/*, cross-origin, and bad Host", async () => {
      const noTok = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers: { "Content-Type": "application/json" },
        body: { path: sampleHtmlPath },
      });
      assert.equal(noTok.status, 401);

      const badOrigin = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers: {
          "Content-Type": "application/json",
          Origin: "https://evil.example",
          "X-Rich-Preview-Token": sidecar.token,
        },
        body: { path: sampleHtmlPath },
      });
      assert.equal(badOrigin.status, 403);

      const badHost = await httpRequest(sidecar.port, {
        method: "GET",
        reqPath: "/api/health",
        headers: { Host: "evil.example:9999" },
      });
      assert.equal(badHost.status, 403);
    });

    await test("Sidecar rejects .env/.exe preview and .exe upload even when authenticated", async () => {
      const headers = {
        "Content-Type": "application/json",
        "X-Rich-Preview-Token": sidecar.token,
      };
      const envRes = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: path.join(wsDir, ".env"), explicitUserPath: true },
      });
      assert.equal(envRes.status, 403);

      const exeUp = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload",
        headers,
        body: { filename: "payload.exe", base64: Buffer.from("MZ").toString("base64") },
      });
      assert.equal(exeUp.status, 403);
    });

    await test("Sidecar Excel/CSV preview supports frozen headers, 50-row paging, global search & numeric sort", async () => {
      const headers = {
        "Content-Type": "application/json",
        "X-Rich-Preview-Token": sidecar.token,
      };
      // Register workspace first
      await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/files",
        headers,
        body: { roots: [wsDir] },
      });

      const p0 = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: bigCsvPath },
      });
      assert.equal(p0.status, 200);
      assert.equal(p0.json.ok, true);
      assert.equal(p0.json.data.kind, "excel");
      assert.equal(p0.json.data.hasHeader, true);
      assert.deepEqual(p0.json.data.headers, ["编号", "项目名称", "详细说明", "预算金额"]);
      assert.equal(p0.json.data.totalRows, 119);
      assert.equal(p0.json.data.pageSize, 50);
      assert.equal(p0.json.data.totalPages, 3);
      assert.equal(p0.json.data.rows.length, 50);
      assert.equal(p0.json.data.colWidths.length, 4);
      assert.ok(p0.json.data.colWidths.every((w) => w >= 96 && w <= 250));

      const p1 = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: bigCsvPath, page: 1, pageSize: 50 },
      });
      assert.equal(p1.status, 200);
      assert.equal(p1.json.data.rows[0].rowNumber, 52);

      // Global search hits row 119 even from page 0
      const searched = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: bigCsvPath, search: "子项目 118" },
      });
      assert.equal(searched.status, 200);
      assert.equal(searched.json.data.matchedRows, 1);
      assert.equal(searched.json.data.rows[0].cells[0].w, "118");

      // Numeric descending sort puts 119000 first
      const sorted = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: bigCsvPath, sortCol: 3, sortDir: "desc" },
      });
      assert.equal(sorted.status, 200);
      assert.equal(sorted.json.data.rows[0].cells[3].w, "119000");
    });

    await test("Sidecar serves /boot-aux.js, /vendor/purify.min.js, and /vendor/pdf-bundle.js cleanly (zero inline script)", async () => {
      const idx = await httpRequest(sidecar.port, { reqPath: "/" });
      assert.equal(idx.status, 200);
      assert.ok(!idx.text.includes("<script>window.__RICH_PREVIEW_BOOT__"), "Must not use inline boot script");
      assert.ok(idx.text.includes("/boot-aux.js"), "Must load classic /boot-aux.js");
      assert.ok(!idx.text.includes('type="module"'), "Must not use type=module in Sidecar HTML");

      const bootJs = await httpRequest(sidecar.port, { reqPath: "/boot-aux.js" });
      assert.equal(bootJs.status, 200);
      assert.ok(bootJs.text.includes("__RICH_PREVIEW_BOOT__"));

      const res = await httpRequest(sidecar.port, { reqPath: "/vendor/purify.min.js" });
      assert.equal(res.status, 200);
      assert.ok(res.text.includes("DOMPurify") || res.text.length > 5000);

      const pdfJs = await httpRequest(sidecar.port, { reqPath: "/vendor/pdf-bundle.js" });
      assert.equal(pdfJs.status, 200);
      assert.ok(pdfJs.text.length > 100000 && pdfJs.text.includes("pdfjsLib"));
    });

    await test("Sidecar renders all 7 claimed formats (HTML, PPTX, DOCX, XLSX/CSV, PDF, Markdown, SVG/PNG) + chunked upload", async () => {
      const headers = {
        "Content-Type": "application/json",
        "X-Rich-Preview-Token": sidecar.token,
      };
      // Minimal valid 1-page PDF 1.4
      const minPdf = Buffer.from(
        "%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n3 0 obj<</Type/Page/MediaBox[0 0 200 200]/Parent 2 0 R>>endobj\nxref\n0 4\n0000000000 65535 f \n0000000009 00000 n \n0000000054 00000 n \n0000000105 00000 n \ntrailer<</Size 4/Root 1 0 R>>\nstartxref\n170\n%%EOF\n",
        "utf8"
      );
      const minDocx = makeStoredZip([
        { name: "[Content_Types].xml", data: '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>' },
        { name: "word/document.xml", data: '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello Word</w:t></w:r></w:p></w:body></w:document>' },
      ]);
      const minPptx = buildSyntheticPptxWithBgImage();
      const png1x1 = Buffer.from(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=",
        "base64"
      );

      // 1. Chunked upload test for PDF (including idempotent duplicate chunk retry + 409 metadata conflict)
      const upId = "test_pdf_chunk";
      const half = Math.floor(minPdf.length / 2);
      const ch0 = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload-chunk",
        headers,
        body: { uploadId: upId, filename: "sample.pdf", chunkIndex: 0, totalChunks: 2, base64: minPdf.subarray(0, half).toString("base64") },
      });
      assert.equal(ch0.status, 200);
      assert.equal(ch0.json.complete, false);
      // Duplicate chunk retry with identical bytes must be idempotent
      const ch0Dup = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload-chunk",
        headers,
        body: { uploadId: upId, filename: "sample.pdf", chunkIndex: 0, totalChunks: 2, base64: minPdf.subarray(0, half).toString("base64") },
      });
      assert.equal(ch0Dup.status, 200);
      assert.equal(ch0Dup.json.complete, false);
      // Duplicate chunkIndex with DIFFERENT bytes must return 409 conflict
      const ch0BadBytes = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload-chunk",
        headers,
        body: { uploadId: upId, filename: "sample.pdf", chunkIndex: 0, totalChunks: 2, base64: Buffer.from("DIFF").toString("base64") },
      });
      assert.equal(ch0BadBytes.status, 409);
      // Conflicting totalChunks on the same uploadId must return 409
      const chConflict = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload-chunk",
        headers,
        body: { uploadId: upId, filename: "sample.pdf", chunkIndex: 1, totalChunks: 3, base64: minPdf.subarray(half).toString("base64") },
      });
      assert.equal(chConflict.status, 409);
      const ch1 = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload-chunk",
        headers,
        body: { uploadId: upId, filename: "sample.pdf", chunkIndex: 1, totalChunks: 2, base64: minPdf.subarray(half).toString("base64") },
      });
      assert.equal(ch1.status, 200);
      assert.equal(ch1.json.complete, true);
      // Retrying final chunk with IDENTICAL bytes after completion must return original saved path idempotently
      const ch1Retry = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload-chunk",
        headers,
        body: { uploadId: upId, filename: "sample.pdf", chunkIndex: 1, totalChunks: 2, base64: minPdf.subarray(half).toString("base64") },
      });
      assert.equal(ch1Retry.status, 200);
      assert.equal(ch1Retry.json.complete, true);
      assert.equal(ch1Retry.json.path, ch1.json.path);
      // Retrying final chunk with DIFFERENT bytes after completion must return 409 conflict
      const ch1DiffRetry = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/upload-chunk",
        headers,
        body: { uploadId: upId, filename: "sample.pdf", chunkIndex: 1, totalChunks: 2, base64: Buffer.from("TAMPERED").toString("base64") },
      });
      assert.equal(ch1DiffRetry.status, 409);

      const pdfPrev = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: ch1.json.path },
      });
      assert.equal(pdfPrev.status, 200);
      assert.equal(pdfPrev.json.data.kind, "pdf");
      assert.equal(Buffer.from(pdfPrev.json.data.base64, "base64").toString("utf8").startsWith("%PDF-1.4"), true);

      // 2. Upload & preview HTML (with inline SVG geometry), PPTX (fast), DOCX, MD, SVG, PNG
      const fixtures = [
        {
          name: "deck.html",
          buf: Buffer.from(
            '<!doctype html><html><body><h1>Web PPT</h1><svg viewBox="0 0 1140 365" width="100%"><rect x="205.0" y="26" width="87.2" height="18" fill="#16a34a"/><text x="195" y="39" font-size="12">Zone 1</text></svg><script>1+1</script></body></html>'
          ),
          expectKind: "html",
        },
        { name: "slides.pptx", buf: minPptx, mode: "fast", expectKind: "ppt-ooxml" },
        { name: "doc.docx", buf: minDocx, expectKind: "docx" },
        { name: "readme.md", buf: Buffer.from("# Title\n\n- item 1\n"), expectKind: "markdown" },
        { name: "icon.svg", buf: Buffer.from('<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"></svg>'), expectKind: "svg" },
        { name: "pixel.png", buf: png1x1, expectKind: "image" },
      ];
      for (const fx of fixtures) {
        const up = await httpRequest(sidecar.port, {
          method: "POST",
          reqPath: "/api/upload",
          headers,
          body: { filename: fx.name, base64: fx.buf.toString("base64") },
        });
        assert.equal(up.status, 200, `Upload failed for ${fx.name}`);
        const prev = await httpRequest(sidecar.port, {
          method: "POST",
          reqPath: "/api/preview",
          headers,
          body: { path: up.json.path, mode: fx.mode || "auto" },
        });
        assert.equal(prev.status, 200, `Preview failed for ${fx.name}: ${prev.text}`);
        assert.equal(prev.json.data.kind, fx.expectKind, `Wrong kind for ${fx.name}`);
        assert.equal(prev.json.meta.isRemote, false, `Local ${fx.name} must return explicit boolean meta.isRemote === false`);
        if (fx.expectKind === "html") {
          assert.equal(prev.json.data.isRemote, false, "Local HTML must return explicit boolean data.isRemote === false");
          assert.ok(prev.json.data.html.includes('viewBox="0 0 1140 365"'), "Local HTML must preserve inline SVG viewBox");
          assert.ok(prev.json.data.html.includes('x="205.0"'), "Local HTML must preserve inline SVG rect geometry");
        }
      }
    });

    await test("Auto-updater enforces SemVer 2.0, URL allowlist, DEFLATE+Windows ZIP safety, exact tag match, and safe upgrade", async () => {
      // Every file in REQUIRED_BUNDLE_FILES must actually exist in this repo!
      for (const rel of REQUIRED_BUNDLE_FILES) {
        assert.ok(fs.existsSync(path.join(REPO_ROOT, rel)), `REQUIRED_BUNDLE_FILES missing in repo: ${rel}`);
      }

      // SemVer 2.0 edge cases
      assert.equal(compareSemver("1.5.0", "1.4.2"), 1);
      assert.equal(compareSemver("1.5.0", "1.5.0"), 0);
      assert.equal(compareSemver("1.4.9", "1.5.0"), -1);
      assert.equal(compareSemver("1.5.0-rc.10", "1.5.0-rc.2"), 1);
      assert.equal(compareSemver("1.5.0-beta-2", "1.5.0-beta-1"), 1);
      assert.equal(compareSemver("1.5.0+build.1", "1.5.0+build.2"), 0);
      assert.equal(compareSemver("1.5.0", "1.5.0-rc.1"), 1);
      assert.equal(isValidSemver("1.5.0-01"), false);
      assert.equal(isValidSemver("1.5.0+meta.1"), true);

      // URL host allowlist & ZIP security checks (ZipSlip, reserved names, case-collision, POSIX symlink, valid DEFLATE + empty DEFLATE)
      assert.throws(() => assertAllowedDownloadUrl("https://evil.example/a.zip"));
      assert.throws(() => assertAllowedDownloadUrl("http://github.com/zzhiwen168/antigravity-rich-preview/archive/refs/tags/v1.9.0.zip"));
      assert.ok(assertAllowedDownloadUrl("https://codeload.github.com/zzhiwen168/antigravity-rich-preview/zip/refs/tags/v1.9.0"));

      await assert.rejects(() =>
        safeExtractZipBuffer(makeStoredZip([{ name: "../escape.txt", data: "pwn" }]), path.join(tmpBase, "zipslip-out"))
      );
      await assert.rejects(() =>
        safeExtractZipBuffer(makeStoredZip([{ name: "pkg/CON.txt", data: "bad" }]), path.join(tmpBase, "win-res-out"))
      );
      await assert.rejects(() =>
        safeExtractZipBuffer(makeStoredZip([{ name: "pkg/trail.", data: "bad" }]), path.join(tmpBase, "win-dot-out"))
      );
      await assert.rejects(() =>
        safeExtractZipBuffer(
          makeStoredZip([
            { name: "pkg/File.txt", data: "a" },
            { name: "pkg/file.txt", data: "b" },
          ]),
          path.join(tmpBase, "dup-case-out")
        )
      );
      await assert.rejects(() =>
        safeExtractZipBuffer(
          makeStoredZip([{ name: "pkg/link", data: "/etc/passwd", unixMode: 0o120777 }]),
          path.join(tmpBase, "symlink-out")
        )
      );

      // Legacy pre-bundle cleanup safety: root alias, intermediate symlink/junction, lib symlink, and lib/scripts preservation
      const linkType = process.platform === "win32" ? "junction" : "dir";
      const legacyTmp = path.join(tmpBase, "legacy-prune-test");
      const outsideSecretDir = path.join(legacyTmp, "outside-secret");
      const fakeSourceDir = path.join(legacyTmp, "source-repo");
      const fakeInstallDir = path.join(legacyTmp, ".gemini", "config", "plugins", "rich-preview");
      fs.mkdirSync(outsideSecretDir, { recursive: true });
      fs.mkdirSync(path.join(fakeSourceDir, "sidecars", "file_preview"), { recursive: true });
      fs.mkdirSync(path.join(fakeInstallDir, "sidecars", "file_preview", "lib", "scripts"), { recursive: true });
      fs.writeFileSync(path.join(outsideSecretDir, "server.mjs"), "keep outside server\n");
      fs.writeFileSync(path.join(outsideSecretDir, "secret.mjs"), "keep outside secret\n");
      fs.writeFileSync(path.join(fakeSourceDir, "sidecars", "file_preview", "main.mjs"), "keep repo source\n");
      fs.writeFileSync(path.join(fakeInstallDir, "sidecars", "file_preview", "main.mjs"), "old v1.0.0\n");
      fs.writeFileSync(path.join(fakeInstallDir, "sidecars", "file_preview", "lib", "old-mod.mjs"), "old mod\n");
      fs.writeFileSync(path.join(fakeInstallDir, "sidecars", "file_preview", "lib", "scripts", "export-ppt.ps1"), "keep ps1\n");

      // 1. Root alias (junction/symlink pointing to source repo) MUST be rejected, source untouched!
      const aliasRoot = path.join(legacyTmp, "alias-to-source");
      fs.symlinkSync(fakeSourceDir, aliasRoot, linkType);
      const aliasRes = pruneLegacyPreBundleArtifacts(aliasRoot, {
        disallowRealpath: fakeSourceDir,
        requireInstalledPluginDir: false,
      });
      assert.equal(aliasRes.ok, false, "Symlinked root must be refused");
      assert.equal(fs.existsSync(path.join(fakeSourceDir, "sidecars", "file_preview", "main.mjs")), true);

      // Direct nested/same realpath alias MUST also be rejected
      const sameRes = pruneLegacyPreBundleArtifacts(fakeSourceDir, {
        disallowRealpath: fakeSourceDir,
        requireInstalledPluginDir: false,
      });
      assert.equal(sameRes.ok, false, "Source-aliasing root must be refused");
      assert.equal(fs.existsSync(path.join(fakeSourceDir, "sidecars", "file_preview", "main.mjs")), true);

      // 2. Intermediate junction `mcp/` pointing outside MUST NOT delete outside/server.mjs!
      fs.symlinkSync(outsideSecretDir, path.join(fakeInstallDir, "mcp"), linkType);
      const pruneRes1 = pruneLegacyPreBundleArtifacts(fakeInstallDir, { disallowRealpath: fakeSourceDir });
      assert.equal(pruneRes1.ok, false, "Skipped symlink redirect must surface as remaining warning");
      assert.ok(pruneRes1.skippedSymlinks.length >= 1, "Intermediate mcp junction must be skipped");
      assert.equal(fs.existsSync(path.join(outsideSecretDir, "server.mjs")), true, "Outside server.mjs must survive");
      assert.equal(fs.existsSync(path.join(fakeInstallDir, "sidecars", "file_preview", "main.mjs")), false, "Real obsolete main.mjs must be deleted");
      assert.equal(fs.existsSync(path.join(fakeInstallDir, "sidecars", "file_preview", "lib", "old-mod.mjs")), false, "Real obsolete lib/*.mjs must be deleted");
      assert.equal(fs.existsSync(path.join(fakeInstallDir, "sidecars", "file_preview", "lib", "scripts", "export-ppt.ps1")), true, "lib/scripts/*.ps1 must be preserved");

      // 3. Symlinked/junctioned `sidecars/file_preview/lib` pointing outside MUST NOT delete outside/secret.mjs!
      const fakeInstallLibLink = path.join(legacyTmp, "lib-link-case", ".gemini", "config", "plugins", "rich-preview");
      fs.mkdirSync(path.join(fakeInstallLibLink, "sidecars", "file_preview"), { recursive: true });
      fs.symlinkSync(outsideSecretDir, path.join(fakeInstallLibLink, "sidecars", "file_preview", "lib"), linkType);
      const pruneRes2 = pruneLegacyPreBundleArtifacts(fakeInstallLibLink, { disallowRealpath: fakeSourceDir });
      assert.equal(pruneRes2.ok, false);
      assert.equal(fs.existsSync(path.join(outsideSecretDir, "secret.mjs")), true, "Outside secret.mjs must survive lib junction");

      // 4. End-to-end installer CLI entrypoint (`scripts/install.mjs --target`) MUST refuse symlink/junction redirects
      //    BEFORE writing a single byte, keeping external files 100% untouched, AND succeed cleanly on real target dir!
      const instOutside = path.join(legacyTmp, "inst-outside");
      fs.mkdirSync(instOutside, { recursive: true });
      fs.writeFileSync(path.join(instOutside, "sentinel.txt"), "KEEP_OUTSIDE_INTACT\n");
      const instHijackedTarget = path.join(legacyTmp, "inst-hijacked");
      fs.mkdirSync(instHijackedTarget, { recursive: true });
      fs.symlinkSync(instOutside, path.join(instHijackedTarget, "assets"), linkType);
      const badInst = spawnSync(
        process.execPath,
        [path.join(REPO_ROOT, "scripts", "install.mjs"), "--target", instHijackedTarget],
        { encoding: "utf8" }
      );
      assert.notEqual(badInst.status, 0, "install.mjs must fail with non-zero exit when target contains directory junction");
      assert.equal(fs.readFileSync(path.join(instOutside, "sentinel.txt"), "utf8"), "KEEP_OUTSIDE_INTACT\n");
      assert.equal(fs.existsSync(path.join(instOutside, "logo.svg")), false, "install.mjs must not write into outside junction dir");
      assert.equal(fs.existsSync(path.join(instHijackedTarget, "plugin.json")), false, "Preflight must fail BEFORE writing any files");

      // Source-repo alias target AND non-existent subdir inside source repo MUST fail with ZERO dir creation!
      const instRepoAlias = path.join(legacyTmp, "inst-repo-alias");
      fs.symlinkSync(REPO_ROOT, instRepoAlias, linkType);
      const badAliasInst = spawnSync(
        process.execPath,
        [path.join(REPO_ROOT, "scripts", "install.mjs"), "--target", instRepoAlias],
        { encoding: "utf8" }
      );
      assert.notEqual(badAliasInst.status, 0, "install.mjs must refuse symlinked target pointing to source repo");

      const nonExistentInsideRepo = path.join(REPO_ROOT, "__rp_must_never_be_created__");
      const badInsideRepo = spawnSync(
        process.execPath,
        [path.join(REPO_ROOT, "scripts", "install.mjs"), "--target", nonExistentInsideRepo],
        { encoding: "utf8" }
      );
      assert.notEqual(badInsideRepo.status, 0, "install.mjs must refuse non-existent subdir inside source repo");
      assert.equal(fs.existsSync(nonExistentInsideRepo), false, "install.mjs must not mkdir inside source repo before rejecting");

      // Directory name starting with `..` (e.g. `..cache`) inside source repo MUST ALSO be detected as nested and refused!
      const dotDotSubdirInsideRepo = path.join(REPO_ROOT, "..cache");
      const badDotDotInsideRepo = spawnSync(
        process.execPath,
        [path.join(REPO_ROOT, "scripts", "install.mjs"), "--target", dotDotSubdirInsideRepo],
        { encoding: "utf8" }
      );
      assert.notEqual(badDotDotInsideRepo.status, 0, "install.mjs must refuse `..cache` subdir inside source repo");
      assert.equal(fs.existsSync(dotDotSubdirInsideRepo), false, "install.mjs must not mkdir `..cache` inside source repo");

      // Missing --target value MUST fail cleanly instead of silently writing to default install dir!
      const badMissingTarget = spawnSync(
        process.execPath,
        [path.join(REPO_ROOT, "scripts", "install.mjs"), "--target"],
        { encoding: "utf8" }
      );
      assert.notEqual(badMissingTarget.status, 0, "install.mjs --target without value must exit non-zero");

      // Clean target with obsolete v1.0.0 files AND a hardlinked target file:
      // atomic renameSync replacement MUST NOT overwrite the external hardlinked file!
      const instCleanTarget = path.join(legacyTmp, "inst-clean");
      fs.mkdirSync(path.join(instCleanTarget, "sidecars", "file_preview", "lib"), { recursive: true });
      const hardlinkTarget = path.join(instOutside, "hardlink_secret.txt");
      fs.writeFileSync(hardlinkTarget, "HARDLINK_ORIGINAL_SECRET\n");
      try {
        fs.linkSync(hardlinkTarget, path.join(instCleanTarget, "plugin.json"));
      } catch {
        // cross-volume fallback (same temp volume normally succeeds)
      }
      fs.writeFileSync(path.join(instCleanTarget, "sidecars", "file_preview", "main.mjs"), "old v1.0.0\n");
      fs.writeFileSync(path.join(instCleanTarget, "sidecars", "file_preview", "lib", "stale.mjs"), "stale\n");
      const goodInst = spawnSync(
        process.execPath,
        [path.join(REPO_ROOT, "scripts", "install.mjs"), "--target", instCleanTarget],
        { encoding: "utf8" }
      );
      assert.equal(goodInst.status, 0, `Clean install.mjs failed: ${goodInst.stderr}`);
      assert.equal(fs.readFileSync(hardlinkTarget, "utf8"), "HARDLINK_ORIGINAL_SECRET\n", "Atomic install must NOT overwrite external hardlinked file!");
      assert.equal(fs.existsSync(path.join(instCleanTarget, "sidecars", "file_preview", "dist", "main.mjs")), true);
      assert.equal(fs.existsSync(path.join(instCleanTarget, "sidecars", "file_preview", "main.mjs")), false);
      assert.equal(fs.existsSync(path.join(instCleanTarget, "sidecars", "file_preview", "lib", "stale.mjs")), false);
      assert.equal(fs.existsSync(path.join(instCleanTarget, "sidecars", "file_preview", "lib", "scripts", "export-ppt.ps1")), true);

      // Valid DEFLATE archive INCLUDING an empty DEFLATE file (uncompSize === 0) must extract cleanly
      const deflateDir = path.join(tmpBase, "deflate-ok");
      const deflateZip = makeStoredZip([
        { name: "pkg/hello.txt", data: "hello deflate world!", deflate: true },
        { name: "pkg/empty.txt", data: "", deflate: true },
      ]);
      await safeExtractZipBuffer(deflateZip, deflateDir);
      assert.equal(fs.readFileSync(path.join(deflateDir, "pkg", "hello.txt"), "utf8"), "hello deflate world!");
      assert.equal(fs.readFileSync(path.join(deflateDir, "pkg", "empty.txt"), "utf8"), "");

      // Dev-repo auto-update must be skipped outside .gemini/config/plugins/
      const devFakeRoot = path.join(tmpBase, "dev-repo");
      fs.mkdirSync(devFakeRoot, { recursive: true });
      fs.writeFileSync(path.join(devFakeRoot, "plugin.json"), JSON.stringify({ name: "rich-preview", version: "1.4.0" }));
      const devRes = await performPluginUpdate({ isAuto: true, pluginRoot: devFakeRoot });
      assert.equal(devRes.skipped, true);
      assert.equal(devRes.reason, "dev_repo_auto_disabled");

      // Installed-like directory ZIP upgrade using mocked GitHub API + full DEFLATE archive ZIP
      const fakeInstalled = path.join(tmpBase, ".gemini", "config", "plugins", "rich-preview");
      fs.mkdirSync(path.join(fakeInstalled, "mcp", "dist"), { recursive: true });
      fs.mkdirSync(path.join(fakeInstalled, "sidecars", "file_preview", "dist"), { recursive: true });
      fs.mkdirSync(path.join(fakeInstalled, "sidecars", "file_preview", "lib", "scripts"), { recursive: true });
      fs.mkdirSync(path.join(fakeInstalled, "sidecars", "file_preview", "ui", "vendor"), { recursive: true });
      fs.writeFileSync(path.join(fakeInstalled, "plugin.json"), JSON.stringify({ name: "rich-preview", version: "1.4.0" }));
      fs.writeFileSync(path.join(fakeInstalled, "mcp", "dist", "server.mjs"), "console.log('old');\n");

      const pad = " ".repeat(4200);
      const buildReleaseZip = (ver, omitFile = null) => {
        const files = [
          { name: `antigravity-rich-preview-${ver}/plugin.json`, data: JSON.stringify({ name: "rich-preview", version: ver }) },
          { name: `antigravity-rich-preview-${ver}/mcp_config.json`, data: "{}" },
          { name: `antigravity-rich-preview-${ver}/mcp/dist/server.mjs`, data: `// ${pad}\nconsole.log('new-${ver}');\n` },
          { name: `antigravity-rich-preview-${ver}/mcp/dist/file-viewer.html`, data: "<!doctype html><html></html>" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/sidecar.json`, data: "{}" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/dist/main.mjs`, data: `console.log('sidecar-${ver}');\n` },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/lib/scripts/export-ppt.ps1`, data: "# ppt" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/lib/scripts/export-word-pdf.ps1`, data: "# word" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/index.html`, data: "<!doctype html><html></html>" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/app.js`, data: "(function(){})();\n" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/styles.css`, data: "body{}" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/vendor/pdf-bundle.js`, data: "window.pdfjsLib={};" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/vendor/purify.min.js`, data: "window.DOMPurify={};" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/vendor/marked.min.js`, data: "window.marked={};" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/vendor/jszip.min.js`, data: "window.JSZip={};" },
          { name: `antigravity-rich-preview-${ver}/sidecars/file_preview/ui/vendor/docx-preview.min.js`, data: "window.docx={};" },
        ]
          .filter((f) => !omitFile || !f.name.endsWith(omitFile))
          .map((f) => ({ ...f, deflate: false }));
        return makeStoredZip(files);
      };

      const makeMockFetch = (zipBuf) => async (url) => {
        if (String(url).includes("api.github.com")) {
          return {
            ok: true,
            status: 200,
            json: async () => ({
              tag_name: "v1.9.0",
              html_url: "https://github.com/zzhiwen168/antigravity-rich-preview/releases/tag/v1.9.0",
              body: "Release 1.9.0",
            }),
          };
        }
        return { ok: true, status: 200, arrayBuffer: async () => zipBuf };
      };

      // Incomplete runtime package (missing styles.css) must be rejected without touching installed version!
      const badMissing = await performPluginUpdate({
        isAuto: false,
        pluginRoot: fakeInstalled,
        fetchImpl: makeMockFetch(buildReleaseZip("1.9.0", "styles.css")),
      });
      assert.equal(badMissing.ok, false);
      assert.equal(JSON.parse(fs.readFileSync(path.join(fakeInstalled, "plugin.json"), "utf8")).version, "1.4.0");

      // Version mismatch between confirmed tag (1.9.0) and archive manifest (1.9.1) must be rejected!
      const badVerMismatch = await performPluginUpdate({
        isAuto: false,
        pluginRoot: fakeInstalled,
        fetchImpl: makeMockFetch(buildReleaseZip("1.9.1")),
      });
      assert.equal(badVerMismatch.ok, false);
      assert.equal(JSON.parse(fs.readFileSync(path.join(fakeInstalled, "plugin.json"), "utf8")).version, "1.4.0");

      // Directory occupying a required regular file path must be rejected BEFORE touching live dir
      const dirFakeRoot = path.join(tmpBase, "dir-for-file-test");
      for (const rel of REQUIRED_BUNDLE_FILES) {
        const full = path.join(dirFakeRoot, rel);
        if (rel.endsWith("styles.css")) {
          fs.mkdirSync(full, { recursive: true });
        } else {
          fs.mkdirSync(path.dirname(full), { recursive: true });
          fs.writeFileSync(full, "ok");
        }
      }
      assert.throws(() => assertRequiredRegularFiles(dirFakeRoot), /非普通文件/);

      // Interrupted mid-write crash recovery via persisted update-recovery.json
      const crashedBackup = path.join(tmpBase, "crashed-backup");
      fs.mkdirSync(path.join(crashedBackup, "mcp", "dist"), { recursive: true });
      fs.writeFileSync(path.join(crashedBackup, "plugin.json"), JSON.stringify({ name: "rich-preview", version: "1.4.0" }));
      fs.writeFileSync(path.join(crashedBackup, "mcp", "dist", "server.mjs"), "console.log('restored-1.4.0');\n");
      fs.writeFileSync(path.join(fakeInstalled, "mcp", "dist", "server.mjs"), "console.log('corrupted-half-write');\n");
      fs.writeFileSync(
        getRecoveryJournalPath(fakeInstalled),
        JSON.stringify({
          status: "in_progress",
          pluginRoot: fakeInstalled,
          backupDir: crashedBackup,
          previousVersion: "1.4.0",
          targetVersion: "1.9.0",
          preExistingItems: ["plugin.json", "mcp/dist"],
          createdPaths: [],
        })
      );
      const rec = recoverInterruptedUpdateIfNeeded(fakeInstalled);
      assert.equal(rec.recovered, true);
      assert.ok(fs.readFileSync(path.join(fakeInstalled, "mcp", "dist", "server.mjs"), "utf8").includes("restored-1.4.0"));

      // Complete exact-match release package succeeds cleanly
      const mockFetch = makeMockFetch(buildReleaseZip("1.9.0"));
      const chk = await checkForUpdates({ force: true, pluginRoot: fakeInstalled, fetchImpl: mockFetch });
      assert.equal(chk.updateAvailable, true);
      assert.equal(chk.latestVersion, "1.9.0");

      let restarted = false;
      const upg = await performPluginUpdate({
        isAuto: true,
        pluginRoot: fakeInstalled,
        fetchImpl: mockFetch,
        scheduleRestart: () => {
          restarted = true;
        },
      });
      assert.equal(upg.ok, true, `ZIP upgrade failed: ${upg.message}`);
      assert.equal(upg.currentVersion, "1.9.0");
      assert.equal(upg.installed, true);
      assert.equal(upg.reloadScheduled, true);
      assert.equal(restarted, true);
      assert.ok(fs.readFileSync(path.join(fakeInstalled, "mcp", "dist", "server.mjs"), "utf8").includes("new-1.9.0"));

      // Sidecar /api/update-status endpoint check
      const headers = { "X-Rich-Preview-Token": sidecar.token };
      const stRes = await httpRequest(sidecar.port, { reqPath: "/api/update-status", headers });
      assert.equal(stRes.status, 200);
      assert.equal(stRes.json.ok, true);
      assert.equal(typeof stRes.json.autoUpdate, "boolean");
    });

    await test("Sidecar /api/settings defaults maxOpenTabs=3, clamps 1..8, and persists in /api/state", async () => {
      const headers = {
        "Content-Type": "application/json",
        "X-Rich-Preview-Token": sidecar.token,
      };
      const st0 = await httpRequest(sidecar.port, { reqPath: "/api/state", headers });
      assert.equal(st0.status, 200);
      assert.equal(st0.json.settings.maxOpenTabs, 3);
      assert.equal(st0.json.settings.layoutMode, "tabs");
      assert.equal(st0.json.settings.defaultTrustHtmlInteractive, true);

      const hi = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/settings",
        headers,
        body: { maxOpenTabs: 99, layoutMode: "split", defaultTrustHtmlInteractive: false },
      });
      assert.equal(hi.status, 200);
      assert.equal(hi.json.settings.maxOpenTabs, 8);
      assert.equal(hi.json.settings.layoutMode, "split");
      assert.equal(hi.json.settings.defaultTrustHtmlInteractive, false);

      // Verify /api/open-url and /api/clipboard enforce auth, protocol allowlist, and size cap
      const unauthUrl = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/open-url",
        headers: { "Content-Type": "application/json" },
        body: { url: "https://docs.google.com/" },
      });
      assert.equal(unauthUrl.status, 401);

      for (const badUrl of ["javascript:alert(1)", "file:///C:/Windows/win.ini", "https://user:pass@example.com/"]) {
        const badRes = await httpRequest(sidecar.port, {
          method: "POST",
          reqPath: "/api/open-url",
          headers,
          body: { url: badUrl },
        });
        assert.equal(badRes.status, 400, `/api/open-url must reject ${badUrl}`);
      }

      const bigClip = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/clipboard",
        headers,
        body: { text: "x".repeat(1024 * 1024 + 16) },
      });
      assert.equal(bigClip.status, 413, "/api/clipboard must reject >1 MiB text");

      const lo = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/settings",
        headers,
        body: { maxOpenTabs: 0, layoutMode: "tabs" },
      });
      assert.equal(lo.status, 200);
      assert.equal(lo.json.settings.maxOpenTabs, 1);

      // Restore defaults
      const reset = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/settings",
        headers,
        body: { maxOpenTabs: 3, layoutMode: "tabs", defaultTrustHtmlInteractive: true },
      });
      assert.equal(reset.json.settings.maxOpenTabs, 3);
      assert.equal(reset.json.settings.defaultTrustHtmlInteractive, true);
    });

    await test("Sidecar /api/files includeAll lists code files while still hiding sensitive .env", async () => {
      const pyFile = path.join(wsDir, "helper.py");
      fs.writeFileSync(pyFile, "print('hello')\n");
      const headers = {
        "Content-Type": "application/json",
        "X-Rich-Preview-Token": sidecar.token,
      };
      const allRes = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/files",
        headers,
        body: { roots: [wsDir], includeAll: true },
      });
      assert.equal(allRes.status, 200);
      assert.ok(
        allRes.json.files.some((f) => f.name === "helper.py"),
        "includeAll should list workspace code files"
      );
      assert.ok(
        !allRes.json.files.some((f) => f.name === ".env"),
        "includeAll must still exclude sensitive .env files"
      );
    });

    await test("Sidecar /api/view-state enforces auth, persists reading state, and /api/preview returns meta.viewState + embeds _initVS", async () => {
      const headers = {
        "Content-Type": "application/json",
        "X-Rich-Preview-Token": sidecar.token,
      };
      const unauth = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/view-state",
        headers: { "Content-Type": "application/json" },
        body: { action: "save", key: sampleHtmlPath, viewState: { scrollY: 880 } },
      });
      assert.equal(unauth.status, 401, "/api/view-state must require auth token");

      const p1 = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: sampleHtmlPath },
      });
      assert.equal(p1.status, 200);
      const vsKey = p1.json.meta.viewStateKey;
      assert.ok(typeof vsKey === "string" && vsKey.length > 0, "/api/preview must return meta.viewStateKey");

      const saved = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/view-state",
        headers,
        body: { action: "save", key: vsKey, viewState: { scrollY: 1240, scrollX: 15, ratioY: 0.62, htmlMode: "fill" } },
      });
      assert.equal(saved.status, 200);
      assert.equal(saved.json.ok, true);
      assert.equal(saved.json.viewState.scrollY, 1240);

      const p2 = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: sampleHtmlPath },
      });
      assert.equal(p2.status, 200);
      assert.equal(p2.json.meta.viewState?.scrollY, 1240);
      assert.ok(p2.json.data.html.includes('"scrollY":1240'), "Re-previewed HTML must embed persisted scrollY in _initVS");

      // /api/state poll response must omit internal viewStates map
      const stPoll = await httpRequest(sidecar.port, { reqPath: "/api/state", headers });
      assert.equal(stPoll.status, 200);
      assert.equal(stPoll.json.viewStates, undefined, "/api/state should not ship viewStates map on every poll");
    });

    await test("v1.6.12 Sidecar /api/resolve-link resolves relative local HTML links safely and blocks escapes/sensitive/remote", async () => {
      const headers = { "X-Rich-Preview-Token": sidecar.token };
      // Unit check on parseSafeRelativeLocalHref
      const okRel = parseSafeRelativeLocalHref("daily-2026-12-15/2026-12-15_AAAI2026_LLM2CLIP%E8%B7%A8%E6%A8%A1%E6%80%81.html#experiments");
      assert.equal(okRel.ok, true);
      assert.equal(okRel.hash, "#experiments");
      assert.equal(okRel.ext, ".html");
      assert.equal(parseSafeRelativeLocalHref("../index.html").ok, true);
      for (const bad of [
        "javascript:alert(1)",
        "file:///C:/Windows/win.ini",
        "https://example.com/a.html",
        "//evil.com/a.html",
        "/etc/passwd.html",
        "..\\evil.html",
        "sub%5Cevil.html",
        "C:evil.html",
        "evil.exe",
        ".env",
        "secret.json",
      ]) {
        assert.equal(parseSafeRelativeLocalHref(bad).ok, false, `Must reject unsafe href: ${bad}`);
      }

      const shareDir = path.join(wsDir, "daily-share");
      const subDir = path.join(shareDir, "daily-2026-12-15");
      fs.mkdirSync(subDir, { recursive: true });
      const idxHtml = path.join(shareDir, "index.html");
      const repHtml = path.join(subDir, "2026-12-15_AAAI2026_LLM2CLIP跨模态.html");
      const secretJson = path.join(shareDir, "daily-papers-index.json");
      const envFile = path.join(shareDir, ".env");
      const outsideHtml = path.join(tmpBase, "outside-secret.html");
      fs.writeFileSync(idxHtml, `<!doctype html><html><body><a href="daily-2026-12-15/2026-12-15_AAAI2026_LLM2CLIP跨模态.html#sec2">Open</a></body></html>`, "utf8");
      fs.writeFileSync(repHtml, `<!doctype html><html><body><a href="../index.html">Back</a><h2 id="sec2">Sec 2</h2></body></html>`, "utf8");
      fs.writeFileSync(secretJson, `{"items":[]}`, "utf8");
      fs.writeFileSync(envFile, `TOKEN=secret`, "utf8");
      fs.writeFileSync(outsideHtml, `<html><body>outside</body></html>`, "utf8");

      // Forward relative link from index.html -> daily-2026-12-15/report.html#sec2
      const fwd = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/resolve-link",
        headers,
        body: { basePath: idxHtml, href: "daily-2026-12-15/2026-12-15_AAAI2026_LLM2CLIP跨模态.html#sec2" },
      });
      assert.equal(fwd.status, 200, `Expected 200, got ${fwd.status}: ${JSON.stringify(fwd.json)}`);
      assert.equal(fwd.json.ok, true);
      assert.equal(path.basename(fwd.json.path), "2026-12-15_AAAI2026_LLM2CLIP跨模态.html");
      assert.equal(fwd.json.hash, "#sec2");

      // Backward relative link ../index.html (still strictly inside workspace root wsDir)
      const back = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/resolve-link",
        headers,
        body: { basePath: repHtml, href: "../index.html" },
      });
      assert.equal(back.status, 200, `Expected 200 for ../index.html inside workspace, got ${back.status}: ${JSON.stringify(back.json)}`);
      assert.equal(path.basename(back.json.path), "index.html");

      // Preview with initialHash embeds hash in _initVS AND drops stale saved scrollY
      await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/view-state",
        headers,
        body: { path: repHtml, viewState: { scrollY: 777, ratioY: 0.5 } },
      });
      const prevHash = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/preview",
        headers,
        body: { path: repHtml, initialHash: "#sec2" },
      });
      assert.equal(prevHash.status, 200);
      assert.ok(prevHash.json.data.html.includes('"hash":"#sec2"'), "initialHash MUST be embedded in _initVS");
      assert.ok(!prevHash.json.data.html.includes('"scrollY":777'), "initialHash MUST drop stale scrollY so anchor scroll is not clobbered");

      // Security blocks: escape outside workspace (BOTH existing & missing -> identical 403 outside_authorized_root, zero oracle!), disallowed ext, remote SSH basePath
      const esc = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/resolve-link",
        headers,
        body: { basePath: idxHtml, href: "../../outside-secret.html" },
      });
      assert.equal(esc.status, 403, `Escape outside workspace MUST return 403, got ${esc.status}`);
      assert.equal(esc.json.reason, "outside_authorized_root");

      const escMissing = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/resolve-link",
        headers,
        body: { basePath: idxHtml, href: "../../outside-does-not-exist-999.html" },
      });
      assert.equal(escMissing.status, 403, "Out-of-root missing file MUST return identical 403 (zero existence oracle)");
      assert.equal(escMissing.json.reason, "outside_authorized_root");

      const badExt = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/resolve-link",
        headers,
        body: { basePath: idxHtml, href: "daily-papers-index.json" },
      });
      assert.equal(badExt.status, 400);

      const remBase = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/resolve-link",
        headers,
        body: { basePath: "ssh://myserver-sz/tmp/index.html", href: "sub.html" },
      });
      assert.equal(remBase.status, 403);

      // Local shim embeds open-local-link; remote shim does NOT activate open-local-link in click policy
      const localShim = rewriteHtmlSrcdocHead("<html><body><a href='a.html'>A</a></body></html>", {
        isRemote: false,
        bridgeToken: "b1",
        replyToken: "r1",
      });
      const remoteShim = rewriteHtmlSrcdocHead("<html><body><a href='a.html'>A</a></body></html>", {
        isRemote: true,
        bridgeToken: "b2",
        replyToken: "r2",
      });
      assert.ok(localShim.includes('type:"open-local-link"') && localShim.includes("_bridgeOpenLocalLink(localHref"));
      assert.ok(!remoteShim.includes("_bridgeOpenLocalLink(localHref"), "Remote HTML shim MUST NOT invoke _bridgeOpenLocalLink");
    });

    await test("v1.6.13 Sidecar /api/open-external uses foreground SHOpenFolderAndSelectItems, validates inputs, and blocks remote/sensitive/outside paths", async () => {
      const headers = { "X-Rich-Preview-Token": sidecar.token };
      // Input validation on revealFileInOsManager (no OS GUI spawned)
      for (const badPath of ["", "relative/file.txt", "C:\\foo\nbar.txt", "C:\\foo\u0000bar.txt"]) {
        const r = await revealFileInOsManager(badPath);
        assert.equal(r.ok, false, `revealFileInOsManager must reject invalid path: ${JSON.stringify(badPath)}`);
      }
      // /api/open-external security boundaries
      const rem = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/open-external",
        headers,
        body: { path: "ssh://myserver-sz/tmp/report.html" },
      });
      assert.equal(rem.status, 400);

      const envTarget = path.join(wsDir, "daily-share", ".env");
      const sens = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/open-external",
        headers,
        body: { path: envTarget },
      });
      assert.equal(sens.status, 403);

      const outside = path.join(tmpBase, "outside-secret.html");
      const outRes = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/open-external",
        headers,
        body: { path: outside },
      });
      assert.equal(outRes.status, 403);

      // Verify built sidecar bundle ships 2-PIDL SHOpenFolderAndSelectItems + COM SelectItem(29) + BringToFront and drops hidden explorer.exe call
      const builtSidecar = fs.readFileSync(path.join(REPO_ROOT, "sidecars/file_preview/dist/main.mjs"), "utf8");
      assert.ok(builtSidecar.includes("SHOpenFolderAndSelectItems"), "Built sidecar MUST include SHOpenFolderAndSelectItems");
      assert.ok(
        builtSidecar.includes("ILClone") && builtSidecar.includes("ILRemoveLastID") && builtSidecar.includes("ILFindLastID"),
        "Built sidecar MUST use 2-PIDL parent+child selection for SHOpenFolderAndSelectItems"
      );
      assert.ok(
        builtSidecar.includes("SelectItem($item, 29)") && builtSidecar.includes("Test-WindowSelected"),
        "Built sidecar MUST verify and enforce COM SelectItem(SVSI_SELECT|SVSI_DESELECTOTHERS|SVSI_ENSUREVISIBLE|SVSI_FOCUSED)"
      );
      assert.ok(builtSidecar.includes("BringToFront"), "Built sidecar MUST raise Explorer to foreground");
      assert.ok(builtSidecar.includes("windowsVerbatimArguments"), "Built sidecar fallback MUST use windowsVerbatimArguments");
      assert.ok(!builtSidecar.includes('execFile("explorer.exe"'), "Built sidecar MUST NOT use broken hidden execFile explorer.exe");
    });
  } finally {
    sidecar.close();
  }

  // 4. Bundled MCP Server E2E tests
  const mcp = startMcpClient({ RICH_PREVIEW_DATA_DIR: dataDir });
  try {
    await test("MCP initialize & open_rich_file_viewer return immediately without blocking on PowerShell", async () => {
      const init = await mcp.rpc("initialize", { protocolVersion: "2024-11-05" });
      assert.equal(init.result.serverInfo.version, pluginJson.version);
      assert.ok(init.result.capabilities.resources);

      const t0 = performance.now();
      const opened = await mcp.rpc("tools/call", {
        name: "open_rich_file_viewer",
        arguments: { file: { name: "data.csv", resourceUri: "antigravity-file://1" } },
      });
      const dt = performance.now() - t0;
      assert.equal(opened.result.structuredContent.ok, true);
      assert.ok(dt < 200, `open_rich_file_viewer should not block on PowerShell COM probe (took ${dt.toFixed(1)}ms)`);
    });

    await test("MCP tools/list claims accurate extensions (no unsupported .xls), hides open_rich_file_viewer from model, exposes update_plugin, and resources/read works", async () => {
      const tl = await mcp.rpc("tools/list");
      const viewerTool = tl.result.tools.find((t) => t.name === "open_rich_file_viewer");
      assert.deepEqual(viewerTool._meta.ui.visibility, ["app"], "open_rich_file_viewer must hide from model via visibility: ['app']");
      for (const appToolName of ["app_write_clipboard", "app_open_external_url", "app_resolve_local_link", "app_load_local_link_snapshot"]) {
        const appTool = tl.result.tools.find((t) => t.name === appToolName);
        assert.ok(appTool, `${appToolName} must be registered`);
        assert.deepEqual(appTool._meta.ui.visibility, ["app"], `${appToolName} must be hidden from model via visibility: ['app']`);
      }

      // Verify app_open_external_url & app_write_clipboard reject unsafe inputs
      const badOpen = await mcp.rpc("tools/call", {
        name: "app_open_external_url",
        arguments: { url: "javascript:alert(1)" },
      });
      assert.equal(badOpen.result.isError, true, "app_open_external_url must reject javascript: URLs");
      const badClip = await mcp.rpc("tools/call", {
        name: "app_write_clipboard",
        arguments: { text: "z".repeat(1024 * 1024 + 32) },
      });
      assert.equal(badClip.result.isError, true, "app_write_clipboard must reject >1 MiB payloads");

      const rl = await mcp.rpc("resources/list");
      const viewerRes = rl.result.resources.find((r) => r.uri === "ui://rich-preview/file-viewer.html");
      assert.ok(viewerRes?._meta?.ui?.permissions?.clipboardWrite, "MCP App viewer resource must declare permissions.clipboardWrite");
      const exts = viewerTool._meta["com.google.antigravity/ui"].entrypoints[0].extensions;
      assert.ok(exts.includes(".html"));
      assert.ok(exts.includes(".xlsx"));
      assert.ok(exts.includes(".pdf"), "open_rich_file_viewer must claim .pdf so clicked PDFs get Ctrl+wheel zoom & Space+drag pan");
      assert.ok(exts.includes(".png") && exts.includes(".jpg") && exts.includes(".svg") && exts.includes(".webp"), "open_rich_file_viewer must claim image/SVG extensions");
      assert.ok(!exts.includes(".xls"), ".xls must not be claimed when ExcelJS does not parse BIFF8");
      assert.ok(tl.result.tools.some((t) => t.name === "update_plugin"), "update_plugin MCP tool must be registered");

      // Verify open_rich_file_viewer never mints unverified script-execution trust flags
      const openOk = await mcp.rpc("tools/call", {
        name: "open_rich_file_viewer",
        arguments: { file: { name: "trust.html", resourceUri: "antigravity-file://trust-1" } },
      });
      assert.equal("trustedLocal" in openOk.result.structuredContent.file, false, "open_rich_file_viewer must not mint trustedLocal");
      assert.equal(
        "trustedLocal" in openOk.result.structuredContent.tabs.find((t) => t.resourceUri === "antigravity-file://trust-1"),
        false,
        "session tabs must not carry unverified trustedLocal"
      );

      const rr = await mcp.rpc("resources/read", { uri: "ui://rich-preview/file-viewer.html" });
      assert.equal(rr.result.contents[0].mimeType, "text/html;profile=mcp-app");
      assert.ok(rr.result.contents[0].text.length > 100000);
    });

    await test("MCP preview_file blocks sensitive .env and accepts normal workspace HTML", async () => {
      const bad = await mcp.rpc("tools/call", {
        name: "preview_file",
        arguments: { path: path.join(wsDir, ".env") },
      });
      assert.equal(bad.result.isError, true);

      const badRemote = await mcp.rpc("tools/call", {
        name: "preview_file",
        arguments: { path: "myserver-sz:/home/user/.ssh/id_rsa" },
      });
      assert.equal(badRemote.result.isError, true);

      const badRemoteFlag = await mcp.rpc("tools/call", {
        name: "preview_file",
        arguments: { path: "/tmp/a.html", sshHost: "-oProxyCommand=calc" },
      });
      assert.equal(badRemoteFlag.result.isError, true);

      const badUnlistedHost = await mcp.rpc("tools/call", {
        name: "preview_file",
        arguments: { path: "/tmp/a.html", sshHost: "unlisted-evil-host-99999.invalid" },
      });
      assert.equal(badUnlistedHost.result.isError, true);

      // Direct local path inside cache/remote_ssh MUST be rejected by local preview branch!
      const fakeRemoteCacheFile = path.join(dataDir, "cache", "remote_ssh", "data", "deadbeef.html");
      fs.mkdirSync(path.dirname(fakeRemoteCacheFile), { recursive: true });
      fs.writeFileSync(fakeRemoteCacheFile, "<h1>remote cached</h1>", "utf8");
      const badLocalCacheOpen = await mcp.rpc("tools/call", {
        name: "preview_file",
        arguments: { path: fakeRemoteCacheFile },
      });
      assert.equal(badLocalCacheOpen.result.isError, true, "MCP local preview_file must reject direct SSH cache path");

      const good = await mcp.rpc("tools/call", {
        name: "preview_file",
        arguments: { path: sampleHtmlPath },
      });
      assert.notEqual(good.result.isError, true);
      assert.ok(good.result.content[0].text.includes("sidecar://rich-preview/file_preview/"));
    });

    await test("MCP app_render_excel_bytes separates cacheKey by extension & rejects >12MB payloads", async () => {
      const b64 = fs.readFileSync(bigCsvPath).toString("base64");
      const rCsv = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "data.csv", base64: b64 },
      });
      const rTsv = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "data.tsv", base64: b64 },
      });
      assert.equal(rCsv.result.structuredContent.ok, true);
      assert.equal(rCsv.result.structuredContent.pageSize, 50);
      assert.equal(rCsv.result.structuredContent.totalPages, 3);
      assert.notEqual(
        rCsv.result.structuredContent.cacheKey,
        rTsv.result.structuredContent.cacheKey,
        "Identical bytes with different extensions must have distinct cacheKeys"
      );

      // Oversized payload rejected BEFORE decode
      const hugeFakeB64 = "A".repeat(17 * 1024 * 1024);
      const rHuge = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "huge.csv", base64: hugeFakeB64 },
      });
      assert.equal(rHuge.result.isError, true);
    });

    await test("ExcelJS loader safely renders openpyxl default-namespace <wsDr> charts, VML comments, broken tables & blocks ZIP bombs", async () => {
      // 1. Default-namespace <wsDr> + leading-slash rels + adjacent self-closing/paired sibling tags + ns-prefixed tags:
      //    MUST complete in Stage 1 while preserving cell text, formula, merges, AND adjacent paired external hyperlink!
      const openpyxlBuf = buildSyntheticOpenpyxlChartXlsx();
      const rMcp = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "Zone_2_Polarity.xlsx", base64: openpyxlBuf.toString("base64"), hasHeader: true },
      });
      assert.notEqual(rMcp.result.isError, true, `openpyxl chart XLSX must render cleanly, got: ${JSON.stringify(rMcp.result)}`);
      const sc = rMcp.result.structuredContent;
      assert.equal(sc.ok, true);
      assert.equal(sc.loadStage, 1, "Normal openpyxl chart XLSX must succeed in Stage 1");
      assert.deepEqual(sc.sheetNames, ["Polarity"]);
      assert.deepEqual(sc.headers, ["Gene", "Score"]);
      assert.equal(sc.totalRows, 3);
      assert.equal(sc.rows[0].cells[0].w, "GeneA");
      assert.equal(
        sc.rows[0].cells[0].h,
        "https://example.org/geneA",
        "Paired external hyperlink <Relationship></Relationship> immediately after self-closing drawing tag MUST survive!"
      );
      assert.equal(sc.rows[0].cells[1].w, "42");
      assert.equal(sc.rows[1].cells[0].w, "Total");
      assert.equal(sc.rows[1].cells[1].w, "42");
      assert.equal(sc.rows[1].cells[1].f, "=SUM(B2:B2)");
      assert.equal(sc.rows[2].cells[0].w, "MergedFooter");
      assert.ok(Array.isArray(sc.merges) && sc.merges.length === 1, "Merged cell A4:B4 must be preserved");

      // 2. Stage-2 fallback: malformed xl/tables/table1.xml MUST explicitly trigger Stage 2 and preserve full cell fidelity!
      const brokenTblBuf = buildSyntheticOpenpyxlChartXlsx({ includeBrokenTable: true });
      const rTbl = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "BrokenTable.xlsx", base64: brokenTblBuf.toString("base64"), hasHeader: true },
      });
      assert.notEqual(rTbl.result.isError, true, "Broken xl/tables XML must fall back cleanly without failing preview");
      const sc2 = rTbl.result.structuredContent;
      assert.equal(sc2.loadStage, 2, "Broken xl/tables XML MUST explicitly exercise Stage-2 fallback");
      assert.deepEqual(sc2.headers, ["Gene", "Score"]);
      assert.equal(sc2.rows[0].cells[0].w, "GeneA");
      assert.equal(sc2.rows[0].cells[0].h, "https://example.org/geneA", "External hyperlink MUST survive Stage 2");
      assert.equal(sc2.rows[0].cells[1].w, "42");
      assert.equal(sc2.rows[1].cells[1].f, "=SUM(B2:B2)", "Formula MUST survive Stage 2");
      assert.equal(sc2.rows[2].cells[0].w, "MergedFooter");
      assert.ok(Array.isArray(sc2.merges) && sc2.merges.length === 1, "Merged cell A4:B4 MUST survive Stage 2");

      // 3. DTD/ENTITY declaration in metadata XML MUST be rejected unconditionally (even in [Content_Types].xml with zero drawings!)
      const dtdBuf = buildSyntheticOpenpyxlChartXlsx({ includeDtd: true });
      const rDtd = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "DtdEvil.xlsx", base64: dtdBuf.toString("base64") },
      });
      assert.equal(rDtd.result.isError, true, "XLSX sheet rels containing <!DOCTYPE/<!ENTITY MUST be rejected");

      const dtdCtBuf = buildSyntheticOpenpyxlChartXlsx({ includeDrawings: false, includeDtdInContentTypesOnly: true });
      const rDtdCt = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "DtdCtNoDrawings.xlsx", base64: dtdCtBuf.toString("base64") },
      });
      assert.equal(rDtdCt.result.isError, true, "Unconditional DTD check MUST reject <!DOCTYPE in [Content_Types].xml even when zero parts removed");

      // 4. ZIP-bomb entry-count guard (>2500 entries) cleanly rejected BEFORE JSZip/ExcelJS allocation
      const entryBombBuf = buildSyntheticOpenpyxlChartXlsx({ extraEntryCount: 2550 });
      const rEntryBomb = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "EntryBomb.xlsx", base64: entryBombBuf.toString("base64") },
      });
      assert.equal(rEntryBomb.result.isError, true, "XLSX ZIP with >2500 entries must be rejected cleanly");

      // 5. Real forged-header per-entry DEFLATE ZIP bomb (132 MiB > 128 MiB cap, header forged to 100 bytes!)
      const deflateBombBuf = buildForgedHeaderDeflateBombXlsx({ entryMb: 132, entryCount: 1 });
      const rDeflateBomb = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "ForgedDeflateBomb.xlsx", base64: deflateBombBuf.toString("base64") },
      });
      assert.equal(rDeflateBomb.result.isError, true, "Forged-header 132 MiB DEFLATE ZIP bomb MUST be rejected by streaming inflation guard");
      assert.ok(
        /实际解压体积超过安全上限|ZIP 炸弹/.test(JSON.stringify(rDeflateBomb.result)),
        `Expected inflation-limit rejection message, got: ${JSON.stringify(rDeflateBomb.result)}`
      );

      // 6. MEASURED aggregate inflation bomb: Entries 1 & 2 = honest 90 MiB valid XML (180 MiB total),
      //    Entry 3 = 90 MiB real DEFLATE with FORGED uncompSize=100 (passes declared budget, MUST fail mid-stream at 250 MiB!)
      const aggBombBuf = buildForgedHeaderDeflateBombXlsx({
        entryMb: 90,
        forgedUncompSize: 100,
        entryCount: 3,
        forgeLastOnly: true,
      });
      const rAggBomb = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "AggregateBomb.xlsx", base64: aggBombBuf.toString("base64") },
      });
      assert.equal(rAggBomb.result.isError, true, "Measured 3x90 MiB (270 MiB > 250 MiB) aggregate inflation MUST be rejected");
      assert.ok(
        /实际解压体积超过安全上限|ZIP 炸弹/.test(JSON.stringify(rAggBomb.result)),
        `Expected measured aggregate inflation diagnostic, got: ${JSON.stringify(rAggBomb.result)}`
      );

      // 7. Overlapping/aliased local ranges, CD-to-EOCD gap, AND EOCD count mismatch MUST all be rejected!
      const aliasBombBuf = buildForgedHeaderDeflateBombXlsx({ entryMb: 1, entryCount: 2, aliasOverlap: true });
      const rAlias = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "AliasOverlap.xlsx", base64: aliasBombBuf.toString("base64") },
      });
      assert.equal(rAlias.result.isError, true, "Overlapping/aliased ZIP local ranges MUST be rejected");
      assert.ok(/重叠或别名/.test(JSON.stringify(rAlias.result)));

      const gapZipBuf = buildForgedHeaderDeflateBombXlsx({ entryMb: 1, entryCount: 1, cdGapBytes: 16 });
      const rGap = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "CdGap.xlsx", base64: gapZipBuf.toString("base64") },
      });
      assert.equal(rGap.result.isError, true, "Gap between Central Directory and EOCD MUST be rejected");
      assert.ok(/异常间隙/.test(JSON.stringify(rGap.result)));

      const eocdMismatchBuf = buildForgedHeaderDeflateBombXlsx({ entryBytes: 10, forgedUncompSize: 10, entryCount: 1, eocdCountOverride: 2 });
      const rEocdCount = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "EocdCountMismatch.xlsx", base64: eocdMismatchBuf.toString("base64") },
      });
      assert.equal(rEocdCount.result.isError, true, "EOCD entry count mismatch MUST be rejected");
      assert.ok(/目录尾声明.*不一致/.test(JSON.stringify(rEocdCount.result)), `Got: ${JSON.stringify(rEocdCount.result)}`);

      // 8. Sub-budget declared-vs-actual size mismatch (BOTH DEFLATE & STORE) AND untouched CRC-32 corruption MUST be rejected!
      const subDeflateMismatchBuf = buildForgedHeaderDeflateBombXlsx({ entryBytes: 10, forgedUncompSize: 999, entryCount: 1, method: 8 });
      const rSubDeflate = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "SubDeflateMismatch.xlsx", base64: subDeflateMismatchBuf.toString("base64") },
      });
      assert.equal(rSubDeflate.result.isError, true, "DEFLATE sub-budget size mismatch MUST be rejected");
      assert.ok(/实际解压大小与声明大小不一致/.test(JSON.stringify(rSubDeflate.result)));

      const subStoreMismatchBuf = buildForgedHeaderDeflateBombXlsx({ entryBytes: 10, forgedUncompSize: 999, entryCount: 1, method: 0 });
      const rSubStore = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "SubStoreMismatch.xlsx", base64: subStoreMismatchBuf.toString("base64") },
      });
      assert.equal(rSubStore.result.isError, true, "STORE sub-budget size mismatch MUST be rejected");
      assert.ok(/实际解压大小与声明大小不一致/.test(JSON.stringify(rSubStore.result)));

      const badCrcBuf = buildSyntheticOpenpyxlChartXlsx({ corruptSheetCrc: true });
      const rBadCrc = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "CorruptCrc.xlsx", base64: badCrcBuf.toString("base64") },
      });
      assert.equal(rBadCrc.result.isError, true, "Corrupted CRC-32 on untouched entry MUST be rejected");
      assert.ok(/CRC-32 校验失败/.test(JSON.stringify(rBadCrc.result)), `Got: ${JSON.stringify(rBadCrc.result)}`);

      // 9. Non-canonical ZIP member names (dot segments, repeated slashes, backslashes) MUST be rejected before classification!
      for (const badName of [
        "xl/./worksheets/sheet1.xml",
        "xl//worksheets/sheet1.xml",
        "xl/foo/../worksheets/sheet1.xml",
        "xl\\worksheets\\sheet1.xml",
      ]) {
        const badPathBuf = buildSyntheticOpenpyxlChartXlsx({ nonCanonicalSheetName: badName });
        const rBadPath = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: { filename: "BadZipPath.xlsx", base64: badPathBuf.toString("base64") },
        });
        assert.equal(rBadPath.result.isError, true, `Non-canonical ZIP entry "${badName}" MUST be rejected`);
        assert.ok(/非规范路径/.test(JSON.stringify(rBadPath.result)), `Got: ${JSON.stringify(rBadPath.result)}`);
      }

      // 10. Fail-closed metadata XML checks: UTF-16LE BOM, >350-char XML declaration encoding, and malformed/unclosed metadata!
      const utf16DtdBuf = buildSyntheticOpenpyxlChartXlsx({ includeDtd: true, utf16Rels: true });
      const rUtf16 = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "Utf16Dtd.xlsx", base64: utf16DtdBuf.toString("base64") },
      });
      assert.equal(rUtf16.result.isError, true, "UTF-16LE metadata XML MUST be rejected fail-closed");
      assert.ok(/非 UTF-8 编码/.test(JSON.stringify(rUtf16.result)));

      const longDeclBuf = buildSyntheticOpenpyxlChartXlsx({ longEncodingDecl: true });
      const rLongDecl = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "LongDecl.xlsx", base64: longDeclBuf.toString("base64") },
      });
      assert.equal(rLongDecl.result.isError, true, "Long (>350 char) non-UTF-8 XML declaration MUST be rejected");
      assert.ok(/不受支持的编码/.test(JSON.stringify(rLongDecl.result)), `Got: ${JSON.stringify(rLongDecl.result)}`);

      const malformedBuf = buildSyntheticOpenpyxlChartXlsx({ malformedRels: true });
      const rMalformed = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "MalformedRels.xlsx", base64: malformedBuf.toString("base64") },
      });
      assert.equal(rMalformed.result.isError, true, "Malformed/unclosed metadata XML MUST fail closed");
      assert.ok(/格式不符合规范|未闭合|语法损坏/.test(JSON.stringify(rMalformed.result)), `Got: ${JSON.stringify(rMalformed.result)}`);

      // 11. Workbook model amplification budgets: mergeCell A1:XFD1048576 (17B cells) AND col max=10000000 rejected fast!
      const mergeBombBuf = buildSyntheticOpenpyxlChartXlsx({ mergeBomb: true });
      const tMerge0 = performance.now();
      const rMergeBomb = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "MergeBomb.xlsx", base64: mergeBombBuf.toString("base64") },
      });
      assert.equal(rMergeBomb.result.isError, true, "A1:XFD1048576 mergeCell amplification bomb MUST be rejected");
      assert.ok(/合并单元格范围/.test(JSON.stringify(rMergeBomb.result)), `Got: ${JSON.stringify(rMergeBomb.result)}`);
      assert.ok(performance.now() - tMerge0 < 1000, "Merge bomb must fail fast before ExcelJS allocates cells");

      const colBombBuf = buildSyntheticOpenpyxlChartXlsx({ colBomb: true });
      const rColBomb = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "ColBomb.xlsx", base64: colBombBuf.toString("base64") },
      });
      assert.equal(rColBomb.result.isError, true, "col max=10000000 amplification bomb MUST be rejected");
      assert.ok(/工作表列范围/.test(JSON.stringify(rColBomb.result)), `Got: ${JSON.stringify(rColBomb.result)}`);

      // 12. XML nesting depth cap (depth=300 > MAX_XML_NESTING_DEPTH=256 rejected fast; valid depth=120 succeeds in Stage 1!)
      const deepOverBuf = buildSyntheticOpenpyxlChartXlsx({ deepNestingDepth: 300 });
      const rDeepOver = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "DeepNestOver256.xlsx", base64: deepOverBuf.toString("base64") },
      });
      assert.equal(rDeepOver.result.isError, true, "XML nesting depth > 256 MUST be rejected");
      assert.ok(/嵌套深度超过安全上限/.test(JSON.stringify(rDeepOver.result)), `Got: ${JSON.stringify(rDeepOver.result)}`);

      const deepValidBuf = buildSyntheticOpenpyxlChartXlsx({ deepNestingDepth: 120 });
      const rDeep = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "DeepNest120.xlsx", base64: deepValidBuf.toString("base64"), hasHeader: true },
      });
      assert.notEqual(rDeep.result.isError, true, `Valid depth-120 XML must render cleanly, got: ${JSON.stringify(rDeep.result)}`);
      assert.equal(rDeep.result.structuredContent.loadStage, 1);
      assert.equal(rDeep.result.structuredContent.rows[0].cells[0].h, "https://example.org/geneA");

      // 13. UTF-8 BOM member name rejection, case-sensitive allowlist, malformed workbook.xml fail-closed,
      //     5100-merge quadratic-intersection cap, out-of-bounds cell coordinate, AND late-column sparse query!
      const bomNameBuf = buildSyntheticOpenpyxlChartXlsx({ bomPrefixSheetName: true });
      const rBomName = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "BomName.xlsx", base64: bomNameBuf.toString("base64") },
      });
      assert.equal(rBomName.result.isError, true, "UTF-8 BOM prefix on ZIP member name MUST be rejected");
      assert.ok(/BOM/.test(JSON.stringify(rBomName.result)), `Got: ${JSON.stringify(rBomName.result)}`);

      const wrongCaseBuf = buildSyntheticOpenpyxlChartXlsx({ nonCanonicalSheetName: "xl/worksheets/Sheet1.xml" });
      const rWrongCase = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "WrongCaseSheet.xlsx", base64: wrongCaseBuf.toString("base64") },
      });
      // Wrong-case Sheet1.xml is excluded by exact case-sensitive allowlist -> must NOT render GeneA!
      assert.ok(
        rWrongCase.result.isError === true || !JSON.stringify(rWrongCase.result).includes("GeneA"),
        `Wrong-case xl/worksheets/Sheet1.xml must be excluded, got: ${JSON.stringify(rWrongCase.result)}`
      );

      const badWbBuf = buildSyntheticOpenpyxlChartXlsx({ includeDrawings: false, malformedWorkbookXml: true });
      const rBadWb = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "MalformedWb.xlsx", base64: badWbBuf.toString("base64") },
      });
      assert.equal(rBadWb.result.isError, true, "Unbalanced xl/workbook.xml MUST fail closed");
      assert.ok(/格式不符合规范|不匹配|未闭合/.test(JSON.stringify(rBadWb.result)), `Got: ${JSON.stringify(rBadWb.result)}`);

      const manyMergesBuf = buildSyntheticOpenpyxlChartXlsx({ manyMergesBomb: true });
      const tMany0 = performance.now();
      const rManyMerges = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "ManyMerges.xlsx", base64: manyMergesBuf.toString("base64") },
      });
      assert.equal(rManyMerges.result.isError, true, "5100 disjoint merges (quadratic intersection DoS) MUST be rejected");
      assert.ok(/合并单元格条目数/.test(JSON.stringify(rManyMerges.result)), `Got: ${JSON.stringify(rManyMerges.result)}`);
      assert.ok(performance.now() - tMany0 < 1000, "Many-merges cap must reject fast before ExcelJS");

      const badCoordBuf = buildSyntheticOpenpyxlChartXlsx({ badCellCoord: true });
      const rBadCoord = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "BadCoord.xlsx", base64: badCoordBuf.toString("base64") },
      });
      assert.equal(rBadCoord.result.isError, true, "Out-of-bounds cell coordinate A999999 MUST be rejected before ExcelJS");
      assert.ok(/单元格坐标/.test(JSON.stringify(rBadCoord.result)), `Got: ${JSON.stringify(rBadCoord.result)}`);

      const lateColBuf = buildSyntheticOpenpyxlChartXlsx({ sparseLateCol: true });
      const rLateCol = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "LateColSparse.xlsx", base64: lateColBuf.toString("base64"), hasHeader: true, search: "LateCol250" },
      });
      assert.notEqual(rLateCol.result.isError, true, `Sparse late-column search must succeed, got: ${JSON.stringify(rLateCol.result)}`);
      assert.equal(rLateCol.result.structuredContent.totalCols, 5, "Column E at row 250 must NOT be missed");
      assert.equal(rLateCol.result.structuredContent.matchedRows, 1);
      assert.equal(rLateCol.result.structuredContent.rows[0].rowNumber, 250);
      assert.equal(rLateCol.result.structuredContent.rows[0].cells[4]?.w, "LateCol250");

      // 14. W3C saxes@5.0.1 strict XML conformance (duplicate attr, invalid XML name, unrecognized <!FOO> decl,
      //     multiple roots, stray text, unquoted attr, wrong OPC root) + real production 1,050,000 aggregate empty-row bomb!
      for (const [label, zipEntries, expectedRe] of [
        [
          "dup-attr",
          [{ name: "xl/worksheets/sheet1.xml", data: `<?xml version="1.0" encoding="UTF-8"?><worksheet a="1" a="2"><sheetData/></worksheet>` }],
          /duplicate attribute|格式不符合规范/i,
        ],
        [
          "bad-xml-name",
          [{ name: "xl/worksheets/sheet1.xml", data: `<?xml version="1.0" encoding="UTF-8"?><1bad/>` }],
          /格式不符合规范/,
        ],
        [
          "unrec-decl",
          [{ name: "xl/worksheets/sheet1.xml", data: `<?xml version="1.0" encoding="UTF-8"?><!FOO bar><worksheet/>` }],
          /被禁止的 DTD\/ENTITY 声明|格式不符合规范/,
        ],
        [
          "multi-root",
          [{ name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/><Extra/>` }],
          /格式不符合规范/,
        ],
        [
          "stray-text",
          [{ name: "xl/workbook.xml", data: `<?xml version="1.0" encoding="UTF-8"?>STRAY_TEXT<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>` }],
          /格式不符合规范/,
        ],
        [
          "unquoted-attr",
          [{ name: "xl/worksheets/sheet1.xml", data: `<?xml version="1.0" encoding="UTF-8"?><worksheet badattr=unquoted><sheetData/></worksheet>` }],
          /格式不符合规范/,
        ],
        [
          "wrong-opc-root",
          [
            {
              name: "xl/worksheets/_rels/sheet1.xml.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationship xmlns="http://schemas.openxmlformats.org/package/2006/relationships" Id="r1" Target="/xl/drawings/drawing1.xml"/>`,
            },
          ],
          /根元素不符合 OPC 规范/,
        ],
      ]) {
        const zBuf = makeStoredZip(zipEntries);
        const r = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: { filename: `${label}.xlsx`, base64: zBuf.toString("base64") },
        });
        assert.equal(r.result.isError, true, `W3C XML gate "${label}" MUST reject`);
        assert.ok(expectedRe.test(JSON.stringify(r.result)), `W3C XML gate "${label}" got: ${JSON.stringify(r.result)}`);
      }

      // Real production MAX_TOTAL_ROWS=1_000_000 aggregate empty-row bomb (3 sheets x 350,000 <row/> = 1,050,000 rows, <10 KB DEFLATE!)
      const bigEmptyRowsXml = `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${"<row/>".repeat(350_000)}</sheetData></worksheet>`;
      const aggEmptyRowsBuf = makeStoredZip([
        { name: "xl/worksheets/sheet1.xml", data: bigEmptyRowsXml, deflate: true },
        { name: "xl/worksheets/sheet2.xml", data: bigEmptyRowsXml, deflate: true },
        { name: "xl/worksheets/sheet3.xml", data: bigEmptyRowsXml, deflate: true },
      ]);
      const rAggRows = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "AggEmptyRows1M.xlsx", base64: aggEmptyRowsBuf.toString("base64") },
      });
      assert.equal(rAggRows.result.isError, true, "1,050,000 aggregate empty <row/> elements MUST be rejected by MAX_TOTAL_ROWS");
      assert.ok(/工作簿总行数超过安全上限/.test(JSON.stringify(rAggRows.result)), `Got: ${JSON.stringify(rAggRows.result)}`);

      // 15. Strict single-entry workbook cache admission (>48 MiB inflated served uncached & released)
      //     AND rewritten metadata per-part 4 MiB inflation cap!
      assert.equal(rMcp.result.structuredContent.cacheRetained, true, "Small workbook should be admitted to cache");
      const makeChunkedComments = (totalBytes) => {
        const segPayload = " ".repeat(512 * 1024 - 7);
        const seg = `<!--${segPayload}-->`;
        const fullCount = Math.floor(totalBytes / seg.length);
        const rem = totalBytes - fullCount * seg.length;
        const tail = rem >= 7 ? `<!--${" ".repeat(rem - 7)}-->` : " ".repeat(rem);
        return seg.repeat(fullCount) + tail;
      };
      const pad50Mb = makeChunkedComments(50 * 1024 * 1024);
      const bigUncachedBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Big50" sheetId="1" r:id="rId1"/></sheets></workbook>`,
          deflate: true,
        },
        {
          name: "xl/_rels/workbook.xml.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/worksheets/sheet1.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Uncached50MB</t></is></c></row></sheetData>${pad50Mb}</worksheet>`,
          deflate: true,
        },
      ]);
      const rUncached = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "Uncached50MB.xlsx", base64: bigUncachedBuf.toString("base64"), hasHeader: false },
      });
      assert.notEqual(rUncached.result.isError, true, `50 MiB inflated workbook must render cleanly, got: ${JSON.stringify(rUncached.result)}`);
      assert.equal(rUncached.result.structuredContent.rows[0].cells[0].w, "Uncached50MB");
      assert.equal(
        rUncached.result.structuredContent.cacheRetained,
        false,
        "Single workbook exceeding 48 MiB MAX_WORKBOOK_CACHE_INFLATED_BYTES MUST bypass cache admission"
      );

      // Rewritten metadata inflation expansion check: single-quote attribute values containing `"` chars
      // expand 6x (`"` -> `&quot;`) across multiple tags (<1 MiB each!) past 4 MiB MAX_METADATA_XML_BYTES!
      const quotesSeg = '"'.repeat(90_000); // ~90 KB input -> ~540 KB emitted (<1 MiB single-tag cap!)
      const relExpand10 = Array.from(
        { length: 10 },
        (_, i) =>
          `<Relationship Id="rIdBig${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target='https://example.org/?q=${quotesSeg}' TargetMode="External"/>`
      ).join("");
      const expandMetaBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/worksheets/_rels/sheet1.xml.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDraw" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="/xl/drawings/drawing1.xml"/>${relExpand10}</Relationships>`,
          deflate: true,
        },
      ]);
      const rMetaExpand = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "ExpandMetaOver4MB.xlsx", base64: expandMetaBuf.toString("base64") },
      });
      assert.equal(rMetaExpand.result.isError, true, "Rewritten metadata expanding past 4 MiB cap MUST be rejected");
      assert.ok(/重写后的表格元数据 XML 超过安全大小限制/.test(JSON.stringify(rMetaExpand.result)), `Got: ${JSON.stringify(rMetaExpand.result)}`);

      // Aggregate post-rewrite inflation check: every individual part & tag stays within its own cap
      // (sheet1=124.5 MiB < 128 MiB, sheet2=124.5 MiB < 128 MiB, rewritten rels=6x540 KB=~3.24 MiB < 4 MiB, input total=~249.5 MiB < 250 MiB),
      // yet canonical XML escaping pushes emitted aggregate to ~252.2 MiB > 250 MiB!
      const wsPad124_5Mb = makeChunkedComments(Math.floor(124.5 * 1024 * 1024));
      const ws124_5Xml = `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/>${wsPad124_5Mb}</worksheet>`;
      const relExpand6 = Array.from(
        { length: 6 },
        (_, i) =>
          `<Relationship Id="rIdBig${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target='https://example.org/?q=${quotesSeg}' TargetMode="External"/>`
      ).join("");
      const expandAggBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        { name: "xl/worksheets/sheet1.xml", data: ws124_5Xml, deflate: true },
        { name: "xl/worksheets/sheet2.xml", data: ws124_5Xml, deflate: true },
        {
          name: "xl/worksheets/_rels/sheet1.xml.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDraw" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="/xl/drawings/drawing1.xml"/>${relExpand6}</Relationships>`,
          deflate: true,
        },
      ]);
      const rAggExpand = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "ExpandAggOver250MB.xlsx", base64: expandAggBuf.toString("base64") },
      });
      assert.equal(rAggExpand.result.isError, true, "Post-rewrite emitted aggregate exceeding 250 MiB MUST be rejected");
      assert.ok(
        /重打包后的表格压缩包总解压体积超过安全上限/.test(JSON.stringify(rAggExpand.result)),
        `Expected aggregate post-rewrite diagnostic, got: ${JSON.stringify(rAggExpand.result)}`
      );

      // 16. OpenXML SDK / officecli prefixed SpreadsheetML (<x:workbook>, <x:worksheet>, <x:styleSheet>, <x:sst>),
      //     ISO-Strict OOXML + non-r rels prefix (ns1:id), prefixed OPC metadata (<rel:Relationships>, <ct:Types>),
      //     and streaming post-normalization per-part & aggregate byte caps!
      const bomBuf = Buffer.from([0xef, 0xbb, 0xbf]);
      const officeCliPrefixedBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: Buffer.concat([
            bomBuf,
            Buffer.from(
              `<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
              "utf8"
            ),
          ]),
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: Buffer.concat([
            bomBuf,
            Buffer.from(
              `<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/xl/workbook.xml" Id="Rd09cb23629184089" /></Relationships>`,
              "utf8"
            ),
          ]),
          deflate: false,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version='1.0' encoding='UTF-8'?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheets><x:sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="Internal validation" sheetId="1" r:id="R76e395a917cf42cc"/></x:sheets></x:workbook>`,
          deflate: true,
        },
        {
          name: "xl/_rels/workbook.xml.rels",
          data: Buffer.concat([
            bomBuf,
            Buffer.from(
              `<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="/xl/styles.xml" Id="Rstyles"/><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="/xl/sharedStrings.xml" Id="Rsst"/><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml" Id="R76e395a917cf42cc"/></Relationships>`,
              "utf8"
            ),
          ]),
          deflate: true,
        },
        {
          name: "xl/styles.xml",
          data: `<?xml version='1.0' encoding='UTF-8'?><x:styleSheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:fonts count="1"><x:font><x:sz val="11"/><x:name val="Calibri"/></x:font></x:fonts><x:fills count="1"><x:fill><x:patternFill patternType="none"/></x:fill></x:fills><x:borders count="1"><x:border/></x:borders><x:cellXfs count="1"><x:xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></x:cellXfs></x:styleSheet>`,
          deflate: true,
        },
        {
          name: "xl/sharedStrings.xml",
          data: `<?xml version="1.0" encoding="utf-8"?><x:sst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="2" uniqueCount="2"><x:si><x:t>Metric</x:t></x:si><x:si><x:t xml:space="preserve">  SpacedGene  </x:t></x:si></x:sst>`,
          deflate: true,
        },
        {
          name: "xl/worksheets/sheet1.xml",
          data: `<?xml version='1.0' encoding='UTF-8'?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData><x:row r="1"><x:c r="A1" t="s"><x:v>0</x:v></x:c><x:c r="B1" t="inlineStr"><x:is><x:t>Score</x:t></x:is></x:c></x:row><x:row r="2"><x:c r="A2" t="s"><x:v>1</x:v></x:c><x:c r="B2"><x:v>99</x:v></x:c></x:row><x:row r="3"><x:c r="A3" t="inlineStr"><x:is><x:t>Sum</x:t></x:is></x:c><x:c r="B3"><x:f>SUM(B2:B2)</x:f><x:v>99</x:v></x:c></x:row><x:row r="4"><x:c r="A4" t="inlineStr"><x:is><x:t>PrefixedMerge</x:t></x:is></x:c></x:row></x:sheetData><x:mergeCells count="1"><x:mergeCell ref="A4:B4"/></x:mergeCells></x:worksheet>`,
          deflate: true,
        },
      ]);
      const rOfficeCli = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "OfficeCliPrefixed.xlsx", base64: officeCliPrefixedBuf.toString("base64"), hasHeader: true },
      });
      assert.notEqual(rOfficeCli.result.isError, true, `officecli prefixed workbook MUST render, got: ${JSON.stringify(rOfficeCli.result)}`);
      const scOc = rOfficeCli.result.structuredContent;
      assert.deepEqual(scOc.sheetNames, ["Internal validation"]);
      assert.equal(scOc.rows[0].cells[0].w, "  SpacedGene  ", "Must preserve xml:space='preserve' inside prefixed <x:sst>");
      assert.equal(scOc.rows[1].cells[1].f, "=SUM(B2:B2)");
      assert.equal(scOc.rows[1].cells[1].w, "99");
      assert.deepEqual(scOc.merges, [{ s: { r: 2, c: 0 }, e: { r: 2, c: 1 } }]);

      // 16b. FULL ISO-Strict OOXML (both XML namespaces AND Strict relationship Type URIs!) + non-r rels prefix (ns1:id)
      //      + prefixed OPC metadata (<rel:Relationships>, <ct:Types>) + foreign unprefixed & custom-NS children
      //      + attribute tab/LF/CR & text CR round-trip preservation!
      const strictPrefixedBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><ct:Types xmlns:ct="http://schemas.openxmlformats.org/package/2006/content-types"><ct:Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><ct:Default Extension="xml" ContentType="application/xml"/><ct:Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><ct:Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></ct:Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><rel:Relationships xmlns:rel="http://schemas.openxmlformats.org/package/2006/relationships"><rel:Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" Target="xl/workbook.xml"/></rel:Relationships>`,
          deflate: true,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><ss:workbook xmlns:ss="http://purl.oclc.org/ooxml/spreadsheetml/main" xmlns:ns1="http://purl.oclc.org/ooxml/officeDocument/relationships"><ss:sheets><ss:sheet name="Strict&#x9;Sheet" sheetId="1" ns1:id="rId1"/></ss:sheets></ss:workbook>`,
          deflate: true,
        },
        {
          name: "xl/_rels/workbook.xml.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><rel:Relationships xmlns:rel="http://schemas.openxmlformats.org/package/2006/relationships"><rel:Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet" Target="worksheets/sheet1.xml"/></rel:Relationships>`,
          deflate: true,
        },
        {
          name: "xl/worksheets/sheet1.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><ss:worksheet xmlns:ss="http://purl.oclc.org/ooxml/spreadsheetml/main"><ss:sheetData><ss:row r="1"><ss:c r="A1" t="inlineStr"><ss:is><ss:t xml:space="preserve">Line1&#xD;&#xA;Line2&#xD;End</ss:t></ss:is></ss:c></ss:row></ss:sheetData><ss:extLst><ss:ext uri="{0000}&#xA;&#xD;&#x9;"><plainForeign/><customExt xmlns="http://example.org/ext"><ss:ignoredNested/><innerCustom/></customExt></ss:ext></ss:extLst></ss:worksheet>`,
          deflate: true,
        },
      ]);
      const rStrict = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "StrictPrefixed.xlsx", base64: strictPrefixedBuf.toString("base64"), hasHeader: false },
      });
      assert.notEqual(rStrict.result.isError, true, `Full ISO-Strict prefixed workbook MUST render, got: ${JSON.stringify(rStrict.result)}`);
      assert.deepEqual(rStrict.result.structuredContent.sheetNames, ["Strict\tSheet"], "Must preserve &#x9; tab in attribute round-trip!");
      assert.equal(
        rStrict.result.structuredContent.rows[0].cells[0].w,
        "Line1\r\nLine2\rEnd",
        "Must preserve &#xD; CR in text round-trip without turning CR into LF!"
      );

      // 16b-2. Explicit fail-closed on foreign xmlns:r prefix conflict when canonicalizing rels alias (ns1:id)
      const rConflictBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://example.org/foreign-r" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:sheets><x:sheet name="Conflict" sheetId="1" rel:id="rId1"/></x:sheets></x:workbook>`,
          deflate: true,
        },
      ]);
      const rConflictRes = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "ForeignRConflict.xlsx", base64: rConflictBuf.toString("base64") },
      });
      assert.equal(rConflictRes.result.isError, true, "Foreign xmlns:r conflict MUST fail closed explicitly");
      assert.ok(/命名空间前缀 r 冲突/.test(JSON.stringify(rConflictRes.result)), `Got: ${JSON.stringify(rConflictRes.result)}`);

      // 16b-3. Exact raw UTF-8 byte token boundaries (limit-1=1,048,575, limit=1,048,576, limit+1=1,048,577) with
      //        DETERMINISTIC 64 KiB (Pass 3) & 16 KiB (Pass 4) closing-delimiter splits via STORE (method=0) on shipped
      //        MCP bundle for ALL 4 token classes: open-tag (`/`|`<`), PI (`?`|`>`), text (`lastByte`|`<`), CDATA (`]`|`]>`)
      //        (with trailing literal `]` before `]]>`), PLUS unprefixed & prefixed xsi:type QName rebinding checks!
      const TOKEN_LIMIT = 1024 * 1024;
      const makeExactUtf8Multibyte = (targetBytes, suffix = "") => {
        const sufBytes = Buffer.byteLength(suffix, "utf8");
        const rem = targetBytes - sufBytes;
        assert.ok(rem >= 0);
        const cjk = Math.floor(rem / 3);
        const pad = rem - cjk * 3;
        const s = "中".repeat(cjk) + "a".repeat(pad) + suffix;
        assert.equal(Buffer.byteLength(s, "utf8"), targetBytes);
        return s;
      };
      const padCommentForSplit = (xmlHead, afterCommentBeforeDelimLen, wantMod64k) => {
        const baseLen = Buffer.byteLength(xmlHead, "utf8") + 7 + afterCommentBeforeDelimLen; // 7 = "<!---->"
        const padLen = ((wantMod64k - (baseLen % 65536)) + 65536) % 65536;
        return `${xmlHead}<!--${"p".repeat(padLen)}-->`;
      };
      const buildTokenBoundaryZip = (kind, targetBytes) => {
        const xmlHead = `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`;
        let wsXml;
        let delimOff;
        if (kind === "open-tag") {
          const overhead = Buffer.byteLength(`<x:ext uri=""/>`, "utf8");
          const payload = makeExactUtf8Multibyte(targetBytes - overhead);
          const tok = `<x:ext uri="${payload}"/>`;
          assert.equal(Buffer.byteLength(tok, "utf8"), targetBytes);
          const mid = `<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>OK_${kind}_${targetBytes}</x:t></x:is></x:c></x:row></x:sheetData><x:extLst>`;
          const pre = padCommentForSplit(xmlHead, Buffer.byteLength(mid, "utf8") + targetBytes - 2, 65535);
          wsXml = `${pre}${mid}${tok}</x:extLst></x:worksheet>`;
          delimOff = Buffer.byteLength(pre + mid, "utf8") + targetBytes - 2;
          const wsBuf = Buffer.from(wsXml, "utf8");
          assert.equal(wsBuf[delimOff], 0x2f, "MCP open-tag '/' byte mismatch");
          assert.equal(wsBuf[delimOff + 1], 0x3e, "MCP open-tag '>' byte mismatch");
          assert.equal(delimOff % 65536, 65535, "MCP open-tag '/>' MUST straddle 64 KiB boundary");
          assert.equal(delimOff % 16384, 16383, "MCP open-tag '/>' MUST straddle 16 KiB boundary");
        } else if (kind === "pi") {
          const overhead = Buffer.byteLength(`<?rp ?>`, "utf8");
          const payload = makeExactUtf8Multibyte(targetBytes - overhead);
          const tok = `<?rp ${payload}?>`;
          assert.equal(Buffer.byteLength(tok, "utf8"), targetBytes);
          const pre = padCommentForSplit(xmlHead, targetBytes - 2, 65535);
          wsXml = `${pre}${tok}<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>OK_${kind}_${targetBytes}</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>`;
          delimOff = Buffer.byteLength(pre, "utf8") + targetBytes - 2;
          const wsBuf = Buffer.from(wsXml, "utf8");
          assert.equal(wsBuf[delimOff], 0x3f, "MCP PI '?' byte mismatch");
          assert.equal(wsBuf[delimOff + 1], 0x3e, "MCP PI '>' byte mismatch");
          assert.equal(delimOff % 65536, 65535, "MCP PI '?>' MUST straddle 64 KiB boundary");
          assert.equal(delimOff % 16384, 16383, "MCP PI '?>' MUST straddle 16 KiB boundary");
        } else if (kind === "text") {
          const payload = makeExactUtf8Multibyte(targetBytes);
          const mid = `<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>`;
          const pre = padCommentForSplit(xmlHead, Buffer.byteLength(mid, "utf8") + targetBytes, 0);
          wsXml = `${pre}${mid}${payload}</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>`;
          delimOff = Buffer.byteLength(pre + mid, "utf8") + targetBytes;
          const wsBuf = Buffer.from(wsXml, "utf8");
          assert.equal(wsBuf[delimOff], 0x3c, "MCP text closing '<' byte mismatch");
          assert.equal(delimOff % 65536, 0, "MCP text->'<' transition MUST straddle 64 KiB boundary");
          assert.equal(delimOff % 16384, 0, "MCP text->'<' transition MUST straddle 16 KiB boundary");
        } else if (kind === "cdata") {
          // CDATA payload ends with literal `]` right before closing `]]>` AND closing `]]>` straddles BOTH 64 KiB & 16 KiB!
          const payload = makeExactUtf8Multibyte(targetBytes, "]");
          const mid = `<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t><![CDATA[`;
          const pre = padCommentForSplit(xmlHead, Buffer.byteLength(mid, "utf8") + targetBytes, 65535);
          wsXml = `${pre}${mid}${payload}]]></x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>`;
          delimOff = Buffer.byteLength(pre + mid, "utf8") + targetBytes;
          const wsBuf = Buffer.from(wsXml, "utf8");
          assert.equal(wsBuf[delimOff - 1], 0x5d, "MCP CDATA trailing literal ']' byte mismatch");
          assert.equal(wsBuf[delimOff], 0x5d, "MCP CDATA closing ']' #1 byte mismatch");
          assert.equal(wsBuf[delimOff + 1], 0x5d, "MCP CDATA closing ']' #2 byte mismatch");
          assert.equal(wsBuf[delimOff + 2], 0x3e, "MCP CDATA closing '>' byte mismatch");
          assert.equal(delimOff % 65536, 65535, "MCP CDATA ']]>' MUST straddle 64 KiB boundary");
          assert.equal(delimOff % 16384, 16383, "MCP CDATA ']]>' MUST straddle 16 KiB boundary");
        } else {
          // Comment payload contains an internal single `-` (valid XML 1.0) AND closing `-->` straddles BOTH 64 KiB & 16 KiB!
          const payload = makeExactUtf8Multibyte(targetBytes, "-x");
          const mid = `<!--`;
          const pre = padCommentForSplit(xmlHead, Buffer.byteLength(mid, "utf8") + targetBytes, 65535);
          wsXml = `${pre}${mid}${payload}--><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>OK_${kind}_${targetBytes}</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>`;
          delimOff = Buffer.byteLength(pre + mid, "utf8") + targetBytes;
          const wsBuf = Buffer.from(wsXml, "utf8");
          assert.equal(wsBuf[delimOff - 2], 0x2d, "MCP comment internal '-' byte mismatch");
          assert.equal(wsBuf[delimOff], 0x2d, "MCP comment closing '-' #1 byte mismatch");
          assert.equal(wsBuf[delimOff + 1], 0x2d, "MCP comment closing '-' #2 byte mismatch");
          assert.equal(wsBuf[delimOff + 2], 0x3e, "MCP comment closing '>' byte mismatch");
          assert.equal(delimOff % 65536, 65535, "MCP comment '-->' MUST straddle 64 KiB boundary");
          assert.equal(delimOff % 16384, 16383, "MCP comment '-->' MUST straddle 16 KiB boundary");
        }
        return makeStoredZip([
          {
            name: "[Content_Types].xml",
            data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
            deflate: false,
          },
          {
            name: "_rels/.rels",
            data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            deflate: false,
          },
          {
            name: "xl/workbook.xml",
            data: `<?xml version="1.0" encoding="UTF-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheets><x:sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="TokBound" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>`,
            deflate: false,
          },
          {
            name: "xl/_rels/workbook.xml.rels",
            data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
            deflate: false,
          },
          { name: "xl/worksheets/sheet1.xml", data: wsXml, deflate: false },
        ]);
      };

      let mcpTokCount = 0;
      for (const [kind, errRe] of [
        ["open-tag", /单个标签或属性超过安全大小限制/],
        ["pi", /单个标签或属性超过安全大小限制/],
        ["text", /单个文本或 CDATA 节点超过安全大小限制/],
        ["cdata", /单个文本或 CDATA 节点超过安全大小限制/],
        ["comment", /单个注释节点超过安全大小限制/],
      ]) {
        for (const [label, targetBytes, shouldPass] of [
          ["limit-1", TOKEN_LIMIT - 1, true],
          ["limit", TOKEN_LIMIT, true],
          ["limit+1", TOKEN_LIMIT + 1, false],
        ]) {
          const zBuf = buildTokenBoundaryZip(kind, targetBytes);
          const res = await mcp.rpc("tools/call", {
            name: "app_render_excel_bytes",
            arguments: { filename: `Tok_${kind}_${label}.xlsx`, base64: zBuf.toString("base64"), hasHeader: false },
          });
          if (shouldPass) {
            assert.notEqual(
              res.result.isError,
              true,
              `MCP ${kind} at ${label} (${targetBytes} UTF-8 bytes) MUST succeed, got: ${JSON.stringify(res.result)}`
            );
            const cellText = res.result.structuredContent.rows[0].cells[0].w;
            if (kind === "text" || kind === "cdata") {
              assert.equal(Buffer.byteLength(cellText, "utf8"), targetBytes, `MCP ${kind} ${label} byte length mismatch`);
              if (kind === "cdata") assert.ok(cellText.endsWith("]"), `MCP cdata ${label} trailing ']' lost`);
            } else {
              assert.equal(cellText, `OK_${kind}_${targetBytes}`);
            }
          } else {
            assert.equal(res.result.isError, true, `MCP ${kind} at ${label} (${targetBytes} UTF-8 bytes) MUST reject`);
            const errTxt = res.result.structuredContent?.error || res.result.content?.[0]?.text || "";
            assert.ok(errRe.test(errTxt), `MCP ${kind} ${label} error mismatch: ${errTxt}`);
          }
          mcpTokCount++;
        }
      }
      assert.equal(mcpTokCount, 15);
      console.log(
        "    [MCP-TOKEN-BOUNDARIES] 15/15 exact UTF-8 STORE cases passed with asserted 64 KiB & 16 KiB closing-delimiter splits (open-tag, PI, text, CDATA w/ trailing ']', comment w/ internal '-' at 1048575/1048576/1048577)!"
      );

      // Unprefixed AND prefixed xsi:type QName conflict checks (both MUST fail closed); valid prefixed & unchanged-NS xsi:type MUST succeed!
      const xsiRebindBadBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/worksheets/sheet1.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><x:sheetData/><x:extLst><x:ext xsi:type="UnprefixedType"/></x:extLst></x:worksheet>`,
          deflate: true,
        },
      ]);
      const rXsiBad = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "UnprefixedXsiTypeRebind.xlsx", base64: xsiRebindBadBuf.toString("base64") },
      });
      assert.equal(rXsiBad.result.isError, true, "Unprefixed xsi:type under rebound default NS MUST fail closed");
      const xsiBadErr = rXsiBad.result.structuredContent?.error || rXsiBad.result.content?.[0]?.text || "";
      assert.ok(/QName 属性（xsi:type="UnprefixedType"）/.test(xsiBadErr), `Got: ${xsiBadErr}`);

      const xsiPrefixedBadBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/worksheets/sheet1.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><x:sheetData/><x:extLst><x:ext rel:id="rId1" xsi:type="r:NewlyBoundRType"/></x:extLst></x:worksheet>`,
          deflate: true,
        },
      ]);
      const rXsiPrefBad = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "PrefixedXsiTypeRebind.xlsx", base64: xsiPrefixedBadBuf.toString("base64") },
      });
      assert.equal(rXsiPrefBad.result.isError, true, "Prefixed xsi:type whose prefix binding changes MUST fail closed");
      const xsiPrefBadErr = rXsiPrefBad.result.structuredContent?.error || rXsiPrefBad.result.content?.[0]?.text || "";
      assert.ok(
        /受命名空间前缀变更影响的 QName 属性（xsi:type="r:NewlyBoundRType"）/.test(xsiPrefBadErr),
        `Got: ${xsiPrefBadErr}`
      );

      const xsiSafeBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheets><x:sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="XsiSafe" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>`,
          deflate: true,
        },
        {
          name: "xl/_rels/workbook.xml.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/worksheets/sheet1.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>XsiSafeOK</x:t></x:is></x:c></x:row></x:sheetData><x:extLst><x:ext xsi:type="x:PrefixedType"><custom xmlns="http://example.org/ext" xsi:type="LocalUnchangedNsType"/></x:ext></x:extLst></x:worksheet>`,
          deflate: true,
        },
      ]);
      const rXsiSafe = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "SafeXsiType.xlsx", base64: xsiSafeBuf.toString("base64"), hasHeader: false },
      });
      assert.notEqual(rXsiSafe.result.isError, true, `Prefixed & unchanged-NS xsi:type MUST succeed, got: ${JSON.stringify(rXsiSafe.result)}`);
      assert.equal(rXsiSafe.result.structuredContent.rows[0].cells[0].w, "XsiSafeOK");

      // 16b-3b. FRESH shipped mcp/dist/server.mjs process: reject 64 MiB XML comment bombs (BOTH prefixed & unprefixed)
      //         fast (<1s) via the 1 MiB comment token guard BEFORE saxes accumulates parser.text, with mandatory valid OS
      //         PeakWorkingSet64 samples (no prior workbook runs masking peak)!
      const comment64Mb = "c".repeat(64 * 1024 * 1024);
      const freshMcp = startMcpClient({ RICH_PREVIEW_DATA_DIR: dataDir });
      try {
        await freshMcp.rpc("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "cmt64", version: "1" } });
        const sampleFreshMcpOs = () => {
          const out = spawnSync(
            "powershell",
            [
              "-NoProfile",
              "-Command",
              `$p=Get-Process -Id ${freshMcp.proc.pid}; @{ ws=[math]::Round($p.WorkingSet64/1MB,1); peak=[math]::Round($p.PeakWorkingSet64/1MB,1) } | ConvertTo-Json -Compress`,
            ],
            { encoding: "utf8" }
          );
          assert.equal(out.status, 0, `Fresh MCP OS memory probe failed: ${out.stderr}`);
          const parsed = JSON.parse(String(out.stdout || "").trim());
          assert.ok(Number.isFinite(parsed.ws) && Number.isFinite(parsed.peak), `Invalid OS memory sample: ${out.stdout}`);
          return parsed;
        };
        const mem0 = process.platform === "win32" ? sampleFreshMcpOs() : null;
        for (const [label, wsXml] of [
          [
            "Prefixed64MBCommentBomb.xlsx",
            `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><!--${comment64Mb}--><x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>Unreachable</x:t></x:is></x:c></x:row></x:sheetData></x:worksheet>`,
          ],
          [
            "Unprefixed64MBCommentBomb.xlsx",
            `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><!--${comment64Mb}--><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Unreachable</t></is></c></row></sheetData></worksheet>`,
          ],
        ]) {
          const c64Buf = makeStoredZip([
            {
              name: "[Content_Types].xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
              deflate: true,
            },
            {
              name: "_rels/.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
              deflate: true,
            },
            {
              name: "xl/workbook.xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="C64" sheetId="1" r:id="rId1"/></sheets></workbook>`,
              deflate: true,
            },
            {
              name: "xl/_rels/workbook.xml.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
              deflate: true,
            },
            { name: "xl/worksheets/sheet1.xml", data: wsXml, deflate: true },
          ]);
          const t0 = performance.now();
          const rC64 = await freshMcp.rpc("tools/call", {
            name: "app_render_excel_bytes",
            arguments: { filename: label, base64: c64Buf.toString("base64"), hasHeader: false },
          });
          const elapsedMs = performance.now() - t0;
          assert.equal(rC64.result.isError, true, `${label} MUST be rejected by 1 MiB comment guard`);
          const errText = rC64.result.structuredContent?.error || rC64.result.content?.[0]?.text || "";
          assert.ok(/单个注释节点超过安全大小限制/.test(errText), `${label} error mismatch: ${errText}`);
          assert.ok(elapsedMs < 1000, `${label} rejection too slow: ${elapsedMs.toFixed(1)}ms`);
          const memNow = process.platform === "win32" ? sampleFreshMcpOs() : null;
          if (mem0 && memNow) {
            assert.ok(memNow.peak < 200, `Fresh MCP peak too high on ${label}: ${memNow.peak} MB`);
            assert.ok(memNow.peak - mem0.peak < 48, `Fresh MCP peak delta too high on ${label}: ${mem0.peak} -> ${memNow.peak} MB`);
          }
          console.log(
            `    [MCP-FRESH-64MB-COMMENT-BOMB] ${label}: REJECTED in ${elapsedMs.toFixed(1)}ms (${errText})${memNow ? ` | freshMcpOsPeak=${mem0.peak}->${memNow.peak} MB (ws=${memNow.ws} MB, delta=${(memNow.peak - mem0.peak).toFixed(1)} MB)` : ""}`
          );
        }
      } finally {
        freshMcp.close();
      }

      // 16b-3c. Combined OUTPUT-token byte cap regressions directly on shipped mcp/dist/server.mjs:
      //         Every input token is <= ~512 KiB (passes Pass 3 & input guard!), yet normalization merges adjacent
      //         CDATA/text or expands `&quot;` into a single emitted token -> exact 1,048,576 B passes, 1,048,577 B rejects!
      {
        const halfA = makeExactUtf8Multibyte(524_288);
        const halfBExact = makeExactUtf8Multibyte(524_288);
        const halfBOver = makeExactUtf8Multibyte(524_289);
        const mkCombinedZip = (wsInner) =>
          makeStoredZip([
            {
              name: "[Content_Types].xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
              deflate: true,
            },
            {
              name: "_rels/.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
              deflate: true,
            },
            {
              name: "xl/workbook.xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheets><x:sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="OutTok" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>`,
              deflate: true,
            },
            {
              name: "xl/_rels/workbook.xml.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
              deflate: true,
            },
            {
              name: "xl/worksheets/sheet1.xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${wsInner}</x:worksheet>`,
              deflate: true,
            },
          ]);

        // Adjacent CDATA coalesced to EXACT 1,048,576 UTF-8 bytes -> ACCEPTED
        const rAdjExact = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: {
            filename: "OutAdjCdataExact1MiB.xlsx",
            base64: mkCombinedZip(`<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t><![CDATA[${halfA}]]><![CDATA[${halfBExact}]]></x:t></x:is></x:c></x:row></x:sheetData>`).toString("base64"),
            hasHeader: false,
          },
        });
        assert.notEqual(rAdjExact.result.isError, true, `Adjacent CDATA exact 1 MiB MUST pass: ${JSON.stringify(rAdjExact.result)}`);
        assert.equal(Buffer.byteLength(rAdjExact.result.structuredContent.rows[0].cells[0].w, "utf8"), TOKEN_LIMIT);

        // Adjacent CDATA coalesced to 1,048,577 UTF-8 bytes -> REJECTED by output byte guard BEFORE verifyParser/repack!
        const rAdjOver = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: {
            filename: "OutAdjCdataOver1MiB.xlsx",
            base64: mkCombinedZip(`<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t><![CDATA[${halfA}]]><![CDATA[${halfBOver}]]></x:t></x:is></x:c></x:row></x:sheetData>`).toString("base64"),
            hasHeader: false,
          },
        });
        assert.equal(rAdjOver.result.isError, true, "Adjacent CDATA coalescing to 1 MiB + 1 B MUST reject");
        assert.ok(/单个文本或 CDATA 节点超过安全大小限制/.test(rAdjOver.result.structuredContent?.error || ""));

        // Text + stripped comment + text coalescing to 1,048,577 UTF-8 bytes -> REJECTED!
        const rTxtCmtOver = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: {
            filename: "OutTextCommentMergeOver1MiB.xlsx",
            base64: mkCombinedZip(`<x:sheetData><x:row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>${halfA}<!--cut-->${halfBOver}</x:t></x:is></x:c></x:row></x:sheetData>`).toString("base64"),
            hasHeader: false,
          },
        });
        assert.equal(rTxtCmtOver.result.isError, true, "Text+comment+text coalescing to 1 MiB + 1 B MUST reject");
        assert.ok(/单个文本或 CDATA 节点超过安全大小限制/.test(rTxtCmtOver.result.structuredContent?.error || ""));

        // Single-quoted `"` attribute (<200 KB input) expanding via `&quot;` to >1 MiB emitted open-tag -> REJECTED!
        const rQuoteTagOver = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: {
            filename: "OutQuoteExpandTagOver1MiB.xlsx",
            base64: mkCombinedZip(`<x:sheetData/><x:extLst><x:ext uri='${'"'.repeat(180_000)}'/></x:extLst>`).toString("base64"),
            hasHeader: false,
          },
        });
        assert.equal(rQuoteTagOver.result.isError, true, "Attribute quote expansion >1 MiB emitted tag MUST reject");
        assert.ok(/单个标签或属性超过安全大小限制/.test(rQuoteTagOver.result.structuredContent?.error || ""));

        console.log(
          "    [MCP-COMBINED-OUT-TOKEN] 4/4 output-token guard cases passed (adjacent CDATA 1048576 PASS, adjacent CDATA 1048577 REJECT, text+comment+text 1048577 REJECT, &quot; tag expansion >1 MiB REJECT)!"
        );

        // OPC-specific deferred output-token guard regression:
        // 1st <Relationship> is External with 180K single-quoted `"` (~180 KB input < 1 MiB, expands to ~1.08 MB > 1 MiB on rewrite)
        // while `changed` is still false!
        //   - Case A (no later change): unchanged OPC XML returns verbatim -> PASSES!
        //   - Case B (2nd <Relationship> drops drawing -> markChanged() runs): deferred outTokenErr MUST throw!
        const opcExpQuotes = '"'.repeat(180_000);
        const mkOpcDeferredZip = (includeDroppedRel) =>
          makeStoredZip([
            {
              name: "[Content_Types].xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
              deflate: true,
            },
            {
              name: "_rels/.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
              deflate: true,
            },
            {
              name: "xl/workbook.xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="OpcDef" sheetId="1" r:id="rId1"/></sheets></workbook>`,
              deflate: true,
            },
            {
              name: "xl/_rels/workbook.xml.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
              deflate: true,
            },
            {
              name: "xl/worksheets/sheet1.xml",
              data: `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>OpcDeferredOK</t></is></c></row></sheetData></worksheet>`,
              deflate: true,
            },
            {
              name: "xl/worksheets/_rels/sheet1.xml.rels",
              data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdExp" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target='https://example.org/?q=${opcExpQuotes}' TargetMode="External"/>${includeDroppedRel ? '<Relationship Id="rIdDraw" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>' : ""}</Relationships>`,
              deflate: true,
            },
          ]);
        const rOpcUnchanged = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: { filename: "OpcDeferredUnchanged.xlsx", base64: mkOpcDeferredZip(false).toString("base64"), hasHeader: false },
        });
        assert.notEqual(rOpcUnchanged.result.isError, true, `Unchanged OPC XML MUST pass verbatim: ${JSON.stringify(rOpcUnchanged.result)}`);
        assert.equal(rOpcUnchanged.result.structuredContent.rows[0].cells[0].w, "OpcDeferredOK");

        const rOpcMarkChanged = await mcp.rpc("tools/call", {
          name: "app_render_excel_bytes",
          arguments: { filename: "OpcDeferredMarkChanged.xlsx", base64: mkOpcDeferredZip(true).toString("base64"), hasHeader: false },
        });
        assert.equal(rOpcMarkChanged.result.isError, true, "OPC markChanged() MUST surface deferred output-token limit error!");
        assert.ok(/单个标签或属性超过安全大小限制/.test(rOpcMarkChanged.result.structuredContent?.error || ""));
        console.log(
          "    [MCP-OPC-DEFERRED-OUT-TOKEN] 2/2 OPC deferred output-token cases passed (unchanged verbatim PASS, later markChanged() surfaced deferred >1 MiB tag REJECT)!"
        );

        // Fresh-process 64 MiB internal-subset DTD bomb (128 x 512 KiB <!ENTITY> declarations + split <!DOCTYPE across 64 KiB boundary):
        // MUST be rejected BEFORE saxes buffers the DTD, with tiny fresh-process OS peak!
        const dtdEnt512k = `<!ENTITY e "${"x".repeat(512 * 1024 - 16)}">`;
        const dtd64MbSubset = dtdEnt512k.repeat(128); // ~64 MiB internal DTD subset!
        const dtdXmlHead = `<?xml version="1.0" encoding="UTF-8"?>`;
        const dtdPadLen = ((65535 - ((Buffer.byteLength(dtdXmlHead, "utf8") + 7) % 65536)) + 65536) % 65536;
        const dtdSplitXml = `${dtdXmlHead}<!--${"p".repeat(dtdPadLen)}--><!DOCTYPE worksheet [${dtd64MbSubset}]><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`;
        const dtdOff = Buffer.byteLength(`${dtdXmlHead}<!--${"p".repeat(dtdPadLen)}-->`, "utf8");
        assert.equal(dtdOff % 65536, 65535, "MCP DTD '<!DOCTYPE' MUST straddle 64 KiB boundary ('<' at 65535, '!D' at 0..1)");
        const dtd64Buf = makeStoredZip([
          { name: "[Content_Types].xml", data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`, deflate: true },
          { name: "_rels/.rels", data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`, deflate: true },
          { name: "xl/worksheets/sheet1.xml", data: dtdSplitXml, deflate: true },
        ]);
        const freshDtdMcp = startMcpClient({ RICH_PREVIEW_DATA_DIR: dataDir });
        try {
          await freshDtdMcp.rpc("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "dtd64", version: "1" } });
          const sampleDtdMcpOs = () => {
            const out = spawnSync(
              "powershell",
              [
                "-NoProfile",
                "-Command",
                `$p=Get-Process -Id ${freshDtdMcp.proc.pid}; @{ ws=[math]::Round($p.WorkingSet64/1MB,1); peak=[math]::Round($p.PeakWorkingSet64/1MB,1) } | ConvertTo-Json -Compress`,
              ],
              { encoding: "utf8" }
            );
            assert.equal(out.status, 0);
            const parsed = JSON.parse(String(out.stdout || "").trim());
            assert.ok(Number.isFinite(parsed.ws) && Number.isFinite(parsed.peak));
            return parsed;
          };
          const dMem0 = process.platform === "win32" ? sampleDtdMcpOs() : null;
          const tD0 = performance.now();
          const rDtd64 = await freshDtdMcp.rpc("tools/call", {
            name: "app_render_excel_bytes",
            arguments: { filename: "Split64MBDtdBomb.xlsx", base64: dtd64Buf.toString("base64") },
          });
          const dtD = performance.now() - tD0;
          assert.equal(rDtd64.result.isError, true, "64 MiB internal-subset DTD bomb MUST be rejected early before saxes");
          const dtdErr = rDtd64.result.structuredContent?.error || rDtd64.result.content?.[0]?.text || "";
          assert.ok(/被禁止的 DTD\/ENTITY 声明/.test(dtdErr), `DTD bomb error mismatch: ${dtdErr}`);
          assert.ok(dtD < 1000, `64 MiB DTD bomb rejection too slow: ${dtD.toFixed(1)}ms`);
          const dMem1 = process.platform === "win32" ? sampleDtdMcpOs() : null;
          if (dMem0 && dMem1) {
            assert.ok(dMem1.peak < 200, `Fresh MCP DTD peak too high: ${dMem1.peak} MB`);
            assert.ok(dMem1.peak - dMem0.peak < 48, `Fresh MCP DTD peak delta too high: ${dMem0.peak} -> ${dMem1.peak} MB`);
          }
          console.log(
            `    [MCP-FRESH-64MB-DTD-BOMB] Split64MBDtdBomb.xlsx: REJECTED pre-parser in ${dtD.toFixed(1)}ms (${dtdErr})${dMem1 ? ` | freshMcpOsPeak=${dMem0.peak}->${dMem1.peak} MB (ws=${dMem1.ws} MB, delta=${(dMem1.peak - dMem0.peak).toFixed(1)} MB)` : ""}`
          );
        } finally {
          freshDtdMcp.close();
        }
      }

      // 16b-4. Large STORE (method=0) prefixed worksheet rewrite (8 MiB uncompressed) exercises async STORE backpressure cleanly
      const storeRows = [];
      for (let r = 1; r <= 500; r++) {
        storeRows.push(`<x:row r="${r}"><x:c r="A${r}" t="inlineStr"><x:is><x:t>StoreRow_${r}_${"S".repeat(16_000)}</x:t></x:is></x:c></x:row>`);
      }
      const bigStorePrefixedBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`,
          deflate: false,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: false,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheets><x:sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="BigStore" sheetId="1" r:id="rId1"/></x:sheets></x:workbook>`,
          deflate: false,
        },
        {
          name: "xl/_rels/workbook.xml.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
          deflate: false,
        },
        {
          name: "xl/worksheets/sheet1.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>${storeRows.join("")}</x:sheetData></x:worksheet>`,
          deflate: false,
        },
      ]);
      const rBigStore = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "BigStorePrefixed.xlsx", base64: bigStorePrefixedBuf.toString("base64"), hasHeader: false },
      });
      assert.notEqual(rBigStore.result.isError, true, `Large STORE prefixed workbook MUST render cleanly, got: ${JSON.stringify(rBigStore.result)}`);
      assert.deepEqual(rBigStore.result.structuredContent.sheetNames, ["BigStore"]);
      assert.equal(rBigStore.result.structuredContent.totalRows, 500);
      assert.ok(rBigStore.result.structuredContent.rows[0].cells[0].w.startsWith("StoreRow_1_"));

      // 16c. Prefixed xl/workbook.xml post-normalization 4 MiB per-part cap rejection (10 tags x ~540 KB < 1 MiB each!)
      const prefSheets10 = Array.from({ length: 10 }, (_, i) => `<x:sheet name='S${i}_${quotesSeg}' sheetId="${i + 1}"/>`).join("");
      const prefMetaExpandBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheets>${prefSheets10}</x:sheets></x:workbook>`,
          deflate: true,
        },
      ]);
      const rPrefMetaExpand = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "PrefixedWbOver4MB.xlsx", base64: prefMetaExpandBuf.toString("base64") },
      });
      assert.equal(rPrefMetaExpand.result.isError, true, "Prefixed xl/workbook.xml expanding past 4 MiB MUST be rejected");
      assert.ok(/重写后的表格元数据 XML 超过安全大小限制/.test(JSON.stringify(rPrefMetaExpand.result)), `Got: ${JSON.stringify(rPrefMetaExpand.result)}`);

      // 16d. Prefixed worksheet post-normalization aggregate >250 MiB cap rejection
      // (sheet1=124.5 MiB untouched + sheet2=124.5 MiB prefixed using 140 x 910 KiB text nodes (<1 MiB token cap)
      //  plus 6 x 90K single-quoted `"` attrs (<1 MiB each!) expanding to ~3.24 MiB -> ~252.2 MiB > 250 MiB!)
      const chunk910Kb = " ".repeat(910 * 1024);
      const prefRows124Mb = [];
      for (let r = 1; r <= 140; r++) {
        prefRows124Mb.push(`<x:row r="${r}"><x:c r="A${r}" t="inlineStr"><x:is><x:t>${chunk910Kb}</x:t></x:is></x:c></x:row>`);
      }
      const prefExts6 = Array.from({ length: 6 }, () => `<x:ext uri='${quotesSeg}'/>`).join("");
      const prefWsExpandXml = `<?xml version="1.0" encoding="UTF-8"?><x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>${prefRows124Mb.join("")}</x:sheetData><x:extLst>${prefExts6}</x:extLst></x:worksheet>`;
      const prefAggExpandBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
          deflate: true,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
          deflate: true,
        },
        { name: "xl/worksheets/sheet1.xml", data: ws124_5Xml, deflate: true },
        { name: "xl/worksheets/sheet2.xml", data: prefWsExpandXml, deflate: true },
      ]);
      const rPrefAggExpand = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "PrefixedWsAggOver250MB.xlsx", base64: prefAggExpandBuf.toString("base64") },
      });
      assert.equal(rPrefAggExpand.result.isError, true, "Prefixed worksheet expanding aggregate past 250 MiB MUST be rejected");
      assert.ok(
        /重打包后的表格压缩包总解压体积超过安全上限/.test(JSON.stringify(rPrefAggExpand.result)),
        `Got: ${JSON.stringify(rPrefAggExpand.result)}`
      );
    });

    await test("MCP app_render_ppt_bytes (fast OOXML) fixes background-image single quotes", async () => {
      const res = await mcp.rpc("tools/call", {
        name: "app_render_ppt_bytes",
        arguments: {
          filename: "bg-test.pptx",
          base64: synthPptxBuf.toString("base64"),
          mode: "fast",
        },
      });
      const sc = res.result.structuredContent;
      assert.equal(sc.ok, true);
      assert.equal(sc.kind, "ppt-ooxml");
      assert.equal(sc.slideCount, 1);
      assert.ok(sc.firstSlideHtml.includes("Regression Slide Title"));
      assert.ok(
        sc.firstSlideHtml.includes("background:url('data:image/png;base64,"),
        "Background image must use single quotes inside style=\"...\" attribute"
      );
      assert.ok(
        !sc.firstSlideHtml.includes('url("data:'),
        "Unescaped double quotes must not break style attribute"
      );
    });

    await test("MCP app_get_pdf_chunk rejects invalid offsets cleanly", async () => {
      const res = await mcp.rpc("tools/call", {
        name: "app_get_pdf_chunk",
        arguments: { cacheKey: "nonexistent", offset: -5, length: 100 },
      });
      assert.equal(res.result.isError, true);
    });

    await test("MCP configure_preview & app_session_tabs enforce default max=3, pin protection, LRU eviction & retrieval", async () => {
      // Reset settings to default 3
      const cfg = await mcp.rpc("tools/call", {
        name: "configure_preview",
        arguments: { maxOpenTabs: 3, layoutMode: "tabs" },
      });
      assert.equal(cfg.result.structuredContent.settings.maxOpenTabs, 3);

      // Register 3 tabs -> attach fenced blobs -> all 3 kept
      const reg1 = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://t1", name: "a.html" },
      });
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: "antigravity-file://t1",
          expectedContentGen: reg1.result.structuredContent.contentGen,
          isText: true,
          text: "<h1>A</h1>",
        },
      });
      await new Promise((r) => setTimeout(r, 15));
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://t2", name: "b.csv" },
      });
      await new Promise((r) => setTimeout(r, 15));
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://t3", name: "c.html" },
      });

      // Pin tab 1 so tab 2 becomes LRU victim when tab 4 opens
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "pin", resourceUri: "antigravity-file://t1", pinned: true },
      });
      await new Promise((r) => setTimeout(r, 15));

      const r4 = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://t4", name: "d.csv", text: "x,y\n3,4" },
      });
      const sc4 = r4.result.structuredContent;
      assert.equal(sc4.tabs.length, 3);
      assert.ok(sc4.tabs.some((t) => t.resourceUri === "antigravity-file://t1"), "Pinned tab 1 must survive eviction");
      assert.ok(!sc4.tabs.some((t) => t.resourceUri === "antigravity-file://t2"), "Oldest unpinned tab 2 must be evicted");
      assert.deepEqual(sc4.evicted, ["b.csv"]);

      // Retrieve cached content for pinned tab 1
      const got1 = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: "antigravity-file://t1" },
      });
      assert.equal(got1.result.structuredContent.text, "<h1>A</h1>");

      // Lower maxOpenTabs to 2 -> immediately trims to 2 tabs
      const shrink = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "set_settings", maxOpenTabs: 2 },
      });
      assert.equal(shrink.result.structuredContent.settings.maxOpenTabs, 2);
      assert.equal(shrink.result.structuredContent.tabs.length, 2);

      // Chunked upload (>600KB) via attach_chunk + chunked get via app_get_pdf_chunk
      const regBig = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://big", name: "big.docx" },
      });
      const bigFence = regBig.result.structuredContent.contentGen;
      const c0 = Buffer.alloc(400 * 1024, 0x41);
      const c1 = Buffer.alloc(350 * 1024, 0x42);
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_chunk",
          uploadId: "big_u1",
          resourceUri: "antigravity-file://big",
          expectedContentGen: bigFence,
          isText: false,
          chunkIndex: 0,
          totalChunks: 2,
          base64: c0.toString("base64"),
        },
      });
      const doneUp = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_chunk",
          uploadId: "big_u1",
          resourceUri: "antigravity-file://big",
          isText: false,
          chunkIndex: 1,
          totalChunks: 2,
          base64: c1.toString("base64"),
        },
      });
      assert.equal(doneUp.result.structuredContent.complete, true);

      const gotBig = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: "antigravity-file://big" },
      });
      assert.equal(gotBig.result.structuredContent.chunked, true);
      assert.equal(gotBig.result.structuredContent.totalBytes, 750 * 1024);

      // Generation fence: unfenced writes, late continuation chunks after invalidate, AND close+reopen old tokens MUST all be rejected!
      const regFence = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://fence", name: "fence.html" },
      });
      const oldGen = regFence.result.structuredContent.contentGen;
      assert.equal(typeof oldGen, "string");

      // 1. Missing fence MUST be rejected
      const unfenced = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: "antigravity-file://fence",
          isText: true,
          text: "<h1>UNFENCED</h1>",
        },
      });
      assert.equal(unfenced.result.structuredContent.stale, true);
      assert.equal(unfenced.result.structuredContent.blobKey, null);

      // 2. Start chunked upload, invalidate, send late chunk #1 -> MUST be rejected AND MUST NOT break new fence!
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_chunk",
          uploadId: "old_stream",
          resourceUri: "antigravity-file://fence",
          expectedContentGen: oldGen,
          isText: true,
          chunkIndex: 0,
          totalChunks: 2,
          base64: Buffer.from("OLD0").toString("base64"),
        },
      });
      const invFence = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "invalidate_blob", resourceUri: "antigravity-file://fence" },
      });
      const newGen = invFence.result.structuredContent.contentGen;
      assert.notEqual(newGen, oldGen);

      const lateCont = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_chunk",
          uploadId: "old_stream",
          resourceUri: "antigravity-file://fence",
          isText: true,
          chunkIndex: 1,
          totalChunks: 2,
          base64: Buffer.from("OLD1").toString("base64"),
        },
      });
      assert.equal(lateCont.result.structuredContent.stale, true);

      // Old attach_blob rejected
      const lateWrite = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: "antigravity-file://fence",
          isText: true,
          expectedContentGen: oldGen,
          text: "<h1>STALE OLD</h1>",
        },
      });
      assert.equal(lateWrite.result.structuredContent.stale, true);

      // Fresh save with newGen STILL succeeds cleanly (including 0-byte empty HTML "")!
      const freshWrite = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: "antigravity-file://fence",
          isText: true,
          expectedContentGen: newGen,
          text: "",
        },
      });
      assert.equal(freshWrite.result.structuredContent.stale, false);
      assert.ok(freshWrite.result.structuredContent.blobKey, "0-byte HTML save must produce valid blobKey");
      const gotFence = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: "antigravity-file://fence" },
      });
      assert.equal(gotFence.result.structuredContent.text, "");

      // 3. Close + reopen same URI allocates a brand-new fenceToken -> prior token MUST be rejected!
      const postFreshGen = freshWrite.result.structuredContent.contentGen;
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "close", resourceUri: "antigravity-file://fence" },
      });
      const reopened = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://fence", name: "fence.html" },
      });
      const reopenGen = reopened.result.structuredContent.contentGen;
      assert.notEqual(reopenGen, postFreshGen);
      const staleAfterReopen = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: "antigravity-file://fence",
          isText: true,
          expectedContentGen: postFreshGen,
          text: "<h1>FROM CLOSED TAB</h1>",
        },
      });
      assert.equal(staleAfterReopen.result.structuredContent.stale, true);
      const freshAfterReopen = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: "antigravity-file://fence",
          isText: true,
          expectedContentGen: reopenGen,
          text: "<h1>FRESH</h1>",
        },
      });
      assert.equal(freshAfterReopen.result.structuredContent.stale, false);
      const gotReopen = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: "antigravity-file://fence" },
      });
      assert.equal(gotReopen.result.structuredContent.text, "<h1>FRESH</h1>");

      // 4. Bypass closure: late register(text) AND late app_render_excel_bytes(oldBytes, resourceUri)
      //    MUST NOT overwrite tab.blobPath NOR invalidate the active fenceToken!
      const activeFence = freshAfterReopen.result.structuredContent.contentGen;
      await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: "antigravity-file://fence", name: "fence.html", text: "<h1>OLD REG</h1>" },
      });
      await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: {
          filename: "old.csv",
          resourceUri: "antigravity-file://fence",
          base64: Buffer.from("a,b\n1,2\n").toString("base64"),
        },
      });
      const stillFresh = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: "antigravity-file://fence" },
      });
      assert.equal(stillFresh.result.structuredContent.text, "<h1>FRESH</h1>");
      const nextLegitWrite = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: "antigravity-file://fence",
          expectedContentGen: activeFence,
          isText: true,
          text: "<h1>NEXT LEGIT</h1>",
        },
      });
      assert.equal(nextLegitWrite.result.structuredContent.stale, false);
      const gotLegit = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: "antigravity-file://fence" },
      });
      assert.equal(gotLegit.result.structuredContent.text, "<h1>NEXT LEGIT</h1>");

      // Restore default 3
      await mcp.rpc("tools/call", {
        name: "configure_preview",
        arguments: { maxOpenTabs: 3 },
      });
    });

    await test("MCP app_session_tabs supports 12 MiB chunked write+readback round-trip and enforces 50 MiB chunk upload cap", async () => {
      const MAX_BYTES = 12 * 1024 * 1024;
      const CHUNK_BYTES = 420 * 1024; // Exact client chunk size in viewer.mjs (30 chunks for 12 MiB)
      const exactBuf = Buffer.allocUnsafe(MAX_BYTES);
      // Fill with deterministic non-repeating bytes so any offset/truncation/corruption is caught immediately
      for (let i = 0; i < MAX_BYTES; i++) {
        exactBuf[i] = (i * 31 + (i >> 8) * 17 + (i >> 16) * 13) & 0xff;
      }

      const uriExact = "antigravity-file://exact12mib.xlsx";
      const regExact = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: uriExact, name: "exact12mib.xlsx" },
      });
      const fenceExact = regExact.result.structuredContent.contentGen;
      assert.equal(typeof fenceExact, "string");

      const totalChunks = Math.ceil(exactBuf.length / CHUNK_BYTES);
      assert.equal(totalChunks, 30, "12 MiB / 420 KiB must be exactly 30 chunks (<= 32 server cap)");
      let finalRes = null;
      for (let i = 0; i < totalChunks; i++) {
        const slice = exactBuf.subarray(i * CHUNK_BYTES, Math.min(exactBuf.length, (i + 1) * CHUNK_BYTES));
        const res = await mcp.rpc("tools/call", {
          name: "app_session_tabs",
          arguments: {
            action: "attach_chunk",
            uploadId: "up_exact_12mib",
            resourceUri: uriExact,
            ...(i === 0 ? { expectedContentGen: fenceExact } : {}),
            isText: false,
            chunkIndex: i,
            totalChunks,
            base64: slice.toString("base64"),
          },
        });
        assert.ok(!res.result.isError, `Chunk ${i}/${totalChunks} failed unexpectedly`);
        assert.equal(res.result.structuredContent.stale, false);
        finalRes = res.result.structuredContent;
      }
      assert.equal(finalRes.complete, true, "Final 12 MiB chunk must mark complete=true");
      assert.ok(typeof finalRes.blobKey === "string" && finalRes.blobKey.length > 0, "Final 12 MiB chunk must return blobKey");

      // Read back via app_session_tabs(get) -> chunked stream via app_get_pdf_chunk
      const gotExact = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: uriExact },
      });
      const meta = gotExact.result.structuredContent;
      assert.equal(meta.chunked, true);
      assert.equal(meta.totalBytes, MAX_BYTES);
      assert.ok(typeof meta.cacheKey === "string" && meta.cacheKey.length > 0);

      const readBack = Buffer.alloc(meta.totalBytes);
      let offset = 0;
      const chunkSize = meta.chunkSize || 524288;
      while (offset < meta.totalBytes) {
        const ch = await mcp.rpc("tools/call", {
          name: "app_get_pdf_chunk",
          arguments: {
            cacheKey: meta.cacheKey,
            offset,
            length: Math.min(chunkSize, meta.totalBytes - offset),
          },
        });
        assert.ok(!ch.result.isError, `Readback chunk at offset ${offset} failed`);
        const part = Buffer.from(ch.result.structuredContent.base64, "base64");
        assert.ok(part.length > 0, "Readback chunk must be non-empty");
        part.copy(readBack, offset);
        offset += part.length;
      }
      assert.equal(offset, MAX_BYTES);
      assert.equal(Buffer.compare(readBack, exactBuf), 0, "12 MiB readback bytes must match uploaded bytes bit-for-bit");

      // Verify EXACT 50 MiB (100 x 512 KiB chunks) succeeds via streaming writeChunksToHashBlob,
      // AND 50 MiB + 1 byte is rejected!
      const MAX_CHUNK_CAP = 50 * 1024 * 1024;
      const CHUNK_512K = 512 * 1024; // 100 chunks = exact 50 MiB (52,428,800 bytes)
      const chunk512B64 = Buffer.alloc(CHUNK_512K, 0x5a).toString("base64");
      const uri50 = "antigravity-file://exact50mib.xlsx";
      const reg50 = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: uri50, name: "exact50mib.xlsx" },
      });
      const fence50 = reg50.result.structuredContent.contentGen;
      let res50Final = null;
      for (let i = 0; i < 100; i++) {
        const res = await mcp.rpc("tools/call", {
          name: "app_session_tabs",
          arguments: {
            action: "attach_chunk",
            uploadId: "up_exact_50mib",
            resourceUri: uri50,
            ...(i === 0 ? { expectedContentGen: fence50 } : {}),
            isText: false,
            chunkIndex: i,
            totalChunks: 100,
            base64: chunk512B64,
          },
        });
        assert.ok(!res.result.isError, `Exact 50 MiB chunk ${i}/100 should succeed`);
        res50Final = res.result.structuredContent;
      }
      assert.equal(res50Final.complete, true, "Exact 50 MiB upload must complete cleanly");
      assert.ok(typeof res50Final.blobKey === "string" && res50Final.blobKey.length > 0);
      const got50 = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "get", resourceUri: uri50 },
      });
      assert.equal(got50.result.structuredContent.totalBytes, MAX_CHUNK_CAP);

      // Now verify 50 MiB + 1 byte is rejected!
      const uriOver = "antigravity-file://over50mib.xlsx";
      const regOver = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: uriOver, name: "over50mib.xlsx" },
      });
      const fenceOver = regOver.result.structuredContent.contentGen;
      let rejectedOverCap = false;
      for (let i = 0; i < 101; i++) {
        const res = await mcp.rpc("tools/call", {
          name: "app_session_tabs",
          arguments: {
            action: "attach_chunk",
            uploadId: "up_over_50mib",
            resourceUri: uriOver,
            ...(i === 0 ? { expectedContentGen: fenceOver } : {}),
            isText: false,
            chunkIndex: i,
            totalChunks: 101,
            base64: i < 100 ? chunk512B64 : Buffer.from([0x01]).toString("base64"),
          },
        });
        if (i < 100) {
          assert.ok(!res.result.isError, `Pre-limit chunk ${i} should succeed`);
        } else {
          assert.equal(res.result.isError, true, "50 MiB + 1 byte chunk MUST be rejected");
          assert.ok(res.result.content[0].text.includes("超过上限"));
          rejectedOverCap = true;
        }
      }
      assert.equal(rejectedOverCap, true);
    });

    await test("MCP app_probe_large_file + app_confirm_large_file enforces explicit confirmation, immutable FD snapshots, TOCTOU rejection, ambiguity & scan budget", async () => {
      const wsDir = path.join(tmpBase, "large_ws");
      const outsideDir = path.join(tmpBase, "outside_unregistered");
      fs.mkdirSync(path.join(wsDir, "sub_a"), { recursive: true });
      fs.mkdirSync(path.join(wsDir, "sub_b"), { recursive: true });
      fs.mkdirSync(outsideDir, { recursive: true });

      const header = "gene,zone,score\n";
      const row = "MYH7,Zone10,0.987654321\n";
      const targetBytes = 10.5 * 1024 * 1024;
      const repeats = Math.ceil((targetBytes - header.length) / row.length);
      const csvBuf = Buffer.from(header + row.repeat(repeats), "utf8");
      const exactLen = csvBuf.length;
      assert.ok(exactLen > 10 * 1024 * 1024 && exactLen < 50 * 1024 * 1024);

      const bigInWs = path.join(wsDir, "sub_a", "big_bench.csv");
      fs.writeFileSync(bigInWs, csvBuf);
      const bigOutside = path.join(outsideDir, "outside_only.csv");
      fs.writeFileSync(bigOutside, csvBuf);

      const listed = await mcp.rpc("tools/call", {
        name: "list_previewable_files",
        arguments: { root: wsDir },
      });
      assert.ok(!listed.result.isError);

      // 1. Invalid resourceUri MUST be rejected cleanly
      const pBadUri = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: "file:///C:/evil.csv", name: "big_bench.csv", expectedBytes: exactLen },
      });
      assert.equal(pBadUri.result.structuredContent.found, false);
      assert.equal(pBadUri.result.structuredContent.reason, "invalid_uri");

      // 2. Probe returns ONLY a single-use confirmToken & short displayHint (NO blobKey/streamKey, NO full disk path!)
      const hostUri = "antigravity-file://x/big_bench.csv";
      const pOk = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: exactLen },
      });
      assert.ok(!pOk.result.isError);
      const scP = pOk.result.structuredContent;
      assert.equal(scP.found, true);
      assert.equal(scP.ambiguous, false);
      assert.equal(scP.scanIncomplete, false);
      assert.ok(typeof scP.confirmToken === "string" && scP.confirmToken.startsWith("cfm_"));
      assert.equal(scP.blobKey, undefined, "Probe MUST NOT grant readable blobKey before user confirmation");
      assert.ok(!JSON.stringify(scP).includes(wsDir), "Probe MUST NOT disclose full disk path");

      // 2b. Confirm with wrong resourceUri MUST reject AND consume single-use token!
      const pWrongUri = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: exactLen },
      });
      const cWrongUri = await mcp.rpc("tools/call", {
        name: "app_confirm_large_file",
        arguments: {
          confirmToken: pWrongUri.result.structuredContent.confirmToken,
          resourceUri: "antigravity-file://different/big_bench.csv",
        },
      });
      assert.equal(cWrongUri.result.isError, true, "Confirm MUST reject mismatched resourceUri");
      const cWrongUriReplay = await mcp.rpc("tools/call", {
        name: "app_confirm_large_file",
        arguments: {
          confirmToken: pWrongUri.result.structuredContent.confirmToken,
          resourceUri: hostUri,
        },
      });
      assert.equal(cWrongUriReplay.result.isError, true, "Token MUST remain consumed after resourceUri mismatch");

      // 3. Confirm snapshots from single verified FD into immutable private blobKey & consumes token (single-use!)
      const cOk = await mcp.rpc("tools/call", {
        name: "app_confirm_large_file",
        arguments: { confirmToken: scP.confirmToken, resourceUri: hostUri },
      });
      assert.ok(!cOk.result.isError);
      const scC = cOk.result.structuredContent;
      assert.equal(scC.totalBytes, exactLen);
      assert.ok(scC.blobKey && scC.streamKey);
      // Reusing same confirmToken MUST fail!
      const cReuse = await mcp.rpc("tools/call", {
        name: "app_confirm_large_file",
        arguments: { confirmToken: scP.confirmToken, resourceUri: hostUri },
      });
      assert.equal(cReuse.result.isError, true, "Single-use confirmToken MUST be rejected on replay");

      // 3b. Real Sidecar E2E handoff: app_open_in_sidecar streams snapshot into uploadsDir (NOT mcp_blobs!) & real Sidecar /api/preview returns 200 OK!
      const pushRes = await mcp.rpc("tools/call", {
        name: "app_open_in_sidecar",
        arguments: { filename: "big_bench.csv", blobKey: scC.blobKey },
      });
      assert.ok(!pushRes.result.isError, `app_open_in_sidecar failed: ${pushRes.result.content?.[0]?.text}`);
      const pushedPath = pushRes.result.structuredContent.path;
      const expectedUploadsDir = path.resolve(dataDir, "uploads");
      assert.ok(
        path.resolve(pushedPath).toLowerCase().startsWith(expectedUploadsDir.toLowerCase()),
        `app_open_in_sidecar MUST write to uploadsDir, got ${pushedPath}`
      );
      assert.ok(!pushedPath.includes("mcp_blobs"), "app_open_in_sidecar MUST NEVER expose mcp_blobs path");
      assert.equal(fs.statSync(pushedPath).size, exactLen);

      const liveSidecar = await startSidecarStandalone({ RICH_PREVIEW_DATA_DIR: dataDir });
      try {
        const scHeaders = {
          "Content-Type": "application/json",
          "X-Rich-Preview-Token": liveSidecar.token,
        };
        const stRes = await httpRequest(liveSidecar.port, {
          method: "GET",
          reqPath: "/api/state",
          headers: scHeaders,
        });
        assert.equal(stRes.status, 200);
        assert.equal(path.resolve(stRes.json.activeFile).toLowerCase(), path.resolve(pushedPath).toLowerCase());

        const pvRes = await httpRequest(liveSidecar.port, {
          method: "POST",
          reqPath: "/api/preview",
          headers: scHeaders,
          body: { path: pushedPath, page: 0, pageSize: 5, hasHeader: true },
        });
        assert.equal(pvRes.status, 200, `Sidecar /api/preview failed with ${pvRes.status}: ${pvRes.text}`);
        assert.equal(pvRes.json.ok, true);
        assert.equal(pvRes.json.data.rows[0].cells[0].w, "MYH7");
      } finally {
        liveSidecar.close();
      }

      // 4. Post-confirm TOCTOU test: mutate/replace original file on disk AFTER confirm -> snapshot stays 100% immutable!
      const ch0Before = await mcp.rpc("tools/call", {
        name: "app_get_pdf_chunk",
        arguments: { cacheKey: scC.streamKey, offset: 0, length: 64 },
      });
      assert.ok(Buffer.from(ch0Before.result.structuredContent.base64, "base64").toString("utf8").startsWith("gene,zone,score"));

      const mutatedBuf = Buffer.from("EVIL,ZONE,0.000000000000\n".repeat(Math.ceil(exactLen / 25)).slice(0, exactLen), "utf8");
      fs.writeFileSync(bigInWs, mutatedBuf);

      // Both next chunk read AND spreadsheet render MUST still read the immutable original snapshot (MYH7, NOT EVIL)!
      const ch1After = await mcp.rpc("tools/call", {
        name: "app_get_pdf_chunk",
        arguments: { cacheKey: scC.streamKey, offset: 0, length: 64 },
      });
      assert.ok(Buffer.from(ch1After.result.structuredContent.base64, "base64").toString("utf8").startsWith("gene,zone,score"));
      const rendered = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "big_bench.csv", cacheKey: scC.blobKey, page: 0, pageSize: 5, hasHeader: true },
      });
      assert.ok(!rendered.result.isError);
      assert.equal(rendered.result.structuredContent.rows[0].cells[0].w, "MYH7");

      // 5. Pre-confirm TOCTOU test A (in-place mtime change) & B (identical-size rename-over new NTFS/POSIX inode!)
      fs.writeFileSync(bigInWs, csvBuf);
      const origStat = fs.statSync(bigInWs);
      const p2 = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: exactLen },
      });
      assert.equal(p2.result.structuredContent.found, true);
      await new Promise((r) => setTimeout(r, 25));
      fs.writeFileSync(bigInWs, mutatedBuf);
      const cMutated = await mcp.rpc("tools/call", {
        name: "app_confirm_large_file",
        arguments: { confirmToken: p2.result.structuredContent.confirmToken, resourceUri: hostUri },
      });
      assert.equal(cMutated.result.isError, true, "Confirm MUST reject if file modified between probe and confirm");

      // Test B: identical size AND identical mtime via utimesSync, but brand-new inode via renameSync!
      fs.writeFileSync(bigInWs, csvBuf);
      const origTimes = fs.statSync(bigInWs);
      const pIno = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: exactLen },
      });
      assert.equal(pIno.result.structuredContent.found, true);
      const swapTmp = path.join(wsDir, "sub_a", "_swap_same_size.tmp");
      fs.writeFileSync(swapTmp, mutatedBuf);
      fs.utimesSync(swapTmp, origTimes.atime, origTimes.mtime);
      fs.renameSync(swapTmp, bigInWs);
      const cInoSwap = await mcp.rpc("tools/call", {
        name: "app_confirm_large_file",
        arguments: { confirmToken: pIno.result.structuredContent.confirmToken, resourceUri: hostUri },
      });
      assert.equal(cInoSwap.result.isError, true, "Confirm MUST reject same-size same-mtime file replaced with new (dev, ino)");

      // Test C: same-length IN-PLACE overwrite (same size, same (dev, ino), even if mtime is forged back to original -> ctimeNs change rejects!)
      fs.writeFileSync(bigInWs, csvBuf);
      const origInPlace = fs.statSync(bigInWs);
      const pInPlace = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: exactLen },
      });
      assert.equal(pInPlace.result.structuredContent.found, true);
      await new Promise((r) => setTimeout(r, 15));
      const rwFd = fs.openSync(bigInWs, "r+");
      try {
        fs.writeSync(rwFd, Buffer.from("EVIL"), 0, 4, 0);
      } finally {
        fs.closeSync(rwFd);
      }
      // Forge mtime back to original; exact mtimeNs/ctimeNs check MUST still catch in-place modification!
      fs.utimesSync(bigInWs, origInPlace.atime, origInPlace.mtime);
      const cInPlace = await mcp.rpc("tools/call", {
        name: "app_confirm_large_file",
        arguments: { confirmToken: pInPlace.result.structuredContent.confirmToken, resourceUri: hostUri },
      });
      assert.equal(cInPlace.result.isError, true, "Confirm MUST reject same-length in-place overwrite via exact mtimeNs/ctimeNs");

      // Test D (Deterministic mid-copy mutation tests): inject same-length in-place overwrite AFTER copy loop & BEFORE publish
      // for BOTH snapshotFdToContentAddressedFile() AND saveUploadedFileFromFd() -> assert rejection, temp cleanup, & zero publish!
      const midCopyDir = path.join(tmpBase, "mid_copy_test");
      const midBlobsDir = path.join(midCopyDir, "blobs");
      fs.mkdirSync(midBlobsDir, { recursive: true });
      const midSrc = path.join(midCopyDir, "mid_src.csv");
      fs.writeFileSync(midSrc, "AAAA,1111\nBBBB,2222\n", "utf8");
      const midSize = fs.statSync(midSrc).size;
      const midFd1 = fs.openSync(midSrc, fs.constants.O_RDONLY);
      try {
        const initFst1 = fs.fstatSync(midFd1, { bigint: true });
        assert.throws(
          () =>
            snapshotFdToContentAddressedFile(
              midFd1,
              "mid_src.csv",
              midSize,
              {
                size: initFst1.size,
                dev: initFst1.dev,
                ino: initFst1.ino,
                mtimeNs: initFst1.mtimeNs,
                ctimeNs: initFst1.ctimeNs,
              },
              {
                blobsDir: midBlobsDir,
                onBeforePostVerify: () => {
                  // Same-length in-place overwrite AFTER full copy loop & BEFORE post-copy fstatSync!
                  const wfd = fs.openSync(midSrc, "r+");
                  try {
                    fs.writeSync(wfd, Buffer.from("ZZZZ"), 0, 4, 0);
                    // Force timestamp bump deterministically even on coarse timer ticks
                    const bump = new Date(Date.now() + 2000);
                    fs.futimesSync(wfd, bump, bump);
                  } finally {
                    fs.closeSync(wfd);
                  }
                },
              }
            ),
          /原地修改/,
          "snapshotFdToContentAddressedFile MUST reject same-length in-place overwrite detected by post-copy fstatSync"
        );
      } finally {
        fs.closeSync(midFd1);
      }
      assert.deepEqual(
        fs.readdirSync(midBlobsDir),
        [],
        "Failed mid-copy snapshot MUST clean up .snap_* temp file and MUST NOT publish final blob"
      );

      // Test D2 (ctimeNs-ONLY mid-copy detection): overwrite same length AND restore exact original mtimeNs so ONLY ctimeNs differs!
      const exactSec = new Date(Math.floor(Date.now() / 1000) * 1000);
      fs.utimesSync(midSrc, exactSec, exactSec);
      await new Promise((r) => setTimeout(r, 25));
      const midFdCtime = fs.openSync(midSrc, fs.constants.O_RDONLY);
      let ctimeOnlyVerified = false;
      try {
        const initFstC = fs.fstatSync(midFdCtime, { bigint: true });
        assert.throws(
          () =>
            snapshotFdToContentAddressedFile(
              midFdCtime,
              "mid_src.csv",
              midSize,
              {
                size: initFstC.size,
                dev: initFstC.dev,
                ino: initFstC.ino,
                mtimeNs: initFstC.mtimeNs,
                ctimeNs: initFstC.ctimeNs,
              },
              {
                blobsDir: midBlobsDir,
                onBeforePostVerify: () => {
                  const wfd = fs.openSync(midSrc, "r+");
                  try {
                    fs.writeSync(wfd, Buffer.from("QQQQ"), 0, 4, 0);
                    // Restore exact original mtime so mtimeNs is unchanged and ONLY ctimeNs changes!
                    fs.futimesSync(wfd, exactSec, exactSec);
                    const checkFst = fs.fstatSync(wfd, { bigint: true });
                    assert.equal(checkFst.mtimeNs, initFstC.mtimeNs, "mtimeNs must remain strictly identical in ctime-only test");
                    assert.notEqual(checkFst.ctimeNs, initFstC.ctimeNs, "ctimeNs must differ after in-place write + utimes");
                    ctimeOnlyVerified = true;
                  } finally {
                    fs.closeSync(wfd);
                  }
                },
              }
            ),
          /原地修改/,
          "snapshotFdToContentAddressedFile MUST reject mid-copy modification when ONLY ctimeNs changed (mtimeNs forged back)"
        );
      } finally {
        fs.closeSync(midFdCtime);
      }
      assert.equal(ctimeOnlyVerified, true);
      assert.deepEqual(fs.readdirSync(midBlobsDir), [], "Failed ctime-only snapshot MUST leave zero temp or published files");

      // Test D3 (Corrupt partial blob recovery + .tmp_snap_ prune protection):
      // Plant a corrupt/truncated file at the exact content-addressed finalPath -> snapshotFdToContentAddressedFile MUST NOT
      // blindly trust existsSync(finalPath); it must replace the corrupt target atomically with verified full bytes!
      const validBytes = fs.readFileSync(midSrc);
      const validHash = crypto.createHash("sha256").update(validBytes).digest("hex").slice(0, 24);
      const corruptFinalPath = path.join(midBlobsDir, `${validHash}.csv`);
      fs.writeFileSync(corruptFinalPath, "CORRUPT_PARTIAL", "utf8");
      const midFdRecover = fs.openSync(midSrc, fs.constants.O_RDONLY);
      try {
        const initFstR = fs.fstatSync(midFdRecover, { bigint: true });
        const recovered = snapshotFdToContentAddressedFile(
          midFdRecover,
          "mid_src.csv",
          validBytes.length,
          {
            size: initFstR.size,
            dev: initFstR.dev,
            ino: initFstR.ino,
            mtimeNs: initFstR.mtimeNs,
            ctimeNs: initFstR.ctimeNs,
          },
          { blobsDir: midBlobsDir }
        );
        assert.equal(recovered.filePath, corruptFinalPath);
        assert.equal(
          Buffer.compare(fs.readFileSync(recovered.filePath), validBytes),
          0,
          "Corrupt pre-existing target blob MUST be replaced with verified snapshot bytes"
        );
      } finally {
        fs.closeSync(midFdRecover);
      }
      // Verify publishTempContentAddressedFile fails closed WITHOUT deleting existing target when atomic renameSync fails!
      const blockedHash = "deadbeefcafebabe00112233";
      const blockedTarget = path.join(midBlobsDir, `${blockedHash}.csv`);
      fs.mkdirSync(blockedTarget, { recursive: true }); // directory at finalPath causes renameSync(file -> dir) to fail!
      const blockedTmp = path.join(midBlobsDir, `.tmp_blocked_${Date.now()}`);
      fs.writeFileSync(blockedTmp, "TEMP_BYTES", "utf8");
      try {
        assert.throws(
          () => publishTempContentAddressedFile(blockedTmp, midBlobsDir, blockedHash, ".csv", 10),
          "publishTempContentAddressedFile MUST throw when atomic renameSync fails"
        );
        assert.equal(fs.existsSync(blockedTmp), false, "Failed publish MUST clean up tmpPath");
        assert.equal(fs.existsSync(blockedTarget), true, "Failed publish MUST NOT non-atomically unlink existing target");
      } finally {
        fs.rmSync(blockedTarget, { recursive: true, force: true });
      }

      // Verify post-rename-failure verified-winner reuse (full 256-bit SHA-256 check!):
      // Simulate a concurrent winner atomically creating valid finalPath right as our renameSync fails with EEXIST!
      const winnerBytes = Buffer.from("CONCURRENT_WINNER_EXACT_BYTES_256BIT_VERIFIED\n", "utf8");
      const winnerFullHash = crypto.createHash("sha256").update(winnerBytes).digest("hex");
      const winnerShortHash = winnerFullHash.slice(0, 24);
      const winnerFinalPath = path.join(midBlobsDir, `${winnerShortHash}.csv`);
      const winnerTmpPath = path.join(midBlobsDir, `.tmp_loser_${Date.now()}`);
      fs.writeFileSync(winnerTmpPath, winnerBytes);
      let renameAttempted = false;
      const reusedPath = publishTempContentAddressedFile(
        winnerTmpPath,
        midBlobsDir,
        winnerShortHash,
        ".csv",
        winnerBytes.length,
        winnerFullHash,
        {
          renameFn: (_src, dst) => {
            renameAttempted = true;
            // Concurrent winner commits valid bytes at dst, causing our rename to fail with EEXIST/EPERM
            fs.writeFileSync(dst, winnerBytes);
            const e = new Error("EEXIST: simulated concurrent rename collision");
            e.code = "EEXIST";
            throw e;
          },
        }
      );
      assert.equal(renameAttempted, true, "Simulated rename collision must invoke renameFn");
      assert.equal(reusedPath, winnerFinalPath, "Failed rename with valid concurrent winner MUST reuse verified winner path");
      assert.equal(fs.existsSync(winnerTmpPath), false, "Winner reuse MUST clean up loser tmpPath");
      assert.equal(Buffer.compare(fs.readFileSync(winnerFinalPath), winnerBytes), 0);

      // Negative full-256-bit SHA-256 test: SAME 24-hex (96-bit) prefix + DIFFERENT 40-hex suffix MUST be rejected!
      const forgedSuffixHash =
        winnerShortHash + (winnerFullHash.slice(24).startsWith("0") ? "f" : "0") + winnerFullHash.slice(25);
      assert.equal(forgedSuffixHash.length, 64);
      assert.equal(forgedSuffixHash.slice(0, 24), winnerShortHash);
      assert.notEqual(forgedSuffixHash, winnerFullHash);
      const mismatchTmp = path.join(midBlobsDir, `.tmp_mismatch_${process.pid}_${Date.now()}`);
      fs.writeFileSync(mismatchTmp, winnerBytes);
      assert.throws(
        () =>
          publishTempContentAddressedFile(
            mismatchTmp,
            midBlobsDir,
            winnerShortHash,
            ".csv",
            winnerBytes.length,
            forgedSuffixHash,
            {
              renameFn: () => {
                const e = new Error("EEXIST: simulated rename collision against same-prefix different-256bit target");
                e.code = "EEXIST";
                throw e;
              },
            }
          ),
        /EEXIST/,
        "publishTempContentAddressedFile MUST reject destination with matching 96-bit prefix but different 256-bit suffix"
      );
      assert.equal(fs.existsSync(mismatchTmp), false, "Rejected mismatch MUST clean up tmpPath");

      // Verify pruneMcpBlobs() actively evicts normal blobs above MAX_BLOBS (40):
      // 1. Fresh .tmp_snap_<livePid>_* -> PRESERVED
      // 2. Aged (>2h) .tmp_snap_<livePid>_* held by LIVE writer -> PRESERVED (age alone is NOT abandonment!)
      // 3. Aged (>2h) .tmp_snap_99999999_* owned by DEAD PID -> REAPED!
      const realBlobsDir = path.join(getDataPaths().cacheDir, "mcp_blobs");
      fs.mkdirSync(realBlobsDir, { recursive: true });
      const ancientTime = new Date(Date.now() - 2 * 3600 * 1000);
      const inFlightSnapTmp = path.join(realBlobsDir, `.tmp_snap_${process.pid}_${Date.now()}_fresh`);
      fs.writeFileSync(inFlightSnapTmp, "IN_PROGRESS", "utf8");
      const agedLiveWriterTmp = path.join(realBlobsDir, `.tmp_snap_${process.pid}_${Date.now()}_aged_live`);
      fs.writeFileSync(agedLiveWriterTmp, "PAUSED_LIVE_WRITER", "utf8");
      fs.utimesSync(agedLiveWriterTmp, ancientTime, ancientTime);
      const deadOrphanTmp = path.join(realBlobsDir, `.tmp_snap_99999999_${Date.now()}_dead_orphan`);
      fs.writeFileSync(deadOrphanTmp, "CRASH_LEFTOVER", "utf8");
      fs.utimesSync(deadOrphanTmp, ancientTime, ancientTime);
      const oldControlFiles = [];
      const oldTime = new Date(Date.now() - 86400 * 1000);
      for (let i = 0; i < 45; i++) {
        const cf = path.join(realBlobsDir, `zz_prune_ctrl_${String(i).padStart(2, "0")}.bin`);
        fs.writeFileSync(cf, "x", "utf8");
        fs.utimesSync(cf, oldTime, oldTime);
        oldControlFiles.push(cf);
      }
      try {
        pruneMcpBlobs();
        const evictedCount = oldControlFiles.filter((f) => !fs.existsSync(f)).length;
        assert.ok(evictedCount >= 5, `Expected pruneMcpBlobs to evict >=5 control files over MAX_BLOBS=40, got ${evictedCount}`);
        assert.equal(fs.existsSync(inFlightSnapTmp), true, "pruneMcpBlobs MUST preserve fresh live .tmp_snap_* while actively evicting");
        assert.equal(fs.existsSync(agedLiveWriterTmp), true, "pruneMcpBlobs MUST preserve aged (>2h) temp file owned by LIVE PID");
        assert.equal(fs.existsSync(deadOrphanTmp), false, "pruneMcpBlobs MUST reap aged (>1h) orphan temp file whose owner PID is dead");
      } finally {
        try { if (fs.existsSync(inFlightSnapTmp)) fs.unlinkSync(inFlightSnapTmp); } catch {}
        try { if (fs.existsSync(agedLiveWriterTmp)) fs.unlinkSync(agedLiveWriterTmp); } catch {}
        try { if (fs.existsSync(deadOrphanTmp)) fs.unlinkSync(deadOrphanTmp); } catch {}
        for (const cf of oldControlFiles) {
          try { if (fs.existsSync(cf)) fs.unlinkSync(cf); } catch {}
        }
      }

      // Same deterministic mid-copy test for saveUploadedFileFromFd (Sidecar upload handoff path)
      const { uploadsDir: testUploadsDir } = getDataPaths();
      const midUploadName = `midcopy_guard_${Date.now()}.csv`;
      const midFd2 = fs.openSync(midSrc, fs.constants.O_RDONLY);
      try {
        const initFst2 = fs.fstatSync(midFd2, { bigint: true });
        assert.throws(
          () =>
            saveUploadedFileFromFd(midUploadName, midFd2, midSize, 50 * 1024 * 1024, (copiedFd) => {
              const wfd = fs.openSync(midSrc, "r+");
              try {
                fs.writeSync(wfd, Buffer.from("YYYY"), 0, 4, 0);
                const bump = new Date(Date.now() + 4000);
                fs.futimesSync(wfd, bump, bump);
              } finally {
                fs.closeSync(wfd);
              }
              const postFst = fs.fstatSync(copiedFd, { bigint: true });
              if (
                !postFst.isFile() ||
                postFst.size !== initFst2.size ||
                postFst.dev !== initFst2.dev ||
                postFst.ino !== initFst2.ino ||
                postFst.mtimeNs !== initFst2.mtimeNs ||
                postFst.ctimeNs !== initFst2.ctimeNs
              ) {
                throw new Error("内容快照在复制到侧边栏期间被原地修改，请重新加载后再试。");
              }
            }),
          /原地修改/,
          "saveUploadedFileFromFd MUST reject mid-copy modification via verifyAfterCopy before rename"
        );
      } finally {
        fs.closeSync(midFd2);
      }
      const leftoverUploads = fs
        .readdirSync(testUploadsDir)
        .filter((f) => f.startsWith(".tmp_") || f.includes(midUploadName));
      assert.deepEqual(
        leftoverUploads,
        [],
        "Failed mid-copy Sidecar upload MUST clean up .tmp_* and MUST NOT publish target upload file"
      );

      // Restore original csvBuf for remaining checks
      fs.writeFileSync(bigInWs, csvBuf);

      // 6. Off-by-1 size, <=10 MiB, sensitive, outside-root, and duplicate ambiguity checks
      const rWrongSize = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: exactLen + 1 },
      });
      assert.equal(rWrongSize.result.structuredContent.found, false);

      const rSmall = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: 10 * 1024 * 1024 },
      });
      assert.equal(rSmall.result.structuredContent.reason, "out_of_range");

      const rEnv = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: "antigravity-file://x/.env", name: ".env", expectedBytes: exactLen },
      });
      assert.equal(rEnv.result.structuredContent.found, false);

      const rOut = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: "antigravity-file://x/outside_only.csv", name: "outside_only.csv", expectedBytes: exactLen },
      });
      assert.equal(rOut.result.structuredContent.found, false);

      fs.writeFileSync(path.join(wsDir, "sub_b", "big_bench.csv"), csvBuf);
      const rAmb = await mcp.rpc("tools/call", {
        name: "app_probe_large_file",
        arguments: { resourceUri: hostUri, name: "big_bench.csv", expectedBytes: exactLen },
      });
      assert.equal(rAmb.result.structuredContent.found, false);
      assert.equal(rAmb.result.structuredContent.ambiguous, true);
      assert.equal(rAmb.result.structuredContent.matchCount, 2);

      // 7. Scan budget / opendir truncation AND depth > MAX_DEPTH -> single match with unscanned dirs MUST return scan_incomplete!
      const budgetWs = path.join(tmpBase, "budget_ws");
      const budgetData = path.join(tmpBase, "budget_data");
      fs.mkdirSync(budgetWs, { recursive: true });
      fs.mkdirSync(budgetData, { recursive: true });
      fs.writeFileSync(path.join(budgetWs, "00_match.csv"), csvBuf);
      for (let i = 1; i <= 25; i++) {
        fs.writeFileSync(path.join(budgetWs, `filler_${String(i).padStart(2, "0")}.txt`), "x");
      }
      const budgetMcp = startMcpClient({
        RICH_PREVIEW_DATA_DIR: budgetData,
        RICH_PREVIEW_MAX_SCAN_ENTRIES: "5",
      });
      try {
        await budgetMcp.rpc("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "t", version: "1" } });
        await budgetMcp.rpc("tools/call", { name: "list_previewable_files", arguments: { root: budgetWs } });
        const rBudget = await budgetMcp.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: "antigravity-file://x/00_match.csv", name: "00_match.csv", expectedBytes: exactLen },
        });
        assert.equal(rBudget.result.structuredContent.found, false, "Truncated scan MUST NOT declare unique match");
        assert.equal(rBudget.result.structuredContent.scanIncomplete, true);
        assert.equal(rBudget.result.structuredContent.reason, "scan_incomplete");
      } finally {
        budgetMcp.close();
      }

      // 8. Depth limit > MAX_DEPTH (7 nested subdirs) alongside 1 match MUST also return scan_incomplete!
      const deepWs = path.join(tmpBase, "deep_ws");
      const deepData = path.join(tmpBase, "deep_data");
      fs.mkdirSync(path.join(deepWs, "d1", "d2", "d3", "d4", "d5", "d6", "d7"), { recursive: true });
      fs.mkdirSync(deepData, { recursive: true });
      fs.writeFileSync(path.join(deepWs, "deep_match.csv"), csvBuf);
      const deepMcp = startMcpClient({ RICH_PREVIEW_DATA_DIR: deepData });
      try {
        await deepMcp.rpc("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "t", version: "1" } });
        await deepMcp.rpc("tools/call", { name: "list_previewable_files", arguments: { root: deepWs } });
        const rDeep = await deepMcp.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: "antigravity-file://x/deep_match.csv", name: "deep_match.csv", expectedBytes: exactLen },
        });
        assert.equal(rDeep.result.structuredContent.found, false, "Scan skipping depth > MAX_DEPTH MUST NOT declare unique match");
        assert.equal(rDeep.result.structuredContent.scanIncomplete, true);
        assert.equal(rDeep.result.structuredContent.reason, "scan_incomplete");
      } finally {
        deepMcp.close();
      }

      // 9. Unreadable sibling directory (opendir fails) alongside 1 match MUST return scan_incomplete!
      const aclWs = path.join(tmpBase, "acl_ws");
      const aclLocked = path.join(aclWs, "locked_dir");
      const aclData = path.join(tmpBase, "acl_data");
      fs.mkdirSync(aclLocked, { recursive: true });
      fs.mkdirSync(aclData, { recursive: true });
      fs.writeFileSync(path.join(aclWs, "acl_match.csv"), csvBuf);
      let lockedOk = false;
      try {
        if (process.platform === "win32") {
          const user = process.env.USERNAME || os.userInfo().username;
          const ic = spawnSync("icacls", [aclLocked, "/deny", `${user}:(OI)(CI)(RX)`], { stdio: "ignore" });
          assert.equal(ic.status, 0, "icacls /deny should succeed in test environment");
        } else {
          fs.chmodSync(aclLocked, 0o000);
        }
        try {
          const h = await fs.promises.opendir(aclLocked);
          await h.close();
        } catch {
          lockedOk = true;
        }
        if (!lockedOk && typeof process.getuid === "function" && process.getuid() === 0) {
          console.log("    [SKIP-ROOT] Skipping POSIX chmod-000 opendir check under uid=0");
        } else {
          assert.equal(lockedOk, true, "Test environment must deny opendir on locked sibling directory");
          const aclMcp = startMcpClient({ RICH_PREVIEW_DATA_DIR: aclData });
          try {
            await aclMcp.rpc("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "t", version: "1" } });
            await aclMcp.rpc("tools/call", { name: "list_previewable_files", arguments: { root: aclWs } });
            const rAcl = await aclMcp.rpc("tools/call", {
              name: "app_probe_large_file",
              arguments: { resourceUri: "antigravity-file://x/acl_match.csv", name: "acl_match.csv", expectedBytes: exactLen },
            });
            assert.equal(rAcl.result.structuredContent.found, false, "Scan hitting unreadable dir MUST NOT declare unique match");
            assert.equal(rAcl.result.structuredContent.scanIncomplete, true);
            assert.equal(rAcl.result.structuredContent.reason, "scan_incomplete");
          } finally {
            aclMcp.close();
          }
        }
      } finally {
        if (process.platform === "win32") {
          const user = process.env.USERNAME || os.userInfo().username;
          const rest = spawnSync("icacls", [aclLocked, "/remove:d", user], { stdio: "ignore" });
          assert.equal(rest.status, 0, "icacls /remove:d restore must succeed");
        } else {
          fs.chmodSync(aclLocked, 0o755);
        }
      }

      // 10. Non-directory workspaceRoot (unconditional, runs even under POSIX root!) +
      //     Unreadable same-name candidate & non-traversable parent dir on historical ENOENT -> fail closed as scan_incomplete!
      const candWs = path.join(tmpBase, "cand_ws");
      const candLockedDir = path.join(tmpBase, "cand_locked_hist");
      const candData = path.join(tmpBase, "cand_data");
      const nonDirRootFile = path.join(tmpBase, "not_a_dir.txt");
      fs.mkdirSync(candWs, { recursive: true });
      fs.mkdirSync(candLockedDir, { recursive: true });
      fs.mkdirSync(candData, { recursive: true });
      fs.writeFileSync(nonDirRootFile, "file-not-dir", "utf8");
      const wsSameFile = path.join(candWs, "same_name.csv");
      const lockedSameFile = path.join(candLockedDir, "same_name.csv");
      const lockedUnrelatedFile = path.join(candLockedDir, "unrelated_other.csv");
      fs.writeFileSync(wsSameFile, csvBuf);
      fs.writeFileSync(lockedSameFile, csvBuf);
      fs.writeFileSync(lockedUnrelatedFile, csvBuf);

      const stateFile = path.join(candData, "state.json");
      const candMcp = startMcpClient({ RICH_PREVIEW_DATA_DIR: candData });
      try {
        await candMcp.rpc("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "t", version: "1" } });

        // 10a. Registered workspaceRoot that is NOT a directory -> ALWAYS runs (outside ACL guard!) & MUST fail closed as scan_incomplete!
        fs.writeFileSync(
          stateFile,
          JSON.stringify({
            seq: 1,
            workspaceRoots: [candWs, nonDirRootFile],
            recentFiles: [],
          }),
          "utf8"
        );
        const rNonDirRoot = await candMcp.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: "antigravity-file://x/same_name.csv", name: "same_name.csv", expectedBytes: exactLen },
        });
        assert.equal(rNonDirRoot.result.structuredContent.found, false, "Non-directory workspaceRoot MUST prevent unique match");
        assert.equal(rNonDirRoot.result.structuredContent.scanIncomplete, true);
        assert.equal(rNonDirRoot.result.structuredContent.reason, "scan_incomplete");

        // 10b. ACL-enforced checks: unreadable same-name candidate + non-traversable parent dir on historical ENOENT
        let candStatDenied = false;
        try {
          if (process.platform === "win32") {
            const user = process.env.USERNAME || os.userInfo().username;
            const ic = spawnSync("icacls", [candLockedDir, "/deny", `${user}:(OI)(CI)(F)`], { stdio: "ignore" });
            assert.equal(ic.status, 0, "icacls /deny on candLockedDir should succeed");
          } else {
            fs.chmodSync(candLockedDir, 0o000);
          }
          try {
            await fs.promises.lstat(lockedSameFile, { bigint: true });
          } catch {
            candStatDenied = true;
          }
          if (!candStatDenied && typeof process.getuid === "function" && process.getuid() === 0) {
            console.log("    [SKIP-ROOT] Skipping POSIX chmod-000 candidate lstat check under uid=0");
          } else {
            assert.equal(candStatDenied, true, "Test environment should deny lstat inside locked history directory");

            // Same-name unreadable candidate in recentFiles -> MUST set scanIncomplete=true & refuse confirmToken!
            fs.writeFileSync(
              stateFile,
              JSON.stringify({
                seq: 2,
                workspaceRoots: [candWs],
                recentFiles: [{ path: lockedSameFile, name: "same_name.csv", ext: ".csv", openedAt: new Date().toISOString() }],
              }),
              "utf8"
            );
            const rCandDenied = await candMcp.rpc("tools/call", {
              name: "app_probe_large_file",
              arguments: { resourceUri: "antigravity-file://x/same_name.csv", name: "same_name.csv", expectedBytes: exactLen },
            });
            assert.equal(rCandDenied.result.structuredContent.found, false, "Unreadable same-name candidate MUST prevent unique match");
            assert.equal(rCandDenied.result.structuredContent.scanIncomplete, true);
            assert.equal(rCandDenied.result.structuredContent.reason, "scan_incomplete");
            assert.equal(rCandDenied.result.structuredContent.confirmToken, undefined);

            // Non-matching filename in locked dir + stale deleted ENOENT same-name history -> cleanly ignored, unique match succeeds!
            fs.writeFileSync(
              stateFile,
              JSON.stringify({
                seq: 3,
                workspaceRoots: [candWs],
                recentFiles: [
                  { path: lockedUnrelatedFile, name: "unrelated_other.csv", ext: ".csv", openedAt: new Date().toISOString() },
                  { path: path.join(tmpBase, "deleted_long_ago", "same_name.csv"), name: "same_name.csv", ext: ".csv", openedAt: new Date().toISOString() },
                ],
              }),
              "utf8"
            );
            const rCandOk = await candMcp.rpc("tools/call", {
              name: "app_probe_large_file",
              arguments: { resourceUri: "antigravity-file://x/same_name.csv", name: "same_name.csv", expectedBytes: exactLen },
            });
            assert.equal(rCandOk.result.structuredContent.found, true, "Non-matching locked file and ENOENT history should not block unique match");
            assert.equal(rCandOk.result.structuredContent.scanIncomplete, false);
            assert.ok(rCandOk.result.structuredContent.confirmToken?.startsWith("cfm_"));
          }
        } finally {
          if (process.platform === "win32") {
            const user = process.env.USERNAME || os.userInfo().username;
            const rest = spawnSync("icacls", [candLockedDir, "/remove:d", user], { stdio: "ignore" });
            assert.equal(rest.status, 0, "icacls /remove:d restore on candLockedDir must succeed");
          } else {
            fs.chmodSync(candLockedDir, 0o755);
          }
        }

        // 10c. Parent dir metadata readable (lstat succeeds) but directory listing/traversal denied (opendir fails) on missing same-name history entry -> MUST fail closed as scan_incomplete!
        const nonListDir = path.join(tmpBase, "parent_no_list");
        fs.mkdirSync(nonListDir, { recursive: true });
        try {
          if (process.platform === "win32") {
            const user = process.env.USERNAME || os.userInfo().username;
            const ic = spawnSync("icacls", [nonListDir, "/deny", `${user}:(RD)`], { stdio: "ignore" });
            assert.equal(ic.status, 0, "icacls /deny (RD) on nonListDir should succeed");
          } else {
            fs.chmodSync(nonListDir, 0o111); // execute-only: lstat works, opendir fails!
          }
          let opendirDenied = false;
          try {
            const h = await fs.promises.opendir(nonListDir);
            await h.close();
          } catch {
            opendirDenied = true;
          }
          if (!opendirDenied && typeof process.getuid === "function" && process.getuid() === 0) {
            console.log("    [SKIP-ROOT] Skipping POSIX chmod-111 non-listable parent check under uid=0");
          } else {
            assert.equal(opendirDenied, true, "nonListDir must deny opendir while allowing parent lstat");
            fs.writeFileSync(
              stateFile,
              JSON.stringify({
                seq: 4,
                workspaceRoots: [candWs],
                recentFiles: [{ path: path.join(nonListDir, "same_name.csv"), name: "same_name.csv", ext: ".csv", openedAt: new Date().toISOString() }],
              }),
              "utf8"
            );
            const rParentNoList = await candMcp.rpc("tools/call", {
              name: "app_probe_large_file",
              arguments: { resourceUri: "antigravity-file://x/same_name.csv", name: "same_name.csv", expectedBytes: exactLen },
            });
            assert.equal(rParentNoList.result.structuredContent.found, false, "Non-listable parent dir on historical ENOENT MUST prevent unique match");
            assert.equal(rParentNoList.result.structuredContent.scanIncomplete, true);
            assert.equal(rParentNoList.result.structuredContent.reason, "scan_incomplete");
          }
        } finally {
          if (process.platform === "win32") {
            const user = process.env.USERNAME || os.userInfo().username;
            const rest = spawnSync("icacls", [nonListDir, "/remove:d", user], { stdio: "ignore" });
            assert.equal(rest.status, 0, "icacls /remove:d restore on nonListDir must succeed");
          } else {
            fs.chmodSync(nonListDir, 0o755);
          }
        }
      } finally {
        candMcp.close();
      }
    });

    await test("MCP app_session_tabs save_view_state/get_view_state & open_rich_file_viewer persist and restore reading position across reloads", async () => {
      const uri1 = "antigravity-file://vs-uuid-1/report.html";
      const uri2 = "antigravity-file://vs-uuid-2-reminted/report.html";
      const contentKey = "ck_txt:report.html|4096|deadbeefcafebabe";

      const saveRes = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "save_view_state",
          resourceUri: uri1,
          contentKey,
          viewState: { scrollY: 1580, scrollX: 0, ratioY: 0.48, htmlMode: "auto" },
        },
      });
      assert.equal(saveRes.result.structuredContent.ok, true);
      assert.equal(saveRes.result.structuredContent.viewState.scrollY, 1580);

      // 1. Same-URI reload returns persisted viewState directly in open_rich_file_viewer structuredContent (0-RTT)
      const reopenSame = await mcp.rpc("tools/call", {
        name: "open_rich_file_viewer",
        arguments: { file: { name: "report.html", resourceUri: uri1 } },
      });
      assert.equal(reopenSame.result.structuredContent.ok, true);
      assert.equal(reopenSame.result.structuredContent.viewState?.scrollY, 1580);
      assert.equal(reopenSame.result.structuredContent.viewState?.ratioY, 0.48);

      // 2. Re-minted UUID reload retrieves exact reading position via fallback contentKey
      const getByContentKey = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "get_view_state",
          resourceUri: uri2,
          contentKey,
        },
      });
      assert.equal(getByContentKey.result.structuredContent.ok, true);
      assert.equal(getByContentKey.result.structuredContent.viewState?.scrollY, 1580);
    });

    await test("v1.6.9 Ctrl/Cmd+wheel zoom shim & viewState zoom persistence across MCP App and Sidecar", async () => {
      // 1. HTML renderer shim embeds trusted Ctrl/Cmd+wheel forwarding with defaultPrevented & isTrusted guards
      const rendered = rewriteHtmlSrcdocHead(
        "<!doctype html><html><head><title>Zoom</title></head><body><h1>Zoom Test</h1></body></html>",
        { includeShim: true, isRemote: false, allowScripts: true, bridgeToken: "tok_zoom_b", replyToken: "tok_zoom_r" }
      );
      assert.match(rendered, /initRpWheelZoom/, "Sidecar HTML shim MUST embed initRpWheelZoom");
      assert.match(rendered, /!e\.isTrusted\|\|e\.defaultPrevented/, "Wheel zoom shim MUST require e.isTrusted and respect e.defaultPrevented");
      assert.match(rendered, /type:\s*"wheel-zoom"/, "Wheel zoom shim MUST emit wheel-zoom bridge messages");

      // 2. Built MCP App HTML & Sidecar UI both include Ctrl+wheel zoom handlers & preserve security guards
      const sidecarUi = fs.readFileSync(path.join(REPO_ROOT, "sidecars/file_preview/ui/app.js"), "utf8");
      const sidecarCss = fs.readFileSync(path.join(REPO_ROOT, "sidecars/file_preview/ui/styles.css"), "utf8");
      const viewerCss = fs.readFileSync(path.join(REPO_ROOT, "mcp/app/viewer.css"), "utf8");
      const builtViewerHtml = fs.readFileSync(path.join(REPO_ROOT, "mcp/dist/file-viewer.html"), "utf8");
      for (const [label, src] of [
        ["sidecar app.js", sidecarUi],
        ["mcp dist file-viewer.html", builtViewerHtml],
      ]) {
        assert.ok(src.includes("wheel-zoom"), `${label} MUST handle wheel-zoom bridge events`);
        assert.ok(src.includes("initRpWheelZoom") || label === "sidecar app.js", `${label} MUST embed initRpWheelZoom`);
        assert.ok(src.includes("createCtrlWheelZoomHandler") || src.includes("e.ctrlKey") || src.includes("ctrlKey"), `${label} MUST wire Ctrl+wheel zoom`);
      }
      assert.ok(sidecarCss.includes(".fill-mode:not(.fill-zoomed)"), "Sidecar styles.css MUST scope fill-mode !important rules to :not(.fill-zoomed)");
      assert.ok(viewerCss.includes(".fill-mode:not(.fill-zoomed)"), "MCP viewer.css MUST scope fill-mode !important rules to :not(.fill-zoomed)");
      assert.ok(sidecarUi.includes("document.activeElement !== matchedIframe"), "Sidecar MUST preserve focus guard on privileged actions");
      assert.ok(sidecarUi.includes("lastSidecarBridgeZoomAt"), "Sidecar MUST rate-limit wheel-zoom bridge messages");

      // 3. Custom Ctrl+wheel zoom persists & restores via app_session_tabs viewState, and fit-reset clears stale zoom
      const zoomUri = "antigravity-file://zoom-uuid-1/zoom_doc.html";
      const zoomCk = "ck_txt:zoom_doc.html|512|1234567890abcdef";
      const savedZoom = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "save_view_state",
          resourceUri: zoomUri,
          contentKey: zoomCk,
          viewState: { htmlMode: "auto", zoomMode: "custom", zoom: 1.3, scrollY: 240 },
        },
      });
      assert.equal(savedZoom.result.structuredContent.ok, true);
      assert.equal(savedZoom.result.structuredContent.viewState?.zoom, 1.3);
      assert.equal(savedZoom.result.structuredContent.viewState?.zoomMode, "custom");

      const reopenZoom = await mcp.rpc("tools/call", {
        name: "open_rich_file_viewer",
        arguments: { file: { name: "zoom_doc.html", resourceUri: zoomUri } },
      });
      assert.equal(reopenZoom.result.structuredContent.viewState?.zoom, 1.3);
      assert.equal(reopenZoom.result.structuredContent.viewState?.zoomMode, "custom");

      const resetZoom = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "save_view_state",
          resourceUri: zoomUri,
          contentKey: zoomCk,
          viewState: { htmlMode: "auto", zoomMode: "fit" },
        },
      });
      assert.equal(resetZoom.result.structuredContent.viewState?.zoomMode, "fit");
      assert.equal(resetZoom.result.structuredContent.viewState?.zoom, undefined, "Resetting zoomMode to fit MUST clear stale zoom value");
    });

    await test("v1.6.10 Space+Drag & Space+Arrow viewport panning shim, CSS & security boundaries across MCP App and Sidecar", async () => {
      const rendered = rewriteHtmlSrcdocHead(
        "<!doctype html><html><head><title>Pan</title></head><body><div style='width:2000px;height:2000px'>Pan Test</div></body></html>",
        { includeShim: true, isRemote: false, allowScripts: true, bridgeToken: "tok_pan_b", replyToken: "tok_pan_r" }
      );
      assert.match(rendered, /initRpSpacePan/, "Sidecar HTML shim MUST embed initRpSpacePan");
      assert.match(rendered, /type:\s*"space-pan"/, "Space pan shim MUST emit space-pan overflow bridge messages");
      assert.match(rendered, /d\.type!==["']pan-by["']/, "Space pan shim MUST accept reply-token authenticated pan-by messages");
      assert.match(rendered, /_deepActive/, "Space pan shim MUST resolve Shadow DOM activeElement for editable protection");
      assert.match(rendered, /e\.stopPropagation\(\)/, "Space pan shim MUST stopPropagation on Space+Arrow & Space+Drag to avoid Web PPT / canvas conflicts");
      assert.match(rendered, /dialog\[open\]/, "Space pan shim MUST prevent modal <dialog> scroll-chaining into background page");

      const sidecarUi = fs.readFileSync(path.join(REPO_ROOT, "sidecars/file_preview/ui/app.js"), "utf8");
      const sidecarCss = fs.readFileSync(path.join(REPO_ROOT, "sidecars/file_preview/ui/styles.css"), "utf8");
      const viewerCss = fs.readFileSync(path.join(REPO_ROOT, "mcp/app/viewer.css"), "utf8");
      const builtViewerHtml = fs.readFileSync(path.join(REPO_ROOT, "mcp/dist/file-viewer.html"), "utf8");

      assert.ok(sidecarUi.includes("attachSpacePan") && sidecarUi.includes('d.type === "space-pan"') && sidecarUi.includes("#settingsPopover"), "Sidecar UI MUST wire attachSpacePan, space-pan bridge & popover protection");
      assert.ok(builtViewerHtml.includes("initRpSpacePan") && builtViewerHtml.includes("space-pan") && builtViewerHtml.includes("pan-by") && builtViewerHtml.includes("_deepActive"), "Built MCP App HTML MUST include hardened Space+Drag panning");
      assert.ok(sidecarCss.includes("body.rp-space-pan") && sidecarCss.includes("rp-space-pan-dragging"), "Sidecar styles.css MUST define Space-pan grab/grabbing cursors");
      assert.ok(viewerCss.includes("body.rp-space-pan") && viewerCss.includes("rp-space-pan-dragging"), "MCP viewer.css MUST define Space-pan grab/grabbing cursors");
      assert.ok(sidecarUi.includes("document.activeElement !== matchedIframe"), "Sidecar MUST preserve focus guard on privileged actions");
    });

    await test("v1.6.11 MCP App claims and natively renders PDF & Image/SVG with Ctrl+wheel zoom and Space+drag pan", async () => {
      const builtViewerHtml = fs.readFileSync(path.join(REPO_ROOT, "mcp/dist/file-viewer.html"), "utf8");
      assert.ok(builtViewerHtml.includes("rp-img-stage"), "Built MCP App HTML MUST include native image stage styles & viewer");
      assert.ok(builtViewerHtml.includes("image/svg+xml"), "Built MCP App HTML MUST render SVG via sandboxed image/svg+xml Blob URL");
      assert.ok(builtViewerHtml.includes("PDF.js"), "Built MCP App HTML MUST include native PDF.js viewer path");

      // Verify app_session_tabs viewState persistence works for clicked .pdf & .png URIs
      const imgUri = "antigravity-file://v1611-img/chart.png";
      const pdfUri = "antigravity-file://v1611-pdf/paper.pdf";
      const sImg = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "save_view_state", resourceUri: imgUri, viewState: { zoomMode: "custom", zoom: 2.2, scrollX: 140, scrollY: 95 } },
      });
      assert.equal(sImg.result.structuredContent.ok, true);
      assert.equal(sImg.result.structuredContent.viewState?.zoom, 2.2);
      assert.equal(sImg.result.structuredContent.viewState?.scrollX, 140);

      const sPdf = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "save_view_state", resourceUri: pdfUri, viewState: { pageIdx: 2, pageFrac: 0.35, zoomMode: "custom", zoom: 1.6, scrollX: 80 } },
      });
      assert.equal(sPdf.result.structuredContent.ok, true);
      assert.equal(sPdf.result.structuredContent.viewState?.pageIdx, 2);
      assert.equal(sPdf.result.structuredContent.viewState?.zoom, 1.6);
    });

    await test("v1.6.12 MCP App relative local link resolution, single-use TOCTOU snapshot fallback, chained ../ navigation & security blocks", async () => {
      const builtViewerHtml = fs.readFileSync(path.join(REPO_ROOT, "mcp/dist/file-viewer.html"), "utf8");
      assert.ok(builtViewerHtml.includes("open-local-link"), "Built MCP App HTML MUST bridge open-local-link");
      assert.ok(builtViewerHtml.includes("com.google.antigravity/toggle-aux-pane"), "Built MCP App HTML MUST use toggle-aux-pane Tier 1");
      assert.ok(builtViewerHtml.includes("app_resolve_local_link"), "Built MCP App HTML MUST call app_resolve_local_link");

      const shareDir = path.join(wsDir, "daily-share");
      const idxPath = path.join(shareDir, "index.html");
      const idxText = fs.readFileSync(idxPath, "utf8");
      const idxUri = "antigravity-file://v1612-share/index.html";

      // Register & attach exact index.html text blob (just as viewer.mjs does on host resources/read)
      const reg = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: idxUri, name: "index.html" },
      });
      const contentGen = reg.result.structuredContent.contentGen;
      const att = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: {
          action: "attach_blob",
          resourceUri: idxUri,
          text: idxText,
          isText: true,
          expectedContentGen: contentGen,
        },
      });
      assert.equal(att.result.structuredContent.stale, false);

      // 1. Resolve forward relative link daily-2026-12-15/2026-12-15_AAAI2026_LLM2CLIP跨模态.html#sec2
      const resFwd = await mcp.rpc("tools/call", {
        name: "app_resolve_local_link",
        arguments: {
          resourceUri: idxUri,
          sourceName: "index.html",
          href: "daily-2026-12-15/2026-12-15_AAAI2026_LLM2CLIP跨模态.html#sec2",
        },
      });
      const fwdData = resFwd.result.structuredContent;
      assert.equal(fwdData.found, true, `Expected forward local link match, got: ${JSON.stringify(fwdData)}`);
      assert.ok(fwdData.targetFileUri.startsWith("file:///"), `Expected file:/// URI, got: ${fwdData.targetFileUri}`);
      assert.equal(fwdData.targetName, "2026-12-15_AAAI2026_LLM2CLIP跨模态.html");
      assert.equal(fwdData.hash, "#sec2");
      assert.ok(typeof fwdData.fallbackToken === "string" && fwdData.fallbackToken.startsWith("llk_"));

      // 2. Consume single-use fallbackToken via app_load_local_link_snapshot (Tier 2 fallback)
      const snapRes = await mcp.rpc("tools/call", {
        name: "app_load_local_link_snapshot",
        arguments: { fallbackToken: fwdData.fallbackToken, resourceUri: idxUri },
      });
      const snap = snapRes.result.structuredContent;
      assert.equal(snap.ok, true);
      assert.ok(snap.blobKey && snap.streamKey && snap.navToken?.startsWith("nav_"));
      assert.ok(snap.targetResourceUri?.startsWith("local-link://"));

      // Replaying the same fallbackToken MUST fail (single-use)
      const replayRes = await mcp.rpc("tools/call", {
        name: "app_load_local_link_snapshot",
        arguments: { fallbackToken: fwdData.fallbackToken, resourceUri: idxUri },
      });
      assert.equal(replayRes.result.isError, true, "Replaying single-use fallbackToken MUST fail");

      // 3. Chained backward relative link ../index.html from Tier-2 report using sourceNavToken
      await new Promise((r) => setTimeout(r, 270));
      const resBack = await mcp.rpc("tools/call", {
        name: "app_resolve_local_link",
        arguments: {
          resourceUri: snap.targetResourceUri,
          sourceName: snap.name,
          href: "../index.html",
          sourceNavToken: snap.navToken,
        },
      });
      assert.equal(resBack.result.structuredContent.found, true, `Expected ../index.html chained match, got: ${JSON.stringify(resBack.result.structuredContent)}`);
      assert.equal(resBack.result.structuredContent.targetName, "index.html");

      // 4. Security blocks: escape outside workspace (existing & missing -> identical outside_authorized_root) & disallowed ext (.json)
      await new Promise((r) => setTimeout(r, 270));
      const resEsc = await mcp.rpc("tools/call", {
        name: "app_resolve_local_link",
        arguments: {
          resourceUri: idxUri,
          sourceName: "index.html",
          href: "../../outside-secret.html",
        },
      });
      assert.equal(resEsc.result.structuredContent.found, false);
      assert.equal(resEsc.result.structuredContent.reason, "outside_authorized_root");

      await new Promise((r) => setTimeout(r, 270));
      const resEscMissing = await mcp.rpc("tools/call", {
        name: "app_resolve_local_link",
        arguments: {
          resourceUri: idxUri,
          sourceName: "index.html",
          href: "../../outside-does-not-exist-999.html",
        },
      });
      assert.equal(resEscMissing.result.structuredContent.found, false);
      assert.equal(resEscMissing.result.structuredContent.reason, "outside_authorized_root", "Out-of-root missing target MUST NOT leak existence oracle");

      await new Promise((r) => setTimeout(r, 270));
      const resJson = await mcp.rpc("tools/call", {
        name: "app_resolve_local_link",
        arguments: {
          resourceUri: idxUri,
          sourceName: "index.html",
          href: "daily-papers-index.json",
        },
      });
      assert.equal(resJson.result.structuredContent.found, false);
      assert.equal(resJson.result.structuredContent.reason, "unsupported_ext");
    });

    await test("v1.6.14 large-file probe prioritizes active MCP roots/list, isolates per-root scan budgets, and returns explicit candidate picker on incomplete/ambiguous scans", async () => {
      const builtViewerHtml = fs.readFileSync(path.join(REPO_ROOT, "mcp/dist/file-viewer.html"), "utf8");
      assert.ok(builtViewerHtml.includes("rp-candidate-list"), "Built MCP App HTML MUST include in-card candidate picker UI");
      assert.ok(builtViewerHtml.includes("autoLoaded"), "Built MCP App HTML MUST support safe autoLoaded clean-unique fast path");

      const header = "gene,score\n";
      const row = "APOE,0.912345678\n";
      const targetBytes = 10.4 * 1024 * 1024;
      const csvBuf = Buffer.from(header + row.repeat(Math.ceil((targetBytes - header.length) / row.length)), "utf8");
      const exactLen = csvBuf.length;

      // Build 3 workspaces:
      // 1) hugeDeepWs: 7-level nested subdir (triggers depth > MAX_DEPTH -> scanIncomplete)
      // 2) cleanTargetWs: clean workspace containing unique exact-size match in nested Chinese/ subdir
      // 3) dupTargetWs: clean workspace with TWO exact-size copies (triggers ambiguous + 2 candidates)
      const hugeDeepWs = path.join(tmpBase, "v1614_huge_deep_ws");
      const cleanTargetWs = path.join(tmpBase, "v1614_clean_target_ws");
      const dupTargetWs = path.join(tmpBase, "v1614_dup_target_ws");
      const probeDataDir = path.join(tmpBase, "v1614_probe_data");
      fs.mkdirSync(path.join(hugeDeepWs, "d1", "d2", "d3", "d4", "d5", "d6", "d7"), { recursive: true });
      fs.mkdirSync(path.join(cleanTargetWs, "deliverables", "Chinese"), { recursive: true });
      fs.mkdirSync(path.join(dupTargetWs, "copy_a"), { recursive: true });
      fs.mkdirSync(path.join(dupTargetWs, "copy_b"), { recursive: true });
      fs.mkdirSync(probeDataDir, { recursive: true });

      const targetFile = path.join(cleanTargetWs, "deliverables", "Chinese", "bench_large.csv");
      fs.writeFileSync(targetFile, csvBuf);
      // Same name with slightly different size MUST NOT match
      fs.writeFileSync(path.join(cleanTargetWs, "deliverables", "bench_large.csv"), Buffer.concat([csvBuf, Buffer.from("X")]));
      fs.writeFileSync(path.join(dupTargetWs, "copy_a", "dup_large.csv"), csvBuf);
      fs.writeFileSync(path.join(dupTargetWs, "copy_b", "dup_large.csv"), csvBuf);

      const nonDirRoot = path.join(tmpBase, "v1614_not_a_dir.txt");
      fs.writeFileSync(nonDirRoot, "not-a-dir", "utf8");

      fs.writeFileSync(
        path.join(probeDataDir, "state.json"),
        JSON.stringify({
          seq: 1,
          workspaceRoots: [hugeDeepWs, nonDirRoot, cleanTargetWs, dupTargetWs],
          recentFiles: [],
        }),
        "utf8"
      );

      // Part A: Active MCP roots/list = [cleanTargetWs] -> MUST cleanly resolve as found=true (active_workspace)
      // WITHOUT being polluted by hugeDeepWs or nonDirRoot in historical state.json!
      const mcpWithRoots = startMcpClient(
        { RICH_PREVIEW_DATA_DIR: probeDataDir },
        {
          onServerRequest: (method) => {
            if (method === "roots/list") {
              return { roots: [{ uri: pathToFileURL(cleanTargetWs).href, name: "v1614_clean_target_ws" }] };
            }
            return {};
          },
        }
      );
      try {
        await mcpWithRoots.rpc("initialize", {
          protocolVersion: "2024-11-05",
          capabilities: { roots: { listChanged: true } },
          clientInfo: { name: "test-roots", version: "1" },
        });
        const uriActive = "antigravity-file://v1614-active/bench_large.csv";
        const pActive = await mcpWithRoots.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: uriActive, name: "bench_large.csv", expectedBytes: exactLen },
        });
        const scA = pActive.result.structuredContent;
        assert.equal(scA.found, true, `Active MCP root should uniquely resolve without historical pollution: ${JSON.stringify(scA)}`);
        assert.equal(scA.scanIncomplete, false);
        assert.equal(scA.ambiguous, false);
        assert.equal(scA.matchScope, "active_workspace");
        assert.ok(scA.confirmToken?.startsWith("cfm_"));
        assert.ok(scA.displayHint.includes("deliverables/Chinese/bench_large.csv"), `Unexpected hint: ${scA.displayHint}`);
        assert.ok(!JSON.stringify(scA).includes(cleanTargetWs), "Probe MUST NOT disclose full disk path");

        const cActive = await mcpWithRoots.rpc("tools/call", {
          name: "app_confirm_large_file",
          arguments: { confirmToken: scA.confirmToken, resourceUri: uriActive },
        });
        assert.equal(cActive.result.isError, undefined);
        assert.equal(cActive.result.structuredContent.totalBytes, exactLen);
      } finally {
        mcpWithRoots.close();
      }

      // Part B: No MCP roots/list (fallback to historical workspaceRoots where hugeDeepWs & nonDirRoot sit BEFORE cleanTargetWs)
      // -> MUST fail-closed (found=false, scanIncomplete=true, confirmToken=undefined) YET still scan cleanTargetWs
      // and return 1 clickable candidate token in candidates[] so the user never has to open File Explorer!
      const mcpNoRoots = startMcpClient({ RICH_PREVIEW_DATA_DIR: probeDataDir });
      try {
        await mcpNoRoots.rpc("initialize", {
          protocolVersion: "2024-11-05",
          capabilities: {},
          clientInfo: { name: "test-noroots", version: "1" },
        });
        const uriHist = "antigravity-file://v1614-hist/bench_large.csv";
        const pHist = await mcpNoRoots.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: uriHist, name: "bench_large.csv", expectedBytes: exactLen },
        });
        const scH = pHist.result.structuredContent;
        assert.equal(scH.found, false, "Historical scan with deep/invalid sibling root MUST remain found=false");
        assert.equal(scH.scanIncomplete, true);
        assert.equal(scH.reason, "scan_incomplete");
        assert.equal(scH.confirmToken, undefined, "Incomplete scan MUST NOT emit top-level confirmToken");
        assert.equal(scH.candidates?.length, 1, `Expected 1 explicit candidate in candidates[], got: ${JSON.stringify(scH)}`);
        assert.ok(scH.candidates[0].confirmToken?.startsWith("cfm_"));
        assert.ok(scH.candidates[0].displayHint.includes("deliverables/Chinese/bench_large.csv"));
        assert.ok(!JSON.stringify(scH).includes(cleanTargetWs), "Candidate picker MUST NOT disclose full disk path");

        // Confirming that candidate token MUST verify resourceUri and snapshot exact bytes (and consume token single-use)
        const cHist = await mcpNoRoots.rpc("tools/call", {
          name: "app_confirm_large_file",
          arguments: { confirmToken: scH.candidates[0].confirmToken, resourceUri: uriHist },
        });
        assert.equal(cHist.result.isError, undefined);
        assert.equal(cHist.result.structuredContent.totalBytes, exactLen);

        // Part C: Ambiguous match (2 copies in dupTargetWs) -> found=false, ambiguous=true, matchCount=2, candidates.length=2
        const uriDup = "antigravity-file://v1614-dup/dup_large.csv";
        const pDup = await mcpNoRoots.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: uriDup, name: "dup_large.csv", expectedBytes: exactLen },
        });
        const scD = pDup.result.structuredContent;
        assert.equal(scD.found, false);
        assert.equal(scD.ambiguous, true);
        assert.equal(scD.matchCount, 2);
        assert.equal(scD.confirmToken, undefined);
        assert.equal(scD.candidates?.length, 2);
        const hints = scD.candidates.map((c) => c.displayHint).sort();
        assert.ok(hints[0].includes("copy_a/dup_large.csv") && hints[1].includes("copy_b/dup_large.csv"));
        assert.ok(!JSON.stringify(scD).includes(dupTargetWs), "Ambiguous candidate picker MUST NOT disclose full disk path");

        // Confirming chosen candidate snapshots exact bytes
        const cDup = await mcpNoRoots.rpc("tools/call", {
          name: "app_confirm_large_file",
          arguments: { confirmToken: scD.candidates[1].confirmToken, resourceUri: uriDup },
        });
        assert.equal(cDup.result.isError, undefined);
        assert.equal(cDup.result.structuredContent.totalBytes, exactLen);
      } finally {
        mcpNoRoots.close();
      }

      // Part D: formatResourceReadFailure copy checks for candidateListCount (ambiguous & scanIncomplete)
      const fMeta = { name: "bench_large.csv", resourceUri: "antigravity-file://x/bench_large.csv" };
      const hostOverErr = new Error("MCP error -32603: antigravity-file://x/bench_large.csv is 10828508 bytes, exceeds limit of 10485760");
      const missErr = new Error("miss");
      const msgScanCand = formatResourceReadFailure(fMeta, hostOverErr, missErr, {
        scanIncomplete: true,
        candidateListCount: 1,
        allowLocalPicker: true,
      });
      assert.ok(msgScanCand.includes("请核对下方路径后直接点击渲染"));
      assert.ok(!msgScanCand.includes("请点击下方「选择本地文件直接渲染」"));

      const msgAmbCand = formatResourceReadFailure(fMeta, hostOverErr, missErr, {
        ambiguousCount: 2,
        candidateListCount: 2,
        allowLocalPicker: true,
      });
      assert.ok(msgAmbCand.includes("发现 2 个同名且同体积的文件"));
      assert.ok(msgAmbCand.includes("请核对下方目录后直接点击对应项渲染"));

      const msgAmbMore = formatResourceReadFailure(fMeta, hostOverErr, missErr, {
        ambiguousCount: 5,
        candidateListCount: 5,
        scanIncomplete: true,
        allowLocalPicker: true,
      });
      assert.ok(msgAmbMore.includes("发现 至少 5 个同名且同体积的文件"));

      // Part E (H1 regression): Filtered/unreadable active MCP root (e.g. non-file:// remote root) OR roots/list timeout after roots/list_changed
      // MUST propagate scanIncomplete=true (found=false, confirmToken=undefined) and NEVER auto-load silently!
      let rootsBehavior = "mixed_remote";
      const mcpH1 = startMcpClient(
        { RICH_PREVIEW_DATA_DIR: probeDataDir },
        {
          onServerRequest: (method) => {
            if (method === "roots/list") {
              if (rootsBehavior === "mixed_remote") {
                return {
                  roots: [
                    { uri: pathToFileURL(cleanTargetWs).href, name: "clean" },
                    { uri: "ssh://remote-host/workspace", name: "remote" },
                  ],
                };
              }
              if (rootsBehavior === "clean_only") {
                return { roots: [{ uri: pathToFileURL(cleanTargetWs).href, name: "clean" }] };
              }
              if (rootsBehavior === "timeout") {
                return new Promise(() => {}); // intentionally hangs past 1500ms timeout
              }
            }
            return {};
          },
        }
      );
      try {
        await mcpH1.rpc("initialize", {
          protocolVersion: "2024-11-05",
          capabilities: { roots: { listChanged: true } },
          clientInfo: { name: "test-h1", version: "1" },
        });
        const pMixed = await mcpH1.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: "antigravity-file://v1614-h1/bench_large.csv", name: "bench_large.csv", expectedBytes: exactLen },
        });
        assert.equal(pMixed.result.structuredContent.found, false, "Filtered active MCP root MUST fail closed (found=false)");
        assert.equal(pMixed.result.structuredContent.scanIncomplete, true);
        assert.equal(pMixed.result.structuredContent.confirmToken, undefined);
        assert.equal(pMixed.result.structuredContent.candidates?.length, 1, "Filtered sibling root still surfaces verified candidate for explicit click");

        // Switch to clean_only -> caches cleanTargetWs; then send notifications/roots/list_changed + timeout -> MUST clear cache & fail closed!
        rootsBehavior = "clean_only";
        mcpH1.proc.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", method: "notifications/roots/list_changed", params: {} })}\n`);
        const pClean = await mcpH1.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: "antigravity-file://v1614-h1b/bench_large.csv", name: "bench_large.csv", expectedBytes: exactLen },
        });
        assert.equal(pClean.result.structuredContent.found, true);

        rootsBehavior = "timeout";
        mcpH1.proc.stdin.write(`${JSON.stringify({ jsonrpc: "2.0", method: "notifications/roots/list_changed", params: {} })}\n`);
        const pAfterChangeTimeout = await mcpH1.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: "antigravity-file://v1614-h1c/bench_large.csv", name: "bench_large.csv", expectedBytes: exactLen },
        });
        assert.equal(pAfterChangeTimeout.result.structuredContent.found, false, "Timeout after roots/list_changed MUST NOT trust stale cached roots");
        assert.equal(pAfterChangeTimeout.result.structuredContent.scanIncomplete, true);
        assert.equal(pAfterChangeTimeout.result.structuredContent.confirmToken, undefined);
      } finally {
        mcpH1.close();
      }

      // Part F (M1 regression): Nested root [parentWs, parentWs/sub] where parentWs truncates at MAX_DEPTH inside sub ->
      // sub MUST still be scanned at depth 0 so a file at depth 7 under parentWs (depth 6 under sub) IS discovered in candidates[]!
      const nestedParent = path.join(tmpBase, "v1614_nested_parent");
      const nestedSub = path.join(nestedParent, "sub");
      const nestedDeepLeaf = path.join(nestedSub, "l1", "l2", "l3", "l4", "l5", "l6");
      const nestedData = path.join(tmpBase, "v1614_nested_data");
      fs.mkdirSync(nestedDeepLeaf, { recursive: true });
      fs.mkdirSync(nestedData, { recursive: true });
      fs.writeFileSync(path.join(nestedDeepLeaf, "deep_nested_target.csv"), csvBuf);
      fs.writeFileSync(
        path.join(nestedData, "state.json"),
        JSON.stringify({ seq: 1, workspaceRoots: [nestedParent, nestedSub], recentFiles: [] }),
        "utf8"
      );
      const mcpM1 = startMcpClient({ RICH_PREVIEW_DATA_DIR: nestedData });
      try {
        await mcpM1.rpc("initialize", { protocolVersion: "2024-11-05", capabilities: {}, clientInfo: { name: "test-m1", version: "1" } });
        const pNested = await mcpM1.rpc("tools/call", {
          name: "app_probe_large_file",
          arguments: { resourceUri: "antigravity-file://v1614-m1/deep_nested_target.csv", name: "deep_nested_target.csv", expectedBytes: exactLen },
        });
        const scN = pNested.result.structuredContent;
        assert.equal(scN.found, false);
        assert.equal(scN.scanIncomplete, true);
        assert.equal(scN.candidates?.length, 1, `Nested child root MUST NOT be skipped when parent hit MAX_DEPTH: ${JSON.stringify(scN)}`);
        assert.ok(scN.candidates[0].displayHint.includes("l6/deep_nested_target.csv"));
      } finally {
        mcpM1.close();
      }
    });

    await test("v1.6.16 Excel renderer extracts ARGB, theme+tint, indexed colors, bold/italic/align, styled empty cells, and headerStyles across MCP App and Sidecar", async () => {
      const builtViewerHtml = fs.readFileSync(path.join(REPO_ROOT, "mcp/dist/file-viewer.html"), "utf8");
      const sidecarAppJs = fs.readFileSync(path.join(REPO_ROOT, "sidecars/file_preview/ui/app.js"), "utf8");
      const sidecarCss = fs.readFileSync(path.join(REPO_ROOT, "sidecars/file_preview/ui/styles.css"), "utf8");
      assert.ok(builtViewerHtml.includes("headerStyles") && builtViewerHtml.includes("has-bg"), "Built MCP App HTML MUST apply Excel cell/header colors");
      assert.ok(sidecarAppJs.includes("applyExcelCellStyle") && sidecarAppJs.includes("headerStyles"), "Sidecar app.js MUST apply Excel cell/header colors");
      assert.ok(sidecarCss.includes("td.selected.has-bg") && sidecarCss.includes("td.search-hit.has-bg"), "Sidecar CSS MUST preserve colored cell backgrounds on select/search");

      // Build a real styled .xlsx fixture with custom theme1.xml, ARGB solid fill, theme+tint fill, indexed fill,
      // font colors, bold/italic/underline/strike, alignment, and a styled empty cell!
      const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="CustomTheme">
  <a:themeElements>
    <a:clrScheme name="Custom">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F497D"/></a:dk2>
      <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="DC2626"/></a:accent2>
      <a:accent3><a:srgbClr val="16A34A"/></a:accent3>
      <a:accent4><a:srgbClr val="D97706"/></a:accent4>
      <a:accent5><a:srgbClr val="7C3AED"/></a:accent5>
      <a:accent6><a:srgbClr val="0891B2"/></a:accent6>
      <a:hlink><a:srgbClr val="0000FF"/></a:hlink>
      <a:folHlink><a:srgbClr val="800080"/></a:folHlink>
    </a:clrScheme>
  </a:themeElements>
</a:theme>`;
      const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="5">
    <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="00FFFFFF"/><name val="Calibri"/></font>
    <font><b/><i/><u/><strike/><sz val="11"/><color rgb="001E3A8A"/><name val="Calibri"/></font>
    <font><sz val="11"/><color theme="5"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="00000000"/><name val="Arial"/></font>
  </fonts>
  <fills count="7">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="001F4E78"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="00BFDBFE"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor theme="4" tint="0.6"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor indexed="5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="00000000"/></patternFill></fill>
  </fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="7">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="right"/></xf>
    <xf numFmtId="0" fontId="3" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
    <xf numFmtId="0" fontId="0" fillId="5" borderId="0" xfId="0" applyFill="1"/>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
    <xf numFmtId="0" fontId="4" fillId="6" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
</styleSheet>`;
      const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="1" t="inlineStr"><is><t>Metric</t></is></c>
      <c r="B1" s="1" t="inlineStr"><is><t>Status</t></is></c>
      <c r="C1" s="1" t="inlineStr"><is><t>Flag</t></is></c>
    </row>
    <row r="2">
      <c r="A2" s="2" t="inlineStr"><is><t>BlueReview</t></is></c>
      <c r="B2" s="3" t="inlineStr"><is><t>ThemeTinted</t></is></c>
      <c r="C2" s="4"/>
    </row>
    <row r="3">
      <c r="A3" s="0" t="inlineStr"><is><t>PlainDefault</t></is></c>
      <c r="B3" s="5" t="inlineStr"><is><t>Accent2Red</t></is></c>
      <c r="C3" s="6" t="n"><v>42</v></c>
    </row>
  </sheetData>
</worksheet>`;
      const styledXlsxBuf = makeStoredZip([
        {
          name: "[Content_Types].xml",
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
</Types>`,
        },
        {
          name: "_rels/.rels",
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`,
        },
        {
          name: "xl/workbook.xml",
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Colors" sheetId="1" r:id="rId1"/></sheets>
</workbook>`,
        },
        {
          name: "xl/_rels/workbook.xml.rels",
          data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
</Relationships>`,
        },
        { name: "xl/theme/theme1.xml", data: themeXml },
        { name: "xl/styles.xml", data: stylesXml },
        { name: "xl/worksheets/sheet1.xml", data: sheetXml },
      ]);

      // Test via MCP app_render_excel_bytes (with hasHeader=true and search query!)
      const b64 = styledXlsxBuf.toString("base64");
      const rHdr = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "styled_colors.xlsx", base64: b64, hasHeader: true, page: 0, pageSize: 20 },
      });
      assert.ok(!rHdr.result.isError, `Styled xlsx failed: ${rHdr.result.content?.[0]?.text}`);
      const d = rHdr.result.structuredContent;
      assert.deepEqual(d.headers, ["Metric", "Status", "Flag"]);
      assert.equal(d.headerStyles?.[0]?.bg, "#1F4E78", "Header fill ARGB MUST be extracted");
      assert.equal(d.headerStyles?.[0]?.fg, "#FFFFFF", "Header white font ARGB MUST be extracted");
      assert.equal(d.headerStyles?.[0]?.b, 1);
      assert.equal(d.headerStyles?.[0]?.al, "c");

      // Row 2 (rows[0] when hasHeader=true): ARGB blue + theme4+tint0.6 + styled empty indexed=5 (#FFFF00)
      const row2 = d.rows[0].cells;
      assert.equal(row2[0]?.s?.bg, "#BFDBFE");
      assert.equal(row2[0]?.s?.fg, "#1E3A8A");
      assert.equal(row2[0]?.s?.b, 1);
      assert.equal(row2[0]?.s?.i, 1);
      assert.equal(row2[0]?.s?.u, 1);
      assert.equal(row2[0]?.s?.st, 1);
      assert.equal(row2[0]?.s?.al, "r");

      // theme=4 (#2563EB) with tint=+0.6 MUST resolve lighter than #2563EB (strict #RRGGBB) & font theme=5 -> #DC2626
      assert.match(row2[1]?.s?.bg || "", /^#[0-9A-F]{6}$/);
      assert.notEqual(row2[1]?.s?.bg, "#2563EB", "Positive tint MUST lighten theme accent1");
      assert.equal(row2[1]?.s?.fg, "#DC2626", "Theme accent2 (slot 5) MUST resolve from xl/theme/theme1.xml");

      // Styled empty cell C2 (indexed=5 -> #FFFF00) MUST NOT be dropped!
      assert.equal(row2[2]?.w, "");
      assert.equal(row2[2]?.s?.bg, "#FFFF00", "Styled empty cell with indexed fill MUST preserve background");

      // Row 3 (rows[1]): Plain default untinted theme=1 cell MUST omit style object (zero bloat); Accent2Red keeps #DC2626;
      // C3 has openpyxl 00000000 fill (MUST be ignored as transparent) + 00000000 font (MUST resolve to #000000)!
      const row3 = d.rows[1].cells;
      assert.equal(row3[0]?.s, undefined, "Default untinted dk1 cell without fill MUST omit style object");
      assert.equal(row3[1]?.s?.fg, "#DC2626");
      assert.equal(row3[1]?.s?.bg, undefined);
      assert.equal(row3[2]?.s?.bg, undefined, "openpyxl default 00000000 fill MUST NOT paint solid black");
      assert.equal(row3[2]?.s?.fg, "#000000", "openpyxl 00000000 font color MUST resolve to black #000000");

      // Search/sort sparse query path MUST also preserve styles!
      const rSearch = await mcp.rpc("tools/call", {
        name: "app_render_excel_bytes",
        arguments: { filename: "styled_colors.xlsx", cacheKey: d.cacheKey, hasHeader: true, search: "BlueReview" },
      });
      assert.ok(!rSearch.result.isError);
      assert.equal(rSearch.result.structuredContent.rows.length, 1);
      assert.equal(rSearch.result.structuredContent.rows[0].cells[0]?.s?.bg, "#BFDBFE");
      assert.equal(rSearch.result.structuredContent.rows[0].cells[2]?.s?.bg, "#FFFF00");
    });
  } finally {
    mcp.close();
  }
} finally {
  try {
    fs.rmSync(tmpBase, { recursive: true, force: true });
  } catch {
    // ignore Windows file lock timing
  }
}

console.log(`\nTest Summary: ${passed} passed, ${failed} failed.`);
if (failed > 0) process.exit(1);

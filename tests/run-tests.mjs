#!/usr/bin/env node
import assert from "node:assert/strict";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { spawn, spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

import {
  MAX_MCP_APP_BYTES,
  formatByteCount,
  formatOverLimitMessage,
  formatResourceReadFailure,
  normalizeResourceError,
} from "../mcp/app/resource-error.mjs";
import {
  assertReadablePreviewFile,
  isBlockedExecutable,
  isSensitivePath,
} from "../sidecars/file_preview/lib/path-auth.mjs";
import { renderHtmlFile, rewriteHtmlSrcdocHead } from "../sidecars/file_preview/lib/html-renderer.mjs";
import { withSyncFileLock, withAsyncFileLock } from "../sidecars/file_preview/lib/shared-state.mjs";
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

function startMcpClient(env) {
  const proc = spawn(process.execPath, [path.join(REPO_ROOT, "mcp", "dist", "server.mjs")], {
    stdio: ["pipe", "pipe", "pipe"],
    env: { ...process.env, ...env },
  });

  let nextId = 1;
  let buf = "";
  const pending = new Map();

  proc.stdout.on("data", (chunk) => {
    buf += chunk.toString("utf8");
    const lines = buf.split(/\r?\n/);
    buf = lines.pop() || "";
    for (const line of lines) {
      if (!line.trim()) continue;
      try {
        const msg = JSON.parse(line);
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

  const rpc = (method, params = {}) =>
    new Promise((resolve, reject) => {
      const id = nextId++;
      const timer = setTimeout(() => {
        pending.delete(id);
        reject(new Error(`MCP RPC timeout: ${method}`));
      }, 15000);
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

console.log(`\nRunning Rich File Preview v${pluginJson.version} regression suite...\n`);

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

  await test("MCP App bundle defaults to scriptless Safe Static, gates restricted allow-scripts on explicit per-version user click, & drops redundant HUD tabs", () => {
    const src = fs.readFileSync(path.join(REPO_ROOT, "mcp", "app", "viewer.mjs"), "utf8");
    const srcNoComments = src.replace(/\/\*[\s\S]*?\*\/|\/\/.*$/gm, "");
    assert.ok(srcNoComments.includes("htmlInteractive: false"), "MCP App HTML viewer must default to scriptless Safe Static");
    assert.ok(!srcNoComments.includes("trustedLocal"), "MCP App viewer must NOT rely on unverified server trustedLocal heuristics");
    assert.ok(!srcNoComments.includes("preserveOptIn"), "Saving edited HTML must always revoke prior interactive opt-in");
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
      "User-opted-in interactive HTML must run inside minimal sandbox='allow-scripts'"
    );
    assert.ok(
      srcNoComments.includes('sandbox", ""'),
      "Safe static HTML must run inside scriptless sandbox='' iframe"
    );
    assert.ok(srcNoComments.includes("connect-src 'none'"), "Interactive MCP App HTML must restrict subresource/Fetch CSP");
    assert.ok(srcNoComments.includes("injectInteractiveOpaqueShim"), "Opaque storage/history shim missing");
    assert.ok(srcNoComments.includes("formatResourceReadFailure"), "MCP App viewer must preserve and surface real host resource-read errors");
    assert.ok(srcNoComments.includes("normalizeResourceError"), "MCP App viewer must preserve structured host rejection objects");
    assert.equal(MAX_MCP_APP_BYTES, 12 * 1024 * 1024, "MCP App chunk upload limit must align with 12 MiB server cap");
    assert.ok(!srcNoComments.includes("ALLOWED_URI_REGEXP"), "MCP App viewer must NOT pass narrow ALLOWED_URI_REGEXP that strips inline SVG geometry attributes");
    assert.ok(srcNoComments.includes('addHook("uponSanitizeAttribute"'), "MCP App viewer must enforce URI/SVG restrictions via uponSanitizeAttribute hook");
    assert.ok(srcNoComments.includes('removeHook("uponSanitizeAttribute"'), "MCP App viewer must remove DOMPurify hook in finally");
    assert.ok(srcNoComments.includes('"animate"') && srcNoComments.includes('"set"'), "MCP App static HTML sanitizer must forbid SVG SMIL animation tags");
    assert.ok(!srcNoComments.includes("hud-tabs-row"), "Redundant HUD tab bar must be removed from MCP App viewer");
    const bundle = fs.readFileSync(path.join(REPO_ROOT, "mcp", "dist", "file-viewer.html"), "utf8");
    assert.ok(bundle.includes("安全静态"), "Safe static HTML toggle missing from MCP App bundle");
    assert.ok(bundle.includes("信任并启用交互"), "Explicit per-doc interactive opt-in button missing");
    assert.ok(bundle.includes("隔离沙箱打开"), "Sidecar isolated sandbox handoff button missing");
    assert.ok(bundle.includes("rp-xl-canvas"), "Scrollable Excel canvas missing");
    assert.ok(bundle.includes("50行/页"), "50-row pagination option missing");
    assert.ok(bundle.includes("首行表头"), "Sticky header toggle missing");
    assert.ok(bundle.includes("本地零延迟引擎"), "Zero-round-trip local CSV engine missing");
    assert.ok(bundle.includes("rp-col-resizer"), "Drag column resizer missing");
    assert.ok(!bundle.includes('id="rp-tabbar"'), "Redundant #rp-tabbar must be removed from MCP App bundle");
    assert.ok(!bundle.includes("hud-tabs-row"), "Redundant HUD tab strip must be removed from MCP App bundle");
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

    // 5. >320 char prefix classifies BEFORE display truncation
    const longOversize = formatResourceReadFailure(f, new Error("X".repeat(350) + " Resource exceeds 10MB limit"), miss);
    assert.ok(longOversize.includes("超出宿主单次读取上限") && longOversize.includes("…"));

    // 6. Over-limit message uses MiB + approximate 2-decimal ceiling + fixed en-US literal byte counts (independent of prod helper)
    const overMsg = formatOverLimitMessage(MAX_MCP_APP_BYTES + 1);
    assert.ok(overMsg.includes("约 12.01 MiB"), `Expected '约 12.01 MiB', got: ${overMsg}`);
    assert.ok(overMsg.includes("精确 12,582,913 字节"), `Expected literal '精确 12,582,913 字节', got: ${overMsg}`);
    assert.ok(overMsg.includes("12 MiB（12,582,912 字节）"), `Expected literal '12 MiB（12,582,912 字节）', got: ${overMsg}`);
    assert.equal(formatByteCount(12582913), "12,582,913");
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

  await test("cross-process sync and async file locks acquire and release cleanly", async () => {
    const r1 = withSyncFileLock("unit_sync", () => 42);
    assert.equal(r1, 42);
    const r2 = await withAsyncFileLock("unit_async", async () => "ok");
    assert.equal(r2, "ok");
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

      const hi = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/settings",
        headers,
        body: { maxOpenTabs: 99, layoutMode: "split" },
      });
      assert.equal(hi.status, 200);
      assert.equal(hi.json.settings.maxOpenTabs, 8);
      assert.equal(hi.json.settings.layoutMode, "split");

      const lo = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/settings",
        headers,
        body: { maxOpenTabs: 0, layoutMode: "tabs" },
      });
      assert.equal(lo.status, 200);
      assert.equal(lo.json.settings.maxOpenTabs, 1);

      // Restore default 3
      const reset = await httpRequest(sidecar.port, {
        method: "POST",
        reqPath: "/api/settings",
        headers,
        body: { maxOpenTabs: 3, layoutMode: "tabs" },
      });
      assert.equal(reset.json.settings.maxOpenTabs, 3);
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
      const exts = viewerTool._meta["com.google.antigravity/ui"].entrypoints[0].extensions;
      assert.ok(exts.includes(".html"));
      assert.ok(exts.includes(".xlsx"));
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

    await test("MCP app_session_tabs supports exact 12 MiB chunked write+readback round-trip and rejects 12 MiB + 1 byte", async () => {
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

      // Now verify 12 MiB + 1 byte is rejected by real MCP server!
      const overBuf = Buffer.alloc(MAX_BYTES + 1, 0x5a);
      const uriOver = "antigravity-file://over12mib.xlsx";
      const regOver = await mcp.rpc("tools/call", {
        name: "app_session_tabs",
        arguments: { action: "register", resourceUri: uriOver, name: "over12mib.xlsx" },
      });
      const fenceOver = regOver.result.structuredContent.contentGen;
      const overChunks = Math.ceil(overBuf.length / CHUNK_BYTES);
      assert.equal(overChunks, 30);
      let rejectedOnLast = false;
      for (let i = 0; i < overChunks; i++) {
        const slice = overBuf.subarray(i * CHUNK_BYTES, Math.min(overBuf.length, (i + 1) * CHUNK_BYTES));
        const res = await mcp.rpc("tools/call", {
          name: "app_session_tabs",
          arguments: {
            action: "attach_chunk",
            uploadId: "up_over_12mib",
            resourceUri: uriOver,
            ...(i === 0 ? { expectedContentGen: fenceOver } : {}),
            isText: false,
            chunkIndex: i,
            totalChunks: overChunks,
            base64: slice.toString("base64"),
          },
        });
        if (i < overChunks - 1) {
          assert.ok(!res.result.isError, `Pre-limit chunk ${i} should succeed`);
        } else {
          assert.equal(res.result.isError, true, "12 MiB + 1 byte final chunk MUST be rejected");
          assert.ok(
            res.result.content[0].text.includes("超过上限"),
            `Expected limit error, got: ${res.result.content[0].text}`
          );
          rejectedOnLast = true;
        }
      }
      assert.equal(rejectedOnLast, true);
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

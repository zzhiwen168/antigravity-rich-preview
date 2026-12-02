import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import zlib from "node:zlib";
import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { fileURLToPath } from "node:url";
import {
  getDataPaths,
  readState,
  saveUpdateInfo,
  withAsyncFileLock,
} from "./shared-state.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

export const OFFICIAL_GITHUB_REPO = "zzhiwen168/antigravity-rich-preview";
export const RELEASE_API_URL = `https://api.github.com/repos/${OFFICIAL_GITHUB_REPO}/releases/latest`;
export const RAW_MANIFEST_URL = `https://raw.githubusercontent.com/${OFFICIAL_GITHUB_REPO}/main/plugin.json`;
export const AUTO_CHECK_TTL_MS = 6 * 60 * 60 * 1000; // 6 hours
export const RETRY_COOLDOWN_MS = 15 * 60 * 1000; // 15 minutes
const MAX_ZIP_BYTES = 45 * 1024 * 1024;
const MAX_UNPACKED_BYTES = 80 * 1024 * 1024;
const MAX_UNPACKED_FILES = 600;
const MAX_REDIRECT_HOPS = 5;

const ALLOWED_DOWNLOAD_HOSTS = new Set([
  "github.com",
  "api.github.com",
  "codeload.github.com",
  "objects.githubusercontent.com",
  "release-assets.githubusercontent.com",
  "raw.githubusercontent.com",
]);

// Order matters: write plugin.json LAST so an interrupted update never advertises the new version prematurely!
const RUNTIME_COPY_ITEMS = [
  "README.md",
  "mcp_config.json",
  "assets",
  "rules",
  "skills",
  "mcp/dist",
  "sidecars/file_preview/sidecar.json",
  "sidecars/file_preview/dist",
  "sidecars/file_preview/lib/scripts",
  "sidecars/file_preview/ui",
  "plugin.json",
];

// Complete runtime integrity contract required before switching live installation
export const REQUIRED_BUNDLE_FILES = [
  "plugin.json",
  "mcp_config.json",
  "mcp/dist/server.mjs",
  "mcp/dist/file-viewer.html",
  "sidecars/file_preview/sidecar.json",
  "sidecars/file_preview/dist/main.mjs",
  "sidecars/file_preview/lib/scripts/export-ppt.ps1",
  "sidecars/file_preview/lib/scripts/export-word-pdf.ps1",
  "sidecars/file_preview/ui/index.html",
  "sidecars/file_preview/ui/app.js",
  "sidecars/file_preview/ui/styles.css",
  "sidecars/file_preview/ui/vendor/pdf-bundle.js",
  "sidecars/file_preview/ui/vendor/purify.min.js",
  "sidecars/file_preview/ui/vendor/marked.min.js",
  "sidecars/file_preview/ui/vendor/jszip.min.js",
  "sidecars/file_preview/ui/vendor/docx-preview.min.js",
];

const WINDOWS_RESERVED_BASENAMES = new Set([
  "con",
  "prn",
  "aux",
  "nul",
  "com1",
  "com2",
  "com3",
  "com4",
  "com5",
  "com6",
  "com7",
  "com8",
  "com9",
  "lpt1",
  "lpt2",
  "lpt3",
  "lpt4",
  "lpt5",
  "lpt6",
  "lpt7",
  "lpt8",
  "lpt9",
]);

const SKIP_COPY_NAMES = new Set([".git", "node_modules", ".DS_Store", "Thumbs.db"]);

// Obsolete unbundled v1.0.0 runtime files that could cause version skew if left in installed ZIP plugin dir
const OBSOLETE_LEGACY_INSTALLED_PATHS = [
  "mcp/server.mjs",
  "mcp/build-app.mjs",
  "mcp/package.json",
  "mcp/package-lock.json",
  "mcp/app",
  "mcp/node_modules",
  "sidecars/file_preview/main.mjs",
  "sidecars/file_preview/package.json",
  "sidecars/file_preview/package-lock.json",
  "sidecars/file_preview/node_modules",
  "sidecars/file_preview/ui/vendor/pdf.min.mjs",
  "sidecars/file_preview/ui/vendor/pdf.worker.min.mjs",
];

function isRelativeParentTraversal(rel) {
  return rel === ".." || rel.startsWith(`..${path.sep}`);
}

function isSameOrNestedPath(a, b) {
  const normA = process.platform === "win32" ? path.resolve(a).toLowerCase() : path.resolve(a);
  const normB = process.platform === "win32" ? path.resolve(b).toLowerCase() : path.resolve(b);
  if (normA === normB) return true;
  const relAB = path.relative(normA, normB);
  const relBA = path.relative(normB, normA);
  return (
    (Boolean(relAB) && !isRelativeParentTraversal(relAB) && !path.isAbsolute(relAB)) ||
    (Boolean(relBA) && !isRelativeParentTraversal(relBA) && !path.isAbsolute(relBA))
  );
}

function inspectPathNoSymlinkSegments(realRoot, relPosix) {
  const parts = String(relPosix || "")
    .split("/")
    .filter(Boolean);
  if (parts.length === 0) return { status: "error", error: "empty_path" };
  let cur = realRoot;
  let lastStat = null;
  for (let i = 0; i < parts.length; i++) {
    const seg = parts[i];
    if (seg === "." || seg === ".." || seg.includes("\\")) {
      return { status: "error", error: "invalid_segment" };
    }
    cur = path.join(cur, seg);
    let lst;
    try {
      lst = fs.lstatSync(cur);
    } catch (err) {
      if (err && err.code === "ENOENT") return { status: "missing" };
      return { status: "error", path: cur, error: err instanceof Error ? err.message : String(err) };
    }
    if (lst.isSymbolicLink()) {
      return { status: "symlink", path: cur };
    }
    if (i < parts.length - 1 && !lst.isDirectory()) {
      return { status: "missing" };
    }
    lastStat = lst;
  }
  const relLex = path.relative(realRoot, cur);
  if (!relLex || isRelativeParentTraversal(relLex) || path.isAbsolute(relLex)) {
    return { status: "error", path: cur, error: "outside_root" };
  }
  try {
    const realCur = fs.realpathSync(cur);
    const relReal = path.relative(realRoot, realCur);
    if (!relReal || isRelativeParentTraversal(relReal) || path.isAbsolute(relReal)) {
      return { status: "symlink", path: cur };
    }
  } catch (err) {
    if (err && err.code === "ENOENT") return { status: "missing" };
    return { status: "error", path: cur, error: err instanceof Error ? err.message : String(err) };
  }
  return { status: "ok", fullPath: cur, stat: lastStat };
}

export function pruneLegacyPreBundleArtifacts(
  pluginRoot,
  { disallowRealpath = null, requireInstalledPluginDir = true } = {}
) {
  const removed = [];
  const skippedSymlinks = [];
  const remaining = [];

  let rootLst;
  try {
    rootLst = fs.lstatSync(pluginRoot);
  } catch (err) {
    if (err && err.code === "ENOENT") return { ok: true, removed, skippedSymlinks, remaining };
    remaining.push({ rel: ".", reason: err instanceof Error ? err.message : String(err) });
    return { ok: false, removed, skippedSymlinks, remaining };
  }
  if (rootLst.isSymbolicLink() || !rootLst.isDirectory()) {
    skippedSymlinks.push(pluginRoot);
    remaining.push({ rel: ".", reason: "root_symlink_or_not_directory" });
    return { ok: false, removed, skippedSymlinks, remaining };
  }

  let realRoot;
  try {
    realRoot = fs.realpathSync(pluginRoot);
  } catch (err) {
    remaining.push({ rel: ".", reason: err instanceof Error ? err.message : String(err) });
    return { ok: false, removed, skippedSymlinks, remaining };
  }

  if (requireInstalledPluginDir && !isInstalledPluginDir(realRoot)) {
    return { ok: true, removed, skippedSymlinks, remaining };
  }
  if (fs.existsSync(path.join(realRoot, ".git"))) {
    return { ok: true, removed, skippedSymlinks, remaining };
  }
  if (disallowRealpath) {
    let realDisallow = path.resolve(disallowRealpath);
    try {
      realDisallow = fs.realpathSync(disallowRealpath);
    } catch {
      // keep resolved
    }
    if (isSameOrNestedPath(realRoot, realDisallow)) {
      remaining.push({ rel: ".", reason: "root_aliases_source_repo" });
      return { ok: false, removed, skippedSymlinks, remaining };
    }
  }

  for (const rel of OBSOLETE_LEGACY_INSTALLED_PATHS) {
    const inspected = inspectPathNoSymlinkSegments(realRoot, rel);
    if (inspected.status === "missing") continue;
    if (inspected.status === "symlink") {
      skippedSymlinks.push(inspected.path);
      remaining.push({ rel, reason: "symlink_redirect" });
      continue;
    }
    if (inspected.status !== "ok") {
      remaining.push({ rel, reason: inspected.error || "inspect_failed" });
      continue;
    }
    try {
      fs.rmSync(inspected.fullPath, { recursive: true, force: true });
      removed.push(rel);
    } catch (err) {
      if (!err || err.code !== "ENOENT") {
        remaining.push({ rel, reason: err instanceof Error ? err.message : String(err) });
      }
    }
  }

  // Prune obsolete unbundled .mjs files directly inside sidecars/file_preview/lib/ (preserve lib/scripts/)
  const libCheck = inspectPathNoSymlinkSegments(realRoot, "sidecars/file_preview/lib");
  if (libCheck.status === "symlink") {
    skippedSymlinks.push(libCheck.path);
    remaining.push({ rel: "sidecars/file_preview/lib", reason: "symlink_redirect" });
  } else if (libCheck.status === "error") {
    remaining.push({ rel: "sidecars/file_preview/lib", reason: libCheck.error || "inspect_failed" });
  } else if (libCheck.status === "ok" && libCheck.stat.isDirectory()) {
    let entries = [];
    try {
      entries = fs.readdirSync(libCheck.fullPath);
    } catch (err) {
      remaining.push({
        rel: "sidecars/file_preview/lib",
        reason: err instanceof Error ? err.message : String(err),
      });
    }
    for (const entry of entries) {
      if (!entry.toLowerCase().endsWith(".mjs")) continue;
      const relEntry = `sidecars/file_preview/lib/${entry}`;
      const entryCheck = inspectPathNoSymlinkSegments(realRoot, relEntry);
      if (entryCheck.status === "missing") continue;
      if (entryCheck.status === "symlink") {
        skippedSymlinks.push(entryCheck.path);
        remaining.push({ rel: relEntry, reason: "symlink_redirect" });
        continue;
      }
      if (entryCheck.status !== "ok") {
        remaining.push({ rel: relEntry, reason: entryCheck.error || "inspect_failed" });
        continue;
      }
      if (!entryCheck.stat.isFile()) continue;
      try {
        fs.unlinkSync(entryCheck.fullPath);
        removed.push(relEntry);
      } catch (err) {
        if (!err || err.code !== "ENOENT") {
          remaining.push({ rel: relEntry, reason: err instanceof Error ? err.message : String(err) });
        }
      }
    }
  }

  return { ok: remaining.length === 0, removed, skippedSymlinks, remaining };
}

const runtimeState = {
  checkingPromise: null,
  updatingPromise: null,
  updatingIsAuto: false,
  isChecking: false,
  isUpdating: false,
  lastAttemptMs: 0,
  lastCheckOk: null,
  lastAutoFailureAtMs: 0,
  lastAutoPermanentSkipVer: null,
  lastResult: null,
  lastError: null,
};

const SEMVER_RE =
  /^v?(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:-((?:0|[1-9]\d*|\d*[A-Za-z-][0-9A-Za-z-]*)(?:\.(?:0|[1-9]\d*|\d*[A-Za-z-][0-9A-Za-z-]*))*))?(?:\+([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?$/;

export function isValidSemver(v) {
  return SEMVER_RE.test(String(v || "").trim());
}

export function normalizeSemver(v) {
  const s = String(v || "").trim().replace(/^v/i, "");
  return SEMVER_RE.test(s) ? s : "";
}

// Standards-compliant SemVer 2.0 comparison (ignores +build metadata, handles hyphens & numeric ids in prerelease)
export function compareSemver(a, b) {
  const sa = normalizeSemver(a);
  const sb = normalizeSemver(b);
  if (!sa || !sb) return 0;
  const ma = sa.match(SEMVER_RE);
  const mb = sb.match(SEMVER_RE);
  if (!ma || !mb) return 0;

  for (let i = 1; i <= 3; i++) {
    const na = Number(ma[i]);
    const nb = Number(mb[i]);
    if (na !== nb) return na > nb ? 1 : -1;
  }
  const aPre = ma[4] || "";
  const bPre = mb[4] || "";
  if (!aPre && bPre) return 1;
  if (aPre && !bPre) return -1;
  if (aPre === bPre) return 0;

  const aIds = aPre.split(".");
  const bIds = bPre.split(".");
  const maxLen = Math.max(aIds.length, bIds.length);
  for (let i = 0; i < maxLen; i++) {
    if (i >= aIds.length) return -1;
    if (i >= bIds.length) return 1;
    const ai = aIds[i];
    const bi = bIds[i];
    if (ai === bi) continue;
    const aNum = /^(?:0|[1-9]\d*)$/.test(ai);
    const bNum = /^(?:0|[1-9]\d*)$/.test(bi);
    if (aNum && bNum) return Number(ai) > Number(bi) ? 1 : -1;
    if (aNum && !bNum) return -1;
    if (!aNum && bNum) return 1;
    return ai > bi ? 1 : -1;
  }
  return 0;
}

export function resolvePluginRoot(startDir = __dirname) {
  let cur = path.resolve(startDir);
  for (let i = 0; i < 8; i++) {
    const manifest = path.join(cur, "plugin.json");
    if (fs.existsSync(manifest)) {
      try {
        const parsed = JSON.parse(fs.readFileSync(manifest, "utf8"));
        if (parsed && parsed.name === "rich-preview") {
          return cur;
        }
      } catch {
        // continue walking
      }
    }
    const parent = path.dirname(cur);
    if (parent === cur) break;
    cur = parent;
  }
  const installed = path.join(os.homedir(), ".gemini", "config", "plugins", "rich-preview");
  if (fs.existsSync(path.join(installed, "plugin.json"))) {
    return installed;
  }
  return path.resolve(startDir, "..", "..", "..");
}

export function isInstalledPluginDir(pluginRoot) {
  const norm = String(pluginRoot || "").replace(/\\/g, "/").toLowerCase();
  return norm.includes("/.gemini/config/plugins/");
}

export function readInstalledManifest(pluginRoot = resolvePluginRoot()) {
  try {
    return JSON.parse(fs.readFileSync(path.join(pluginRoot, "plugin.json"), "utf8"));
  } catch {
    return null;
  }
}

export function readInstalledVersion(pluginRoot = resolvePluginRoot()) {
  const manifest = readInstalledManifest(pluginRoot);
  return normalizeSemver(manifest?.version) || "0.0.0";
}

function runExecFile(cmd, args, opts = {}) {
  return new Promise((resolve, reject) => {
    execFile(cmd, args, { windowsHide: true, timeout: 30000, ...opts }, (err, stdout, stderr) => {
      if (err) {
        const detail = String(stderr || stdout || err.message || "").trim();
        reject(new Error(detail || err.message));
        return;
      }
      resolve({ stdout: String(stdout || ""), stderr: String(stderr || "") });
    });
  });
}

export function assertAllowedDownloadUrl(rawUrl) {
  let u;
  try {
    u = new URL(rawUrl);
  } catch {
    throw new Error("无效的更新下载地址。");
  }
  if (u.protocol !== "https:" || !ALLOWED_DOWNLOAD_HOSTS.has(u.hostname.toLowerCase())) {
    throw new Error(`安全策略拒绝从非官方域名下载更新：${u.hostname}`);
  }
  return u.toString();
}

function isOfficialGitRemoteUrl(rawUrl) {
  const trimmed = String(rawUrl || "").trim();
  const escaped = OFFICIAL_GITHUB_REPO.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return (
    new RegExp(`^https://github\\.com/${escaped}(?:\\.git)?/?$`, "i").test(trimmed) ||
    new RegExp(`^git@github\\.com:${escaped}(?:\\.git)?/?$`, "i").test(trimmed) ||
    new RegExp(`^ssh://git@github\\.com/${escaped}(?:\\.git)?/?$`, "i").test(trimmed)
  );
}

// Hop-by-hop redirect-checked + streaming-size-bounded download
async function downloadBoundedAllowedZip(initialUrl, userAgent, fetchImpl) {
  let currentUrl = assertAllowedDownloadUrl(initialUrl);
  let res = null;

  for (let hop = 0; hop <= MAX_REDIRECT_HOPS; hop++) {
    res = await fetchImpl(currentUrl, {
      method: "GET",
      redirect: "manual",
      headers: { "User-Agent": userAgent },
      signal: AbortSignal.timeout(45000),
    });

    if (res.status >= 300 && res.status < 400) {
      const loc = res.headers?.get?.("location");
      if (!loc) throw new Error(`重定向响应缺少 Location (HTTP ${res.status})`);
      if (hop === MAX_REDIRECT_HOPS) throw new Error("更新包下载重定向次数过多。");
      currentUrl = assertAllowedDownloadUrl(new URL(loc, currentUrl).toString());
      continue;
    }
    break;
  }

  if (!res || !res.ok) {
    throw new Error(`下载更新包失败 (HTTP ${res?.status || "network"})`);
  }
  // If a custom mock/runtime followed redirects internally, verify final res.url too
  if (res.url) assertAllowedDownloadUrl(res.url);

  const declaredLen = Number(res.headers?.get?.("content-length") || 0);
  if (Number.isFinite(declaredLen) && declaredLen > MAX_ZIP_BYTES) {
    throw new Error("更新包体积超过安全上限。");
  }

  let buf;
  if (res.body && typeof res.body.getReader === "function") {
    const reader = res.body.getReader();
    const chunks = [];
    let total = 0;
    while (true) {
      const { done, value } = await reader.read();
      if (done) break;
      total += value.byteLength;
      if (total > MAX_ZIP_BYTES) {
        try {
          await reader.cancel();
        } catch {
          // ignore
        }
        throw new Error("更新包流式体积超过安全上限。");
      }
      chunks.push(Buffer.from(value.buffer, value.byteOffset, value.byteLength));
    }
    buf = Buffer.concat(chunks, total);
  } else {
    buf = Buffer.from(await res.arrayBuffer());
  }

  if (buf.length < 4096 || buf.length > MAX_ZIP_BYTES || buf[0] !== 0x50 || buf[1] !== 0x4b) {
    throw new Error("下载的更新包格式或体积校验未通过。");
  }
  return buf;
}

let _crcTable = null;
function crc32Buffer(buf) {
  if (typeof zlib.crc32 === "function") {
    return zlib.crc32(buf) >>> 0;
  }
  if (!_crcTable) {
    _crcTable = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      _crcTable[i] = c >>> 0;
    }
  }
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = _crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

// Pure-Node (zero external deps) safe ZIP extraction via node:zlib:
// blocks ZipSlip, symlinks/special files, file-count bombs, decompression bombs (maxOutputLength), and CRC mismatches.
export async function safeExtractZipBuffer(zipInput, extractDir) {
  const zipBuf = Buffer.isBuffer(zipInput) ? zipInput : Buffer.from(zipInput);
  if (zipBuf.length < 22) {
    throw new Error("更新包文件过小，不是有效的 ZIP 压缩包。");
  }

  // Locate End of Central Directory (EOCD) from the tail (supports up to 64KB comment, e.g. GitHub SHA comment)
  const minEocd = Math.max(0, zipBuf.length - 65557);
  let eocdOffset = -1;
  for (let i = zipBuf.length - 22; i >= minEocd; i--) {
    if (zipBuf.readUInt32LE(i) === 0x06054b50) {
      const commentLen = zipBuf.readUInt16LE(i + 20);
      if (i + 22 + commentLen === zipBuf.length) {
        eocdOffset = i;
        break;
      }
    }
  }
  if (eocdOffset < 0) {
    throw new Error("更新包缺少 ZIP 中央目录结束标记（EOCD）。");
  }

  const diskNum = zipBuf.readUInt16LE(eocdOffset + 4);
  const cdDiskNum = zipBuf.readUInt16LE(eocdOffset + 6);
  const entryCountDisk = zipBuf.readUInt16LE(eocdOffset + 8);
  const entryCountTotal = zipBuf.readUInt16LE(eocdOffset + 10);
  const cdSize = zipBuf.readUInt32LE(eocdOffset + 12);
  const cdOffset = zipBuf.readUInt32LE(eocdOffset + 16);

  if (diskNum !== 0 || cdDiskNum !== 0 || entryCountDisk !== entryCountTotal) {
    throw new Error("不支持分卷 ZIP 更新包。");
  }
  if (entryCountTotal === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    throw new Error("不支持 ZIP64 格式更新包。");
  }
  if (cdOffset + cdSize > eocdOffset) {
    throw new Error("更新包中央目录偏移校验失败。");
  }
  if (entryCountTotal > MAX_UNPACKED_FILES * 2) {
    throw new Error("更新包条目数量超过安全上限。");
  }

  const absExtract = path.resolve(extractDir);
  fs.mkdirSync(absExtract, { recursive: true });
  const realExtract = fs.realpathSync(absExtract);

  // Phase 1: Parse and validate the ENTIRE Central Directory BEFORE creating or writing any file!
  const cdEnd = cdOffset + cdSize;
  let pos = cdOffset;
  let fileCount = 0;
  let declaredTotalBytes = 0;
  const parsedEntries = [];
  const seenLowerPaths = new Map(); // normalized lowercase path -> "dir" | "file"

  for (let idx = 0; idx < entryCountTotal; idx++) {
    if (pos + 46 > cdEnd || zipBuf.readUInt32LE(pos) !== 0x02014b50) {
      throw new Error("更新包中央目录结构损坏。");
    }

    const versionMadeBy = zipBuf.readUInt16LE(pos + 4);
    const flags = zipBuf.readUInt16LE(pos + 8);
    const method = zipBuf.readUInt16LE(pos + 10);
    const expectedCrc = zipBuf.readUInt32LE(pos + 16);
    const compSize = zipBuf.readUInt32LE(pos + 20);
    const uncompSize = zipBuf.readUInt32LE(pos + 24);
    const nameLen = zipBuf.readUInt16LE(pos + 28);
    const extraLen = zipBuf.readUInt16LE(pos + 30);
    const commentLen = zipBuf.readUInt16LE(pos + 32);
    const extAttrs = zipBuf.readUInt32LE(pos + 38);
    const localOffset = zipBuf.readUInt32LE(pos + 42);

    if ((flags & 0x1) !== 0) {
      throw new Error("不支持加密 ZIP 更新包。");
    }
    if (compSize === 0xffffffff || uncompSize === 0xffffffff || localOffset === 0xffffffff) {
      throw new Error("不支持 ZIP64 条目。");
    }
    if (pos + 46 + nameLen + extraLen + commentLen > cdEnd) {
      throw new Error("更新包中央目录条目越界。");
    }

    const rawEntryName = zipBuf.subarray(pos + 46, pos + 46 + nameLen).toString("utf8");
    pos += 46 + nameLen + extraLen + commentLen;

    const hostOs = versionMadeBy >>> 8;
    const unixMode = extAttrs >>> 16;
    const fileType = (unixMode >>> 12) & 0xf;
    // Reject POSIX symlinks (0xa), FIFOs (0x1), char/block devices (0x2, 0x6), and sockets (0xc)
    if (fileType === 0xa || fileType === 0x1 || fileType === 0x2 || fileType === 0x6 || fileType === 0xc) {
      throw new Error(`安全策略拒绝更新包中的符号链接或特殊文件：${rawEntryName}`);
    }
    // Reject Windows NTFS reparse point attribute (0x400)
    if ((hostOs === 0 || hostOs === 10 || hostOs === 11 || hostOs === 14) && (extAttrs & 0x400) !== 0) {
      throw new Error(`安全策略拒绝更新包中的重解析点：${rawEntryName}`);
    }

    const entryName = rawEntryName.replace(/\\/g, "/");
    if (
      !entryName ||
      /[\x00-\x1f]/.test(entryName) ||
      entryName.startsWith("/") ||
      entryName.includes(":")
    ) {
      throw new Error(`更新包包含非法路径或字符：${entryName}`);
    }
    const rawParts = entryName.split("/");
    const trailingSlash = entryName.endsWith("/");
    const parts = trailingSlash ? rawParts.slice(0, -1) : rawParts;
    if (parts.length === 0 || parts.some((p) => !p || p === "." || p === "..")) {
      throw new Error(`更新包包含越界或空段路径（ZipSlip）：${entryName}`);
    }
    for (const seg of parts) {
      if (/[<>:"|?*]/.test(seg) || seg.endsWith(".") || seg.endsWith(" ")) {
        throw new Error(`更新包包含非法 Windows 路径段：${entryName}`);
      }
      const baseSeg = seg.split(".")[0].toLowerCase();
      if (WINDOWS_RESERVED_BASENAMES.has(baseSeg)) {
        throw new Error(`更新包包含 Windows 保留设备名：${entryName}`);
      }
    }

    const destPath = path.resolve(realExtract, ...parts);
    const relCheck = path.relative(realExtract, destPath);
    if (!relCheck || relCheck.startsWith("..") || path.isAbsolute(relCheck)) {
      throw new Error(`更新包解压路径越界：${entryName}`);
    }

    const isDir = trailingSlash || fileType === 0x4;
    const normLower = parts.join("/").toLowerCase();
    const prevKind = seenLowerPaths.get(normLower);
    if (prevKind) {
      // Reject duplicate files, case-colliding paths, and file/dir conflicts
      if (!isDir || prevKind !== "dir") {
        throw new Error(`更新包包含重复或大小写冲突条目：${entryName}`);
      }
    } else {
      seenLowerPaths.set(normLower, isDir ? "dir" : "file");
    }

    // Ensure no ancestor path segment is already registered as a file
    for (let d = 1; d < parts.length; d++) {
      const anc = parts.slice(0, d).join("/").toLowerCase();
      const ancKind = seenLowerPaths.get(anc);
      if (ancKind === "file") {
        throw new Error(`更新包存在文件与目录路径冲突：${entryName}`);
      }
      if (!ancKind) seenLowerPaths.set(anc, "dir");
    }

    if (!isDir) {
      fileCount++;
      if (fileCount > MAX_UNPACKED_FILES) {
        throw new Error("更新包文件数量超过安全上限。");
      }
      declaredTotalBytes += uncompSize;
      if (declaredTotalBytes > MAX_UNPACKED_BYTES) {
        throw new Error("更新包解压体积超过安全上限。");
      }
      if (method !== 0 && method !== 8) {
        throw new Error(`更新包包含不支持的压缩方式 (${method})：${entryName}`);
      }
      if (localOffset + 30 > cdOffset || zipBuf.readUInt32LE(localOffset) !== 0x04034b50) {
        throw new Error(`更新包本地文件头损坏：${entryName}`);
      }
    }

    parsedEntries.push({
      entryName,
      destPath,
      isDir,
      method,
      expectedCrc,
      compSize,
      uncompSize,
      localOffset,
    });
  }

  // Phase 2: Extract validated entries into the clean staging directory using exclusive file creation
  let totalBytes = 0;
  for (const item of parsedEntries) {
    if (item.isDir) {
      fs.mkdirSync(item.destPath, { recursive: true });
      continue;
    }

    const localNameLen = zipBuf.readUInt16LE(item.localOffset + 26);
    const localExtraLen = zipBuf.readUInt16LE(item.localOffset + 28);
    const dataStart = item.localOffset + 30 + localNameLen + localExtraLen;
    const dataEnd = dataStart + item.compSize;
    if (dataEnd > cdOffset) {
      throw new Error(`更新包条目数据越界：${item.entryName}`);
    }

    const compressed = zipBuf.subarray(dataStart, dataEnd);
    const remaining = MAX_UNPACKED_BYTES - totalBytes;
    let content;
    if (item.method === 0) {
      if (item.compSize !== item.uncompSize || item.compSize > remaining) {
        throw new Error(`更新包未压缩条目体积异常：${item.entryName}`);
      }
      content = compressed;
    } else {
      try {
        // Node zlib requires maxOutputLength >= 1; for valid empty DEFLATE entries (uncompSize === 0), pass 1 then verify length === 0
        const maxOut = Math.max(1, Math.min(remaining, Math.max(1, item.uncompSize)));
        content = zlib.inflateRawSync(compressed, { maxOutputLength: maxOut });
      } catch (err) {
        throw new Error(
          `更新包解压失败或超出体积上限（${item.entryName}）：${err instanceof Error ? err.message : String(err)}`
        );
      }
    }

    if (content.length !== item.uncompSize) {
      throw new Error(`更新包条目解压长度不一致：${item.entryName}`);
    }
    if (crc32Buffer(content) !== item.expectedCrc) {
      throw new Error(`更新包条目 CRC32 校验失败：${item.entryName}`);
    }

    totalBytes += content.length;
    if (totalBytes > MAX_UNPACKED_BYTES) {
      throw new Error("更新包解压体积超过安全上限。");
    }

    const parentDir = path.dirname(item.destPath);
    fs.mkdirSync(parentDir, { recursive: true });
    const realParent = fs.realpathSync(parentDir);
    const relParent = path.relative(realExtract, realParent);
    if (relParent.startsWith("..") || path.isAbsolute(relParent)) {
      throw new Error(`更新包父目录实际路径越界：${item.entryName}`);
    }
    fs.writeFileSync(item.destPath, content, { flag: "wx" });
  }
}

// Reject symlinks/reparse points on BOTH source and destination, recording created entries for clean rollback
function copyFilteredSafe(src, dest, createdPaths = null) {
  const lst = fs.lstatSync(src);
  if (lst.isSymbolicLink()) {
    throw new Error(`安全策略拒绝复制符号链接：${src}`);
  }
  if (fs.existsSync(dest)) {
    const dstStat = fs.lstatSync(dest);
    if (dstStat.isSymbolicLink()) {
      throw new Error(`安全策略拒绝向符号链接目标写入：${dest}`);
    }
  }
  if (lst.isDirectory()) {
    const existed = fs.existsSync(dest);
    fs.mkdirSync(dest, { recursive: true });
    if (!existed && createdPaths) createdPaths.push(dest);
    for (const entry of fs.readdirSync(src)) {
      if (SKIP_COPY_NAMES.has(entry) || entry.startsWith(".update-staging-")) continue;
      copyFilteredSafe(path.join(src, entry), path.join(dest, entry), createdPaths);
    }
  } else if (lst.isFile()) {
    const existed = fs.existsSync(dest);
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.copyFileSync(src, dest);
    if (!existed && createdPaths) createdPaths.push(dest);
  }
}

function pruneExtraneousInDir(targetDir, referenceDir) {
  if (!fs.existsSync(targetDir) || !fs.existsSync(referenceDir)) return;
  for (const entry of fs.readdirSync(targetDir)) {
    if (SKIP_COPY_NAMES.has(entry) || entry.startsWith(".update-staging-")) continue;
    const tChild = path.join(targetDir, entry);
    const rChild = path.join(referenceDir, entry);
    if (!fs.existsSync(rChild)) {
      fs.rmSync(tChild, { recursive: true, force: true });
    } else if (fs.lstatSync(tChild).isDirectory() && fs.lstatSync(rChild).isDirectory()) {
      pruneExtraneousInDir(tChild, rChild);
    }
  }
}

// Strict regular-file contract check (rejects missing paths, directories, and symlinks occupying required paths!)
export function assertRequiredRegularFiles(rootDir) {
  const invalid = [];
  for (const rel of REQUIRED_BUNDLE_FILES) {
    const full = path.join(rootDir, rel);
    try {
      const st = fs.lstatSync(full);
      if (!st.isFile() || st.isSymbolicLink()) {
        invalid.push(`${rel} (非普通文件)`);
      }
    } catch {
      invalid.push(rel);
    }
  }
  if (invalid.length > 0) {
    throw new Error(`更新包缺少或损坏核心运行文件（${invalid.slice(0, 3).join(", ")}），已中止安装。`);
  }
}

// Isolate recovery journal per normalized pluginRoot so two install directories sharing dataDir never overwrite each other!
export function getRecoveryJournalPath(pluginRoot = resolvePluginRoot()) {
  const { dataDir } = getDataPaths();
  const rootHash = crypto
    .createHash("sha256")
    .update(path.resolve(pluginRoot).toLowerCase())
    .digest("hex")
    .slice(0, 16);
  return path.join(dataDir, `update-recovery-${rootHash}.json`);
}

function writeRecoveryJournal(record, pluginRoot) {
  const jp = getRecoveryJournalPath(pluginRoot || record?.pluginRoot);
  fs.mkdirSync(path.dirname(jp), { recursive: true });
  const tmp = `${jp}.${process.pid}.${crypto.randomBytes(6).toString("hex")}.tmp`;
  let fd = null;
  try {
    fd = fs.openSync(tmp, "wx", 0o600);
    fs.writeFileSync(fd, JSON.stringify(record, null, 2), "utf8");
    try {
      fs.fsyncSync(fd);
    } catch {
      // fsync may be unsupported on some virtual filesystems
    }
    fs.closeSync(fd);
    fd = null;
    fs.renameSync(tmp, jp);
  } catch (err) {
    if (fd !== null) {
      try {
        fs.closeSync(fd);
      } catch {
        // ignore
      }
    }
    try {
      fs.unlinkSync(tmp);
    } catch {
      // ignore
    }
    throw err;
  }
}

// Recover from an interrupted mid-write ZIP update BEFORE taking any new backup or installing!
export function recoverInterruptedUpdateIfNeeded(pluginRoot = resolvePluginRoot()) {
  const jp = getRecoveryJournalPath(pluginRoot);
  if (!fs.existsSync(jp)) return { recovered: false };
  let journal;
  try {
    journal = JSON.parse(fs.readFileSync(jp, "utf8"));
  } catch {
    return { recovered: false };
  }
  if (!journal) return { recovered: false };
  // If a prior update already committed cleanly and only deferred cleanup, retry legacy cleanup & remove staging/journal without rolling back!
  if (journal.status === "committed") {
    let legacyPending = false;
    if (journal.legacyCleanupPending) {
      const cleanup = pruneLegacyPreBundleArtifacts(pluginRoot);
      legacyPending = cleanup.remaining.length > 0;
    }
    let stagingStillExists = false;
    if (journal.stagingDir && fs.existsSync(journal.stagingDir)) {
      try {
        fs.rmSync(journal.stagingDir, { recursive: true, force: true });
      } catch {
        stagingStillExists = true;
      }
    }
    if (!legacyPending && !stagingStillExists) {
      try {
        fs.unlinkSync(jp);
      } catch {
        // keep trying on next run
      }
    }
    return { recovered: false, legacyCleanupPending: legacyPending };
  }
  if (journal.status !== "in_progress") return { recovered: false };
  if (
    journal.pluginRoot &&
    path.resolve(journal.pluginRoot).toLowerCase() !== path.resolve(pluginRoot).toLowerCase()
  ) {
    return { recovered: false };
  }
  const backupDir = journal.backupDir;
  if (!backupDir || !fs.existsSync(backupDir)) {
    throw new Error(
      `检测到上次中断的插件更新记录（${jp}），但备份目录不存在，请重新安装插件以恢复完整状态。`
    );
  }
  const rollbackErrors = [];
  if (Array.isArray(journal.createdPaths)) {
    for (let i = journal.createdPaths.length - 1; i >= 0; i--) {
      try {
        fs.rmSync(journal.createdPaths[i], { recursive: true, force: true });
      } catch (e) {
        rollbackErrors.push(e instanceof Error ? e.message : String(e));
      }
    }
  }
  // Remove any top-level runtime item that did NOT exist before the interrupted update started
  if (Array.isArray(journal.preExistingItems)) {
    const preSet = new Set(journal.preExistingItems);
    for (const rel of RUNTIME_COPY_ITEMS) {
      if (!preSet.has(rel)) {
        const dst = path.join(pluginRoot, rel);
        if (fs.existsSync(dst)) {
          try {
            fs.rmSync(dst, { recursive: true, force: true });
          } catch (e) {
            rollbackErrors.push(e instanceof Error ? e.message : String(e));
          }
        }
      }
    }
  }
  for (const rel of RUNTIME_COPY_ITEMS) {
    const bak = path.join(backupDir, rel);
    const dst = path.join(pluginRoot, rel);
    if (fs.existsSync(bak)) {
      try {
        copyFilteredSafe(bak, dst);
        if (fs.lstatSync(bak).isDirectory() && fs.existsSync(dst)) {
          pruneExtraneousInDir(dst, bak);
        }
      } catch (e) {
        rollbackErrors.push(e instanceof Error ? e.message : String(e));
      }
    }
  }
  if (rollbackErrors.length > 0) {
    throw new Error(
      `尝试从上次中断更新的备份 (${backupDir}) 恢复失败：${rollbackErrors.slice(0, 2).join("; ")}`
    );
  }
  // ONLY remove backup/staging AFTER the recovery journal itself is cleanly removed!
  fs.unlinkSync(jp);
  if (journal.stagingDir && fs.existsSync(journal.stagingDir)) {
    try {
      fs.rmSync(journal.stagingDir, { recursive: true, force: true });
    } catch {
      // ignore
    }
  }
  return { recovered: true, restoredVersion: readInstalledVersion(pluginRoot) };
}

function locateExtractedPluginRoot(extractDir) {
  if (fs.existsSync(path.join(extractDir, "plugin.json"))) return extractDir;
  try {
    for (const name of fs.readdirSync(extractDir)) {
      const sub = path.join(extractDir, name);
      if (fs.existsSync(path.join(sub, "plugin.json"))) return sub;
    }
  } catch {
    // ignore
  }
  return null;
}

// Syntax check that works reliably under BOTH plain node.exe and Antigravity Electron host
async function verifyExtractedBundleSyntax(rootDir) {
  const checks = [
    path.join(rootDir, "mcp", "dist", "server.mjs"),
    path.join(rootDir, "sidecars", "file_preview", "dist", "main.mjs"),
    path.join(rootDir, "sidecars", "file_preview", "ui", "app.js"),
  ];
  for (const file of checks) {
    if (!fs.existsSync(file)) {
      throw new Error(`缺少必需运行文件：${path.relative(rootDir, file)}`);
    }
  }

  // Prefer standalone `node` if available; fall back to process.execPath with ELECTRON_RUN_AS_NODE=1
  const isElectron = Boolean(process.versions?.electron);
  const runNodeCheck = async (file) => {
    if (!isElectron) {
      await runExecFile(process.execPath, ["--check", file], { timeout: 15000 });
      return;
    }
    try {
      await runExecFile("node", ["--check", file], { timeout: 15000 });
    } catch {
      await runExecFile(process.execPath, ["--check", file], {
        timeout: 15000,
        env: { ...process.env, ELECTRON_RUN_AS_NODE: "1" },
      });
    }
  };

  for (const file of checks) {
    await runNodeCheck(file);
  }
}

export async function triggerHostMcpRefresh() {
  const lsAddr = process.env.ANTIGRAVITY_LS_ADDRESS;
  const csrf = process.env.ANTIGRAVITY_CSRF_TOKEN;
  if (!lsAddr || !csrf || lsAddr === "test.invalid") return false;
  const url = `http://${lsAddr}/exa.language_server_pb.LanguageServerService/RefreshMcpServers`;
  try {
    const res = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-Codeium-Csrf-Token": csrf,
      },
      body: "{}",
      signal: AbortSignal.timeout(4000),
    });
    return res.ok;
  } catch {
    return false;
  }
}

export function getUpdateStateSnapshot(pluginRoot = resolvePluginRoot()) {
  const state = readState();
  const currentVersion = readInstalledVersion(pluginRoot);
  const info = state.updateInfo || {};
  const latestVersion = normalizeSemver(info.latestVersion) || currentVersion;
  const updateAvailable = compareSemver(latestVersion, currentVersion) > 0;
  const hasGit = fs.existsSync(path.join(pluginRoot, ".git"));
  const installed = isInstalledPluginDir(pluginRoot);
  const lastErr = runtimeState.lastError || info.lastError || null;
  const checkFailed = runtimeState.lastCheckOk === false || Boolean(lastErr);
  return {
    ok: !checkFailed,
    currentVersion,
    latestVersion,
    releaseTag: info.releaseTag || (latestVersion ? `v${latestVersion}` : ""),
    updateAvailable,
    releaseUrl: info.releaseUrl || `https://github.com/${OFFICIAL_GITHUB_REPO}/releases`,
    releaseNotes: info.releaseNotes || "",
    downloadUrl: info.downloadUrl || "",
    checkedAt: info.checkedAt || null,
    lastUpdatedAt: info.lastUpdatedAt || null,
    autoUpdate: state.settings?.autoUpdate !== false,
    installMode: hasGit ? "git" : "zip",
    isInstalledPluginDir: installed,
    canAutoUpdate: installed,
    isChecking: runtimeState.isChecking,
    isUpdating: runtimeState.isUpdating,
    lastResult: runtimeState.lastResult,
    lastError: lastErr,
    ...(checkFailed && lastErr ? { error: lastErr } : {}),
  };
}

export async function checkForUpdates({
  force = false,
  pluginRoot = resolvePluginRoot(),
  fetchImpl = globalThis.fetch,
} = {}) {
  if (runtimeState.checkingPromise) return runtimeState.checkingPromise;

  const state = readState();
  const prevInfo = state.updateInfo || {};
  const now = Date.now();
  const lastCheckedMs = prevInfo.checkedAt ? Date.parse(prevInfo.checkedAt) : 0;

  if (!force) {
    // Only reuse TTL cache if the last check actually succeeded!
    if (
      runtimeState.lastCheckOk !== false &&
      !prevInfo.lastError &&
      lastCheckedMs > 0 &&
      now - lastCheckedMs < AUTO_CHECK_TTL_MS &&
      prevInfo.latestVersion
    ) {
      return getUpdateStateSnapshot(pluginRoot);
    }
    if (runtimeState.lastAttemptMs > 0 && now - runtimeState.lastAttemptMs < RETRY_COOLDOWN_MS) {
      const snap = getUpdateStateSnapshot(pluginRoot);
      // Never convert a failed check into ok: true during cooldown
      return runtimeState.lastCheckOk === false ? { ...snap, ok: false, error: snap.lastError || "检查更新处于失败冷却期。" } : snap;
    }
  }

  const checkJob = (async () => {
    runtimeState.isChecking = true;
    runtimeState.lastAttemptMs = Date.now();
    runtimeState.lastError = null;
    const currentVersion = readInstalledVersion(pluginRoot);

    try {
      if (typeof fetchImpl !== "function") {
        throw new Error("当前运行环境不支持网络请求。");
      }

      let latestVersion = "";
      let releaseTag = "";
      let releaseUrl = `https://github.com/${OFFICIAL_GITHUB_REPO}/releases`;
      let releaseNotes = "";
      let downloadUrl = "";

      // 1. Primary: GitHub Releases API (preserves exact release tag_name verbatim)
      try {
        const res = await fetchImpl(RELEASE_API_URL, {
          method: "GET",
          headers: {
            Accept: "application/vnd.github+json",
            "User-Agent": `antigravity-rich-preview/${currentVersion}`,
          },
          signal: AbortSignal.timeout(8000),
        });
        if (res.ok) {
          const data = await res.json();
          const rawTag = String(data?.tag_name || "").trim();
          const tagVer = normalizeSemver(rawTag || data?.name);
          if (tagVer) {
            latestVersion = tagVer;
            releaseTag = rawTag || `v${tagVer}`;
            releaseUrl = data?.html_url || `${releaseUrl}/tag/${encodeURIComponent(releaseTag)}`;
            releaseNotes = String(data?.body || "").slice(0, 1200);
            downloadUrl = `https://codeload.github.com/${OFFICIAL_GITHUB_REPO}/zip/refs/tags/${encodeURIComponent(releaseTag)}`;
          }
        }
      } catch {
        // fall back to raw plugin.json below
      }

      // 2. Fallback: raw main/plugin.json (still binds download strictly to its immutable vX.Y.Z tag!)
      if (!latestVersion) {
        const res = await fetchImpl(`${RAW_MANIFEST_URL}?_t=${Date.now()}`, {
          method: "GET",
          headers: {
            "User-Agent": `antigravity-rich-preview/${currentVersion}`,
            "Cache-Control": "no-cache",
          },
          signal: AbortSignal.timeout(8000),
        });
        if (!res.ok) {
          throw new Error(`检查更新失败 (HTTP ${res.status})`);
        }
        const manifest = await res.json();
        const ver = normalizeSemver(manifest?.version);
        if (!ver) throw new Error("远端 plugin.json 版本号格式无效。");
        latestVersion = ver;
        releaseTag = `v${ver}`;
        releaseUrl = `https://github.com/${OFFICIAL_GITHUB_REPO}/releases/tag/${encodeURIComponent(releaseTag)}`;
        downloadUrl = `https://codeload.github.com/${OFFICIAL_GITHUB_REPO}/zip/refs/tags/${encodeURIComponent(releaseTag)}`;
      }

      runtimeState.lastCheckOk = true;
      saveUpdateInfo({
        checkedAt: new Date().toISOString(),
        latestVersion,
        releaseTag,
        releaseUrl,
        releaseNotes,
        downloadUrl,
        lastError: null,
      });

      return getUpdateStateSnapshot(pluginRoot);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      runtimeState.lastCheckOk = false;
      runtimeState.lastError = msg;
      saveUpdateInfo({
        checkedAt: prevInfo.checkedAt || null,
        lastError: msg,
      });
      return {
        ...getUpdateStateSnapshot(pluginRoot),
        ok: false,
        error: msg,
      };
    }
  })();

  runtimeState.checkingPromise = checkJob;
  checkJob.finally(() => {
    runtimeState.isChecking = false;
    if (runtimeState.checkingPromise === checkJob) {
      runtimeState.checkingPromise = null;
    }
  });
  return checkJob;
}

export async function performPluginUpdate({
  isAuto = false,
  pluginRoot = resolvePluginRoot(),
  fetchImpl = globalThis.fetch,
  scheduleRestart = null,
} = {}) {
  if (runtimeState.updatingPromise) {
    if (isAuto || !runtimeState.updatingIsAuto) return runtimeState.updatingPromise;
    await runtimeState.updatingPromise.catch(() => {});
    if (runtimeState.updatingPromise) return runtimeState.updatingPromise;
  }

  runtimeState.updatingIsAuto = Boolean(isAuto);
  const updateJob = (async () => {
    runtimeState.isUpdating = true;
    runtimeState.lastError = null;

    // Cross-process lock ensures Sidecar and MCP update_plugin never write PLUGIN_ROOT concurrently
    return withAsyncFileLock(
      "plugin-update",
      async () => {
        // Recover any previously interrupted ZIP transaction BEFORE reading installed version or backing up!
        recoverInterruptedUpdateIfNeeded(pluginRoot);
        const previousVersion = readInstalledVersion(pluginRoot);
        const installed = isInstalledPluginDir(pluginRoot);
        const hasGit = fs.existsSync(path.join(pluginRoot, ".git"));

        try {
          // Gate 0: Never silently overwrite a local development repo outside ~/.gemini/config/plugins/
          if (isAuto && !installed) {
            const res = {
              ok: false,
              skipped: true,
              permanent: true,
              reason: "dev_repo_auto_disabled",
              mode: hasGit ? "git" : "zip",
              previousVersion,
              currentVersion: previousVersion,
              message: "当前处于本地开发仓库，已跳过后台自动更新。",
              updatedAtMs: Date.now(),
            };
            runtimeState.lastResult = res;
            return res;
          }

          // Ensure fresh version check; do NOT proceed on failed check with stale cache
          const status = await checkForUpdates({ force: !isAuto, pluginRoot, fetchImpl });
          if (status.ok === false) {
            throw new Error(status.error || "无法连接更新源，已中止更新。");
          }
          const targetVersion = normalizeSemver(status.latestVersion);
          if (!targetVersion || compareSemver(targetVersion, previousVersion) <= 0) {
            const res = {
              ok: false,
              skipped: true,
              upToDate: true,
              reason: "already_up_to_date",
              mode: hasGit ? "git" : "zip",
              previousVersion,
              currentVersion: previousVersion,
              message: `当前已是最新版本 (v${previousVersion})。`,
              updatedAtMs: Date.now(),
            };
            runtimeState.lastResult = res;
            return res;
          }

          // Channel A: Git fast-forward (verified remote + pinned commit + rollback on syntax error)
          if (hasGit) {
            const remoteUrlRes = await runExecFile("git", ["-C", pluginRoot, "remote", "get-url", "origin"]);
            if (!isOfficialGitRemoteUrl(remoteUrlRes.stdout)) {
              const msg = "本地 Git origin 非官方仓库地址，已跳过自动更新。";
              const res = {
                ok: false,
                skipped: true,
                permanent: true,
                reason: "untrusted_git_remote",
                mode: "git",
                previousVersion,
                currentVersion: previousVersion,
                message: msg,
                updatedAtMs: Date.now(),
              };
              runtimeState.lastResult = res;
              if (!isAuto) runtimeState.lastError = msg;
              return res;
            }

            const stRes = await runExecFile("git", ["-C", pluginRoot, "status", "--porcelain"]);
            if (stRes.stdout.trim().length > 0) {
              const msg = "本地插件目录有未提交改动，已跳过覆盖更新。";
              const res = {
                ok: false,
                skipped: true,
                permanent: true,
                reason: "dirty_worktree",
                mode: "git",
                previousVersion,
                currentVersion: previousVersion,
                message: msg,
                updatedAtMs: Date.now(),
              };
              runtimeState.lastResult = res;
              if (!isAuto) runtimeState.lastError = msg;
              return res;
            }

            const brRes = await runExecFile("git", ["-C", pluginRoot, "rev-parse", "--abbrev-ref", "HEAD"]);
            const branch = brRes.stdout.trim();
            if (branch !== "main") {
              const msg = `当前分支为 ${branch}（非 main），已跳过自动更新。`;
              const res = {
                ok: false,
                skipped: true,
                permanent: true,
                reason: "not_on_main_branch",
                mode: "git",
                previousVersion,
                currentVersion: previousVersion,
                message: msg,
                updatedAtMs: Date.now(),
              };
              runtimeState.lastResult = res;
              if (!isAuto) runtimeState.lastError = msg;
              return res;
            }

            const prevHead = (await runExecFile("git", ["-C", pluginRoot, "rev-parse", "HEAD"])).stdout.trim();
            const targetTag = status.releaseTag || `v${targetVersion}`;
            if (!/^[0-9A-Za-z._+-]+$/.test(targetTag)) {
              throw new Error(`非法的发布标签名：${targetTag}`);
            }
            // Fetch strictly the verified release tag and resolve the FULL refs/tags/<tag> ref (never an ambiguous short ref!)
            await runExecFile("git", ["-C", pluginRoot, "fetch", "origin", `refs/tags/${targetTag}:refs/tags/${targetTag}`]);
            const pinnedCommit = (
              await runExecFile("git", ["-C", pluginRoot, "rev-parse", `refs/tags/${targetTag}^{commit}`])
            ).stdout.trim();

            const showRes = await runExecFile("git", ["-C", pluginRoot, "show", `${pinnedCommit}:plugin.json`]);
            const remoteManifest = JSON.parse(showRes.stdout || "{}");
            const remoteVer = normalizeSemver(remoteManifest?.version);
            if (remoteManifest?.name !== "rich-preview" || !remoteVer || remoteVer !== targetVersion) {
              throw new Error(
                `发布标签 ${targetTag} 中的 plugin.json 版本 (v${remoteVer || "未知"}) 与目标版本 (v${targetVersion}) 不一致，已中止更新。`
              );
            }
            if (compareSemver(remoteVer, previousVersion) <= 0) {
              const res = {
                ok: false,
                skipped: true,
                upToDate: true,
                reason: "already_up_to_date",
                mode: "git",
                previousVersion,
                currentVersion: previousVersion,
                message: `当前已是最新版本 (v${previousVersion})。`,
                updatedAtMs: Date.now(),
              };
              runtimeState.lastResult = res;
              return res;
            }

            try {
              await runExecFile("git", ["-C", pluginRoot, "merge-base", "--is-ancestor", "HEAD", pinnedCommit]);
            } catch {
              const msg = "本地分支与目标发布标签已分叉，已跳过自动更新。";
              const res = {
                ok: false,
                skipped: true,
                permanent: true,
                reason: "diverged_worktree",
                mode: "git",
                previousVersion,
                currentVersion: previousVersion,
                message: msg,
                updatedAtMs: Date.now(),
              };
              runtimeState.lastResult = res;
              if (!isAuto) runtimeState.lastError = msg;
              return res;
            }

            // Pre-validate complete runtime regular-file manifest & JS syntax in an isolated staging dir BEFORE touching live repo
            const { dataDir } = getDataPaths();
            fs.mkdirSync(dataDir, { recursive: true });
            const gitStage = fs.mkdtempSync(path.join(dataDir, ".update-git-stage-"));
            try {
              const archiveZip = path.join(gitStage, "release.zip");
              await runExecFile("git", ["-C", pluginRoot, "archive", "--format=zip", "-o", archiveZip, pinnedCommit]);
              const stageExtract = path.join(gitStage, "tree");
              await safeExtractZipBuffer(fs.readFileSync(archiveZip), stageExtract);
              assertRequiredRegularFiles(stageExtract);
              await verifyExtractedBundleSyntax(stageExtract);
            } finally {
              try {
                fs.rmSync(gitStage, { recursive: true, force: true });
              } catch {
                // ignore staging cleanup error
              }
            }

            // Re-verify branch, HEAD, and clean worktree immediately BEFORE merging so concurrent user edits are NEVER wiped!
            const curBranchBeforeMerge = (
              await runExecFile("git", ["-C", pluginRoot, "rev-parse", "--abbrev-ref", "HEAD"])
            ).stdout.trim();
            const curHeadBeforeMerge = (
              await runExecFile("git", ["-C", pluginRoot, "rev-parse", "HEAD"])
            ).stdout.trim();
            const curStatusBeforeMerge = (
              await runExecFile("git", ["-C", pluginRoot, "status", "--porcelain"])
            ).stdout.trim();
            if (curBranchBeforeMerge !== "main" || curHeadBeforeMerge !== prevHead || curStatusBeforeMerge.length > 0) {
              throw new Error("更新准备期间本地 Git 状态发生变化，已安全中止合并以保护本地改动。");
            }

            // Fast-forward strictly to the verified release commit; ONLY roll back if merge actually advanced HEAD!
            let mergedToPinned = false;
            try {
              await runExecFile("git", ["-C", pluginRoot, "merge", "--ff-only", pinnedCommit]);
              mergedToPinned = true;
              assertRequiredRegularFiles(pluginRoot);
              await verifyExtractedBundleSyntax(pluginRoot);
            } catch (applyErr) {
              if (mergedToPinned) {
                try {
                  const rbBranch = (
                    await runExecFile("git", ["-C", pluginRoot, "rev-parse", "--abbrev-ref", "HEAD"])
                  ).stdout.trim();
                  const rbHead = (
                    await runExecFile("git", ["-C", pluginRoot, "rev-parse", "HEAD"])
                  ).stdout.trim();
                  const rbDirty = (
                    await runExecFile("git", ["-C", pluginRoot, "status", "--porcelain"])
                  ).stdout.trim();
                  if (rbBranch === "main" && rbHead === pinnedCommit && rbDirty.length === 0) {
                    await runExecFile("git", ["-C", pluginRoot, "reset", "--hard", prevHead]);
                  } else {
                    throw new Error("回滚前检测到分支或工作树已变化，已中止 reset --hard 以避免误删改动。");
                  }
                } catch (rbErr) {
                  throw new Error(
                    `Git 更新失败且自动回滚到 ${prevHead} 未完成，请手动恢复：${applyErr instanceof Error ? applyErr.message : applyErr}（回滚详情：${rbErr instanceof Error ? rbErr.message : rbErr}）`
                  );
                }
              }
              throw applyErr;
            }

            const currentVersion = readInstalledVersion(pluginRoot);
            saveUpdateInfo({
              latestVersion: currentVersion,
              releaseTag: targetTag,
              lastUpdatedAt: new Date().toISOString(),
              lastError: null,
            });
            const reloadScheduled = typeof scheduleRestart === "function";
            const res = {
              ok: true,
              mode: "git",
              previousVersion,
              currentVersion,
              installed: true,
              reloadScheduled,
              restarting: reloadScheduled,
              message: reloadScheduled
                ? `已安装 v${currentVersion}，已安排面板重载…`
                : `已安装 v${currentVersion}，请重新加载插件以生效。`,
              updatedAtMs: Date.now(),
            };
            runtimeState.lastResult = res;
            if (reloadScheduled) scheduleRestart();
            return res;
          }

          // Channel B: Exact Release-Tag ZIP archive constructed strictly from OFFICIAL_GITHUB_REPO + verified tag!
          const targetTag = status.releaseTag || `v${targetVersion}`;
          if (!/^[0-9A-Za-z._+-]+$/.test(targetTag)) {
            throw new Error(`非法的发布标签名：${targetTag}`);
          }
          const encTag = encodeURIComponent(targetTag);
          const candidates = [
            `https://codeload.github.com/${OFFICIAL_GITHUB_REPO}/zip/refs/tags/${encTag}`,
            `https://github.com/${OFFICIAL_GITHUB_REPO}/archive/refs/tags/${encTag}.zip`,
          ];

          const { dataDir } = getDataPaths();
          fs.mkdirSync(dataDir, { recursive: true });
          let lastErr = null;

          for (const rawUrl of candidates) {
            const stagingDir = fs.mkdtempSync(path.join(dataDir, ".update-staging-"));
            const extractDir = path.join(stagingDir, "extracted");
            const backupDir = path.join(stagingDir, "backup");
            let preserveStagingOnFailure = false;

            try {
              const zipBuf = await downloadBoundedAllowedZip(
                rawUrl,
                `antigravity-rich-preview/${previousVersion}`,
                fetchImpl
              );
              await safeExtractZipBuffer(zipBuf, extractDir);

              const extractedRoot = locateExtractedPluginRoot(extractDir);
              if (!extractedRoot) {
                throw new Error("更新包根目录缺少 plugin.json，已中止覆盖。");
              }
              // Strict regular-file contract check BEFORE touching live installation
              assertRequiredRegularFiles(extractedRoot);

              const extractedManifest = readInstalledManifest(extractedRoot);
              const extractedVer = normalizeSemver(extractedManifest?.version);
              if (extractedManifest?.name !== "rich-preview") {
                throw new Error("更新包 plugin.json 名称校验未通过。");
              }
              if (!extractedVer || compareSemver(extractedVer, previousVersion) <= 0) {
                throw new Error(
                  `下载包版本 (v${extractedVer || "未知"}) 不高于当前版本 (v${previousVersion})，已拒绝降级覆盖。`
                );
              }
              // Exact normalized version string equality against confirmed release version
              if (extractedVer !== targetVersion) {
                throw new Error(
                  `下载包版本 (v${extractedVer}) 与确认的发布版本 (v${targetVersion}) 不一致，已中止安装。`
                );
              }

              // Syntax preflight BEFORE touching live installation
              await verifyExtractedBundleSyntax(extractedRoot);

              // Backup current runtime files and record exact pre-existing items before overwriting
              fs.mkdirSync(backupDir, { recursive: true });
              const preExistingItems = [];
              for (const rel of RUNTIME_COPY_ITEMS) {
                const cur = path.join(pluginRoot, rel);
                if (fs.existsSync(cur)) {
                  preExistingItems.push(rel);
                  copyFilteredSafe(cur, path.join(backupDir, rel));
                }
              }

              // Persist full rollback plan BEFORE the very first write to live pluginRoot so even a SIGKILL crash is cleanly recoverable!
              const createdPaths = [];
              writeRecoveryJournal({
                status: "in_progress",
                ts: new Date().toISOString(),
                pluginRoot,
                stagingDir,
                backupDir,
                previousVersion,
                targetVersion,
                preExistingItems,
                createdPaths,
              });

              try {
                // RUNTIME_COPY_ITEMS writes plugin.json LAST as the commit marker!
                for (const rel of RUNTIME_COPY_ITEMS) {
                  const src = path.join(extractedRoot, rel);
                  const dst = path.join(pluginRoot, rel);
                  if (fs.existsSync(src)) {
                    copyFilteredSafe(src, dst, createdPaths);
                    if (fs.lstatSync(src).isDirectory() && fs.existsSync(dst)) {
                      pruneExtraneousInDir(dst, src);
                    }
                  }
                }
                // Persist terminal "committed" marker INSIDE transactional try/catch BEFORE leaving transaction!
                // Preset legacyCleanupPending: true so even a crash before post-commit cleanup retries pruning on next startup.
                writeRecoveryJournal({
                  status: "committed",
                  ts: new Date().toISOString(),
                  pluginRoot,
                  stagingDir,
                  targetVersion,
                  legacyCleanupPending: true,
                });
              } catch (copyErr) {
                // Transactional rollback: remove newly created paths & non-preexisting items, then restore backup completely
                const rollbackErrors = [];
                const preSet = new Set(preExistingItems);
                for (let i = createdPaths.length - 1; i >= 0; i--) {
                  try {
                    fs.rmSync(createdPaths[i], { recursive: true, force: true });
                  } catch (e) {
                    rollbackErrors.push(e instanceof Error ? e.message : String(e));
                  }
                }
                for (const rel of RUNTIME_COPY_ITEMS) {
                  if (!preSet.has(rel)) {
                    const dst = path.join(pluginRoot, rel);
                    if (fs.existsSync(dst)) {
                      try {
                        fs.rmSync(dst, { recursive: true, force: true });
                      } catch (e) {
                        rollbackErrors.push(e instanceof Error ? e.message : String(e));
                      }
                    }
                  }
                }
                for (const rel of RUNTIME_COPY_ITEMS) {
                  const bak = path.join(backupDir, rel);
                  const dst = path.join(pluginRoot, rel);
                  if (fs.existsSync(bak)) {
                    try {
                      copyFilteredSafe(bak, dst);
                      if (fs.lstatSync(bak).isDirectory() && fs.existsSync(dst)) {
                        pruneExtraneousInDir(dst, bak);
                      }
                    } catch (e) {
                      rollbackErrors.push(e instanceof Error ? e.message : String(e));
                    }
                  }
                }
                if (rollbackErrors.length > 0) {
                  preserveStagingOnFailure = true;
                  try {
                    writeRecoveryJournal({
                      status: "in_progress",
                      ts: new Date().toISOString(),
                      pluginRoot,
                      stagingDir,
                      backupDir,
                      previousVersion,
                      targetVersion,
                      preExistingItems,
                      createdPaths,
                      copyError: copyErr instanceof Error ? copyErr.message : String(copyErr),
                      rollbackErrors,
                    });
                  } catch {
                    // best effort update journal
                  }
                  throw new Error(
                    `写入失败且自动回滚不完整，备份已保留于 ${backupDir}：${copyErr instanceof Error ? copyErr.message : copyErr}`
                  );
                }
                // Keep backup intact if clearing the journal fails so recovery stays possible
                try {
                  fs.unlinkSync(getRecoveryJournalPath(pluginRoot));
                } catch {
                  preserveStagingOnFailure = true;
                }
                throw copyErr;
              }

              // Transaction is durably marked "committed"; prune legacy pre-bundle files & remove staging/journal.
              // If any legacy artifacts remain (e.g. locked or symlinked), keep committed journal marked for retry AND surface warnings!
              const legacyCleanup = pruneLegacyPreBundleArtifacts(pluginRoot);
              let stagingCleaned = true;
              try {
                fs.rmSync(stagingDir, { recursive: true, force: true });
              } catch {
                stagingCleaned = false;
              }
              if (legacyCleanup.remaining.length > 0 || !stagingCleaned) {
                try {
                  writeRecoveryJournal({
                    status: "committed",
                    ts: new Date().toISOString(),
                    pluginRoot,
                    stagingDir: stagingCleaned ? null : stagingDir,
                    targetVersion,
                    legacyCleanupPending: legacyCleanup.remaining.length > 0,
                    legacyRemaining: legacyCleanup.remaining,
                  });
                } catch {
                  // best effort journal update
                }
              } else {
                try {
                  fs.unlinkSync(getRecoveryJournalPath(pluginRoot));
                } catch {
                  // deferred cleanup on next startup
                }
              }

              const currentVersion = readInstalledVersion(pluginRoot);
              saveUpdateInfo({
                latestVersion: currentVersion,
                releaseTag: targetTag,
                lastUpdatedAt: new Date().toISOString(),
                lastError: null,
              });

              const reloadScheduled = typeof scheduleRestart === "function";
              const cleanupWarningText =
                legacyCleanup.remaining.length > 0
                  ? `（提示：有 ${legacyCleanup.remaining.length} 项旧版残留未能立即清理，将在下次启动时重试）`
                  : "";
              const res = {
                ok: true,
                mode: "zip",
                previousVersion,
                currentVersion,
                installed: true,
                reloadScheduled,
                restarting: reloadScheduled,
                ...(legacyCleanup.remaining.length > 0
                  ? { legacyCleanupWarnings: legacyCleanup.remaining }
                  : {}),
                message: reloadScheduled
                  ? `已安装 v${currentVersion}，已安排面板重载…${cleanupWarningText}`
                  : `已安装 v${currentVersion}，请重新加载插件以生效。${cleanupWarningText}`,
                updatedAtMs: Date.now(),
              };
              runtimeState.lastResult = res;
              if (reloadScheduled) scheduleRestart();
              return res;
            } catch (err) {
              lastErr = err;
              if (!preserveStagingOnFailure) {
                try {
                  fs.rmSync(stagingDir, { recursive: true, force: true });
                } catch {
                  // ignore
                }
              } else {
                // Do not attempt further candidates when rollback left backup preserved
                break;
              }
            }
          }

          throw lastErr || new Error("未能下载可用的插件更新包。");
        } catch (err) {
          const msg = err instanceof Error ? err.message : String(err);
          runtimeState.lastError = msg;
          saveUpdateInfo({ lastError: msg });
          const res = {
            ok: false,
            mode: hasGit ? "git" : "zip",
            previousVersion,
            currentVersion: readInstalledVersion(pluginRoot),
            message: msg,
            updatedAtMs: Date.now(),
          };
          runtimeState.lastResult = res;
          return res;
        }
      },
      { timeoutMs: 60000, staleMs: 120000 }
    );
  })();

  let trackedJob;
  trackedJob = updateJob.finally(() => {
    runtimeState.isUpdating = false;
    runtimeState.updatingIsAuto = false;
    if (runtimeState.updatingPromise === trackedJob) {
      runtimeState.updatingPromise = null;
    }
  });
  runtimeState.updatingPromise = trackedJob;
  return trackedJob;
}

export function startBackgroundAutoUpdateLoop({
  pluginRoot = resolvePluginRoot(),
  scheduleRestart = null,
} = {}) {
  if (
    process.env.RICH_PREVIEW_DISABLE_AUTO_UPDATE === "1" ||
    process.env.ANTIGRAVITY_LS_ADDRESS === "test.invalid"
  ) {
    return () => {};
  }

  const runOnce = async () => {
    try {
      // Recover any previously crashed mid-write ZIP update cleanly on startup before checking/updating
      await withAsyncFileLock(
        "plugin-update",
        async () => {
          recoverInterruptedUpdateIfNeeded(pluginRoot);
        },
        { timeoutMs: 15000, staleMs: 120000 }
      ).catch(() => {});

      const st = await checkForUpdates({ force: false, pluginRoot });
      const now = Date.now();
      if (
        st.ok &&
        st.updateAvailable &&
        st.autoUpdate &&
        st.canAutoUpdate &&
        !runtimeState.isUpdating &&
        runtimeState.lastAutoPermanentSkipVer !== st.latestVersion &&
        now - runtimeState.lastAutoFailureAtMs >= RETRY_COOLDOWN_MS
      ) {
        const res = await performPluginUpdate({ isAuto: true, pluginRoot, scheduleRestart });
        if (res?.permanent) {
          runtimeState.lastAutoPermanentSkipVer = st.latestVersion;
        } else if (!res?.ok && !res?.upToDate) {
          runtimeState.lastAutoFailureAtMs = Date.now();
        }
      }
    } catch {
      runtimeState.lastAutoFailureAtMs = Date.now();
    }
  };

  const initialTimer = setTimeout(() => {
    void runOnce();
  }, 6000);
  initialTimer.unref?.();

  const periodicTimer = setInterval(() => {
    void runOnce();
  }, AUTO_CHECK_TTL_MS);
  periodicTimer.unref?.();

  return () => {
    clearTimeout(initialTimer);
    clearInterval(periodicTimer);
  };
}

#!/usr/bin/env node
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import crypto from "node:crypto";
import { fileURLToPath } from "node:url";

import {
  getDataPaths,
  getViewState,
  mergeWorkspaceRoots,
  normalizeFilePath,
  openOsExternalUrl,
  parseSafeExternalHttpUrl,
  readState,
  recordRecentFile,
  revealFileInOsManager,
  saveUploadedFile,
  saveViewState,
  setActiveFile,
  updateSettings,
  writeOsClipboardText,
} from "./lib/shared-state.mjs";
import {
  LOCAL_LINK_ALLOWED_EXTS,
  assertReadablePreviewFile,
  assertRevealableFile,
  isBlockedExecutable,
  isLexicallyInsideDir,
  isPathInsideDir,
  isSensitivePath,
  parseSafeRelativeLocalHref,
  safeRealpath,
} from "./lib/path-auth.mjs";
import { classifyFile, scanWorkspaces } from "./lib/file-scanner.mjs";
import { renderHtmlFile } from "./lib/html-renderer.mjs";
import {
  convertOfficeToPdf,
  convertPptWithOfficeCom,
  detectOfficeCapabilities,
  getCachedOfficeCapabilities,
  warmOfficeCapabilities,
} from "./lib/office-com.mjs";
import { renderPptxOoxml } from "./lib/pptx-ooxml.mjs";
import { renderSpreadsheet } from "./lib/excel-renderer.mjs";
import {
  checkForUpdates,
  getUpdateStateSnapshot,
  performPluginUpdate,
  resolvePluginRoot,
  startBackgroundAutoUpdateLoop,
  triggerHostMcpRefresh,
} from "./lib/plugin-updater.mjs";
import {
  assertAuthorizedSshTarget,
  assertRemoteCachedFile,
  assertSafeRemotePath,
  buildRemoteCanonicalKey,
  fetchRemoteFile,
  isInsideRemoteCacheDir,
  isSensitiveRemotePath,
  listRemoteFiles,
  listSshConfigHosts,
  parseRemotePathSpec,
} from "./lib/ssh-remote.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const SIDECAR_ROOT = fs.existsSync(path.join(__dirname, "ui"))
  ? __dirname
  : path.resolve(__dirname, "..");
const UI_DIR = path.join(SIDECAR_ROOT, "ui");
const NODE_MODULES_DIR = path.join(SIDECAR_ROOT, "node_modules");

function resolveVendor(vendorFile, nmParts) {
  const bundled = path.join(UI_DIR, "vendor", vendorFile);
  if (fs.existsSync(bundled)) return bundled;
  return path.join(NODE_MODULES_DIR, ...nmParts);
}

const PLUGIN_ROOT = resolvePluginRoot(SIDECAR_ROOT);

function readManifestVersionFallback() {
  try {
    const manifest = JSON.parse(fs.readFileSync(path.join(PLUGIN_ROOT, "plugin.json"), "utf8"));
    if (manifest && typeof manifest.version === "string" && manifest.version.trim()) {
      return manifest.version.trim();
    }
  } catch {
    // ignore
  }
  return "1.6.14";
}

const VERSION = typeof __RP_VERSION__ !== "undefined" ? __RP_VERSION__ : readManifestVersionFallback();
const MAX_BINARY_BYTES = 50 * 1024 * 1024;
const MAX_TEXT_BYTES = 4 * 1024 * 1024;
const MAX_JSON_BODY_BYTES = 70 * 1024 * 1024;
const MAX_PPT_CACHE_ENTRIES = 20;

const IMAGE_MIMES = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".webp": "image/webp",
  ".gif": "image/gif",
  ".bmp": "image/bmp",
  ".ico": "image/x-icon",
  ".svg": "image/svg+xml",
  ".avif": "image/avif",
};

const STATIC_ROUTES = {
  "/styles.css": {
    file: path.join(UI_DIR, "styles.css"),
    contentType: "text/css; charset=utf-8",
    noStore: true,
  },
  "/app.js": {
    file: path.join(UI_DIR, "app.js"),
    contentType: "application/javascript; charset=utf-8",
    noStore: true,
  },
  "/vendor/jszip.min.js": {
    file: resolveVendor("jszip.min.js", ["jszip", "dist", "jszip.min.js"]),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/docx-preview.min.js": {
    file: resolveVendor("docx-preview.min.js", ["docx-preview", "dist", "docx-preview.min.js"]),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/pdf-bundle.js": {
    file: path.join(UI_DIR, "vendor", "pdf-bundle.js"),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/marked.min.js": {
    file: resolveVendor("marked.min.js", ["marked", "marked.min.js"]),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/purify.min.js": {
    file: resolveVendor("purify.min.js", ["dompurify", "dist", "purify.min.js"]),
    contentType: "application/javascript; charset=utf-8",
  },
};

const pptCacheByFile = new Map();
const pptSnapshotsById = new Map(); // snapshotId -> { cacheDir, manifest, realPath, size, mtimeMs, isRemote, canonicalKey, sha256 }
const pendingChunkUploads = new Map(); // uploadId -> { filename, chunks, totalChunks, received, totalBytes, createdAt }
const NO_STORE_HEADERS = { "Cache-Control": "no-store, no-cache, must-revalidate" };

function lruSet(map, key, value, maxEntries) {
  if (map.has(key)) map.delete(key);
  map.set(key, value);
  while (map.size > maxEntries) {
    const oldest = map.keys().next().value;
    map.delete(oldest);
  }
}

function getAllowedRoots(state = readState()) {
  const { uploadsDir } = getDataPaths();
  const roots = new Set();
  if (uploadsDir) roots.add(uploadsDir);
  // Intentionally NEVER add remoteCacheDir here: remote cached files must ONLY be opened via the dedicated SSH branch!
  for (const r of state.workspaceRoots || []) {
    if (r && !isInsideRemoteCacheDir(r)) roots.add(r);
  }
  if (state.activeFile && !state.activeFileRemote) {
    try {
      if (!parseRemotePathSpec(state.activeFile) && !isInsideRemoteCacheDir(state.activeFile)) {
        roots.add(path.dirname(state.activeFile));
      }
    } catch {
      // ignore invalid remote URI
    }
  }
  for (const rec of state.recentFiles || []) {
    if (rec && rec.path && !rec.isRemote && !rec.remote) {
      try {
        if (!parseRemotePathSpec(rec.path) && !isInsideRemoteCacheDir(rec.path)) {
          roots.add(path.dirname(rec.path));
        }
      } catch {
        // ignore
      }
    }
  }
  return Array.from(roots);
}

function authorizeFile(rawPath, options = {}) {
  const absPath = normalizeFilePath(rawPath || "");
  if (!absPath) {
    throw Object.assign(new Error("请提供有效的文件路径。"), { statusCode: 400 });
  }
  // Strict decoupling: NEVER permit local preview branch to read SSH cache files (even with explicitUserPath!)
  if (isInsideRemoteCacheDir(absPath)) {
    throw Object.assign(
      new Error("安全策略禁止将 SSH 远端缓存文件作为本地路径直接打开，请使用原始远程 SSH 路径预览。"),
      { statusCode: 403 }
    );
  }
  const state = readState();
  const allowedRoots = getAllowedRoots(state);
  const checked = assertReadablePreviewFile(absPath, {
    allowedRoots,
    allowOutsideRoots: Boolean(options.allowOutsideRoots),
  });
  if (isInsideRemoteCacheDir(checked.realPath)) {
    throw Object.assign(
      new Error("安全策略禁止通过符号链接访问 SSH 远端缓存文件。"),
      { statusCode: 403 }
    );
  }
  return checked;
}

async function readTextPrefixAsync(filePath, maxBytes) {
  const fh = await fs.promises.open(filePath, "r");
  try {
    const st = await fh.stat();
    const toRead = Math.min(st.size, maxBytes);
    const buf = Buffer.alloc(toRead);
    let offset = 0;
    while (offset < toRead) {
      const { bytesRead } = await fh.read(buf, offset, toRead - offset, offset);
      if (bytesRead <= 0) break;
      offset += bytesRead;
    }
    return {
      text: buf.subarray(0, offset).toString("utf8").replace(/^\uFEFF/, ""),
      truncated: st.size > maxBytes,
    };
  } finally {
    await fh.close();
  }
}

function getAssetVersionTag() {
  try {
    const appSt = fs.statSync(path.join(UI_DIR, "app.js"));
    const cssSt = fs.statSync(path.join(UI_DIR, "styles.css"));
    return `${VERSION}-${Math.floor(Math.max(appSt.mtimeMs, cssSt.mtimeMs))}`;
  } catch {
    return VERSION;
  }
}

function buildBootScript(viewMode, isSidecarEnv, authToken = null) {
  const bootPayload = {
    viewMode,
    isSidecarEnv,
    version: VERSION,
    ...(authToken ? { authToken } : {}),
  };
  return `window.__RICH_PREVIEW_BOOT__=${JSON.stringify(bootPayload)};\n`;
}

function readIndexHtml(viewMode, isSidecarEnv) {
  let html = fs.readFileSync(path.join(UI_DIR, "index.html"), "utf8");
  const verTag = encodeURIComponent(getAssetVersionTag());
  const bootPath = viewMode === "sidebar" ? `/boot-sidebar.js?v=${verTag}` : `/boot-aux.js?v=${verTag}`;
  const preloadTag = isSidecarEnv ? '<script src="/preload.js"></script>\n  ' : "";
  const bootTag = `<script src="${bootPath}"></script>`;
  html = html.replace("<!--__BOOT_INJECT__-->", `${preloadTag}${bootTag}`);
  html = html.replace(/__ASSET_VER__/g, verTag);
  return html;
}

function readStaticText(filePath) {
  return fs.readFileSync(filePath, "utf8");
}

async function handlePreview(body = {}) {
  let realPath;
  let st;
  let remoteMeta = null;
  try {
    const remoteSpec = parseRemotePathSpec(body.path || "", {
      sshHost: body.sshHost,
      sshUser: body.sshUser,
      sshPort: body.sshPort,
    });
    if (remoteSpec) {
      // Strictly enforce ~/.ssh/config configured host + user/port binding (never relaxed by client body flags!)
      const fetched = await fetchRemoteFile(remoteSpec, {
        forceRefresh: Boolean(body.forceRefresh),
      });
      const checked = assertRemoteCachedFile(fetched.localPath);
      realPath = checked.realPath;
      st = checked.stat;
      remoteMeta = fetched.remote;
    } else {
      const checked = authorizeFile(body.path, {
        allowOutsideRoots: Boolean(body.explicitUserPath),
      });
      realPath = checked.realPath;
      st = checked.stat;
    }
  } catch (err) {
    return {
      status: err?.statusCode || 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }

  const ext = path.extname(remoteMeta?.name || realPath).toLowerCase();
  const rawName = remoteMeta?.name || path.basename(realPath);
  const name = remoteMeta
    ? rawName
    : rawName
        .replace(/^\d{12,15}_[0-9a-f]{6,10}_/i, "")
        .replace(/^[0-9a-f]{14}_/i, "") || rawName;
  const category = classifyFile(remoteMeta?.name || realPath);
  const mode = body.mode || "auto";
  // Only block on Office COM detection when actually opening PPT/Word; fast formats return immediately!
  const caps =
    category === "ppt" || category === "word"
      ? await detectOfficeCapabilities()
      : getCachedOfficeCapabilities();

  if (body.recordRecent !== false) {
    try {
      const stateTarget = remoteMeta ? remoteMeta.displayUri : realPath;
      if (body.syncActive) {
        setActiveFile(stateTarget, { mode, remote: remoteMeta });
      } else {
        recordRecentFile(stateTarget, { remote: remoteMeta });
      }
    } catch {
      // ignore state write error
    }
  }

  const isRemoteFile = Boolean(remoteMeta);
  const viewStateKey = remoteMeta ? remoteMeta.canonicalKey : realPath;
  const savedViewState = getViewState(viewStateKey);
  const meta = {
    path: remoteMeta ? remoteMeta.displayUri : realPath,
    name,
    ext,
    category,
    size: remoteMeta ? remoteMeta.size : st.size,
    mtimeMs: remoteMeta ? remoteMeta.mtimeMs : st.mtimeMs,
    capabilities: caps,
    isRemote: isRemoteFile,
    viewStateKey,
    ...(savedViewState ? { viewState: savedViewState } : {}),
    ...(remoteMeta ? { remote: remoteMeta } : {}),
  };

  try {
    // 1. HTML
    if (category === "html") {
      const overrideHash =
        typeof body.initialHash === "string" && /^#[^\s\u0000-\u001f\u007f]{1,240}$/.test(body.initialHash)
          ? body.initialHash
          : "";
      let initialVS = savedViewState;
      if (overrideHash) {
        // Explicit #anchor navigation must override stale saved scrollY/scrollX/ratioY instead of snapping back!
        const { scrollY: _sy, scrollX: _sx, ratioY: _ry, ...layoutPrefs } = savedViewState || {};
        initialVS = { ...layoutPrefs, hash: overrideHash };
      }
      const rendered = renderHtmlFile(realPath, {
        inlineScripts: isRemoteFile ? body.inlineScripts === true : body.inlineScripts !== false,
        source: isRemoteFile ? "remote" : "local",
        allowLocalAssetInlining: !isRemoteFile,
        isRemote: isRemoteFile,
        initialViewState: initialVS,
      });
      // Route-level `isRemoteFile` is authoritative: fail closed if renderer classification is missing or disagrees!
      if (typeof rendered?.isRemote !== "boolean" || rendered.isRemote !== isRemoteFile) {
        return {
          status: 500,
          body: {
            ok: false,
            meta,
            error: "HTML 来源分类校验不一致，已拒绝返回渲染内容。",
          },
        };
      }
      return {
        status: 200,
        body: { ok: true, meta, data: rendered },
      };
    }

    // 2. PPT / PPTX
    if (category === "ppt") {
      if (st.size > MAX_BINARY_BYTES) {
        return { status: 413, body: { ok: false, meta, error: "演示文稿超过 50MB 上限。" } };
      }
      const canUseOffice = caps.powerpointCom || Boolean(caps.libreOfficePath);

      if (mode === "fast" && ext === ".pptx") {
        const fast = await renderPptxOoxml(realPath);
        return {
          status: 200,
          body: { ok: true, meta, data: { ...fast, canUseOffice } },
        };
      }

      let officeErr = null;
      if (caps.powerpointCom) {
        try {
          const { cacheDir, manifest, fromCache } = await convertPptWithOfficeCom(realPath);
          // Cryptographically random snapshot token bound to exact file identity + immutable conversion directory
          const snapshotId = crypto.randomBytes(18).toString("hex");
          const snapEntry = {
            cacheDir,
            mtimeMs: st.mtimeMs,
            size: st.size,
            manifest,
            realPath,
            displayPath: meta.path,
            isRemote: Boolean(remoteMeta),
            remoteSpec: remoteMeta
              ? {
                  host: remoteMeta.host,
                  user: remoteMeta.user,
                  port: remoteMeta.port,
                  remotePath: remoteMeta.realRemotePath,
                  canonicalKey: remoteMeta.canonicalKey,
                }
              : null,
            sha256: remoteMeta?.sha256 || null,
          };
          lruSet(pptCacheByFile, realPath.toLowerCase(), snapEntry, MAX_PPT_CACHE_ENTRIES);
          lruSet(pptSnapshotsById, snapshotId, snapEntry, MAX_PPT_CACHE_ENTRIES);
          let firstSlideDataUri = null;
          if (manifest.slides && manifest.slides.length > 0) {
            const firstPng = path.join(cacheDir, manifest.slides[0].file);
            if (fs.existsSync(firstPng)) {
              const pngBuf = await fs.promises.readFile(firstPng);
              firstSlideDataUri = `data:image/png;base64,${pngBuf.toString("base64")}`;
            }
          }
          return {
            status: 200,
            body: {
              ok: true,
              meta,
              data: {
                kind: "ppt-images",
                engine: "powerpoint-com",
                fromCache,
                snapshotId,
                canUseFast: ext === ".pptx",
                width: manifest.width,
                height: manifest.height,
                slideCount: manifest.slideCount,
                slides: manifest.slides,
                firstSlideDataUri,
              },
            },
          };
        } catch (err) {
          officeErr = err instanceof Error ? err.message : String(err);
        }
      }

      if (caps.libreOfficePath) {
        try {
          const { pdfPath, engine, fromCache } = await convertOfficeToPdf(realPath, "ppt");
          const pdfBuf = await fs.promises.readFile(pdfPath);
          return {
            status: 200,
            body: {
              ok: true,
              meta,
              data: {
                kind: "pdf",
                sourceKind: "ppt",
                engine,
                fromCache,
                canUseFast: ext === ".pptx",
                base64: pdfBuf.toString("base64"),
              },
            },
          };
        } catch (err) {
          officeErr = err instanceof Error ? err.message : String(err);
        }
      }

      if (ext === ".pptx") {
        const fast = await renderPptxOoxml(realPath);
        return {
          status: 200,
          body: {
            ok: true,
            meta,
            data: {
              ...fast,
              canUseOffice,
              fallbackNotice: officeErr
                ? `Office 高保真渲染未成功（${officeErr}），已自动切换内置极速 OOXML 渲染。`
                : undefined,
            },
          },
        };
      }

      return {
        status: 500,
        body: {
          ok: false,
          meta,
          error: `旧版 .ppt 二进制格式需要本机 PowerPoint 或 LibreOffice 转换：${officeErr || "未检测到转换引擎"}`,
        },
      };
    }

    // 3. Word (.docx, .doc, .rtf)
    if (category === "word") {
      if (st.size > MAX_BINARY_BYTES) {
        return { status: 413, body: { ok: false, meta, error: "Word 文件超过 50MB 上限。" } };
      }
      const canUseOfficePdf = caps.wordCom || Boolean(caps.libreOfficePath);
      const wantOffice = mode === "office" || ext === ".doc" || ext === ".rtf";

      if (!wantOffice && ext === ".docx") {
        const buf = await fs.promises.readFile(realPath);
        return {
          status: 200,
          body: {
            ok: true,
            meta,
            data: {
              kind: "docx",
              engine: "docx-preview",
              canUseOfficePdf,
              base64: buf.toString("base64"),
            },
          },
        };
      }

      try {
        const { pdfPath, engine, fromCache } = await convertOfficeToPdf(realPath, "word");
        const pdfBuf = await fs.promises.readFile(pdfPath);
        return {
          status: 200,
          body: {
            ok: true,
            meta,
            data: {
              kind: "pdf",
              sourceKind: "word",
              engine,
              fromCache,
              canUseFastDocx: ext === ".docx",
              base64: pdfBuf.toString("base64"),
            },
          },
        };
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        if (ext === ".docx") {
          const buf = await fs.promises.readFile(realPath);
          return {
            status: 200,
            body: {
              ok: true,
              meta,
              data: {
                kind: "docx",
                engine: "docx-preview",
                canUseOfficePdf,
                fallbackNotice: `Office PDF 渲染失败（${msg}），已自动切换内置 docx-preview 渲染。`,
                base64: buf.toString("base64"),
              },
            },
          };
        }
        return {
          status: 500,
          body: {
            ok: false,
            meta,
            error: `渲染 ${ext} 文件失败：${msg}`,
          },
        };
      }
    }

    // 4. Excel / CSV / TSV
    if (category === "excel") {
      if (st.size > MAX_BINARY_BYTES) {
        return { status: 413, body: { ok: false, meta, error: "表格文件超过 50MB 上限。" } };
      }
      const data = await renderSpreadsheet(realPath, {
        sheet: body.sheet,
        page: body.page,
        pageSize: body.pageSize,
        hasHeader: body.hasHeader,
        search: body.search,
        sortCol: body.sortCol,
        sortDir: body.sortDir,
        delimiter: body.delimiter,
      });
      return { status: 200, body: { ok: true, meta, data } };
    }

    // 5. PDF
    if (category === "pdf") {
      if (st.size > MAX_BINARY_BYTES) {
        return { status: 413, body: { ok: false, meta, error: "PDF 文件超过 50MB 上限。" } };
      }
      const buf = await fs.promises.readFile(realPath);
      return {
        status: 200,
        body: {
          ok: true,
          meta,
          data: {
            kind: "pdf",
            sourceKind: "pdf",
            engine: "pdfjs",
            base64: buf.toString("base64"),
          },
        },
      };
    }

    // 6. Markdown (bounded prefix read — never OOMs on giant files)
    if (category === "markdown") {
      const { text, truncated } = await readTextPrefixAsync(realPath, MAX_TEXT_BYTES);
      return {
        status: 200,
        body: {
          ok: true,
          meta,
          data: {
            kind: "markdown",
            content: text,
            truncated,
          },
        },
      };
    }

    // 7. SVG & Images
    if (category === "image") {
      if (st.size > MAX_BINARY_BYTES) {
        return { status: 413, body: { ok: false, meta, error: "图片文件超过 50MB 上限。" } };
      }
      const mime = IMAGE_MIMES[ext] || "application/octet-stream";
      const buf = await fs.promises.readFile(realPath);
      const dataUri = `data:${mime};base64,${buf.toString("base64")}`;
      if (ext === ".svg") {
        return {
          status: 200,
          body: {
            ok: true,
            meta,
            data: {
              kind: "svg",
              content: buf.toString("utf8"),
              dataUri,
            },
          },
        };
      }
      return {
        status: 200,
        body: {
          ok: true,
          meta,
          data: {
            kind: "image",
            mime,
            dataUri,
          },
        },
      };
    }

    // 8. Text / JSON / Code fallback (bounded prefix read)
    const { text, truncated } = await readTextPrefixAsync(realPath, MAX_TEXT_BYTES);
    return {
      status: 200,
      body: {
        ok: true,
        meta,
        data: {
          kind: "text",
          content: text,
          truncated,
        },
      },
    };
  } catch (err) {
    return {
      status: 500,
      body: {
        ok: false,
        meta,
        error: err instanceof Error ? err.message : String(err),
      },
    };
  }
}

async function handlePptSlide(body = {}) {
  const index = Number(body.index || 1);
  if (!Number.isInteger(index) || index < 1) {
    return { status: 400, body: { ok: false, error: "无效的幻灯片页码。" } };
  }

  const hasRawSnapshotId = body.snapshotId !== undefined && body.snapshotId !== null && body.snapshotId !== "";
  if (hasRawSnapshotId && (typeof body.snapshotId !== "string" || !/^[0-9a-f]{36}$/i.test(body.snapshotId))) {
    return { status: 400, body: { ok: false, error: "无效的演示文稿快照标识。" } };
  }
  const reqSnapshotId = hasRawSnapshotId ? body.snapshotId : null;

  let remoteSpec = null;
  try {
    remoteSpec = parseRemotePathSpec(body.path || "", {
      sshHost: body.sshHost,
      sshUser: body.sshUser,
      sshPort: body.sshPort,
    });
  } catch (err) {
    return {
      status: err?.statusCode || 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }

  // Remote PPT slide fetches MUST carry a valid preview snapshotId (never silently mix slides across remote versions!)
  if (remoteSpec && !reqSnapshotId) {
    return {
      status: 400,
      body: { ok: false, error: "远端演示文稿翻页必须携带有效的预览快照标识，请重新刷新预览。" },
    };
  }

  let entry = null;
  if (reqSnapshotId) {
    const snap = pptSnapshotsById.get(reqSnapshotId);
    if (!snap || !fs.existsSync(snap.cacheDir)) {
      return {
        status: 409,
        body: { ok: false, error: "演示文稿预览快照已过期或文件已更新，请重新刷新预览。" },
      };
    }
    // Always re-verify authorization & identity bound to this snapshot BEFORE reading any slide image!
    try {
      if (snap.isRemote) {
        if (!remoteSpec || !snap.remoteSpec) {
          return { status: 403, body: { ok: false, error: "远端演示文稿快照与请求目标不匹配。" } };
        }
        const cfg = assertAuthorizedSshTarget(remoteSpec);
        assertSafeRemotePath(remoteSpec.remotePath, { isDir: false });
        const reqCanonicalKey = buildRemoteCanonicalKey({
          host: cfg.alias,
          user: cfg.user,
          port: cfg.port,
          remotePath: remoteSpec.remotePath,
        });
        if (reqCanonicalKey !== snap.remoteSpec.canonicalKey) {
          return { status: 403, body: { ok: false, error: "远端演示文稿快照与请求目标（主机/用户/端口/路径）不匹配。" } };
        }
        // Re-verify immutable cached blob still exists & stays inside cache/remote_ssh/data
        assertRemoteCachedFile(snap.realPath);
      } else {
        const checked = authorizeFile(body.path || snap.realPath, { allowOutsideRoots: false });
        if (checked.realPath.toLowerCase() !== snap.realPath.toLowerCase()) {
          return { status: 403, body: { ok: false, error: "演示文稿快照与请求路径不匹配。" } };
        }
        if (checked.stat.size !== snap.size || checked.stat.mtimeMs !== snap.mtimeMs) {
          return { status: 409, body: { ok: false, error: "演示文稿文件已变更，请重新刷新预览。" } };
        }
      }
    } catch (err) {
      return {
        status: err?.statusCode || 403,
        body: { ok: false, error: err instanceof Error ? err.message : String(err) },
      };
    }
    entry = snap;
  } else {
    // Local-only backwards-compatible fallback (authorized strictly within allowed roots)
    let realPath;
    let st;
    try {
      const checked = authorizeFile(body.path, { allowOutsideRoots: false });
      realPath = checked.realPath;
      st = checked.stat;
    } catch (err) {
      return {
        status: err?.statusCode || 400,
        body: { ok: false, error: err instanceof Error ? err.message : String(err) },
      };
    }

    const key = realPath.toLowerCase();
    entry = pptCacheByFile.get(key);
    if (!entry || entry.mtimeMs !== st.mtimeMs || entry.size !== st.size || !fs.existsSync(entry.cacheDir)) {
      const converted = await convertPptWithOfficeCom(realPath);
      entry = {
        cacheDir: converted.cacheDir,
        mtimeMs: st.mtimeMs,
        size: st.size,
        manifest: converted.manifest,
      };
      lruSet(pptCacheByFile, key, entry, MAX_PPT_CACHE_ENTRIES);
    }
  }

  const slideMeta = entry.manifest.slides?.find((s) => s.index === index);
  if (!slideMeta || !/^slide_\d{3,}\.png$/.test(slideMeta.file)) {
    return { status: 404, body: { ok: false, error: `未找到第 ${index} 页幻灯片。` } };
  }
  // Common on-disk manifest consistency check for BOTH snapshot & fallback paths (verifying exact index->file mapping!)
  try {
    const diskManifest = JSON.parse(fs.readFileSync(path.join(entry.cacheDir, "manifest.json"), "utf8"));
    const diskSlide = diskManifest?.slides?.find((s) => s.index === index);
    if (
      !diskManifest ||
      diskManifest.slideCount !== entry.manifest.slideCount ||
      !diskSlide ||
      diskSlide.file !== slideMeta.file
    ) {
      return { status: 409, body: { ok: false, error: "演示文稿转换缓存映射已变化，请重新刷新预览。" } };
    }
  } catch {
    return { status: 409, body: { ok: false, error: "演示文稿转换清单不可用，请重新刷新预览。" } };
  }
  const imgPath = path.join(entry.cacheDir, slideMeta.file);
  if (!fs.existsSync(imgPath)) {
    return { status: 404, body: { ok: false, error: `幻灯片缓存文件丢失：第 ${index} 页。` } };
  }
  const pngBuf = await fs.promises.readFile(imgPath);
  const dataUri = `data:image/png;base64,${pngBuf.toString("base64")}`;
  return {
    status: 200,
    body: {
      ok: true,
      index,
      dataUri,
    },
  };
}

async function handleFiles(body = {}) {
  let state = readState();
  if (Array.isArray(body.roots) && body.roots.length > 0) {
    state = mergeWorkspaceRoots(body.roots);
  }
  const roots = (
    Array.isArray(body.roots) && body.roots.length > 0
      ? body.roots.map(normalizeFilePath).filter(Boolean)
      : state.workspaceRoots
  ).filter((r) => !isInsideRemoteCacheDir(r));

  const files = scanWorkspaces(roots, {
    query: body.query || "",
    includeCode: Boolean(body.includeCode),
    includeAll: Boolean(body.includeAll),
    maxDepth: 5,
    maxFiles: body.includeAll ? 600 : 400,
  });

  const existingRecent = state.recentFiles.filter((r) => {
    try {
      if (!r || !r.path) return false;
      const parsedRem = parseRemotePathSpec(r.path);
      if (r.isRemote || r.remote || parsedRem) {
        if (!parsedRem) return false;
        const rp = r.remote?.remotePath || parsedRem.remotePath;
        return !isSensitiveRemotePath(rp) && !isBlockedExecutable(rp);
      }
      if (isInsideRemoteCacheDir(r.path)) return false;
      return (
        fs.existsSync(r.path) &&
        !isSensitivePath(r.path) &&
        !isBlockedExecutable(r.path)
      );
    } catch {
      return false;
    }
  });

  return {
    status: 200,
    body: {
      ok: true,
      workspaceRoots: state.workspaceRoots,
      files,
      recentFiles: existingRecent,
    },
  };
}

function handleResolveLink(body = {}) {
  try {
    const baseRaw = String(body.basePath || "").trim();
    if (!baseRaw || parseRemotePathSpec(baseRaw)) {
      return { status: 403, body: { ok: false, error: "仅支持本地 HTML 内的相对路径跳转。" } };
    }
    const { realPath: baseRealPath } = authorizeFile(baseRaw, { allowOutsideRoots: false });
    const baseDir = path.dirname(baseRealPath);
    const parsed = parseSafeRelativeLocalHref(body.href);
    if (!parsed.ok) {
      return {
        status: 400,
        body: {
          ok: false,
          reason: parsed.reason,
          error:
            parsed.reason === "unsupported_ext"
              ? `安全策略不支持通过 HTML 链接打开此类型文件（${parsed.ext || "未知扩展名"}）。`
              : "无效的本地相对链接。",
        },
      };
    }
    const candidatePath = path.resolve(baseDir, parsed.relPath);
    const state = readState();
    const allowedRoots = Array.from(
      new Set([...getAllowedRoots(state), baseDir].map((r) => safeRealpath(r)).filter(Boolean))
    );
    // Lexical confinement BEFORE touching filesystem prevents out-of-root existence/type oracles
    if (allowedRoots.length === 0 || !allowedRoots.some((root) => isLexicallyInsideDir(candidatePath, root))) {
      return {
        status: 403,
        body: {
          ok: false,
          reason: "outside_authorized_root",
          error: "目标文件超出已授权工作区或当前目录范围，请先将所在目录加入工作区或直接从文件树打开。",
        },
      };
    }
    let lst;
    try {
      lst = fs.lstatSync(candidatePath, { bigint: true });
    } catch (err) {
      if (err?.code === "ENOENT") {
        return { status: 404, body: { ok: false, reason: "target_not_found", error: `未找到本地链接目标：${body.href}` } };
      }
      throw err;
    }
    if (lst.isSymbolicLink() || !lst.isFile()) {
      return {
        status: 403,
        body: { ok: false, reason: "invalid_target", error: "安全策略不支持通过 HTML 链接打开符号链接或目录。" },
      };
    }
    const realTarget = safeRealpath(candidatePath);
    let realLst;
    try {
      realLst = fs.lstatSync(realTarget, { bigint: true });
    } catch {
      return { status: 404, body: { ok: false, reason: "target_not_found", error: `未找到本地链接目标：${body.href}` } };
    }
    if (realLst.isSymbolicLink() || !realLst.isFile() || realLst.dev !== lst.dev || realLst.ino !== lst.ino) {
      return {
        status: 403,
        body: { ok: false, reason: "invalid_target", error: "安全策略拒绝访问符号链接或路径身份不一致的目标文件。" },
      };
    }
    if (isInsideRemoteCacheDir(realTarget) || isSensitivePath(realTarget) || isBlockedExecutable(realTarget)) {
      return {
        status: 403,
        body: { ok: false, reason: "blocked_target", error: "安全策略拒绝打开敏感凭证、可执行程序或远端缓存文件。" },
      };
    }
    if (!allowedRoots.some((root) => isPathInsideDir(realTarget, root))) {
      return {
        status: 403,
        body: {
          ok: false,
          reason: "outside_authorized_root",
          error: "目标文件超出已授权工作区或当前目录范围，请先将所在目录加入工作区或直接从文件树打开。",
        },
      };
    }
    const checked = assertReadablePreviewFile(realTarget, {
      allowedRoots,
      allowOutsideRoots: false,
    });
    const finalExt = path.extname(checked.realPath).toLowerCase();
    if (checked.realPath !== realTarget || isInsideRemoteCacheDir(checked.realPath) || !LOCAL_LINK_ALLOWED_EXTS.has(finalExt)) {
      return { status: 403, body: { ok: false, reason: "blocked_target", error: "安全策略拒绝访问路径身份或类型不合规的目标文件。" } };
    }
    return {
      status: 200,
      body: {
        ok: true,
        path: checked.realPath,
        name: path.basename(checked.realPath),
        ext: finalExt,
        hash: parsed.hash,
      },
    };
  } catch (err) {
    return {
      status: err?.statusCode || 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }
}

function handleWatch(body = {}) {
  try {
    if (parseRemotePathSpec(body?.path || "")) {
      return { status: 200, body: { ok: true, supported: false, remote: true } };
    }
    const { stat } = authorizeFile(body.path, { allowOutsideRoots: false });
    return {
      status: 200,
      body: { ok: true, exists: true, mtimeMs: stat.mtimeMs, size: stat.size },
    };
  } catch {
    return { status: 200, body: { ok: true, exists: false } };
  }
}

function handleUpload(body = {}) {
  const filename = path.basename(String(body.filename || "file"));
  const base64 = body.base64 || "";
  if (!base64 || typeof base64 !== "string") {
    return { status: 400, body: { ok: false, error: "上传数据为空。" } };
  }
  if (isBlockedExecutable(filename) || isSensitivePath(filename)) {
    return { status: 403, body: { ok: false, error: "安全策略禁止导入可执行程序或敏感凭证文件。" } };
  }
  // Check encoded size BEFORE allocating decoded Buffer
  const estimatedBytes = Math.floor((base64.length * 3) / 4);
  if (estimatedBytes > MAX_BINARY_BYTES) {
    return { status: 413, body: { ok: false, error: "上传文件超过 50MB 上限。" } };
  }
  const buf = Buffer.from(base64, "base64");
  if (buf.length > MAX_BINARY_BYTES) {
    return { status: 413, body: { ok: false, error: "上传文件超过 50MB 上限。" } };
  }
  const savedPath = saveUploadedFile(filename, buf);
  return {
    status: 200,
    body: { ok: true, path: savedPath, name: filename },
  };
}

let lastRevealAt = 0;

async function handleOpenExternal(body = {}) {
  // Security hardening: NEVER directly execute arbitrary files; only reveal/select in OS file manager!
  let realPath;
  try {
    if (parseRemotePathSpec(body?.path || "")) {
      return {
        status: 400,
        body: { ok: false, error: "远程 SSH 文件位于远端服务器，不支持在本地资源管理器中定位（可复制远程路径）。" },
      };
    }
    const absPath = normalizeFilePath(body.path || "");
    if (isInsideRemoteCacheDir(absPath)) {
      return {
        status: 403,
        body: { ok: false, error: "安全策略拒绝在资源管理器中直接定位 SSH 内部缓存目录。" },
      };
    }
    const state = readState();
    const checked = assertRevealableFile(absPath, {
      allowedRoots: getAllowedRoots(state),
      allowOutsideRoots: false,
    });
    // Also reject symlinks / Windows junctions resolving into SSH internal cache!
    if (isInsideRemoteCacheDir(checked.realPath)) {
      return {
        status: 403,
        body: { ok: false, error: "安全策略拒绝通过符号链接定位 SSH 内部缓存目录。" },
      };
    }
    realPath = checked.realPath;
  } catch (err) {
    return {
      status: err?.statusCode || 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }

  const now = performance.now();
  if (lastRevealAt > 0 && now - lastRevealAt < 300) {
    return { status: 200, body: { ok: true, action: "revealed" } };
  }
  lastRevealAt = now;

  try {
    const res = await revealFileInOsManager(realPath);
    if (!res.ok) {
      return {
        status: 500,
        body: { ok: false, error: res.error || "在资源管理器中定位文件失败。" },
      };
    }
    return { status: 200, body: { ok: true, action: "revealed" } };
  } catch (err) {
    return {
      status: 500,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }
}

async function handleSetActive(body = {}) {
  try {
    const remoteSpec = parseRemotePathSpec(body?.path || "", {
      sshHost: body?.sshHost,
      sshUser: body?.sshUser,
      sshPort: body?.sshPort,
    });
    if (remoteSpec) {
      const fetched = await fetchRemoteFile(remoteSpec, {
        forceRefresh: Boolean(body?.forceRefresh),
      });
      assertRemoteCachedFile(fetched.localPath);
      const st = setActiveFile(fetched.remote.displayUri, {
        mode: body?.mode || "auto",
        remote: fetched.remote,
        throwOnError: true,
      });
      return { status: 200, body: { ok: true, seq: st.seq, remote: fetched.remote } };
    }
    const { realPath } = authorizeFile(body?.path, {
      allowOutsideRoots: Boolean(body?.explicitUserPath),
    });
    const st = setActiveFile(realPath, { mode: body?.mode || "auto", throwOnError: true });
    return { status: 200, body: { ok: true, seq: st.seq } };
  } catch (err) {
    return {
      status: err?.statusCode || 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }
}

function handleSshHosts() {
  return {
    status: 200,
    body: { ok: true, hosts: listSshConfigHosts() },
  };
}

async function handleSshList(body = {}) {
  try {
    const spec = parseRemotePathSpec(body?.path || "~", {
      sshHost: body?.host || body?.sshHost,
      sshUser: body?.user || body?.sshUser,
      sshPort: body?.port || body?.sshPort,
      allowEmptyPath: true,
    });
    if (!spec) {
      return { status: 400, body: { ok: false, error: "请选择 SSH 主机或输入有效远端目录路径（如 myserver-sz:~/work）。" } };
    }
    const listed = await listRemoteFiles(spec, {
      query: body?.query || "",
      includeAll: Boolean(body?.includeAll),
      includeCode: Boolean(body?.includeCode || body?.includeAll),
      maxFiles: 200,
    });
    return { status: 200, body: { ok: true, ...listed } };
  } catch (err) {
    return {
      status: err?.statusCode || 500,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }
}

const MAX_PENDING_UPLOADS = 6;
const MAX_PENDING_TOTAL_BYTES = 60 * 1024 * 1024;
const MAX_SINGLE_CHUNK_BYTES = 4 * 1024 * 1024;
const MAX_INFLIGHT_BODY_BYTES = 72 * 1024 * 1024;
const completedChunkUploads = new Map(); // uploadId -> { filename, totalChunks, path, completedAt }
let inflightRequestBodyBytes = 0;

function getPendingUploadTotalBytes() {
  let sum = 0;
  for (const v of pendingChunkUploads.values()) sum += v.totalBytes || 0;
  return sum;
}

function handleUploadChunk(body = {}) {
  const uploadId = String(body.uploadId || "").trim();
  const filename = path.basename(String(body.filename || "file"));
  const chunkIndex = Number(body.chunkIndex);
  const totalChunks = Number(body.totalChunks);
  const base64 = body.base64 || "";

  if (!uploadId || uploadId.length > 80) {
    return { status: 400, body: { ok: false, error: "无效的 uploadId。" } };
  }
  if (isBlockedExecutable(filename) || isSensitivePath(filename)) {
    return { status: 403, body: { ok: false, error: "安全策略禁止导入可执行程序或敏感凭证文件。" } };
  }
  if (
    !Number.isInteger(chunkIndex) ||
    !Number.isInteger(totalChunks) ||
    chunkIndex < 0 ||
    totalChunks < 1 ||
    totalChunks > 80 ||
    chunkIndex >= totalChunks
  ) {
    return { status: 400, body: { ok: false, error: "无效的分块上传参数。" } };
  }
  if (!base64 || typeof base64 !== "string") {
    return { status: 400, body: { ok: false, error: "分块数据为空。" } };
  }
  // Check encoded base64 length BEFORE allocating Buffer
  const estBytes = Math.floor((base64.length * 3) / 4);
  if (estBytes > MAX_SINGLE_CHUNK_BYTES) {
    return { status: 413, body: { ok: false, error: "单个上传分块过大。" } };
  }
  const chunkBuf = Buffer.from(base64, "base64");
  if (chunkBuf.length > MAX_SINGLE_CHUNK_BYTES) {
    return { status: 413, body: { ok: false, error: "单个上传分块过大。" } };
  }

  // Prune stale unfinished & completed upload records
  const now = Date.now();
  for (const [k, v] of pendingChunkUploads.entries()) {
    if (now - v.createdAt > 10 * 60 * 1000) pendingChunkUploads.delete(k);
  }
  for (const [k, v] of completedChunkUploads.entries()) {
    if (now - v.completedAt > 60 * 1000) completedChunkUploads.delete(k);
  }

  // Idempotent retry support for already-completed final chunk (verifies metadata AND exact chunk SHA-256!)
  const doneEntry = completedChunkUploads.get(uploadId);
  if (doneEntry) {
    const retryHash = crypto.createHash("sha256").update(chunkBuf).digest("hex");
    if (
      doneEntry.filename !== filename ||
      doneEntry.totalChunks !== totalChunks ||
      doneEntry.chunkHashes?.[chunkIndex] !== retryHash
    ) {
      return { status: 409, body: { ok: false, error: "uploadId 已完成但重试分块元数据或内容冲突。" } };
    }
    return {
      status: 200,
      body: { ok: true, complete: true, path: doneEntry.path, name: doneEntry.filename },
    };
  }

  let entry = pendingChunkUploads.get(uploadId);
  if (!entry) {
    if (pendingChunkUploads.size >= MAX_PENDING_UPLOADS) {
      return { status: 429, body: { ok: false, error: "并发分块上传任务过多，请稍后重试。" } };
    }
    entry = {
      filename,
      chunks: new Array(totalChunks),
      totalChunks,
      received: 0,
      totalBytes: 0,
      createdAt: now,
    };
    pendingChunkUploads.set(uploadId, entry);
  } else if (entry.totalChunks !== totalChunks || entry.filename !== filename) {
    return { status: 409, body: { ok: false, error: "分块上传会话元数据冲突，请重新发起上传。" } };
  }

  const prevChunk = entry.chunks[chunkIndex];
  if (prevChunk) {
    // Byte-exact idempotency: accept identical retries, reject conflicting bytes on same chunkIndex
    if (Buffer.compare(prevChunk, chunkBuf) !== 0) {
      return { status: 409, body: { ok: false, error: `分块 #${chunkIndex} 内容与先前已接收数据冲突。` } };
    }
    return {
      status: 200,
      body: { ok: true, complete: false, received: entry.received, totalChunks },
    };
  }

  const deltaBytes = chunkBuf.length;
  if (entry.totalBytes + deltaBytes > MAX_BINARY_BYTES) {
    pendingChunkUploads.delete(uploadId);
    return { status: 413, body: { ok: false, error: "上传文件超过 50MB 上限。" } };
  }
  if (getPendingUploadTotalBytes() + deltaBytes > MAX_PENDING_TOTAL_BYTES) {
    pendingChunkUploads.delete(uploadId);
    return { status: 413, body: { ok: false, error: "分块上传全局缓存达到上限，请稍后重试。" } };
  }

  entry.received++;
  entry.chunks[chunkIndex] = chunkBuf;
  entry.totalBytes += deltaBytes;

  if (entry.received === totalChunks) {
    pendingChunkUploads.delete(uploadId);
    const chunkHashes = entry.chunks.map((c) => crypto.createHash("sha256").update(c).digest("hex"));
    const fullBuf = Buffer.concat(entry.chunks);
    const savedPath = saveUploadedFile(entry.filename, fullBuf);
    completedChunkUploads.set(uploadId, {
      filename: entry.filename,
      totalChunks,
      chunkHashes,
      path: savedPath,
      completedAt: now,
    });
    while (completedChunkUploads.size > 16) {
      const oldest = completedChunkUploads.keys().next().value;
      completedChunkUploads.delete(oldest);
    }
    return {
      status: 200,
      body: { ok: true, complete: true, path: savedPath, name: entry.filename },
    };
  }

  return {
    status: 200,
    body: { ok: true, complete: false, received: entry.received, totalChunks },
  };
}

let lastSidecarOpenUrlAt = 0;
let lastSidecarClipboardAt = 0;

async function handleOpenUrl(body = {}) {
  const now = performance.now();
  if (lastSidecarOpenUrlAt > 0 && now - lastSidecarOpenUrlAt < 300) {
    return { status: 429, body: { ok: false, error: "外链打开过于频繁，请稍后重试。" } };
  }
  const safeHref = parseSafeExternalHttpUrl(body?.url);
  if (!safeHref) {
    return { status: 400, body: { ok: false, error: "仅允许打开合法的 http:// 或 https:// 外部链接（禁止凭据及危险协议）。" } };
  }
  lastSidecarOpenUrlAt = now;
  const res = await openOsExternalUrl(safeHref);
  if (!res.ok) {
    return { status: 500, body: { ok: false, error: res.error || "打开外部链接失败。" } };
  }
  return { status: 200, body: { ok: true, url: safeHref } };
}

async function handleClipboardWrite(body = {}) {
  const now = performance.now();
  if (lastSidecarClipboardAt > 0 && now - lastSidecarClipboardAt < 150) {
    return { status: 429, body: { ok: false, error: "剪贴板写入过于频繁，请稍后重试。" } };
  }
  if (typeof body?.text !== "string") {
    return { status: 400, body: { ok: false, error: "缺少要复制的文本。" } };
  }
  if (body.text.length > 1024 * 1024 || Buffer.byteLength(body.text, "utf8") > 1024 * 1024) {
    return { status: 413, body: { ok: false, error: "复制文本超过 1 MiB 上限。" } };
  }
  lastSidecarClipboardAt = now;
  const res = await writeOsClipboardText(body.text);
  if (!res.ok) {
    return { status: 500, body: { ok: false, error: res.error || "写入系统剪贴板失败。" } };
  }
  return { status: 200, body: { ok: true } };
}

function handleViewState(body = {}) {
  const action = String(body?.action || "get");
  const key = typeof body?.key === "string" ? body.key.trim() : "";
  const fallbackKey = typeof body?.fallbackKey === "string" ? body.fallbackKey.trim() : "";
  if (!key && !fallbackKey) {
    return { status: 400, body: { ok: false, error: "缺少 view-state key。" } };
  }
  if (action === "save") {
    const saved = saveViewState(key, body?.viewState || {}, { fallbackKey });
    return { status: 200, body: { ok: Boolean(saved), viewState: saved || null } };
  }
  const viewState = getViewState(key, fallbackKey);
  return { status: 200, body: { ok: true, viewState: viewState || null } };
}

function handleSettings(body = {}) {
  try {
    const st = updateSettings(
      {
        ...(body.maxOpenTabs !== undefined ? { maxOpenTabs: body.maxOpenTabs } : {}),
        ...(body.layoutMode !== undefined ? { layoutMode: body.layoutMode } : {}),
        ...(body.autoUpdate !== undefined ? { autoUpdate: Boolean(body.autoUpdate) } : {}),
        ...(body.defaultTrustHtmlInteractive !== undefined
          ? { defaultTrustHtmlInteractive: Boolean(body.defaultTrustHtmlInteractive) }
          : {}),
      },
      { throwOnError: true }
    );
    return { status: 200, body: { ok: true, settings: st.settings } };
  } catch (err) {
    return {
      status: 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }
}

function handleUpdateStatus() {
  return { status: 200, body: getUpdateStateSnapshot(PLUGIN_ROOT) };
}

async function handleCheckUpdate(body = {}) {
  const res = await checkForUpdates({
    force: body?.force !== false,
    pluginRoot: PLUGIN_ROOT,
  });
  return { status: 200, body: res };
}

async function handleApplyUpdate(scheduleRestart = null) {
  const res = await performPluginUpdate({
    isAuto: false,
    pluginRoot: PLUGIN_ROOT,
    scheduleRestart,
  });
  return { status: 200, body: res };
}

async function handleState() {
  const { viewStates: _ignoredViewStates, ...publicState } = readState();
  const capabilities = getCachedOfficeCapabilities();
  return {
    status: 200,
    body: {
      ok: true,
      version: VERSION,
      ...publicState,
      capabilities,
    },
  };
}

async function startSidecarSdkMode() {
  const { SidecarApp, Response } = await import("sidecar_sdk");
  const app = new SidecarApp();

  const jsonResp = (result) =>
    new Response(JSON.stringify(result.body), {
      contentType: "application/json; charset=utf-8",
      status: result.status || 200,
      headers: { "Cache-Control": "no-store" },
    });

  app.page("/", () => {
    return new Response(readIndexHtml("aux", true), {
      contentType: "text/html; charset=utf-8",
      status: 200,
      headers: NO_STORE_HEADERS,
    });
  });

  app.page("/full", () => {
    return new Response(readIndexHtml("sidebar", true), {
      contentType: "text/html; charset=utf-8",
      status: 200,
      headers: NO_STORE_HEADERS,
    });
  });

  app.page("/boot-aux.js", () => {
    return new Response(buildBootScript("aux", true), {
      contentType: "application/javascript; charset=utf-8",
      status: 200,
      headers: NO_STORE_HEADERS,
    });
  });

  app.page("/boot-sidebar.js", () => {
    return new Response(buildBootScript("sidebar", true), {
      contentType: "application/javascript; charset=utf-8",
      status: 200,
      headers: NO_STORE_HEADERS,
    });
  });

  for (const [routePath, info] of Object.entries(STATIC_ROUTES)) {
    app.page(routePath, () => {
      return new Response(readStaticText(info.file), {
        contentType: info.contentType,
        status: 200,
        headers: info.noStore ? NO_STORE_HEADERS : { "Cache-Control": "public, max-age=3600" },
      });
    });
  }

  let closing = false;
  const shutdown = async () => {
    if (closing) return;
    closing = true;
    try {
      await app.close?.();
    } catch {
      // ignore
    }
    process.exit(0);
  };
  let restartScheduled = false;
  const scheduleSidecarRestart = () => {
    if (restartScheduled) return;
    restartScheduled = true;
    // Wait until HTTP JSON response flushes cleanly before triggering host MCP/Sidecar refresh
    setTimeout(async () => {
      const refreshed = await triggerHostMcpRefresh();
      if (!refreshed) {
        await shutdown();
      }
    }, 500);
  };

  app.api(
    "/api/health",
    async () =>
      jsonResp({
        status: 200,
        body: { ok: true, version: VERSION, capabilities: await detectOfficeCapabilities() },
      }),
    "GET"
  );
  app.api("/api/state", async () => jsonResp(await handleState()), "GET");
  app.api("/api/update-status", async () => jsonResp(handleUpdateStatus()), "GET");
  app.api("/api/check-update", async (data) => jsonResp(await handleCheckUpdate(data || {})), "POST");
  app.api(
    "/api/apply-update",
    async () => jsonResp(await handleApplyUpdate(scheduleSidecarRestart)),
    "POST"
  );
  app.api("/api/files", async (data) => jsonResp(await handleFiles(data || {})), "POST");
  app.api("/api/preview", async (data) => jsonResp(await handlePreview(data || {})), "POST");
  app.api("/api/ppt-slide", async (data) => jsonResp(await handlePptSlide(data || {})), "POST");
  app.api("/api/watch", async (data) => jsonResp(handleWatch(data || {})), "POST");
  app.api("/api/upload", async (data) => jsonResp(handleUpload(data || {})), "POST");
  app.api("/api/upload-chunk", async (data) => jsonResp(handleUploadChunk(data || {})), "POST");
  app.api("/api/open-external", async (data) => jsonResp(await handleOpenExternal(data || {})), "POST");
  app.api("/api/open-url", async (data) => jsonResp(await handleOpenUrl(data || {})), "POST");
  app.api("/api/resolve-link", async (data) => jsonResp(handleResolveLink(data || {})), "POST");
  app.api("/api/clipboard", async (data) => jsonResp(await handleClipboardWrite(data || {})), "POST");
  app.api("/api/set-active", async (data) => jsonResp(await handleSetActive(data || {})), "POST");
  app.api("/api/view-state", async (data) => jsonResp(handleViewState(data || {})), "POST");
  app.api("/api/settings", async (data) => jsonResp(handleSettings(data || {})), "POST");
  app.api("/api/ssh/hosts", async () => jsonResp(handleSshHosts()), "GET");
  app.api("/api/ssh/list", async (data) => jsonResp(await handleSshList(data || {})), "POST");

  process.once("SIGINT", shutdown);
  process.once("SIGTERM", shutdown);

  await app.run();
  startBackgroundAutoUpdateLoop({ pluginRoot: PLUGIN_ROOT, scheduleRestart: scheduleSidecarRestart });
}

function getRouteMaxJsonBytes(pathname) {
  if (pathname === "/api/upload") return MAX_JSON_BODY_BYTES; // 70 MB (50 MB raw + base64)
  if (pathname === "/api/upload-chunk") return 7 * 1024 * 1024; // 4 MB chunk (~5.33 MB base64) + JSON envelope
  return 2 * 1024 * 1024; // All regular control/query APIs
}

function readRequestJson(req, maxBytes = MAX_JSON_BODY_BYTES) {
  return new Promise((resolve, reject) => {
    const contentLen = Number(req.headers["content-length"] || 0);
    if (Number.isFinite(contentLen) && contentLen > maxBytes) {
      reject(Object.assign(new Error("Request payload too large"), { statusCode: 413 }));
      req.resume();
      return;
    }
    if (Number.isFinite(contentLen) && inflightRequestBodyBytes + contentLen > MAX_INFLIGHT_BODY_BYTES) {
      reject(Object.assign(new Error("Concurrent request body budget exceeded"), { statusCode: 429 }));
      req.resume();
      return;
    }
    const chunks = [];
    let total = 0;
    let settled = false;
    const releaseBudget = () => {
      inflightRequestBodyBytes = Math.max(0, inflightRequestBodyBytes - total);
      total = 0;
    };
    const fail = (err) => {
      if (settled) return;
      settled = true;
      releaseBudget();
      reject(err);
    };
    req.on("data", (chunk) => {
      if (settled) return;
      total += chunk.length;
      inflightRequestBodyBytes += chunk.length;
      if (total > maxBytes) {
        fail(Object.assign(new Error("Request payload too large"), { statusCode: 413 }));
        req.destroy();
        return;
      }
      if (inflightRequestBodyBytes > MAX_INFLIGHT_BODY_BYTES) {
        fail(Object.assign(new Error("Concurrent request body budget exceeded"), { statusCode: 429 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on("end", () => {
      if (settled) return;
      settled = true;
      try {
        if (chunks.length === 0) return resolve({});
        resolve(JSON.parse(Buffer.concat(chunks).toString("utf8")));
      } catch (err) {
        reject(Object.assign(new Error(`Invalid JSON body: ${err.message}`), { statusCode: 400 }));
      } finally {
        releaseBudget();
      }
    });
    req.on("close", () => {
      if (!settled) releaseBudget();
    });
    req.on("error", fail);
  });
}

function isAllowedLoopbackHost(hostHeader, actualPort) {
  if (!hostHeader || typeof hostHeader !== "string") return false;
  const h = hostHeader.trim().toLowerCase();
  return (
    h === `127.0.0.1:${actualPort}` ||
    h === `localhost:${actualPort}` ||
    h === `[::1]:${actualPort}`
  );
}

function isAllowedLoopbackOrigin(originHeader, actualPort) {
  if (!originHeader) return true; // non-browser clients (curl/tests) omit Origin
  const o = String(originHeader).trim().toLowerCase();
  return (
    o === `http://127.0.0.1:${actualPort}` ||
    o === `http://localhost:${actualPort}` ||
    o === `http://[::1]:${actualPort}`
  );
}

async function startStandaloneMode(port) {
  const authToken = crypto.randomBytes(24).toString("hex");
  let actualPort = port;

  const server = http.createServer(async (req, res) => {
    const sendJson = (result) => {
      res.writeHead(result.status || 200, {
        "Content-Type": "application/json; charset=utf-8",
        "Cache-Control": "no-store",
        "X-Content-Type-Options": "nosniff",
      });
      res.end(JSON.stringify(result.body));
    };

    // Anti-DNS-rebinding & anti-CSRF checks BEFORE parsing body
    if (!isAllowedLoopbackHost(req.headers.host, actualPort)) {
      return sendJson({ status: 403, body: { ok: false, error: "Forbidden Host header." } });
    }
    if (!isAllowedLoopbackOrigin(req.headers.origin, actualPort)) {
      return sendJson({ status: 403, body: { ok: false, error: "Cross-origin requests are forbidden." } });
    }

    const url = new URL(req.url || "/", `http://127.0.0.1:${actualPort}`);
    const pathname = url.pathname;

    try {
      if (req.method === "GET" && (pathname === "/" || pathname === "/full")) {
        const html = readIndexHtml(pathname === "/full" ? "sidebar" : "aux", false);
        res.writeHead(200, {
          "Content-Type": "text/html; charset=utf-8",
          "Cache-Control": "no-store",
          "X-Content-Type-Options": "nosniff",
        });
        res.end(html);
        return;
      }
      if (req.method === "GET" && (pathname === "/boot-aux.js" || pathname === "/boot-sidebar.js")) {
        const mode = pathname === "/boot-sidebar.js" ? "sidebar" : "aux";
        res.writeHead(200, {
          "Content-Type": "application/javascript; charset=utf-8",
          "Cache-Control": "no-store",
          "X-Content-Type-Options": "nosniff",
        });
        res.end(buildBootScript(mode, false, authToken));
        return;
      }
      if (req.method === "GET" && STATIC_ROUTES[pathname]) {
        const info = STATIC_ROUTES[pathname];
        const content = readStaticText(info.file);
        res.writeHead(200, {
          "Content-Type": info.contentType,
          "Cache-Control": info.noStore ? "no-store" : "public, max-age=3600",
          "X-Content-Type-Options": "nosniff",
        });
        res.end(content);
        return;
      }
      if (req.method === "GET" && pathname === "/api/health") {
        sendJson({
          status: 200,
          body: { ok: true, version: VERSION, capabilities: await detectOfficeCapabilities() },
        });
        return;
      }

      // All other /api/* endpoints in standalone mode require per-process bearer token
      if (pathname.startsWith("/api/")) {
        const supplied = String(req.headers["x-rich-preview-token"] || "");
        const expectedBuf = Buffer.from(authToken, "utf8");
        const suppliedBuf = Buffer.from(supplied, "utf8");
        const tokenValid =
          suppliedBuf.length === expectedBuf.length &&
          crypto.timingSafeEqual(suppliedBuf, expectedBuf);
        if (!tokenValid) {
          return sendJson({
            status: 401,
            body: { ok: false, error: "Missing or invalid X-Rich-Preview-Token." },
          });
        }
      }

      if (req.method === "GET" && pathname === "/api/state") {
        sendJson(await handleState());
        return;
      }
      if (req.method === "GET" && pathname === "/api/update-status") {
        sendJson(handleUpdateStatus());
        return;
      }
      if (req.method === "GET" && pathname === "/api/ssh/hosts") {
        sendJson(handleSshHosts());
        return;
      }
      if (req.method === "POST") {
        const body = await readRequestJson(req, getRouteMaxJsonBytes(pathname));
        if (pathname === "/api/files") return sendJson(await handleFiles(body));
        if (pathname === "/api/preview") return sendJson(await handlePreview(body));
        if (pathname === "/api/ppt-slide") return sendJson(await handlePptSlide(body));
        if (pathname === "/api/watch") return sendJson(handleWatch(body));
        if (pathname === "/api/upload") return sendJson(handleUpload(body));
        if (pathname === "/api/upload-chunk") return sendJson(handleUploadChunk(body));
        if (pathname === "/api/open-external") return sendJson(await handleOpenExternal(body));
        if (pathname === "/api/open-url") return sendJson(await handleOpenUrl(body));
        if (pathname === "/api/resolve-link") return sendJson(handleResolveLink(body));
        if (pathname === "/api/clipboard") return sendJson(await handleClipboardWrite(body));
        if (pathname === "/api/set-active") return sendJson(await handleSetActive(body));
        if (pathname === "/api/view-state") return sendJson(handleViewState(body));
        if (pathname === "/api/settings") return sendJson(handleSettings(body));
        if (pathname === "/api/ssh/list") return sendJson(await handleSshList(body));
        if (pathname === "/api/check-update") return sendJson(await handleCheckUpdate(body));
        if (pathname === "/api/apply-update") return sendJson(await handleApplyUpdate(null));
      }
      res.writeHead(404, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ ok: false, error: `Not found: ${pathname}` }));
    } catch (err) {
      if (res.headersSent) {
        try {
          res.end();
        } catch {
          // ignore
        }
        return;
      }
      sendJson({
        status: err?.statusCode || 500,
        body: { ok: false, error: err instanceof Error ? err.message : String(err) },
      });
    }
  });

  await new Promise((resolve) => server.listen(port, "127.0.0.1", resolve));
  const addr = server.address();
  actualPort = typeof addr === "object" && addr ? addr.port : port;
  process.stdout.write(`http://127.0.0.1:${actualPort}\n`);
  process.stdout.write(`RICH_PREVIEW_TOKEN=${authToken}\n`);

  const close = () => {
    server.close(() => process.exit(0));
  };
  process.once("SIGINT", close);
  process.once("SIGTERM", close);
}

function parseStandalonePort(argv) {
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--standalone-port" && argv[i + 1] !== undefined) {
      return Number(argv[i + 1]);
    }
    if (a.startsWith("--standalone-port=")) {
      return Number(a.slice("--standalone-port=".length));
    }
  }
  return null;
}

const standalonePort = parseStandalonePort(process.argv.slice(2));
// Warm Office COM capabilities in the background without blocking startup or fast formats
warmOfficeCapabilities();
if (standalonePort !== null && Number.isInteger(standalonePort) && standalonePort >= 0) {
  startStandaloneMode(standalonePort).catch((err) => {
    console.error(`[rich-preview] standalone startup error: ${err?.message || err}`);
    process.exit(1);
  });
} else {
  startSidecarSdkMode().catch((err) => {
    console.error(`[rich-preview] sidecar startup error: ${err?.message || err}`);
    process.exit(1);
  });
}

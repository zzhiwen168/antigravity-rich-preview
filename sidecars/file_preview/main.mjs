#!/usr/bin/env node
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { fileURLToPath } from "node:url";

import {
  getDataPaths,
  mergeWorkspaceRoots,
  normalizeFilePath,
  readState,
  recordRecentFile,
  saveUploadedFile,
  setActiveFile,
  updateSettings,
} from "./lib/shared-state.mjs";
import {
  assertReadablePreviewFile,
  assertRevealableFile,
  isBlockedExecutable,
  isSensitivePath,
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

const VERSION = typeof __RP_VERSION__ !== "undefined" ? __RP_VERSION__ : "1.3.0";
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
const pendingChunkUploads = new Map(); // uploadId -> { filename, chunks, totalChunks, received, totalBytes, createdAt }
const PLUGIN_ROOT = resolvePluginRoot(SIDECAR_ROOT);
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
  for (const r of state.workspaceRoots || []) {
    if (r) roots.add(r);
  }
  if (state.activeFile) {
    roots.add(path.dirname(state.activeFile));
  }
  for (const rec of state.recentFiles || []) {
    if (rec && rec.path) roots.add(path.dirname(rec.path));
  }
  return Array.from(roots);
}

function authorizeFile(rawPath, options = {}) {
  const absPath = normalizeFilePath(rawPath || "");
  if (!absPath) {
    throw Object.assign(new Error("请提供有效的文件路径。"), { statusCode: 400 });
  }
  const state = readState();
  const allowedRoots = getAllowedRoots(state);
  return assertReadablePreviewFile(absPath, {
    allowedRoots,
    allowOutsideRoots: Boolean(options.allowOutsideRoots),
  });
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
  try {
    const checked = authorizeFile(body.path, {
      allowOutsideRoots: Boolean(body.explicitUserPath),
    });
    realPath = checked.realPath;
    st = checked.stat;
  } catch (err) {
    return {
      status: err?.statusCode || 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }

  const ext = path.extname(realPath).toLowerCase();
  const rawName = path.basename(realPath);
  const name = rawName.replace(/^\d{12,15}_[0-9a-f]{6,10}_/i, "") || rawName;
  const category = classifyFile(realPath);
  const mode = body.mode || "auto";
  // Only block on Office COM detection when actually opening PPT/Word; fast formats return immediately!
  const caps =
    category === "ppt" || category === "word"
      ? await detectOfficeCapabilities()
      : getCachedOfficeCapabilities();

  if (body.recordRecent !== false) {
    try {
      if (body.syncActive) {
        setActiveFile(realPath, { mode });
      } else {
        recordRecentFile(realPath);
      }
    } catch {
      // ignore state write error
    }
  }

  const meta = {
    path: realPath,
    name,
    ext,
    category,
    size: st.size,
    mtimeMs: st.mtimeMs,
    capabilities: caps,
  };

  try {
    // 1. HTML
    if (category === "html") {
      const rendered = renderHtmlFile(realPath, {
        inlineScripts: body.inlineScripts !== false,
      });
      return { status: 200, body: { ok: true, meta, data: rendered } };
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
          lruSet(
            pptCacheByFile,
            realPath.toLowerCase(),
            { cacheDir, mtimeMs: st.mtimeMs, size: st.size, manifest },
            MAX_PPT_CACHE_ENTRIES
          );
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
  let entry = pptCacheByFile.get(key);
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

  const slideMeta = entry.manifest.slides?.find((s) => s.index === index);
  if (!slideMeta || !/^slide_\d{3,}\.png$/.test(slideMeta.file)) {
    return { status: 404, body: { ok: false, error: `未找到第 ${index} 页幻灯片。` } };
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
  const roots =
    Array.isArray(body.roots) && body.roots.length > 0
      ? body.roots.map(normalizeFilePath).filter(Boolean)
      : state.workspaceRoots;

  const files = scanWorkspaces(roots, {
    query: body.query || "",
    includeCode: Boolean(body.includeCode),
    includeAll: Boolean(body.includeAll),
    maxDepth: 5,
    maxFiles: body.includeAll ? 600 : 400,
  });

  const existingRecent = state.recentFiles.filter((r) => {
    try {
      return (
        r &&
        r.path &&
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

function handleWatch(body = {}) {
  try {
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

function handleOpenExternal(body = {}) {
  // Security hardening: NEVER directly execute arbitrary files; only reveal/select in OS file manager!
  let realPath;
  try {
    const absPath = normalizeFilePath(body.path || "");
    const state = readState();
    const checked = assertRevealableFile(absPath, {
      allowedRoots: getAllowedRoots(state),
      allowOutsideRoots: false,
    });
    realPath = checked.realPath;
  } catch (err) {
    return {
      status: err?.statusCode || 400,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }

  try {
    if (process.platform === "win32") {
      execFile("explorer.exe", [`/select,${realPath}`], { windowsHide: true }, () => {});
    } else if (process.platform === "darwin") {
      execFile("open", ["-R", realPath], () => {});
    } else {
      execFile("xdg-open", [path.dirname(realPath)], () => {});
    }
    return { status: 200, body: { ok: true, action: "revealed" } };
  } catch (err) {
    return {
      status: 500,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }
}

function handleSetActive(body = {}) {
  try {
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

function handleSettings(body = {}) {
  try {
    const st = updateSettings(
      {
        ...(body.maxOpenTabs !== undefined ? { maxOpenTabs: body.maxOpenTabs } : {}),
        ...(body.layoutMode !== undefined ? { layoutMode: body.layoutMode } : {}),
        ...(body.autoUpdate !== undefined ? { autoUpdate: Boolean(body.autoUpdate) } : {}),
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
  const state = readState();
  const capabilities = getCachedOfficeCapabilities();
  return {
    status: 200,
    body: {
      ok: true,
      version: VERSION,
      ...state,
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
  app.api("/api/open-external", async (data) => jsonResp(handleOpenExternal(data || {})), "POST");
  app.api("/api/set-active", async (data) => jsonResp(handleSetActive(data || {})), "POST");
  app.api("/api/settings", async (data) => jsonResp(handleSettings(data || {})), "POST");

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
      if (req.method === "POST") {
        const body = await readRequestJson(req, getRouteMaxJsonBytes(pathname));
        if (pathname === "/api/files") return sendJson(await handleFiles(body));
        if (pathname === "/api/preview") return sendJson(await handlePreview(body));
        if (pathname === "/api/ppt-slide") return sendJson(await handlePptSlide(body));
        if (pathname === "/api/watch") return sendJson(handleWatch(body));
        if (pathname === "/api/upload") return sendJson(handleUpload(body));
        if (pathname === "/api/upload-chunk") return sendJson(handleUploadChunk(body));
        if (pathname === "/api/open-external") return sendJson(handleOpenExternal(body));
        if (pathname === "/api/set-active") return sendJson(handleSetActive(body));
        if (pathname === "/api/settings") return sendJson(handleSettings(body));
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

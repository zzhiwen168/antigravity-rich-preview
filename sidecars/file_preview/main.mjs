#!/usr/bin/env node
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { execFile } from "node:child_process";
import { fileURLToPath } from "node:url";

import {
  mergeWorkspaceRoots,
  normalizeFilePath,
  readState,
  recordRecentFile,
  saveUploadedFile,
  setActiveFile,
} from "./lib/shared-state.mjs";
import { classifyFile, scanWorkspaces } from "./lib/file-scanner.mjs";
import { renderHtmlFile } from "./lib/html-renderer.mjs";
import {
  convertOfficeToPdf,
  convertPptWithOfficeCom,
  detectOfficeCapabilities,
} from "./lib/office-com.mjs";
import { renderPptxOoxml } from "./lib/pptx-ooxml.mjs";
import { renderSpreadsheet } from "./lib/excel-renderer.mjs";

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

const VERSION = "1.2.0";
const MAX_BINARY_BYTES = 50 * 1024 * 1024;
const MAX_TEXT_BYTES = 4 * 1024 * 1024;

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
  },
  "/app.js": {
    file: path.join(UI_DIR, "app.js"),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/jszip.min.js": {
    file: resolveVendor("jszip.min.js", ["jszip", "dist", "jszip.min.js"]),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/docx-preview.min.js": {
    file: resolveVendor("docx-preview.min.js", ["docx-preview", "dist", "docx-preview.min.js"]),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/pdf.min.mjs": {
    file: resolveVendor("pdf.min.mjs", ["pdfjs-dist", "build", "pdf.min.mjs"]),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/pdf.worker.min.mjs": {
    file: resolveVendor("pdf.worker.min.mjs", ["pdfjs-dist", "build", "pdf.worker.min.mjs"]),
    contentType: "application/javascript; charset=utf-8",
  },
  "/vendor/marked.min.js": {
    file: resolveVendor("marked.min.js", ["marked", "marked.min.js"]),
    contentType: "application/javascript; charset=utf-8",
  },
};

const pptCacheByFile = new Map();

function readIndexHtml(viewMode, isSidecarEnv) {
  let html = fs.readFileSync(path.join(UI_DIR, "index.html"), "utf8");
  const bootTag = `<script>window.__RICH_PREVIEW_BOOT__=${JSON.stringify({
    viewMode,
    isSidecarEnv,
    version: VERSION,
  })};</script>`;
  const preloadTag = isSidecarEnv ? '<script src="/preload.js"></script>\n' : "";
  html = html.replace("<!--__BOOT_INJECT__-->", `${preloadTag}${bootTag}`);
  return html;
}

function readStaticText(filePath) {
  return fs.readFileSync(filePath, "utf8");
}

async function handlePreview(body = {}) {
  const rawPath = body.path || "";
  const absPath = normalizeFilePath(rawPath);
  if (!absPath) {
    return { status: 400, body: { ok: false, error: "请提供有效的文件路径。" } };
  }
  if (!fs.existsSync(absPath)) {
    return { status: 404, body: { ok: false, error: `文件不存在：${absPath}` } };
  }
  const st = fs.statSync(absPath);
  if (!st.isFile()) {
    return { status: 400, body: { ok: false, error: `目标不是文件：${absPath}` } };
  }

  const ext = path.extname(absPath).toLowerCase();
  const name = path.basename(absPath);
  const category = classifyFile(absPath);
  const mode = body.mode || "auto";
  const caps = await detectOfficeCapabilities();

  if (body.recordRecent !== false) {
    try {
      if (body.syncActive) {
        setActiveFile(absPath, { mode });
      } else {
        recordRecentFile(absPath);
      }
    } catch {
      // ignore state write error
    }
  }

  const meta = {
    path: absPath,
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
      const rendered = renderHtmlFile(absPath);
      return { status: 200, body: { ok: true, meta, data: rendered } };
    }

    // 2. PPT / PPTX
    if (category === "ppt") {
      const canUseOffice = caps.powerpointCom || Boolean(caps.libreOfficePath);

      if (mode === "fast" && ext === ".pptx") {
        const fast = await renderPptxOoxml(absPath);
        return {
          status: 200,
          body: { ok: true, meta, data: { ...fast, canUseOffice } },
        };
      }

      let officeErr = null;
      if (caps.powerpointCom) {
        try {
          const { cacheDir, manifest, fromCache } = await convertPptWithOfficeCom(absPath);
          pptCacheByFile.set(absPath.toLowerCase(), {
            cacheDir,
            mtimeMs: st.mtimeMs,
            size: st.size,
            manifest,
          });
          let firstSlideDataUri = null;
          if (manifest.slides && manifest.slides.length > 0) {
            const firstPng = path.join(cacheDir, manifest.slides[0].file);
            if (fs.existsSync(firstPng)) {
              firstSlideDataUri = `data:image/png;base64,${fs.readFileSync(firstPng).toString("base64")}`;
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
          const { pdfPath, engine, fromCache } = await convertOfficeToPdf(absPath, "ppt");
          const pdfBuf = fs.readFileSync(pdfPath);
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
        const fast = await renderPptxOoxml(absPath);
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
      const canUseOfficePdf = caps.wordCom || Boolean(caps.libreOfficePath);
      const wantOffice = mode === "office" || ext === ".doc" || ext === ".rtf";

      if (!wantOffice && ext === ".docx") {
        if (st.size > MAX_BINARY_BYTES) {
          return { status: 413, body: { ok: false, meta, error: "DOCX 文件超过 50MB 上限。" } };
        }
        const buf = fs.readFileSync(absPath);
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
        const { pdfPath, engine, fromCache } = await convertOfficeToPdf(absPath, "word");
        const pdfBuf = fs.readFileSync(pdfPath);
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
          const buf = fs.readFileSync(absPath);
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
      const data = renderSpreadsheet(absPath, {
        sheet: body.sheet,
        page: body.page,
        pageSize: body.pageSize,
      });
      return { status: 200, body: { ok: true, meta, data } };
    }

    // 5. PDF
    if (category === "pdf") {
      if (st.size > MAX_BINARY_BYTES) {
        return { status: 413, body: { ok: false, meta, error: "PDF 文件超过 50MB 上限。" } };
      }
      const buf = fs.readFileSync(absPath);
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

    // 6. Markdown
    if (category === "markdown") {
      const raw = fs.readFileSync(absPath, "utf8").replace(/^\uFEFF/, "");
      const truncated = raw.length > MAX_TEXT_BYTES;
      return {
        status: 200,
        body: {
          ok: true,
          meta,
          data: {
            kind: "markdown",
            content: truncated ? raw.slice(0, MAX_TEXT_BYTES) : raw,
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
      const buf = fs.readFileSync(absPath);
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

    // 8. Text / JSON / Code fallback
    const buf = fs.readFileSync(absPath);
    const truncated = buf.length > MAX_TEXT_BYTES;
    const text = (truncated ? buf.subarray(0, MAX_TEXT_BYTES) : buf).toString("utf8");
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
  const absPath = normalizeFilePath(body.path || "");
  const index = Number(body.index || 1);
  if (!absPath || !Number.isInteger(index) || index < 1) {
    return { status: 400, body: { ok: false, error: "无效的幻灯片请求参数。" } };
  }
  if (!fs.existsSync(absPath)) {
    return { status: 404, body: { ok: false, error: "原 PPT 文件不存在。" } };
  }
  const st = fs.statSync(absPath);
  let entry = pptCacheByFile.get(absPath.toLowerCase());
  if (!entry || entry.mtimeMs !== st.mtimeMs || entry.size !== st.size) {
    const converted = await convertPptWithOfficeCom(absPath);
    entry = {
      cacheDir: converted.cacheDir,
      mtimeMs: st.mtimeMs,
      size: st.size,
      manifest: converted.manifest,
    };
    pptCacheByFile.set(absPath.toLowerCase(), entry);
  }

  const slideMeta = entry.manifest.slides?.find((s) => s.index === index);
  if (!slideMeta || !/^slide_\d{3}\.png$/.test(slideMeta.file)) {
    return { status: 404, body: { ok: false, error: `未找到第 ${index} 页幻灯片。` } };
  }
  const imgPath = path.join(entry.cacheDir, slideMeta.file);
  if (!fs.existsSync(imgPath)) {
    return { status: 404, body: { ok: false, error: `幻灯片缓存文件丢失：第 ${index} 页。` } };
  }
  const dataUri = `data:image/png;base64,${fs.readFileSync(imgPath).toString("base64")}`;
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
    maxDepth: 5,
    maxFiles: 400,
  });

  const existingRecent = state.recentFiles.filter((r) => {
    try {
      return r && r.path && fs.existsSync(r.path);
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
  const absPath = normalizeFilePath(body.path || "");
  if (!absPath) return { status: 200, body: { ok: true, exists: false } };
  try {
    const st = fs.statSync(absPath);
    return {
      status: 200,
      body: { ok: true, exists: true, mtimeMs: st.mtimeMs, size: st.size },
    };
  } catch {
    return { status: 200, body: { ok: true, exists: false } };
  }
}

function handleUpload(body = {}) {
  const filename = body.filename || "file";
  const base64 = body.base64 || "";
  if (!base64 || typeof base64 !== "string") {
    return { status: 400, body: { ok: false, error: "上传数据为空。" } };
  }
  const buf = Buffer.from(base64, "base64");
  if (buf.length > MAX_BINARY_BYTES) {
    return { status: 413, body: { ok: false, error: "上传文件超过 50MB 上限。" } };
  }
  const savedPath = saveUploadedFile(filename, buf);
  return {
    status: 200,
    body: { ok: true, path: savedPath, name: path.basename(filename) },
  };
}

function handleOpenExternal(body = {}) {
  const absPath = normalizeFilePath(body.path || "");
  if (!absPath || !fs.existsSync(absPath)) {
    return { status: 404, body: { ok: false, error: "文件不存在。" } };
  }
  try {
    if (process.platform === "win32") {
      execFile("explorer.exe", [absPath], { windowsHide: true }, () => {});
    } else if (process.platform === "darwin") {
      execFile("open", [absPath], () => {});
    } else {
      execFile("xdg-open", [absPath], () => {});
    }
    return { status: 200, body: { ok: true } };
  } catch (err) {
    return {
      status: 500,
      body: { ok: false, error: err instanceof Error ? err.message : String(err) },
    };
  }
}

async function handleState() {
  const state = readState();
  const capabilities = await detectOfficeCapabilities();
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
      headers: { "Cache-Control": "no-store" },
    });
  });

  app.page("/full", () => {
    return new Response(readIndexHtml("sidebar", true), {
      contentType: "text/html; charset=utf-8",
      status: 200,
      headers: { "Cache-Control": "no-store" },
    });
  });

  for (const [routePath, info] of Object.entries(STATIC_ROUTES)) {
    app.page(routePath, () => {
      return new Response(readStaticText(info.file), {
        contentType: info.contentType,
        status: 200,
        headers: { "Cache-Control": "public, max-age=300" },
      });
    });
  }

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
  app.api("/api/files", async (data) => jsonResp(await handleFiles(data || {})), "POST");
  app.api("/api/preview", async (data) => jsonResp(await handlePreview(data || {})), "POST");
  app.api("/api/ppt-slide", async (data) => jsonResp(await handlePptSlide(data || {})), "POST");
  app.api("/api/watch", async (data) => jsonResp(handleWatch(data || {})), "POST");
  app.api("/api/upload", async (data) => jsonResp(handleUpload(data || {})), "POST");
  app.api("/api/open-external", async (data) => jsonResp(handleOpenExternal(data || {})), "POST");
  app.api(
    "/api/set-active",
    async (data) => {
      const st = setActiveFile(data?.path || "", { mode: data?.mode || "auto" });
      return jsonResp({ status: 200, body: { ok: true, seq: st.seq } });
    },
    "POST"
  );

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
  process.once("SIGINT", shutdown);
  process.once("SIGTERM", shutdown);

  await app.run();
}

function readRequestJson(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    req.on("data", (chunk) => {
      total += chunk.length;
      if (total > 80 * 1024 * 1024) {
        reject(new Error("Request payload too large"));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on("end", () => {
      if (chunks.length === 0) return resolve({});
      try {
        resolve(JSON.parse(Buffer.concat(chunks).toString("utf8")));
      } catch (err) {
        reject(err);
      }
    });
    req.on("error", reject);
  });
}

async function startStandaloneMode(port) {
  const server = http.createServer(async (req, res) => {
    const url = new URL(req.url || "/", "http://127.0.0.1");
    const pathname = url.pathname;

    const sendJson = (result) => {
      res.writeHead(result.status || 200, {
        "Content-Type": "application/json; charset=utf-8",
        "Cache-Control": "no-store",
      });
      res.end(JSON.stringify(result.body));
    };

    try {
      if (req.method === "GET" && (pathname === "/" || pathname === "/full")) {
        const html = readIndexHtml(pathname === "/full" ? "sidebar" : "aux", false);
        res.writeHead(200, {
          "Content-Type": "text/html; charset=utf-8",
          "Cache-Control": "no-store",
        });
        res.end(html);
        return;
      }
      if (req.method === "GET" && STATIC_ROUTES[pathname]) {
        const info = STATIC_ROUTES[pathname];
        res.writeHead(200, { "Content-Type": info.contentType });
        res.end(readStaticText(info.file));
        return;
      }
      if (req.method === "GET" && pathname === "/api/health") {
        sendJson({
          status: 200,
          body: { ok: true, version: VERSION, capabilities: await detectOfficeCapabilities() },
        });
        return;
      }
      if (req.method === "GET" && pathname === "/api/state") {
        sendJson(await handleState());
        return;
      }
      if (req.method === "POST") {
        const body = await readRequestJson(req);
        if (pathname === "/api/files") return sendJson(await handleFiles(body));
        if (pathname === "/api/preview") return sendJson(await handlePreview(body));
        if (pathname === "/api/ppt-slide") return sendJson(await handlePptSlide(body));
        if (pathname === "/api/watch") return sendJson(handleWatch(body));
        if (pathname === "/api/upload") return sendJson(handleUpload(body));
        if (pathname === "/api/open-external") return sendJson(handleOpenExternal(body));
        if (pathname === "/api/set-active") {
          const st = setActiveFile(body?.path || "", { mode: body?.mode || "auto" });
          return sendJson({ status: 200, body: { ok: true, seq: st.seq } });
        }
      }
      res.writeHead(404, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify({ ok: false, error: `Not found: ${pathname}` }));
    } catch (err) {
      sendJson({
        status: 500,
        body: { ok: false, error: err instanceof Error ? err.message : String(err) },
      });
    }
  });

  await new Promise((resolve) => server.listen(port, "127.0.0.1", resolve));
  const addr = server.address();
  const actualPort = typeof addr === "object" && addr ? addr.port : port;
  process.stdout.write(`http://127.0.0.1:${actualPort}\n`);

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

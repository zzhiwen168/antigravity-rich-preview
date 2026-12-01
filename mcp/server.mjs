#!/usr/bin/env node
import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import readline from "node:readline";
import { fileURLToPath } from "node:url";

import {
  getDataPaths,
  mergeWorkspaceRoots,
  normalizeFilePath,
  saveUploadedFile,
  setActiveFile,
} from "../sidecars/file_preview/lib/shared-state.mjs";
import { classifyFile, scanWorkspaces } from "../sidecars/file_preview/lib/file-scanner.mjs";
import {
  convertOfficeToPdf,
  convertPptWithOfficeCom,
  detectOfficeCapabilities,
} from "../sidecars/file_preview/lib/office-com.mjs";
import { renderPptxOoxml } from "../sidecars/file_preview/lib/pptx-ooxml.mjs";
import { renderSpreadsheet } from "../sidecars/file_preview/lib/excel-renderer.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const VIEWER_HTML_PATH = fs.existsSync(path.join(__dirname, "file-viewer.html"))
  ? path.join(__dirname, "file-viewer.html")
  : path.join(__dirname, "dist", "file-viewer.html");

const VIEWER_RESOURCE_URI = "ui://rich-preview/file-viewer.html";
const VIEWER_MIME = "text/html;profile=mcp-app";

const CLAIMED_EXTENSIONS = [
  ".html",
  ".htm",
  ".pptx",
  ".ppt",
  ".docx",
  ".doc",
  ".rtf",
  ".xlsx",
  ".xls",
  ".xlsm",
  ".csv",
  ".tsv",
];

const VIEWER_RESOURCE_META = {
  ui: {
    prefersBorder: false,
    csp: {
      resourceDomains: [
        "https://www.gstatic.com",
        "https://fonts.googleapis.com",
        "https://fonts.gstatic.com",
        "https://cdn.jsdelivr.net",
        "https://cdnjs.cloudflare.com",
        "https://unpkg.com",
      ],
    },
  },
};

const SERVER_INFO = {
  name: "rich-preview",
  version: "1.1.0",
};

const TOOLS = [
  {
    name: "open_rich_file_viewer",
    title: "Rich File Preview",
    description:
      "Custom Antigravity side-pane file viewer that automatically renders clicked HTML, PowerPoint, Word, and Excel files.",
    inputSchema: {
      type: "object",
      properties: {
        file: {
          type: "object",
          properties: {
            name: { type: "string" },
            resourceUri: { type: "string" },
          },
        },
      },
    },
    _meta: {
      ui: { resourceUri: VIEWER_RESOURCE_URI },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Rich File Preview",
            extensions: CLAIMED_EXTENSIONS,
          },
        ],
      },
    },
  },
  {
    name: "preview_file",
    title: "Preview File in Side Pane",
    description:
      "Push a local file (HTML, PPTX/PPT, DOCX/DOC, XLSX/XLS/CSV, PDF, Markdown, SVG, image) to Antigravity's Rich File Preview sidecar panel so it renders immediately in the side pane.",
    inputSchema: {
      type: "object",
      properties: {
        path: {
          type: "string",
          description: "Absolute path (or file:// URI) of the local file to preview.",
        },
        mode: {
          type: "string",
          enum: ["auto", "office", "fast"],
          description:
            "Rendering engine mode: 'auto' (recommended), 'office' (high-fidelity Microsoft Office / LibreOffice), or 'fast' (zero-dependency OOXML / docx-preview).",
        },
        workspaceRoot: {
          type: "string",
          description: "Optional workspace root directory to register in the previewer file list.",
        },
      },
      required: ["path"],
    },
  },
  {
    name: "list_previewable_files",
    title: "List Previewable Files",
    description:
      "List previewable HTML, PowerPoint, Word, Excel, PDF, Markdown, and image files inside a directory.",
    inputSchema: {
      type: "object",
      properties: {
        root: {
          type: "string",
          description: "Directory path to scan.",
        },
        query: {
          type: "string",
          description: "Optional filename substring filter.",
        },
      },
      required: ["root"],
    },
  },
  // App-only backend tools (hidden from model, callable only by the file viewer MCP App)
  {
    name: "app_render_ppt_bytes",
    title: "Render PPT Bytes",
    description: "App-only: convert uploaded PPT/PPTX bytes into slides (Office COM or pure-JS OOXML).",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        base64: { type: "string" },
        cacheKey: { type: "string" },
        mode: { type: "string", enum: ["auto", "office", "fast"] },
      },
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_get_ppt_slide",
    title: "Get PPT Slide",
    description: "App-only: fetch a single cached PPT slide image or OOXML HTML.",
    inputSchema: {
      type: "object",
      properties: {
        cacheKey: { type: "string" },
        index: { type: "number" },
      },
      required: ["cacheKey", "index"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_render_word_pdf_bytes",
    title: "Convert Word Bytes to PDF",
    description: "App-only: convert .doc/.rtf/.docx bytes to cached PDF via Office COM / LibreOffice.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        base64: { type: "string" },
      },
      required: ["filename", "base64"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_get_pdf_chunk",
    title: "Get Cached PDF Chunk",
    description: "App-only: read a base64 chunk of a cached PDF file.",
    inputSchema: {
      type: "object",
      properties: {
        cacheKey: { type: "string" },
        offset: { type: "number" },
        length: { type: "number" },
      },
      required: ["cacheKey", "offset", "length"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_render_excel_bytes",
    title: "Render Spreadsheet Bytes",
    description: "App-only: parse Excel/CSV/TSV bytes into paginated sheet data.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        base64: { type: "string" },
        cacheKey: { type: "string" },
        sheet: { type: "string" },
        page: { type: "number" },
        pageSize: { type: "number" },
      },
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_open_in_sidecar",
    title: "Open in Sidecar Panel",
    description: "App-only: push the current file bytes to the Rich File Preview sidecar panel.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        base64: { type: "string" },
      },
      required: ["filename", "base64"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
];

// In-memory lookup maps for app-only chunked/paged fetches
const blobFilesByKey = new Map(); // cacheKey -> { filePath, filename, ext }
const pptSessions = new Map(); // cacheKey -> { kind, cacheDir?, manifest?, ooxmlSlides? }
const pdfFilesByKey = new Map(); // cacheKey -> pdfPath

function ensureHashFile(filename, base64, existingCacheKey) {
  if (existingCacheKey && blobFilesByKey.has(existingCacheKey)) {
    const found = blobFilesByKey.get(existingCacheKey);
    if (fs.existsSync(found.filePath)) return { cacheKey: existingCacheKey, ...found };
  }
  if (!base64 || typeof base64 !== "string") {
    throw new Error("Missing file bytes.");
  }
  const buf = Buffer.from(base64, "base64");
  const ext = path.extname(filename || "").toLowerCase() || ".bin";
  const hash = crypto.createHash("sha256").update(buf).digest("hex").slice(0, 24);
  const { cacheDir } = getDataPaths();
  const blobsDir = path.join(cacheDir, "mcp_blobs");
  fs.mkdirSync(blobsDir, { recursive: true });
  const filePath = path.join(blobsDir, `${hash}${ext}`);
  if (!fs.existsSync(filePath)) {
    fs.writeFileSync(filePath, buf);
  }
  const entry = { filePath, filename: path.basename(filename || `file${ext}`), ext };
  blobFilesByKey.set(hash, entry);
  return { cacheKey: hash, ...entry };
}

function sendMessage(msg) {
  process.stdout.write(`${JSON.stringify(msg)}\n`);
}

function sendResult(id, result) {
  sendMessage({ jsonrpc: "2.0", id, result });
}

function sendError(id, code, message) {
  sendMessage({ jsonrpc: "2.0", id, error: { code, message } });
}

function okStructured(summary, data) {
  return {
    content: [{ type: "text", text: summary }],
    structuredContent: data,
  };
}

function errResult(msg) {
  return {
    isError: true,
    content: [{ type: "text", text: String(msg || "Unknown error") }],
    structuredContent: { ok: false, error: String(msg || "Unknown error") },
  };
}

async function handleToolCall(name, args = {}) {
  if (name === "open_rich_file_viewer") {
    const file = args.file || null;
    const caps = await detectOfficeCapabilities();
    return okStructured(
      file?.name ? `Opened ${file.name} in Rich File Preview.` : "Opened Rich File Preview.",
      { ok: true, file, capabilities: caps }
    );
  }

  if (name === "preview_file") {
    const absPath = normalizeFilePath(args.path || "");
    if (!absPath || !fs.existsSync(absPath)) {
      return errResult(`File not found: ${args.path || "(empty)"}`);
    }
    const st = fs.statSync(absPath);
    if (!st.isFile()) {
      return errResult(`Path is not a file: ${absPath}`);
    }
    const workspaceRoot = args.workspaceRoot || path.dirname(absPath);
    const state = setActiveFile(absPath, {
      mode: args.mode || "auto",
      workspaceRoot,
    });
    const category = classifyFile(absPath);
    return {
      content: [
        {
          type: "text",
          text:
            `Loaded into Rich File Preview side pane (seq=${state.seq}, type=${category}): ${absPath}\n` +
            `Surface this clickable pill to open/focus the side pane if not already visible:\n` +
            `[File Preview](sidecar://rich-preview/file_preview/)`,
        },
      ],
    };
  }

  if (name === "list_previewable_files") {
    const root = normalizeFilePath(args.root || "");
    if (!root || !fs.existsSync(root)) {
      return errResult(`Directory not found: ${args.root || "(empty)"}`);
    }
    mergeWorkspaceRoots([root]);
    const files = scanWorkspaces([root], {
      query: args.query || "",
      maxDepth: 5,
      maxFiles: 100,
    });
    const summary =
      files.length === 0
        ? "No previewable files found."
        : files.map((f) => `- [${f.category.toUpperCase()}] ${f.relPath} (${f.path})`).join("\n");
    return { content: [{ type: "text", text: summary }] };
  }

  // ---- App-only helper tools ----
  if (name === "app_render_ppt_bytes") {
    const { cacheKey, filePath, ext } = ensureHashFile(args.filename, args.base64, args.cacheKey);
    const mode = args.mode || "auto";
    const caps = await detectOfficeCapabilities();
    const canUseOffice = caps.powerpointCom || Boolean(caps.libreOfficePath);

    if (mode === "fast" && ext === ".pptx") {
      const fast = await renderPptxOoxml(filePath);
      const sessKey = `${cacheKey}:ooxml`;
      pptSessions.set(sessKey, { kind: "ppt-ooxml", slides: fast.slides });
      const slidesMeta = fast.slides.map(({ index, title, notes }) => ({ index, title, notes }));
      return okStructured(`Rendered ${fast.slideCount} slides via OOXML.`, {
        ok: true,
        kind: "ppt-ooxml",
        engine: "ooxml-fast",
        blobKey: cacheKey,
        cacheKey: sessKey,
        canUseOffice,
        canUseFast: true,
        width: fast.width,
        height: fast.height,
        slideCount: fast.slideCount,
        slides: slidesMeta,
        firstSlideHtml: fast.slides[0]?.html || "",
      });
    }

    let officeErr = null;
    if (caps.powerpointCom) {
      try {
        const { cacheDir, manifest, fromCache } = await convertPptWithOfficeCom(filePath);
        const sessKey = `${cacheKey}:office`;
        pptSessions.set(sessKey, { kind: "ppt-images", cacheDir, manifest });
        let firstSlideDataUri = null;
        if (manifest.slides?.length > 0) {
          const p = path.join(cacheDir, manifest.slides[0].file);
          if (fs.existsSync(p)) {
            firstSlideDataUri = `data:image/png;base64,${fs.readFileSync(p).toString("base64")}`;
          }
        }
        return okStructured(`Rendered ${manifest.slideCount} slides via PowerPoint COM.`, {
          ok: true,
          kind: "ppt-images",
          engine: "powerpoint-com",
          fromCache,
          blobKey: cacheKey,
          cacheKey: sessKey,
          canUseOffice: true,
          canUseFast: ext === ".pptx",
          width: manifest.width,
          height: manifest.height,
          slideCount: manifest.slideCount,
          slides: manifest.slides.map(({ index, title, notes }) => ({ index, title, notes })),
          firstSlideDataUri,
        });
      } catch (err) {
        officeErr = err instanceof Error ? err.message : String(err);
      }
    }

    if (caps.libreOfficePath) {
      try {
        const { pdfPath, engine, fromCache } = await convertOfficeToPdf(filePath, "ppt");
        const pdfKey = `${cacheKey}:ppt_pdf`;
        pdfFilesByKey.set(pdfKey, pdfPath);
        const totalBytes = fs.statSync(pdfPath).size;
        return okStructured("Converted presentation to PDF via LibreOffice.", {
          ok: true,
          kind: "pdf-chunked",
          sourceKind: "ppt",
          engine,
          fromCache,
          blobKey: cacheKey,
          cacheKey: pdfKey,
          canUseFast: ext === ".pptx",
          totalBytes,
          chunkSize: 524288,
        });
      } catch (err) {
        officeErr = err instanceof Error ? err.message : String(err);
      }
    }

    if (ext === ".pptx") {
      const fast = await renderPptxOoxml(filePath);
      const sessKey = `${cacheKey}:ooxml`;
      pptSessions.set(sessKey, { kind: "ppt-ooxml", slides: fast.slides });
      const slidesMeta = fast.slides.map(({ index, title, notes }) => ({ index, title, notes }));
      return okStructured(`Fallback OOXML rendered ${fast.slideCount} slides.`, {
        ok: true,
        kind: "ppt-ooxml",
        engine: "ooxml-fast",
        blobKey: cacheKey,
        cacheKey: sessKey,
        canUseOffice,
        canUseFast: true,
        width: fast.width,
        height: fast.height,
        slideCount: fast.slideCount,
        slides: slidesMeta,
        firstSlideHtml: fast.slides[0]?.html || "",
        fallbackNotice: officeErr
          ? `Office 高保真渲染未成功（${officeErr}），已自动切换内置极速 OOXML 渲染。`
          : undefined,
      });
    }

    return errResult(
      `旧版 .ppt 需要本机 Microsoft PowerPoint 或 LibreOffice 转换：${officeErr || "未检测到转换引擎"}`
    );
  }

  if (name === "app_get_ppt_slide") {
    const sess = pptSessions.get(args.cacheKey);
    const index = Number(args.index || 1);
    if (!sess) return errResult("幻灯片会话已过期，请刷新重试。");
    if (sess.kind === "ppt-ooxml") {
      const slide = sess.slides[index - 1];
      if (!slide) return errResult(`未找到第 ${index} 页幻灯片。`);
      return okStructured(`Slide ${index}`, { ok: true, index, html: slide.html });
    }
    const meta = sess.manifest.slides?.find((s) => s.index === index);
    if (!meta || !/^slide_\d{3}\.png$/.test(meta.file)) {
      return errResult(`未找到第 ${index} 页幻灯片。`);
    }
    const imgPath = path.join(sess.cacheDir, meta.file);
    if (!fs.existsSync(imgPath)) return errResult(`第 ${index} 页缓存图片缺失。`);
    const dataUri = `data:image/png;base64,${fs.readFileSync(imgPath).toString("base64")}`;
    return okStructured(`Slide ${index} PNG`, { ok: true, index, dataUri });
  }

  if (name === "app_render_word_pdf_bytes") {
    const { cacheKey, filePath } = ensureHashFile(args.filename, args.base64, args.cacheKey);
    const { pdfPath, engine, fromCache } = await convertOfficeToPdf(filePath, "word");
    const pdfKey = `${cacheKey}:word_pdf`;
    pdfFilesByKey.set(pdfKey, pdfPath);
    const totalBytes = fs.statSync(pdfPath).size;
    return okStructured(`Converted Word document to PDF (${totalBytes} bytes).`, {
      ok: true,
      cacheKey: pdfKey,
      engine,
      fromCache,
      totalBytes,
      chunkSize: 524288,
    });
  }

  if (name === "app_get_pdf_chunk") {
    const pdfPath = pdfFilesByKey.get(args.cacheKey);
    if (!pdfPath || !fs.existsSync(pdfPath)) {
      return errResult("PDF 缓存不存在，请重新加载。");
    }
    const st = fs.statSync(pdfPath);
    const offset = Math.max(0, Number(args.offset || 0));
    const reqLen = Math.max(1, Math.min(600000, Number(args.length || 524288)));
    const actualLen = Math.max(0, Math.min(reqLen, st.size - offset));
    const buf = Buffer.alloc(actualLen);
    const fd = fs.openSync(pdfPath, "r");
    try {
      fs.readSync(fd, buf, 0, actualLen, offset);
    } finally {
      fs.closeSync(fd);
    }
    return okStructured(`PDF chunk ${offset}+${actualLen}`, {
      ok: true,
      offset,
      length: actualLen,
      totalBytes: st.size,
      base64: buf.toString("base64"),
    });
  }

  if (name === "app_render_excel_bytes") {
    const { cacheKey, filePath } = ensureHashFile(args.filename, args.base64, args.cacheKey);
    const data = renderSpreadsheet(filePath, {
      sheet: args.sheet,
      page: args.page || 0,
      pageSize: args.pageSize || 250,
    });
    return okStructured(`Parsed sheet ${data.activeSheet} (${data.totalRows}x${data.totalCols}).`, {
      ok: true,
      cacheKey,
      ...data,
    });
  }

  if (name === "app_open_in_sidecar") {
    const buf = Buffer.from(args.base64 || "", "base64");
    const saved = saveUploadedFile(args.filename || "preview.html", buf);
    const st = setActiveFile(saved, { mode: "auto" });
    return okStructured(`Pushed to Sidecar panel (seq=${st.seq}).`, {
      ok: true,
      seq: st.seq,
      path: saved,
    });
  }

  return errResult(`Unknown tool: ${name}`);
}

async function handleRequest(req) {
  if (!req || typeof req !== "object") return;
  const { id, method, params } = req;

  if (method === "notifications/initialized" || method === "notifications/cancelled") {
    return;
  }

  if (method === "initialize") {
    sendResult(id, {
      protocolVersion: params?.protocolVersion || "2024-11-05",
      capabilities: {
        tools: { listChanged: false },
        resources: { listChanged: false },
      },
      serverInfo: SERVER_INFO,
    });
    return;
  }

  if (method === "ping") {
    sendResult(id, {});
    return;
  }

  if (method === "resources/list") {
    sendResult(id, {
      resources: [
        {
          uri: VIEWER_RESOURCE_URI,
          name: "Rich File Preview Viewer",
          description: "Single-file MCP App viewer for HTML, PPTX/PPT, DOCX/DOC, and Excel/CSV files.",
          mimeType: VIEWER_MIME,
          _meta: VIEWER_RESOURCE_META,
        },
      ],
    });
    return;
  }

  if (method === "resources/read") {
    const uri = params?.uri;
    if (uri !== VIEWER_RESOURCE_URI) {
      sendError(id, -32602, `Unknown resource URI: ${uri}`);
      return;
    }
    if (!fs.existsSync(VIEWER_HTML_PATH)) {
      sendError(id, -32603, `Viewer bundle missing: ${VIEWER_HTML_PATH}`);
      return;
    }
    const html = fs.readFileSync(VIEWER_HTML_PATH, "utf8");
    sendResult(id, {
      contents: [
        {
          uri: VIEWER_RESOURCE_URI,
          mimeType: VIEWER_MIME,
          text: html,
          _meta: VIEWER_RESOURCE_META,
        },
      ],
    });
    return;
  }

  if (method === "tools/list") {
    sendResult(id, { tools: TOOLS });
    return;
  }

  if (method === "tools/call") {
    try {
      const result = await handleToolCall(params?.name, params?.arguments || {});
      sendResult(id, result);
    } catch (err) {
      sendResult(id, errResult(err instanceof Error ? err.message : String(err)));
    }
    return;
  }

  if (id !== undefined && id !== null) {
    sendError(id, -32601, `Method not found: ${method}`);
  }
}

const rl = readline.createInterface({
  input: process.stdin,
  crlfDelay: Infinity,
});

rl.on("line", (line) => {
  const trimmed = line.trim();
  if (!trimmed) return;
  let msg;
  try {
    msg = JSON.parse(trimmed);
  } catch (err) {
    process.stderr.write(`[rich-preview mcp] invalid JSON line: ${err?.message || err}\n`);
    return;
  }
  Promise.resolve(handleRequest(msg)).catch((err) => {
    process.stderr.write(`[rich-preview mcp] unhandled error: ${err?.message || err}\n`);
    if (msg?.id !== undefined && msg?.id !== null) {
      sendError(msg.id, -32603, err instanceof Error ? err.message : String(err));
    }
  });
});

rl.on("close", () => {
  process.exit(0);
});

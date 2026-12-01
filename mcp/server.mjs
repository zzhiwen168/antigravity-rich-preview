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
  pruneMcpBlobs,
  readState,
  saveSessionTabs,
  saveUploadedFile,
  setActiveFile,
  updateSettings,
} from "../sidecars/file_preview/lib/shared-state.mjs";
import {
  assertReadablePreviewFile,
  isBlockedExecutable,
  isSensitivePath,
} from "../sidecars/file_preview/lib/path-auth.mjs";
import { classifyFile, scanWorkspaces } from "../sidecars/file_preview/lib/file-scanner.mjs";
import {
  convertOfficeToPdf,
  convertPptWithOfficeCom,
  detectOfficeCapabilities,
  getCachedOfficeCapabilities,
  warmOfficeCapabilities,
} from "../sidecars/file_preview/lib/office-com.mjs";
import { renderPptxOoxml } from "../sidecars/file_preview/lib/pptx-ooxml.mjs";
import { renderSpreadsheet } from "../sidecars/file_preview/lib/excel-renderer.mjs";
import {
  checkForUpdates,
  performPluginUpdate,
  resolvePluginRoot,
} from "../sidecars/file_preview/lib/plugin-updater.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const VIEWER_HTML_PATH = fs.existsSync(path.join(__dirname, "file-viewer.html"))
  ? path.join(__dirname, "file-viewer.html")
  : path.join(__dirname, "dist", "file-viewer.html");

const VIEWER_RESOURCE_URI = "ui://rich-preview/file-viewer.html";
const VIEWER_MIME = "text/html;profile=mcp-app";
const VERSION = typeof __RP_VERSION__ !== "undefined" ? __RP_VERSION__ : "1.3.0";

const MAX_MCP_INPUT_BYTES = 12 * 1024 * 1024;
const MAX_INLINE_SLIDE_RAW_BYTES = 600 * 1024; // ~800 KB base64 -> safely below 1 MiB host CallToolResult limit
const MAX_INLINE_HTML_BYTES = 750 * 1024;
const MAX_LRU_ITEMS = 24;

const CLAIMED_EXTENSIONS = [
  ".html",
  ".htm",
  ".pptx",
  ".ppt",
  ".docx",
  ".doc",
  ".rtf",
  ".xlsx",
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
  version: VERSION,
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
  {
    name: "configure_preview",
    title: "Configure Preview Settings",
    description:
      "Get or update Rich File Preview settings such as maximum simultaneous preview tabs/panes (maxOpenTabs, 1-8, default 3), layout mode ('tabs' or 'split'), and autoUpdate (true/false).",
    inputSchema: {
      type: "object",
      properties: {
        maxOpenTabs: {
          type: "number",
          description: "Maximum number of files kept open simultaneously (1-8, default 3).",
        },
        layoutMode: {
          type: "string",
          enum: ["tabs", "split"],
          description: "Default multi-file display mode: 'tabs' (tabbed switching) or 'split' (side-by-side panes).",
        },
        autoUpdate: {
          type: "boolean",
          description: "Whether to automatically check and install newer plugin releases on startup (default true).",
        },
      },
    },
  },
  {
    name: "update_plugin",
    title: "Check or Update Rich File Preview Plugin",
    description:
      "Check GitHub for newer releases of Rich File Preview or perform a safe, verified one-click upgrade of the installed plugin.",
    inputSchema: {
      type: "object",
      properties: {
        action: {
          type: "string",
          enum: ["check", "update"],
          description: "'check' to check latest version, or 'update' to download and install the latest release.",
        },
      },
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
        resourceUri: { type: "string" },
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
        cacheKey: { type: "string" },
        resourceUri: { type: "string" },
      },
      required: ["filename"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_get_pdf_chunk",
    title: "Get Cached Binary/PDF Chunk",
    description: "App-only: read a base64 chunk of a cached PDF or large slide PNG file.",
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
        resourceUri: { type: "string" },
        sheet: { type: "string" },
        page: { type: "number" },
        pageSize: { type: "number" },
        hasHeader: { type: "boolean" },
        search: { type: "string" },
        sortCol: { type: "number" },
        sortDir: { type: "string", enum: ["none", "asc", "desc"] },
        delimiter: { type: "string" },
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
  {
    name: "app_session_tabs",
    title: "Manage Multi-File Session Tabs",
    description:
      "App-only: maintain bounded multi-file preview tabs (default max 3, configurable 1-8) across clicks in Antigravity, including disk-backed blob retrieval and shared settings.",
    inputSchema: {
      type: "object",
      properties: {
        action: {
          type: "string",
          enum: [
            "list",
            "register",
            "attach_blob",
            "attach_chunk",
            "get",
            "close",
            "pin",
            "clear_unpinned",
            "set_settings",
          ],
        },
        resourceUri: { type: "string" },
        name: { type: "string" },
        base64: { type: "string" },
        text: { type: "string" },
        blobKey: { type: "string" },
        isText: { type: "boolean" },
        chunkIndex: { type: "number" },
        totalChunks: { type: "number" },
        pinned: { type: "boolean" },
        maxOpenTabs: { type: "number" },
        layoutMode: { type: "string", enum: ["tabs", "split"] },
      },
      required: ["action"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
];

// Bounded LRU in-memory lookup maps for app-only chunked/paged fetches
const blobFilesByKey = new Map(); // `${hash}:${ext}` -> { filePath, filename, ext }
const pptSessions = new Map(); // cacheKey -> { kind, cacheDir?, manifest?, slides? }
const pdfFilesByKey = new Map(); // cacheKey -> filePath (PDF or oversized PNG slide)
// Bounded multi-file session tab registry persisted to state.json (metadata only in RAM; bytes in cache/mcp_blobs)
const sessionTabs = readState().sessionTabs.slice(0, 8);
const pendingTabUploads = new Map(); // resourceUri -> { chunks: Buffer[], totalChunks, name, isText }

function getPreviewSettings() {
  return readState().settings;
}

function persistTabs() {
  try {
    saveSessionTabs(sessionTabs);
  } catch {
    // ignore disk persist failure
  }
}

function trimSessionTabs(maxTabs) {
  const evicted = [];
  while (sessionTabs.length > maxTabs) {
    // Prefer evicting least-recently-used unpinned tab
    let victimIdx = -1;
    let oldestTs = Infinity;
    for (let i = 0; i < sessionTabs.length; i++) {
      if (!sessionTabs[i].pinned && sessionTabs[i].lastUsedAt < oldestTs) {
        oldestTs = sessionTabs[i].lastUsedAt;
        victimIdx = i;
      }
    }
    if (victimIdx === -1) {
      // All tabs are pinned: evict absolute oldest
      for (let i = 0; i < sessionTabs.length; i++) {
        if (sessionTabs[i].lastUsedAt < oldestTs) {
          oldestTs = sessionTabs[i].lastUsedAt;
          victimIdx = i;
        }
      }
    }
    if (victimIdx < 0) break;
    const [removed] = sessionTabs.splice(victimIdx, 1);
    if (removed) evicted.push(removed.name);
  }
  persistTabs();
  return evicted;
}

function serializeSessionTabs() {
  return sessionTabs.map((t) => ({
    resourceUri: t.resourceUri,
    name: t.name,
    ext: t.ext,
    pinned: Boolean(t.pinned),
    lastUsedAt: t.lastUsedAt,
    hasCachedBlob: Boolean(t.blobPath && fs.existsSync(t.blobPath)),
  }));
}

function upsertSessionTab({ resourceUri, name, blobPath = null, isText = false }) {
  if (!resourceUri) return { evicted: [] };
  const settings = getPreviewSettings();
  const now = Date.now();
  const ext = path.extname(String(name || "")).toLowerCase();
  const existing = sessionTabs.find((t) => t.resourceUri === resourceUri);
  if (existing) {
    if (name) existing.name = name;
    if (ext) existing.ext = ext;
    if (blobPath) existing.blobPath = blobPath;
    if (blobPath) existing.isText = Boolean(isText);
    existing.lastUsedAt = now;
    return { evicted: trimSessionTabs(settings.maxOpenTabs) };
  }
  sessionTabs.push({
    resourceUri,
    name: name || "Untitled",
    ext,
    blobPath,
    isText: Boolean(isText),
    pinned: false,
    lastUsedAt: now,
  });
  return { evicted: trimSessionTabs(settings.maxOpenTabs) };
}

function lruSet(map, key, value, maxEntries = MAX_LRU_ITEMS) {
  if (map.has(key)) map.delete(key);
  map.set(key, value);
  while (map.size > maxEntries) {
    const oldest = map.keys().next().value;
    map.delete(oldest);
  }
}

function lruGet(map, key) {
  if (!map.has(key)) return undefined;
  const val = map.get(key);
  map.delete(key);
  map.set(key, val);
  return val;
}

function decodeBoundedBase64(base64, maxBytes = MAX_MCP_INPUT_BYTES) {
  if (!base64 || typeof base64 !== "string") {
    throw new Error("Missing file bytes.");
  }
  const estimatedBytes = Math.floor((base64.length * 3) / 4);
  if (estimatedBytes > maxBytes) {
    throw new Error(
      `文件体积超过 MCP 视图 ${Math.round(maxBytes / 1024 / 1024)} MB 上限，请在 Rich File Preview 侧边栏面板中打开。`
    );
  }
  const buf = Buffer.from(base64, "base64");
  if (buf.length > maxBytes) {
    throw new Error(
      `文件体积超过 MCP 视图 ${Math.round(maxBytes / 1024 / 1024)} MB 上限，请在 Rich File Preview 侧边栏面板中打开。`
    );
  }
  return buf;
}

function ensureHashFile(filename, base64, existingCacheKey, resourceUri = null) {
  if (existingCacheKey) {
    const found = lruGet(blobFilesByKey, existingCacheKey);
    if (found && fs.existsSync(found.filePath)) {
      return { cacheKey: existingCacheKey, ...found };
    }
  }
  if (resourceUri) {
    const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
    if (tab?.blobPath && fs.existsSync(tab.blobPath)) {
      const ext = path.extname(tab.blobPath).toLowerCase() || ".bin";
      const hash = path.basename(tab.blobPath, ext);
      const cacheKey = `${hash}:${ext}`;
      const entry = {
        filePath: tab.blobPath,
        filename: path.basename(filename || tab.name || `file${ext}`),
        ext,
      };
      lruSet(blobFilesByKey, cacheKey, entry);
      return { cacheKey, ...entry };
    }
  }
  const buf = decodeBoundedBase64(base64, MAX_MCP_INPUT_BYTES);
  const rawExt = path.extname(String(filename || "")).toLowerCase();
  const ext = /^\.[a-z0-9]{1,8}$/.test(rawExt) ? rawExt : ".bin";
  const hash = crypto.createHash("sha256").update(buf).digest("hex").slice(0, 24);
  // Key by both content hash AND extension so identical bytes with different extensions never collide
  const cacheKey = `${hash}:${ext}`;
  const { cacheDir } = getDataPaths();
  const blobsDir = path.join(cacheDir, "mcp_blobs");
  fs.mkdirSync(blobsDir, { recursive: true });
  const filePath = path.join(blobsDir, `${hash}${ext}`);
  if (!fs.existsSync(filePath)) {
    fs.writeFileSync(filePath, buf);
    pruneMcpBlobs();
  }
  const entry = { filePath, filename: path.basename(filename || `file${ext}`), ext };
  lruSet(blobFilesByKey, cacheKey, entry);
  if (resourceUri) {
    const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
    if (tab && !tab.blobPath) {
      tab.blobPath = filePath;
      persistTabs();
    }
  }
  return { cacheKey, ...entry };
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
    // Never block opening the viewer on PowerShell COM probe (~430ms saved on cold start!)
    warmOfficeCapabilities();
    const caps = getCachedOfficeCapabilities();
    const settings = getPreviewSettings();
    let evicted = [];
    if (file?.resourceUri) {
      evicted = upsertSessionTab({ resourceUri: file.resourceUri, name: file.name }).evicted;
    }
    return okStructured(
      file?.name ? `Opened ${file.name} in Rich File Preview.` : "Opened Rich File Preview.",
      {
        ok: true,
        file,
        capabilities: caps,
        settings,
        tabs: serializeSessionTabs(),
        evicted,
      }
    );
  }

  if (name === "configure_preview") {
    const st = updateSettings(
      {
        ...(args.maxOpenTabs !== undefined ? { maxOpenTabs: args.maxOpenTabs } : {}),
        ...(args.layoutMode !== undefined ? { layoutMode: args.layoutMode } : {}),
        ...(args.autoUpdate !== undefined ? { autoUpdate: Boolean(args.autoUpdate) } : {}),
      },
      { throwOnError: true }
    );
    const evicted = trimSessionTabs(st.settings.maxOpenTabs);
    return okStructured(
      `Rich File Preview settings updated: maxOpenTabs=${st.settings.maxOpenTabs}, layoutMode=${st.settings.layoutMode}, autoUpdate=${st.settings.autoUpdate}.`,
      {
        ok: true,
        settings: st.settings,
        tabs: serializeSessionTabs(),
        evicted,
      }
    );
  }

  if (name === "update_plugin") {
    const action = args.action === "update" ? "update" : "check";
    const pluginRoot = resolvePluginRoot(__dirname);
    if (action === "check") {
      const st = await checkForUpdates({ force: true, pluginRoot });
      const msg = st.updateAvailable
        ? `发现新版本 v${st.latestVersion}（当前 v${st.currentVersion}）：${st.releaseUrl}`
        : `当前已是最新版本 v${st.currentVersion}。`;
      return okStructured(msg, st);
    }
    const res = await performPluginUpdate({ isAuto: false, pluginRoot });
    return okStructured(res.message || "Update completed.", res);
  }

  if (name === "preview_file") {
    const absPath = normalizeFilePath(args.path || "");
    if (!absPath) {
      return errResult(`File not found: ${args.path || "(empty)"}`);
    }
    let realPath;
    try {
      const checked = assertReadablePreviewFile(absPath, { allowOutsideRoots: true });
      realPath = checked.realPath;
    } catch (err) {
      return errResult(err instanceof Error ? err.message : String(err));
    }
    const workspaceRoot = args.workspaceRoot || path.dirname(realPath);
    let state;
    try {
      state = setActiveFile(realPath, {
        mode: args.mode || "auto",
        workspaceRoot,
        throwOnError: true,
      });
    } catch (err) {
      return errResult(`Failed to update Rich File Preview state: ${err instanceof Error ? err.message : err}`);
    }
    const category = classifyFile(realPath);
    return {
      content: [
        {
          type: "text",
          text:
            `Loaded into Rich File Preview side pane (seq=${state.seq}, type=${category}): ${realPath}\n` +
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
    if (isSensitivePath(root)) {
      return errResult("安全策略拒绝扫描敏感凭证目录。");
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
    const { cacheKey, filePath, ext } = ensureHashFile(
      args.filename,
      args.base64,
      args.cacheKey,
      args.resourceUri
    );
    const mode = args.mode || "auto";
    const caps = await detectOfficeCapabilities();
    const canUseOffice = caps.powerpointCom || Boolean(caps.libreOfficePath);

    if (mode === "fast" && ext === ".pptx") {
      const fast = await renderPptxOoxml(filePath);
      const sessKey = `${cacheKey}:ooxml`;
      lruSet(pptSessions, sessKey, { kind: "ppt-ooxml", slides: fast.slides });
      const slidesMeta = fast.slides.map(({ index, title, notes }) => ({ index, title, notes }));
      const firstHtml = fast.slides[0]?.html || "";
      const inlineFirst = Buffer.byteLength(firstHtml, "utf8") <= MAX_INLINE_HTML_BYTES ? firstHtml : "";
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
        firstSlideHtml: inlineFirst,
      });
    }

    let officeErr = null;
    if (caps.powerpointCom) {
      try {
        const { cacheDir, manifest, fromCache } = await convertPptWithOfficeCom(filePath);
        const sessKey = `${cacheKey}:office`;
        lruSet(pptSessions, sessKey, { kind: "ppt-images", cacheDir, manifest });
        let firstSlideDataUri = null;
        if (manifest.slides?.length > 0) {
          const p = path.join(cacheDir, manifest.slides[0].file);
          if (fs.existsSync(p)) {
            const pSt = fs.statSync(p);
            if (pSt.size <= MAX_INLINE_SLIDE_RAW_BYTES) {
              const pngBuf = await fs.promises.readFile(p);
              firstSlideDataUri = `data:image/png;base64,${pngBuf.toString("base64")}`;
            }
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
        lruSet(pdfFilesByKey, pdfKey, pdfPath);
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
      lruSet(pptSessions, sessKey, { kind: "ppt-ooxml", slides: fast.slides });
      const slidesMeta = fast.slides.map(({ index, title, notes }) => ({ index, title, notes }));
      const firstHtml = fast.slides[0]?.html || "";
      const inlineFirst = Buffer.byteLength(firstHtml, "utf8") <= MAX_INLINE_HTML_BYTES ? firstHtml : "";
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
        firstSlideHtml: inlineFirst,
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
    const sess = lruGet(pptSessions, args.cacheKey);
    const index = Number(args.index || 1);
    if (!sess) return errResult("幻灯片会话已过期，请刷新重试。");
    if (!Number.isInteger(index) || index < 1) {
      return errResult(`无效的幻灯片页码：${args.index}`);
    }
    if (sess.kind === "ppt-ooxml") {
      const slide = sess.slides[index - 1];
      if (!slide) return errResult(`未找到第 ${index} 页幻灯片。`);
      return okStructured(`Slide ${index}`, { ok: true, index, html: slide.html });
    }
    const meta = sess.manifest.slides?.find((s) => s.index === index);
    if (!meta || !/^slide_\d{3,}\.png$/.test(meta.file)) {
      return errResult(`未找到第 ${index} 页幻灯片。`);
    }
    const imgPath = path.join(sess.cacheDir, meta.file);
    if (!fs.existsSync(imgPath)) return errResult(`第 ${index} 页缓存图片缺失。`);
    const imgSt = fs.statSync(imgPath);
    if (imgSt.size > MAX_INLINE_SLIDE_RAW_BYTES) {
      // Safely stream oversized slide images via app_get_pdf_chunk without exceeding 1 MiB MCP tool cap
      const blobKey = `${args.cacheKey}:slide:${index}`;
      lruSet(pdfFilesByKey, blobKey, imgPath);
      return okStructured(`Slide ${index} PNG (chunked)`, {
        ok: true,
        index,
        chunked: true,
        blobKey,
        mime: "image/png",
        totalBytes: imgSt.size,
        chunkSize: 524288,
      });
    }
    const pngBuf = await fs.promises.readFile(imgPath);
    const dataUri = `data:image/png;base64,${pngBuf.toString("base64")}`;
    return okStructured(`Slide ${index} PNG`, { ok: true, index, dataUri });
  }

  if (name === "app_render_word_pdf_bytes") {
    const { cacheKey, filePath } = ensureHashFile(
      args.filename,
      args.base64,
      args.cacheKey,
      args.resourceUri
    );
    const { pdfPath, engine, fromCache } = await convertOfficeToPdf(filePath, "word");
    const pdfKey = `${cacheKey}:word_pdf`;
    lruSet(pdfFilesByKey, pdfKey, pdfPath);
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
    const pdfPath = lruGet(pdfFilesByKey, args.cacheKey);
    if (!pdfPath || !fs.existsSync(pdfPath)) {
      return errResult("缓存文件不存在或已过期，请重新加载。");
    }
    const st = fs.statSync(pdfPath);
    const offset = Number(args.offset ?? 0);
    const reqLenRaw = Number(args.length ?? 524288);
    if (!Number.isInteger(offset) || offset < 0 || !Number.isFinite(reqLenRaw) || reqLenRaw <= 0) {
      return errResult("无效的分块读取参数。");
    }
    const reqLen = Math.max(1, Math.min(600000, Math.floor(reqLenRaw)));
    const actualLen = Math.max(0, Math.min(reqLen, st.size - offset));
    const buf = Buffer.alloc(actualLen);
    let bytesRead = 0;
    if (actualLen > 0) {
      const fd = fs.openSync(pdfPath, "r");
      try {
        bytesRead = fs.readSync(fd, buf, 0, actualLen, offset);
      } finally {
        fs.closeSync(fd);
      }
    }
    return okStructured(`Chunk ${offset}+${bytesRead}`, {
      ok: true,
      offset,
      length: bytesRead,
      totalBytes: st.size,
      base64: buf.subarray(0, bytesRead).toString("base64"),
    });
  }

  if (name === "app_render_excel_bytes") {
    const { cacheKey, filePath } = ensureHashFile(
      args.filename,
      args.base64,
      args.cacheKey,
      args.resourceUri
    );
    const data = await renderSpreadsheet(filePath, {
      sheet: args.sheet,
      page: args.page || 0,
      pageSize: args.pageSize || 50,
      hasHeader: args.hasHeader,
      search: args.search,
      sortCol: args.sortCol,
      sortDir: args.sortDir,
      delimiter: args.delimiter,
    });
    return okStructured(`Parsed sheet ${data.activeSheet} (${data.totalRows}x${data.totalCols}).`, {
      ok: true,
      cacheKey,
      ...data,
    });
  }

  if (name === "app_open_in_sidecar") {
    const filename = path.basename(String(args.filename || "preview.html"));
    if (isBlockedExecutable(filename) || isSensitivePath(filename)) {
      return errResult("安全策略拒绝向侧边栏推送可执行程序或敏感凭证文件。");
    }
    const buf = decodeBoundedBase64(args.base64, MAX_MCP_INPUT_BYTES);
    const saved = saveUploadedFile(filename, buf);
    const st = setActiveFile(saved, { mode: "auto", throwOnError: true });
    return okStructured(`Pushed to Sidecar panel (seq=${st.seq}).`, {
      ok: true,
      seq: st.seq,
      path: saved,
    });
  }

  if (name === "app_session_tabs") {
    const action = args.action;
    const settings = getPreviewSettings();

    if (action === "list") {
      trimSessionTabs(settings.maxOpenTabs);
      return okStructured(`Session tabs: ${sessionTabs.length}/${settings.maxOpenTabs}`, {
        ok: true,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "register") {
      const resourceUri = String(args.resourceUri || "");
      const tabName = path.basename(String(args.name || "Untitled"));
      if (!resourceUri) return errResult("Missing resourceUri.");
      let blobPath = null;
      let isText = Boolean(args.isText);
      if (args.blobKey) {
        const found = lruGet(blobFilesByKey, args.blobKey);
        if (found && fs.existsSync(found.filePath)) {
          blobPath = found.filePath;
        }
      } else if (typeof args.text === "string" && Buffer.byteLength(args.text, "utf8") <= MAX_MCP_INPUT_BYTES) {
        const buf = Buffer.from(args.text, "utf8");
        const entry = ensureHashFile(tabName, buf.toString("base64"));
        blobPath = entry.filePath;
        isText = true;
      } else if (typeof args.base64 === "string" && args.base64.length > 0) {
        const entry = ensureHashFile(tabName, args.base64);
        blobPath = entry.filePath;
        isText = false;
      }
      const { evicted } = upsertSessionTab({ resourceUri, name: tabName, blobPath, isText });
      return okStructured(`Registered tab ${tabName}.`, {
        ok: true,
        settings,
        tabs: serializeSessionTabs(),
        evicted,
      });
    }

    if (action === "attach_blob") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (!tab) return okStructured("Tab already closed.", { ok: true, tabs: serializeSessionTabs() });
      let blobKey = null;
      if (args.blobKey) {
        const found = lruGet(blobFilesByKey, args.blobKey);
        if (found && fs.existsSync(found.filePath)) {
          tab.blobPath = found.filePath;
          tab.isText = Boolean(args.isText);
          blobKey = args.blobKey;
          persistTabs();
        }
      } else if (typeof args.text === "string") {
        const buf = Buffer.from(args.text, "utf8");
        if (buf.length <= MAX_MCP_INPUT_BYTES) {
          const entry = ensureHashFile(tab.name, buf.toString("base64"));
          tab.blobPath = entry.filePath;
          tab.isText = true;
          blobKey = entry.cacheKey;
          persistTabs();
        }
      } else if (typeof args.base64 === "string" && args.base64.length > 0) {
        const entry = ensureHashFile(tab.name, args.base64);
        tab.blobPath = entry.filePath;
        tab.isText = Boolean(args.isText);
        blobKey = entry.cacheKey;
        persistTabs();
      }
      return okStructured(`Attached blob to ${tab.name}.`, {
        ok: true,
        blobKey,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "attach_chunk") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (!tab) return okStructured("Tab closed.", { ok: true, tabs: serializeSessionTabs() });
      const idx = Number(args.chunkIndex);
      const total = Number(args.totalChunks);
      if (!Number.isInteger(idx) || !Number.isInteger(total) || idx < 0 || total < 1 || total > 32 || idx >= total) {
        return errResult("无效的分块上传参数。");
      }
      const chunkBuf = decodeBoundedBase64(args.base64, 700 * 1024);
      let up = pendingTabUploads.get(resourceUri);
      if (!up || up.totalChunks !== total || idx === 0) {
        up = { chunks: new Array(total), totalChunks: total, received: 0, totalBytes: 0, isText: Boolean(args.isText) };
        pendingTabUploads.set(resourceUri, up);
      }
      if (!up.chunks[idx]) up.received++;
      up.chunks[idx] = chunkBuf;
      up.totalBytes += chunkBuf.length;
      if (up.totalBytes > MAX_MCP_INPUT_BYTES) {
        pendingTabUploads.delete(resourceUri);
        return errResult("分块累计体积超过上限。");
      }
      let blobKey = null;
      if (up.received === total) {
        pendingTabUploads.delete(resourceUri);
        const fullBuf = Buffer.concat(up.chunks);
        const entry = ensureHashFile(tab.name, fullBuf.toString("base64"));
        tab.blobPath = entry.filePath;
        tab.isText = up.isText;
        blobKey = entry.cacheKey;
        persistTabs();
      }
      return okStructured(`Chunk ${idx + 1}/${total}`, {
        ok: true,
        complete: up.received === total,
        blobKey,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "get") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (!tab) return errResult("该标签页已被关闭或超出缓存上限。");
      tab.lastUsedAt = Date.now();
      persistTabs();
      if (!tab.blobPath || !fs.existsSync(tab.blobPath)) {
        return errResult("该标签页缓存内容已过期，请重新点击文件打开。");
      }
      const tabExt = path.extname(tab.blobPath).toLowerCase() || ".bin";
      const tabHash = path.basename(tab.blobPath, tabExt);
      const blobKey = `${tabHash}:${tabExt}`;
      lruSet(blobFilesByKey, blobKey, {
        filePath: tab.blobPath,
        filename: path.basename(tab.name || `file${tabExt}`),
        ext: tabExt,
      });
      const st = fs.statSync(tab.blobPath);
      if (st.size > MAX_INLINE_SLIDE_RAW_BYTES) {
        // Large files (>600KB) stream via app_get_pdf_chunk so CallToolResult stays under 1 MiB cap!
        const chunkKey = `tab:${crypto.createHash("sha256").update(resourceUri).digest("hex").slice(0, 16)}`;
        lruSet(pdfFilesByKey, chunkKey, tab.blobPath);
        return okStructured(`Tab ${tab.name} (chunked)`, {
          ok: true,
          resourceUri: tab.resourceUri,
          name: tab.name,
          isText: tab.isText,
          blobKey,
          chunked: true,
          cacheKey: chunkKey,
          totalBytes: st.size,
          chunkSize: 524288,
        });
      }
      const buf = await fs.promises.readFile(tab.blobPath);
      return okStructured(`Tab ${tab.name}`, {
        ok: true,
        resourceUri: tab.resourceUri,
        name: tab.name,
        isText: tab.isText,
        blobKey,
        ...(tab.isText ? { text: buf.toString("utf8") } : { base64: buf.toString("base64") }),
      });
    }

    if (action === "close") {
      const resourceUri = String(args.resourceUri || "");
      const idx = sessionTabs.findIndex((t) => t.resourceUri === resourceUri);
      if (idx >= 0) sessionTabs.splice(idx, 1);
      pendingTabUploads.delete(resourceUri);
      persistTabs();
      return okStructured(`Closed tab.`, {
        ok: true,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "pin") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (tab) {
        tab.pinned = typeof args.pinned === "boolean" ? args.pinned : !tab.pinned;
        persistTabs();
      }
      return okStructured(`Updated tab pin.`, {
        ok: true,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "clear_unpinned") {
      for (let i = sessionTabs.length - 1; i >= 0; i--) {
        if (!sessionTabs[i].pinned) sessionTabs.splice(i, 1);
      }
      persistTabs();
      return okStructured(`Cleared unpinned tabs.`, {
        ok: true,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "set_settings") {
      const st = updateSettings(
        {
          ...(args.maxOpenTabs !== undefined ? { maxOpenTabs: args.maxOpenTabs } : {}),
          ...(args.layoutMode !== undefined ? { layoutMode: args.layoutMode } : {}),
        },
        { throwOnError: true }
      );
      const evicted = trimSessionTabs(st.settings.maxOpenTabs);
      return okStructured(`Updated settings.`, {
        ok: true,
        settings: st.settings,
        tabs: serializeSessionTabs(),
        evicted,
      });
    }

    return errResult(`Unknown app_session_tabs action: ${action}`);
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

// Background warmup so PowerPoint/Word COM capabilities are ready before the first Office file
warmOfficeCapabilities();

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

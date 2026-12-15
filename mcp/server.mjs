#!/usr/bin/env node
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import readline from "node:readline";
import { fileURLToPath, pathToFileURL } from "node:url";

import {
  getDataPaths,
  getViewState,
  mergeWorkspaceRoots,
  normalizeFilePath,
  openOsExternalUrl,
  parseSafeExternalHttpUrl,
  pruneMcpBlobs,
  publishTempContentAddressedFile,
  readState,
  saveSessionTabs,
  saveUploadedFile,
  saveUploadedFileFromFd,
  saveViewState,
  setActiveFile,
  snapshotFdToContentAddressedFile,
  updateSettings,
  writeOsClipboardText,
} from "../sidecars/file_preview/lib/shared-state.mjs";
import {
  LOCAL_LINK_ALLOWED_EXTS,
  assertReadablePreviewFile,
  isBlockedExecutable,
  isLexicallyInsideDir,
  isPathInsideDir,
  isSensitivePath,
  parseSafeRelativeLocalHref,
  safeRealpath,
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
  triggerHostMcpRefresh,
} from "../sidecars/file_preview/lib/plugin-updater.mjs";
import {
  assertRemoteCachedFile,
  fetchRemoteFile,
  isInsideRemoteCacheDir,
  listRemoteFiles,
  parseRemotePathSpec,
} from "../sidecars/file_preview/lib/ssh-remote.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const VIEWER_HTML_PATH = fs.existsSync(path.join(__dirname, "file-viewer.html"))
  ? path.join(__dirname, "file-viewer.html")
  : path.join(__dirname, "dist", "file-viewer.html");

const VIEWER_RESOURCE_URI = "ui://rich-preview/file-viewer.html";
const VIEWER_MIME = "text/html;profile=mcp-app";
const VERSION = typeof __RP_VERSION__ !== "undefined" ? __RP_VERSION__ : "1.6.16";

const MAX_MCP_INPUT_BYTES = 12 * 1024 * 1024;
const MAX_LARGE_FILE_BYTES = 50 * 1024 * 1024;
const MAX_STREAM_READ_BYTES = 80 * 1024 * 1024;
const MAX_CHUNK_UPLOAD_COUNT = 128;
const MAX_TOTAL_PENDING_UPLOAD_BYTES = 64 * 1024 * 1024;
const MAX_PENDING_UPLOADS = 3;
const HOST_RESOURCE_READ_MIN_LARGE_BYTES = 10 * 1024 * 1024;
const MAX_INLINE_SLIDE_RAW_BYTES = 600 * 1024; // ~800 KB base64 -> safely below 1 MiB host CallToolResult limit
const MAX_INLINE_HTML_BYTES = 750 * 1024;
const MAX_LRU_ITEMS = 24;
const LARGE_SCAN_SKIP_DIRS = new Set([
  "node_modules",
  ".git",
  ".hg",
  ".svn",
  ".venv",
  "venv",
  "__pycache__",
  ".cache",
  "dist",
  "build",
  "target",
  ".next",
  ".nuxt",
  "tmp",
]);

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
  ".pdf",
  ".png",
  ".jpg",
  ".jpeg",
  ".gif",
  ".webp",
  ".svg",
  ".bmp",
  ".ico",
  ".avif",
];

const VIEWER_RESOURCE_META = {
  ui: {
    prefersBorder: false,
    permissions: {
      clipboardWrite: {},
    },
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
      "Custom Antigravity side-pane file viewer that automatically renders clicked HTML, PowerPoint, Word, Excel/CSV, PDF, and image/SVG files with Ctrl+wheel zoom and Space+drag panning.",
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
      // Hide from model so only Antigravity's local file-viewer host entrypoint / app invokes this tool
      ui: { resourceUri: VIEWER_RESOURCE_URI, visibility: ["app"] },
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
      "Push a local OR remote SSH file (HTML, PPTX/PPT, DOCX/DOC, XLSX/XLS/CSV, PDF, Markdown, SVG, image) to Antigravity's Rich File Preview sidecar panel so it renders locally in the side pane. Supports local paths as well as remote SSH specs ('myserver-sz:/path/file.html', 'ssh://host/path/file.pdf', or sshHost + POSIX path).",
    inputSchema: {
      type: "object",
      properties: {
        path: {
          type: "string",
          description:
            "Absolute local path (or file:// URI), OR remote SSH path ('myserver-sz:/path/to/file.html', 'ssh://user@host:port/path', or POSIX '/path/to/file' when sshHost is set).",
        },
        sshHost: {
          type: "string",
          description:
            "Optional SSH host alias from ~/.ssh/config (e.g. 'myserver-sz') or hostname to fetch a remote server file for local rendering.",
        },
        sshUser: {
          type: "string",
          description: "Optional SSH username override (omit if configured in ~/.ssh/config).",
        },
        sshPort: {
          type: "number",
          description: "Optional SSH port override (1-65535; omit if configured in ~/.ssh/config).",
        },
        refresh: {
          type: "boolean",
          description: "For remote SSH files, set true to bypass local cache and force a fresh fetch.",
        },
        mode: {
          type: "string",
          enum: ["auto", "office", "fast"],
          description:
            "Rendering engine mode: 'auto' (recommended), 'office' (high-fidelity Microsoft Office / LibreOffice), or 'fast' (zero-dependency OOXML / docx-preview).",
        },
        workspaceRoot: {
          type: "string",
          description: "Optional local workspace root directory to register in the previewer file list.",
        },
      },
      required: ["path"],
    },
  },
  {
    name: "list_previewable_files",
    title: "List Previewable Files",
    description:
      "List previewable HTML, PowerPoint, Word, Excel, PDF, Markdown, and image files inside a local directory OR a remote SSH server directory.",
    inputSchema: {
      type: "object",
      properties: {
        root: {
          type: "string",
          description:
            "Local directory path to scan, OR remote SSH directory ('myserver-sz:~/work', 'ssh://host/path', or POSIX path when sshHost is set).",
        },
        sshHost: {
          type: "string",
          description: "Optional SSH host alias from ~/.ssh/config or hostname for remote directory scanning.",
        },
        sshUser: {
          type: "string",
          description: "Optional SSH username override.",
        },
        sshPort: {
          type: "number",
          description: "Optional SSH port override (1-65535).",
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
      "Get or update Rich File Preview settings such as maximum simultaneous preview tabs/panes (maxOpenTabs, 1-8, default 3), layout mode ('tabs' or 'split'), autoUpdate (true/false), and defaultTrustHtmlInteractive (true/false, default true).",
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
        defaultTrustHtmlInteractive: {
          type: "boolean",
          description:
            "Whether host-verified local HTML files automatically open in isolated interactive mode by default (default true; remote SSH HTML always defaults to scriptless Safe Static).",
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
    description: "App-only: push the current file bytes (or exact content-addressed blobKey / cached session tab blob) to the Rich File Preview sidecar panel.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        base64: { type: "string" },
        blobKey: { type: "string" },
        resourceUri: { type: "string" },
      },
      required: ["filename"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_probe_large_file",
    title: "Probe Authorized Large Local File Candidate",
    description:
      "App-only: non-blockingly probe already-authorized local workspace roots and recent preview history for a uniquely matching claimed-extension candidate (10-50 MiB), returning only a short displayHint and a single-use confirmation token bound to resourceUri without reading file contents.",
    inputSchema: {
      type: "object",
      properties: {
        resourceUri: { type: "string" },
        name: { type: "string" },
        expectedBytes: { type: "number" },
      },
      required: ["resourceUri", "name", "expectedBytes"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_confirm_large_file",
    title: "Confirm and Snapshot Large Local File",
    description:
      "App-only: after explicit user confirmation of a probed workspace candidate, verify the bound resourceUri and exact file identity (O_NOFOLLOW + 64-bit bigint fstatSync(fd) + post-open lstat identity check), stream a bounded immutable content-addressed snapshot (<=50 MiB) from that single descriptor, and return opaque blobKey/streamKey handles.",
    inputSchema: {
      type: "object",
      properties: {
        confirmToken: { type: "string" },
        resourceUri: { type: "string" },
      },
      required: ["confirmToken", "resourceUri"],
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
            "invalidate_blob",
            "get",
            "close",
            "pin",
            "clear_unpinned",
            "set_settings",
            "save_view_state",
            "get_view_state",
          ],
        },
        resourceUri: { type: "string" },
        contentKey: { type: "string" },
        viewState: { type: "object" },
        uploadId: { type: "string" },
        name: { type: "string" },
        base64: { type: "string" },
        text: { type: "string" },
        blobKey: { type: "string" },
        isText: { type: "boolean" },
        chunkIndex: { type: "number" },
        totalChunks: { type: "number" },
        expectedContentGen: { type: "string" },
        pinned: { type: "boolean" },
        maxOpenTabs: { type: "number" },
        layoutMode: { type: "string", enum: ["tabs", "split"] },
        defaultTrustHtmlInteractive: { type: "boolean" },
      },
      required: ["action"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_write_clipboard",
    title: "App-only Clipboard Fallback",
    description: "Internal MCP App helper: writes bounded UTF-8 text to the OS clipboard when nested webview clipboard APIs are blocked.",
    inputSchema: {
      type: "object",
      properties: {
        text: { type: "string" },
      },
      required: ["text"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_open_external_url",
    title: "App-only External URL Opener Fallback",
    description: "Internal MCP App helper: opens a strictly validated http/https URL in the system browser if host openLinks is unavailable.",
    inputSchema: {
      type: "object",
      properties: {
        url: { type: "string" },
      },
      required: ["url"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_resolve_local_link",
    title: "Resolve Relative Local Link from Open HTML",
    description:
      "App-only: locate the verified local source HTML via exact SHA-256 content match inside authorized workspace/recent roots, resolve a safe relative local previewable link within authorized roots, and return a file:// URI plus single-use fallback snapshot token.",
    inputSchema: {
      type: "object",
      properties: {
        resourceUri: { type: "string" },
        sourceName: { type: "string" },
        href: { type: "string" },
        sourceNavToken: { type: "string" },
      },
      required: ["resourceUri", "href"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
  {
    name: "app_load_local_link_snapshot",
    title: "Load Local Link Target Snapshot (Fallback)",
    description:
      "App-only: consume a single-use fallbackToken returned by app_resolve_local_link, re-verify exact file identity via O_NOFOLLOW + bigint fstatSync, and return bounded immutable snapshot handles for in-viewer fallback rendering.",
    inputSchema: {
      type: "object",
      properties: {
        fallbackToken: { type: "string" },
        resourceUri: { type: "string" },
      },
      required: ["fallbackToken", "resourceUri"],
    },
    _meta: { ui: { visibility: ["app"] } },
  },
];

// Bounded LRU in-memory lookup maps for app-only chunked/paged fetches
const blobFilesByKey = new Map(); // `${hash}:${ext}` -> { filePath, filename, ext, immutableSnapshot?, expectedSize? }
const pptSessions = new Map(); // cacheKey -> { kind, cacheDir?, manifest?, slides? }
const pdfFilesByKey = new Map(); // cacheKey -> string | { filePath, expectedSize?, maxBytes?, immutableSnapshot? }
const pendingLargeConfirms = new Map(); // confirmToken -> { realPath, allowedRoots, expectedSize, expectedMtimeNs, expectedCtimeNs, expectedIno, expectedDev, ext, baseName, createdAt }
const MAX_PENDING_CONFIRMS = 32;
const MAX_LARGE_CANDIDATE_MATCHES = 5;
const CONFIRM_TTL_MS = 5 * 60 * 1000;
const sessionLinkRoots = new Map(); // lowerRealDir -> realDir (bounded LRU of verified source directories in this MCP session)
const resolvedNavTokens = new Map(); // navToken -> { resourceUri, realPath, createdAt }
const pendingLocalLinkSnapshots = new Map(); // fallbackToken -> spec
const LOCAL_LINK_TOKEN_TTL_MS = 2 * 60 * 1000;
const LOCAL_LINK_NAV_TTL_MS = 30 * 60 * 1000;
const HTML_SOURCE_EXTS = new Set([".html", ".htm", ".xhtml"]);
let clientSupportsRoots = false;
let cachedMcpRoots = [];
let cachedMcpRootsIncomplete = false;
let mcpRootsFetchedAt = 0;
let mcpRootsEpoch = 0;
let serverReqSeq = 0;
const pendingServerRequests = new Map(); // id -> { resolve, timer }
// Bounded multi-file session tab registry persisted to state.json (metadata only in RAM; bytes in cache/mcp_blobs)
const SERVER_EPOCH = crypto.randomBytes(6).toString("hex");
let globalFenceSeq = 1;
function nextFenceToken() {
  return `${SERVER_EPOCH}:${++globalFenceSeq}`;
}
const sessionTabs = readState().sessionTabs.slice(0, 8).map((t) => ({ ...t, fenceToken: nextFenceToken() }));
const pendingTabUploads = new Map(); // uploadId -> { resourceUri, fenceToken, chunks: Buffer[], totalChunks, received, totalBytes, isText, createdAt }
let tabRev = 1;
let lastAppClipboardAt = 0;
let lastAppOpenUrlAt = 0;
let lastAppLocalLinkAt = 0;

function clearPendingUploadsForUri(resourceUri) {
  for (const [k, v] of pendingTabUploads.entries()) {
    if (v.resourceUri === resourceUri) pendingTabUploads.delete(k);
  }
}

function getPreviewSettings() {
  return readState().settings;
}

function persistTabs() {
  tabRev++;
  try {
    saveSessionTabs(sessionTabs);
    return true;
  } catch (err) {
    process.stderr.write(`[rich-preview] persistTabs failed: ${err instanceof Error ? err.message : String(err)}\n`);
    return false;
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
    if (removed) {
      evicted.push(removed.name);
      clearPendingUploadsForUri(removed.resourceUri);
    }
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

function upsertSessionTab({ resourceUri, name }) {
  if (!resourceUri) return { evicted: [] };
  const settings = getPreviewSettings();
  const now = Date.now();
  const ext = path.extname(String(name || "")).toLowerCase();
  const existing = sessionTabs.find((t) => t.resourceUri === resourceUri);
  if (existing) {
    if (name) existing.name = name;
    if (ext) existing.ext = ext;
    existing.lastUsedAt = now;
    return { evicted: trimSessionTabs(settings.maxOpenTabs) };
  }
  sessionTabs.push({
    resourceUri,
    name: name || "Untitled",
    ext,
    blobPath: null,
    isText: false,
    fenceToken: nextFenceToken(),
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

function writeBufferToHashBlob(filename, buf) {
  const rawExt = path.extname(String(filename || "")).toLowerCase();
  const ext = /^\.[a-z0-9]{1,8}$/.test(rawExt) ? rawExt : ".bin";
  const fullHash = crypto.createHash("sha256").update(buf).digest("hex");
  const hash = fullHash.slice(0, 24);
  const { cacheDir } = getDataPaths();
  const blobsDir = path.join(cacheDir, "mcp_blobs");
  fs.mkdirSync(blobsDir, { recursive: true });
  const tmpPath = path.join(blobsDir, `.tmp_buf_${process.pid}_${Date.now()}_${crypto.randomBytes(6).toString("hex")}`);
  let fd = null;
  try {
    fd = fs.openSync(tmpPath, "wx", 0o600);
    let off = 0;
    while (off < buf.length) {
      off += fs.writeSync(fd, buf, off, buf.length - off);
    }
    fs.closeSync(fd);
    fd = null;
    const finalPath = publishTempContentAddressedFile(tmpPath, blobsDir, hash, ext, buf.length, fullHash);
    pruneMcpBlobs();
    const cacheKey = `${hash}:${ext}`;
    const entry = {
      filePath: finalPath,
      filename: path.basename(filename || `file${ext}`),
      ext,
      immutableSnapshot: true,
      expectedSize: buf.length,
    };
    lruSet(blobFilesByKey, cacheKey, entry);
    // Strictly content-addressed render cache only: NEVER mutates sessionTabs.blobPath or fenceToken!
    return { cacheKey, ...entry };
  } catch (err) {
    if (fd !== null) {
      try {
        fs.closeSync(fd);
      } catch {
        // ignore
      }
    }
    try {
      if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    } catch {
      // ignore
    }
    throw err;
  }
}

function finalizeTempBlob(tmpPath, blobsDir, hash, ext, filename, expectedSize, fullHash = null) {
  const finalPath = publishTempContentAddressedFile(tmpPath, blobsDir, hash, ext, expectedSize, fullHash);
  pruneMcpBlobs();
  const cacheKey = `${hash}:${ext}`;
  const entry = {
    filePath: finalPath,
    filename: path.basename(filename || `file${ext}`),
    ext,
    immutableSnapshot: true,
    expectedSize,
  };
  lruSet(blobFilesByKey, cacheKey, entry);
  return { cacheKey, hash, ...entry };
}

function writeChunksToHashBlob(filename, chunks, totalExpectedBytes) {
  const rawExt = path.extname(String(filename || "")).toLowerCase();
  const ext = /^\.[a-z0-9]{1,8}$/.test(rawExt) ? rawExt : ".bin";
  const { cacheDir } = getDataPaths();
  const blobsDir = path.join(cacheDir, "mcp_blobs");
  fs.mkdirSync(blobsDir, { recursive: true });
  const tmpPath = path.join(blobsDir, `.tmp_${process.pid}_${Date.now()}_${crypto.randomBytes(6).toString("hex")}`);
  const hasher = crypto.createHash("sha256");
  let written = 0;
  let fd = null;
  try {
    fd = fs.openSync(tmpPath, "wx", 0o600);
    for (const chunk of chunks) {
      if (!chunk || chunk.length === 0) continue;
      written += chunk.length;
      if (written > MAX_LARGE_FILE_BYTES) {
        throw new Error("分块累计体积超过上限。");
      }
      hasher.update(chunk);
      let off = 0;
      while (off < chunk.length) {
        off += fs.writeSync(fd, chunk, off, chunk.length - off);
      }
    }
    if (Number.isInteger(totalExpectedBytes) && written !== totalExpectedBytes) {
      throw new Error("分块写入字节数不一致。");
    }
    fs.closeSync(fd);
    fd = null;
    const fullHash = hasher.digest("hex");
    const hash = fullHash.slice(0, 24);
    return finalizeTempBlob(tmpPath, blobsDir, hash, ext, filename, written, fullHash);
  } catch (err) {
    if (fd !== null) {
      try {
        fs.closeSync(fd);
      } catch {
        // ignore
      }
    }
    try {
      if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    } catch {
      // ignore
    }
    throw err;
  }
}

function getSafeReadOnlyOpenFlags() {
  let flags = fs.constants.O_RDONLY;
  if (process.platform !== "win32") {
    if (typeof fs.constants.O_NOFOLLOW === "number") flags |= fs.constants.O_NOFOLLOW;
    if (typeof fs.constants.O_NONBLOCK === "number") flags |= fs.constants.O_NONBLOCK;
  }
  return flags;
}

function snapshotFdToHashBlob(srcFd, filename, expectedSize, expectedIdentity = null) {
  const { filePath, hash, ext, totalRead } = snapshotFdToContentAddressedFile(
    srcFd,
    filename,
    expectedSize,
    expectedIdentity,
    { maxBytes: MAX_LARGE_FILE_BYTES }
  );
  pruneMcpBlobs();
  const cacheKey = `${hash}:${ext}`;
  const entry = {
    filePath,
    filename: path.basename(filename || `file${ext}`),
    ext,
    immutableSnapshot: true,
    expectedSize: totalRead,
  };
  lruSet(blobFilesByKey, cacheKey, entry);
  return { cacheKey, hash, ...entry };
}

function ensureHashFile(filename, base64, existingCacheKey, resourceUri = null) {
  // Freshly supplied base64 ALWAYS takes precedence over existingCacheKey and URI cache
  if (typeof base64 === "string" && base64.length > 0) {
    const buf = decodeBoundedBase64(base64, MAX_MCP_INPUT_BYTES);
    return writeBufferToHashBlob(filename, buf);
  }
  if (existingCacheKey) {
    const found = lruGet(blobFilesByKey, existingCacheKey);
    if (found && fs.existsSync(found.filePath)) {
      const lst = fs.lstatSync(found.filePath);
      if (lst.isSymbolicLink() || !lst.isFile() || lst.size > MAX_LARGE_FILE_BYTES) {
        throw new Error("缓存快照文件无效或超过 50 MiB 上限。");
      }
      if (Number.isInteger(found.expectedSize) && lst.size !== found.expectedSize) {
        throw new Error("缓存快照文件大小发生变化，请重新加载。");
      }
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
  throw new Error("Missing file bytes.");
}

function isFilesystemRootDir(dirPath) {
  const resolved = path.resolve(dirPath);
  return resolved === path.parse(resolved).root;
}

function formatShortDisplayHint(realPath) {
  const base = path.basename(realPath);
  const parent = path.basename(path.dirname(realPath));
  return parent ? `…/${parent}/${base}` : base;
}

function formatCandidateDisplayHint(realPath, matchedRoot = "") {
  if (matchedRoot) {
    const rootReal = safeRealpath(matchedRoot);
    if (rootReal && !isFilesystemRootDir(rootReal) && isPathInsideDir(realPath, rootReal)) {
      const rootName = path.basename(rootReal);
      const rel = path.relative(rootReal, realPath);
      const parts = rel.split(/[\\/]+/).filter(Boolean);
      if (rootName && parts.length > 0 && !parts.includes("..")) {
        if (parts.length <= 3) return `${rootName}/${parts.join("/")}`;
        return `${rootName}/…/${parts.slice(-2).join("/")}`;
      }
    }
  }
  return formatShortDisplayHint(realPath);
}

function pruneExpiredConfirms(now = Date.now()) {
  for (const [k, v] of pendingLargeConfirms.entries()) {
    if (now - v.createdAt > CONFIRM_TTL_MS) pendingLargeConfirms.delete(k);
  }
}

const HOST_RESOURCE_URI_RE = /^antigravity-file:\/\/[^\s\u0000-\u001f]+$/i;

function copyVerifiedFileToUploads(filePath, filename, { expectedSize = null, maxBytes = MAX_LARGE_FILE_BYTES } = {}) {
  if (!filePath || typeof filePath !== "string") {
    throw new Error("指定的内容缓存已过期，请重新尝试打开侧边栏。");
  }
  if (isInsideRemoteCacheDir(filePath)) {
    throw new Error("安全策略拒绝推送 SSH 缓存文件。");
  }
  let lst;
  try {
    lst = fs.lstatSync(filePath, { bigint: true });
  } catch {
    throw new Error("指定的内容缓存已过期，请重新尝试打开侧边栏。");
  }
  const maxBig = BigInt(maxBytes);
  if (lst.isSymbolicLink() || !lst.isFile() || lst.size > maxBig) {
    throw new Error("文件类型无效或体积超过 50 MiB 限制，请直接在侧边栏中选择本地文件打开。");
  }
  if (expectedSize !== null && lst.size !== BigInt(expectedSize)) {
    throw new Error("内容快照已变化，请重新加载后再推往侧边栏。");
  }
  const openFlags = getSafeReadOnlyOpenFlags();
  let fd;
  try {
    fd = fs.openSync(filePath, openFlags);
  } catch {
    throw new Error("无法打开缓存快照文件，请重新加载后再推往侧边栏。");
  }
  try {
    const fst = fs.fstatSync(fd, { bigint: true });
    if (!fst.isFile() || fst.size > maxBig) {
      throw new Error("文件类型无效或体积超过 50 MiB 限制，请直接在侧边栏中选择本地文件打开。");
    }
    if (expectedSize !== null && fst.size !== BigInt(expectedSize)) {
      throw new Error("内容快照在复制期间发生变化，请重新加载后再推往侧边栏。");
    }
    if (fst.dev !== lst.dev || fst.ino !== lst.ino) {
      throw new Error("内容快照身份在复制期间发生变化，请重新加载后再推往侧边栏。");
    }
    // Re-check post-open lstat (closes Windows non-O_NOFOLLOW reparse-point swap gap)
    let postLst;
    try {
      postLst = fs.lstatSync(filePath, { bigint: true });
    } catch {
      throw new Error("内容快照路径在复制期间失效，请重新加载后再推往侧边栏。");
    }
    if (postLst.isSymbolicLink() || !postLst.isFile() || postLst.dev !== fst.dev || postLst.ino !== fst.ino) {
      throw new Error("内容快照身份在复制期间被替换，请重新加载后再推往侧边栏。");
    }
    return saveUploadedFileFromFd(filename, fd, Number(fst.size), maxBytes, (copiedFd) => {
      const postFst = fs.fstatSync(copiedFd, { bigint: true });
      if (
        !postFst.isFile() ||
        postFst.size !== fst.size ||
        postFst.dev !== fst.dev ||
        postFst.ino !== fst.ino ||
        postFst.mtimeNs !== fst.mtimeNs ||
        postFst.ctimeNs !== fst.ctimeNs
      ) {
        throw new Error("内容快照在复制到侧边栏期间被原地修改，请重新加载后再试。");
      }
    });
  } finally {
    fs.closeSync(fd);
  }
}

async function probeAuthorizedLargeLocalFile({ resourceUri, name, expectedBytes, maxVisitedOverride = null }) {
  const uri = String(resourceUri || "").trim();
  if (!HOST_RESOURCE_URI_RE.test(uri)) {
    return { ok: true, found: false, ambiguous: false, scanIncomplete: false, reason: "invalid_uri" };
  }
  const baseName = path.basename(String(name || "").trim());
  if (!baseName || baseName === "." || baseName === "..") {
    return { ok: true, found: false, ambiguous: false, scanIncomplete: false, reason: "invalid_name" };
  }
  const ext = path.extname(baseName).toLowerCase();
  if (!CLAIMED_EXTENSIONS.includes(ext)) {
    return { ok: true, found: false, ambiguous: false, scanIncomplete: false, reason: "unsupported_ext" };
  }
  if (isBlockedExecutable(baseName) || isSensitivePath(baseName)) {
    return { ok: true, found: false, ambiguous: false, scanIncomplete: false, reason: "blocked_name" };
  }
  const sizeNum = Number(expectedBytes);
  if (!Number.isSafeInteger(sizeNum) || sizeNum <= HOST_RESOURCE_READ_MIN_LARGE_BYTES || sizeNum > MAX_LARGE_FILE_BYTES) {
    return { ok: true, found: false, ambiguous: false, scanIncomplete: false, reason: "out_of_range" };
  }
  const sizeBig = BigInt(sizeNum);
  const maxLargeBig = BigInt(MAX_LARGE_FILE_BYTES);
  const targetCmp = process.platform === "win32" ? baseName.toLowerCase() : baseName;

  const MAX_DEPTH = 6;
  const envBudget = Number(process.env.RICH_PREVIEW_MAX_SCAN_ENTRIES || 0);
  const hasExplicitBudget =
    (Number.isInteger(maxVisitedOverride) && maxVisitedOverride > 0) ||
    (Number.isInteger(envBudget) && envBudget > 0 && envBudget <= 8000);
  const perRootBudget =
    Number.isInteger(maxVisitedOverride) && maxVisitedOverride > 0
      ? maxVisitedOverride
      : Number.isInteger(envBudget) && envBudget > 0 && envBudget <= 8000
        ? envBudget
        : 8000;
  // shortcut: per-root budget (8k) + total safety cap (48k) bounds scan latency across many historical workspaces; raise only if users register >6 huge workspaces
  const totalHistoryBudget = hasExplicitBudget ? perRootBudget : 48000;
  const totalActiveBudget = hasExplicitBudget ? perRootBudget : 24000;

  const registerRootInto = (rawDir, rootMap, { trackRootError = false, onIncomplete } = {}) => {
    // Explicit policy exclusions (empty, remote SSH URI, filesystem root, SSH cache, sensitive dir)
    if (!rawDir || typeof rawDir !== "string") return null;
    if (/^ssh:\/\//i.test(rawDir)) return null;
    const norm = normalizeFilePath(rawDir);
    if (!norm) {
      if (trackRootError && onIncomplete) onIncomplete();
      return null;
    }
    if (isFilesystemRootDir(norm) || isInsideRemoteCacheDir(norm) || isSensitivePath(norm)) return null;
    try {
      const real = safeRealpath(norm);
      if (!real) {
        if (trackRootError && onIncomplete) onIncomplete();
        return null;
      }
      if (isFilesystemRootDir(real) || isInsideRemoteCacheDir(real) || isSensitivePath(real)) return null;
      if (!fs.statSync(real).isDirectory()) {
        if (trackRootError && onIncomplete) onIncomplete();
        return null;
      }
      const k = process.platform === "win32" ? real.toLowerCase() : real;
      if (!rootMap.has(k)) rootMap.set(k, real);
      return real;
    } catch (err) {
      if (trackRootError && err?.code !== "ENOENT" && onIncomplete) {
        onIncomplete();
      }
      return null;
    }
  };

  const inspectCandidateInto = async (
    candPath,
    { fromDirectHistory = false, matchedRoot = "", allowedRoots, matches, onIncomplete }
  ) => {
    if (matches.size >= MAX_LARGE_CANDIDATE_MATCHES) return;
    const candBase = path.basename(candPath);
    const candCmp = process.platform === "win32" ? candBase.toLowerCase() : candBase;
    if (candCmp !== targetCmp) return;
    if (isInsideRemoteCacheDir(candPath) || isSensitivePath(candPath) || isBlockedExecutable(candPath)) return;
    let lst;
    try {
      lst = await fs.promises.lstat(candPath, { bigint: true });
    } catch (err) {
      // Narrow ENOENT exception strictly to the initial lstat(parentDir):
      // once parentDir exists, ANY error during verification/opendir/read/close fails closed as scanIncomplete!
      if (fromDirectHistory && err?.code === "ENOENT") {
        const parentDir = path.dirname(candPath);
        let pLst;
        try {
          pLst = await fs.promises.lstat(parentDir, { bigint: true });
        } catch (parentErr) {
          if (parentErr?.code !== "ENOENT") onIncomplete();
          return;
        }
        if (pLst.isSymbolicLink() || !pLst.isDirectory()) {
          onIncomplete();
          return;
        }
        try {
          const pReal = safeRealpath(parentDir);
          if (!pReal || isInsideRemoteCacheDir(pReal) || isSensitivePath(pReal)) {
            onIncomplete();
            return;
          }
          const pHandle = await fs.promises.opendir(pReal);
          try {
            await pHandle.read();
          } finally {
            await pHandle.close();
          }
          try {
            await fs.promises.lstat(candPath, { bigint: true });
            onIncomplete(); // appeared during check -> race
          } catch (reErr) {
            if (reErr?.code !== "ENOENT") onIncomplete();
          }
        } catch {
          // Any failure (including ENOENT) AFTER parentDir was confirmed to exist signals a mid-check change!
          onIncomplete();
        }
        return;
      }
      onIncomplete();
      return;
    }
    if (lst.isSymbolicLink() || !lst.isFile()) return;
    try {
      const checked = assertReadablePreviewFile(candPath, { allowOutsideRoots: false, allowedRoots });
      if (isInsideRemoteCacheDir(checked.realPath)) return;
      const fst = await fs.promises.stat(checked.realPath, { bigint: true });
      // Compare ALL observed metadata between initial lstat and post-authorization stat BEFORE size filtering:
      // any observed drift (dev, ino, size, mtimeNs, ctimeNs) fails closed with scanIncomplete = true!
      if (
        fst.dev !== lst.dev ||
        fst.ino !== lst.ino ||
        fst.size !== lst.size ||
        fst.mtimeNs !== lst.mtimeNs ||
        fst.ctimeNs !== lst.ctimeNs
      ) {
        onIncomplete();
        return;
      }
      if (!fst.isFile() || fst.size !== sizeBig || fst.size > maxLargeBig) return;
      // Verify file is actually readable (catches POSIX chmod 000 & Windows ACL read-deny) before admitting candidate
      const probeHandle = await fs.promises.open(checked.realPath, getSafeReadOnlyOpenFlags());
      await probeHandle.close();
      const dedupeKey = process.platform === "win32" ? checked.realPath.toLowerCase() : checked.realPath;
      if (!matches.has(dedupeKey)) {
        matches.set(dedupeKey, {
          realPath: checked.realPath,
          matchedRoot: matchedRoot || "",
          sizeBig: fst.size,
          sizeNum: Number(fst.size),
          mtimeNs: fst.mtimeNs,
          ctimeNs: fst.ctimeNs,
          mtimeMs: Number(fst.mtimeMs),
          ino: fst.ino,
          dev: fst.dev,
        });
      }
    } catch {
      // Any post-lstat failure (mid-scan race, auth error, stat error) ALWAYS fails closed!
      onIncomplete();
    }
  };

  // Non-blocking per-root BFS using fs.promises.opendir() so one huge/deep historical root never starves sibling roots.
  // Only roots that complete with ZERO errors/truncations merge into `completedDirMinDepth` (fixes nested-root skipping).
  const scanRootsList = async (rootsToScan, { allowedRoots, matches, completedDirMinDepth, totalBudget }) => {
    let anyIncomplete = false;
    let remainingTotal = totalBudget;

    for (let rIdx = 0; rIdx < rootsToScan.length; rIdx++) {
      const rootDir = rootsToScan[rIdx];
      const rootKey0 = process.platform === "win32" ? rootDir.toLowerCase() : rootDir;
      const prevRootMinDepth = completedDirMinDepth.get(rootKey0);
      if (prevRootMinDepth !== undefined && prevRootMinDepth <= 0) {
        continue;
      }
      if (matches.size >= MAX_LARGE_CANDIDATE_MATCHES) {
        anyIncomplete = true;
        break;
      }
      if (remainingTotal <= 0) {
        anyIncomplete = true;
        break;
      }
      const rootBudget = Math.min(perRootBudget, remainingTotal);
      let rootVisited = 0;
      let rootIncomplete = false;
      const markRootIncomplete = () => {
        rootIncomplete = true;
      };
      const rootSeenDepths = new Map();
      const queue = [{ dir: rootDir, depth: 0 }];
      let qHead = 0;

      while (qHead < queue.length && matches.size < MAX_LARGE_CANDIDATE_MATCHES) {
        if (rootVisited >= rootBudget) {
          rootIncomplete = true;
          break;
        }
        const { dir, depth } = queue[qHead++];
        let dirReal;
        let dirDev;
        let dirIno;
        const verifyDirConsistency = async () => {
          const dLst = await fs.promises.lstat(dir, { bigint: true });
          if (dLst.isSymbolicLink() || !dLst.isDirectory() || dLst.dev !== dirDev || dLst.ino !== dirIno) {
            return false;
          }
          const dReal = safeRealpath(dir);
          if (
            !dReal ||
            dReal !== dirReal ||
            isInsideRemoteCacheDir(dReal) ||
            isSensitivePath(dReal) ||
            !allowedRoots.some((root) => isPathInsideDir(dReal, root))
          ) {
            return false;
          }
          const dRealLst = await fs.promises.lstat(dReal, { bigint: true });
          return (
            !dRealLst.isSymbolicLink() &&
            dRealLst.isDirectory() &&
            dRealLst.dev === dirDev &&
            dRealLst.ino === dirIno
          );
        };
        try {
          const dirLst = await fs.promises.lstat(dir, { bigint: true });
          if (dirLst.isSymbolicLink() || !dirLst.isDirectory()) {
            rootIncomplete = true;
            continue;
          }
          dirReal = safeRealpath(dir);
          if (
            !dirReal ||
            isInsideRemoteCacheDir(dirReal) ||
            isSensitivePath(dirReal) ||
            !allowedRoots.some((root) => isPathInsideDir(dirReal, root))
          ) {
            rootIncomplete = true;
            continue;
          }
          const realDirLst = await fs.promises.lstat(dirReal, { bigint: true });
          if (
            realDirLst.isSymbolicLink() ||
            !realDirLst.isDirectory() ||
            realDirLst.dev !== dirLst.dev ||
            realDirLst.ino !== dirLst.ino
          ) {
            rootIncomplete = true;
            continue;
          }
          dirDev = realDirLst.dev;
          dirIno = realDirLst.ino;
        } catch {
          rootIncomplete = true;
          continue;
        }
        const dirKey = process.platform === "win32" ? dirReal.toLowerCase() : dirReal;
        const prevCompletedDepth = completedDirMinDepth.get(dirKey);
        if ((prevCompletedDepth !== undefined && prevCompletedDepth <= depth) || rootSeenDepths.has(dirKey)) {
          continue;
        }
        rootSeenDepths.set(dirKey, depth);

        let dirHandle;
        try {
          dirHandle = await fs.promises.opendir(dirReal);
        } catch {
          rootIncomplete = true;
          continue;
        }
        try {
          if (!(await verifyDirConsistency())) {
            rootIncomplete = true;
            continue;
          }
          let dirEof = false;
          while (matches.size < MAX_LARGE_CANDIDATE_MATCHES) {
            if (rootVisited >= rootBudget) {
              const extraEnt = await dirHandle.read();
              if (extraEnt) rootIncomplete = true;
              else dirEof = true;
              break;
            }
            const ent = await dirHandle.read();
            if (!ent) {
              dirEof = true;
              break;
            }
            rootVisited++;
            remainingTotal--;
            const full = path.join(dirReal, ent.name);
            let isSym = ent.isSymbolicLink();
            let isDir = ent.isDirectory();
            let isFile = ent.isFile();
            if (!isSym && !isDir && !isFile) {
              try {
                const unknownLst = await fs.promises.lstat(full, { bigint: true });
                isSym = unknownLst.isSymbolicLink();
                isDir = !isSym && unknownLst.isDirectory();
                isFile = !isSym && unknownLst.isFile();
              } catch {
                rootIncomplete = true;
                continue;
              }
            }
            if (isSym) continue;
            if (isDir) {
              if (ent.name.startsWith(".") || LARGE_SCAN_SKIP_DIRS.has(ent.name.toLowerCase())) continue;
              if (isInsideRemoteCacheDir(full) || isSensitivePath(full)) continue;
              if (depth >= MAX_DEPTH) {
                rootIncomplete = true;
                continue;
              }
              queue.push({ dir: full, depth: depth + 1 });
            } else if (isFile) {
              await inspectCandidateInto(full, {
                fromDirectHistory: false,
                matchedRoot: rootDir,
                allowedRoots,
                matches,
                onIncomplete: markRootIncomplete,
              });
            }
          }
          if (!dirEof && matches.size >= MAX_LARGE_CANDIDATE_MATCHES) {
            const extraEnt = await dirHandle.read();
            if (extraEnt) rootIncomplete = true;
          }
          if (!(await verifyDirConsistency())) {
            rootIncomplete = true;
          }
        } catch {
          rootIncomplete = true;
        } finally {
          try {
            await dirHandle.close();
          } catch {
            rootIncomplete = true;
          }
        }
      }
      if (qHead < queue.length) {
        rootIncomplete = true;
      }
      if (rootIncomplete) {
        anyIncomplete = true;
      } else {
        for (const [dKey, dDepth] of rootSeenDepths.entries()) {
          const prev = completedDirMinDepth.get(dKey);
          if (prev === undefined || dDepth < prev) {
            completedDirMinDepth.set(dKey, dDepth);
          }
        }
      }
    }
    return anyIncomplete;
  };

  const mintCandidateToken = (match, boundAllowedRoots, hintRoots) => {
    const now = Date.now();
    pruneExpiredConfirms(now);
    while (pendingLargeConfirms.size >= MAX_PENDING_CONFIRMS) {
      const oldest = pendingLargeConfirms.keys().next().value;
      if (!oldest) break;
      pendingLargeConfirms.delete(oldest);
    }
    let bestRoot = match.matchedRoot || "";
    if (!bestRoot && Array.isArray(hintRoots)) {
      for (const r of hintRoots) {
        if (isPathInsideDir(match.realPath, r) && r.length > bestRoot.length) {
          bestRoot = r;
        }
      }
    }
    const confirmToken = `cfm_${crypto.randomBytes(16).toString("hex")}`;
    pendingLargeConfirms.set(confirmToken, {
      resourceUri: uri,
      realPath: match.realPath,
      allowedRoots: boundAllowedRoots,
      expectedSize: match.sizeBig,
      expectedMtimeNs: match.mtimeNs,
      expectedCtimeNs: match.ctimeNs,
      expectedIno: match.ino,
      expectedDev: match.dev,
      ext,
      baseName: path.basename(match.realPath),
      createdAt: now,
    });
    const mtimeIso = new Date(match.mtimeMs).toISOString().replace("T", " ").slice(0, 19);
    return {
      confirmToken,
      displayHint: formatCandidateDisplayHint(match.realPath, bestRoot),
      totalBytes: match.sizeNum,
      mtimeIso,
      ext,
    };
  };

  const buildProbeResponse = ({ matches, scanIncomplete, boundAllowedRoots, hintRoots, matchScope }) => {
    if (matches.size >= 2) {
      const candidates = Array.from(matches.values())
        .slice(0, MAX_LARGE_CANDIDATE_MATCHES)
        .map((m) => mintCandidateToken(m, boundAllowedRoots, hintRoots));
      return {
        ok: true,
        found: false,
        ambiguous: true,
        scanIncomplete,
        matchCount: matches.size,
        reason: "ambiguous",
        candidates,
      };
    }
    if (matches.size === 0) {
      return {
        ok: true,
        found: false,
        ambiguous: false,
        scanIncomplete,
        reason: scanIncomplete ? "scan_incomplete" : "not_found",
      };
    }
    const onlyMatch = matches.values().next().value;
    if (scanIncomplete) {
      // Fail-closed on global uniqueness (found=false, no top-level confirmToken),
      // while surfacing the verified candidate for explicit user-checked one-click rendering.
      const candidates = [mintCandidateToken(onlyMatch, boundAllowedRoots, hintRoots)];
      return {
        ok: true,
        found: false,
        ambiguous: false,
        scanIncomplete: true,
        reason: "scan_incomplete",
        candidates,
      };
    }
    const item = mintCandidateToken(onlyMatch, boundAllowedRoots, hintRoots);
    return {
      ok: true,
      found: true,
      ambiguous: false,
      scanIncomplete: false,
      matchScope,
      ...item,
    };
  };

  // Phase 1: Prefer active host-reported MCP workspace roots (`roots/list`) first so unrelated
  // historical workspaces never slow down or invalidate a clean active-workspace match.
  // Any filtered/unreadable/timed-out/raced MCP root MUST propagate `phase1Incomplete = true` (fail-closed).
  const phase1AllowedMap = new Map();
  const phase1ScanRootKeys = new Set();
  const phase1ScanRoots = [];
  const mcpMeta = await getMcpWorkspaceRootsWithMeta();
  let phase1Incomplete = Boolean(mcpMeta.incomplete);
  for (const r of mcpMeta.roots) {
    const real = registerRootInto(r, phase1AllowedMap, {
      trackRootError: true,
      onIncomplete: () => {
        phase1Incomplete = true;
      },
    });
    if (real) {
      const k = process.platform === "win32" ? real.toLowerCase() : real;
      if (!phase1ScanRootKeys.has(k)) {
        phase1ScanRootKeys.add(k);
        phase1ScanRoots.push(real);
      }
    }
  }

  const completedDirMinDepth = new Map();
  const phase1Matches = new Map();
  if (phase1ScanRoots.length > 0) {
    const phase1AllowedRoots = Array.from(phase1AllowedMap.values());
    const scanInc = await scanRootsList(phase1ScanRoots, {
      allowedRoots: phase1AllowedRoots,
      matches: phase1Matches,
      completedDirMinDepth,
      totalBudget: totalActiveBudget,
    });
    if (scanInc) phase1Incomplete = true;
    if (phase1Matches.size > 0) {
      return buildProbeResponse({
        matches: phase1Matches,
        scanIncomplete: phase1Incomplete,
        boundAllowedRoots: phase1AllowedRoots,
        hintRoots: phase1ScanRoots,
        matchScope: "active_workspace",
      });
    }
  }

  // Phase 2: Fall back to persisted authorized workspaceRoots + recentFiles/activeFile
  const st = readState();
  let scanIncomplete = phase1Incomplete;
  const markGlobalIncomplete = () => {
    scanIncomplete = true;
  };
  const allowedRootSet = new Map(phase1AllowedMap);
  const scanRootKeys = new Set();
  const scanRoots = [];
  for (const r of Array.isArray(st.workspaceRoots) ? st.workspaceRoots : []) {
    const real = registerRootInto(r, allowedRootSet, {
      trackRootError: true,
      onIncomplete: markGlobalIncomplete,
    });
    if (real) {
      const k = process.platform === "win32" ? real.toLowerCase() : real;
      if (!scanRootKeys.has(k)) {
        scanRootKeys.add(k);
        scanRoots.push(real);
      }
    }
  }

  const directCandidates = [];
  const registerDirectFile = (rawPath) => {
    if (!rawPath || typeof rawPath !== "string" || /^ssh:\/\//i.test(rawPath)) return;
    const norm = normalizeFilePath(rawPath);
    if (!norm || isInsideRemoteCacheDir(norm) || isSensitivePath(norm)) return;
    registerRootInto(path.dirname(norm), allowedRootSet);
    directCandidates.push(norm);
  };
  if (st.activeFile && !st.activeFileRemote) {
    registerDirectFile(st.activeFile);
  }
  for (const rf of Array.isArray(st.recentFiles) ? st.recentFiles : []) {
    if (!rf || rf.isRemote || rf.remote || !rf.path) continue;
    registerDirectFile(rf.path);
  }

  const allowedRoots = Array.from(allowedRootSet.values());
  if (allowedRoots.length === 0) {
    return {
      ok: true,
      found: false,
      ambiguous: false,
      scanIncomplete,
      reason: scanIncomplete ? "scan_incomplete" : "no_authorized_roots",
    };
  }

  const matches = new Map();
  for (let i = 0; i < directCandidates.length; i++) {
    if (matches.size >= MAX_LARGE_CANDIDATE_MATCHES) {
      scanIncomplete = true;
      break;
    }
    await inspectCandidateInto(directCandidates[i], {
      fromDirectHistory: true,
      matchedRoot: "",
      allowedRoots,
      matches,
      onIncomplete: markGlobalIncomplete,
    });
  }

  const phase2ScanInc = await scanRootsList(scanRoots, {
    allowedRoots,
    matches,
    completedDirMinDepth,
    totalBudget: totalHistoryBudget,
  });
  if (phase2ScanInc) scanIncomplete = true;

  return buildProbeResponse({
    matches,
    scanIncomplete,
    boundAllowedRoots: allowedRoots,
    hintRoots: [...phase1ScanRoots, ...scanRoots],
    matchScope: "authorized_workspaces",
  });
}

function snapshotVerifiedLocalSpec(spec) {
  let lst;
  try {
    lst = fs.lstatSync(spec.realPath, { bigint: true });
  } catch {
    throw new Error("目标文件已不存在，请重试或从文件树打开。");
  }
  const maxLargeBig = BigInt(MAX_LARGE_FILE_BYTES);
  if (lst.isSymbolicLink() || !lst.isFile()) {
    throw new Error("目标文件类型无效（不支持符号链接或非常规文件）。");
  }
  if (lst.size !== spec.expectedSize || lst.size > maxLargeBig) {
    throw new Error("目标文件体积在校验期间发生变化，请重试。");
  }
  if (lst.dev !== spec.expectedDev || lst.ino !== spec.expectedIno) {
    throw new Error("目标文件身份在校验期间被替换，已中止读取。");
  }
  if (!Array.isArray(spec.allowedRoots) || spec.allowedRoots.length === 0) {
    throw new Error("缺少已授权目录范围，已中止读取。");
  }
  const checked = assertReadablePreviewFile(spec.realPath, {
    allowOutsideRoots: false,
    allowedRoots: spec.allowedRoots,
  });
  if (checked.realPath !== spec.realPath || isInsideRemoteCacheDir(checked.realPath)) {
    throw new Error("目标文件路径校验失败，请重试。");
  }

  const openFlags = getSafeReadOnlyOpenFlags();
  let fd;
  try {
    fd = fs.openSync(spec.realPath, openFlags);
  } catch {
    throw new Error("无法打开目标文件，请检查权限或手动选择本地文件。");
  }
  try {
    const fst = fs.fstatSync(fd, { bigint: true });
    if (!fst.isFile() || fst.size !== spec.expectedSize || fst.size > maxLargeBig) {
      throw new Error("目标文件体积在读取期间发生变化，请重试。");
    }
    if (fst.mtimeNs !== spec.expectedMtimeNs || fst.ctimeNs !== spec.expectedCtimeNs) {
      throw new Error("目标文件在读取期间已被修改，请重试。");
    }
    if (fst.ino !== spec.expectedIno || fst.dev !== spec.expectedDev) {
      throw new Error("目标文件身份在读取期间被替换，已中止读取。");
    }
    // Post-open lstat verification closes Windows non-O_NOFOLLOW reparse-point swap window
    let postLst;
    try {
      postLst = fs.lstatSync(spec.realPath, { bigint: true });
    } catch {
      throw new Error("目标文件路径在打开后失效，已中止读取。");
    }
    if (postLst.isSymbolicLink() || !postLst.isFile() || postLst.dev !== fst.dev || postLst.ino !== fst.ino) {
      throw new Error("目标文件身份在打开期间被替换，已中止读取。");
    }
    // Stream exact verified bytes from THIS single FD into an immutable content-addressed private snapshot,
    // and re-verify fstatSync(fd) (size, dev, ino, mtimeNs, ctimeNs) AFTER copy & BEFORE publishing!
    const snapshot = snapshotFdToHashBlob(fd, spec.baseName, Number(fst.size), {
      size: fst.size,
      dev: fst.dev,
      ino: fst.ino,
      mtimeNs: fst.mtimeNs,
      ctimeNs: fst.ctimeNs,
    });
    const streamKey = `${snapshot.cacheKey}:stream`;
    lruSet(pdfFilesByKey, streamKey, {
      filePath: snapshot.filePath,
      immutableSnapshot: true,
      expectedSize: snapshot.expectedSize,
      maxBytes: MAX_LARGE_FILE_BYTES,
    });
    return {
      ok: true,
      blobKey: snapshot.cacheKey,
      streamKey,
      totalBytes: snapshot.expectedSize,
      chunkSize: 524288,
      ext: snapshot.ext,
    };
  } finally {
    fs.closeSync(fd);
  }
}

function confirmAndSnapshotLargeLocalFile(confirmToken, resourceUri) {
  const token = String(confirmToken || "").trim();
  const uri = String(resourceUri || "").trim();
  const now = Date.now();
  pruneExpiredConfirms(now);
  const spec = pendingLargeConfirms.get(token);
  if (!spec) {
    throw new Error("大文件确认令牌无效或已过期，请点击重试或手动选择本地文件。");
  }
  // Single-use token: consume immediately before any verification or open
  pendingLargeConfirms.delete(token);
  if (!uri || uri !== spec.resourceUri) {
    throw new Error("大文件确认令牌与目标资源 URI 不匹配，请重试或手动选择本地文件。");
  }
  return snapshotVerifiedLocalSpec(spec);
}

const LOCAL_LINK_URI_RE = /^local-(?:link|confirmed):\/\/[^\s\u0000-\u001f]+$/i;

function isBroadOrUnsafeAnchorDir(dir) {
  if (!dir || typeof dir !== "string") return true;
  if (isFilesystemRootDir(dir) || isInsideRemoteCacheDir(dir) || isSensitivePath(dir)) return true;
  const cmp = (p) => {
    const r = safeRealpath(p);
    return process.platform === "win32" ? r.toLowerCase() : r;
  };
  const realDir = safeRealpath(dir);
  const dCmp = cmp(realDir);
  const home = os.homedir();
  const pluginRoot = resolvePluginRoot(__dirname);
  const dataDir = getDataPaths().dataDir;
  const geminiDir = path.join(home, ".gemini");
  const agyDir = path.join(geminiDir, "antigravity");
  const blockedSubtrees = [
    pluginRoot,
    dataDir,
    path.join(geminiDir, "config"),
    path.join(agyDir, "brain"),
    path.join(home, "AppData", "Roaming"),
  ];
  for (const sub of blockedSubtrees) {
    if (sub && isPathInsideDir(realDir, sub)) return true;
  }
  const blockedExactDirs = [
    home,
    path.dirname(home),
    os.tmpdir(),
    geminiDir,
    agyDir,
    path.join(agyDir, "scratch"),
    path.join(home, "Downloads"),
    path.join(home, "Documents"),
    path.join(home, "Desktop"),
    path.join(home, "Pictures"),
    path.join(home, "Videos"),
    path.join(home, "Music"),
    path.join(home, "OneDrive"),
    path.join(home, "AppData"),
    path.join(home, "AppData", "Local"),
    path.join(home, "AppData", "LocalLow"),
    path.join(home, "Library"),
  ];
  for (const exact of blockedExactDirs) {
    if (exact && dCmp === cmp(exact)) return true;
  }
  if (process.platform === "win32") {
    const winSys = [
      process.env.SystemRoot || "C:\\Windows",
      process.env.ProgramFiles || "C:\\Program Files",
      process.env["ProgramFiles(x86)"] || "C:\\Program Files (x86)",
      process.env.ProgramData || "C:\\ProgramData",
    ];
    for (const s of winSys) {
      if (s && isPathInsideDir(realDir, s)) return true;
    }
  } else {
    const posixExact = new Set([
      "/tmp",
      "/private/tmp",
      "/var",
      "/private/var",
      "/etc",
      "/private/etc",
      "/usr",
      "/System",
      "/Library",
      "/Applications",
      "/opt",
      "/Volumes",
      "/mnt",
      "/root",
      "/home",
      "/Users",
    ]);
    if (posixExact.has(realDir)) return true;
    for (const s of ["/etc", "/private/etc", "/usr", "/System"]) {
      if (isPathInsideDir(realDir, s)) return true;
    }
  }
  return false;
}

function sendServerRequest(method, params = {}, timeoutMs = 1500) {
  const id = `rp_srv_${++serverReqSeq}`;
  return new Promise((resolve) => {
    const timer = setTimeout(() => {
      pendingServerRequests.delete(id);
      resolve(null);
    }, timeoutMs);
    pendingServerRequests.set(id, {
      resolve: (val) => {
        clearTimeout(timer);
        resolve(val);
      },
      timer,
    });
    try {
      sendMessage({ jsonrpc: "2.0", id, method, params });
    } catch {
      clearTimeout(timer);
      pendingServerRequests.delete(id);
      resolve(null);
    }
  });
}

async function getMcpWorkspaceRootsWithMeta() {
  if (!clientSupportsRoots) return { roots: [], incomplete: false };
  const now = Date.now();
  if (mcpRootsFetchedAt > 0 && now - mcpRootsFetchedAt < 10_000) {
    return { roots: cachedMcpRoots, incomplete: cachedMcpRootsIncomplete };
  }
  const reqEpoch = mcpRootsEpoch;
  const res = await sendServerRequest("roots/list", {}, 1500);
  if (!res) {
    // Transient timeout/error: preserve prior cached roots for link resolution, but flag incomplete=true (fail-closed)
    return { roots: cachedMcpRoots, incomplete: true };
  }
  const list = Array.isArray(res.roots) ? res.roots : [];
  const out = [];
  const seen = new Set();
  let incomplete = !Array.isArray(res.roots);
  for (const item of list) {
    const raw = typeof item?.uri === "string" ? item.uri.trim() : "";
    if (!raw || !raw.toLowerCase().startsWith("file://")) {
      incomplete = true;
      continue;
    }
    let norm = "";
    try {
      const u = new URL(raw);
      if (u.protocol !== "file:") {
        incomplete = true;
        continue;
      }
      // Reject remote UNC hosts like file://server/share/...
      if (u.hostname && u.hostname.toLowerCase() !== "localhost") {
        incomplete = true;
        continue;
      }
      norm = path.resolve(fileURLToPath(u));
    } catch {
      incomplete = true;
      continue;
    }
    if (!norm) {
      incomplete = true;
      continue;
    }
    try {
      const real = safeRealpath(norm);
      if (!real || isBroadOrUnsafeAnchorDir(real)) {
        incomplete = true;
        continue;
      }
      const lst = fs.lstatSync(real);
      if (lst.isSymbolicLink() || !lst.isDirectory()) {
        incomplete = true;
        continue;
      }
      const k = process.platform === "win32" ? real.toLowerCase() : real;
      if (!seen.has(k)) {
        seen.add(k);
        out.push(real);
      }
    } catch {
      incomplete = true;
    }
  }
  if (reqEpoch === mcpRootsEpoch) {
    cachedMcpRoots = out;
    cachedMcpRootsIncomplete = incomplete;
    mcpRootsFetchedAt = Date.now();
    return { roots: out, incomplete };
  }
  return { roots: out, incomplete: true };
}

async function getMcpWorkspaceRoots() {
  return (await getMcpWorkspaceRootsWithMeta()).roots;
}

function pruneExpiredLocalLinkTokens(now = Date.now()) {
  for (const [k, v] of pendingLocalLinkSnapshots.entries()) {
    if (now - v.createdAt > LOCAL_LINK_TOKEN_TTL_MS) pendingLocalLinkSnapshots.delete(k);
  }
  for (const [k, v] of resolvedNavTokens.entries()) {
    if (now - v.createdAt > LOCAL_LINK_NAV_TTL_MS) resolvedNavTokens.delete(k);
  }
}

function readBoundedVerifiedSourceFile(candPath, expectedSizes) {
  let lst;
  try {
    lst = fs.lstatSync(candPath, { bigint: true });
  } catch {
    return null;
  }
  if (lst.isSymbolicLink() || !lst.isFile()) return null;
  const sz = Number(lst.size);
  if (!expectedSizes.includes(sz) || sz > MAX_MCP_INPUT_BYTES) return null;
  const real = safeRealpath(candPath);
  if (!real || isInsideRemoteCacheDir(real) || isSensitivePath(real) || isBlockedExecutable(real)) return null;
  let realLst;
  try {
    realLst = fs.lstatSync(real, { bigint: true });
  } catch {
    return null;
  }
  if (realLst.isSymbolicLink() || !realLst.isFile() || realLst.dev !== lst.dev || realLst.ino !== lst.ino) return null;
  let fd;
  try {
    fd = fs.openSync(real, getSafeReadOnlyOpenFlags());
  } catch {
    return null;
  }
  try {
    const fst = fs.fstatSync(fd, { bigint: true });
    if (!fst.isFile() || fst.dev !== lst.dev || fst.ino !== lst.ino || Number(fst.size) !== sz) return null;
    let postLst;
    try {
      postLst = fs.lstatSync(real, { bigint: true });
    } catch {
      return null;
    }
    if (postLst.isSymbolicLink() || !postLst.isFile() || postLst.dev !== fst.dev || postLst.ino !== fst.ino) return null;
    const buf = Buffer.alloc(sz);
    let offset = 0;
    while (offset < sz) {
      const n = fs.readSync(fd, buf, offset, sz - offset, offset);
      if (n <= 0) break;
      offset += n;
    }
    if (offset !== sz) return null;
    return { real, buf };
  } catch {
    return null;
  } finally {
    try {
      fs.closeSync(fd);
    } catch {
      // ignore
    }
  }
}

async function resolveLocalHtmlLink({ resourceUri, sourceName, href, sourceNavToken }) {
  const uri = String(resourceUri || "").trim();
  if (!HOST_RESOURCE_URI_RE.test(uri) && !LOCAL_LINK_URI_RE.test(uri)) {
    return { ok: true, found: false, reason: "invalid_uri" };
  }
  const parsed = parseSafeRelativeLocalHref(href);
  if (!parsed.ok) {
    return { ok: true, found: false, reason: parsed.reason, ext: parsed.ext || "" };
  }

  pruneExpiredLocalLinkTokens();
  const st = readState();
  const mcpRoots = await getMcpWorkspaceRoots();
  const addSafeDir = (rawDir, map) => {
    if (!rawDir || typeof rawDir !== "string" || /^ssh:\/\//i.test(rawDir)) return null;
    const norm = normalizeFilePath(rawDir);
    if (!norm) return null;
    try {
      const real = safeRealpath(norm);
      if (!real || isBroadOrUnsafeAnchorDir(real)) return null;
      const lst = fs.lstatSync(real);
      if (lst.isSymbolicLink() || !lst.isDirectory()) return null;
      const k = process.platform === "win32" ? real.toLowerCase() : real;
      if (!map.has(k)) map.set(k, real);
      return real;
    } catch {
      return null;
    }
  };

  const primaryRootMap = new Map();
  for (const r of mcpRoots) addSafeDir(r, primaryRootMap);
  for (const r of sessionLinkRoots.values()) addSafeDir(r, primaryRootMap);
  for (const r of Array.isArray(st.workspaceRoots) ? st.workspaceRoots : []) addSafeDir(r, primaryRootMap);
  try {
    addSafeDir(process.cwd(), primaryRootMap);
  } catch {
    // ignore cwd errors
  }

  const recentDirMap = new Map();
  const addRecentDir = (rawPath) => {
    if (!rawPath || typeof rawPath !== "string" || /^ssh:\/\//i.test(rawPath)) return;
    const norm = normalizeFilePath(rawPath);
    if (!norm) return;
    addSafeDir(path.dirname(norm), recentDirMap);
  };
  if (st.activeFile && !st.activeFileRemote) addRecentDir(st.activeFile);
  for (const rf of Array.isArray(st.recentFiles) ? st.recentFiles : []) {
    if (rf && rf.path && !rf.isRemote && !rf.remote) addRecentDir(rf.path);
  }

  const baseAuthorizedRoots = Array.from(new Map([...primaryRootMap, ...recentDirMap]).values());

  // Safe 1-level parent of recent file dirs: consulted ONLY after primary+recent search fails,
  // NEVER promoted to sessionLinkRoots, and NEVER expands targetAllowedRoots beyond baseAuthorizedRoots!
  const recentAncestorMap = new Map();
  for (const dir of recentDirMap.values()) {
    const parent = path.dirname(dir);
    if (parent && parent !== dir) {
      addSafeDir(parent, recentAncestorMap);
    }
  }

  const sourceMatches = new Map(); // lowerReal -> { realPath, fromAncestorOnly }
  const navTok = typeof sourceNavToken === "string" ? sourceNavToken.trim() : "";
  if (navTok) {
    const navEntry = lruGet(resolvedNavTokens, navTok);
    if (navEntry && navEntry.resourceUri === uri && navEntry.realPath) {
      try {
        const navExt = path.extname(navEntry.realPath).toLowerCase();
        const lst = fs.lstatSync(navEntry.realPath, { bigint: true });
        const real = safeRealpath(navEntry.realPath);
        if (
          HTML_SOURCE_EXTS.has(navExt) &&
          !lst.isSymbolicLink() &&
          lst.isFile() &&
          real === navEntry.realPath &&
          !isInsideRemoteCacheDir(real) &&
          !isSensitivePath(real) &&
          !isBlockedExecutable(real) &&
          baseAuthorizedRoots.some((r) => isPathInsideDir(real, r))
        ) {
          const k = process.platform === "win32" ? real.toLowerCase() : real;
          sourceMatches.set(k, { realPath: real, fromAncestorOnly: false });
        }
      } catch {
        // fall through to SHA-256 search
      }
    }
  }

  if (sourceMatches.size === 0) {
    const tab = sessionTabs.find((t) => t.resourceUri === uri);
    if (!tab?.blobPath || !fs.existsSync(tab.blobPath)) {
      return { ok: true, found: false, reason: "source_blob_not_ready" };
    }
    // Prefer server-recorded tab.name over client-supplied sourceName, and require HTML source extension
    const sourceBaseName = path.basename(String(tab.name || sourceName || "").trim());
    if (!sourceBaseName || sourceBaseName === "." || sourceBaseName === "..") {
      return { ok: true, found: false, reason: "invalid_source_name" };
    }
    if (!HTML_SOURCE_EXTS.has(path.extname(sourceBaseName).toLowerCase())) {
      return { ok: true, found: false, reason: "invalid_source_ext" };
    }
    let blobBuf;
    try {
      const bSt = fs.statSync(tab.blobPath);
      if (!bSt.isFile() || bSt.size > MAX_MCP_INPUT_BYTES) {
        return { ok: true, found: false, reason: "source_too_large" };
      }
      blobBuf = fs.readFileSync(tab.blobPath);
    } catch {
      return { ok: true, found: false, reason: "source_blob_not_ready" };
    }
    const blobSize = blobBuf.length;
    const blobSha = crypto.createHash("sha256").update(blobBuf).digest("hex");
    const isTextBlob = Boolean(tab.isText);
    const expectedSizes = isTextBlob ? [blobSize, blobSize + 3] : [blobSize];
    const targetCmp = process.platform === "win32" ? sourceBaseName.toLowerCase() : sourceBaseName;

    const inspectSourceCandidate = (candPath, fromAncestorOnly = false) => {
      if (sourceMatches.size >= 4) return;
      const base = path.basename(candPath);
      if ((process.platform === "win32" ? base.toLowerCase() : base) !== targetCmp) return;
      if (isInsideRemoteCacheDir(candPath) || isSensitivePath(candPath) || isBlockedExecutable(candPath)) return;
      const readRes = readBoundedVerifiedSourceFile(candPath, expectedSizes);
      if (!readRes) return;
      const { real, buf: candBuf } = readRes;
      let matched = false;
      if (candBuf.length === blobSize) {
        matched = crypto.createHash("sha256").update(candBuf).digest("hex") === blobSha;
      } else if (
        isTextBlob &&
        candBuf.length === blobSize + 3 &&
        candBuf[0] === 0xef &&
        candBuf[1] === 0xbb &&
        candBuf[2] === 0xbf
      ) {
        matched = crypto.createHash("sha256").update(candBuf.subarray(3)).digest("hex") === blobSha;
      }
      if (matched) {
        const k = process.platform === "win32" ? real.toLowerCase() : real;
        if (!sourceMatches.has(k)) {
          sourceMatches.set(k, { realPath: real, fromAncestorOnly });
        }
      }
    };

    // Pass 1: Direct check strictly in primaryRootMap + recentDirMap
    const primaryDirectDirs = new Map([...primaryRootMap, ...recentDirMap]);
    for (const dir of primaryDirectDirs.values()) {
      inspectSourceCandidate(path.join(dir, sourceBaseName), false);
    }

    // Pass 2: Bounded non-blocking BFS strictly within primaryRootMap (NEVER recentAncestorMap!)
    if (sourceMatches.size === 0 && primaryRootMap.size > 0) {
      const MAX_DEPTH = 5;
      const MAX_VISITED = 4000;
      let visited = 0;
      const seenDirs = new Set();
      const queue = Array.from(primaryRootMap.values()).map((dir) => ({ dir, depth: 0 }));
      let qHead = 0;
      while (qHead < queue.length && sourceMatches.size < 4 && visited < MAX_VISITED) {
        const { dir, depth } = queue[qHead++];
        let dirReal;
        try {
          const dLst = await fs.promises.lstat(dir);
          if (dLst.isSymbolicLink() || !dLst.isDirectory()) continue;
          dirReal = safeRealpath(dir);
          if (!dirReal || isBroadOrUnsafeAnchorDir(dirReal)) continue;
        } catch {
          continue;
        }
        const dk = process.platform === "win32" ? dirReal.toLowerCase() : dirReal;
        if (seenDirs.has(dk)) continue;
        seenDirs.add(dk);

        let dh;
        try {
          dh = await fs.promises.opendir(dirReal);
        } catch {
          continue;
        }
        try {
          while (visited < MAX_VISITED && sourceMatches.size < 4) {
            const ent = await dh.read();
            if (!ent) break;
            visited++;
            const full = path.join(dirReal, ent.name);
            let isSym = ent.isSymbolicLink();
            let isDir = ent.isDirectory();
            let isFile = ent.isFile();
            if (!isSym && !isDir && !isFile) {
              try {
                const uLst = await fs.promises.lstat(full);
                isSym = uLst.isSymbolicLink();
                isDir = !isSym && uLst.isDirectory();
                isFile = !isSym && uLst.isFile();
              } catch {
                continue;
              }
            }
            if (isSym) continue;
            if (isDir) {
              if (ent.name.startsWith(".") || LARGE_SCAN_SKIP_DIRS.has(ent.name.toLowerCase())) continue;
              if (depth < MAX_DEPTH && !isInsideRemoteCacheDir(full) && !isSensitivePath(full)) {
                queue.push({ dir: full, depth: depth + 1 });
              }
            } else if (isFile) {
              inspectSourceCandidate(full, false);
            }
          }
        } catch {
          // ignore dir read errors
        } finally {
          try {
            await dh.close();
          } catch {
            // ignore
          }
        }
      }
    }

    // Pass 3: Fallback direct check in 1-level recentAncestorMap ONLY when Pass 1 & Pass 2 found nothing.
    // Targets matched via Pass 3 remain strictly restricted to baseAuthorizedRoots and NEVER promote to sessionLinkRoots!
    if (sourceMatches.size === 0 && recentAncestorMap.size > 0) {
      for (const dir of recentAncestorMap.values()) {
        inspectSourceCandidate(path.join(dir, sourceBaseName), true);
      }
    }
  }

  if (sourceMatches.size === 0) {
    return { ok: true, found: false, reason: "source_not_found" };
  }
  // Fail closed on ambiguous source BEFORE touching any target path
  if (sourceMatches.size > 1) {
    return { ok: true, found: false, reason: "ambiguous" };
  }

  const chosenSource = sourceMatches.values().next().value;
  const srcDir = path.dirname(chosenSource.realPath);
  const targetAllowedRoots = chosenSource.fromAncestorOnly
    ? baseAuthorizedRoots
    : Array.from(new Set([...baseAuthorizedRoots, srcDir]));
  const targetPath = path.resolve(srcDir, parsed.relPath);

  // Lexical confinement BEFORE touching filesystem prevents out-of-root existence/type oracles
  if (targetAllowedRoots.length === 0 || !targetAllowedRoots.some((r) => isLexicallyInsideDir(targetPath, r))) {
    return { ok: true, found: false, reason: "outside_authorized_root" };
  }

  let lst;
  try {
    lst = await fs.promises.lstat(targetPath, { bigint: true });
  } catch {
    return { ok: true, found: false, reason: "target_not_found" };
  }
  if (lst.isSymbolicLink() || !lst.isFile()) {
    return { ok: true, found: false, reason: "blocked_target" };
  }
  const targetReal = safeRealpath(targetPath);
  let realLst;
  try {
    realLst = await fs.promises.lstat(targetReal, { bigint: true });
  } catch {
    return { ok: true, found: false, reason: "target_not_found" };
  }
  if (realLst.isSymbolicLink() || !realLst.isFile() || realLst.dev !== lst.dev || realLst.ino !== lst.ino) {
    return { ok: true, found: false, reason: "blocked_target" };
  }
  if (isInsideRemoteCacheDir(targetReal) || isSensitivePath(targetReal) || isBlockedExecutable(targetReal)) {
    return { ok: true, found: false, reason: "blocked_target" };
  }
  if (!targetAllowedRoots.some((r) => isPathInsideDir(targetReal, r))) {
    return { ok: true, found: false, reason: "outside_authorized_root" };
  }
  let checked;
  try {
    checked = assertReadablePreviewFile(targetReal, { allowedRoots: targetAllowedRoots, allowOutsideRoots: false });
  } catch {
    return { ok: true, found: false, reason: "blocked_target" };
  }
  const finalExt = path.extname(checked.realPath).toLowerCase();
  if (checked.realPath !== targetReal || !LOCAL_LINK_ALLOWED_EXTS.has(finalExt)) {
    return { ok: true, found: false, reason: "blocked_target" };
  }
  const maxLargeBig = BigInt(MAX_LARGE_FILE_BYTES);
  if (realLst.size > maxLargeBig) {
    return { ok: true, found: false, reason: "blocked_target" };
  }

  // Only promote verified non-ancestor source directories into sessionLinkRoots (enables chained ../ back-navigation)
  if (!chosenSource.fromAncestorOnly) {
    const srcDirKey = process.platform === "win32" ? srcDir.toLowerCase() : srcDir;
    lruSet(sessionLinkRoots, srcDirKey, srcDir);
  }

  const now = Date.now();
  pruneExpiredLocalLinkTokens(now);
  while (pendingLocalLinkSnapshots.size >= MAX_PENDING_CONFIRMS) {
    const oldest = pendingLocalLinkSnapshots.keys().next().value;
    if (!oldest) break;
    pendingLocalLinkSnapshots.delete(oldest);
  }
  const fallbackToken = `llk_${crypto.randomBytes(16).toString("hex")}`;
  const targetBaseName = path.basename(targetReal);
  pendingLocalLinkSnapshots.set(fallbackToken, {
    resourceUri: uri,
    realPath: targetReal,
    allowedRoots: targetAllowedRoots,
    expectedSize: realLst.size,
    expectedMtimeNs: realLst.mtimeNs,
    expectedCtimeNs: realLst.ctimeNs,
    expectedIno: realLst.ino,
    expectedDev: realLst.dev,
    ext: finalExt,
    baseName: targetBaseName,
    createdAt: now,
  });

  return {
    ok: true,
    found: true,
    targetFileUri: pathToFileURL(targetReal).href,
    targetName: targetBaseName,
    ext: finalExt,
    hash: parsed.hash,
    totalBytes: Number(realLst.size),
    fallbackToken,
  };
}

function loadLocalLinkSnapshot(fallbackToken, resourceUri) {
  const token = String(fallbackToken || "").trim();
  const uri = String(resourceUri || "").trim();
  const now = Date.now();
  pruneExpiredLocalLinkTokens(now);
  const spec = pendingLocalLinkSnapshots.get(token);
  if (!spec) {
    throw new Error("本地链接跳转令牌无效或已过期，请重新点击链接。");
  }
  pendingLocalLinkSnapshots.delete(token);
  if (!uri || uri !== spec.resourceUri) {
    throw new Error("本地链接跳转令牌与当前文档不匹配，请重试。");
  }
  const snap = snapshotVerifiedLocalSpec(spec);
  const targetResourceUri = `local-link://${crypto.randomBytes(8).toString("hex")}/${encodeURIComponent(spec.baseName)}`;
  const navToken = `nav_${crypto.randomBytes(16).toString("hex")}`;
  lruSet(resolvedNavTokens, navToken, {
    resourceUri: targetResourceUri,
    realPath: spec.realPath,
    createdAt: now,
  });
  return {
    ...snap,
    name: spec.baseName,
    targetResourceUri,
    navToken,
  };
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
    // Do NOT mint any unverified script-execution trust flag from MCP tool arguments. viewer.mjs enforces direct
    // host resource read verification (`isCurrentLoadHostVerified`) and persists `defaultTrustHtmlInteractive`
    // (default true, fail-closed until hydrated) inside an isolated opaque sandbox="allow-scripts" + strict CSP.
    const file = args.file ? { name: args.file.name, resourceUri: args.file.resourceUri } : null;
    // Never block opening the viewer on PowerShell COM probe (~430ms saved on cold start!)
    warmOfficeCapabilities();
    const caps = getCachedOfficeCapabilities();
    const settings = getPreviewSettings();
    let evicted = [];
    if (file?.resourceUri) {
      evicted = upsertSessionTab({ resourceUri: file.resourceUri, name: file.name }).evicted;
    }
    const savedViewState = file?.resourceUri ? getViewState(file.resourceUri) : null;
    return okStructured(
      file?.name ? `Opened ${file.name} in Rich File Preview.` : "Opened Rich File Preview.",
      {
        ok: true,
        file,
        capabilities: caps,
        settings,
        ...(savedViewState ? { viewState: savedViewState } : {}),
        serverEpoch: SERVER_EPOCH,
        tabRev,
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
        ...(args.defaultTrustHtmlInteractive !== undefined
          ? { defaultTrustHtmlInteractive: Boolean(args.defaultTrustHtmlInteractive) }
          : {}),
      },
      { throwOnError: true }
    );
    const evicted = trimSessionTabs(st.settings.maxOpenTabs);
    return okStructured(
      `Rich File Preview settings updated: maxOpenTabs=${st.settings.maxOpenTabs}, layoutMode=${st.settings.layoutMode}, autoUpdate=${st.settings.autoUpdate}, defaultTrustHtmlInteractive=${st.settings.defaultTrustHtmlInteractive}.`,
      {
        ok: true,
        settings: st.settings,
        serverEpoch: SERVER_EPOCH,
        tabRev,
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
    const scheduleMcpReload = () => {
      setTimeout(() => {
        void triggerHostMcpRefresh();
      }, 450);
    };
    const res = await performPluginUpdate({
      isAuto: false,
      pluginRoot,
      scheduleRestart: scheduleMcpReload,
    });
    return okStructured(res.message || "Update completed.", res);
  }

  if (name === "preview_file") {
    let remoteSpec = null;
    try {
      remoteSpec = parseRemotePathSpec(args.path || "", {
        sshHost: args.sshHost,
        sshUser: args.sshUser,
        sshPort: args.sshPort,
      });
    } catch (err) {
      return errResult(err instanceof Error ? err.message : String(err));
    }

    if (remoteSpec) {
      let fetched;
      try {
        // SSH target authorization (configured ~/.ssh/config alias + bound user/port) is always enforced in ssh-remote.mjs
        fetched = await fetchRemoteFile(remoteSpec, {
          forceRefresh: Boolean(args.refresh),
        });
        assertRemoteCachedFile(fetched.localPath);
      } catch (err) {
        return errResult(err instanceof Error ? err.message : String(err));
      }
      let state;
      try {
        state = setActiveFile(fetched.remote.displayUri, {
          mode: args.mode || "auto",
          remote: fetched.remote,
          throwOnError: true,
        });
      } catch (err) {
        return errResult(`Failed to update Rich File Preview state: ${err instanceof Error ? err.message : err}`);
      }
      const category = classifyFile(fetched.localPath);
      return {
        content: [
          {
            type: "text",
            text:
              `Fetched remote SSH file and loaded into Rich File Preview side pane (seq=${state.seq}, type=${category}, cached=${fetched.remote.cached ? "yes" : "no"}): ${fetched.remote.displayUri}\n` +
              `Surface this clickable pill to open/focus the side pane if not already visible:\n` +
              `[File Preview](sidecar://rich-preview/file_preview/)`,
          },
        ],
      };
    }

    const absPath = normalizeFilePath(args.path || "");
    if (!absPath) {
      return errResult(`File not found: ${args.path || "(empty)"}`);
    }
    if (isInsideRemoteCacheDir(absPath)) {
      return errResult("安全策略禁止直接通过本地路径打开 SSH 缓存文件，请传入原始远程 SSH 路径。");
    }
    let realPath;
    try {
      const checked = assertReadablePreviewFile(absPath, { allowOutsideRoots: true });
      if (isInsideRemoteCacheDir(checked.realPath)) {
        return errResult("安全策略禁止通过符号链接访问 SSH 缓存文件。");
      }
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
    let remoteSpec = null;
    try {
      remoteSpec = parseRemotePathSpec(args.root || "", {
        sshHost: args.sshHost,
        sshUser: args.sshUser,
        sshPort: args.sshPort,
        allowEmptyPath: true,
      });
    } catch (err) {
      return errResult(err instanceof Error ? err.message : String(err));
    }

    if (remoteSpec) {
      try {
        const listed = await listRemoteFiles(remoteSpec, {
          query: args.query || "",
          maxFiles: 100,
        });
        const summary =
          listed.files.length === 0
            ? `No previewable files found on ${listed.host}:${listed.resolvedRoot}.`
            : listed.files
                .map((f) => `- [${f.category.toUpperCase()}] ${f.relPath} (${f.displayUri})`)
                .join("\n");
        return { content: [{ type: "text", text: summary }] };
      } catch (err) {
        return errResult(err instanceof Error ? err.message : String(err));
      }
    }

    const root = normalizeFilePath(args.root || "");
    if (!root || !fs.existsSync(root)) {
      return errResult(`Directory not found: ${args.root || "(empty)"}`);
    }
    const realRoot = safeRealpath(root);
    if (isInsideRemoteCacheDir(root) || isInsideRemoteCacheDir(realRoot)) {
      return errResult("安全策略禁止扫描 SSH 远端缓存目录，请直接使用远程 SSH 路径。");
    }
    if (isSensitivePath(root) || isSensitivePath(realRoot)) {
      return errResult("安全策略拒绝扫描敏感凭证目录。");
    }
    mergeWorkspaceRoots([realRoot]);
    const files = scanWorkspaces([realRoot], {
      query: args.query || "",
      maxDepth: 5,
      maxFiles: 100,
    }).filter((f) => !isInsideRemoteCacheDir(f.path));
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
    const rawEntry = lruGet(pdfFilesByKey, args.cacheKey);
    const pdfPath = typeof rawEntry === "string" ? rawEntry : rawEntry?.filePath;
    const expectedSize =
      rawEntry && typeof rawEntry === "object" && Number.isInteger(rawEntry.expectedSize)
        ? rawEntry.expectedSize
        : null;
    const maxCap =
      rawEntry && typeof rawEntry === "object" && Number.isFinite(rawEntry.maxBytes)
        ? rawEntry.maxBytes
        : MAX_STREAM_READ_BYTES;
    if (!pdfPath) {
      return errResult("缓存文件不存在或已过期，请重新加载。");
    }
    const offset = Number(args.offset ?? 0);
    const reqLenRaw = Number(args.length ?? 524288);
    if (!Number.isInteger(offset) || offset < 0 || !Number.isFinite(reqLenRaw) || reqLenRaw <= 0) {
      return errResult("无效的分块读取参数。");
    }
    let lst;
    try {
      lst = fs.lstatSync(pdfPath, { bigint: true });
    } catch {
      return errResult("缓存文件不存在或已过期，请重新加载。");
    }
    const maxCapBig = BigInt(maxCap);
    if (lst.isSymbolicLink() || !lst.isFile() || lst.size > maxCapBig) {
      return errResult("缓存文件类型无效或体积超过分块读取上限。");
    }
    if (expectedSize !== null && lst.size !== BigInt(expectedSize)) {
      return errResult("缓存快照体积发生变化，请重新加载。");
    }
    const openFlags = getSafeReadOnlyOpenFlags();
    let fd;
    try {
      fd = fs.openSync(pdfPath, openFlags);
    } catch {
      return errResult("无法打开目标缓存文件，请重新加载。");
    }
    try {
      const fst = fs.fstatSync(fd, { bigint: true });
      if (!fst.isFile() || fst.size > maxCapBig) {
        return errResult("缓存文件体积超过分块读取上限。");
      }
      if (expectedSize !== null && fst.size !== BigInt(expectedSize)) {
        return errResult("缓存快照体积在读取期间发生变化，请重新加载。");
      }
      if (fst.ino !== lst.ino || fst.dev !== lst.dev) {
        return errResult("缓存文件身份在读取期间发生变化，请重新加载。");
      }
      let postLst;
      try {
        postLst = fs.lstatSync(pdfPath, { bigint: true });
      } catch {
        return errResult("缓存文件路径在读取期间失效，请重新加载。");
      }
      if (postLst.isSymbolicLink() || !postLst.isFile() || postLst.ino !== fst.ino || postLst.dev !== fst.dev) {
        return errResult("缓存文件身份在读取期间发生变化，请重新加载。");
      }
      const totalSize = Number(fst.size);
      const reqLen = Math.max(1, Math.min(600000, Math.floor(reqLenRaw)));
      const actualLen = Math.max(0, Math.min(reqLen, totalSize - offset));
      const buf = Buffer.alloc(actualLen);
      const bytesRead = actualLen > 0 ? fs.readSync(fd, buf, 0, actualLen, offset) : 0;
      return okStructured(`Chunk ${offset}+${bytesRead}`, {
        ok: true,
        offset,
        length: bytesRead,
        totalBytes: totalSize,
        base64: buf.subarray(0, bytesRead).toString("base64"),
      });
    } finally {
      fs.closeSync(fd);
    }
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

  if (name === "app_probe_large_file") {
    const probed = await probeAuthorizedLargeLocalFile({
      resourceUri: args.resourceUri,
      name: args.name,
      expectedBytes: args.expectedBytes,
    });
    return okStructured(
      probed.found
        ? `Found unique authorized candidate ${probed.displayHint} (${probed.totalBytes} bytes).`
        : Array.isArray(probed.candidates) && probed.candidates.length > 0
          ? `Found ${probed.candidates.length} authorized candidate(s) (${probed.reason || "needs_confirmation"}); awaiting user selection.`
          : probed.ambiguous
            ? `Multiple matching local files found (${probed.matchCount}); refusing to auto-match.`
            : `No confirmed unique authorized local file (${probed.reason || "not_found"}).`,
      probed
    );
  }

  if (name === "app_confirm_large_file") {
    try {
      const confirmed = confirmAndSnapshotLargeLocalFile(args.confirmToken, args.resourceUri);
      return okStructured(
        `Confirmed and snapshotted local large file (${confirmed.totalBytes} bytes).`,
        confirmed
      );
    } catch (err) {
      return errResult(err instanceof Error ? err.message : String(err));
    }
  }

  if (name === "app_open_in_sidecar") {
    const filename = path.basename(String(args.filename || "preview.html"));
    if (isBlockedExecutable(filename) || isSensitivePath(filename)) {
      return errResult("安全策略拒绝向侧边栏推送可执行程序或敏感凭证文件。");
    }
    let saved = null;
    try {
      if (typeof args.base64 === "string" && args.base64.length > 0) {
        const buf = decodeBoundedBase64(args.base64, MAX_MCP_INPUT_BYTES);
        saved = saveUploadedFile(filename, buf);
      } else if (typeof args.blobKey === "string" && args.blobKey) {
        const found = lruGet(blobFilesByKey, args.blobKey);
        if (!found?.filePath) {
          return errResult("指定的内容缓存已过期，请重新尝试打开侧边栏。");
        }
        saved = copyVerifiedFileToUploads(found.filePath, filename, {
          expectedSize: Number.isInteger(found.expectedSize) ? found.expectedSize : null,
          maxBytes: MAX_LARGE_FILE_BYTES,
        });
      } else if (args.resourceUri) {
        const tab = sessionTabs.find((t) => t.resourceUri === String(args.resourceUri));
        if (tab?.blobPath) {
          saved = copyVerifiedFileToUploads(tab.blobPath, filename, {
            expectedSize: null,
            maxBytes: MAX_LARGE_FILE_BYTES,
          });
        }
      }
    } catch (err) {
      return errResult(err instanceof Error ? err.message : String(err));
    }
    if (!saved) {
      return errResult("缺少可推送到侧边栏的文件内容。");
    }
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
        serverEpoch: SERVER_EPOCH,
        tabRev,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "register") {
      const resourceUri = String(args.resourceUri || "");
      const tabName = path.basename(String(args.name || "Untitled"));
      if (!resourceUri) return errResult("Missing resourceUri.");
      // Metadata-only registration: NEVER mutates existing blobPath or fenceToken; content commits go strictly via fenced attach_blob/attach_chunk!
      const { evicted } = upsertSessionTab({ resourceUri, name: tabName });
      const regTab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      return okStructured(`Registered tab ${tabName}.`, {
        ok: true,
        serverEpoch: SERVER_EPOCH,
        tabRev,
        contentGen: regTab?.fenceToken || null,
        settings,
        tabs: serializeSessionTabs(),
        evicted,
      });
    }

    if (action === "attach_blob") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (!tab) return okStructured("Tab already closed.", { ok: true, stale: true, serverEpoch: SERVER_EPOCH, tabRev, blobKey: null, tabs: serializeSessionTabs() });
      // Mandatory unique fenceToken check: rejects missing, outdated, closed-reopened, or prior-server writes!
      if (typeof args.expectedContentGen !== "string" || !args.expectedContentGen || args.expectedContentGen !== tab.fenceToken) {
        return okStructured(`Ignored stale or unfenced attach_blob for ${tab.name}.`, {
          ok: true,
          stale: true,
          contentGen: tab.fenceToken,
          serverEpoch: SERVER_EPOCH,
          tabRev,
          blobKey: null,
          settings,
          tabs: serializeSessionTabs(),
        });
      }
      let blobKey = null;
      if (args.blobKey) {
        const found = lruGet(blobFilesByKey, args.blobKey);
        if (found && fs.existsSync(found.filePath)) {
          tab.blobPath = found.filePath;
          tab.isText = Boolean(args.isText);
          tab.fenceToken = nextFenceToken();
          blobKey = args.blobKey;
          persistTabs();
        }
      } else if (typeof args.text === "string") {
        const buf = Buffer.from(args.text, "utf8");
        if (buf.length <= MAX_MCP_INPUT_BYTES) {
          // Supports empty string ("") saves cleanly via 0-byte content-addressed blob!
          const entry = writeBufferToHashBlob(tab.name, buf);
          tab.blobPath = entry.filePath;
          tab.isText = true;
          tab.fenceToken = nextFenceToken();
          blobKey = entry.cacheKey;
          persistTabs();
        }
      } else if (typeof args.base64 === "string" && args.base64.length > 0) {
        const entry = ensureHashFile(tab.name, args.base64);
        tab.blobPath = entry.filePath;
        tab.isText = Boolean(args.isText);
        tab.fenceToken = nextFenceToken();
        blobKey = entry.cacheKey;
        persistTabs();
      }
      return okStructured(`Attached blob to ${tab.name}.`, {
        ok: true,
        stale: false,
        contentGen: tab.fenceToken,
        serverEpoch: SERVER_EPOCH,
        tabRev,
        blobKey,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "attach_chunk") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (!tab) return okStructured("Tab closed.", { ok: true, stale: true, complete: false, serverEpoch: SERVER_EPOCH, tabRev, blobKey: null, tabs: serializeSessionTabs() });
      const idx = Number(args.chunkIndex);
      const total = Number(args.totalChunks);
      if (!Number.isInteger(idx) || !Number.isInteger(total) || idx < 0 || total < 1 || total > MAX_CHUNK_UPLOAD_COUNT || idx >= total) {
        return errResult("无效的分块上传参数。");
      }
      const chunkBuf = decodeBoundedBase64(args.base64, 700 * 1024);
      const now = Date.now();
      for (const [k, v] of pendingTabUploads.entries()) {
        if (now - v.createdAt > 10 * 60 * 1000) pendingTabUploads.delete(k);
      }
      const uploadId = String(args.uploadId || `legacy:${resourceUri}`).slice(0, 120);
      let up = pendingTabUploads.get(uploadId);
      if (!up) {
        // ONLY chunkIndex === 0 carrying the exact active fenceToken may create a new upload session!
        // Late continuation chunks (idx > 0) after invalidation/eviction are rejected WITHOUT mutating tab.fenceToken!
        if (
          idx !== 0 ||
          typeof args.expectedContentGen !== "string" ||
          !args.expectedContentGen ||
          args.expectedContentGen !== tab.fenceToken
        ) {
          return okStructured(`Ignored stale or unfenced attach_chunk for ${tab.name}.`, {
            ok: true,
            stale: true,
            complete: false,
            contentGen: tab.fenceToken,
            serverEpoch: SERVER_EPOCH,
            tabRev,
            blobKey: null,
            tabs: serializeSessionTabs(),
          });
        }
        while (pendingTabUploads.size >= MAX_PENDING_UPLOADS) {
          const oldestKey = pendingTabUploads.keys().next().value;
          if (!oldestKey) break;
          pendingTabUploads.delete(oldestKey);
        }
        // Advance globally unique fenceToken at chunk-0 acceptance so older streams are fenced out immediately
        tab.fenceToken = nextFenceToken();
        up = {
          resourceUri,
          fenceToken: tab.fenceToken,
          chunks: new Array(total),
          totalChunks: total,
          received: 0,
          totalBytes: 0,
          isText: Boolean(args.isText),
          createdAt: now,
        };
        pendingTabUploads.set(uploadId, up);
      } else if (up.resourceUri !== resourceUri || up.totalChunks !== total || up.isText !== Boolean(args.isText)) {
        return errResult("分块会话参数冲突。");
      } else if (tab.fenceToken !== up.fenceToken) {
        pendingTabUploads.delete(uploadId);
        return okStructured(`Superseded attach_chunk for ${tab.name}.`, {
          ok: true,
          stale: true,
          complete: false,
          contentGen: tab.fenceToken,
          serverEpoch: SERVER_EPOCH,
          tabRev,
          blobKey: null,
          tabs: serializeSessionTabs(),
        });
      }

      const prev = up.chunks[idx];
      if (prev) {
        if (Buffer.compare(prev, chunkBuf) !== 0) {
          return errResult(`分块 #${idx} 内容与已接收数据冲突。`);
        }
        return okStructured(`Chunk ${idx + 1}/${total} (duplicate)`, {
          ok: true,
          stale: false,
          contentGen: tab.fenceToken,
          serverEpoch: SERVER_EPOCH,
          tabRev,
          complete: false,
          blobKey: null,
          tabs: serializeSessionTabs(),
        });
      }

      if (up.totalBytes + chunkBuf.length > MAX_LARGE_FILE_BYTES) {
        pendingTabUploads.delete(uploadId);
        return errResult("分块累计体积超过上限。");
      }
      // Enforce aggregate RAM ceiling across concurrent pending uploads
      let aggBytes = chunkBuf.length;
      for (const v of pendingTabUploads.values()) aggBytes += v.totalBytes;
      if (aggBytes > MAX_TOTAL_PENDING_UPLOAD_BYTES) {
        for (const [k, v] of pendingTabUploads.entries()) {
          if (k === uploadId) continue;
          aggBytes -= v.totalBytes;
          pendingTabUploads.delete(k);
          if (aggBytes <= MAX_TOTAL_PENDING_UPLOAD_BYTES) break;
        }
        if (aggBytes > MAX_TOTAL_PENDING_UPLOAD_BYTES) {
          pendingTabUploads.delete(uploadId);
          return errResult("分块缓存内存队列已满，请稍后重试。");
        }
      }
      up.received++;
      up.chunks[idx] = chunkBuf;
      up.totalBytes += chunkBuf.length;

      let blobKey = null;
      let stale = false;
      if (up.received === total) {
        pendingTabUploads.delete(uploadId);
        if (tab.fenceToken !== up.fenceToken) {
          stale = true;
        } else {
          // Stream chunks directly to temp file + incremental SHA-256 (avoids 2x peak RAM from Buffer.concat!)
          const entry = writeChunksToHashBlob(tab.name, up.chunks, up.totalBytes);
          up.chunks.length = 0;
          tab.blobPath = entry.filePath;
          tab.isText = up.isText;
          tab.fenceToken = nextFenceToken();
          blobKey = entry.cacheKey;
          persistTabs();
        }
      }
      return okStructured(`Chunk ${idx + 1}/${total}`, {
        ok: true,
        serverEpoch: SERVER_EPOCH,
        tabRev,
        contentGen: tab.fenceToken,
        complete: up.received === total && !stale,
        stale,
        blobKey,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "invalidate_blob") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (tab) {
        tab.blobPath = null;
        tab.fenceToken = nextFenceToken();
        clearPendingUploadsForUri(resourceUri);
        persistTabs();
      }
      return okStructured("Invalidated cached tab blob.", {
        ok: true,
        contentGen: tab?.fenceToken || null,
        serverEpoch: SERVER_EPOCH,
        tabRev,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "get") {
      const resourceUri = String(args.resourceUri || "");
      const tab = sessionTabs.find((t) => t.resourceUri === resourceUri);
      if (!tab) return errResult("该标签页已被关闭或超出缓存上限。");
      tab.lastUsedAt = Date.now();
      persistTabs();
      // Capture atomic metadata + tabRev snapshot BEFORE any async disk I/O so concurrent updates never mix snapshots
      const snap = {
        tabRev,
        resourceUri: tab.resourceUri,
        name: tab.name,
        isText: Boolean(tab.isText),
        blobPath: tab.blobPath,
      };
      if (!snap.blobPath || !fs.existsSync(snap.blobPath)) {
        return errResult("该标签页缓存内容已过期，请重新点击文件打开。");
      }
      const tabExt = path.extname(snap.blobPath).toLowerCase() || ".bin";
      const tabHash = path.basename(snap.blobPath, tabExt);
      const blobKey = `${tabHash}:${tabExt}`;
      lruSet(blobFilesByKey, blobKey, {
        filePath: snap.blobPath,
        filename: path.basename(snap.name || `file${tabExt}`),
        ext: tabExt,
      });
      const st = fs.statSync(snap.blobPath);
      if (st.size > MAX_INLINE_SLIDE_RAW_BYTES) {
        // Key by immutable content hash + size + mtime so concurrent updates never hijack an active download!
        const chunkKey = `tab:${tabHash}:${st.size}:${Math.floor(st.mtimeMs)}`;
        lruSet(pdfFilesByKey, chunkKey, snap.blobPath);
        return okStructured(`Tab ${snap.name} (chunked)`, {
          ok: true,
          serverEpoch: SERVER_EPOCH,
          tabRev: snap.tabRev,
          resourceUri: snap.resourceUri,
          name: snap.name,
          isText: snap.isText,
          blobKey,
          chunked: true,
          cacheKey: chunkKey,
          totalBytes: st.size,
          chunkSize: 524288,
        });
      }
      const buf = await fs.promises.readFile(snap.blobPath);
      return okStructured(`Tab ${snap.name}`, {
        ok: true,
        serverEpoch: SERVER_EPOCH,
        tabRev: snap.tabRev,
        resourceUri: snap.resourceUri,
        name: snap.name,
        isText: snap.isText,
        blobKey,
        ...(snap.isText ? { text: buf.toString("utf8") } : { base64: buf.toString("base64") }),
      });
    }

    if (action === "close") {
      const resourceUri = String(args.resourceUri || "");
      const idx = sessionTabs.findIndex((t) => t.resourceUri === resourceUri);
      if (idx >= 0) sessionTabs.splice(idx, 1);
      clearPendingUploadsForUri(resourceUri);
      persistTabs();
      return okStructured(`Closed tab.`, {
        ok: true,
        serverEpoch: SERVER_EPOCH,
        tabRev,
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
        serverEpoch: SERVER_EPOCH,
        tabRev,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "clear_unpinned") {
      for (let i = sessionTabs.length - 1; i >= 0; i--) {
        if (!sessionTabs[i].pinned) {
          clearPendingUploadsForUri(sessionTabs[i].resourceUri);
          sessionTabs.splice(i, 1);
        }
      }
      persistTabs();
      return okStructured(`Cleared unpinned tabs.`, {
        ok: true,
        serverEpoch: SERVER_EPOCH,
        tabRev,
        settings,
        tabs: serializeSessionTabs(),
      });
    }

    if (action === "set_settings") {
      const st = updateSettings(
        {
          ...(args.maxOpenTabs !== undefined ? { maxOpenTabs: args.maxOpenTabs } : {}),
          ...(args.layoutMode !== undefined ? { layoutMode: args.layoutMode } : {}),
          ...(args.defaultTrustHtmlInteractive !== undefined
            ? { defaultTrustHtmlInteractive: Boolean(args.defaultTrustHtmlInteractive) }
            : {}),
        },
        { throwOnError: true }
      );
      const evicted = trimSessionTabs(st.settings.maxOpenTabs);
      return okStructured(`Updated settings.`, {
        ok: true,
        serverEpoch: SERVER_EPOCH,
        tabRev,
        settings: st.settings,
        tabs: serializeSessionTabs(),
        evicted,
      });
    }

    if (action === "save_view_state") {
      const resourceUri = String(args.resourceUri || "").trim();
      const contentKey = typeof args.contentKey === "string" ? args.contentKey.trim() : "";
      const saved = saveViewState(resourceUri, args.viewState || {}, { fallbackKey: contentKey });
      return okStructured("Saved view state.", {
        ok: Boolean(saved),
        viewState: saved || null,
      });
    }

    if (action === "get_view_state") {
      const resourceUri = String(args.resourceUri || "").trim();
      const contentKey = typeof args.contentKey === "string" ? args.contentKey.trim() : "";
      const viewState = getViewState(resourceUri, contentKey);
      return okStructured("Fetched view state.", {
        ok: true,
        viewState: viewState || null,
      });
    }

    return errResult(`Unknown app_session_tabs action: ${action}`);
  }

  if (name === "app_write_clipboard") {
    const now = performance.now();
    if (lastAppClipboardAt > 0 && now - lastAppClipboardAt < 150) {
      return errResult("剪贴板写入过于频繁，请稍后重试。");
    }
    if (typeof args.text !== "string") {
      return errResult("缺少要复制的文本。");
    }
    if (args.text.length > 1024 * 1024 || Buffer.byteLength(args.text, "utf8") > 1024 * 1024) {
      return errResult("复制文本超过 1 MiB 限制。");
    }
    lastAppClipboardAt = now;
    const res = await writeOsClipboardText(args.text);
    if (!res.ok) {
      return errResult(res.error || "写入系统剪贴板失败。");
    }
    return okStructured("Copied to clipboard.", { ok: true });
  }

  if (name === "app_open_external_url") {
    const now = performance.now();
    if (lastAppOpenUrlAt > 0 && now - lastAppOpenUrlAt < 300) {
      return errResult("外链打开过于频繁，请稍后重试。");
    }
    const safeUrl = parseSafeExternalHttpUrl(args.url);
    if (!safeUrl) {
      return errResult("仅允许打开合法的 http:// 或 https:// 外部链接（禁止凭据及危险协议）。");
    }
    lastAppOpenUrlAt = now;
    const res = await openOsExternalUrl(safeUrl);
    if (!res.ok) {
      return errResult(res.error || "打开外部链接失败。");
    }
    return okStructured(`Opened external URL: ${safeUrl}`, { ok: true, url: safeUrl });
  }

  if (name === "app_resolve_local_link") {
    const now = performance.now();
    if (lastAppLocalLinkAt > 0 && now - lastAppLocalLinkAt < 250) {
      return errResult("本地链接跳转过于频繁，请稍后重试。");
    }
    lastAppLocalLinkAt = now;
    const resolved = await resolveLocalHtmlLink({
      resourceUri: args.resourceUri,
      sourceName: args.sourceName,
      href: args.href,
      sourceNavToken: args.sourceNavToken,
    });
    return okStructured(
      resolved.found
        ? `Resolved local link to ${resolved.targetName}.`
        : `Local link not resolved (${resolved.reason || "not_found"}).`,
      resolved
    );
  }

  if (name === "app_load_local_link_snapshot") {
    try {
      const loaded = loadLocalLinkSnapshot(args.fallbackToken, args.resourceUri);
      return okStructured(`Loaded local link snapshot ${loaded.name} (${loaded.totalBytes} bytes).`, loaded);
    } catch (err) {
      return errResult(err instanceof Error ? err.message : String(err));
    }
  }

  return errResult(`Unknown tool: ${name}`);
}

async function handleRequest(req) {
  if (!req || typeof req !== "object") return;
  const { id, method, params } = req;

  if (method === "notifications/initialized" || method === "notifications/cancelled") {
    return;
  }

  if (method === "notifications/roots/list_changed") {
    mcpRootsEpoch++;
    mcpRootsFetchedAt = 0;
    cachedMcpRoots = [];
    cachedMcpRootsIncomplete = false;
    return;
  }

  if (method === "initialize") {
    clientSupportsRoots = Boolean(params?.capabilities?.roots);
    mcpRootsEpoch++;
    mcpRootsFetchedAt = 0;
    cachedMcpRoots = [];
    cachedMcpRootsIncomplete = false;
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
          description: "Single-file MCP App viewer for HTML, PDF, Image/SVG, PPTX/PPT, DOCX/DOC, and Excel/CSV files.",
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
  if (msg && msg.id !== undefined && msg.method === undefined) {
    const pending = pendingServerRequests.get(String(msg.id));
    if (pending) {
      pendingServerRequests.delete(String(msg.id));
      pending.resolve(msg.error ? null : msg.result);
    }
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

import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps/app-with-deps";
import DOMPurify from "dompurify";
import {
  decodeBytesSmart,
  detectDelimiter,
  parseDelimitedFast,
  queryDelimitedPage,
} from "../../sidecars/file_preview/lib/csv-fast.mjs";
import * as pdfjsLib from "../../sidecars/file_preview/node_modules/pdfjs-dist/build/pdf.min.mjs";
import * as pdfjsWorker from "../../sidecars/file_preview/node_modules/pdfjs-dist/build/pdf.worker.min.mjs";
import {
  MAX_MCP_APP_BYTES,
  formatByteCount,
  formatOverLimitMessage,
  formatResourceReadFailure,
  normalizeResourceError,
  shouldProbeHostLargeFile,
} from "./resource-error.mjs";

// Attach bundled worker directly on globalThis so PDF.js v4 runs completely offline
// without spawning an external Web Worker (which MCP App strict CSP blocks).
globalThis.pdfjsWorker = pdfjsWorker;

const VERSION = typeof __RP_VERSION__ !== "undefined" ? __RP_VERSION__ : "1.6.16";

const app = new App(
  { name: "Rich File Preview", version: VERSION },
  {},
  { autoResize: false }
);

const els = {
  root: document.getElementById("rp-root"),
  viewerStyle: document.getElementById("rp-viewer-style"),
  badge: document.getElementById("rp-badge"),
  filename: document.getElementById("rp-filename"),
  controls: document.getElementById("rp-controls"),
  notice: document.getElementById("rp-notice"),
  loading: document.getElementById("rp-loading"),
  loadingText: document.getElementById("rp-loading-text"),
  mount: document.getElementById("rp-mount"),
};

const state = {
  loadGen: 0,
  htmlRenderId: 0,
  htmlContentVer: 0,
  lastServerEpoch: null,
  retiredEpochs: new Set(),
  lastTabRev: 0,
  hasReceivedToolInput: false,
  activeToolInputUri: null,
  pendingInputAwaitingResult: false,
  pendingInputLoadGen: 0,
  pendingToolInputCountByUri: new Map(),
  activeRetryHandler: null,
  activeAllowLocalPicker: false,
  hostVerifiedRead: null, // { uri, gen, contentVer } bound strictly to the current host-served readServerResource result!
  userInteractiveOptIn: null, // { uri, gen, contentVer } set ONLY on explicit trusted user click for this exact document!
  userExitedInteractiveForCurrentDoc: false,
  file: null, // { name, resourceUri }
  settings: { maxOpenTabs: 3, layoutMode: "tabs", autoUpdate: true, defaultTrustHtmlInteractive: true },
  settingsHydrated: false,
  sessionTabs: [], // [{ resourceUri, name, ext, pinned, hasCachedBlob }]
  ext: "",
  category: "",
  rawBase64: "",
  rawBytes: null,
  rawText: "",
  canWrite: false,
  cleanup: null,
  loadedUri: null,
  objectUrls: [],
  // Interactive HTML uses isolated opaque sandbox="allow-scripts" (NEVER allow-same-origin!) + strict subresource CSP.
  // Automatically enabled for host-verified local HTML when settings.defaultTrustHtmlInteractive !== false (default true);
  // always fails closed to scriptless Safe Static if unverified, disabled in settings, or downgraded by the user.
  htmlInteractive: false,
  htmlBridgeToken: "",
  htmlReplyToken: "",
  htmlBridgeMsgHandler: null,
  htmlHudToastTimer: null,
  lastBridgeOpenUrlAt: 0,
  lastBridgeClipboardAt: 0,
  lastBridgeNotifyAt: 0,
  lastBridgeZoomAt: 0,
  htmlStaticMode: "auto", // auto | w1440 | mobile | source
  htmlStaticZoom: "fit", // "fit" | numeric scale (0.1..2.0)
  htmlMode: "auto", // auto | native | w1440 | w1600 | w1920 | mobile | source
  htmlInteractiveZoom: "fit", // "fit" | numeric scale (0.1..2.0)
  htmlAutoTargetW: null,
  htmlHudCollapsed: true,
  htmlHudUserCollapsed: false,
  htmlMounted: false,
  htmlStageHost: null,
  htmlStageSizer: null,
  htmlSandboxFrame: null,
  htmlHudHost: null,
  htmlHudShadow: null,
  htmlSourceOpen: false,
  htmlResizeHandler: null,
  sessionBlobKey: null,
  sessionBlobPromise: null,
  serverBackedBlobKey: null,
  serverBackedBytes: 0,
  // PPT state
  pptMode: "auto",
  pptBlobKey: null,
  pptSlideIdx: 0,
  pptZoom: "fit",
  pptShowThumbs: false,
  pptShowNotes: false,
  pptSlideCache: new Map(),
  // Word state
  docxZoom: "fit",
  // PDF state
  pdfZoom: "fit",
  // Image / SVG state
  imgZoom: "fit",
  imgChecker: true,
  svgShowSource: false,
  // Excel / CSV state
  xlCacheKey: null,
  xlSheet: null,
  xlPage: 0,
  xlPageSize: 50,
  xlWrapCells: false,
  xlHasHeader: true,
  xlSortCol: -1,
  xlSortDir: "none",
  xlDelimiter: "auto",
  xlSearch: "",
  xlZoom: 1,
  xlCustomWidths: new Map(),
  csvRawText: null,
  csvParsed: null,
  csvDetectedDelim: ",",
  // Reading-position & view-state persistence across side-pane switch/reload
  savedViewState: null,
  liveViewState: {},
  contentKey: "",
  pendingToolViewStateByUri: new Map(),
  activeViewCapture: null,
  activeViewRestore: null,
  viewStateSaveTimer: null,
  viewStateDirty: false,
  lastViewStateFlushAt: 0,
  lastViewStateFlushSig: "",
  htmlStageScrollHandler: null,
  htmlStageWheelHandler: null,
  htmlStagePanDispose: null,
  localNavToken: "",
  localNavHistory: [],
};

const PassthroughSchema = {
  "~standard": {
    version: 1,
    vendor: "rich-preview",
    validate(value) {
      return { value };
    },
  },
  parse(v) {
    return v;
  },
  safeParse(v) {
    return { success: true, data: v };
  },
};

// Keep genuine native event listeners & window dimensions
const nativeDocAddEvt = document.addEventListener.bind(document);
const nativeDocRemEvt = document.removeEventListener.bind(document);
const nativeWinAddEvt = window.addEventListener.bind(window);
const nativeWinRemEvt = window.removeEventListener.bind(window);

let virtualViewport = null; // null | { width, height, scale }

function getRealWindowWidth() {
  return window.innerWidth;
}

function getRealWindowHeight() {
  return window.innerHeight;
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function base64ToUint8Array(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function uint8ArrayToBase64(bytes) {
  let bin = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    bin += String.fromCharCode.apply(null, bytes.subarray(i, i + step));
  }
  return btoa(bin);
}

function decodeUtf8(bytes) {
  const txt = new TextDecoder("utf-8", { fatal: false }).decode(bytes);
  return txt.replace(/^\uFEFF/, "");
}

function getRawBytes() {
  if (state.rawBytes) return state.rawBytes;
  if (state.rawBase64) {
    state.rawBytes = base64ToUint8Array(state.rawBase64);
    return state.rawBytes;
  }
  if (state.rawText) {
    state.rawBytes = new TextEncoder().encode(state.rawText);
    return state.rawBytes;
  }
  return new Uint8Array(0);
}

function getRawBase64() {
  if (state.rawBase64) return state.rawBase64;
  const bytes = getRawBytes();
  state.rawBase64 = uint8ArrayToBase64(bytes);
  return state.rawBase64;
}

function extOf(name) {
  const i = (name || "").lastIndexOf(".");
  return i >= 0 ? name.slice(i).toLowerCase() : "";
}

const IMAGE_EXT_MIME = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".svg": "image/svg+xml",
  ".bmp": "image/bmp",
  ".ico": "image/x-icon",
  ".avif": "image/avif",
};

function categoryOf(ext) {
  if ([".html", ".htm", ".xhtml"].includes(ext)) return "html";
  if ([".pptx", ".ppt"].includes(ext)) return "ppt";
  if ([".docx", ".doc", ".rtf"].includes(ext)) return "word";
  if ([".xlsx", ".xls", ".xlsm", ".ods", ".csv", ".tsv"].includes(ext)) return "excel";
  if (ext === ".pdf") return "pdf";
  if (Object.prototype.hasOwnProperty.call(IMAGE_EXT_MIME, ext)) return "image";
  return "other";
}

function badgeLabel(cat) {
  return { html: "HTML", ppt: "PPT", word: "WORD", excel: "XLSX", pdf: "PDF", image: "IMG" }[cat] || "FILE";
}

function showLoading(msg) {
  if (!els.loading) return;
  els.loadingText.textContent = msg || "正在渲染文件...";
  els.loading.classList.remove("rp-hidden");
}

function hideLoading() {
  els.loading?.classList.add("rp-hidden");
}

function showNotice(msg) {
  if (!els.notice) return;
  if (!msg) {
    els.notice.classList.add("rp-hidden");
    els.notice.innerHTML = "";
    return;
  }
  els.notice.classList.remove("rp-hidden");
  els.notice.innerHTML = `<span>${escapeHtml(msg)}</span><button class="rp-btn" id="rp-dismiss-notice">关闭</button>`;
  document.getElementById("rp-dismiss-notice")?.addEventListener("click", () => showNotice(""));
}

function clearMount() {
  state.activeViewCapture = null;
  state.activeViewRestore = null;
  if (typeof state.cleanup === "function") {
    try {
      state.cleanup();
    } catch {
      // ignore
    }
    state.cleanup = null;
  }
  while (state.objectUrls.length > 0) {
    const u = state.objectUrls.pop();
    try {
      URL.revokeObjectURL(u);
    } catch {
      // ignore
    }
  }
  if (els.mount) els.mount.innerHTML = "";
}

function isServerRenderedFormat(category, ext) {
  if (category === "excel") return !isDelimitedExt(ext);
  if (category === "ppt") return true;
  if (category === "word") return ext !== ".docx";
  return false;
}

function showError(msg, opts = {}) {
  hideLoading();
  clearMount();
  if (els.controls) els.controls.innerHTML = "";
  if (!els.mount) return;
  const errorGen = state.loadGen;
  const allowPicker =
    opts?.allowLocalPicker !== undefined ? Boolean(opts.allowLocalPicker) : Boolean(state.activeAllowLocalPicker);
  const showRetry = opts?.showRetry !== false;
  const onRetry = typeof opts?.onRetry === "function" ? opts.onRetry : state.activeRetryHandler;
  const candidate =
    opts?.confirmCandidate && opts.confirmCandidate.confirmToken
      ? Object.freeze({
          confirmToken: String(opts.confirmCandidate.confirmToken),
          hostResourceUri: String(opts.confirmCandidate.hostResourceUri || ""),
          displayHint: String(opts.confirmCandidate.displayHint || ""),
          totalBytes: Number(opts.confirmCandidate.totalBytes || 0),
          mtimeIso: String(opts.confirmCandidate.mtimeIso || ""),
          name: String(opts.confirmCandidate.name || ""),
          ext: String(opts.confirmCandidate.ext || ""),
        })
      : null;
  const candidateList = Array.isArray(opts?.confirmCandidates)
    ? opts.confirmCandidates
        .filter((c) => c && c.confirmToken)
        .slice(0, 5)
        .map((c) =>
          Object.freeze({
            confirmToken: String(c.confirmToken),
            hostResourceUri: String(c.hostResourceUri || ""),
            displayHint: String(c.displayHint || ""),
            totalBytes: Number(c.totalBytes || 0),
            mtimeIso: String(c.mtimeIso || ""),
            name: String(c.name || ""),
            ext: String(c.ext || ""),
          })
        )
    : [];
  const hasCandidateUi = Boolean(candidate || candidateList.length > 0);
  const titleText = candidate
    ? "大文件需确认后渲染"
    : candidateList.length > 1
      ? "找到多个匹配大文件，请点选渲染"
      : candidateList.length === 1
        ? "找到工作区匹配大文件，请核对后渲染"
        : "预览加载失败";
  const candidateListHtml =
    !candidate && candidateList.length > 0
      ? `<div class="rp-candidate-list">${candidateList
          .map((c, idx) => {
            const mbStr = c.totalBytes > 0 ? `${(c.totalBytes / (1024 * 1024)).toFixed(2)} MiB` : "";
            const metaParts = [
              mbStr ? `${mbStr}（${formatByteCount(c.totalBytes)} 字节）` : "",
              c.mtimeIso ? `修改于 ${c.mtimeIso}` : "",
            ].filter(Boolean);
            const cls = candidateList.length === 1 ? "rp-candidate-btn primary" : "rp-candidate-btn";
            return `<button class="${cls}" data-cand-idx="${idx}" type="button"><span class="rp-candidate-path">直接渲染：${escapeHtml(c.displayHint || c.name)}</span>${metaParts.length ? `<span class="rp-candidate-meta">${escapeHtml(metaParts.join(" · "))}</span>` : ""}</button>`;
          })
          .join("")}</div>`
      : "";
  els.mount.innerHTML = `
    <div class="rp-center-card">
      <div class="rp-card-box" id="rp-error-card">
        <div class="rp-error-title${hasCandidateUi ? " rp-info-title" : ""}">${titleText}</div>
        <pre class="rp-error-pre">${escapeHtml(msg)}</pre>
        ${candidateListHtml}
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
          ${candidate ? `<button class="rp-btn active" id="rp-confirm-large-btn">确认并直接渲染该工作区文件</button>` : ""}
          ${allowPicker ? `<button class="rp-btn${hasCandidateUi ? "" : " active"}" id="rp-pick-local-btn">选择本地文件直接渲染</button>` : ""}
          ${showRetry ? `<button class="rp-btn${hasCandidateUi || allowPicker ? "" : " active"}" id="rp-retry-btn">重试</button>` : ""}
        </div>
        ${
          allowPicker
            ? `<input type="file" id="rp-local-file-input" style="display:none" accept=".xlsx,.xlsm,.xls,.csv,.tsv,.pptx,.ppt,.docx,.doc,.rtf,.html,.htm,.pdf,.png,.jpg,.jpeg,.gif,.webp,.svg,.bmp,.ico,.avif" />
               <div style="margin-top:8px;font-size:12px;opacity:0.75;">也可直接将本地文件拖拽到此卡片区域预览（支持最大 50 MiB）</div>`
            : ""
        }
      </div>
    </div>
  `;
  document.getElementById("rp-retry-btn")?.addEventListener("click", () => {
    if (state.loadGen !== errorGen) return;
    if (onRetry) {
      onRetry();
    } else if (state.file) {
      state.loadedUri = null;
      loadFile(state.file);
    }
  });
  if (candidate) {
    document.getElementById("rp-confirm-large-btn")?.addEventListener("click", (e) => {
      if (!e.isTrusted || state.loadGen !== errorGen) return;
      void loadConfirmedLargeFile(candidate, { autoLoaded: false });
    });
  }
  if (!candidate && candidateList.length > 0) {
    els.mount.querySelectorAll(".rp-candidate-btn[data-cand-idx]").forEach((btn) => {
      btn.addEventListener("click", (e) => {
        if (!e.isTrusted || state.loadGen !== errorGen) return;
        const idx = Number(btn.getAttribute("data-cand-idx"));
        const picked = candidateList[idx];
        if (picked) void loadConfirmedLargeFile(picked, { autoLoaded: false });
      });
    });
  }
  if (allowPicker) {
    const pickerBtn = document.getElementById("rp-pick-local-btn");
    const pickerInput = document.getElementById("rp-local-file-input");
    const card = document.getElementById("rp-error-card");
    pickerBtn?.addEventListener("click", () => {
      if (state.loadGen !== errorGen) return;
      pickerInput?.click();
    });
    pickerInput?.addEventListener("change", () => {
      if (state.loadGen !== errorGen) return;
      const f = pickerInput.files?.[0];
      if (f) void loadPickedLocalFile(f);
    });
    card?.addEventListener("dragover", (e) => {
      if (state.loadGen !== errorGen) return;
      e.preventDefault();
      card.style.outline = "2px dashed var(--color-ring-info, #2563eb)";
    });
    card?.addEventListener("dragleave", () => {
      if (state.loadGen !== errorGen) return;
      card.style.outline = "";
    });
    card?.addEventListener("drop", (e) => {
      e.preventDefault();
      card.style.outline = "";
      if (state.loadGen !== errorGen) return;
      const f = e.dataTransfer?.files?.[0];
      if (f) void loadPickedLocalFile(f);
    });
  }
}

async function callTool(name, args) {
  const res = await app.callServerTool({ name, arguments: args });
  const sc = res?.structuredContent;
  if (res?.isError) {
    const errText = sc?.error || res?.content?.[0]?.text || `Tool ${name} failed`;
    throw new Error(errText);
  }
  return sc || {};
}

function applyTheme(ctx) {
  if (!ctx) return;
  if (!state.htmlMounted) {
    if (ctx.theme) applyDocumentTheme(ctx.theme);
    if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
  }
  const resCap = ctx["com.google.antigravity/resources"];
  if (resCap && typeof resCap.write === "boolean") {
    state.canWrite = resCap.write;
    if (state.htmlMounted) updateHtmlHud();
  }
}

// =========================================================================
// 1. NATIVE FULL-DOCUMENT HTML VIEWER (Zero CSS pollution + exact vw/vh/@media virtualization)
// =========================================================================

function isFullViewportAppHtml(html) {
  const sample = String(html || "").slice(0, 120000);
  if (
    /class\s*=\s*["'](?:[^"']*\s)?(?:slide|slides|deck|reveal|presentation|swiper-slide|slide-stage|slide-container)(?:\s[^"']*)?["']/i.test(sample) ||
    /id\s*=\s*["']deck-stage["']/i.test(sample) ||
    /<(?:script|link)\b[^>]*(?:reveal\.js|swiper)/i.test(sample) ||
    /\bdata-guizang\b|\bguizang-ppt\b|class\s*=\s*["'](?:[^"']*\s)?speaker-notes(?:\s[^"']*)?["']/i.test(sample)
  ) {
    return true;
  }
  // Inspect only top-level html/body/:root CSS blocks inside <style> tags (ignores descendant rules like `.modal-open body`)
  let hasViewportHeight = false;
  let hasOverflowHidden = false;
  const styleRe = /<style\b[^>]*>([\s\S]*?)<\/style>/gi;
  let sm;
  while ((sm = styleRe.exec(sample)) !== null) {
    const css = sm[1]
      .replace(/\/\*[\s\S]*?\*\//g, "")
      .replace(/@media\s+print\b[^{]*\{(?:[^{}]*\{[^{}]*\})*[^{}]*\}/gi, "");
    const ruleRe = /([^{}@]+)\{([^{}]*)\}/g;
    let rm;
    while ((rm = ruleRe.exec(css)) !== null) {
      const sels = rm[1].split(",").map((s) => s.trim()).filter(Boolean);
      if (!sels.length || !sels.every((s) => /^(?:html|body|:root)$/i.test(s))) continue;
      const body = rm[2];
      if (/(?:^|;)\s*height\s*:\s*100(?:%|vh|dvh|svh|lvh)\b/i.test(body)) hasViewportHeight = true;
      if (/(?:^|;)\s*(?:overflow|overflow-y)\s*:\s*(?:hidden|clip)\b/i.test(body)) hasOverflowHidden = true;
    }
  }
  return hasViewportHeight && hasOverflowHidden;
}

function collectStaticCssTraitSets(cssText) {
  const cleaned = String(cssText || "").replace(/\/\*[\s\S]*?\*\//g, "");
  const clipping = new Set();
  const heightBounded = new Set();
  const multiCol = new Set();
  const ruleRe = /([^{}@]+)\{([^{}]*)\}/g;
  let m;
  while ((m = ruleRe.exec(cleaned)) !== null) {
    const selList = m[1];
    const body = m[2];
    const isClip = /(?:^|;)\s*overflow(?:-[xy])?\s*:\s*(?:hidden|clip|auto|scroll)\b/i.test(body);
    const isHBound = /(?:^|;)\s*(?:max-height|height)\s*:|(?:^|;)\s*overflow-y\s*:\s*(?:auto|scroll)\b/i.test(body);
    const isMultiCol =
      /(?:^|;)\s*display\s*:\s*(?:flex|inline-flex|grid|inline-grid)\b/i.test(body) &&
      !/(?:^|;)\s*flex-direction\s*:\s*column(?:-reverse)?\b/i.test(body);
    if (!isClip && !isHBound && !isMultiCol) continue;
    for (const rawSel of selList.split(",")) {
      const sel = rawSel.trim();
      if (!sel) continue;
      const parts = sel.split(/[\s>+~]+/).filter(Boolean);
      const subj = parts[parts.length - 1] || "";
      const tokens = [];
      for (const cm of subj.matchAll(/\.([A-Za-z_-][A-Za-z0-9_-]*)/g)) tokens.push(`.${cm[1].toLowerCase()}`);
      for (const im of subj.matchAll(/#([A-Za-z_-][A-Za-z0-9_-]*)/g)) tokens.push(`#${im[1].toLowerCase()}`);
      if (tokens.length === 0) {
        const tagM = subj.match(/^([A-Za-z][A-Za-z0-9-]*)/);
        if (tagM && !/^(?:html|body|:root)$/i.test(tagM[1])) tokens.push(tagM[1].toLowerCase());
      }
      for (const t of tokens) {
        if (isClip) clipping.add(t);
        if (isHBound) heightBounded.add(t);
        if (isMultiCol) multiCol.add(t);
      }
    }
  }
  return { clipping, heightBounded, multiCol };
}

function elMatchesTraitSet(el, traitSet) {
  if (!el || !traitSet || traitSet.size === 0) return false;
  const tag = (el.tagName || "").toLowerCase();
  if (tag && traitSet.has(tag)) return true;
  const id = (el.getAttribute?.("id") || "").trim().toLowerCase();
  if (id && traitSet.has(`#${id}`)) return true;
  const cls = (el.getAttribute?.("class") || "").trim();
  if (cls) {
    for (const c of cls.split(/\s+/)) {
      if (c && traitSet.has(`.${c.toLowerCase()}`)) return true;
    }
  }
  return false;
}

function markSafeStaticTableWrappers(bodyEl, cssText) {
  const traits = collectStaticCssTraitSets(cssText);
  bodyEl.querySelectorAll("div").forEach((div) => {
    const kids = Array.from(div.children);
    const hasDirectTable = kids.some((ch) => ch.tagName === "TABLE");
    if (!hasDirectTable) return;
    // Allow sole <table> OR small table wrappers (e.g. <table> + empty-state/caption) while excluding full page/section containers
    const isPageContainer =
      kids.length > 3 || kids.some((ch) => /^(?:SECTION|ARTICLE|MAIN|HEADER|FOOTER|NAV|H1|H2)$/.test(ch.tagName));
    if (isPageContainer) return;
    const ownStyle = (div.getAttribute("style") || "").toLowerCase();
    const isHeightBounded =
      /(?:^|;)\s*(?:max-height|height)\s*:/i.test(ownStyle) ||
      /(?:^|;)\s*overflow-y\s*:\s*(?:auto|scroll)\b/i.test(ownStyle) ||
      elMatchesTraitSet(div, traits.heightBounded);
    if (isHeightBounded) return;

    let hasUnsafeAncestor = false;
    let anc = div.parentElement;
    while (anc && anc !== bodyEl && anc.tagName !== "BODY" && anc.tagName !== "HTML") {
      const ast = (anc.getAttribute("style") || "").toLowerCase();
      if (
        /(?:^|;)\s*overflow(?:-[xy])?\s*:\s*(?:hidden|clip|auto|scroll)\b/i.test(ast) ||
        (/(?:^|;)\s*display\s*:\s*(?:flex|inline-flex|grid|inline-grid)\b/i.test(ast) &&
          !/(?:^|;)\s*flex-direction\s*:\s*column(?:-reverse)?\b/i.test(ast)) ||
        elMatchesTraitSet(anc, traits.clipping) ||
        elMatchesTraitSet(anc, traits.multiCol)
      ) {
        hasUnsafeAncestor = true;
        break;
      }
      anc = anc.parentElement;
    }
    if (hasUnsafeAncestor) {
      // Preserve local horizontal scrollbar inside clipping/multi-column cards and bound height so scrollbar stays on-screen
      div.setAttribute("data-rp-table-scroll", "1");
    } else {
      div.setAttribute("data-rp-table-flow", "1");
    }
  });
}

// Policy for MCP App HTML interactive mode:
// Interactive execution runs inside an opaque sandbox="allow-scripts" (NEVER allow-same-origin; strict CSP blocks
// network subresources/Fetch/forms/frames/objects). It ALWAYS requires host-verified local read (`isCurrentLoadHostVerified`),
// and auto-enables when persisted `settings.defaultTrustHtmlInteractive !== false` (default true) unless the user
// explicitly switched this tab back to Safe Static.
function isCurrentLoadHostVerified(file = state.file, gen = state.loadGen, contentVer = state.htmlContentVer) {
  return Boolean(
    file?.resourceUri &&
      state.hostVerifiedRead &&
      state.hostVerifiedRead.uri === file.resourceUri &&
      state.hostVerifiedRead.gen === gen &&
      state.hostVerifiedRead.contentVer === contentVer
  );
}

function hasExplicitUserInteractiveOptIn(file = state.file, gen = state.loadGen, contentVer = state.htmlContentVer) {
  return Boolean(
    file?.resourceUri &&
      state.userInteractiveOptIn &&
      state.userInteractiveOptIn.uri === file.resourceUri &&
      state.userInteractiveOptIn.gen === gen &&
      state.userInteractiveOptIn.contentVer === contentVer &&
      isCurrentLoadHostVerified(file, gen, contentVer)
  );
}

function canEnterInteractiveHtml(file = state.file, gen = state.loadGen, contentVer = state.htmlContentVer) {
  if (!isCurrentLoadHostVerified(file, gen, contentVer)) return false;
  if (hasExplicitUserInteractiveOptIn(file, gen, contentVer)) return true;
  // Fail closed until persisted settings hydrate from server so defaultTrustHtmlInteractive=false is never bypassed on slow startup
  if (!state.settingsHydrated) return false;
  return state.settings?.defaultTrustHtmlInteractive !== false && !state.userExitedInteractiveForCurrentDoc;
}

function generateBridgeToken() {
  try {
    const bytes = new Uint8Array(16);
    crypto.getRandomValues(bytes);
    return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
  } catch {
    return `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 14)}`;
  }
}

function parseSafeExternalHttpUrl(rawUrl) {
  if (typeof rawUrl !== "string") return null;
  const trimmed = rawUrl.trim();
  if (!trimmed || trimmed.length > 4096 || /[\u0000-\u001f\u007f]/.test(trimmed)) return null;
  try {
    const u = new URL(trimmed);
    if (u.protocol !== "https:" && u.protocol !== "http:") return null;
    if (!u.hostname || u.username || u.password) return null;
    const href = u.href;
    if (!href || href.length > 4096 || /[\u0000-\u001f\u007f]/.test(href)) return null;
    return href;
  } catch {
    return null;
  }
}

function showHtmlFeedbackToast(message, { durationMs = 2600, fallbackText = "", fallbackUrl = "" } = {}) {
  const msg = String(message || "").trim();
  if (!msg) return;
  const shadow = state.htmlHudShadow;
  if (state.htmlMounted && shadow) {
    const toastEl = shadow.getElementById("hudToast");
    if (toastEl) {
      clearTimeout(state.htmlHudToastTimer);
      toastEl.innerHTML = "";
      const span = document.createElement("span");
      span.textContent = msg;
      toastEl.appendChild(span);
      if (fallbackUrl) {
        const btnCopyUrl = document.createElement("button");
        btnCopyUrl.className = "hud-btn active";
        btnCopyUrl.textContent = "复制链接";
        btnCopyUrl.addEventListener("click", async () => {
          const ok = await copyTextReliably(fallbackUrl);
          showHtmlFeedbackToast(ok ? "链接已复制到剪贴板 ✓" : "请手动复制链接", {
            fallbackText: ok ? "" : fallbackUrl,
          });
        });
        toastEl.appendChild(btnCopyUrl);
      }
      if (fallbackText) {
        const ta = document.createElement("textarea");
        ta.className = "hud-fallback-ta";
        ta.readOnly = true;
        ta.value = fallbackText;
        ta.rows = 3;
        toastEl.appendChild(ta);
        setTimeout(() => {
          try {
            ta.focus({ preventScroll: true });
            ta.select();
          } catch {
            // ignore
          }
        }, 0);
      }
      toastEl.classList.remove("hidden");
      const ttl = fallbackText || fallbackUrl ? Math.max(durationMs, 8000) : durationMs;
      state.htmlHudToastTimer = setTimeout(() => {
        toastEl.classList.add("hidden");
      }, ttl);
      return;
    }
  }
  showNotice(msg);
}

async function copyTextReliably(text, { allowServerFallback = true } = {}) {
  const val = String(text ?? "");
  if (!val) return false;
  // Tier 1: Async Clipboard API (supported once host grants permissions.clipboardWrite)
  try {
    if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
      await navigator.clipboard.writeText(val);
      return true;
    }
  } catch {
    // Fall through to Tier 2
  }
  // Tier 2: Hidden textarea + document.execCommand("copy") inside parent webview frame
  try {
    const prevFocus = document.activeElement;
    const ta = document.createElement("textarea");
    ta.value = val;
    ta.setAttribute("readonly", "true");
    ta.style.cssText = "position:fixed;left:-9999px;top:0;width:1px;height:1px;opacity:0;pointer-events:none;";
    document.body.appendChild(ta);
    ta.focus({ preventScroll: true });
    ta.select();
    try {
      ta.setSelectionRange(0, val.length);
    } catch {
      // ignore
    }
    const ok = Boolean(document.execCommand && document.execCommand("copy"));
    ta.remove();
    try {
      if (prevFocus && typeof prevFocus.focus === "function") prevFocus.focus({ preventScroll: true });
    } catch {
      // ignore
    }
    if (ok) return true;
  } catch {
    // Fall through to Tier 3
  }
  // Tier 3: App-only OS clipboard fallback via MCP server (UTF-8 lossless stdin pipe, <= 1 MiB)
  if (allowServerFallback && new TextEncoder().encode(val).length <= 1024 * 1024) {
    try {
      const res = await callTool("app_write_clipboard", { text: val });
      if (res && res.ok !== false && !res.isError) return true;
    } catch {
      // ignore
    }
  }
  return false;
}

async function openExternalLinkReliably(rawUrl) {
  const safeUrl = parseSafeExternalHttpUrl(rawUrl);
  if (!safeUrl) return false;
  // Tier 1: Official Antigravity MCP Apps host openLink API (ui/open-link)
  try {
    if (typeof app.openLink === "function") {
      const res = await app.openLink({ url: safeUrl });
      if (!res?.isError) return true;
    }
  } catch {
    // Fall through to Tier 2
  }
  // Tier 2: App-only OS default browser fallback via MCP server (deterministic ok/error, avoids noopener double-open)
  try {
    const res = await callTool("app_open_external_url", { url: safeUrl });
    if (res && res.ok !== false && !res.isError) return true;
  } catch {
    // Fall through to Tier 3
  }
  // Tier 3: Last-resort browser window.open (note HTML spec returns null under noopener even on success)
  try {
    window.open(safeUrl, "_blank", "noopener,noreferrer");
    return true;
  } catch {
    return false;
  }
}

function syncLocalNavBackBtn() {
  const parent = els.badge?.parentElement;
  if (!parent) return;
  let btn = document.getElementById("rpNavBack");
  if (state.localNavHistory.length > 0) {
    if (!btn) {
      btn = document.createElement("button");
      btn.id = "rpNavBack";
      btn.className = "rp-btn";
      btn.textContent = "← 返回";
      btn.title = "返回上一个文件";
      btn.addEventListener("click", () => {
        void navigateBackLocalLink();
      });
      parent.insertBefore(btn, els.badge);
    }
  } else if (btn) {
    btn.remove();
  }
}

async function openLocalLinkFallback(resolved, sourceSnapshot, sourceGen, sourceContentVer) {
  const snap = await callTool("app_load_local_link_snapshot", {
    fallbackToken: resolved.fallbackToken,
    resourceUri: sourceSnapshot.file.resourceUri,
  });
  if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer) return;
  if (!snap || snap.ok === false || snap.isError || !snap.blobKey || !snap.targetResourceUri) {
    throw new Error(snap?.error || "未能加载本地链接目标文件。");
  }
  const navGen = ++state.loadGen;
  state.localNavHistory.push(sourceSnapshot);
  if (state.localNavHistory.length > 6) {
    state.localNavHistory.splice(0, state.localNavHistory.length - 6);
  }
  const name = snap.name || resolved.targetName || "linked_file";
  const ext = snap.ext || extOf(name);
  const category = categoryOf(ext);
  resetLocalSessionState(name, snap.targetResourceUri, ext, category);
  state.localNavToken = snap.navToken || "";
  state.sessionBlobKey = snap.blobKey;
  state.serverBackedBlobKey = snap.blobKey;
  state.serverBackedBytes = Number(snap.totalBytes || resolved.totalBytes || 0);
  syncLocalNavBackBtn();

  try {
    if (!isServerRenderedFormat(category, ext)) {
      let full;
      if (state.serverBackedBytes === 0) {
        full = new Uint8Array(0);
      } else {
        if (!snap.streamKey) throw new Error("缺少目标文件分块读取句柄。");
        showLoading(`正在打开 ${name}...`);
        full = await fetchChunkedBinary(
          snap.streamKey,
          state.serverBackedBytes,
          snap.chunkSize || 524288,
          navGen
        );
        if (navGen !== state.loadGen) return;
        if (!full) throw new Error("目标文件读取未完成。");
      }
      state.rawBytes = full;
      if (category === "html" || category === "other" || ext === ".svg") {
        state.rawText = decodeUtf8(full);
      }
      if (category === "html") {
        // Verified local workspace target explicitly navigated to by the user from a host-verified local document
        state.hostVerifiedRead = { uri: snap.targetResourceUri, gen: navGen, contentVer: state.htmlContentVer };
      }
    }
    if (resolved.hash && category === "html") {
      cachePendingViewState(snap.targetResourceUri, { hash: resolved.hash, updatedAt: Date.now() });
    }
    await renderLoadedState(navGen);
  } catch (err) {
    if (navGen !== state.loadGen) return;
    showError(err?.message || String(err), { allowLocalPicker: true, showRetry: false });
  }
}

async function navigateBackLocalLink() {
  const prev = state.localNavHistory.pop();
  if (!prev || !prev.file?.resourceUri) {
    syncLocalNavBackBtn();
    return;
  }
  if (/^antigravity-file:\/\//i.test(prev.file.resourceUri)) {
    state.loadedUri = null;
    await loadFile(prev.file, { preserveHistory: true });
    return;
  }
  const backGen = ++state.loadGen;
  const ext = prev.ext || extOf(prev.file.name);
  const category = prev.category || categoryOf(ext);
  resetLocalSessionState(prev.file.name, prev.file.resourceUri, ext, category);
  state.localNavToken = prev.localNavToken || "";
  state.sessionBlobKey = prev.serverBackedBlobKey || null;
  state.serverBackedBlobKey = prev.serverBackedBlobKey || null;
  state.serverBackedBytes = prev.serverBackedBytes || 0;
  state.rawBytes = prev.rawBytes || null;
  state.rawText = prev.rawText || "";
  if (category === "html" && state.rawText) {
    state.hostVerifiedRead = { uri: prev.file.resourceUri, gen: backGen, contentVer: state.htmlContentVer };
  }
  syncLocalNavBackBtn();
  await renderLoadedState(backGen);
}

async function openLocalLinkReliably(rawHref, sourceGen, sourceContentVer) {
  if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer || !state.file?.resourceUri) return;
  if (!isCurrentLoadHostVerified(state.file, sourceGen, sourceContentVer)) {
    showHtmlFeedbackToast("安全策略仅允许已验证的本地 HTML 发起相对链接跳转");
    return;
  }
  // Wait briefly for initial session blob upload so server-side SHA-256 source proof is ready
  if (state.sessionBlobPromise) {
    try {
      await Promise.race([state.sessionBlobPromise, new Promise((r) => setTimeout(r, 1500))]);
    } catch {
      // ignore
    }
  }
  if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer || !state.file?.resourceUri) return;
  const keepLocalBytes = /^local-(?:link|confirmed):\/\//i.test(state.file.resourceUri);
  const sourceSnapshot = {
    file: { ...state.file },
    ext: state.ext,
    category: state.category,
    localNavToken: state.localNavToken || "",
    serverBackedBlobKey: state.serverBackedBlobKey || null,
    serverBackedBytes: state.serverBackedBytes || 0,
    rawBytes: keepLocalBytes ? state.rawBytes : null,
    rawText: keepLocalBytes ? state.rawText : "",
  };
  let resolved;
  try {
    resolved = await callTool("app_resolve_local_link", {
      resourceUri: state.file.resourceUri,
      sourceName: state.file.name || "",
      href: rawHref,
      ...(state.localNavToken ? { sourceNavToken: state.localNavToken } : {}),
    });
  } catch (err) {
    if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer) return;
    showHtmlFeedbackToast(err instanceof Error ? err.message : "本地链接解析失败");
    return;
  }
  if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer) return;
  if (!resolved?.found || !resolved.targetFileUri) {
    const reason = resolved?.reason || "";
    const msg =
      reason === "target_not_found"
        ? `未找到本地链接目标：${rawHref}`
        : reason === "outside_authorized_root"
        ? `链接目标「${rawHref}」超出已授权目录，请从文件树或侧边栏 File Preview 打开`
        : reason === "unsupported_ext"
        ? `安全策略不支持通过 HTML 链接直接打开此类型文件：${rawHref}`
        : reason === "blocked_target"
        ? `安全策略拒绝打开目标文件（不支持符号链接、敏感凭证或超限文件）`
        : reason === "ambiguous"
        ? `检测到多个同名候选文件，请从左侧文件树直接点击打开目标文件`
        : `未定位到当前文件所属目录，请打开侧边栏「File Preview」授权该工作区或直接从左侧文件树打开`;
    showHtmlFeedbackToast(msg);
    return;
  }

  // Tier 1: Official Antigravity MCP App host API -> opens target file in its own native side-pane tab!
  try {
    const tabRes = await app.request(
      {
        method: "com.google.antigravity/toggle-aux-pane",
        params: { tabType: "fileView", uri: resolved.targetFileUri },
      },
      PassthroughSchema
    );
    if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer) return;
    if (tabRes && !tabRes.isError && !tabRes.error) {
      showHtmlFeedbackToast(`已在新标签页打开「${resolved.targetName || rawHref}」↗`);
      return;
    }
  } catch {
    // Host doesn't support toggle-aux-pane or rejected URI -> fall through cleanly to Tier 2
  }
  if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer) return;

  // Tier 2: Seamless in-viewer fallback using single-use TOCTOU-verified server snapshot (with ← 返回 history!)
  if (resolved.fallbackToken) {
    try {
      await openLocalLinkFallback(resolved, sourceSnapshot, sourceGen, sourceContentVer);
      return;
    } catch (err) {
      if (sourceGen !== state.loadGen || sourceContentVer !== state.htmlContentVer) return;
      showHtmlFeedbackToast(err instanceof Error ? err.message : "加载目标文件失败");
      return;
    }
  }
  showHtmlFeedbackToast(`未能打开「${resolved.targetName || rawHref}」，请从左侧文件树点击打开`);
}

async function persistDefaultTrustHtml(nextValue) {
  const target = Boolean(nextValue);
  state.settings = { ...state.settings, defaultTrustHtmlInteractive: target };
  markSettingsHydrated();
  try {
    const res = await callTool("app_session_tabs", {
      action: "set_settings",
      defaultTrustHtmlInteractive: target,
    });
    applySessionSnapshot(res, { reconcile: false, skipHtmlAutoTransition: true });
  } catch {
    // keep local in-memory preference even if settings persist fails transiently
  }
  if (state.category === "html") {
    if (target && !state.htmlInteractive && isCurrentLoadHostVerified(state.file, state.loadGen, state.htmlContentVer)) {
      state.userExitedInteractiveForCurrentDoc = false;
      state.htmlInteractive = true;
      showNotice("");
      await mountNativeHtmlDocument(false);
      showHtmlFeedbackToast("已开启默认信任交互");
      return;
    }
    if (state.htmlMounted) {
      updateHtmlHud();
      showHtmlFeedbackToast(target ? "已开启默认信任交互" : "已关闭默认信任交互（下次打开将默认安全静态）");
    } else {
      renderHtmlSafeStatic();
      showNotice(target ? "已开启默认信任交互。" : "已关闭默认信任交互（默认进入安全静态模式）。");
    }
  }
}

let resolveSettingsHydrated = null;
const settingsHydratedPromise = new Promise((resolve) => {
  resolveSettingsHydrated = resolve;
});
function markSettingsHydrated() {
  if (!state.settingsHydrated) {
    state.settingsHydrated = true;
    try {
      resolveSettingsHydrated?.();
    } catch {
      // ignore
    }
  }
}
async function waitForInitialSettings(timeoutMs = 350) {
  if (state.settingsHydrated) return;
  await Promise.race([
    settingsHydratedPromise,
    new Promise((resolve) => setTimeout(resolve, timeoutMs)),
  ]);
}

function decodeMinimalViewerEntities(str) {
  return String(str || "")
    .replace(/&#x([0-9a-f]+);?/gi, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/&#(\d+);?/g, (_, dec) => {
      const cp = parseInt(dec, 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    });
}

function serializeSafeInitialViewState(vs) {
  if (!vs || typeof vs !== "object") return "null";
  const clean = {};
  if (Number.isFinite(Number(vs.scrollY)) && Number(vs.scrollY) > 0) {
    clean.scrollY = Math.min(5_000_000, Math.round(Number(vs.scrollY)));
  }
  if (Number.isFinite(Number(vs.scrollX)) && Number(vs.scrollX) > 0) {
    clean.scrollX = Math.min(5_000_000, Math.round(Number(vs.scrollX)));
  }
  if (Number.isFinite(Number(vs.ratioY)) && Number(vs.ratioY) > 0) {
    clean.ratioY = Math.min(1, Math.max(0, Number(Number(vs.ratioY).toFixed(4))));
  }
  if (typeof vs.hash === "string" && /^#[^\s\u0000-\u001f\u007f]{1,240}$/.test(vs.hash)) {
    clean.hash = vs.hash;
  }
  if (Object.keys(clean).length === 0) return "null";
  return JSON.stringify(clean).replace(/</g, "\\u003c").replace(/>/g, "\\u003e");
}

function fnv1a64SampleBytes(bytes) {
  let h = 0xcbf29ce484222325n;
  const prime = 0x100000001b3n;
  const mask = 0xffffffffffffffffn;
  const len = bytes.length;
  const feed = (start, end) => {
    for (let i = start; i < end; i++) {
      h ^= BigInt(bytes[i]);
      h = (h * prime) & mask;
    }
  };
  if (len <= 9216) {
    feed(0, len);
  } else {
    const mid = Math.floor((Math.floor(len / 2) - 1536) / 3) * 3;
    const tail = Math.floor((len - 3072) / 3) * 3;
    feed(0, 3072);
    feed(Math.max(0, mid), Math.min(len, Math.max(0, mid) + 3072));
    feed(Math.max(0, tail), Math.min(len, Math.max(0, tail) + 3072));
  }
  return h.toString(16).padStart(16, "0");
}

function fnv1a64SampleBase64AsBytes(b64) {
  const clean = String(b64 || "").replace(/\s+/g, "");
  if (!clean || clean.length < 4) return { len: 0, hex: "0000000000000000" };
  const pad = clean.endsWith("==") ? 2 : clean.endsWith("=") ? 1 : 0;
  const byteLen = Math.max(0, Math.floor((clean.length * 3) / 4) - pad);
  if (byteLen <= 9216) {
    return { len: byteLen, hex: fnv1a64SampleBytes(base64ToUint8Array(clean)) };
  }
  let h = 0xcbf29ce484222325n;
  const prime = 0x100000001b3n;
  const mask = 0xffffffffffffffffn;
  const feedSlice = (byteOffset) => {
    const b64Start = Math.floor(byteOffset / 3) * 4;
    const chunk = clean.slice(b64Start, Math.min(clean.length, b64Start + 4096));
    const aligned = chunk.slice(0, chunk.length - (chunk.length % 4));
    if (!aligned) return;
    const bin = atob(aligned);
    for (let i = 0; i < bin.length; i++) {
      h ^= BigInt(bin.charCodeAt(i));
      h = (h * prime) & mask;
    }
  };
  const mid = Math.floor((Math.floor(byteLen / 2) - 1536) / 3) * 3;
  const tail = Math.floor((byteLen - 3072) / 3) * 3;
  feedSlice(0);
  feedSlice(Math.max(0, mid));
  feedSlice(Math.max(0, tail));
  return { len: byteLen, hex: h.toString(16).padStart(16, "0") };
}

function fnv1a64SampleText(text) {
  let h = 0xcbf29ce484222325n;
  const prime = 0x100000001b3n;
  const mask = 0xffffffffffffffffn;
  const s = String(text || "");
  const len = s.length;
  const feed = (start, end) => {
    for (let i = start; i < end; i++) {
      const code = s.charCodeAt(i);
      h ^= BigInt(code & 0xff);
      h = (h * prime) & mask;
      h ^= BigInt((code >> 8) & 0xff);
      h = (h * prime) & mask;
    }
  };
  if (len <= 12288) {
    feed(0, len);
  } else {
    const mid = Math.max(0, Math.floor(len / 2) - 2048);
    feed(0, 4096);
    feed(mid, Math.min(len, mid + 4096));
    feed(Math.max(0, len - 4096), len);
  }
  return h.toString(16).padStart(16, "0");
}

function computeFastContentKey() {
  try {
    const safeName = String(state.file?.name || "file")
      .replace(/[\u0000-\u001f\u007f|]/g, "_")
      .slice(0, 140);
    if (
      (state.category === "html" || state.category === "other" || state.category === "image") &&
      typeof state.rawText === "string" &&
      state.rawText.length > 0
    ) {
      return `ck_txt:${safeName}|${state.rawText.length}|${fnv1a64SampleText(state.rawText)}`;
    }
    if (state.rawBytes && state.rawBytes.length > 0) {
      return `ck_bin:${safeName}|${state.rawBytes.length}|${fnv1a64SampleBytes(state.rawBytes)}`;
    }
    if (state.rawBase64 && state.rawBase64.length > 0) {
      const { len, hex } = fnv1a64SampleBase64AsBytes(state.rawBase64);
      if (len > 0) return `ck_bin:${safeName}|${len}|${hex}`;
    }
    if (state.serverBackedBlobKey) {
      return `ck_srv:${safeName}|${state.serverBackedBytes || 0}|${String(state.serverBackedBlobKey).slice(0, 24)}`;
    }
  } catch {
    // ignore fingerprint failure; resourceUri remains primary key
  }
  return "";
}

function cachePendingViewState(uri, vs) {
  if (!uri || !vs || typeof vs !== "object") return;
  state.pendingToolViewStateByUri.delete(uri);
  state.pendingToolViewStateByUri.set(uri, { ...vs });
  while (state.pendingToolViewStateByUri.size > 60) {
    const oldest = state.pendingToolViewStateByUri.keys().next().value;
    if (!oldest) break;
    state.pendingToolViewStateByUri.delete(oldest);
  }
}

function viewStateSignature(vs) {
  if (!vs || typeof vs !== "object") return "";
  const entries = Object.entries(vs)
    .filter(([k, v]) => k !== "updatedAt" && v !== undefined)
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
  return JSON.stringify(entries);
}

function flushViewStateNow(uri, contentKey, snapshot) {
  clearTimeout(state.viewStateSaveTimer);
  state.viewStateSaveTimer = null;
  state.viewStateDirty = false;
  if (!uri || !snapshot || typeof snapshot !== "object" || Object.keys(snapshot).length === 0) return;
  const sig = `${uri}|${viewStateSignature(snapshot)}`;
  cachePendingViewState(uri, { ...snapshot, updatedAt: Date.now() });
  if (sig === state.lastViewStateFlushSig) return;
  state.lastViewStateFlushSig = sig;
  state.lastViewStateFlushAt = performance.now();
  void callTool("app_session_tabs", {
    action: "save_view_state",
    resourceUri: uri,
    contentKey: contentKey || undefined,
    viewState: snapshot,
  }).catch(() => {});
}

function scheduleSaveViewState(patch, { immediate = false, fromIframe = false } = {}) {
  const uri = state.file?.resourceUri;
  if (!uri || !patch || typeof patch !== "object") return;
  const merged = { ...(state.liveViewState || {}) };
  for (const [k, v] of Object.entries(patch)) {
    if (v === undefined) continue;
    merged[k] = v;
  }
  if (patch.zoomMode === "fit" && patch.zoom === undefined) {
    delete merged.zoom;
  }
  state.liveViewState = merged;
  state.viewStateDirty = true;
  const ck = state.contentKey || "";
  const sig = `${uri}|${viewStateSignature(merged)}`;
  cachePendingViewState(uri, { ...merged, updatedAt: Date.now() });
  if (sig === state.lastViewStateFlushSig) return;
  // Never allow an untrusted iframe to bypass minimum flush throttling (prevents disk I/O DoS)
  const allowImmediate =
    Boolean(immediate) &&
    (!fromIframe || state.lastViewStateFlushAt === 0 || performance.now() - state.lastViewStateFlushAt >= 350);
  if (allowImmediate) {
    flushViewStateNow(uri, ck, { ...merged });
    return;
  }
  clearTimeout(state.viewStateSaveTimer);
  const myGen = state.loadGen;
  state.viewStateSaveTimer = setTimeout(() => {
    if (myGen !== state.loadGen || state.file?.resourceUri !== uri) return;
    flushViewStateNow(uri, ck, { ...(state.liveViewState || {}) });
  }, 450);
}

function captureAndFlushViewState() {
  const uri = state.file?.resourceUri;
  if (!uri) return;
  try {
    state.activeViewCapture?.();
  } catch {
    // ignore
  }
  if (state.liveViewState && Object.keys(state.liveViewState).length > 0) {
    flushViewStateNow(uri, state.contentKey || "", { ...state.liveViewState });
  }
}

async function fetchSavedViewState(file, contentKey, myGen) {
  if (!file?.resourceUri) return null;
  const fast = state.pendingToolViewStateByUri.get(file.resourceUri);
  if (fast && typeof fast === "object" && Object.keys(fast).length > 0) {
    return { ...fast };
  }
  try {
    const res = await Promise.race([
      callTool("app_session_tabs", {
        action: "get_view_state",
        resourceUri: file.resourceUri,
        contentKey: contentKey || undefined,
      }),
      new Promise((resolve) => setTimeout(() => resolve(null), 300)),
    ]);
    if (myGen !== state.loadGen) return null;
    if (res?.viewState && typeof res.viewState === "object") {
      cachePendingViewState(file.resourceUri, res.viewState);
      return { ...res.viewState };
    }
  } catch {
    // non-fatal
  }
  return null;
}

function clampZoomStep(cur, delta, min = 0.25, max = 3.0) {
  const raw = Math.min(max, Math.max(min, Math.round((cur + delta) * 100) / 100));
  return Math.abs(raw - 1) <= 0.02 ? 1 : raw;
}

function createCtrlWheelZoomHandler(onStep) {
  let acc = 0;
  let lastAt = 0;
  return (e) => {
    if (!e.ctrlKey && !e.metaKey) return;
    const dy = Number(e.deltaY) || 0;
    if (dy === 0) return;
    e.preventDefault();
    let step = 0;
    if (Math.abs(dy) >= 40) {
      acc = 0;
      step = dy < 0 ? 0.1 : -0.1;
    } else {
      acc += dy;
      if (Math.abs(acc) < 25) return;
      step = acc < 0 ? 0.08 : -0.08;
      acc = 0;
    }
    const now = performance.now();
    if (now - lastAt < 25) return;
    lastAt = now;
    onStep(step, e);
  };
}

function getDeepActiveElement() {
  let a = document.activeElement;
  try {
    while (a && a.shadowRoot && a.shadowRoot.activeElement && a.shadowRoot.activeElement !== a) {
      a = a.shadowRoot.activeElement;
    }
  } catch {
    // ignore
  }
  return a;
}

function isSpacePanEditable(el) {
  if (!el || el.nodeType !== 1) return false;
  if (el.isContentEditable) return true;
  const tag = el.tagName;
  if (tag === "INPUT" || tag === "SELECT") return true;
  if (tag === "TEXTAREA") return !el.readOnly;
  return Boolean(
    el.closest?.("input, select, [contenteditable=''], [contenteditable='true'], [contenteditable='plaintext-only']")
  );
}

const spacePanState = {
  held: false,
  dragging: false,
  usedPan: false,
  repeated: false,
  suppressClickUntil: 0,
  targets: new Set(),
  activeStopDrag: null,
};

function setSpacePanHeld(next) {
  if (spacePanState.held === next) return;
  spacePanState.held = next;
  document.body?.classList.toggle("rp-space-pan", next);
  for (const t of spacePanState.targets) {
    try {
      t.onToggle?.(next);
    } catch {
      // ignore
    }
  }
}

function resetSpacePan() {
  if (typeof spacePanState.activeStopDrag === "function") {
    try {
      spacePanState.activeStopDrag();
    } catch {
      // ignore
    }
  }
  spacePanState.dragging = false;
  document.body?.classList.remove("rp-space-pan-dragging");
  setSpacePanHeld(false);
}

nativeWinAddEvt(
  "keydown",
  (e) => {
    if (!e || e.defaultPrevented) return;
    if (spacePanState.held && e.key === "Escape") {
      resetSpacePan();
      return;
    }
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.code === "Space" || e.key === " ") {
      if (state.htmlSourceOpen || spacePanState.targets.size === 0) return;
      const firstTarget = typeof e.composedPath === "function" ? e.composedPath()[0] : e.target;
      if (isSpacePanEditable(firstTarget) || isSpacePanEditable(e.target) || isSpacePanEditable(getDeepActiveElement())) return;
      e.preventDefault();
      if (!spacePanState.held) {
        spacePanState.usedPan = false;
        spacePanState.repeated = false;
        setSpacePanHeld(true);
      } else if (e.repeat) {
        spacePanState.repeated = true;
      }
      return;
    }
    if (
      spacePanState.held &&
      (e.key === "ArrowUp" || e.key === "ArrowDown" || e.key === "ArrowLeft" || e.key === "ArrowRight")
    ) {
      let target = null;
      for (const t of spacePanState.targets) {
        if (!t.isActive || t.isActive()) {
          target = t;
          break;
        }
      }
      if (!target) return;
      e.preventDefault();
      e.stopPropagation();
      spacePanState.usedPan = true;
      const dx = e.key === "ArrowLeft" ? 90 : e.key === "ArrowRight" ? -90 : 0;
      const dy = e.key === "ArrowUp" ? 90 : e.key === "ArrowDown" ? -90 : 0;
      target.pan(dx, dy, null);
    }
  },
  true
);
nativeWinAddEvt(
  "keyup",
  (e) => {
    if (!e) return;
    if (e.code === "Space" || e.key === " ") {
      if (!spacePanState.held) return;
      const wasUsed = spacePanState.usedPan || spacePanState.repeated;
      const tapCbs = [];
      if (!wasUsed) {
        for (const t of spacePanState.targets) {
          if (typeof t.onSpaceTap === "function" && (!t.isActive || t.isActive())) {
            tapCbs.push(t.onSpaceTap);
          }
        }
      }
      resetSpacePan();
      for (const cb of tapCbs) {
        try {
          cb();
        } catch {
          // ignore
        }
      }
    }
  },
  true
);
nativeWinAddEvt("blur", resetSpacePan);
nativeWinAddEvt("contextmenu", resetSpacePan, true);
nativeDocAddEvt("visibilitychange", () => {
  if (document.hidden) resetSpacePan();
});
nativeDocAddEvt(
  "click",
  (e) => {
    if (performance.now() < spacePanState.suppressClickUntil) {
      spacePanState.suppressClickUntil = 0;
      e.preventDefault();
      e.stopPropagation();
    }
  },
  true
);

function attachSpacePan(scrollEl, { onPan = null, onToggle = null, isActive = null, onSpaceTap = null } = {}) {
  if (!scrollEl) return () => {};
  scrollEl.dataset.rpPanTarget = "1";
  const pan = (dx, dy, meta) => {
    if (typeof onPan === "function") {
      onPan(dx, dy, meta);
    } else {
      scrollEl.scrollLeft -= dx;
      scrollEl.scrollTop -= dy;
    }
  };
  let dragging = false;
  let moved = false;
  let sx = 0;
  let sy = 0;
  let lx = 0;
  let ly = 0;
  const onMove = (e) => {
    if (!dragging) return;
    if ((e.buttons & 1) === 0) {
      stopDrag();
      return;
    }
    const dx = e.clientX - lx;
    const dy = e.clientY - ly;
    lx = e.clientX;
    ly = e.clientY;
    if (dx === 0 && dy === 0) return;
    if (Math.abs(e.clientX - sx) > 2 || Math.abs(e.clientY - sy) > 2) {
      moved = true;
      spacePanState.usedPan = true;
    }
    pan(dx, dy, { clientX: sx, clientY: sy });
  };
  const stopDrag = () => {
    if (!dragging) return;
    dragging = false;
    spacePanState.dragging = false;
    if (spacePanState.activeStopDrag === stopDrag) spacePanState.activeStopDrag = null;
    nativeWinRemEvt("pointermove", onMove, true);
    nativeWinRemEvt("pointerup", stopDrag, true);
    nativeWinRemEvt("pointercancel", stopDrag, true);
    document.body?.classList.remove("rp-space-pan-dragging");
    if (moved) spacePanState.suppressClickUntil = performance.now() + 140;
    moved = false;
  };
  const onDown = (e) => {
    if (!spacePanState.held || e.button !== 0 || e.isPrimary === false) return;
    e.preventDefault();
    dragging = true;
    moved = false;
    sx = lx = e.clientX;
    sy = ly = e.clientY;
    spacePanState.dragging = true;
    spacePanState.activeStopDrag = stopDrag;
    document.body?.classList.add("rp-space-pan-dragging");
    nativeWinAddEvt("pointermove", onMove, true);
    nativeWinAddEvt("pointerup", stopDrag, true);
    nativeWinAddEvt("pointercancel", stopDrag, true);
  };
  scrollEl.addEventListener("pointerdown", onDown);
  const entry = { el: scrollEl, pan, onToggle, isActive, onSpaceTap };
  spacePanState.targets.add(entry);
  if (spacePanState.held) {
    try {
      onToggle?.(true);
    } catch {
      // ignore
    }
  }
  return () => {
    stopDrag();
    scrollEl.removeEventListener("pointerdown", onDown);
    delete scrollEl.dataset.rpPanTarget;
    spacePanState.targets.delete(entry);
    try {
      onToggle?.(false);
    } catch {
      // ignore
    }
    if (spacePanState.targets.size === 0 && spacePanState.held) resetSpacePan();
  };
}

function applySavedViewStateToDefaults(vs) {
  state.savedViewState = vs && typeof vs === "object" ? { ...vs } : null;
  state.liveViewState = vs && typeof vs === "object" ? { ...vs } : {};
  if (!vs || typeof vs !== "object") return;
  if (state.category === "html") {
    if (["auto", "native", "w1440", "w1600", "w1920", "mobile"].includes(vs.htmlMode)) {
      state.htmlMode = vs.htmlMode;
      state.htmlStaticMode = ["auto", "w1440", "mobile"].includes(vs.htmlMode) ? vs.htmlMode : "auto";
    }
    if (vs.zoomMode === "fit") {
      state.htmlInteractiveZoom = "fit";
      state.htmlStaticZoom = "fit";
    } else if (Number.isFinite(Number(vs.zoom)) && Number(vs.zoom) >= 0.1 && Number(vs.zoom) <= 3) {
      state.htmlInteractiveZoom = Number(vs.zoom);
      state.htmlStaticZoom = Number(vs.zoom);
    }
  } else if (state.category === "ppt") {
    if (Number.isInteger(vs.slideIdx) && vs.slideIdx >= 0) state.pptSlideIdx = vs.slideIdx;
    if (vs.zoomMode === "fit") state.pptZoom = "fit";
    else if (Number.isFinite(Number(vs.zoom)) && Number(vs.zoom) >= 0.2 && Number(vs.zoom) <= 3) state.pptZoom = Number(vs.zoom);
    if (typeof vs.pptShowThumbs === "boolean") state.pptShowThumbs = vs.pptShowThumbs;
    if (typeof vs.pptShowNotes === "boolean") state.pptShowNotes = vs.pptShowNotes;
  } else if (state.category === "word") {
    if (vs.zoomMode === "fit") {
      state.docxZoom = "fit";
      state.pdfZoom = "fit";
    } else if (Number.isFinite(Number(vs.zoom)) && Number(vs.zoom) >= 0.3 && Number(vs.zoom) <= 3) {
      state.docxZoom = Number(vs.zoom);
      state.pdfZoom = Math.max(0.4, Number(vs.zoom));
    }
  } else if (state.category === "excel") {
    if (typeof vs.xlSheet === "string" && vs.xlSheet) state.xlSheet = vs.xlSheet;
    if (Number.isInteger(vs.xlPage) && vs.xlPage >= 0) state.xlPage = vs.xlPage;
    if ([50, 100, 200].includes(vs.xlPageSize)) state.xlPageSize = vs.xlPageSize;
    if (typeof vs.xlHasHeader === "boolean") state.xlHasHeader = vs.xlHasHeader;
    if (typeof vs.xlWrapCells === "boolean") state.xlWrapCells = vs.xlWrapCells;
    if (Number.isInteger(vs.xlSortCol) && vs.xlSortCol >= -1) state.xlSortCol = vs.xlSortCol;
    if (["none", "asc", "desc"].includes(vs.xlSortDir)) state.xlSortDir = vs.xlSortDir;
    if (typeof vs.xlSearch === "string") state.xlSearch = vs.xlSearch;
    if (vs.zoomMode === "fit") {
      state.xlZoom = 1;
    } else if (vs.zoom != null && Number.isFinite(Number(vs.zoom)) && Number(vs.zoom) >= 0.5 && Number(vs.zoom) <= 2) {
      state.xlZoom = Number(vs.zoom);
    }
  } else if (state.category === "pdf") {
    if (vs.zoomMode === "fit") state.pdfZoom = "fit";
    else if (vs.zoom != null && Number.isFinite(Number(vs.zoom)) && Number(vs.zoom) >= 0.4 && Number(vs.zoom) <= 3) {
      state.pdfZoom = Number(vs.zoom);
    }
  } else if (state.category === "image") {
    if (vs.zoomMode === "fit") state.imgZoom = "fit";
    else if (vs.zoom != null && Number.isFinite(Number(vs.zoom)) && Number(vs.zoom) >= 0.1 && Number(vs.zoom) <= 4) {
      state.imgZoom = Number(vs.zoom);
    }
  }
}

function buildOpaqueInteractiveShim(bridgeToken = "", replyToken = "", initialViewState = null) {
  return `<script data-rp-shim="1">(function(){try{if(document.currentScript&&document.currentScript.parentNode)document.currentScript.parentNode.removeChild(document.currentScript);}catch{}var _bt=${JSON.stringify(String(bridgeToken || ""))},_rt=${JSON.stringify(String(replyToken || ""))};var _post=window.parent&&window.parent!==window&&typeof window.parent.postMessage==="function"?window.parent.postMessage.bind(window.parent):null;var _URL=window.URL,_Promise=window.Promise,_setT0=window.setTimeout.bind(window),_clrT0=window.clearTimeout.bind(window),_addW=window.addEventListener.bind(window),_cbSeq=0,_cbPend=new Map();var _uaObj=null,_uaGet=null;try{_uaObj=navigator.userActivation||null;var _uaP=_uaObj&&Object.getPrototypeOf(_uaObj),_uaD=_uaP&&Object.getOwnPropertyDescriptor(_uaP,"isActive");if(_uaD&&typeof _uaD.get==="function")_uaGet=_uaD.get;}catch{}function _isUserAct(){try{if(_uaObj&&_uaGet)return Boolean(_uaGet.call(_uaObj));if(_uaObj)return Boolean(_uaObj.isActive);return false;}catch{return false;}}function _parseHttp(raw){try{if(typeof raw!=="string")return null;var t=raw.trim();if(!t||t.length>4096||/[\\u0000-\\u001f\\u007f]/.test(t))return null;var u=new _URL(t);if(u.protocol!=="https:"&&u.protocol!=="http:")return null;if(!u.hostname||u.username||u.password)return null;var href=u.href;if(!href||href.length>4096||/[\\u0000-\\u001f\\u007f]/.test(href))return null;return href;}catch{return null;}}function _parseLocalHref(raw){try{if(typeof raw!=="string")return null;var t=raw.trim();if(!t||t.length>2048||/[\\u0000-\\u001f\\u007f]/.test(t))return null;if(t.charAt(0)==="#"||t.indexOf("//")===0||t.charAt(0)==="/"||t.charAt(0)==="\\\\")return null;if(/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(t))return null;return t;}catch{return null;}}if(_rt&&_post){_addW("message",function(ev){try{if(ev.source!==window.parent)return;var d=ev.data;if(!d||d.__rpReply!==_rt||d.type!=="clipboard-result")return;var p=_cbPend.get(d.id);if(!p)return;_cbPend.delete(d.id);_clrT0(p.tm);if(d.ok)p.res();else p.rej(new Error(d.error||"Clipboard write failed"));}catch{}});}function _bridgeCopy(str,ua){if(!_bt||!_post)return _Promise.reject(new Error("Clipboard bridge unavailable"));var id="cb_"+(++_cbSeq);return new _Promise(function(res,rej){var tm=_setT0(function(){_cbPend.delete(id);rej(new Error("Clipboard timeout"));},8000);_cbPend.set(id,{res:res,rej:rej,tm:tm});try{_post({__rpBridge:_bt,type:"clipboard-write",id:id,text:str,userActivated:Boolean(ua)},"*");}catch(err){_cbPend.delete(id);_clrT0(tm);rej(err);}});}function _bridgeOpenLink(href,ua){if(!_bt||!_post||!href)return false;try{_post({__rpBridge:_bt,type:"open-link",url:href,userActivated:Boolean(ua)},"*");return true;}catch{return false;}}function _bridgeOpenLocalLink(href,ua){if(!_bt||!_post||!href)return false;try{_post({__rpBridge:_bt,type:"open-local-link",href:href,userActivated:Boolean(ua)},"*");return true;}catch{return false;}}(function(){try{var origClip=navigator.clipboard;var origWT=origClip&&typeof origClip.writeText==="function"?origClip.writeText.bind(origClip):null;var origW=origClip&&typeof origClip.write==="function"?origClip.write.bind(origClip):null;var wtImpl=function(text){var str=String(text==null?"":text),ua=_isUserAct();if(origWT){return origWT(str).then(function(){if(_bt&&_post){try{_post({__rpBridge:_bt,type:"clipboard-notify",ok:true,userActivated:Boolean(ua)},"*");}catch{}}},function(){return _bridgeCopy(str,ua);});}return _bridgeCopy(str,ua);};var wImpl=function(items){var ua=_isUserAct();var fallback=function(err){try{var arr=Array.from(items||[]);var first=arr.find(function(it){return it&&Array.isArray(it.types)&&it.types.indexOf("text/plain")>=0&&typeof it.getType==="function";});if(first)return first.getType("text/plain").then(function(b){return b.text();}).then(function(t){return _bridgeCopy(t,ua);});}catch{}return _Promise.reject(err||new Error("Clipboard write unavailable"));};if(origW){return origW(items).then(function(){if(_bt&&_post){try{_post({__rpBridge:_bt,type:"clipboard-notify",ok:true,userActivated:Boolean(ua)},"*");}catch{}}},fallback);}return fallback();};var proxy={writeText:wtImpl,write:wImpl,readText:origClip&&typeof origClip.readText==="function"?origClip.readText.bind(origClip):function(){return _Promise.reject(new Error("Clipboard read unavailable"));},read:origClip&&typeof origClip.read==="function"?origClip.read.bind(origClip):function(){return _Promise.reject(new Error("Clipboard read unavailable"));}};var wrapped=false;try{Object.defineProperty(navigator,"clipboard",{configurable:true,get:function(){return proxy;}});wrapped=true;}catch{}if(!wrapped&&origClip){try{Object.defineProperty(origClip,"writeText",{configurable:true,writable:true,value:wtImpl});}catch{}try{Object.defineProperty(origClip,"write",{configurable:true,writable:true,value:wImpl});}catch{}}}catch{}try{var origExec=typeof document.execCommand==="function"?document.execCommand.bind(document):null;document.execCommand=function(cmd,showUI,val){var isCopy=String(cmd||"").toLowerCase()==="copy",selText="",ua=isCopy?_isUserAct():false;if(isCopy){try{var ae=document.activeElement;if(ae&&(ae.tagName==="TEXTAREA"||ae.tagName==="INPUT")&&typeof ae.value==="string"&&typeof ae.selectionStart==="number"&&typeof ae.selectionEnd==="number"&&ae.selectionEnd>ae.selectionStart){selText=ae.value.slice(ae.selectionStart,ae.selectionEnd);}if(!selText&&window.getSelection)selText=String(window.getSelection()||"");}catch{}}var ok=false;try{ok=origExec?Boolean(origExec(cmd,showUI,val)):false;}catch{}if(isCopy&&ua&&_bt&&_post){if(ok){try{_post({__rpBridge:_bt,type:"clipboard-notify",ok:true,userActivated:true},"*");}catch{}return true;}if(selText){_bridgeCopy(selText,true).catch(function(){});return true;}}return ok;};}catch{}})();try{window.open=function(u){var rawU=typeof u==="string"?u:String(u||"");var safeUrl=_parseHttp(rawU);if(safeUrl&&_isUserAct()){_bridgeOpenLink(safeUrl,true);return null;}var localHref=_parseLocalHref(rawU);if(localHref&&_isUserAct())_bridgeOpenLocalLink(localHref,true);return null;};}catch{}for(var k of["localStorage","sessionStorage"]){try{void window[k]}catch(err){if(err&&err.name!=="SecurityError")continue;var m=new Map(),p={getItem:function(x){return m.has(String(x))?m.get(String(x)):null},setItem:function(x,v){m.set(String(x),String(v))},removeItem:function(x){m.delete(String(x))},clear:function(){m.clear()},key:function(i){var ks=Array.from(m.keys());return i>=0&&i<ks.length?ks[i]:null},get length(){return m.size}};try{Object.defineProperty(window,k,{configurable:true,get:function(){return p}})}catch{}}}try{var h=window.history;if(h){["pushState","replaceState"].forEach(function(fn){var orig=h[fn];if(typeof orig==="function"){h[fn]=function(st,t,u){try{return orig.apply(this,arguments)}catch(err){if(!err||err.name!=="SecurityError")throw err;if(typeof u==="string"&&u.indexOf("#")>=0){var hash=u.slice(u.indexOf("#"));try{if(fn==="replaceState"){location.replace(hash)}else{location.hash=hash}}catch{}}}}}})}}catch{}try{if(typeof window.BroadcastChannel==="function"){var OrigBC=window.BroadcastChannel;try{var probe=new OrigBC("__rp_probe__");probe.close()}catch(err){if(err&&err.name==="SecurityError"){window.BroadcastChannel=function(name){this.name=String(name||"");this.onmessage=null;this.onmessageerror=null};window.BroadcastChannel.prototype={postMessage:function(){},close:function(){},addEventListener:function(){},removeEventListener:function(){},dispatchEvent:function(){return false}}}}}}catch{}document.addEventListener("click",function(e){if(e.defaultPrevented)return;var el=e.target&&e.target.closest?e.target.closest("a,area"):null;if(!el)return;var raw=(el.getAttribute("href")||el.getAttribute("xlink:href")||"").trim();if(!raw){if(el.hasAttribute("href")||el.hasAttribute("xlink:href"))e.preventDefault();return}if(raw.charAt(0)==="#"){e.preventDefault();var frag=raw.slice(1);if(!frag){try{location.replace("#")}catch{}window.scrollTo({top:0,behavior:"smooth"});return}var dec=frag;try{dec=decodeURIComponent(frag)}catch{}try{location.hash=raw}catch{}var target=document.getElementById(dec)||document.getElementById(frag);if(!target&&typeof document.getElementsByName==="function"){var named=document.getElementsByName(dec);for(var i=0;i<named.length;i++){if(named[i]&&named[i].tagName==="A"){target=named[i];break}}}if(target&&typeof target.scrollIntoView==="function"){target.scrollIntoView({behavior:"smooth",block:"start"})}return}var safeUrl=_parseHttp(raw);e.preventDefault();if(safeUrl){_bridgeOpenLink(safeUrl,Boolean(e.isTrusted||_isUserAct()));return}var localHref=_parseLocalHref(raw);if(localHref){_bridgeOpenLocalLink(localHref,Boolean(e.isTrusted||_isUserAct()));}},false);document.addEventListener("auxclick",function(e){if(e.defaultPrevented||e.button!==1)return;var el=e.target&&e.target.closest?e.target.closest("a,area"):null;if(!el)return;var raw=(el.getAttribute("href")||el.getAttribute("xlink:href")||"").trim();var safeUrl=_parseHttp(raw);if(safeUrl){e.preventDefault();_bridgeOpenLink(safeUrl,Boolean(e.isTrusted||_isUserAct()));return}var localHref=_parseLocalHref(raw);if(localHref){e.preventDefault();_bridgeOpenLocalLink(localHref,Boolean(e.isTrusted||_isUserAct()));}},false);document.addEventListener("submit",function(e){if(!e.defaultPrevented)e.preventDefault()},false);
  /* Viewport-bottom sticky horizontal scrollbar dock & overflow-x:hidden safety guard */
  (function initRpHScroll(){
    var _now=Date.now,_raf=window.requestAnimationFrame.bind(window),_setT=window.setTimeout.bind(window),_clrT=window.clearTimeout.bind(window),_getCS=window.getComputedStyle.bind(window),_createEl=document.createElement.bind(document),_attachShadow=Element.prototype.attachShadow;
    var scrollers=[],bound=typeof WeakSet==="function"?new WeakSet():null,dockHost=null,dockBar=null,dockSpacer=null,activeEl=null,syncSrc="",syncUntil=0,lastElWritten=-1,lastDockWritten=-1,rafId=0,scanTimer=0,lastDockKey="",mutatingSelf=false,wheelBound=false;
    function setScrollXInstant(el,x){
      try{if(typeof el.scrollTo==="function"){el.scrollTo({left:x,top:el.scrollTop,behavior:"instant"});return;}}catch{}
      el.scrollLeft=x;
    }
    function ensureDock(){
      try{
        if(dockBar&&dockHost&&dockHost.isConnected)return;
        if(dockBar&&dockHost){document.documentElement.appendChild(dockHost);return;}
        dockHost=_createEl("rp-hscroll-host");
        dockHost.id="__rp_hscroll_host__";
        dockHost.style.cssText="all:initial!important;position:fixed!important;left:0!important;bottom:0!important;width:0!important;height:0!important;z-index:2147483640!important;pointer-events:none!important;display:block!important;visibility:visible!important;opacity:1!important;transform:none!important;";
        var sr=_attachShadow.call(dockHost,{mode:"open"});
        sr.innerHTML='<style>:host{all:initial;}#bar{position:fixed;bottom:0;left:0;height:16px;overflow-x:scroll;overflow-y:hidden;display:none;pointer-events:auto;background:rgba(148,163,184,0.22);border-top:1px solid rgba(148,163,184,0.45);box-shadow:0 -2px 8px rgba(15,23,42,0.12);box-sizing:border-box;backdrop-filter:blur(6px);}#bar::-webkit-scrollbar{height:12px;}#bar::-webkit-scrollbar-track{background:transparent;}#bar::-webkit-scrollbar-thumb{background:rgba(100,116,139,0.72);border-radius:6px;border:2px solid transparent;background-clip:content-box;}#bar::-webkit-scrollbar-thumb:hover{background:rgba(71,85,105,0.92);}#sp{height:1px;pointer-events:none;}</style><div id="bar" aria-label="横向滚动条"><div id="sp"></div></div>';
        dockBar=sr.getElementById("bar");
        dockSpacer=sr.getElementById("sp");
        dockBar.addEventListener("scroll",function(){
          if(!activeEl)return;
          var now=_now();
          if(syncSrc==="el"&&now<syncUntil)return;
          if(lastDockWritten>=0&&Math.abs(dockBar.scrollLeft-lastDockWritten)<=1){lastDockWritten=-1;return;}
          var maxDock=dockBar.scrollWidth-dockBar.clientWidth;
          var maxEl=activeEl.scrollWidth-activeEl.clientWidth;
          if(maxDock>0&&maxEl>0){
            var next=Math.round((dockBar.scrollLeft/maxDock)*maxEl);
            if(Math.abs(activeEl.scrollLeft-next)>=1){
              syncSrc="dock";syncUntil=now+120;lastElWritten=next;
              setScrollXInstant(activeEl,next);
            }
          }
        },{passive:true});
        document.documentElement.appendChild(dockHost);
      }catch{}
    }
    function isPresDoc(){
      try{
        if(document.querySelector(".reveal,.swiper-slide,.slide-stage,.slide-container,#deck-stage,.slide,.slides"))return true;
        var de=document.documentElement,b=document.body;
        if(!de||!b)return false;
        var dOvY=_getCS(de).overflowY,bOvY=_getCS(b).overflowY;
        return dOvY==="hidden"||dOvY==="clip"||bOvY==="hidden"||bOvY==="clip";
      }catch{return true;}
    }
    function checkRootOverflowClip(){
      try{
        if(isPresDoc())return;
        var de=document.documentElement,b=document.body;
        if(!de||!b)return;
        var dSt=_getCS(de),bSt=_getCS(b);
        var dClip=dSt.overflowX==="hidden"||dSt.overflowX==="clip";
        var bClip=bSt.overflowX==="hidden"||bSt.overflowX==="clip";
        if(!dClip&&!bClip)return;
        var vw=de.clientWidth||window.innerWidth;
        // Require overshoot strictly beyond Windows scrollbar delta so width:100vw / Tailwind w-screen never false-positives
        var threshold=Math.max(vw+24,window.innerWidth+8);
        var groups=[
          document.querySelectorAll("table,pre,pre > code,svg,canvas,img"),
          document.querySelectorAll("main,section,article,div")
        ];
        for(var g=0;g<groups.length;g++){
          var nodes=groups[g],limit=Math.min(nodes.length,300);
          for(var i=0;i<limit;i++){
            var el=nodes[i];
            if(el.id==="__rp_hscroll_host__")continue;
            var r=el.getBoundingClientRect();
            if(r.width<24||r.height<16||r.right<=threshold)continue;
            var st=_getCS(el);
            if(st.position==="fixed"||st.position==="absolute"||st.pointerEvents==="none"||st.visibility==="hidden"||st.visibility==="collapse"||st.opacity==="0"||st.transform!=="none")continue;
            var anc=el.parentElement,trapped=false;
            while(anc&&anc!==b&&anc!==de){
              var ast=_getCS(anc);
              var ao=ast.overflowX;
              if(ao==="auto"||ao==="scroll"||ao==="overlay"||ao==="hidden"||ao==="clip"||ast.visibility==="hidden"||ast.opacity==="0"||ast.transform!=="none"){trapped=true;break;}
              anc=anc.parentElement;
            }
            if(!trapped){
              mutatingSelf=true;
              try{
                de.style.setProperty("overflow-x","auto","important");
                if(bClip)b.style.setProperty("overflow-x","visible","important");
              }finally{_setT(function(){mutatingSelf=false;},0);}
              return;
            }
          }
        }
      }catch{}
    }
    function getVisibleRect(el,vw,vh){
      var est=_getCS(el);
      if(est.display==="none"||est.visibility==="hidden"||est.visibility==="collapse"||est.opacity==="0")return null;
      var r=el.getBoundingClientRect();
      var top=r.top,bottom=r.bottom,left=r.left,right=r.right;
      var anc=el.parentElement,b=document.body,de=document.documentElement;
      while(anc&&anc!==b&&anc!==de){
        var ast=_getCS(anc);
        if(ast.display==="none"||ast.visibility==="hidden"||ast.visibility==="collapse"||ast.opacity==="0")return null;
        var ovy=ast.overflowY,ovx=ast.overflowX;
        if(ovy==="hidden"||ovy==="clip"||ovy==="auto"||ovy==="scroll"||ovy==="overlay"){
          var ar=anc.getBoundingClientRect();
          top=Math.max(top,ar.top);bottom=Math.min(bottom,ar.bottom);
        }
        if(ovx==="hidden"||ovx==="clip"||ovx==="auto"||ovx==="scroll"||ovx==="overlay"){
          var ar2=anc.getBoundingClientRect();
          left=Math.max(left,ar2.left);right=Math.min(right,ar2.right);
        }
        if(bottom-top<24||right-left<48)return null;
        anc=anc.parentElement;
      }
      return {top:top,bottom:bottom,left:left,right:right,rawBottom:r.bottom};
    }
    function scanScrollers(){
      checkRootOverflowClip();
      var list=[],seen=typeof Set==="function"?new Set():null;
      try{
        var groups=[
          document.querySelectorAll("table,pre,pre > code"),
          document.querySelectorAll("div,section,article,main,aside,figure,details")
        ];
        for(var g=0;g<groups.length;g++){
          var els=groups[g],limit=Math.min(els.length,g===0?600:2000);
          for(var i=0;i<limit;i++){
            var el=els[i];
            if(el.id==="__rp_hscroll_host__")continue;
            if(seen&&seen.has(el))continue;
            if(el.clientWidth<100||el.clientHeight<32)continue;
            if(el.scrollWidth<=el.clientWidth+4)continue;
            var ovx=_getCS(el).overflowX;
            if(ovx==="auto"||ovx==="scroll"||ovx==="overlay"){
              if(seen)seen.add(el);
              list.push(el);
              if(bound&&!bound.has(el)){
                bound.add(el);
                el.addEventListener("scroll",function(ev){
                  var t=ev.currentTarget;
                  if(t!==activeEl||!dockBar)return;
                  var now=_now();
                  if(syncSrc==="dock"&&now<syncUntil)return;
                  if(lastElWritten>=0&&Math.abs(t.scrollLeft-lastElWritten)<=1){lastElWritten=-1;return;}
                  var maxEl=t.scrollWidth-t.clientWidth,maxDock=dockBar.scrollWidth-dockBar.clientWidth;
                  if(maxEl>0&&maxDock>0){
                    var next=Math.round((t.scrollLeft/maxEl)*maxDock);
                    if(Math.abs(dockBar.scrollLeft-next)>=1){
                      syncSrc="el";syncUntil=now+120;lastDockWritten=next;
                      setScrollXInstant(dockBar,next);
                    }
                  }
                },{passive:true});
              }
            }
          }
        }
      }catch{}
      scrollers=list;
      scheduleSync();
    }
    function syncDock(){
      rafId=0;
      try{
        if(!scrollers.length){if(dockBar){dockBar.style.display="none";lastDockKey="";}activeEl=null;return;}
        var vh=window.innerHeight,vw=document.documentElement.clientWidth||window.innerWidth;
        var best=null,bestScore=-1,bestRect=null;
        for(var i=0;i<scrollers.length;i++){
          var el=scrollers[i];
          if(!el.isConnected||el.scrollWidth<=el.clientWidth+4)continue;
          var vr=getVisibleRect(el,vw,vh);
          if(!vr)continue;
          if(vr.top>=vh-28||vr.bottom<=48||vr.right<=24||vr.left>=vw-24)continue;
          // Show dock only when the clipped visible bottom actually reaches the viewport bottom while the real scrollbar lies below the fold
          if(vr.bottom<vh-2||vr.rawBottom<=vh-2)continue;
          var visH=Math.min(vr.bottom,vh)-Math.max(vr.top,0);
          if(!best){best=el;bestScore=visH;bestRect=vr;}
          else if(best.contains(el)){best=el;bestScore=visH;bestRect=vr;}
          else if(!el.contains(best)&&visH>bestScore){best=el;bestScore=visH;bestRect=vr;}
        }
        if(!best||!bestRect){if(dockBar){dockBar.style.display="none";lastDockKey="";}activeEl=null;return;}
        ensureDock();
        if(!dockBar||!dockSpacer)return;
        var changedEl=activeEl!==best;
        activeEl=best;
        var left=Math.max(0,Math.floor(bestRect.left));
        var right=Math.min(vw,Math.ceil(bestRect.right));
        var dockW=Math.max(120,right-left);
        if(left+dockW>vw)left=Math.max(0,vw-dockW);
        var ratio=best.clientWidth>0?best.scrollWidth/best.clientWidth:1;
        var spW=Math.max(dockW+16,Math.round(dockW*ratio));
        var key=left+"|"+dockW+"|"+spW;
        if(key!==lastDockKey){
          lastDockKey=key;
          dockBar.style.left=left+"px";
          dockBar.style.width=dockW+"px";
          dockSpacer.style.width=spW+"px";
          dockBar.style.display="block";
        }
        if(changedEl||!(syncSrc==="dock"&&_now()<syncUntil)){
          var maxEl=best.scrollWidth-best.clientWidth,maxDock=dockBar.scrollWidth-dockBar.clientWidth;
          if(maxEl>0&&maxDock>0){
            var next=Math.round((best.scrollLeft/maxEl)*maxDock);
            if(Math.abs(dockBar.scrollLeft-next)>=1){
              syncSrc="el";syncUntil=_now()+120;lastDockWritten=next;
              setScrollXInstant(dockBar,next);
            }
          }
        }
      }catch{}
    }
    function scheduleSync(){if(!rafId)rafId=_raf(syncDock);}
    function scheduleScan(delay){_clrT(scanTimer);scanTimer=_setT(scanScrollers,typeof delay==="number"?delay:240);}
    window.addEventListener("scroll",function(ev){
      if(ev&&ev.target&&(ev.target===dockHost||ev.target===dockBar||ev.target===activeEl))return;
      scheduleSync();
    },{passive:true,capture:true});
    window.addEventListener("resize",function(){scheduleScan(180);},{passive:true});
    document.addEventListener("toggle",function(){scheduleScan(80);},true);
    function onShiftWheel(e){
      if(!e.shiftKey||!e.deltaY)return;
      try{
        var cur=e.target&&e.target.nodeType===1?e.target:null;
        while(cur&&cur!==document.documentElement){
          if(cur.scrollWidth>cur.clientWidth+4){
            var o=_getCS(cur).overflowX;
            if(o==="auto"||o==="scroll"||o==="overlay"){setScrollXInstant(cur,cur.scrollLeft+e.deltaY);e.preventDefault();return;}
          }
          cur=cur.parentElement;
        }
        if(activeEl&&activeEl.scrollWidth>activeEl.clientWidth+4){setScrollXInstant(activeEl,activeEl.scrollLeft+e.deltaY);e.preventDefault();}
      }catch{}
    }
    // Attach non-passive wheel listener ONLY while Shift is held so Chromium keeps 60fps compositor-thread scrolling during normal browsing
    window.addEventListener("keydown",function(e){if(e.key==="Shift"&&!wheelBound){wheelBound=true;document.addEventListener("wheel",onShiftWheel,{passive:false});}},{passive:true});
    function releaseShiftWheel(){if(wheelBound){wheelBound=false;document.removeEventListener("wheel",onShiftWheel,{passive:false});}}
    window.addEventListener("keyup",function(e){if(e.key==="Shift")releaseShiftWheel();},{passive:true});
    window.addEventListener("blur",releaseShiftWheel,{passive:true});
    if(document.readyState==="loading"){document.addEventListener("DOMContentLoaded",scanScrollers,{once:true});}else{_setT(scanScrollers,40);}
    window.addEventListener("load",scanScrollers,{once:true});
    try{
      var mo=new MutationObserver(function(muts){
        if(mutatingSelf)return;
        var structural=false;
        for(var i=0;i<muts.length;i++){
          var mt=muts[i];
          if(mt.target&&mt.target.id==="__rp_hscroll_host__")continue;
          if(mt.type==="childList"||mt.attributeName==="open"||mt.attributeName==="hidden"){structural=true;break;}
        }
        scheduleScan(structural?220:800);
      });
      var startObs=function(){if(document.body)mo.observe(document.body,{childList:true,subtree:true,attributes:true,attributeFilter:["style","class","hidden","open"]});};
      if(document.body)startObs();else document.addEventListener("DOMContentLoaded",startObs,{once:true});
    }catch{}
  })();
  /* Reading-position persistence & hide/show scroll recovery across tab switches */
  (function initRpViewState(){
    var _initVS=${serializeSafeInitialViewState(initialViewState)};
    var _scrollTo=typeof window.scrollTo==="function"?window.scrollTo.bind(window):null;
    var _rafVS=typeof window.requestAnimationFrame==="function"?window.requestAnimationFrame.bind(window):function(fn){return _setT0(fn,16);};
    var _getCSVS=window.getComputedStyle.bind(window);
    var _userMoved=false,_bootSettled=!_initVS,_restoring=false,_restoreSeq=0,_wasHidden=false,_ioVisible=true,_pendingVS=null,_vsTimer=0,_activeScrollEl=null,_appliedY=_initVS&&_initVS.scrollY?_initVS.scrollY:0;
    var _lastY=_initVS&&_initVS.scrollY?_initVS.scrollY:0;
    var _lastX=_initVS&&_initVS.scrollX?_initVS.scrollX:0;
    var _lastRatioY=_initVS&&_initVS.ratioY?_initVS.ratioY:0;
    var _lastHash=_initVS&&_initVS.hash?_initVS.hash:"";
    var _lastSentSig=_initVS?(_lastY+"|"+_lastX+"|"+_lastRatioY+"|"+_lastHash):"";
    function _visOk(){try{return !document.hidden&&_ioVisible&&window.innerHeight>40&&window.innerWidth>40;}catch{return false;}}
    function _findPrimaryScroller(){
      try{
        if(_activeScrollEl&&_activeScrollEl.isConnected&&_activeScrollEl.scrollHeight>_activeScrollEl.clientHeight+40&&_activeScrollEl.clientHeight>=window.innerHeight*0.4)return _activeScrollEl;
        var de=document.documentElement;
        if(de&&de.scrollHeight>(window.innerHeight||0)+24)return null;
        var best=null,bestScore=0,nodes=document.querySelectorAll("main,article,section,div");
        var limit=Math.min(nodes.length,400);
        for(var i=0;i<limit;i++){
          var el=nodes[i];
          if(el.id==="__rp_hscroll_host__")continue;
          var ch=el.clientHeight,sh=el.scrollHeight;
          if(ch<window.innerHeight*0.45||sh<=ch+40)continue;
          var ov=_getCSVS(el).overflowY;
          if(ov!=="auto"&&ov!=="scroll"&&ov!=="overlay")continue;
          var sc=ch*sh;
          if(sc>bestScore){best=el;bestScore=sc;}
        }
        if(best)_activeScrollEl=best;
        return best;
      }catch{return null;}
    }
    function _getCurPos(){
      var de=document.documentElement;
      var winMaxY=Math.max(0,((de&&de.scrollHeight)||0)-(window.innerHeight||0));
      if(winMaxY>24){
        return {y:Math.max(0,Math.round(window.scrollY||0)),x:Math.max(0,Math.round(window.scrollX||0)),maxY:winMaxY,el:null};
      }
      var el=_findPrimaryScroller();
      if(el){
        return {y:Math.max(0,Math.round(el.scrollTop||0)),x:Math.max(0,Math.round(el.scrollLeft||0)),maxY:Math.max(0,el.scrollHeight-el.clientHeight),el:el};
      }
      return {y:Math.max(0,Math.round(window.scrollY||0)),x:Math.max(0,Math.round(window.scrollX||0)),maxY:winMaxY,el:null};
    }
    function _sendVS(immediate){
      if(!_bt||!_post)return;
      var sig=_lastY+"|"+_lastX+"|"+_lastRatioY+"|"+_lastHash;
      if(sig===_lastSentSig)return;
      if(_vsTimer){_clrT0(_vsTimer);_vsTimer=0;}
      var emit=function(){
        _vsTimer=0;
        var curSig=_lastY+"|"+_lastX+"|"+_lastRatioY+"|"+_lastHash;
        if(curSig===_lastSentSig)return;
        _lastSentSig=curSig;
        try{_post({__rpBridge:_bt,type:"view-state",scrollY:_lastY,scrollX:_lastX,ratioY:_lastRatioY,hash:_lastHash,immediate:Boolean(immediate)},"*");}catch{}
      };
      if(immediate)emit();else _vsTimer=_setT0(emit,260);
    }
    function _applyVS(st,force){
      if(!st||typeof st!=="object")return;
      if(!force&&_userMoved)return;
      if(!_visOk()){_pendingVS=st;return;}
      var rseq=++_restoreSeq;
      try{
        var de=document.documentElement;
        var winMaxY=Math.max(0,((de&&de.scrollHeight)||0)-(window.innerHeight||0));
        var targetEl=winMaxY>24?null:_findPrimaryScroller();
        var maxY=targetEl?Math.max(0,targetEl.scrollHeight-targetEl.clientHeight):winMaxY;
        var sy=Number(st.scrollY)||0,sx=Math.max(0,Math.round(Number(st.scrollX)||0)),ry=Number(st.ratioY)||0;
        var targetY=0;
        if(sy>0&&sy<=maxY+40)targetY=Math.min(Math.round(sy),maxY);
        else if(ry>0&&maxY>0)targetY=Math.round(Math.min(1,Math.max(0,ry))*maxY);
        else if(sy>0)targetY=Math.round(sy);
        var hasValidHash=typeof st.hash==="string"&&/^#[^\\s\\u0000-\\u001f\\u007f]{1,240}$/.test(st.hash);
        if(hasValidHash&&!location.hash){
          try{window.history&&window.history.replaceState&&window.history.replaceState(null,"",st.hash);}catch{}
        }
        _restoring=true;
        var hashScrolled=false;
        if(hasValidHash&&sy<=0&&ry<=0){
          var hFrag=st.hash.slice(1),hDec=hFrag;
          try{hDec=decodeURIComponent(hFrag);}catch{}
          var hTarget=document.getElementById(hDec)||document.getElementById(hFrag);
          if(!hTarget&&typeof document.getElementsByName==="function"){
            var hNamed=document.getElementsByName(hDec);
            for(var hi=0;hi<hNamed.length;hi++){if(hNamed[hi]&&hNamed[hi].tagName==="A"){hTarget=hNamed[hi];break;}}
          }
          if(hTarget&&typeof hTarget.scrollIntoView==="function"){
            try{hTarget.scrollIntoView({behavior:"instant",block:"start"});hashScrolled=true;}catch{}
          }
        }
        if(!hashScrolled){
          _appliedY=targetY;
          if(targetEl){
            try{if(typeof targetEl.scrollTo==="function")targetEl.scrollTo({left:sx,top:targetY,behavior:"instant"});else{targetEl.scrollTop=targetY;targetEl.scrollLeft=sx;}}catch{targetEl.scrollTop=targetY;targetEl.scrollLeft=sx;}
          }else if(_scrollTo){
            try{_scrollTo({left:sx,top:targetY,behavior:"instant"});}catch{try{_scrollTo(sx,targetY);}catch{}}
          }
        }
        var curTop=targetEl?(targetEl.scrollTop||0):((window.scrollY||window.pageYOffset||(de&&de.scrollTop)||0));
        _appliedY=hashScrolled?curTop:targetY;
        _lastY=hashScrolled?curTop:targetY;_lastX=sx;_lastRatioY=maxY>0?Math.min(1,Math.max(0,_lastY/maxY)):(ry||0);
        _lastHash=location.hash||st.hash||"";
        _setT0(function(){if(_restoreSeq===rseq)_restoring=false;},70);
      }catch{if(_restoreSeq===rseq)_restoring=false;}
    }
    var markUser=function(){_userMoved=true;_bootSettled=true;};
    _addW("wheel",markUser,{passive:true,capture:true});
    _addW("touchstart",markUser,{passive:true,capture:true});
    _addW("pointerdown",function(e){if(e&&e.isPrimary!==false){_userMoved=true;_bootSettled=true;}},{passive:true,capture:true});
    _addW("keydown",function(e){
      if(!e)return;
      var k=e.key;
      if(k==="ArrowUp"||k==="ArrowDown"||k==="PageUp"||k==="PageDown"||k==="Home"||k==="End"||k===" "){_userMoved=true;_bootSettled=true;}
    },{passive:true,capture:true});
    _addW("scroll",function(ev){
      if(_restoring||!_visOk())return;
      var t=ev&&ev.target;
      var isWinTarget=!t||t===window||t===document||t===document.documentElement||t===document.body;
      var de=document.documentElement;
      var winMaxY=Math.max(0,((de&&de.scrollHeight)||0)-(window.innerHeight||0));
      var cy,cx,maxY;
      if(isWinTarget){
        if(winMaxY<=24&&_activeScrollEl)return;
        cy=Math.max(0,Math.round(window.scrollY||0));
        cx=Math.max(0,Math.round(window.scrollX||0));
        maxY=winMaxY;
      }else if(winMaxY<=24&&t.nodeType===1&&t.id!=="__rp_hscroll_host__"&&t.clientHeight>=window.innerHeight*0.45&&t.scrollHeight>t.clientHeight+40){
        _activeScrollEl=t;
        cy=Math.max(0,Math.round(t.scrollTop||0));
        cx=Math.max(0,Math.round(t.scrollLeft||0));
        maxY=Math.max(0,t.scrollHeight-t.clientHeight);
      }else{
        return;
      }
      if(_wasHidden&&((cy<=2&&_lastY>10)||(cx<=2&&_lastX>10)))return;
      if(!_bootSettled){
        var expected=Math.min(_appliedY,maxY);
        if(cy>2&&Math.abs(cy-expected)>24){_userMoved=true;_bootSettled=true;}
        else return;
      }
      _lastY=cy;_lastX=cx;
      _lastRatioY=maxY>0?Math.min(1,Math.max(0,cy/maxY)):0;
      _lastHash=location.hash||"";
      _sendVS(false);
    },{passive:true,capture:true});
    _addW("hashchange",function(){
      if(!_visOk())return;
      _lastHash=location.hash||"";
      _sendVS(false);
    },{passive:true});
    var onVisOrResize=function(){
      if(!_visOk()){
        _wasHidden=true;
        _sendVS(true);
        return;
      }
      if(_pendingVS){
        var p=_pendingVS;_pendingVS=null;
        _rafVS(function(){_applyVS(p,true);_wasHidden=false;});
      }else if(_wasHidden){
        var cur=_getCurPos();
        if((cur.y<=2&&_lastY>10)||(cur.x<=2&&_lastX>10)){
          var snap={scrollY:_lastY,scrollX:_lastX,ratioY:_lastRatioY,hash:_lastHash};
          _applyVS(snap,true);
          _rafVS(function(){
            var cur2=_getCurPos();
            if((cur2.y<=2&&_lastY>10)||(cur2.x<=2&&_lastX>10))_applyVS(snap,true);
            _setT0(function(){_wasHidden=false;},60);
          });
        }else{
          _wasHidden=false;
        }
      }
    };
    document.addEventListener("visibilitychange",function(e){if(e&&e.isTrusted)onVisOrResize();});
    _addW("resize",function(e){if(e&&e.isTrusted)onVisOrResize();},{passive:true});
    _addW("pagehide",function(e){if(e&&e.isTrusted)_sendVS(true);});
    try{
      if(typeof IntersectionObserver==="function"){
        var _mountVisSentinel=function(){
          try{
            var de=document.documentElement;
            if(!de||document.getElementById("__rp_vis_sentinel__"))return;
            var s=document.createElement("rp-vis-sentinel");
            s.id="__rp_vis_sentinel__";
            s.setAttribute("aria-hidden","true");
            s.style.cssText="all:initial!important;position:fixed!important;top:0!important;left:0!important;width:1px!important;height:1px!important;display:block!important;pointer-events:none!important;opacity:0!important;z-index:-1!important;";
            de.appendChild(s);
            var io=new IntersectionObserver(function(entries){
              var vis=Boolean(entries&&entries[0]&&entries[0].isIntersecting);
              if(vis===_ioVisible)return;
              _ioVisible=vis;
              onVisOrResize();
            },{threshold:0});
            io.observe(s);
          }catch{}
        };
        if(document.readyState==="loading")document.addEventListener("DOMContentLoaded",_mountVisSentinel,{once:true});
        else _mountVisSentinel();
      }
    }catch{}
    if(_rt&&_post){
      _addW("message",function(ev){
        try{
          if(ev.source!==window.parent)return;
          var d=ev.data;
          if(!d||d.__rpReply!==_rt||d.type!=="restore-view-state"||!d.state)return;
          _applyVS(d.state,true);
          _rafVS(function(){
            var cur=_getCurPos();
            if(cur.y<=2&&(Number(d.state.scrollY)||0)>10)_applyVS(d.state,true);
          });
        }catch{}
      });
    }
    if(_initVS){
      var kick=function(){_rafVS(function(){_applyVS(_initVS,false);});};
      if(document.readyState==="loading")document.addEventListener("DOMContentLoaded",kick,{once:true});
      else kick();
      _addW("load",function(){
        kick();
        _setT0(function(){if(!_userMoved)_applyVS(_initVS,false);_setT0(function(){_bootSettled=true;},90);},220);
      },{once:true});
      _setT0(function(){_bootSettled=true;},1500);
    }
  })();
  /* Ctrl/Cmd + Wheel (and trackpad pinch) zoom bridge to parent viewer */
  (function initRpWheelZoom(){
    if(!_bt||!_post)return;
    var _acc=0,_last=0,_now=Date.now,_abs=Math.abs;
    _addW("wheel",function(e){
      if(!e||!e.isTrusted||e.defaultPrevented||(!e.ctrlKey&&!e.metaKey))return;
      var dy=Number(e.deltaY)||0;
      if(dy===0)return;
      e.preventDefault();
      var step=0;
      if(_abs(dy)>=40){_acc=0;step=dy<0?0.1:-0.1;}
      else{_acc+=dy;if(_abs(_acc)<25)return;step=_acc<0?0.08:-0.08;_acc=0;}
      var now=_now();
      if(now-_last<25)return;
      _last=now;
      try{_post({__rpBridge:_bt,type:"wheel-zoom",delta:step},"*");}catch{}
    },{passive:false});
  })();
  /* Space + Drag (and Space + Arrow keys) viewport panning inside interactive HTML iframe */
  (function initRpSpacePan(){
    var _remW=window.removeEventListener.bind(window),_addD=document.addEventListener.bind(document),_now=Date.now,_abs=Math.abs,_getCS=window.getComputedStyle.bind(window),_scrollTo=typeof window.scrollTo==="function"?window.scrollTo.bind(window):null;
    var _held=false,_drag=false,_moved=false,_lx=0,_ly=0,_sx=0,_sy=0,_elX=null,_elY=null,_suppressUntil=0,_styleDone=false,_pbFx=0,_pbFy=0;
    function _ensureStyle(){
      if(_styleDone)return;
      try{
        var head=document.head||document.documentElement;
        if(!head)return;
        var st=document.createElement("style");
        st.setAttribute("data-rp-pan-style","1");
        st.textContent='html[data-rp-pan="grab"],html[data-rp-pan="grab"] *{cursor:grab!important;user-select:none!important;-webkit-user-select:none!important;-webkit-user-drag:none!important;}html[data-rp-pan="grabbing"],html[data-rp-pan="grabbing"] *{cursor:grabbing!important;user-select:none!important;-webkit-user-select:none!important;-webkit-user-drag:none!important;}';
        head.appendChild(st);
        _styleDone=true;
      }catch{}
    }
    function _setAttr(v){
      try{
        var de=document.documentElement;
        if(!de)return;
        if(v){_ensureStyle();de.setAttribute("data-rp-pan",v);}
        else de.removeAttribute("data-rp-pan");
      }catch{}
    }
    function _deepActive(){
      var a=document.activeElement;
      try{while(a&&a.shadowRoot&&a.shadowRoot.activeElement&&a.shadowRoot.activeElement!==a)a=a.shadowRoot.activeElement;}catch{}
      return a;
    }
    function _isEdit(el){
      if(!el||el.nodeType!==1)return false;
      if(el.isContentEditable)return true;
      var t=el.tagName;
      if(t==="INPUT"||t==="SELECT"||t==="VIDEO"||t==="AUDIO")return true;
      if(t==="TEXTAREA")return !el.readOnly;
      try{return Boolean(el.closest&&el.closest("input,select,video,audio,[contenteditable=''],[contenteditable='true'],[contenteditable='plaintext-only']"));}catch{return false;}
    }
    function _findPair(x,y){
      var root=document.scrollingElement||document.documentElement||document.body;
      var elX=root,elY=root;
      try{
        var px=typeof x==="number"&&Number.isFinite(x)?x:(window.innerWidth||0)/2;
        var py=typeof y==="number"&&Number.isFinite(y)?y:(window.innerHeight||0)/2;
        if(px>0&&py>0&&document.elementFromPoint){
          var cur=document.elementFromPoint(px,py);
          while(cur&&cur.shadowRoot&&typeof cur.shadowRoot.elementFromPoint==="function"){
            var inner=cur.shadowRoot.elementFromPoint(px,py);
            if(!inner||inner===cur)break;
            cur=inner;
          }
          var fx=null,fy=null;
          while(cur&&cur.nodeType===1&&cur!==root&&cur!==document.documentElement){
            if(cur.id!=="__rp_hscroll_host__"){
              var cs=_getCS(cur);
              if(!fx&&cur.scrollWidth>cur.clientWidth+2&&/(?:auto|scroll|overlay)/.test(cs.overflowX||""))fx=cur;
              if(!fy&&cur.scrollHeight>cur.clientHeight+2&&/(?:auto|scroll|overlay)/.test(cs.overflowY||""))fy=cur;
              if(fx&&fy)break;
            }
            cur=cur.parentElement||(cur.getRootNode&&cur.getRootNode().host)||null;
          }
          if(fx)elX=fx;
          if(fy)elY=fy;
        }
      }catch{}
      return {x:elX,y:elY};
    }
    function _winScrollInstant(left,top){
      if(_scrollTo){try{_scrollTo({left:left,top:top,behavior:"instant"});return;}catch{try{_scrollTo(left,top);return;}catch{}}}
      var root=document.scrollingElement||document.documentElement;
      if(root){root.scrollLeft=left;root.scrollTop=top;}
    }
    function _scrollElInstant(el,left,top){
      try{if(typeof el.scrollTo==="function"){el.scrollTo({left:left,top:top,behavior:"instant"});return;}}catch{}
      el.scrollLeft=left;el.scrollTop=top;
    }
    function _panLocal(dx,dy,elX,elY){
      var root=document.scrollingElement||document.documentElement||document.body;
      var tx=elX||root,ty=elY||root,remX=dx,remY=dy;
      var inModal=false;
      try{inModal=Boolean((tx&&tx.closest&&tx.closest("dialog[open]"))||(ty&&ty.closest&&ty.closest("dialog[open]")));}catch{}
      try{
        if(dx!==0&&tx){
          var pl=tx===root?(window.scrollX||tx.scrollLeft||0):(tx.scrollLeft||0);
          if(tx===root){_winScrollInstant(pl-dx,window.scrollY||0);}else{_scrollElInstant(tx,pl-dx,tx.scrollTop||0);}
          var nl=tx===root?(window.scrollX||tx.scrollLeft||0):(tx.scrollLeft||0);
          remX=dx-(pl-nl);
          if(!inModal&&tx!==root&&_abs(remX)>0.5&&root){
            var rl=window.scrollX||root.scrollLeft||0;
            _winScrollInstant(rl-remX,window.scrollY||0);
            var nrl=window.scrollX||root.scrollLeft||0;
            remX=remX-(rl-nrl);
          }
        }
        if(dy!==0&&ty){
          var pt=ty===root?(window.scrollY||ty.scrollTop||0):(ty.scrollTop||0);
          if(ty===root){_winScrollInstant(window.scrollX||0,pt-dy);}else{_scrollElInstant(ty,ty.scrollLeft||0,pt-dy);}
          var nt=ty===root?(window.scrollY||ty.scrollTop||0):(ty.scrollTop||0);
          remY=dy-(pt-nt);
          if(!inModal&&ty!==root&&_abs(remY)>0.5&&root){
            var rt2=window.scrollY||root.scrollTop||0;
            _winScrollInstant(window.scrollX||0,rt2-remY);
            var nrt=window.scrollY||root.scrollTop||0;
            remY=remY-(rt2-nrt);
          }
        }
      }catch{}
      return inModal?{remX:0,remY:0}:{remX:remX,remY:remY};
    }
    function _stopDrag(){
      if(!_drag)return;
      _drag=false;
      _elX=null;_elY=null;
      _remW("pointermove",_onMove,true);
      _remW("pointerup",_onUp,true);
      _remW("pointercancel",_onUp,true);
      _setAttr(_held?"grab":"");
      if(_moved)_suppressUntil=_now()+140;
      _moved=false;
    }
    function _resetAll(){
      _held=false;
      _stopDrag();
      _setAttr("");
    }
    function _emitRem(r){
      if((_abs(r.remX)>0.5||_abs(r.remY)>0.5)&&_bt&&_post){
        try{_post({__rpBridge:_bt,type:"space-pan",dx:Math.max(-500,Math.min(500,r.remX)),dy:Math.max(-500,Math.min(500,r.remY))},"*");}catch{}
      }
    }
    function _onMove(e){
      if(!_drag||!e||!e.isTrusted)return;
      if((e.buttons&1)===0){_stopDrag();return;}
      e.preventDefault();
      e.stopPropagation();
      var dx=e.clientX-_lx,dy=e.clientY-_ly;
      _lx=e.clientX;_ly=e.clientY;
      if(dx===0&&dy===0)return;
      if(_abs(e.clientX-_sx)>2||_abs(e.clientY-_sy)>2)_moved=true;
      _emitRem(_panLocal(dx,dy,_elX,_elY));
    }
    function _onUp(){_stopDrag();}
    _addW("keydown",function(e){
      if(!e||!e.isTrusted||e.defaultPrevented)return;
      if(_held&&e.key==="Escape"){_resetAll();return;}
      if(e.ctrlKey||e.metaKey||e.altKey)return;
      if(e.code==="Space"||e.key===" "){
        var firstTarget=typeof e.composedPath==="function"?e.composedPath()[0]:e.target;
        if(_isEdit(firstTarget)||_isEdit(e.target)||_isEdit(_deepActive()))return;
        e.preventDefault();
        if(!_held){_held=true;_setAttr(_drag?"grabbing":"grab");}
        return;
      }
      if(_held&&(e.key==="ArrowUp"||e.key==="ArrowDown"||e.key==="ArrowLeft"||e.key==="ArrowRight")){
        e.preventDefault();
        e.stopPropagation();
        var dx=e.key==="ArrowLeft"?90:e.key==="ArrowRight"?-90:0;
        var dy=e.key==="ArrowUp"?90:e.key==="ArrowDown"?-90:0;
        var pair=_findPair(NaN,NaN);
        _emitRem(_panLocal(dx,dy,pair.x,pair.y));
      }
    },true);
    _addW("keyup",function(e){
      if(!e||!e.isTrusted)return;
      if(e.code==="Space"||e.key===" ")_resetAll();
    },true);
    _addW("blur",_resetAll);
    _addW("contextmenu",_resetAll,true);
    _addD("visibilitychange",function(){if(document.hidden)_resetAll();});
    _addW("pointerdown",function(e){
      if(!_held||!e||!e.isTrusted||e.button!==0||e.isPrimary===false)return;
      e.preventDefault();
      e.stopPropagation();
      var pair=_findPair(e.clientX,e.clientY);
      _elX=pair.x;_elY=pair.y;
      _sx=_lx=e.clientX;_sy=_ly=e.clientY;_moved=false;_drag=true;
      _setAttr("grabbing");
      _addW("pointermove",_onMove,true);
      _addW("pointerup",_onUp,true);
      _addW("pointercancel",_onUp,true);
    },true);
    _addD("click",function(e){
      if(_now()<_suppressUntil){_suppressUntil=0;e.preventDefault();e.stopPropagation();}
    },true);
    if(_rt&&_post){
      _addW("message",function(ev){
        try{
          if(ev.source!==window.parent)return;
          var d=ev.data;
          if(!d||d.__rpReply!==_rt||d.type!=="pan-by")return;
          var dx=Number(d.dx),dy=Number(d.dy);
          dx=Number.isFinite(dx)?Math.max(-2000,Math.min(2000,dx)):0;
          dy=Number.isFinite(dy)?Math.max(-2000,Math.min(2000,dy)):0;
          _pbFx+=dx;_pbFy+=dy;
          var ix=_pbFx>=0?Math.floor(_pbFx):Math.ceil(_pbFx);
          var iy=_pbFy>=0?Math.floor(_pbFy):Math.ceil(_pbFy);
          if(ix===0&&iy===0)return;
          _pbFx-=ix;_pbFy-=iy;
          var pair=_findPair(Number(d.clientX),Number(d.clientY));
          _panLocal(ix,iy,pair.x,pair.y);
        }catch{}
      });
    }
  })();})();<\\/script>`.replace(
    "<\\/script>",
    "</" + "script>"
  );
}

function findViewerCommentEnd(src, startIdx) {
  const end1 = src.indexOf("-->", startIdx);
  const end2 = src.indexOf("--!>", startIdx);
  if (end1 < 0 && end2 < 0) return src.length;
  if (end1 < 0) return end2 + 4;
  if (end2 < 0) return end1 + 3;
  return end1 < end2 ? end1 + 3 : end2 + 4;
}

// Zero-tokenizer fixed HTML5 preamble insertion (mirrors html-renderer.mjs):
// Only skips leading ASCII whitespace + optional exact simple `<!DOCTYPE html>`, guaranteeing CSP + <base> precede byte 0 of author markup!
function findViewerSafeHeadOffset(src) {
  const m = src.match(/^[\t\n\f\r ]*(?:<!doctype[\t\n\f\r ]+html[\t\n\f\r ]*>)?/i);
  return m ? m[0].length : 0;
}

// Tag-aware HTML head rewriter for user-opted-in interactive HTML: strips author <base> & <meta http-equiv="refresh"> and injects subresource-restricted CSP + opaque compat shim at verified HTML5 head offset
function injectInteractiveOpaqueShim(rawHtml, bridgeToken = "", replyToken = "", initialViewState = null) {
  const src = String(rawHtml || "");
  const inject =
    `<base href="about:srcdoc" />\n` +
    `<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data: blob:; media-src data: blob:; base-uri about:; form-action 'none'; connect-src 'none'; frame-src 'none'; object-src 'none';" />\n` +
    `${buildOpaqueInteractiveShim(bridgeToken, replyToken, initialViewState)}\n`;
  const RAW_OR_INERT_TAGS = new Set([
    "script",
    "style",
    "textarea",
    "title",
    "xmp",
    "template",
    "noscript",
    "iframe",
    "noembed",
    "noframes",
  ]);
  let out = "";
  let pos = 0;
  const len = src.length;

  while (pos < len) {
    const lt = src.indexOf("<", pos);
    if (lt < 0) {
      out += src.slice(pos);
      break;
    }
    if (lt > pos) out += src.slice(pos, lt);
    if (src.startsWith("<!--", lt)) {
      const nextPos = findViewerCommentEnd(src, lt + 4);
      out += src.slice(lt, nextPos);
      pos = nextPos;
      continue;
    }
    if (src.startsWith("<!", lt)) {
      const gt = src.indexOf(">", lt + 2);
      const nextPos = gt < 0 ? len : gt + 1;
      out += src.slice(lt, nextPos);
      pos = nextPos;
      continue;
    }
    let i = lt + 1;
    let quote = 0;
    while (i < len) {
      const ch = src.charCodeAt(i);
      if (quote) {
        if (ch === quote) quote = 0;
      } else if (ch === 34 || ch === 39) {
        quote = ch;
      } else if (ch === 62) {
        break;
      }
      i++;
    }
    const nextPos = i < len ? i + 1 : len;
    const tagText = src.slice(lt, nextPos);
    const nameMatch = tagText.match(/^<(\/?)([A-Za-z][A-Za-z0-9:-]*)(?=[\t\n\f\r />]|$)/);
    if (!nameMatch) {
      out += tagText;
      pos = nextPos;
      continue;
    }
    const isClose = nameMatch[1] === "/";
    const tagName = nameMatch[2].toLowerCase();
    if (tagName === "base") {
      pos = nextPos;
      continue;
    }
    if (
      !isClose &&
      tagName === "meta" &&
      /(?:^|[\t\n\f\r /])http-equiv\s*=\s*(?:["']?\s*refresh\b)/i.test(decodeMinimalViewerEntities(tagText))
    ) {
      pos = nextPos;
      continue;
    }
    out += tagText;
    pos = nextPos;
    if (!isClose && RAW_OR_INERT_TAGS.has(tagName) && !/\/>\s*$/.test(tagText)) {
      const closeRe = new RegExp(`</${tagName}[\\t\\n\\f\\r ]*>`, "ig");
      closeRe.lastIndex = pos;
      const m = closeRe.exec(src);
      const endRaw = m ? m.index + m[0].length : len;
      out += src.slice(pos, endRaw);
      pos = endRaw;
    }
  }

  const insertAt = findViewerSafeHeadOffset(out);
  return `${out.slice(0, insertAt)}\n${inject}${out.slice(insertAt)}`;
}

function ensureHtmlHud() {
  if (state.htmlHudHost) return;
  const host = document.createElement("div");
  host.id = "__rp_html_hud__";
  host.style.cssText =
    "position:fixed;top:0;left:0;width:0;height:0;z-index:2147483647;pointer-events:none;";
  const shadow = host.attachShadow({ mode: "open" });

  shadow.innerHTML = `
    <style>
      :host { all: initial; }
      .hud-wrap {
        position: fixed;
        top: 8px;
        right: 8px;
        max-width: calc(100vw - 16px);
        z-index: 2147483647;
        pointer-events: auto;
        font-family: "Segoe UI", "Microsoft YaHei", system-ui, sans-serif;
        font-size: 11.5px;
        display: flex;
        flex-direction: column;
        align-items: stretch;
        gap: 4px;
        padding: 4px 7px;
        border-radius: 999px;
        background: rgba(15, 23, 42, 0.86);
        border: 1px solid rgba(148, 163, 184, 0.32);
        backdrop-filter: blur(12px);
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.38);
        color: #f1f5f9;
        opacity: 0.82;
        transition: opacity 0.16s ease;
        user-select: none;
        box-sizing: border-box;
      }
      .hud-wrap:hover, .hud-wrap.pinned {
        opacity: 1;
      }
      .hud-wrap.collapsed {
        flex-direction: row;
        align-items: center;
        border-radius: 999px;
        padding: 2px 8px;
        opacity: 0.62;
      }
      .hud-wrap.collapsed:hover {
        opacity: 1;
      }
      .hud-row {
        display: flex;
        align-items: center;
        flex-wrap: wrap;
        gap: 4px;
        min-width: 0;
      }
      .hud-btn {
        height: 22px;
        padding: 0 7px;
        border-radius: 999px;
        border: 1px solid transparent;
        background: transparent;
        color: #cbd5e1;
        font-size: 11px;
        font-family: inherit;
        cursor: pointer;
        white-space: nowrap;
        display: inline-flex;
        align-items: center;
      }
      .hud-btn:hover {
        background: rgba(255, 255, 255, 0.12);
        color: #ffffff;
      }
      .hud-btn.active {
        background: #3b82f6;
        color: #ffffff;
      }
      .hud-sep {
        width: 1px;
        height: 12px;
        background: rgba(148, 163, 184, 0.3);
        margin: 0 1px;
      }
      .hud-info {
        font-size: 10.5px;
        color: #94a3b8;
        padding: 0 4px;
        white-space: nowrap;
      }
      .src-overlay {
        position: fixed;
        inset: 0;
        z-index: 2147483646;
        pointer-events: auto;
        background: #0f1117;
        color: #e5e7eb;
        display: flex;
        flex-direction: column;
        font-family: "Segoe UI", "Microsoft YaHei", system-ui, sans-serif;
      }
      .src-overlay.hidden {
        display: none;
      }
      .src-bar {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding: 8px 12px;
        background: #161922;
        border-bottom: 1px solid rgba(148, 163, 184, 0.2);
        font-size: 12px;
      }
      .src-actions {
        display: flex;
        gap: 6px;
        align-items: center;
      }
      .src-ta {
        flex: 1;
        width: 100%;
        border: none;
        outline: none;
        resize: none;
        padding: 14px 16px;
        background: #0f1117;
        color: #e5e7eb;
        font-family: "Cascadia Code", "Fira Code", Consolas, monospace;
        font-size: 12.5px;
        line-height: 1.55;
        box-sizing: border-box;
      }
      .hud-toast {
        position: fixed;
        bottom: 24px;
        left: 50%;
        transform: translateX(-50%);
        max-width: min(460px, calc(100vw - 24px));
        z-index: 2147483647;
        pointer-events: auto;
        display: flex;
        flex-wrap: wrap;
        align-items: center;
        gap: 8px;
        padding: 7px 12px;
        border-radius: 10px;
        background: rgba(15, 23, 42, 0.94);
        border: 1px solid rgba(148, 163, 184, 0.38);
        color: #f8fafc;
        font-family: "Segoe UI", "Microsoft YaHei", system-ui, sans-serif;
        font-size: 12px;
        box-shadow: 0 10px 28px rgba(0, 0, 0, 0.42);
      }
      .hud-toast.hidden {
        display: none;
      }
      .hud-fallback-ta {
        width: 100%;
        margin-top: 4px;
        padding: 6px 8px;
        border-radius: 6px;
        border: 1px solid rgba(148, 163, 184, 0.4);
        background: #0b1120;
        color: #e2e8f0;
        font-family: "Cascadia Code", Consolas, monospace;
        font-size: 11.5px;
        box-sizing: border-box;
      }
    </style>
    <div id="hudWrap" class="hud-wrap"></div>
    <div id="hudToast" class="hud-toast hidden" role="status" aria-live="polite"></div>
    <div id="srcOverlay" class="src-overlay hidden">
      <div class="src-bar">
        <span id="srcTitle">HTML 源码</span>
        <div class="src-actions">
          <button id="srcSave" class="hud-btn active" style="display:none;">保存并刷新</button>
          <button id="srcCopy" class="hud-btn">复制</button>
          <button id="srcClose" class="hud-btn active">返回渲染视图</button>
        </div>
      </div>
      <textarea id="srcTa" class="src-ta" spellcheck="false"></textarea>
    </div>
  `;

  // Mount on <html> (outside <body>) so user scripts touching document.body never remove it!
  document.documentElement.appendChild(host);
  state.htmlHudHost = host;
  state.htmlHudShadow = shadow;

  shadow.getElementById("srcClose")?.addEventListener("click", () => {
    state.htmlSourceOpen = false;
    shadow.getElementById("srcOverlay").classList.add("hidden");
    updateHtmlHud();
  });

  const srcTaEl = shadow.getElementById("srcTa");
  if (srcTaEl) {
    let hudSrcZoom = 1;
    const onHudSrcWheel = createCtrlWheelZoomHandler((step) => {
      hudSrcZoom = clampZoomStep(hudSrcZoom, step, 0.5, 2.5);
      srcTaEl.style.fontSize = hudSrcZoom === 1 ? "" : `${Math.round(11.5 * hudSrcZoom * 10) / 10}px`;
    });
    srcTaEl.addEventListener("wheel", onHudSrcWheel, { passive: false });
  }

  shadow.getElementById("srcCopy")?.addEventListener("click", async () => {
    const val = shadow.getElementById("srcTa").value;
    const ok = await copyTextReliably(val);
    showHtmlFeedbackToast(ok ? "源码已复制到剪贴板 ✓" : "复制失败，请手动 Ctrl+C");
  });

  shadow.getElementById("srcSave")?.addEventListener("click", async () => {
    const btn = shadow.getElementById("srcSave");
    const ta = shadow.getElementById("srcTa");
    const sessionUri = state.file?.resourceUri;
    const snapFileObj = { name: state.file?.name || "preview.html", resourceUri: sessionUri };
    const saveGen = state.loadGen;
    const saveRenderId = state.htmlRenderId;
    const saveContentVer = state.htmlContentVer;
    const snapshotText = ta.value;
    if (!sessionUri) return;
    try {
      btn.disabled = true;
      btn.textContent = "保存中...";
      const writeRes = await app.request(
        {
          method: "com.google.antigravity/resources/write",
          params: { uri: sessionUri, text: snapshotText },
        },
        PassthroughSchema
      );
      if (writeRes?.isError || writeRes?.error) {
        throw new Error(writeRes?.error?.message || "宿主写入返回错误");
      }
      // Re-verify directly via host readServerResource (zero reliance on write response shape!)
      const hostWriteVerified = await verifyHostWriteByReadback(sessionUri, snapshotText);
      const stillSameTab =
        state.file?.resourceUri === sessionUri &&
        state.loadGen === saveGen &&
        state.htmlContentVer === saveContentVer;
      if (stillSameTab) {
        // Atomic commit + Safe Static teardown: ALWAYS pair invalidateAndRecacheHtml with renderHtmlSafeStatic()
        // so even if htmlRenderId changed mid-readback (e.g. exit + re-enable interactive on the old version),
        // any running interactive iframe is torn down immediately and the new version renders in Safe Static!
        invalidateAndRecacheHtml(snapFileObj, snapshotText, saveGen, { hostWriteVerified });
        if (state.htmlRenderId === saveRenderId) {
          btn.disabled = false;
          btn.textContent = "保存并刷新";
          shadow.getElementById("srcOverlay")?.classList.add("hidden");
        }
        state.htmlSourceOpen = false;
        if (hostWriteVerified && state.settings?.defaultTrustHtmlInteractive !== false) {
          state.userExitedInteractiveForCurrentDoc = false;
          state.htmlInteractive = true;
          await mountNativeHtmlDocument(true);
          showHtmlFeedbackToast("已保存并刷新 ✓");
        } else {
          state.htmlStaticMode = "auto";
          state.htmlStaticZoom = "fit";
          renderHtmlSafeStatic();
          showNotice(
            hostWriteVerified
              ? "已保存修改并返回安全静态预览；如需对新版本启用交互，请重新点击右上角「信任并启用交互」。"
              : "已写入修改并返回安全静态预览（未能复核宿主读回，已锁定静态模式）。"
          );
        }
      } else {
        void syncSavedHtmlCrossTab(snapFileObj, snapshotText);
        return;
      }
    } catch (err) {
      if (state.file?.resourceUri !== sessionUri || state.loadGen !== saveGen || state.htmlRenderId !== saveRenderId) return;
      btn.disabled = false;
      btn.textContent = `保存失败: ${err?.message || err}`;
    }
  });
}

function stepInteractiveHtmlZoom(delta, { showToast = false, fromIframe = false } = {}) {
  const minZoom = computeHtmlTargetWidth() ? 0.1 : 0.25;
  const cur =
    typeof state.htmlInteractiveZoom === "number"
      ? state.htmlInteractiveZoom
      : virtualViewport?.scale || 1;
  const next = clampZoomStep(cur, delta, minZoom, 3.0);
  state.htmlInteractiveZoom = next;
  applyHtmlViewportMode();
  updateHtmlHud();
  scheduleSaveViewState(
    { htmlMode: state.htmlMode, zoomMode: "custom", zoom: next },
    { fromIframe }
  );
  if (showToast) {
    showHtmlFeedbackToast(`缩放 ${Math.round(next * 100)}%`, { durationMs: 900 });
  }
}

function updateHtmlHud() {
  if (!state.htmlHudShadow) return;
  const wrap = state.htmlHudShadow.getElementById("hudWrap");
  if (!wrap) return;

  const hasBack = state.localNavHistory.length > 0;
  if (state.htmlHudCollapsed) {
    wrap.className = "hud-wrap collapsed";
    const tag = virtualViewport
      ? virtualViewport.autoZoom
        ? `${Math.round(virtualViewport.scale * 100)}%`
        : `${virtualViewport.width} (${Math.round(virtualViewport.scale * 100)}%)`
      : "预览";
    wrap.innerHTML = `${hasBack ? `<button class="hud-btn" id="hudBack" title="返回上一个文件">← 返回</button>` : ""}<button class="hud-btn" id="hudExpand" title="展开视口缩放、源码与安全静态切换（支持 Ctrl+滚轮缩放）">${tag} ▾</button>`;
    state.htmlHudShadow.getElementById("hudBack")?.addEventListener("click", () => {
      void navigateBackLocalLink();
    });
    state.htmlHudShadow.getElementById("hudExpand")?.addEventListener("click", () => {
      state.htmlHudCollapsed = false;
      state.htmlHudUserCollapsed = false;
      updateHtmlHud();
    });
    return;
  }

  const m = state.htmlMode;
  const pct = virtualViewport ? `${Math.round(virtualViewport.scale * 100)}%` : "100%";
  const dim = virtualViewport
    ? virtualViewport.autoZoom
      ? `${pct}`
      : `${virtualViewport.width}×${virtualViewport.height} (${pct})`
    : `${getRealWindowWidth()}×${getRealWindowHeight()} (${pct})`;
  const hasVpZoom = Boolean(computeHtmlTargetWidth());
  const isFitZoom = state.htmlInteractiveZoom === "fit";
  const isOneToOne =
    (!hasVpZoom && (isFitZoom || Math.abs((Number(state.htmlInteractiveZoom) || 1) - 1) < 0.01)) ||
    (typeof state.htmlInteractiveZoom === "number" && Math.abs(state.htmlInteractiveZoom - 1) < 0.01);

  wrap.className = "hud-wrap";
  wrap.innerHTML = `
    <div class="hud-row">
      ${hasBack ? `<button class="hud-btn" id="hudBack" title="返回上一个文件">← 返回</button><span class="hud-sep"></span>` : ""}
      <button class="hud-btn ${m === "auto" || m === "native" ? "active" : ""}" data-m="auto" title="原生 1:1 自适应渲染（支持 Ctrl+滚轮缩放与宽表底部横向滚动条）">自适应</button>
      <button class="hud-btn ${m === "w1440" ? "active" : ""}" data-m="w1440" title="按 1440px 宽屏虚拟视口浏览（可切适应或 1:1 横向滚动）">1440</button>
      <button class="hud-btn ${m === "w1600" ? "active" : ""}" data-m="w1600" title="按 1600px 宽屏虚拟视口浏览">1600</button>
      <button class="hud-btn ${m === "w1920" ? "active" : ""}" data-m="w1920" title="按 1920px 全高清虚拟视口浏览">1920</button>
      <button class="hud-btn ${m === "mobile" ? "active" : ""}" data-m="mobile" title="390px 移动端视口">移动</button>
      <span class="hud-sep"></span>
      <button class="hud-btn" id="hudZoomOut" title="缩小 (Ctrl+滚轮下)">−</button>
      ${hasVpZoom ? `<button class="hud-btn ${isFitZoom ? "active" : ""}" id="hudZoomFit" title="按窗格宽度等比缩放">适应</button>` : ""}
      <button class="hud-btn ${isOneToOne ? "active" : ""}" id="hudZoom100" title="恢复 100% 原尺寸">${hasVpZoom ? "1:1" : "100%"}</button>
      <button class="hud-btn" id="hudZoomIn" title="放大 (Ctrl+滚轮上)">+</button>
      <span class="hud-sep"></span>
      <span class="hud-info">${dim}</span>
      <span class="hud-sep"></span>
      <button class="hud-btn ${state.htmlSourceOpen ? "active" : ""}" id="hudSrc">源码</button>
      <button class="hud-btn ${state.settings?.defaultTrustHtmlInteractive !== false ? "active" : ""}" id="hudDefaultTrust" title="切换本地 HTML 是否默认信任并启用隔离交互模式">默认交互: ${state.settings?.defaultTrustHtmlInteractive !== false ? "开" : "关"}</button>
      <button class="hud-btn" id="hudExitSafe" title="切换到 DOMPurify 安全静态视图">安全静态</button>
      <button class="hud-btn" id="hudCollapse" title="收起控制条">✕</button>
    </div>
  `;

  state.htmlHudShadow.getElementById("hudBack")?.addEventListener("click", () => {
    void navigateBackLocalLink();
  });
  wrap.querySelectorAll("[data-m]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.htmlMode = btn.dataset.m;
      state.htmlInteractiveZoom = "fit";
      scheduleSaveViewState({ htmlMode: state.htmlMode, zoomMode: "fit" });
      if (state.htmlMode === "auto") {
        recomputeAutoFit();
      } else {
        applyHtmlViewportMode();
        updateHtmlHud();
      }
    });
  });

  state.htmlHudShadow.getElementById("hudZoomOut")?.addEventListener("click", () => stepInteractiveHtmlZoom(-0.15));
  state.htmlHudShadow.getElementById("hudZoomIn")?.addEventListener("click", () => stepInteractiveHtmlZoom(0.15));
  state.htmlHudShadow.getElementById("hudZoomFit")?.addEventListener("click", () => {
    state.htmlInteractiveZoom = "fit";
    scheduleSaveViewState({ htmlMode: state.htmlMode, zoomMode: "fit" });
    applyHtmlViewportMode();
    updateHtmlHud();
  });
  state.htmlHudShadow.getElementById("hudZoom100")?.addEventListener("click", () => {
    state.htmlInteractiveZoom = hasVpZoom ? 1 : "fit";
    scheduleSaveViewState({
      htmlMode: state.htmlMode,
      zoomMode: hasVpZoom ? "custom" : "fit",
      ...(hasVpZoom ? { zoom: 1 } : {}),
    });
    applyHtmlViewportMode();
    updateHtmlHud();
  });

  state.htmlHudShadow.getElementById("hudSrc")?.addEventListener("click", () => {
    state.htmlSourceOpen = !state.htmlSourceOpen;
    if (state.htmlSourceOpen) resetSpacePan();
    const overlay = state.htmlHudShadow.getElementById("srcOverlay");
    const ta = state.htmlHudShadow.getElementById("srcTa");
    const saveBtn = state.htmlHudShadow.getElementById("srcSave");
    const title = state.htmlHudShadow.getElementById("srcTitle");
    if (state.htmlSourceOpen) {
      title.textContent = `${state.file?.name || "HTML"} — 源码${state.canWrite ? "（可编辑保存）" : "（只读）"}`;
      ta.value = state.rawText;
      ta.readOnly = !state.canWrite;
      saveBtn.style.display = state.canWrite ? "inline-flex" : "none";
      overlay.classList.remove("hidden");
    } else {
      overlay.classList.add("hidden");
    }
    updateHtmlHud();
  });

  state.htmlHudShadow.getElementById("hudDefaultTrust")?.addEventListener("click", () => {
    const cur = state.settings?.defaultTrustHtmlInteractive !== false;
    void persistDefaultTrustHtml(!cur);
  });

  state.htmlHudShadow.getElementById("hudExitSafe")?.addEventListener("click", () => {
    state.userInteractiveOptIn = null;
    state.userExitedInteractiveForCurrentDoc = true;
    state.htmlInteractive = false;
    teardownInteractiveHtml();
    renderHtmlSafeStatic();
  });

  state.htmlHudShadow.getElementById("hudCollapse")?.addEventListener("click", () => {
    state.htmlHudCollapsed = true;
    state.htmlHudUserCollapsed = true;
    updateHtmlHud();
  });
}

function computeHtmlTargetWidth() {
  const mode = state.htmlMode;
  if (mode === "native" || mode === "auto") return null;
  if (mode === "w1280") return 1280;
  if (mode === "w1440") return 1440;
  if (mode === "w1600") return 1600;
  if (mode === "w1920") return 1920;
  if (mode === "mobile") return 390;
  return null;
}

function recomputeAutoFit() {
  applyHtmlViewportMode();
  updateHtmlHud();
}

function applyHtmlViewportMode() {
  const stage = state.htmlStageHost;
  const sizer = state.htmlStageSizer;
  const iframe = state.htmlSandboxFrame;
  if (!stage || !sizer || !iframe) return;

  const realW = Math.max(240, stage.clientWidth || getRealWindowWidth());
  const fullStageH = Math.max(200, stage.offsetHeight || getRealWindowHeight());
  const clientH = Math.max(200, stage.clientHeight || fullStageH);
  const hScrollTaken = stage.offsetHeight - stage.clientHeight >= 6;
  const targetW = computeHtmlTargetWidth();

  let targetVp = null;
  if (targetW) {
    const isMobile = state.htmlMode === "mobile";
    const fitScale = Math.min(1, (isMobile ? Math.max(240, realW - 16) : realW) / targetW);
    const scale =
      typeof state.htmlInteractiveZoom === "number" && Number.isFinite(state.htmlInteractiveZoom)
        ? Math.min(3, Math.max(0.1, state.htmlInteractiveZoom))
        : fitScale;
    const willScrollX = Math.round(targetW * scale) > realW;
    const availH = willScrollX
      ? (hScrollTaken ? clientH : Math.max(200, clientH - 14))
      : fullStageH;
    const vh = isMobile
      ? Math.max(760, Math.round(availH / scale))
      : Math.max(200, Math.round(availH / scale));
    targetVp = { width: targetW, height: vh, scale, mobile: isMobile, autoZoom: false };
  } else if (
    typeof state.htmlInteractiveZoom === "number" &&
    Number.isFinite(state.htmlInteractiveZoom) &&
    Math.abs(state.htmlInteractiveZoom - 1) > 0.005
  ) {
    const scale = Math.min(3, Math.max(0.25, state.htmlInteractiveZoom));
    const vw = Math.max(240, Math.floor(realW / scale));
    const willScrollX = Math.floor(vw * scale) > realW;
    const availH = willScrollX
      ? (hScrollTaken ? clientH : Math.max(200, clientH - 14))
      : fullStageH;
    const vh = Math.max(200, Math.floor(availH / scale));
    targetVp = { width: vw, height: vh, scale, mobile: false, autoZoom: true };
  }

  virtualViewport = targetVp;

  if (targetVp) {
    const scaledW = targetVp.autoZoom ? Math.floor(targetVp.width * targetVp.scale) : Math.round(targetVp.width * targetVp.scale);
    const scaledH = targetVp.autoZoom ? Math.floor(targetVp.height * targetVp.scale) : Math.round(targetVp.height * targetVp.scale);
    const overflowsX = scaledW > realW;
    sizer.style.position = "relative";
    sizer.style.flexShrink = "0";
    sizer.style.overflow = "hidden";
    sizer.style.width = `${scaledW}px`;
    sizer.style.height = `${scaledH}px`;
    sizer.style.margin = overflowsX ? "0" : "0 auto";
    iframe.style.position = "absolute";
    iframe.style.top = "0";
    iframe.style.left = "0";
    iframe.style.width = `${targetVp.width}px`;
    iframe.style.height = `${targetVp.height}px`;
    iframe.style.transformOrigin = "top left";
    iframe.style.transform = `scale(${targetVp.scale})`;
    stage.style.overflow = "auto";
    stage.dataset.scaledSize = `${scaledW}x${scaledH}`;
  } else {
    sizer.style.position = "relative";
    sizer.style.flexShrink = "0";
    sizer.style.overflow = "hidden";
    sizer.style.width = "100%";
    sizer.style.height = "100%";
    sizer.style.margin = "0";
    iframe.style.position = "static";
    iframe.style.top = "";
    iframe.style.left = "";
    iframe.style.width = "100%";
    iframe.style.height = "100%";
    iframe.style.transform = "none";
    iframe.style.transformOrigin = "top left";
    stage.style.overflow = "hidden";
  }
}

// =========================================================================
// 1A. SAFE STATIC HTML VIEWER (Scriptless sandbox="" iframe + CSP + DOMPurify)
// =========================================================================

// Strict zero-network static HTML/SVG sanitizer for Safe Static mode:
// Preserves all SVG geometry/typography attributes (viewBox, x, y, width, height, x1/y1/x2/y2, cx/cy/r, d, points,
// font-size, text-anchor, etc.) while enforcing zero external/relative URIs via scoped `uponSanitizeAttribute` hook!
const STATIC_SAFE_RASTER_DATA_URI_RE = /^data:image\/(?:png|jpeg|jpg|gif|webp);base64,[A-Za-z0-9+/=\s]+$/i;
const STATIC_SAFE_FRAGMENT_RE = /^#[^\s\u0000-\u001f]*$/;
const STATIC_STRICT_SVG_ID_REF_RE = /^#[A-Za-z_][A-Za-z0-9_.:-]*$/;
const STATIC_BLOCKED_URI_ATTRS = new Set([
  "srcset",
  "poster",
  "action",
  "formaction",
  "data",
  "cite",
  "longdesc",
  "ping",
  "background",
  "profile",
  "codebase",
  "manifest",
  "usemap",
  "archive",
  "classid",
  "icon",
  "dynsrc",
  "lowsrc",
]);
const STATIC_SVG_URL_REF_ATTRS = new Set([
  "fill",
  "stroke",
  "filter",
  "clip-path",
  "mask",
  "marker-start",
  "marker-mid",
  "marker-end",
  "cursor",
  "shape-outside",
  "offset-path",
]);
const STATIC_FORBID_TAGS = [
  "script",
  "iframe",
  "object",
  "embed",
  "base",
  "meta",
  "form",
  "link",
  "noscript",
  "animate",
  "set",
  "animatemotion",
  "animatetransform",
  "mpath",
  "discard",
  "handler",
  "listener",
];
const STATIC_FORBID_ATTR = [
  "onerror",
  "onload",
  "onclick",
  "onmouseover",
  "onmouseenter",
  "onfocus",
  "onblur",
  "onchange",
  "onsubmit",
  "formaction",
  "srcdoc",
  "ping",
  "background",
  "dynsrc",
  "lowsrc",
  "xml:base",
];

function decodeAllViewerCssEscapes(str) {
  return String(str || "")
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/\\\r?\n/g, "")
    .replace(/\\([0-9a-fA-F]{1,6})[\t\n\f\r ]?/g, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/\\(.)/g, "$1");
}

function normalizeViewerCssControlEscapes(str) {
  return String(str || "")
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/\\\r?\n/g, "")
    .replace(/\\([0-9a-fA-F]{1,6})[\t\n\f\r ]?/g, (m, hex) => {
      const cp = parseInt(hex, 16);
      if (cp >= 0x20 && cp <= 0x7e && cp !== 0x22 && cp !== 0x27 && cp !== 0x5c) {
        return String.fromCharCode(cp);
      }
      return m;
    })
    .replace(/\\([A-Za-z0-9@()/:.#_-])/g, "$1");
}

function scanViewerBalancedCssParenEnd(src, openIdx) {
  let depth = 0;
  let quote = 0;
  for (let i = openIdx; i < src.length; i++) {
    const ch = src.charCodeAt(i);
    if (quote) {
      if (ch === 92 && i + 1 < src.length) {
        i++;
        continue;
      }
      if (ch === quote) quote = 0;
      continue;
    }
    if (ch === 34 || ch === 39) {
      quote = ch;
    } else if (ch === 40) {
      depth++;
    } else if (ch === 41) {
      depth--;
      if (depth === 0) return i;
    }
  }
  return -1;
}

function stripViewerBalancedCssFunction(css, fnNameRe, replacement) {
  let out = "";
  let pos = 0;
  fnNameRe.lastIndex = 0;
  let m;
  while ((m = fnNameRe.exec(css)) !== null) {
    const fnStart = m.index + (m[1] ? m[1].length : 0);
    const openIdx = m.index + m[0].length - 1;
    out += css.slice(pos, fnStart);
    const closeIdx = scanViewerBalancedCssParenEnd(css, openIdx);
    out += replacement;
    if (closeIdx < 0) {
      pos = css.length;
      break;
    }
    pos = closeIdx + 1;
    fnNameRe.lastIndex = pos;
  }
  out += css.slice(pos);
  return out;
}

function sanitizeViewerCssUrlFunctions(css, { allowRasterDataUri = true } = {}) {
  const urlRe = /(^|[^A-Za-z0-9_-])url\s*\(/gi;
  let out = "";
  let pos = 0;
  let m;
  while ((m = urlRe.exec(css)) !== null) {
    const fnStart = m.index + (m[1] ? m[1].length : 0);
    const openIdx = m.index + m[0].length - 1;
    out += css.slice(pos, fnStart);
    const closeIdx = scanViewerBalancedCssParenEnd(css, openIdx);
    if (closeIdx < 0) {
      out += "none";
      pos = css.length;
      break;
    }
    const rawInner = css.slice(openIdx + 1, closeIdx).trim();
    const unquoted =
      rawInner.length >= 2 &&
      ((rawInner.startsWith('"') && rawInner.endsWith('"')) ||
        (rawInner.startsWith("'") && rawInner.endsWith("'")))
        ? rawInner.slice(1, -1).trim()
        : rawInner;
    const decoded = decodeAllViewerCssEscapes(unquoted).trim();
    if (STATIC_STRICT_SVG_ID_REF_RE.test(unquoted) && STATIC_STRICT_SVG_ID_REF_RE.test(decoded)) {
      out += `url(${decoded})`;
    } else if (
      allowRasterDataUri &&
      STATIC_SAFE_RASTER_DATA_URI_RE.test(unquoted) &&
      STATIC_SAFE_RASTER_DATA_URI_RE.test(decoded)
    ) {
      out += `url("${decoded.replace(/\s+/g, "")}")`;
    } else {
      out += "none";
    }
    pos = closeIdx + 1;
    urlRe.lastIndex = pos;
  }
  out += css.slice(pos);
  return out;
}

function sanitizeViewerSvgUrlRefAttr(rawVal) {
  const norm = normalizeViewerCssControlEscapes(rawVal).trim();
  const urlRe = /(^|[^A-Za-z0-9_-])url\s*\(/gi;
  let out = "";
  let pos = 0;
  let m;
  while ((m = urlRe.exec(norm)) !== null) {
    const fnStart = m.index + (m[1] ? m[1].length : 0);
    const openIdx = m.index + m[0].length - 1;
    out += norm.slice(pos, fnStart);
    const closeIdx = scanViewerBalancedCssParenEnd(norm, openIdx);
    if (closeIdx < 0) return null;
    const rawInner = norm.slice(openIdx + 1, closeIdx).trim();
    const unquoted =
      rawInner.length >= 2 &&
      ((rawInner.startsWith('"') && rawInner.endsWith('"')) ||
        (rawInner.startsWith("'") && rawInner.endsWith("'")))
        ? rawInner.slice(1, -1).trim()
        : rawInner;
    const decoded = decodeAllViewerCssEscapes(unquoted).trim();
    if (!STATIC_STRICT_SVG_ID_REF_RE.test(unquoted) || !STATIC_STRICT_SVG_ID_REF_RE.test(decoded)) {
      return null;
    }
    out += `url(${decoded})`;
    pos = closeIdx + 1;
    urlRe.lastIndex = pos;
  }
  out += norm.slice(pos);
  return out;
}

function sanitizeCssForStatic(cssText) {
  if (!cssText) return "";
  let s = normalizeViewerCssControlEscapes(cssText);
  s = s
    .replace(/<\/style/gi, "<\\/style")
    .replace(/@import\b[^;{}]*(?:;|$)/gi, "")
    .replace(/@charset\b[^;{}]*(?:;|$)/gi, "")
    .replace(/behavior\s*:[^;{}]*;?/gi, "")
    .replace(/-moz-binding\s*:[^;{}]*;?/gi, "");
  s = stripViewerBalancedCssFunction(s, /(^|[^A-Za-z0-9_-])expression\s*\(/gi, "none");
  s = stripViewerBalancedCssFunction(s, /(^|[^A-Za-z0-9_-])(?:-webkit-)?image-set\s*\(/gi, "none");
  s = sanitizeViewerCssUrlFunctions(s, { allowRasterDataUri: true });
  return s.replace(/<\/style/gi, "<\\/style");
}

function buildSafeStaticHtmlDoc(rawHtml) {
  const attrHook = (currentNode, data) => {
    const rawName = String(data.attrName || "").toLowerCase();
    const localName = rawName.includes(":") ? rawName.split(":").pop() : rawName;
    const tagName = String(currentNode?.tagName || "").toLowerCase();
    const val = String(data.attrValue || "").trim();

    if (rawName === "xml:base" || localName === "base") {
      data.keepAttr = false;
      data.attrValue = "";
      return;
    }

    if (localName === "href") {
      if (tagName === "a" || tagName === "area") {
        if (!STATIC_SAFE_FRAGMENT_RE.test(val)) {
          data.keepAttr = false;
          data.attrValue = "";
          if (val) {
            try {
              currentNode.setAttribute("data-blocked-url", val);
              currentNode.setAttribute("title", "安全静态模式已禁用外链跳转");
            } catch {
              // ignore
            }
          }
        }
        return;
      }
      if (tagName === "image" || tagName === "feimage") {
        if (!STATIC_SAFE_RASTER_DATA_URI_RE.test(val)) {
          data.keepAttr = false;
          data.attrValue = "";
        }
        return;
      }
      if (!STATIC_STRICT_SVG_ID_REF_RE.test(val)) {
        data.keepAttr = false;
        data.attrValue = "";
      }
      return;
    }

    if (localName === "src") {
      if (tagName === "img" && STATIC_SAFE_RASTER_DATA_URI_RE.test(val)) {
        return;
      }
      data.keepAttr = false;
      data.attrValue = "";
      return;
    }

    if (STATIC_BLOCKED_URI_ATTRS.has(localName)) {
      data.keepAttr = false;
      data.attrValue = "";
      return;
    }

    if (rawName === "style") {
      data.attrValue = sanitizeCssForStatic(val);
      return;
    }

    if (STATIC_SVG_URL_REF_ATTRS.has(localName)) {
      const norm = normalizeViewerCssControlEscapes(val);
      if (/(?:^|[^A-Za-z0-9_-])url\s*\(/i.test(norm)) {
        const safeRef = sanitizeViewerSvgUrlRefAttr(val);
        if (safeRef === null) {
          data.keepAttr = false;
          data.attrValue = "";
        } else {
          data.attrValue = safeRef;
        }
      }
    }
  };

  // Single-pass inert sanitization via DOMPurify (WHOLE_DOCUMENT + RETURN_DOM — ZERO raw pre-sanitization DOMParser!)
  let cleanRoot;
  DOMPurify.addHook("uponSanitizeAttribute", attrHook);
  try {
    cleanRoot = DOMPurify.sanitize(String(rawHtml || ""), {
      WHOLE_DOCUMENT: true,
      RETURN_DOM: true,
      ADD_TAGS: ["style"],
      FORBID_TAGS: STATIC_FORBID_TAGS,
      FORBID_ATTR: STATIC_FORBID_ATTR,
    });
  } finally {
    DOMPurify.removeHook("uponSanitizeAttribute", attrHook);
  }

  let combinedCss = "";
  cleanRoot.querySelectorAll("style").forEach((st) => {
    combinedCss += `\n${sanitizeCssForStatic(st.textContent || "")}\n`;
    st.remove();
  });

  const bodyEl = cleanRoot.querySelector("body") || cleanRoot;
  const XLINK_NS = "http://www.w3.org/1999/xlink";
  bodyEl.querySelectorAll("a, area").forEach((a) => {
    const href = (a.getAttribute("href") || a.getAttributeNS(XLINK_NS, "href") || a.getAttribute("xlink:href") || "").trim();
    a.removeAttribute("target");
    if (!href) return;
    if (!STATIC_SAFE_FRAGMENT_RE.test(href)) {
      // Zero-network safe-static guarantee: neutralize HTML href AND SVG xlink:href (only #fragment stays navigable)
      a.removeAttribute("href");
      a.removeAttribute("xlink:href");
      a.removeAttributeNS(XLINK_NS, "href");
      a.setAttribute("data-blocked-url", href);
      a.setAttribute("title", "安全静态模式已禁用外链跳转");
    }
  });

  const isPresentation = isFullViewportAppHtml(rawHtml);
  if (!isPresentation) {
    markSafeStaticTableWrappers(bodyEl, combinedCss);
  }

  const safeStyle = combinedCss.replace(/<\/style/gi, "<\\/style");
  const safeOverflowGuardTag = isPresentation
    ? ""
    : `\n  <style data-rp-overflow-guard="1">
    :root:root { overflow-x: auto !important; }
    :root:root > body { overflow-x: visible !important; }
    [data-rp-table-flow="1"] { overflow-x: visible !important; overflow-y: visible !important; }
    :where([data-rp-table-flow="1"] > table) { position: relative; z-index: 1; background: inherit; }
    :where([data-rp-table-scroll="1"]) { max-height: min(72vh, 560px); }
    [data-rp-table-scroll="1"] { overflow: auto !important; }
    html::-webkit-scrollbar, [data-rp-table-scroll="1"]::-webkit-scrollbar { height: 11px; width: 11px; }
    html::-webkit-scrollbar-track, [data-rp-table-scroll="1"]::-webkit-scrollbar-track { background: rgba(148, 163, 184, 0.16); }
    html::-webkit-scrollbar-thumb, [data-rp-table-scroll="1"]::-webkit-scrollbar-thumb { background: rgba(100, 116, 139, 0.6); border-radius: 6px; border: 2px solid transparent; background-clip: content-box; }
    html::-webkit-scrollbar-thumb:hover, [data-rp-table-scroll="1"]::-webkit-scrollbar-thumb:hover { background: rgba(71, 85, 105, 0.85); }
  </style>`;
  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <base href="about:srcdoc" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:; base-uri about:; form-action 'none'; connect-src 'none'; frame-src 'none'; object-src 'none';" />
  <style>
    html, body { margin: 0; padding: 0; min-height: 100%; background: #ffffff; color: #111827; box-sizing: border-box; }
    img, svg, video { max-width: 100%; }
    ${safeStyle}
  </style>${safeOverflowGuardTag}
</head>
<body>${bodyEl.innerHTML}</body>
</html>`;
}

function teardownInteractiveHtml() {
  state.htmlRenderId++;
  state.activeViewCapture = null;
  state.activeViewRestore = null;
  if (!state.htmlMounted && !state.htmlStageHost && !state.htmlHudHost) return;
  state.htmlMounted = false;
  virtualViewport = null;

  if (state.htmlResizeHandler) {
    nativeWinRemEvt("resize", state.htmlResizeHandler);
    state.htmlResizeHandler = null;
  }
  if (state.htmlBridgeMsgHandler) {
    nativeWinRemEvt("message", state.htmlBridgeMsgHandler);
    state.htmlBridgeMsgHandler = null;
  }
  if (state.htmlStageHost && state.htmlStageScrollHandler) {
    state.htmlStageHost.removeEventListener("scroll", state.htmlStageScrollHandler);
    state.htmlStageScrollHandler = null;
  }
  if (state.htmlStageHost && state.htmlStageWheelHandler) {
    state.htmlStageHost.removeEventListener("wheel", state.htmlStageWheelHandler);
    state.htmlStageWheelHandler = null;
  }
  if (typeof state.htmlStagePanDispose === "function") {
    try {
      state.htmlStagePanDispose();
    } catch {
      // ignore
    }
    state.htmlStagePanDispose = null;
  }
  clearTimeout(state.htmlHudToastTimer);
  state.htmlHudToastTimer = null;
  state.htmlBridgeToken = "";
  state.htmlReplyToken = "";

  // Destroying the sandboxed iframe immediately terminates all document timers, WebGL contexts, and listeners!
  if (state.htmlSandboxFrame) {
    try {
      state.htmlSandboxFrame.srcdoc = "";
    } catch {
      // ignore
    }
    state.htmlSandboxFrame.remove();
    state.htmlSandboxFrame = null;
  }
  if (state.htmlStageHost) {
    state.htmlStageHost.remove();
    state.htmlStageHost = null;
  }
  state.htmlStageSizer = null;
  if (state.htmlHudHost) {
    state.htmlHudHost.remove();
    state.htmlHudHost = null;
    state.htmlHudShadow = null;
  }
  state.htmlSourceOpen = false;

  if (els.root) {
    els.root.classList.remove("rp-hidden");
  }
  applyTheme(app.getHostContext());
}

function renderHtmlSafeStatic() {
  teardownInteractiveHtml();
  const renderId = ++state.htmlRenderId;
  clearMount();
  hideLoading();

  const hasScripts = /<script\b/i.test(state.rawText || "");
  const m = state.htmlStaticMode;
  const hasStaticZoom = m === "w1440" || m === "mobile";
  const showStaticZoom = m !== "source";
  const isStaticFit = state.htmlStaticZoom === "fit";
  const isStaticOneToOne =
    (!hasStaticZoom && (isStaticFit || Math.abs((Number(state.htmlStaticZoom) || 1) - 1) < 0.01)) ||
    (typeof state.htmlStaticZoom === "number" && Math.abs(state.htmlStaticZoom - 1) < 0.01);

  const canOptInInteractive = isCurrentLoadHostVerified(state.file, state.loadGen, state.htmlContentVer);
  els.controls.innerHTML = `
    <div class="rp-group">
      <span class="rp-safe-pill" title="已通过无脚本沙箱 iframe + CSP + DOMPurify 彻底禁止脚本执行">安全静态</span>
      <button class="rp-btn ${m === "auto" ? "active" : ""}" data-sm="auto" title="自适应宽度并保留宽表底部横向滚动条">自适应</button>
      <button class="rp-btn ${m === "w1440" ? "active" : ""}" data-sm="w1440" title="按 1440px 桌面宽度预览（可切适应或 1:1 横向滚动）">1440</button>
      <button class="rp-btn ${m === "mobile" ? "active" : ""}" data-sm="mobile">移动</button>
      <button class="rp-btn ${m === "source" ? "active" : ""}" data-sm="source">源码</button>
      ${
        showStaticZoom
          ? `<button class="rp-btn" id="rpStaticZoomOut" title="缩小 (Ctrl+滚轮下)">−</button>
      ${hasStaticZoom ? `<button class="rp-btn ${isStaticFit ? "active" : ""}" id="rpStaticZoomFit" title="按窗格宽度等比缩放">适应</button>` : ""}
      <button class="rp-btn ${isStaticOneToOne ? "active" : ""}" id="rpStaticZoom100" title="恢复 100% 原尺寸">${hasStaticZoom ? "1:1" : "100%"}</button>
      <button class="rp-btn" id="rpStaticZoomIn" title="放大 (Ctrl+滚轮上)">+</button>
      <span class="rp-label" id="rpStaticZoomPct"></span>`
          : ""
      }
    </div>
    <div class="rp-spacer"></div>
    <div class="rp-group">
      ${
        canOptInInteractive
          ? `<button class="rp-btn warn" id="rpTrustInteractive" title="在异源沙箱（sandbox='allow-scripts'）中启用交互：禁止同源宿主访问、表单、弹窗、下载及子资源/Fetch 请求，支持安全的 http/https 外链与一键复制">信任并启用交互</button>
      <button class="rp-btn ${state.settings?.defaultTrustHtmlInteractive !== false ? "active" : ""}" id="rpDefaultTrustToggle" title="切换本地 HTML 打开时是否默认信任并自动启用交互模式">默认交互: ${state.settings?.defaultTrustHtmlInteractive !== false ? "开" : "关"}</button>`
          : ""
      }
      <button class="rp-btn" id="rpOpenSidecar" title="推送至 Sidecar 侧边栏独立沙箱预览">隔离沙箱打开</button>
    </div>
  `;

  els.controls.querySelectorAll("[data-sm]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.htmlStaticMode = btn.dataset.sm;
      state.htmlStaticZoom = "fit";
      if (state.htmlStaticMode !== "source") {
        scheduleSaveViewState({ htmlMode: state.htmlStaticMode, zoomMode: "fit" });
      }
      renderHtmlSafeStatic();
    });
  });

  document.getElementById("rpTrustInteractive")?.addEventListener("click", (e) => {
    if (!e.isTrusted) return;
    if (!state.file?.resourceUri || !isCurrentLoadHostVerified(state.file, state.loadGen, state.htmlContentVer)) return;
    state.userExitedInteractiveForCurrentDoc = false;
    state.userInteractiveOptIn = {
      uri: state.file.resourceUri,
      gen: state.loadGen,
      contentVer: state.htmlContentVer,
    };
    state.htmlInteractive = true;
    showNotice("");
    mountNativeHtmlDocument(false);
  });

  document.getElementById("rpDefaultTrustToggle")?.addEventListener("click", (e) => {
    if (!e.isTrusted) return;
    const cur = state.settings?.defaultTrustHtmlInteractive !== false;
    void persistDefaultTrustHtml(!cur);
  });

  document.getElementById("rpOpenSidecar")?.addEventListener("click", async () => {
    const btn = document.getElementById("rpOpenSidecar");
    if (!state.file) return;
    // Capture immutable click snapshot BEFORE any await so switching tabs can never push the wrong file!
    const clickGen = state.loadGen;
    const clickContentVer = state.htmlContentVer;
    const snapFile = { name: state.file.name || "preview.html", resourceUri: state.file.resourceUri };
    const snapText = state.rawText;
    const snapBytes = getRawBytes();
    const snapBlobPromise = state.sessionBlobPromise;
    const snapBlobKey = state.sessionBlobKey;
    try {
      if (btn) {
        btn.disabled = true;
        btn.textContent = "推送中...";
      }
      let payload;
      if (snapBytes && snapBytes.length > 450 * 1024) {
        let blobKey = snapBlobKey;
        if (!blobKey) {
          if (snapBlobPromise) {
            blobKey = await snapBlobPromise;
          } else {
            // Obtain a fresh server fenceToken before uploading fallback large HTML (register first if local-picked://)
            let inv = await callTool("app_session_tabs", {
              action: "invalidate_blob",
              resourceUri: snapFile.resourceUri,
            });
            applySessionSnapshot(inv, { reconcile: false });
            let fencedGen = typeof inv?.contentGen === "string" && inv.contentGen ? inv.contentGen : null;
            if (!fencedGen) {
              const reg = await callTool("app_session_tabs", {
                action: "register",
                resourceUri: snapFile.resourceUri,
                name: snapFile.name || "preview.html",
              });
              applySessionSnapshot(reg, { reconcile: false });
              fencedGen = typeof reg?.contentGen === "string" && reg.contentGen ? reg.contentGen : null;
            }
            blobKey = fencedGen
              ? await cacheTabBlobSafely(snapFile, { text: snapText }, clickGen, clickContentVer, {
                  expectedContentGen: fencedGen,
                })
              : null;
          }
        }
        if (
          state.loadGen !== clickGen ||
          state.htmlContentVer !== clickContentVer ||
          state.file?.resourceUri !== snapFile.resourceUri
        ) {
          return;
        }
        if (!blobKey) {
          throw new Error(
            `大文件缓存未就绪或超出 50 MiB（${formatByteCount(MAX_MCP_APP_BYTES)} 字节）限制，请直接在侧边栏「File Preview」面板中选择本地文件打开。`
          );
        }
        payload = {
          filename: snapFile.name,
          blobKey,
        };
      } else {
        payload = {
          filename: snapFile.name,
          base64: uint8ArrayToBase64(snapBytes || new TextEncoder().encode(snapText || "")),
        };
      }
      if (
        state.loadGen !== clickGen ||
        state.htmlContentVer !== clickContentVer ||
        state.file?.resourceUri !== snapFile.resourceUri
      ) {
        return;
      }
      await callTool("app_open_in_sidecar", payload);
      if (state.loadGen !== clickGen || state.file?.resourceUri !== snapFile.resourceUri) return;
      showNotice("已推送至 Rich File Preview 侧边栏异源隔离沙箱（打开侧边栏面板即可交互预览）。");
      if (btn) btn.textContent = "已推送侧边栏";
    } catch (err) {
      if (state.loadGen !== clickGen) return;
      showNotice(`推送至侧边栏失败：${err?.message || err}`);
      if (btn) {
        btn.disabled = false;
        btn.textContent = "隔离沙箱打开";
      }
    }
  });

  if (hasScripts && m !== "source") {
    showNotice("安全静态预览已通过无脚本沙箱彻底拦截内嵌脚本；若需动态交互，点击右上角「信任并启用交互」或「隔离沙箱打开」。");
  }

  if (m === "source") {
    const wrap = document.createElement("div");
    wrap.className = "rp-source-wrap";
    const bar = document.createElement("div");
    bar.style.cssText =
      "display:flex;align-items:center;justify-content:space-between;padding:6px 10px;border-bottom:1px solid var(--rp-border);background:var(--rp-surface);";
    bar.innerHTML = `
      <span class="rp-label">${escapeHtml(state.file?.name || "HTML")} — 源码${state.canWrite ? "（可编辑保存）" : "（只读）"}</span>
      <div class="rp-group">
        ${state.canWrite ? `<button class="rp-btn active" id="rpStaticSave">保存并刷新</button>` : ""}
        <button class="rp-btn" id="rpStaticCopy">复制</button>
      </div>
    `;
    const ta = document.createElement("textarea");
    ta.className = "rp-source-editor";
    ta.spellcheck = false;
    ta.readOnly = !state.canWrite;
    ta.value = state.rawText || "";
    wrap.appendChild(bar);
    wrap.appendChild(ta);
    els.mount.appendChild(wrap);

    let staticSrcZoom = 1;
    const onStaticSrcWheel = createCtrlWheelZoomHandler((step) => {
      staticSrcZoom = clampZoomStep(staticSrcZoom, step, 0.5, 2.5);
      ta.style.fontSize = staticSrcZoom === 1 ? "" : `${Math.round(13 * staticSrcZoom * 10) / 10}px`;
    });
    ta.addEventListener("wheel", onStaticSrcWheel, { passive: false });
    const disposeSrcPan = attachSpacePan(ta);
    state.cleanup = () => {
      disposeSrcPan();
      ta.removeEventListener("wheel", onStaticSrcWheel);
    };

    document.getElementById("rpStaticCopy")?.addEventListener("click", async () => {
      const ok = await copyTextReliably(ta.value);
      showNotice(ok ? "源码已复制到剪贴板 ✓" : "复制失败，请手动 Ctrl+C");
    });
    document.getElementById("rpStaticSave")?.addEventListener("click", async () => {
      const saveBtn = document.getElementById("rpStaticSave");
      const sessionUri = state.file?.resourceUri;
      const snapFileObj = { name: state.file?.name || "preview.html", resourceUri: sessionUri };
      const saveGen = state.loadGen;
      const saveRenderId = renderId;
      const saveContentVer = state.htmlContentVer;
      const snapshotText = ta.value;
      if (!sessionUri) return;
      try {
        saveBtn.disabled = true;
        saveBtn.textContent = "保存中...";
        const writeRes = await app.request(
          {
            method: "com.google.antigravity/resources/write",
            params: { uri: sessionUri, text: snapshotText },
          },
          PassthroughSchema
        );
        if (writeRes?.isError || writeRes?.error) {
          throw new Error(writeRes?.error?.message || "宿主写入返回错误");
        }
        // Re-verify directly via host readServerResource (zero reliance on write response shape!)
        const hostWriteVerified = await verifyHostWriteByReadback(sessionUri, snapshotText);
        const stillSameTab =
          state.file?.resourceUri === sessionUri &&
          state.loadGen === saveGen &&
          state.htmlContentVer === saveContentVer;
        if (stillSameTab) {
          // Atomic commit + Safe Static teardown: never skip renderHtmlSafeStatic() on htmlRenderId drift!
          invalidateAndRecacheHtml(snapFileObj, snapshotText, saveGen, { hostWriteVerified });
          state.htmlSourceOpen = false;
          state.htmlStaticMode = "auto";
          state.htmlStaticZoom = "fit";
          renderHtmlSafeStatic();
          showNotice(
            hostWriteVerified
              ? "已保存修改并返回安全静态预览；如需对新版本启用交互，请重新点击右上角「信任并启用交互」。"
              : "已写入修改并返回安全静态预览（未能复核宿主读回，已锁定静态模式）。"
          );
        } else {
          void syncSavedHtmlCrossTab(snapFileObj, snapshotText);
          return;
        }
      } catch (err) {
        if (state.file?.resourceUri !== sessionUri || state.loadGen !== saveGen || state.htmlRenderId !== saveRenderId) return;
        saveBtn.disabled = false;
        saveBtn.textContent = `保存失败: ${err?.message || err}`;
      }
    });
    return;
  }

  // Render sanitized static document inside a strictly scriptless sandbox="" iframe (zero JS execution possible)
  const outer = document.createElement("div");
  outer.className = "rp-html-outer" + (m === "auto" ? " fill-mode" : "");
  const sizer = document.createElement("div");
  sizer.className = "rp-html-sizer";
  const frame = document.createElement("iframe");
  frame.className = "rp-html-frame";
  frame.setAttribute("sandbox", "");
  frame.setAttribute("referrerpolicy", "no-referrer");
  frame.style.border = "none";
  frame.srcdoc = buildSafeStaticHtmlDoc(state.rawText || "");

  sizer.appendChild(frame);
  outer.appendChild(sizer);
  els.mount.appendChild(outer);

  let lastScale = 1;
  const syncStaticZoomButtons = () => {
    const pctEl = document.getElementById("rpStaticZoomPct");
    if (pctEl) pctEl.textContent = `${Math.round(lastScale * 100)}%`;
    document.getElementById("rpStaticZoomFit")?.classList.toggle("active", state.htmlStaticZoom === "fit");
    document
      .getElementById("rpStaticZoom100")
      ?.classList.toggle(
        "active",
        (!hasStaticZoom && (state.htmlStaticZoom === "fit" || Math.abs((Number(state.htmlStaticZoom) || 1) - 1) < 0.01)) ||
          (typeof state.htmlStaticZoom === "number" && Math.abs(state.htmlStaticZoom - 1) < 0.01)
      );
  };

  const applyStaticScale = () => {
    if (m === "auto") {
      const customScale =
        typeof state.htmlStaticZoom === "number" &&
        Number.isFinite(state.htmlStaticZoom) &&
        Math.abs(state.htmlStaticZoom - 1) > 0.005
          ? Math.min(3, Math.max(0.25, state.htmlStaticZoom))
          : 1;
      lastScale = customScale;
      outer.classList.toggle("fill-zoomed", customScale !== 1);
      if (customScale === 1) {
        sizer.style.width = "100%";
        sizer.style.height = "100%";
        sizer.style.margin = "0";
        frame.style.position = "static";
        frame.style.width = "100%";
        frame.style.height = "100%";
        frame.style.transform = "none";
        syncStaticZoomButtons();
        return;
      }
      const availW = Math.max(240, outer.clientWidth);
      const fullH = Math.max(200, outer.offsetHeight);
      const availH = Math.max(200, outer.clientHeight);
      const hScrollTaken = outer.offsetHeight - outer.clientHeight >= 6;
      const vw = Math.max(240, Math.floor(availW / customScale));
      const scaledW = Math.floor(vw * customScale);
      const overflowsX = scaledW > availW;
      const effAvailH = overflowsX ? (hScrollTaken ? availH : Math.max(200, availH - 14)) : fullH;
      const vh = Math.max(200, Math.floor(effAvailH / customScale));
      const scaledH = Math.floor(vh * customScale);
      sizer.style.width = `${scaledW}px`;
      sizer.style.height = `${scaledH}px`;
      sizer.style.margin = "0";
      frame.style.position = "absolute";
      frame.style.top = "0";
      frame.style.left = "0";
      frame.style.width = `${vw}px`;
      frame.style.height = `${vh}px`;
      frame.style.transform = `scale(${customScale})`;
      syncStaticZoomButtons();
      return;
    }
    const availW = Math.max(240, outer.clientWidth - 16);
    const fullH = Math.max(200, outer.offsetHeight - 16);
    const availH = Math.max(200, outer.clientHeight - 16);
    const hScrollTaken = outer.offsetHeight - outer.clientHeight >= 6;
    const vw = m === "mobile" ? 390 : 1440;
    const fitScale = Math.min(1, availW / vw);
    const scale =
      typeof state.htmlStaticZoom === "number" && Number.isFinite(state.htmlStaticZoom)
        ? Math.min(3, Math.max(0.1, state.htmlStaticZoom))
        : fitScale;
    lastScale = scale;
    const scaledW = Math.round(vw * scale);
    const overflowsX = scaledW > availW;
    const effAvailH = overflowsX
      ? (hScrollTaken ? availH : Math.max(200, availH - 14))
      : fullH;
    const vh = m === "mobile" ? Math.max(844, Math.round(effAvailH / scale)) : Math.max(720, Math.round(effAvailH / scale));
    const scaledH = Math.round(vh * scale);

    sizer.style.width = `${scaledW}px`;
    sizer.style.height = `${scaledH}px`;
    sizer.style.margin = overflowsX ? "8px" : "8px auto";
    frame.style.position = "absolute";
    frame.style.top = "0";
    frame.style.left = "0";
    frame.style.width = `${vw}px`;
    frame.style.height = `${vh}px`;
    frame.style.transform = `scale(${scale})`;
    syncStaticZoomButtons();
  };

  const stepStaticZoom = (delta) => {
    const cur = typeof state.htmlStaticZoom === "number" ? state.htmlStaticZoom : lastScale;
    state.htmlStaticZoom = clampZoomStep(cur, delta, hasStaticZoom ? 0.1 : 0.25, 3.0);
    scheduleSaveViewState({ htmlMode: state.htmlStaticMode, zoomMode: "custom", zoom: state.htmlStaticZoom });
    applyStaticScale();
  };
  document.getElementById("rpStaticZoomOut")?.addEventListener("click", () => stepStaticZoom(-0.15));
  document.getElementById("rpStaticZoomIn")?.addEventListener("click", () => stepStaticZoom(0.15));
  document.getElementById("rpStaticZoomFit")?.addEventListener("click", () => {
    state.htmlStaticZoom = "fit";
    scheduleSaveViewState({ htmlMode: state.htmlStaticMode, zoomMode: "fit" });
    applyStaticScale();
  });
  document.getElementById("rpStaticZoom100")?.addEventListener("click", () => {
    state.htmlStaticZoom = hasStaticZoom ? 1 : "fit";
    scheduleSaveViewState({
      htmlMode: state.htmlStaticMode,
      zoomMode: hasStaticZoom ? "custom" : "fit",
      ...(hasStaticZoom ? { zoom: 1 } : {}),
    });
    applyStaticScale();
  });
  const onStaticWheel = createCtrlWheelZoomHandler((step) => stepStaticZoom(step));
  outer.addEventListener("wheel", onStaticWheel, { passive: false });
  // While Ctrl/Meta or Space is held over the scriptless sandbox="" iframe, temporarily pass pointer-events through
  // so wheel zoom and Space+drag pan reach outer natively without ever relaxing sandbox=""!
  // Self-heals on keyup, blur, contextmenu, visibilitychange, and any non-modifier pointer/wheel event.
  let staticModPass = false;
  let staticSpacePass = false;
  const syncStaticPass = () => {
    frame.style.pointerEvents = staticModPass || staticSpacePass ? "none" : "";
  };
  const onStaticModDown = (e) => {
    if (e.key === "Control" || e.key === "Meta" || e.ctrlKey || e.metaKey) {
      staticModPass = true;
      syncStaticPass();
    }
  };
  const onStaticModUp = (e) => {
    if (!e.ctrlKey && !e.metaKey) {
      staticModPass = false;
      syncStaticPass();
    }
  };
  const onStaticModReset = () => {
    staticModPass = false;
    syncStaticPass();
  };
  const onStaticVisReset = () => {
    if (document.hidden) {
      staticModPass = false;
      syncStaticPass();
    }
  };
  const onStaticModHeal = (e) => {
    if (!e.ctrlKey && !e.metaKey && staticModPass) {
      staticModPass = false;
      syncStaticPass();
    }
  };
  nativeWinAddEvt("keydown", onStaticModDown, true);
  nativeWinAddEvt("keyup", onStaticModUp, true);
  nativeWinAddEvt("blur", onStaticModReset);
  nativeWinAddEvt("contextmenu", onStaticModReset, true);
  nativeDocAddEvt("visibilitychange", onStaticVisReset);
  outer.addEventListener("pointerdown", onStaticModHeal, { passive: true });
  outer.addEventListener("pointermove", onStaticModHeal, { passive: true });
  outer.addEventListener("wheel", onStaticModHeal, { passive: true });
  const disposeStaticPan = attachSpacePan(outer, {
    onToggle: (active) => {
      staticSpacePass = Boolean(active);
      syncStaticPass();
    },
  });

  const onOuterScroll = () => {
    if (document.hidden || outer.clientHeight <= 40 || outer.clientWidth <= 40) return;
    scheduleSaveViewState({
      outerScrollTop: Math.max(0, Math.round(outer.scrollTop || 0)),
      outerScrollLeft: Math.max(0, Math.round(outer.scrollLeft || 0)),
      htmlMode: state.htmlStaticMode,
      zoomMode: state.htmlStaticZoom === "fit" ? "fit" : "custom",
      zoom: typeof state.htmlStaticZoom === "number" ? state.htmlStaticZoom : undefined,
    });
  };
  outer.addEventListener("scroll", onOuterScroll, { passive: true });
  const restoreStaticOuter = () => {
    const vs = state.liveViewState || state.savedViewState;
    if (!vs) return;
    if (Number(vs.outerScrollTop) > 0) outer.scrollTop = Number(vs.outerScrollTop);
    if (Number(vs.outerScrollLeft) > 0) outer.scrollLeft = Number(vs.outerScrollLeft);
  };
  state.activeViewCapture = () => {
    if (outer.clientHeight <= 40 || outer.clientWidth <= 40) return;
    state.liveViewState = {
      ...(state.liveViewState || {}),
      outerScrollTop: Math.max(0, Math.round(outer.scrollTop || 0)),
      outerScrollLeft: Math.max(0, Math.round(outer.scrollLeft || 0)),
      htmlMode: state.htmlStaticMode,
      zoomMode: state.htmlStaticZoom === "fit" ? "fit" : "custom",
      ...(typeof state.htmlStaticZoom === "number" ? { zoom: state.htmlStaticZoom } : {}),
    };
  };
  state.activeViewRestore = restoreStaticOuter;

  applyStaticScale();
  requestAnimationFrame(restoreStaticOuter);
  const ro = new ResizeObserver(applyStaticScale);
  ro.observe(outer);
  state.cleanup = () => {
    disposeStaticPan();
    outer.removeEventListener("scroll", onOuterScroll);
    outer.removeEventListener("wheel", onStaticWheel);
    outer.removeEventListener("pointerdown", onStaticModHeal);
    outer.removeEventListener("pointermove", onStaticModHeal);
    outer.removeEventListener("wheel", onStaticModHeal);
    nativeWinRemEvt("keydown", onStaticModDown, true);
    nativeWinRemEvt("keyup", onStaticModUp, true);
    nativeWinRemEvt("blur", onStaticModReset);
    nativeWinRemEvt("contextmenu", onStaticModReset, true);
    nativeDocRemEvt("visibilitychange", onStaticVisReset);
    ro.disconnect();
    try {
      frame.srcdoc = "";
    } catch {
      // ignore
    }
  };
}

// =========================================================================
// 1B. INTERACTIVE HTML VIEWER (Opaque Sandboxed iframe — Isolated from MCP Bridge!)
// =========================================================================

async function mountNativeHtmlDocument(isReload = false) {
  // Interactive execution ALWAYS requires host-verified local read AND either defaultTrustHtmlInteractive !== false
  // (without manual downgrade for this tab) or explicit per-document user click opt-in!
  if (!canEnterInteractiveHtml(state.file, state.loadGen, state.htmlContentVer)) {
    state.htmlInteractive = false;
    renderHtmlSafeStatic();
    return;
  }
  const myGen = state.loadGen;
  const myContentVer = state.htmlContentVer;
  state.htmlRenderId++;
  state.htmlMounted = true;
  hideLoading();

  // Tear down any previous Safe Static mount/listeners/ResizeObserver before hiding viewer shell!
  clearMount();

  // Keep viewer shell intact in DOM (hidden) — NEVER execute untrusted document scripts in the viewer's own window!
  if (els.root) {
    els.root.classList.add("rp-hidden");
  }

  // Destroy any previous interactive iframe immediately so old timers/listeners/WebGL terminate cleanly
  if (state.htmlBridgeMsgHandler) {
    nativeWinRemEvt("message", state.htmlBridgeMsgHandler);
    state.htmlBridgeMsgHandler = null;
  }
  if (state.htmlSandboxFrame) {
    try {
      state.htmlSandboxFrame.srcdoc = "";
    } catch {
      // ignore
    }
    state.htmlSandboxFrame.remove();
    state.htmlSandboxFrame = null;
  }

  if (!state.htmlStageHost || !state.htmlStageHost.isConnected) {
    const stage = document.createElement("div");
    stage.id = "rp-interactive-stage";
    stage.style.cssText =
      "position:fixed;inset:0;width:100vw;height:100vh;background:#0b1020;overflow:hidden;z-index:1;display:flex;align-items:flex-start;justify-content:flex-start;";
    document.body.appendChild(stage);
    state.htmlStageHost = stage;
  } else {
    state.htmlStageHost.innerHTML = "";
  }

  const sizer = document.createElement("div");
  sizer.id = "rp-interactive-sizer";
  sizer.style.cssText = "position:relative;flex-shrink:0;overflow:hidden;width:100%;height:100%;background:#ffffff;";
  state.htmlStageHost.appendChild(sizer);
  state.htmlStageSizer = sizer;

  const bridgeToken = generateBridgeToken();
  const replyToken = generateBridgeToken();
  state.htmlBridgeToken = bridgeToken;
  state.htmlReplyToken = replyToken;

  // Minimal opaque sandbox iframe: ONLY allow-scripts (NEVER allow-same-origin; blocks top-level navigation,
  // forms, popups, modals, and downloads; CSP restricts subresources/Fetch). Validated http/https links &
  // user-gesture clipboard writes are bridged cleanly through the one-way nonce-authenticated parent handler!
  const iframe = document.createElement("iframe");
  iframe.className = "rp-html-sandbox-frame";
  iframe.setAttribute("sandbox", "allow-scripts");
  iframe.setAttribute("allow", "clipboard-write");
  iframe.setAttribute("referrerpolicy", "no-referrer");
  iframe.style.cssText = "display:block;border:none;width:100%;height:100%;background:#ffffff;";
  iframe.addEventListener("load", () => {
    if (myGen !== state.loadGen || !state.htmlMounted) return;
    try {
      iframe.focus();
    } catch {
      // ignore
    }
  });
  sizer.appendChild(iframe);
  state.htmlSandboxFrame = iframe;

  const onBridgeMessage = (ev) => {
    if (!state.htmlMounted || state.htmlSandboxFrame !== iframe) return;
    if (!iframe.contentWindow || ev.source !== iframe.contentWindow) return;
    const d = ev.data;
    if (!d || typeof d !== "object" || d.__rpBridge !== bridgeToken) return;

    // Telemetry-only reading-position updates (strictly nonce-authenticated, allowed on blur/pagehide/visibilitychange!)
    if (d.type === "view-state") {
      const sy = Number(d.scrollY);
      const sx = Number(d.scrollX);
      const ry = Number(d.ratioY);
      const hash = typeof d.hash === "string" && /^#[^\s\u0000-\u001f\u007f]{1,240}$/.test(d.hash) ? d.hash : "";
      scheduleSaveViewState(
        {
          scrollY: Number.isFinite(sy) ? Math.min(5_000_000, Math.max(0, Math.round(sy))) : 0,
          scrollX: Number.isFinite(sx) ? Math.min(5_000_000, Math.max(0, Math.round(sx))) : 0,
          ratioY: Number.isFinite(ry) ? Math.min(1, Math.max(0, Number(ry.toFixed(4)))) : 0,
          hash,
          htmlMode: state.htmlMode,
          zoomMode: state.htmlInteractiveZoom === "fit" ? "fit" : "custom",
          zoom: typeof state.htmlInteractiveZoom === "number" ? state.htmlInteractiveZoom : undefined,
        },
        { immediate: Boolean(d.immediate), fromIframe: true }
      );
      return;
    }

    // Ctrl/Cmd + wheel zoom forwarded from verified interactive HTML iframe (does not require prior focus click!)
    if (d.type === "wheel-zoom") {
      if (document.hidden || state.htmlSourceOpen) return;
      const rawDelta = Number(d.delta);
      if (!Number.isFinite(rawDelta) || rawDelta === 0) return;
      const now = performance.now();
      if (state.lastBridgeZoomAt > 0 && now - state.lastBridgeZoomAt < 25) return;
      state.lastBridgeZoomAt = now;
      const clampedDelta = Math.max(-0.25, Math.min(0.25, rawDelta));
      stepInteractiveHtmlZoom(clampedDelta, { showToast: true, fromIframe: true });
      return;
    }

    // Space + Drag / Arrow outer-stage pan overflow forwarded from verified interactive HTML iframe
    if (d.type === "space-pan") {
      if (document.hidden || state.htmlSourceOpen || !state.htmlStageHost) return;
      const rawDx = Number(d.dx);
      const rawDy = Number(d.dy);
      const dx = Number.isFinite(rawDx) ? Math.max(-500, Math.min(500, rawDx)) : 0;
      const dy = Number.isFinite(rawDy) ? Math.max(-500, Math.min(500, rawDy)) : 0;
      if (dx === 0 && dy === 0) return;
      const scale = virtualViewport?.scale || 1;
      state.htmlStageHost.scrollLeft -= dx * scale;
      state.htmlStageHost.scrollTop -= dy * scale;
      return;
    }

    const isIframeFocused = document.activeElement === iframe;
    const parentUserActive = !navigator.userActivation || Boolean(navigator.userActivation.isActive);

    if (d.type === "clipboard-notify" && d.ok) {
      if (!isIframeFocused || !d.userActivated || !parentUserActive) return;
      const now = performance.now();
      if (state.lastBridgeNotifyAt > 0 && now - state.lastBridgeNotifyAt < 300) return;
      state.lastBridgeNotifyAt = now;
      showHtmlFeedbackToast("已复制到剪贴板 ✓");
      return;
    }

    if (d.type === "clipboard-write") {
      const id = typeof d.id === "string" ? d.id : "";
      const text = typeof d.text === "string" ? d.text : "";
      const reply = (ok, error = "") => {
        try {
          if (state.htmlSandboxFrame === iframe && iframe.contentWindow) {
            // Strictly use separate replyToken — NEVER echo write-only bridgeToken back into the iframe!
            iframe.contentWindow.postMessage({ __rpReply: replyToken, type: "clipboard-result", id, ok, error }, "*");
          }
        } catch {
          // ignore
        }
      };
      if (!isIframeFocused || !d.userActivated || !parentUserActive) {
        reply(false, "需要用户主动点击才能写入剪贴板。");
        return;
      }
      if (!text || text.length > 1024 * 1024 || new TextEncoder().encode(text).length > 1024 * 1024) {
        reply(false, "复制文本为空或超出 1 MiB 限制。");
        return;
      }
      const now = performance.now();
      if (state.lastBridgeClipboardAt > 0 && now - state.lastBridgeClipboardAt < 150) {
        reply(false, "操作过于频繁");
        return;
      }
      state.lastBridgeClipboardAt = now;
      void (async () => {
        const ok = await copyTextReliably(text, { allowServerFallback: true });
        reply(ok, ok ? "" : "剪贴板写入受限");
        if (ok) {
          showHtmlFeedbackToast("已复制到剪贴板 ✓");
        } else {
          showHtmlFeedbackToast("未能直接写入剪贴板，请按 Ctrl+C 复制：", { fallbackText: text });
        }
      })();
      return;
    }

    if (d.type === "open-link") {
      if (!isIframeFocused || !d.userActivated || !parentUserActive) return;
      const now = performance.now();
      if (state.lastBridgeOpenUrlAt > 0 && now - state.lastBridgeOpenUrlAt < 300) return;
      const safeUrl = parseSafeExternalHttpUrl(d.url);
      if (!safeUrl) return;
      state.lastBridgeOpenUrlAt = now;
      void (async () => {
        const ok = await openExternalLinkReliably(safeUrl);
        if (ok) {
          showHtmlFeedbackToast("已在浏览器中打开外部链接 ↗");
        } else {
          showHtmlFeedbackToast("宿主限制了直接跳转，可复制链接后在浏览器打开：", { fallbackUrl: safeUrl });
        }
      })();
      return;
    }

    if (d.type === "open-local-link") {
      if (!isIframeFocused || !d.userActivated || !parentUserActive) return;
      const now = performance.now();
      if (state.lastBridgeOpenUrlAt > 0 && now - state.lastBridgeOpenUrlAt < 300) return;
      const rawHref = typeof d.href === "string" ? d.href.trim() : "";
      if (!rawHref || rawHref.length > 2048) return;
      state.lastBridgeOpenUrlAt = now;
      void openLocalLinkReliably(rawHref, myGen, myContentVer);
    }
  };
  state.htmlBridgeMsgHandler = onBridgeMessage;
  nativeWinAddEvt("message", onBridgeMessage);

  ensureHtmlHud();
  applyHtmlViewportMode();
  updateHtmlHud();

  const initVS =
    state.liveViewState && Object.keys(state.liveViewState).length > 0
      ? { ...state.liveViewState }
      : state.savedViewState
      ? { ...state.savedViewState }
      : null;

  const stage = state.htmlStageHost;
  if (stage) {
    if (state.htmlStageScrollHandler) {
      stage.removeEventListener("scroll", state.htmlStageScrollHandler);
    }
    const onStageScroll = () => {
      if (document.hidden || !state.htmlMounted || stage.clientHeight <= 40 || stage.clientWidth <= 40) return;
      scheduleSaveViewState({
        outerScrollTop: Math.max(0, Math.round(stage.scrollTop || 0)),
        outerScrollLeft: Math.max(0, Math.round(stage.scrollLeft || 0)),
        htmlMode: state.htmlMode,
        zoomMode: state.htmlInteractiveZoom === "fit" ? "fit" : "custom",
        zoom: typeof state.htmlInteractiveZoom === "number" ? state.htmlInteractiveZoom : undefined,
      });
    };
    state.htmlStageScrollHandler = onStageScroll;
    stage.addEventListener("scroll", onStageScroll, { passive: true });
    if (state.htmlStageWheelHandler) {
      stage.removeEventListener("wheel", state.htmlStageWheelHandler);
    }
    const onStageWheel = createCtrlWheelZoomHandler((step) => {
      if (!state.htmlMounted) return;
      stepInteractiveHtmlZoom(step, { showToast: true });
    });
    state.htmlStageWheelHandler = onStageWheel;
    stage.addEventListener("wheel", onStageWheel, { passive: false });
    if (typeof state.htmlStagePanDispose === "function") {
      try {
        state.htmlStagePanDispose();
      } catch {
        // ignore
      }
      state.htmlStagePanDispose = null;
    }
    state.htmlStagePanDispose = attachSpacePan(stage, {
      isActive: () => Boolean(state.htmlMounted && !state.htmlSourceOpen),
      onToggle: (active) => {
        if (state.htmlSandboxFrame === iframe) {
          iframe.style.pointerEvents = active ? "none" : "";
        }
      },
      onPan: (dx, dy, meta) => {
        const prevL = stage.scrollLeft;
        const prevT = stage.scrollTop;
        stage.scrollLeft = prevL - dx;
        stage.scrollTop = prevT - dy;
        const remX = dx - (prevL - stage.scrollLeft);
        const remY = dy - (prevT - stage.scrollTop);
        if ((Math.abs(remX) > 0.5 || Math.abs(remY) > 0.5) && state.htmlSandboxFrame === iframe && iframe.contentWindow && replyToken) {
          const scale = Math.max(0.1, virtualViewport?.scale || 1);
          const rect = iframe.getBoundingClientRect();
          const innerX = meta && Number.isFinite(meta.clientX) ? (meta.clientX - rect.left) / scale : undefined;
          const innerY = meta && Number.isFinite(meta.clientY) ? (meta.clientY - rect.top) / scale : undefined;
          try {
            iframe.contentWindow.postMessage(
              { __rpReply: replyToken, type: "pan-by", dx: remX / scale, dy: remY / scale, clientX: innerX, clientY: innerY },
              "*"
            );
          } catch {
            // ignore
          }
        }
      },
    });
    if (initVS && (Number(initVS.outerScrollTop) > 0 || Number(initVS.outerScrollLeft) > 0)) {
      requestAnimationFrame(() => {
        if (myGen !== state.loadGen || !state.htmlMounted) return;
        if (Number(initVS.outerScrollTop) > 0) stage.scrollTop = Number(initVS.outerScrollTop);
        if (Number(initVS.outerScrollLeft) > 0) stage.scrollLeft = Number(initVS.outerScrollLeft);
      });
    }
  }

  state.activeViewCapture = () => {
    if (!state.htmlMounted) return;
    const patch = {
      htmlMode: state.htmlMode,
      zoomMode: state.htmlInteractiveZoom === "fit" ? "fit" : "custom",
      ...(typeof state.htmlInteractiveZoom === "number" ? { zoom: state.htmlInteractiveZoom } : {}),
    };
    if (stage && stage.clientHeight > 40 && stage.clientWidth > 40) {
      patch.outerScrollTop = Math.max(0, Math.round(stage.scrollTop || 0));
      patch.outerScrollLeft = Math.max(0, Math.round(stage.scrollLeft || 0));
    }
    state.liveViewState = { ...(state.liveViewState || {}), ...patch };
  };
  state.activeViewRestore = () => {
    if (!state.htmlMounted) return;
    const vs = state.liveViewState || state.savedViewState;
    if (!vs) return;
    if (stage) {
      if (Number(vs.outerScrollTop) > 0) stage.scrollTop = Number(vs.outerScrollTop);
      if (Number(vs.outerScrollLeft) > 0) stage.scrollLeft = Number(vs.outerScrollLeft);
    }
    if (state.htmlSandboxFrame === iframe && iframe.contentWindow && (Number(vs.scrollY) > 0 || Number(vs.scrollX) > 0 || Number(vs.ratioY) > 0 || vs.hash)) {
      try {
        iframe.contentWindow.postMessage(
          {
            __rpReply: replyToken,
            type: "restore-view-state",
            state: {
              scrollY: Number(vs.scrollY) || 0,
              scrollX: Number(vs.scrollX) || 0,
              ratioY: Number(vs.ratioY) || 0,
              hash: typeof vs.hash === "string" ? vs.hash : "",
            },
          },
          "*"
        );
      } catch {
        // ignore
      }
    }
  };

  if (myGen !== state.loadGen || !state.htmlMounted) return;
  iframe.srcdoc = injectInteractiveOpaqueShim(state.rawText || "", bridgeToken, replyToken, initVS);

  // Register a single deduplicated host resize listener (cleaned up on teardown)
  if (!state.htmlResizeHandler) {
    let resizeTimer = null;
    state.htmlResizeHandler = () => {
      if (!state.htmlMounted) return;
      clearTimeout(resizeTimer);
      resizeTimer = setTimeout(() => {
        if (!state.htmlMounted) return;
        applyHtmlViewportMode();
        updateHtmlHud();
      }, 60);
    };
    nativeWinAddEvt("resize", state.htmlResizeHandler);
  }
}

// =========================================================================
// 2. PPT / PPTX Viewer (Office COM + Pure-JS OOXML Fallback)
// =========================================================================

async function fetchChunkedBinary(cacheKey, totalBytes, chunkSize = 524288, myGen = state.loadGen) {
  if (!Number.isInteger(totalBytes) || totalBytes <= 0) {
    throw new Error("无效的分块文件大小。");
  }
  const full = new Uint8Array(totalBytes);
  let offset = 0;
  while (offset < totalBytes) {
    if (myGen !== state.loadGen) return null;
    const ch = await callTool("app_get_pdf_chunk", {
      cacheKey,
      offset,
      length: Math.min(chunkSize, totalBytes - offset),
    });
    if (myGen !== state.loadGen) return null;
    const part = base64ToUint8Array(ch.base64 || "");
    if (part.length === 0) {
      throw new Error(`分块读取提前终止（已读取 ${offset} / ${totalBytes} 字节）。`);
    }
    if (offset + part.length > totalBytes) {
      throw new Error("分块数据越界。");
    }
    full.set(part, offset);
    offset += part.length;
  }
  if (offset !== totalBytes) {
    throw new Error(`文件数据不完整（${offset} / ${totalBytes} 字节）。`);
  }
  return full;
}

async function ensureServerBlobKeyForLargeFile() {
  if (state.serverBackedBlobKey) {
    return state.serverBackedBlobKey;
  }
  const bytes = getRawBytes();
  if (bytes.length > MAX_MCP_APP_BYTES) {
    throw new Error(formatOverLimitMessage(bytes.length, MAX_MCP_APP_BYTES));
  }
  if (bytes.length > 420 * 1024 && state.sessionBlobPromise) {
    try {
      await state.sessionBlobPromise;
    } catch {
      // ignore and fall back to inline base64
    }
  }
  return state.sessionBlobKey || null;
}

async function renderPptFlow(mode = "auto", myGen = ++state.loadGen) {
  state.pptMode = mode;
  showLoading(mode === "fast" ? "正在极速解析 PPTX..." : "正在渲染幻灯片（首次转换会自动缓存）...");
  try {
    const sharedKey = state.pptBlobKey || (await ensureServerBlobKeyForLargeFile());
    if (myGen !== state.loadGen) return;
    const data = await callTool("app_render_ppt_bytes", {
      filename: state.file.name,
      resourceUri: state.file.resourceUri,
      base64: sharedKey ? undefined : getRawBase64(),
      cacheKey: sharedKey || undefined,
      mode,
    });
    if (myGen !== state.loadGen) return;
    if (data.blobKey) state.pptBlobKey = data.blobKey;
    showNotice(data.fallbackNotice || "");
    hideLoading();

    if (data.kind === "pdf-chunked") {
      await fetchAndRenderChunkedPdf(data, "ppt", myGen);
      return;
    }
    mountPptPlayer(data, myGen);
  } catch (err) {
    if (myGen !== state.loadGen) return;
    showError(err?.message || String(err));
  }
}

function mountPptPlayer(data, myGen = state.loadGen) {
  clearMount();
  if (myGen !== state.loadGen) return;
  const slides = data.slides || [];
  const total = slides.length;
  if (total === 0) {
    showError("未在演示文稿中找到任何幻灯片。");
    return;
  }
  if (state.pptSlideIdx >= total) state.pptSlideIdx = total - 1;
  if (state.pptSlideIdx < 0) state.pptSlideIdx = 0;

  state.pptSlideCache.clear();
  const isOffice = data.kind === "ppt-images";
  if (isOffice && data.firstSlideDataUri) state.pptSlideCache.set(1, data.firstSlideDataUri);
  if (!isOffice && data.firstSlideHtml) state.pptSlideCache.set(1, data.firstSlideHtml);

  const baseW = data.width || 1280;
  const baseH = data.height || 720;

  const layout = document.createElement("div");
  layout.className = "rp-ppt-layout";
  const main = document.createElement("div");
  main.className = "rp-ppt-main";
  const thumbs = document.createElement("div");
  thumbs.className = "rp-ppt-thumbs" + (state.pptShowThumbs ? "" : " rp-hidden");
  const stage = document.createElement("div");
  stage.className = "rp-ppt-stage";
  const frame = document.createElement("div");
  frame.className = "rp-ppt-frame";
  stage.appendChild(frame);
  const notes = document.createElement("div");
  notes.className = "rp-ppt-notes" + (state.pptShowNotes ? "" : " rp-hidden");

  main.appendChild(thumbs);
  main.appendChild(stage);
  layout.appendChild(main);
  layout.appendChild(notes);
  els.mount.appendChild(layout);

  async function fetchSlide(index) {
    if (state.pptSlideCache.has(index)) return state.pptSlideCache.get(index);
    const res = await callTool("app_get_ppt_slide", { cacheKey: data.cacheKey, index });
    if (myGen !== state.loadGen) return null;
    let val;
    if (isOffice && res.chunked && res.blobKey) {
      const bytes = await fetchChunkedBinary(res.blobKey, res.totalBytes, res.chunkSize || 524288, myGen);
      if (!bytes) return null;
      const objUrl = URL.createObjectURL(new Blob([bytes], { type: res.mime || "image/png" }));
      state.objectUrls.push(objUrl);
      val = objUrl;
    } else {
      val = isOffice ? res.dataUri : res.html;
    }
    state.pptSlideCache.set(index, val);
    return val;
  }

  function computeFit() {
    const availW = Math.max(180, stage.clientWidth - 24);
    const availH = Math.max(120, stage.clientHeight - 24);
    return Math.min(availW / baseW, availH / baseH);
  }

  function updateScale() {
    const s = state.pptZoom === "fit" ? computeFit() : state.pptZoom;
    frame.style.width = `${Math.max(160, Math.round(baseW * s))}px`;
    frame.style.height = `${Math.max(90, Math.round(baseH * s))}px`;
    const scaler = frame.querySelector(".rp-ooxml-scaler");
    if (scaler) scaler.style.transform = `scale(${s})`;
  }

  function savePptViewState(immediate = false) {
    scheduleSaveViewState(
      {
        slideIdx: state.pptSlideIdx,
        zoomMode: state.pptZoom === "fit" ? "fit" : "custom",
        zoom: typeof state.pptZoom === "number" ? state.pptZoom : undefined,
        pptShowThumbs: Boolean(state.pptShowThumbs),
        pptShowNotes: Boolean(state.pptShowNotes),
      },
      { immediate }
    );
  }

  function renderControls() {
    const cur = state.pptSlideIdx + 1;
    els.controls.innerHTML = `
      <div class="rp-group">
        <button class="rp-btn" id="pPrev" ${cur <= 1 ? "disabled" : ""}>◀</button>
        <input class="rp-input rp-num" id="pJump" type="number" min="1" max="${total}" value="${cur}" />
        <span class="rp-label">/ ${total}</span>
        <button class="rp-btn" id="pNext" ${cur >= total ? "disabled" : ""}>▶</button>
      </div>
      <div class="rp-group">
        <button class="rp-btn ${state.pptZoom === "fit" ? "active" : ""}" id="pFit">适应</button>
        <button class="rp-btn" id="pOut">-</button>
        <button class="rp-btn" id="pIn">+</button>
      </div>
      <div class="rp-group">
        <button class="rp-btn ${state.pptShowThumbs ? "active" : ""}" id="pThumbs">缩略图</button>
        <button class="rp-btn ${state.pptShowNotes ? "active" : ""}" id="pNotes">备注</button>
      </div>
      <div class="rp-spacer"></div>
      <div class="rp-group">
        <span class="rp-label">${isOffice ? "Office 高保真" : "极速 OOXML"}</span>
        ${
          isOffice && data.canUseFast
            ? `<button class="rp-btn" id="pSwitch">切极速</button>`
            : !isOffice && data.canUseOffice
            ? `<button class="rp-btn" id="pSwitch">切高保真</button>`
            : ""
        }
      </div>
    `;

    document.getElementById("pPrev")?.addEventListener("click", () => goTo(state.pptSlideIdx - 1));
    document.getElementById("pNext")?.addEventListener("click", () => goTo(state.pptSlideIdx + 1));
    document.getElementById("pJump")?.addEventListener("change", (e) => {
      const n = e.target.valueAsNumber;
      if (!Number.isInteger(n) || n < 1 || n > total) {
        e.target.value = String(state.pptSlideIdx + 1);
        return;
      }
      goTo(n - 1);
    });
    document.getElementById("pFit")?.addEventListener("click", () => {
      state.pptZoom = "fit";
      updateScale();
      renderControls();
      savePptViewState(false);
    });
    document.getElementById("pOut")?.addEventListener("click", () => {
      const curS = typeof state.pptZoom === "number" ? state.pptZoom : computeFit();
      state.pptZoom = clampZoomStep(curS, -0.15, 0.2, 3.0);
      updateScale();
      renderControls();
      savePptViewState(false);
    });
    document.getElementById("pIn")?.addEventListener("click", () => {
      const curS = typeof state.pptZoom === "number" ? state.pptZoom : computeFit();
      state.pptZoom = clampZoomStep(curS, 0.15, 0.2, 3.0);
      updateScale();
      renderControls();
      savePptViewState(false);
    });
    document.getElementById("pThumbs")?.addEventListener("click", () => {
      state.pptShowThumbs = !state.pptShowThumbs;
      thumbs.classList.toggle("rp-hidden", !state.pptShowThumbs);
      if (state.pptShowThumbs) loadThumbs();
      updateScale();
      renderControls();
      savePptViewState(false);
    });
    document.getElementById("pNotes")?.addEventListener("click", () => {
      state.pptShowNotes = !state.pptShowNotes;
      notes.classList.toggle("rp-hidden", !state.pptShowNotes);
      updateScale();
      renderControls();
      savePptViewState(false);
    });
    document.getElementById("pSwitch")?.addEventListener("click", () => {
      renderPptFlow(isOffice ? "fast" : "office");
    });
  }

  function buildThumbs() {
    thumbs.innerHTML = "";
    slides.forEach((s, i) => {
      const btn = document.createElement("button");
      btn.className = "rp-ppt-thumb" + (i === state.pptSlideIdx ? " active" : "");
      btn.innerHTML = `<div class="rp-ppt-thumb-box">#${i + 1}</div><div class="rp-ppt-thumb-lbl">${i + 1}. ${escapeHtml(s.title || `第 ${i + 1} 页`)}</div>`;
      btn.addEventListener("click", () => goTo(i));
      thumbs.appendChild(btn);
    });
  }

  async function loadThumbs() {
    for (let i = 0; i < Math.min(slides.length, 30); i++) {
      if (myGen !== state.loadGen) return;
      const box = thumbs.children[i]?.querySelector(".rp-ppt-thumb-box");
      if (!box || box.dataset.loaded) continue;
      try {
        const val = await fetchSlide(slides[i].index);
        if (myGen !== state.loadGen || !val) return;
        box.dataset.loaded = "1";
        if (isOffice) {
          box.innerHTML = `<img src="${val}" alt="Slide ${slides[i].index}"/>`;
        } else {
          const ts = (box.clientWidth || 120) / baseW;
          box.innerHTML = `<div style="position:absolute;top:0;left:0;transform-origin:top left;transform:scale(${ts});pointer-events:none;">${val}</div>`;
        }
      } catch {
        // ignore
      }
    }
  }

  async function goTo(idx) {
    if (myGen !== state.loadGen) return;
    const clamped = Math.max(0, Math.min(total - 1, idx));
    state.pptSlideIdx = clamped;
    const slide = slides[clamped];

    Array.from(thumbs.children).forEach((el, i) => {
      el.classList.toggle("active", i === clamped);
      if (i === clamped && state.pptShowThumbs) el.scrollIntoView({ block: "nearest" });
    });

    notes.innerHTML = `
      <div class="rp-ppt-notes-title">第 ${clamped + 1} 页 演讲者备注</div>
      <div class="rp-ppt-notes-body">${escapeHtml(slide.notes || "（本页无演讲备注）")}</div>
    `;
    renderControls();
    savePptViewState(false);

    try {
      const val = await fetchSlide(slide.index);
      if (myGen !== state.loadGen || state.pptSlideIdx !== clamped || !val) return;
      if (isOffice) {
        frame.innerHTML = `<img src="${val}" alt="Slide ${slide.index}"/>`;
      } else {
        frame.innerHTML = `<div class="rp-ooxml-scaler" style="width:${baseW}px;height:${baseH}px;">${val}</div>`;
      }
      updateScale();
      if (clamped + 1 < total) fetchSlide(slides[clamped + 1].index).catch(() => {});
    } catch (err) {
      if (myGen !== state.loadGen || state.pptSlideIdx !== clamped) return;
      frame.innerHTML = `<div style="padding:20px;color:#ef4444;">${escapeHtml(err?.message || err)}</div>`;
    }
  }

  const onKey = (e) => {
    if (spacePanState.held) return;
    if (e.target && ["INPUT", "TEXTAREA"].includes(e.target.tagName)) return;
    if (e.key === "ArrowRight" || e.key === "PageDown") {
      e.preventDefault();
      goTo(state.pptSlideIdx + 1);
    } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
      e.preventDefault();
      goTo(state.pptSlideIdx - 1);
    }
  };
  const onPptWheel = createCtrlWheelZoomHandler((step) => {
    const curS = typeof state.pptZoom === "number" ? state.pptZoom : computeFit();
    state.pptZoom = clampZoomStep(curS, step, 0.2, 3.0);
    updateScale();
    renderControls();
    savePptViewState(false);
  });
  layout.addEventListener("wheel", onPptWheel, { passive: false });
  const disposePptPan = attachSpacePan(stage, {
    onSpaceTap: () => goTo(state.pptSlideIdx + 1),
  });
  window.addEventListener("keydown", onKey);
  const ro = new ResizeObserver(updateScale);
  ro.observe(stage);

  state.activeViewCapture = () => {
    state.liveViewState = {
      ...(state.liveViewState || {}),
      slideIdx: state.pptSlideIdx,
      zoomMode: state.pptZoom === "fit" ? "fit" : "custom",
      ...(typeof state.pptZoom === "number" ? { zoom: state.pptZoom } : {}),
      pptShowThumbs: Boolean(state.pptShowThumbs),
      pptShowNotes: Boolean(state.pptShowNotes),
    };
  };
  state.activeViewRestore = () => {
    updateScale();
  };

  state.cleanup = () => {
    disposePptPan();
    layout.removeEventListener("wheel", onPptWheel);
    window.removeEventListener("keydown", onKey);
    ro.disconnect();
  };

  buildThumbs();
  if (state.pptShowThumbs) loadThumbs();
  goTo(state.pptSlideIdx);
}

// =========================================================================
// 3. Word Viewer (Instant docx-preview + Office COM PDF High-Fidelity Mode)
// =========================================================================

async function renderDocxFast(myGen = ++state.loadGen) {
  clearMount();
  showLoading("正在排版 Word 文档...");
  try {
    const scroll = document.createElement("div");
    scroll.className = "rp-docx-scroll";
    const outer = document.createElement("div");
    outer.className = "rp-docx-outer";
    const inner = document.createElement("div");
    inner.className = "rp-docx-inner";
    outer.appendChild(inner);
    scroll.appendChild(outer);
    els.mount.appendChild(scroll);

    await window.docx.renderAsync(getRawBytes(), inner, null, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      breakPages: true,
      useBase64URL: true,
    });
    if (myGen !== state.loadGen) return;
    hideLoading();

    let lastDocxScale = 1;
    const applyScale = () => {
      const pageEl = inner.querySelector("section.docx") || inner.firstElementChild;
      const nw = pageEl ? pageEl.offsetWidth || 794 : 794;
      const nh = inner.scrollHeight || 1000;
      const aw = Math.max(220, scroll.clientWidth - 20);
      const s = state.docxZoom === "fit" ? Math.min(1.15, aw / nw) : state.docxZoom;
      lastDocxScale = s;
      inner.style.width = `${nw}px`;
      inner.style.transform = `scale(${s})`;
      outer.style.width = `${Math.round(nw * s)}px`;
      outer.style.height = `${Math.round(nh * s)}px`;
      const pctEl = document.getElementById("dPct");
      if (pctEl) pctEl.textContent = `${Math.round(s * 100)}%`;
    };

    const stepDocxZoom = (delta) => {
      const prevMaxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
      const prevRatio = prevMaxY > 0 ? scroll.scrollTop / prevMaxY : 0;
      const base = typeof state.docxZoom === "number" ? state.docxZoom : lastDocxScale || 0.8;
      state.docxZoom = clampZoomStep(base, delta, 0.3, 3.0);
      applyScale();
      renderControls();
      const nextMaxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
      if (prevRatio > 0 && nextMaxY > 0) scroll.scrollTop = Math.round(prevRatio * nextMaxY);
      scheduleSaveViewState({ zoomMode: "custom", zoom: state.docxZoom });
    };

    const renderControls = () => {
      els.controls.innerHTML = `
        <div class="rp-group">
          <button class="rp-btn ${state.docxZoom === "fit" ? "active" : ""}" id="dFit">适应宽度</button>
          <button class="rp-btn" id="dOut" title="缩小 (Ctrl+滚轮下)">-</button>
          <button class="rp-btn ${state.docxZoom === 1 ? "active" : ""}" id="d100">100%</button>
          <button class="rp-btn" id="dIn" title="放大 (Ctrl+滚轮上)">+</button>
          <span class="rp-label" id="dPct">${Math.round(lastDocxScale * 100)}%</span>
        </div>
        <div class="rp-spacer"></div>
        <div class="rp-group">
          <span class="rp-label">docx-preview 极速排版</span>
          <button class="rp-btn" id="dOffice">切 Office 高保真</button>
        </div>
      `;
      document.getElementById("dFit")?.addEventListener("click", () => {
        state.docxZoom = "fit";
        applyScale();
        renderControls();
        scheduleSaveViewState({ zoomMode: "fit" });
      });
      document.getElementById("d100")?.addEventListener("click", () => {
        state.docxZoom = 1;
        applyScale();
        renderControls();
        scheduleSaveViewState({ zoomMode: "custom", zoom: 1 });
      });
      document.getElementById("dOut")?.addEventListener("click", () => stepDocxZoom(-0.15));
      document.getElementById("dIn")?.addEventListener("click", () => stepDocxZoom(0.15));
      document.getElementById("dOffice")?.addEventListener("click", () => renderWordOfficePdf());
    };

    let docxUserMoved = false;
    let docxRestoring = false;
    const markDocxUser = () => {
      docxUserMoved = true;
    };
    const restoreDocxScroll = (force = false) => {
      if (!force && docxUserMoved) return;
      if (document.hidden || scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
      const vs = state.liveViewState || state.savedViewState;
      if (!vs) return;
      const maxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
      const sy = Number(vs.scrollY) || 0;
      const sx = Math.max(0, Math.round(Number(vs.scrollX) || 0));
      const ry = Number(vs.ratioY) || 0;
      let targetY = 0;
      if (sy > 0 && sy <= maxY + 40) targetY = Math.min(Math.round(sy), maxY);
      else if (ry > 0 && maxY > 0) targetY = Math.round(Math.min(1, Math.max(0, ry)) * maxY);
      else if (sy > 0) targetY = Math.round(sy);
      if (targetY > 0 || sx > 0) {
        docxRestoring = true;
        scroll.scrollTop = targetY;
        scroll.scrollLeft = sx;
        setTimeout(() => {
          docxRestoring = false;
        }, 60);
      }
    };
    const onDocxScroll = () => {
      if (docxRestoring || document.hidden || scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
      const maxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
      const sy = Math.max(0, Math.round(scroll.scrollTop || 0));
      const sx = Math.max(0, Math.round(scroll.scrollLeft || 0));
      scheduleSaveViewState({
        scrollY: sy,
        scrollX: sx,
        ratioY: maxY > 0 ? Math.min(1, Math.max(0, Number((sy / maxY).toFixed(4)))) : 0,
        zoomMode: state.docxZoom === "fit" ? "fit" : "custom",
        zoom: typeof state.docxZoom === "number" ? state.docxZoom : undefined,
      });
    };
    const onDocxWheel = createCtrlWheelZoomHandler((step) => stepDocxZoom(step));
    scroll.addEventListener("wheel", onDocxWheel, { passive: false });
    scroll.addEventListener("wheel", markDocxUser, { passive: true });
    scroll.addEventListener("touchstart", markDocxUser, { passive: true });
    scroll.addEventListener("pointerdown", markDocxUser, { passive: true });
    scroll.addEventListener("scroll", onDocxScroll, { passive: true });
    state.activeViewCapture = () => {
      if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
      const maxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
      const sy = Math.max(0, Math.round(scroll.scrollTop || 0));
      state.liveViewState = {
        ...(state.liveViewState || {}),
        scrollY: sy,
        scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
        ratioY: maxY > 0 ? Math.min(1, Math.max(0, Number((sy / maxY).toFixed(4)))) : 0,
        zoomMode: state.docxZoom === "fit" ? "fit" : "custom",
        ...(typeof state.docxZoom === "number" ? { zoom: state.docxZoom } : {}),
      };
    };
    state.activeViewRestore = () => {
      applyScale();
      restoreDocxScroll(true);
    };

    renderControls();
    requestAnimationFrame(() => {
      applyScale();
      restoreDocxScroll(false);
    });
    const docxSettleTimer = setTimeout(() => {
      if (myGen === state.loadGen && !docxUserMoved) {
        applyScale();
        restoreDocxScroll(false);
      }
    }, 180);
    const ro = new ResizeObserver(applyScale);
    ro.observe(scroll);
    const disposeDocxPan = attachSpacePan(scroll);
    state.cleanup = () => {
      disposeDocxPan();
      clearTimeout(docxSettleTimer);
      scroll.removeEventListener("wheel", onDocxWheel);
      scroll.removeEventListener("wheel", markDocxUser);
      scroll.removeEventListener("touchstart", markDocxUser);
      scroll.removeEventListener("pointerdown", markDocxUser);
      scroll.removeEventListener("scroll", onDocxScroll);
      ro.disconnect();
    };
  } catch (err) {
    if (myGen !== state.loadGen) return;
    showError(err?.message || String(err));
  }
}

async function renderWordOfficePdf(myGen = ++state.loadGen) {
  showLoading("正在调用 Office 转换为高保真 PDF...");
  try {
    const sharedKey = await ensureServerBlobKeyForLargeFile();
    if (myGen !== state.loadGen) return;
    const meta = await callTool("app_render_word_pdf_bytes", {
      filename: state.file.name,
      resourceUri: state.file.resourceUri,
      base64: sharedKey ? undefined : getRawBase64(),
      cacheKey: sharedKey || undefined,
    });
    if (myGen !== state.loadGen) return;
    await fetchAndRenderChunkedPdf(meta, "word", myGen);
  } catch (err) {
    if (myGen !== state.loadGen) return;
    if (state.ext === ".docx") {
      showNotice(`Office 转换失败（${err?.message || err}），已自动回退到 docx-preview。`);
      await renderDocxFast(myGen);
    } else {
      showError(err?.message || String(err));
    }
  }
}

async function fetchAndRenderChunkedPdf(meta, sourceKind, myGen = state.loadGen) {
  showLoading("正在加载 PDF 页面...");
  const full = await fetchChunkedBinary(
    meta.cacheKey,
    meta.totalBytes || 0,
    meta.chunkSize || 524288,
    myGen
  );
  if (!full || myGen !== state.loadGen) return;
  await mountPdfBytesViewer(full, meta, sourceKind, myGen);
}

async function mountPdfBytesViewer(pdfBytes, meta = {}, sourceKind = "pdf", myGen = state.loadGen) {
  if (!pdfBytes || pdfBytes.length === 0) {
    throw new Error("PDF 文件为空，无法渲染。");
  }
  showLoading("正在解析 PDF 页面...");
  clearMount();
  // Copy slice so PDF.js worker/parser never detaches or mutates state.rawBytes
  const safeBytes = pdfBytes instanceof Uint8Array ? pdfBytes.slice() : new Uint8Array(pdfBytes);
  const pdfDoc = await pdfjsLib.getDocument({ data: safeBytes, disableWorker: true }).promise;
  if (myGen !== state.loadGen) {
    pdfDoc.destroy?.();
    return;
  }
  const numPages = pdfDoc.numPages;
  hideLoading();

  const scroll = document.createElement("div");
  scroll.className = "rp-pdf-scroll";
  els.mount.appendChild(scroll);

  let cancelled = false;
  let renderGen = 0;
  let io = null;
  let scrollHandler = null;
  let scrollRaf = 0;
  let timer = null;
  let lastLayoutWidth = 0;
  let lastPdfScale = 1;
  let pdfWheelTimer = null;
  let cachedFirstPage = null;
  let pdfRestoring = false;
  let pdfRestoreTimer = null;
  let lastValidAnchor = {
    pageIdx: Number.isInteger(state.savedViewState?.pageIdx)
      ? Math.max(0, Math.min(numPages - 1, state.savedViewState.pageIdx))
      : 0,
    frac: Number.isFinite(Number(state.savedViewState?.pageFrac))
      ? Math.max(0, Math.min(1, Number(state.savedViewState.pageFrac)))
      : 0,
  };
  const activeTasks = new Set();
  const wraps = [];
  const MAX_RENDERED_CANVASES = 10;
  const MAX_PDF_TOTAL_PIXELS = 12_000_000; // ~48 MB RGBA hard cap across live + in-flight canvases
  const MAX_CONCURRENT_RENDERS = 2;

  function captureScrollAnchor() {
    if (!wraps.length) return lastValidAnchor;
    if (scroll.scrollTop <= 0) {
      lastValidAnchor = { pageIdx: 0, frac: 0 };
      return lastValidAnchor;
    }
    const st = scroll.scrollTop;
    for (let i = 0; i < wraps.length; i++) {
      const top = wraps[i].offsetTop;
      const h = Math.max(1, wraps[i].offsetHeight);
      if (top + h >= st) {
        lastValidAnchor = { pageIdx: i, frac: Math.max(0, Math.min(1, (st - top) / h)) };
        return lastValidAnchor;
      }
    }
    lastValidAnchor = { pageIdx: wraps.length - 1, frac: 0 };
    return lastValidAnchor;
  }

  function restoreScrollAnchor(anchor) {
    if (!anchor || !wraps.length) return;
    const w = wraps[Math.max(0, Math.min(wraps.length - 1, anchor.pageIdx))];
    if (!w) return;
    pdfRestoring = true;
    clearTimeout(pdfRestoreTimer);
    scroll.scrollTop = Math.round(w.offsetTop + w.offsetHeight * anchor.frac);
    const sx = Math.max(0, Math.round(Number((state.liveViewState || state.savedViewState)?.scrollX) || 0));
    scroll.scrollLeft = sx;
    pdfRestoreTimer = setTimeout(() => {
      pdfRestoreTimer = null;
      pdfRestoring = false;
    }, 60);
  }

  function isInStrictViewport(wrap) {
    const sr = scroll.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    return wr.bottom > sr.top && wr.top < sr.bottom;
  }

  function cancelPending() {
    if (io) {
      io.disconnect();
      io = null;
    }
    if (scrollHandler) {
      scroll.removeEventListener("scroll", scrollHandler);
      scrollHandler = null;
    }
    if (scrollRaf) {
      cancelAnimationFrame(scrollRaf);
      scrollRaf = 0;
    }
    for (const task of activeTasks) {
      try {
        task.cancel();
      } catch {
        // ignore
      }
    }
    activeTasks.clear();
    // Synchronously release GPU backing stores of all prior-generation canvases before any new allocation!
    scroll.querySelectorAll("canvas").forEach((c) => {
      c.width = 0;
      c.height = 0;
    });
  }

  // Register cleanup BEFORE starting any page render so switching files mid-render never leaks!
  const ro = new ResizeObserver(() => {
    if (state.pdfZoom !== "fit") return;
    const cw = scroll.clientWidth;
    if (cw < 120 || Math.abs(cw - lastLayoutWidth) <= 8) return;
    clearTimeout(timer);
    timer = setTimeout(() => {
      if (!cancelled && scroll.clientWidth >= 120 && Math.abs(scroll.clientWidth - lastLayoutWidth) > 8) {
        paintPages();
      }
    }, 180);
  });

  const syncPdfZoomUi = (displayScale = lastPdfScale) => {
    const pctEl = document.getElementById("pdfPct");
    if (pctEl) pctEl.textContent = `${Math.round(displayScale * 100)}%`;
    document.getElementById("pdfFit")?.classList.toggle("active", state.pdfZoom === "fit");
  };

  const stepPdfZoom = (delta, immediate = false) => {
    if (cancelled) return;
    const cur = typeof state.pdfZoom === "number" ? state.pdfZoom : lastPdfScale || 1;
    state.pdfZoom = clampZoomStep(cur, delta, 0.4, 3.0);
    lastPdfScale = state.pdfZoom;
    syncPdfZoomUi(state.pdfZoom);
    scheduleSaveViewState({ zoomMode: "custom", zoom: state.pdfZoom });
    clearTimeout(pdfWheelTimer);
    if (immediate) {
      paintPages();
    } else {
      pdfWheelTimer = setTimeout(() => {
        if (!cancelled) paintPages();
      }, 120);
    }
  };

  const onPdfWheel = createCtrlWheelZoomHandler((step) => stepPdfZoom(step, false));
  scroll.addEventListener("wheel", onPdfWheel, { passive: false });
  const disposePdfPan = attachSpacePan(scroll);

  state.cleanup = () => {
    disposePdfPan();
    cancelled = true;
    renderGen++;
    clearTimeout(timer);
    clearTimeout(pdfWheelTimer);
    clearTimeout(pdfRestoreTimer);
    pdfRestoreTimer = null;
    scroll.removeEventListener("wheel", onPdfWheel);
    cancelPending();
    ro.disconnect();
    pdfDoc.destroy?.();
  };

  async function paintPages() {
    if (cancelled) return;
    const anchor = captureScrollAnchor();
    const curGen = ++renderGen;
    cancelPending();

    const first = cachedFirstPage || (cachedFirstPage = await pdfDoc.getPage(1));
    if (cancelled || curGen !== renderGen) return;

    scroll.innerHTML = "";
    wraps.length = 0;

    const vp1 = first.getViewport({ scale: 1 });
    lastLayoutWidth = scroll.clientWidth;
    const aw = Math.max(200, lastLayoutWidth - 24);
    const scale = state.pdfZoom === "fit" ? Math.min(1.6, aw / vp1.width) : state.pdfZoom;
    lastPdfScale = scale;
    syncPdfZoomUi(scale);
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const estW = Math.round(vp1.width * scale);
    const estH = Math.round(vp1.height * scale);

    // Tracks BOTH rendered AND currently-rendering (reserved) canvas pixels so concurrent renders never exceed 12MP!
    const allocatedWraps = new Map(); // wrap -> pixelCount
    const deferredWraps = new Set(); // wraps deferred due to 12MP budget -> retried ONLY on viewport entry or budget release
    let totalAllocatedPixels = 0;
    const pendingQueue = [];
    let runningCount = 0;
    const MAX_CANVAS_PIXELS = 4_000_000;

    const releaseWrapPixels = (candidate, removeCanvas = true) => {
      if (removeCanvas) {
        const oldCanvas = candidate.querySelector("canvas");
        if (oldCanvas) {
          oldCanvas.width = 0;
          oldCanvas.height = 0;
          oldCanvas.remove();
        }
        candidate.dataset.rendered = "0";
        // If evicted while still inside the 350px prefetch zone, track it so scrolling into strict viewport always re-renders it!
        if (candidate.dataset.visible === "1") {
          deferredWraps.add(candidate);
        }
      }
      const px = allocatedWraps.get(candidate) || 0;
      totalAllocatedPixels = Math.max(0, totalAllocatedPixels - px);
      allocatedWraps.delete(candidate);
      return px > 0;
    };

    const scheduleDeferred = (onlyStrictViewport = true) => {
      if (cancelled || curGen !== renderGen || deferredWraps.size === 0) return;
      for (const w of Array.from(deferredWraps)) {
        if (w.dataset.rendered === "1") {
          deferredWraps.delete(w);
          continue;
        }
        if (w.dataset.visible !== "1" && !isInStrictViewport(w)) {
          deferredWraps.delete(w);
          continue;
        }
        if (onlyStrictViewport && !isInStrictViewport(w)) continue;
        deferredWraps.delete(w);
        enqueuePage(Number(w.dataset.page), w);
      }
    };

    const evictForBudget = (neededPixels = 0, keepWrap = null, isTargetInView = false) => {
      const keepPrevPx = keepWrap ? allocatedWraps.get(keepWrap) || 0 : 0;
      const netNeeded = Math.max(0, neededPixels - keepPrevPx);

      // Pass 1: evict offscreen (not in prefetch range) non-rendering canvases oldest-first
      for (const candidate of Array.from(allocatedWraps.keys())) {
        if (
          allocatedWraps.size <= MAX_RENDERED_CANVASES &&
          totalAllocatedPixels + netNeeded <= MAX_PDF_TOTAL_PIXELS
        ) {
          break;
        }
        if (candidate === keepWrap || candidate.dataset.rendering === "1" || candidate.dataset.visible === "1") continue;
        releaseWrapPixels(candidate, true);
      }

      // Pass 2: evict prefetch-only (NOT strictly inside visible viewport!) canvases farthest first
      if (totalAllocatedPixels + netNeeded > MAX_PDF_TOTAL_PIXELS || allocatedWraps.size > MAX_RENDERED_CANVASES) {
        const keepIdx = keepWrap ? Number(keepWrap.dataset.page || 1) : 1;
        const prefetchOnly = Array.from(allocatedWraps.keys())
          .filter((c) => c !== keepWrap && c.dataset.rendering !== "1" && !isInStrictViewport(c))
          .sort((a, b) => Math.abs(Number(b.dataset.page) - keepIdx) - Math.abs(Number(a.dataset.page) - keepIdx));
        for (const candidate of prefetchOnly) {
          if (
            allocatedWraps.size <= MAX_RENDERED_CANVASES &&
            totalAllocatedPixels + netNeeded <= MAX_PDF_TOTAL_PIXELS
          ) {
            break;
          }
          releaseWrapPixels(candidate, true);
        }
      }

      if (!isTargetInView && totalAllocatedPixels + netNeeded > MAX_PDF_TOTAL_PIXELS) {
        return false;
      }
      return totalAllocatedPixels + netNeeded <= MAX_PDF_TOTAL_PIXELS;
    };

    const pumpQueue = () => {
      while (runningCount < MAX_CONCURRENT_RENDERS && pendingQueue.length > 0) {
        pendingQueue.sort((a, b) => (isInStrictViewport(b.wrap) ? 1 : 0) - (isInStrictViewport(a.wrap) ? 1 : 0));
        const next = pendingQueue.shift();
        if (!next || cancelled || curGen !== renderGen) continue;
        if (next.wrap.dataset.visible !== "1" && !isInStrictViewport(next.wrap) && next.pageNum !== 1) {
          next.wrap.dataset.queued = "0";
          continue;
        }
        runningCount++;
        void renderSinglePage(next.pageNum, next.wrap).finally(() => {
          runningCount = Math.max(0, runningCount - 1);
          const beforePx = totalAllocatedPixels;
          evictForBudget(0);
          // Only wake deferred wraps when budget actually freed (prevents microtask spinloop!)
          if (totalAllocatedPixels < beforePx) {
            scheduleDeferred(false);
          }
          pumpQueue();
        });
      }
    };

    const enqueuePage = (pageNum, wrap) => {
      if (cancelled || curGen !== renderGen) return;
      if (wrap.dataset.rendered === "1" || wrap.dataset.rendering === "1" || wrap.dataset.queued === "1") return;
      wrap.dataset.queued = "1";
      pendingQueue.push({ pageNum, wrap });
      pumpQueue();
    };

    const renderSinglePage = async (pageNum, wrap) => {
      wrap.dataset.queued = "0";
      if (cancelled || curGen !== renderGen) return;
      if (wrap.dataset.rendered === "1" || wrap.dataset.rendering === "1") return;
      wrap.dataset.rendering = "1";
      let reserved = false;
      try {
        const page = pageNum === 1 ? first : await pdfDoc.getPage(pageNum);
        if (cancelled || curGen !== renderGen) return;
        const vp = page.getViewport({ scale });
        wrap.style.width = `${Math.round(vp.width)}px`;
        wrap.style.height = `${Math.round(vp.height)}px`;

        const rawPixels = Math.max(1, vp.width * vp.height);
        let effDpr = Math.min(dpr, Math.sqrt(MAX_CANVAS_PIXELS / rawPixels));
        let cw = Math.max(1, Math.round(vp.width * effDpr));
        let ch = Math.max(1, Math.round(vp.height * effDpr));
        let pagePixels = cw * ch;

        const targetInView = isInStrictViewport(wrap);
        const hasBudget = evictForBudget(pagePixels, wrap, targetInView);
        if (!hasBudget) {
          if (!targetInView) {
            deferredWraps.add(wrap);
            return; // Defer prefetch until it enters strict viewport or budget frees
          }
          // Hard ceiling guarantee: even for in-viewport pages, dynamically scale DPR to fit remaining 12MP budget!
          const prevPxCur = allocatedWraps.get(wrap) || 0;
          const availPixels = MAX_PDF_TOTAL_PIXELS - (totalAllocatedPixels - prevPxCur);
          if (availPixels < 150_000) {
            deferredWraps.add(wrap);
            return; // Re-scheduled automatically when scroll/eviction frees budget
          }
          effDpr = Math.min(effDpr, Math.sqrt(availPixels / rawPixels));
          cw = Math.max(1, Math.floor(vp.width * effDpr));
          ch = Math.max(1, Math.floor(vp.height * effDpr));
          pagePixels = cw * ch;
          if (totalAllocatedPixels - prevPxCur + pagePixels > MAX_PDF_TOTAL_PIXELS) {
            deferredWraps.add(wrap);
            return;
          }
        }
        deferredWraps.delete(wrap);

        // Reserve pixel budget IMMEDIATELY BEFORE allocating canvas so concurrent renders see exact memory usage!
        const prevPx = allocatedWraps.get(wrap) || 0;
        totalAllocatedPixels = Math.max(0, totalAllocatedPixels - prevPx) + pagePixels;
        allocatedWraps.delete(wrap);
        allocatedWraps.set(wrap, pagePixels);
        reserved = true;

        let canvas = wrap.querySelector("canvas");
        if (!canvas) {
          canvas = document.createElement("canvas");
          wrap.insertBefore(canvas, wrap.firstChild);
        }
        canvas.width = cw;
        canvas.height = ch;
        canvas.style.width = `${Math.round(vp.width)}px`;
        canvas.style.height = `${Math.round(vp.height)}px`;

        const ctx = canvas.getContext("2d");
        ctx.setTransform(effDpr, 0, 0, effDpr, 0, 0);
        const task = page.render({ canvasContext: ctx, viewport: vp });
        activeTasks.add(task);
        try {
          await task.promise;
        } finally {
          activeTasks.delete(task);
        }
        if (cancelled || curGen !== renderGen) {
          if (reserved) releaseWrapPixels(wrap, true);
          return;
        }
        wrap.dataset.rendered = "1";
        wrap.querySelector(".rp-pdf-err")?.remove();
        evictForBudget(0, wrap, true);
      } catch (err) {
        if (reserved) releaseWrapPixels(wrap, true);
        if (err && err.name !== "RenderingCancelledException") {
          console.error(`[rich-preview] PDF page ${pageNum} render error:`, err);
          let errEl = wrap.querySelector(".rp-pdf-err");
          if (!errEl) {
            errEl = document.createElement("div");
            errEl.className = "rp-pdf-err";
            errEl.style.cssText = "padding:16px;color:#b91c1c;font-size:12px;";
            wrap.appendChild(errEl);
          }
          errEl.textContent = `第 ${pageNum} 页渲染失败：${err?.message || err}`;
        }
      } finally {
        wrap.dataset.rendering = "0";
      }
    };

    for (let i = 1; i <= numPages; i++) {
      const wrap = document.createElement("div");
      wrap.className = "rp-pdf-page";
      wrap.dataset.page = String(i);
      wrap.dataset.rendered = "0";
      wrap.style.width = `${estW}px`;
      wrap.style.height = `${estH}px`;

      const badge = document.createElement("div");
      badge.className = "rp-pdf-badge";
      badge.textContent = `${i} / ${numPages}`;
      wrap.appendChild(badge);
      scroll.appendChild(wrap);
      wraps.push(wrap);
    }

    restoreScrollAnchor(anchor);

    io = new IntersectionObserver(
      (entries) => {
        const beforePx = totalAllocatedPixels;
        for (const entry of entries) {
          const wrap = entry.target;
          wrap.dataset.visible = entry.isIntersecting ? "1" : "0";
          if (entry.isIntersecting) {
            enqueuePage(Number(wrap.dataset.page), wrap);
          } else {
            deferredWraps.delete(wrap);
          }
        }
        evictForBudget(0);
        if (totalAllocatedPixels < beforePx) {
          scheduleDeferred(false);
        }
      },
      { root: scroll, rootMargin: "350px 0px" }
    );
    scrollHandler = () => {
      if (!pdfRestoring && !document.hidden && scroll.clientHeight > 40 && scroll.clientWidth > 40) {
        const a = captureScrollAnchor();
        const jumpEl = document.getElementById("pdfJump");
        if (jumpEl && document.activeElement !== jumpEl) {
          jumpEl.value = String(a.pageIdx + 1);
        }
        scheduleSaveViewState({
          pageIdx: a.pageIdx,
          pageFrac: Number(a.frac.toFixed(4)),
          scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
          scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
          zoomMode: state.pdfZoom === "fit" ? "fit" : "custom",
          zoom: typeof state.pdfZoom === "number" ? state.pdfZoom : undefined,
        });
      }
      if (scrollRaf || deferredWraps.size === 0) return;
      scrollRaf = requestAnimationFrame(() => {
        scrollRaf = 0;
        const beforePx = totalAllocatedPixels;
        evictForBudget(0);
        scheduleDeferred(totalAllocatedPixels >= beforePx);
      });
    };
    scroll.addEventListener("scroll", scrollHandler, { passive: true });
    for (const w of wraps) io.observe(w);
    const initialIdx = Math.max(0, Math.min(wraps.length - 1, anchor.pageIdx));
    if (wraps[initialIdx]) enqueuePage(initialIdx + 1, wraps[initialIdx]);
  }

  const renderControls = () => {
    const shownScale = typeof state.pdfZoom === "number" ? state.pdfZoom : lastPdfScale;
    els.controls.innerHTML = `
      <div class="rp-group">
        <span class="rp-label">共 ${numPages} 页</span>
        <input class="rp-input rp-num" id="pdfJump" type="number" min="1" max="${numPages}" value="${lastValidAnchor.pageIdx + 1}" />
      </div>
      <div class="rp-group">
        <button class="rp-btn ${state.pdfZoom === "fit" ? "active" : ""}" id="pdfFit">适应宽度</button>
        <button class="rp-btn" id="pdfOut" title="缩小 (Ctrl+滚轮下)">-</button>
        <button class="rp-btn" id="pdfIn" title="放大 (Ctrl+滚轮上)">+</button>
        <span class="rp-label" id="pdfPct">${Math.round(shownScale * 100)}%</span>
      </div>
      <div class="rp-spacer"></div>
      <div class="rp-group">
        <span class="rp-label">${
          sourceKind === "pdf" ? "PDF.js" : `Office 高保真 (${escapeHtml(meta.engine || "PDF")})`
        }</span>
        ${
          sourceKind === "word" && state.ext === ".docx"
            ? `<button class="rp-btn" id="pdfBackFast">切极速排版</button>`
            : sourceKind === "ppt" && state.ext === ".pptx"
            ? `<button class="rp-btn" id="pdfBackFast">切极速 OOXML</button>`
            : ""
        }
      </div>
    `;
    let lastValidPdfPage = 1;
    document.getElementById("pdfJump")?.addEventListener("change", (e) => {
      if (cancelled) return;
      const n = e.target.valueAsNumber;
      if (!Number.isInteger(n) || n < 1 || n > numPages) {
        e.target.value = String(lastValidPdfPage);
        return;
      }
      lastValidPdfPage = n;
      wraps[n - 1]?.scrollIntoView({ behavior: "smooth", block: "start" });
    });
    document.getElementById("pdfFit")?.addEventListener("click", () => {
      if (cancelled) return;
      clearTimeout(pdfWheelTimer);
      state.pdfZoom = "fit";
      scheduleSaveViewState({ zoomMode: "fit", scrollX: 0 });
      scroll.scrollLeft = 0;
      syncPdfZoomUi();
      paintPages();
    });
    document.getElementById("pdfOut")?.addEventListener("click", () => {
      stepPdfZoom(-0.2, true);
    });
    document.getElementById("pdfIn")?.addEventListener("click", () => {
      stepPdfZoom(0.2, true);
    });
    document.getElementById("pdfBackFast")?.addEventListener("click", () => {
      if (cancelled) return;
      if (sourceKind === "word") renderDocxFast();
      else renderPptFlow("fast");
    });
  };

  state.activeViewCapture = () => {
    if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    const a = captureScrollAnchor();
    state.liveViewState = {
      ...(state.liveViewState || {}),
      pageIdx: a.pageIdx,
      pageFrac: Number(a.frac.toFixed(4)),
      scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
      zoomMode: state.pdfZoom === "fit" ? "fit" : "custom",
      ...(typeof state.pdfZoom === "number" ? { zoom: state.pdfZoom } : {}),
    };
  };
  state.activeViewRestore = () => {
    const sx = Math.max(0, Math.round(Number((state.liveViewState || state.savedViewState)?.scrollX) || 0));
    if (
      (scroll.scrollTop <= 2 && (lastValidAnchor.pageIdx > 0 || lastValidAnchor.frac > 0.01)) ||
      (scroll.scrollLeft <= 2 && sx > 2)
    ) {
      restoreScrollAnchor(lastValidAnchor);
    }
  };

  renderControls();
  ro.observe(scroll);
  await paintPages();
}

// =========================================================================
// 3B. Native Image & SVG Viewer (Ctrl+Wheel Zoom + Space+Drag Pan)
// =========================================================================

function renderImageViewer() {
  hideLoading();
  clearMount();
  const isSvg = state.ext === ".svg";
  const inSvgSource = Boolean(isSvg && state.svgShowSource);
  const bytes = getRawBytes();
  if (!bytes || bytes.length === 0) {
    showError("图片文件为空，无法预览。");
    return;
  }

  const sizeLabel =
    bytes.length >= 1048576
      ? `${(bytes.length / 1048576).toFixed(2)} MB`
      : bytes.length >= 1024
      ? `${(bytes.length / 1024).toFixed(1)} KB`
      : `${bytes.length} B`;

  els.controls.innerHTML = `
    <div class="rp-group">
      ${
        !inSvgSource
          ? `<button class="rp-btn ${state.imgZoom === "fit" ? "active" : ""}" id="imgFit">适应</button>
      <button class="rp-btn" id="imgOut" title="缩小 (Ctrl+滚轮下)">−</button>
      <button class="rp-btn ${state.imgZoom === 1 ? "active" : ""}" id="img100">100%</button>
      <button class="rp-btn" id="imgIn" title="放大 (Ctrl+滚轮上)">+</button>
      <span class="rp-label" id="imgPct"></span>
      <button class="rp-btn ${state.imgChecker ? "active" : ""}" id="imgChecker">棋盘底纹</button>`
          : ""
      }
      ${isSvg ? `<button class="rp-btn ${inSvgSource ? "active" : ""}" id="imgSvgSrc">SVG源码</button>` : ""}
    </div>
    <div class="rp-spacer"></div>
    <span class="rp-label">${escapeHtml(state.ext.slice(1).toUpperCase() || "IMG")} · ${sizeLabel}</span>
  `;

  document.getElementById("imgSvgSrc")?.addEventListener("click", () => {
    state.svgShowSource = !state.svgShowSource;
    renderImageViewer();
  });

  if (inSvgSource) {
    const wrap = document.createElement("div");
    wrap.className = "rp-source-wrap";
    const ta = document.createElement("textarea");
    ta.className = "rp-source-editor";
    ta.readOnly = true;
    ta.value = state.rawText || decodeUtf8(bytes);
    let svgSrcZoom = 1;
    const onSvgSrcWheel = createCtrlWheelZoomHandler((step) => {
      svgSrcZoom = clampZoomStep(svgSrcZoom, step, 0.5, 2.5);
      ta.style.fontSize = svgSrcZoom === 1 ? "" : `${Math.round(13 * svgSrcZoom * 10) / 10}px`;
    });
    ta.addEventListener("wheel", onSvgSrcWheel, { passive: false });
    const disposeSvgSrcPan = attachSpacePan(ta);
    wrap.appendChild(ta);
    els.mount.appendChild(wrap);
    state.cleanup = () => {
      disposeSvgSrcPan();
      ta.removeEventListener("wheel", onSvgSrcWheel);
    };
    return;
  }

  // Always render raster images and SVG via sandboxed <img> + Blob URL (zero inline SVG script execution!)
  const mime = IMAGE_EXT_MIME[state.ext] || "image/png";
  const objUrl = URL.createObjectURL(new Blob([bytes], { type: mime }));
  state.objectUrls.push(objUrl);

  const stage = document.createElement("div");
  stage.className = "rp-img-stage" + (state.imgChecker ? " checker" : "");
  const img = document.createElement("img");
  img.alt = state.file?.name || "image";
  img.draggable = false;

  let imgRestoring = false;
  let imgRestoreTimer = null;
  let imgRestoreRaf = 0;
  let initialScrollApplied = false;
  const getCurrentImgScale = () => {
    if (typeof state.imgZoom === "number" && Number.isFinite(state.imgZoom)) return state.imgZoom;
    if (img.naturalWidth > 0 && img.clientWidth > 0) return img.clientWidth / img.naturalWidth;
    return 1;
  };

  const applyImgZoomAndUi = () => {
    if (state.imgZoom === "fit") {
      img.style.width = "";
      img.style.height = "";
      img.style.maxWidth = "100%";
      img.style.maxHeight = "100%";
    } else {
      img.style.maxWidth = "none";
      img.style.maxHeight = "none";
      const nw = img.naturalWidth || 0;
      if (nw > 0) {
        img.style.width = `${Math.max(16, Math.round(nw * state.imgZoom))}px`;
        img.style.height = "auto";
      } else {
        const baseW = Math.max(240, stage.clientWidth - 32);
        img.style.width = `${Math.max(32, Math.round(baseW * state.imgZoom))}px`;
        img.style.height = "auto";
      }
    }
    const pctEl = document.getElementById("imgPct");
    if (pctEl) {
      pctEl.textContent = state.imgZoom === "fit" ? "适应" : `${Math.round(state.imgZoom * 100)}%`;
    }
    document.getElementById("imgFit")?.classList.toggle("active", state.imgZoom === "fit");
    document
      .getElementById("img100")
      ?.classList.toggle("active", typeof state.imgZoom === "number" && Math.abs(state.imgZoom - 1) < 0.01);
  };

  const restoreImgScroll = () => {
    if (!stage.isConnected) return;
    const vs = state.liveViewState || state.savedViewState;
    if (!vs) return;
    const sy = Math.max(0, Math.round(Number(vs.scrollY) || 0));
    const sx = Math.max(0, Math.round(Number(vs.scrollX) || 0));
    if (sy > 0 || sx > 0) {
      imgRestoring = true;
      clearTimeout(imgRestoreTimer);
      stage.scrollTop = sy;
      stage.scrollLeft = sx;
      imgRestoreTimer = setTimeout(() => {
        imgRestoreTimer = null;
        imgRestoring = false;
      }, 60);
    }
  };

  const stepImgZoom = (delta) => {
    if (!stage.isConnected) return;
    const prevMaxX = Math.max(0, stage.scrollWidth - stage.clientWidth);
    const prevMaxY = Math.max(0, stage.scrollHeight - stage.clientHeight);
    const ratioX = prevMaxX > 0 ? stage.scrollLeft / prevMaxX : 0.5;
    const ratioY = prevMaxY > 0 ? stage.scrollTop / prevMaxY : 0.5;
    state.imgZoom = clampZoomStep(getCurrentImgScale(), delta, 0.1, 4.0);
    applyImgZoomAndUi();
    const nextMaxX = Math.max(0, stage.scrollWidth - stage.clientWidth);
    const nextMaxY = Math.max(0, stage.scrollHeight - stage.clientHeight);
    if (nextMaxX > 0 || nextMaxY > 0) {
      imgRestoring = true;
      clearTimeout(imgRestoreTimer);
      if (nextMaxX > 0) stage.scrollLeft = Math.round(ratioX * nextMaxX);
      if (nextMaxY > 0) stage.scrollTop = Math.round(ratioY * nextMaxY);
      imgRestoreTimer = setTimeout(() => {
        imgRestoreTimer = null;
        imgRestoring = false;
      }, 60);
    }
    scheduleSaveViewState({
      zoomMode: "custom",
      zoom: state.imgZoom,
      scrollY: Math.max(0, Math.round(stage.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(stage.scrollLeft || 0)),
    });
  };

  document.getElementById("imgFit")?.addEventListener("click", () => {
    if (!stage.isConnected) return;
    state.imgZoom = "fit";
    applyImgZoomAndUi();
    stage.scrollLeft = 0;
    stage.scrollTop = 0;
    scheduleSaveViewState({ zoomMode: "fit", scrollY: 0, scrollX: 0 });
  });
  document.getElementById("img100")?.addEventListener("click", () => {
    if (!stage.isConnected) return;
    state.imgZoom = 1;
    applyImgZoomAndUi();
    scheduleSaveViewState({ zoomMode: "custom", zoom: 1 });
  });
  document.getElementById("imgOut")?.addEventListener("click", () => stepImgZoom(-0.25));
  document.getElementById("imgIn")?.addEventListener("click", () => stepImgZoom(0.25));
  document.getElementById("imgChecker")?.addEventListener("click", (e) => {
    if (!stage.isConnected) return;
    state.imgChecker = !state.imgChecker;
    stage.classList.toggle("checker", state.imgChecker);
    e.currentTarget.classList.toggle("active", state.imgChecker);
  });

  const onImgLoad = () => {
    if (!stage.isConnected) return;
    applyImgZoomAndUi();
    if (!initialScrollApplied) {
      initialScrollApplied = true;
      cancelAnimationFrame(imgRestoreRaf);
      imgRestoreRaf = requestAnimationFrame(() => {
        imgRestoreRaf = 0;
        restoreImgScroll();
      });
    }
  };
  const onImgError = () => {
    if (!stage.isConnected) return;
    showError(`无法解码图片「${state.file?.name || ""}」，文件可能已损坏或浏览器不支持该图片编码。`);
  };
  const onImgWheel = createCtrlWheelZoomHandler((step) => stepImgZoom(step));
  const onImgScroll = () => {
    if (imgRestoring || document.hidden || stage.clientHeight <= 40 || stage.clientWidth <= 40) return;
    scheduleSaveViewState({
      scrollY: Math.max(0, Math.round(stage.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(stage.scrollLeft || 0)),
      zoomMode: state.imgZoom === "fit" ? "fit" : "custom",
      ...(typeof state.imgZoom === "number" ? { zoom: state.imgZoom } : {}),
    });
  };

  img.addEventListener("load", onImgLoad);
  img.addEventListener("error", onImgError);
  stage.addEventListener("wheel", onImgWheel, { passive: false });
  stage.addEventListener("scroll", onImgScroll, { passive: true });
  const disposeImgPan = attachSpacePan(stage);

  stage.appendChild(img);
  els.mount.appendChild(stage);
  img.src = objUrl;
  applyImgZoomAndUi();
  if (img.complete && img.naturalWidth > 0) onImgLoad();

  state.activeViewCapture = () => {
    if (stage.clientHeight <= 40 || stage.clientWidth <= 40) return;
    state.liveViewState = {
      ...(state.liveViewState || {}),
      scrollY: Math.max(0, Math.round(stage.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(stage.scrollLeft || 0)),
      zoomMode: state.imgZoom === "fit" ? "fit" : "custom",
      ...(typeof state.imgZoom === "number" ? { zoom: state.imgZoom } : {}),
    };
  };
  state.activeViewRestore = restoreImgScroll;
  state.cleanup = () => {
    disposeImgPan();
    clearTimeout(imgRestoreTimer);
    imgRestoreTimer = null;
    cancelAnimationFrame(imgRestoreRaf);
    imgRestoreRaf = 0;
    img.removeEventListener("load", onImgLoad);
    img.removeEventListener("error", onImgError);
    stage.removeEventListener("wheel", onImgWheel);
    stage.removeEventListener("scroll", onImgScroll);
  };
}

// =========================================================================
// 4. High-Speed Excel & Zero-Round-Trip In-Browser CSV/TSV Viewer
// =========================================================================

function isDelimitedExt(ext) {
  return ext === ".csv" || ext === ".tsv";
}

function delimiterDisplayLabel(d) {
  if (d === "\t") return "Tab";
  if (d === ";") return ";";
  if (d === "|") return "|";
  return ",";
}

function ensureLocalCsvParsed(forceDelim = null) {
  if (state.csvRawText === null) {
    state.csvRawText = state.rawText ? state.rawText : decodeBytesSmart(getRawBytes());
  }
  const delim =
    forceDelim && forceDelim !== "auto"
      ? forceDelim
      : state.xlDelimiter !== "auto"
      ? state.xlDelimiter
      : detectDelimiter(state.csvRawText, state.ext);

  if (!state.csvParsed || state.csvParsed.delimiter !== delim) {
    state.csvParsed = parseDelimitedFast(state.csvRawText, delim);
    state.csvDetectedDelim = delim;
  }
  return state.csvParsed;
}

async function fetchSpreadsheetData(myGen) {
  if (isDelimitedExt(state.ext)) {
    // Zero-round-trip local in-browser parse & query (~5-35ms even for 50k rows!)
    const parsed = ensureLocalCsvParsed();
    return queryDelimitedPage(parsed, {
      sheetName: state.ext === ".tsv" ? "TSV" : "CSV",
      page: state.xlPage,
      pageSize: state.xlPageSize,
      hasHeader: state.xlHasHeader,
      search: state.xlSearch,
      sortCol: state.xlSortCol,
      sortDir: state.xlSortDir,
    });
  }

  const sharedKey = state.xlCacheKey || (await ensureServerBlobKeyForLargeFile());
  if (myGen !== state.loadGen) return null;
  const data = await callTool("app_render_excel_bytes", {
    filename: state.file.name,
    resourceUri: state.file.resourceUri,
    base64: sharedKey ? undefined : getRawBase64(),
    cacheKey: sharedKey || undefined,
    sheet: state.xlSheet || undefined,
    page: state.xlPage,
    pageSize: state.xlPageSize,
    hasHeader: state.xlHasHeader,
    search: state.xlSearch || undefined,
    sortCol: state.xlSortCol,
    sortDir: state.xlSortDir,
  });
  if (myGen !== state.loadGen) return null;
  state.xlCacheKey = data.cacheKey;
  return data;
}

const SAFE_EXCEL_HEX6_RE = /^#[0-9a-f]{6}$/i;

function excelHexLuminance(hex) {
  const r = parseInt(hex.slice(1, 3), 16) / 255;
  const g = parseInt(hex.slice(3, 5), 16) / 255;
  const b = parseInt(hex.slice(5, 7), 16) / 255;
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

function adaptExcelDarkModeTextHex(hex) {
  const r = parseInt(hex.slice(1, 3), 16) / 255;
  const g = parseInt(hex.slice(3, 5), 16) / 255;
  const b = parseInt(hex.slice(5, 7), 16) / 255;
  if (0.2126 * r + 0.7152 * g + 0.0722 * b >= 0.22) return hex;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const d = max - min;
  const l = (max + min) / 2;
  const s = d === 0 ? 0 : l > 0.5 ? d / (2 - max - min) : d / (max + min);
  if (s < 0.18) return null; // near-neutral dark gray/black text on transparent cell -> use dark-theme default ink
  let h = 0;
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
  else if (max === g) h = (b - r) / d + 2;
  else h = (r - g) / d + 4;
  h /= 6;
  const targetL = 0.68;
  const q = targetL < 0.5 ? targetL * (1 + s) : targetL + s - targetL * s;
  const p = 2 * targetL - q;
  const hue2rgb = (u) => {
    let uu = u;
    if (uu < 0) uu += 1;
    if (uu > 1) uu -= 1;
    if (uu < 1 / 6) return p + (q - p) * 6 * uu;
    if (uu < 1 / 2) return q;
    if (uu < 2 / 3) return p + (q - p) * (2 / 3 - uu) * 6;
    return p;
  };
  const toHex = (v) => Math.max(0, Math.min(255, Math.round(v * 255))).toString(16).padStart(2, "0");
  return `#${toHex(hue2rgb(h + 1 / 3))}${toHex(hue2rgb(h))}${toHex(hue2rgb(h - 1 / 3))}`;
}

function isDarkExcelSurface(el) {
  try {
    let cur = el || document.body;
    while (cur && cur.nodeType === 1) {
      const raw = getComputedStyle(cur).backgroundColor || "";
      const m = raw.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([0-9.]+))?\s*\)/i);
      if (m) {
        const alpha = m[4] !== undefined ? Number(m[4]) : 1;
        if (Number.isFinite(alpha) && alpha > 0.05) {
          return (0.2126 * Number(m[1]) + 0.7152 * Number(m[2]) + 0.0722 * Number(m[3])) / 255 < 0.5;
        }
      }
      cur = cur.parentElement;
    }
  } catch {
    // ignore
  }
  return !window.matchMedia?.("(prefers-color-scheme: light)")?.matches;
}

function applyExcelCellStyle(el, style, isDarkSurface) {
  if (!el || !style || typeof style !== "object") return;
  const bg = typeof style.bg === "string" && SAFE_EXCEL_HEX6_RE.test(style.bg) ? style.bg : null;
  const fg = typeof style.fg === "string" && SAFE_EXCEL_HEX6_RE.test(style.fg) ? style.fg : null;
  if (bg) {
    el.classList.add("has-bg");
    el.style.backgroundColor = bg;
    el.style.color = fg || (excelHexLuminance(bg) > 0.42 ? "#111827" : "#f8fafc");
  } else if (fg) {
    const effectiveFg = isDarkSurface ? adaptExcelDarkModeTextHex(fg) : fg;
    if (effectiveFg) el.style.color = effectiveFg;
  }
  if (style.b) el.style.fontWeight = "700";
  if (style.i) el.style.fontStyle = "italic";
  if (style.u || style.st) {
    el.style.textDecoration = [style.u ? "underline" : "", style.st ? "line-through" : ""].filter(Boolean).join(" ");
  }
  if (style.al === "c") el.style.textAlign = "center";
  else if (style.al === "r") el.style.textAlign = "right";
  else if (style.al === "l") el.style.textAlign = "left";
}

async function renderExcelFlow(sheet = null, page = 0, pageSize = state.xlPageSize || 50, myGen = ++state.loadGen) {
  state.xlSheet = sheet;
  state.xlPage = page;
  state.xlPageSize = pageSize;
  const isCsv = isDelimitedExt(state.ext);
  if (!isCsv) {
    showLoading("正在解析表格...");
  }
  try {
    const data = await fetchSpreadsheetData(myGen);
    if (!data || myGen !== state.loadGen) return;
    state.xlSheet = data.activeSheet;
    state.xlPage = data.page || 0;
    hideLoading();
    mountSpreadsheetShell(data, myGen);
  } catch (err) {
    if (myGen !== state.loadGen) return;
    showError(err?.message || String(err));
  }
}

function mountSpreadsheetShell(initialData, myGen) {
  clearMount();

  const isCsv = Boolean(initialData.isDelimited);
  let currentData = initialData;
  let selectedTd = null;
  let selectedText = "";
  let searchTimer = null;
  let isComposing = false;
  let xlRestoringScroll = false;
  let xlInitialScrollPending = Boolean(
    state.savedViewState && ((Number(state.savedViewState.scrollY) || 0) > 0 || (Number(state.savedViewState.scrollX) || 0) > 0)
  );

  function emitXlViewState(immediate = false) {
    scheduleSaveViewState(
      {
        xlSheet: state.xlSheet || "",
        xlPage: state.xlPage || 0,
        xlPageSize: state.xlPageSize || 50,
        xlHasHeader: Boolean(state.xlHasHeader),
        xlWrapCells: Boolean(state.xlWrapCells),
        xlSortCol: state.xlSortCol,
        xlSortDir: state.xlSortDir || "none",
        xlSearch: state.xlSearch || "",
        zoomMode: state.xlZoom === 1 ? "fit" : "custom",
        zoom: state.xlZoom || 1,
        scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
        scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
      },
      { immediate }
    );
  }

  function applyXlZoom() {
    const z = Number.isFinite(state.xlZoom) ? Math.min(2, Math.max(0.5, state.xlZoom)) : 1;
    state.xlZoom = z;
    canvas.style.zoom = z === 1 ? "" : String(z);
    const btn = document.getElementById("xlZoomReset");
    if (btn) {
      btn.textContent = `${Math.round(z * 100)}%`;
      btn.classList.toggle("rp-hidden", z === 1);
    }
  }

  els.controls.innerHTML = `
    <div class="rp-group">
      <input id="xlSearch" class="rp-input" style="width:142px;" placeholder="全局搜索全部行..." value="${escapeHtml(state.xlSearch)}" />
      <button class="rp-btn ${state.xlHasHeader ? "active" : ""}" id="xlHeaderToggle" title="将首行固定为冻结列标题（翻页与滚动时始终可见）">首行表头</button>
      <button class="rp-btn ${state.xlWrapCells ? "active" : ""}" id="xlWrapToggle" title="切换单行紧凑省略（推荐）或受限自动换行">${state.xlWrapCells ? "已换行" : "单行紧凑"}</button>
      ${
        isCsv
          ? `<select id="xlDelim" class="rp-input" title="CSV/TSV 分隔符" style="width:82px;padding:0 3px;">
              <option value="auto" ${state.xlDelimiter === "auto" ? "selected" : ""}>自动(${delimiterDisplayLabel(state.csvDetectedDelim)})</option>
              <option value="," ${state.xlDelimiter === "," ? "selected" : ""}>逗号 ,</option>
              <option value="\t" ${state.xlDelimiter === "\t" ? "selected" : ""}>制表 Tab</option>
              <option value=";" ${state.xlDelimiter === ";" ? "selected" : ""}>分号 ;</option>
              <option value="|" ${state.xlDelimiter === "|" ? "selected" : ""}>竖线 |</option>
            </select>`
          : ""
      }
    </div>
    <div class="rp-group">
      <button class="rp-btn" id="xlPrev">◀</button>
      <span class="rp-label" id="xlPageLbl">1/1</span>
      <button class="rp-btn" id="xlNext">▶</button>
      <select id="xlPageSize" class="rp-input" title="每页显示行数" style="width:72px;padding:0 3px;">
        <option value="50" ${state.xlPageSize === 50 ? "selected" : ""}>50行/页</option>
        <option value="100" ${state.xlPageSize === 100 ? "selected" : ""}>100行/页</option>
        <option value="200" ${state.xlPageSize === 200 ? "selected" : ""}>200行/页</option>
      </select>
      <button class="rp-btn ${state.xlZoom === 1 ? "rp-hidden" : ""}" id="xlZoomReset" title="点击恢复 100%（支持 Ctrl+滚轮缩放）">${Math.round((state.xlZoom || 1) * 100)}%</button>
    </div>
    <div class="rp-spacer"></div>
    <span class="rp-label" id="xlStats"></span>
  `;

  const layout = document.createElement("div");
  layout.className = "rp-xl-layout";

  const fbar = document.createElement("div");
  fbar.className = "rp-xl-formula";
  fbar.innerHTML = `
    <span id="xlRef" class="rp-xl-ref">A1</span>
    <div id="xlFx" class="rp-xl-fx">点击任意单元格查看完整内容 · 点击列标题可排序 · 拖动列边界可调宽</div>
    <button id="xlCopy" class="rp-btn">复制</button>
  `;

  const scroll = document.createElement("div");
  scroll.className = "rp-xl-scroll";
  const canvas = document.createElement("div");
  canvas.className = "rp-xl-canvas";
  scroll.appendChild(canvas);

  const sheetsBar = document.createElement("div");
  sheetsBar.className = "rp-xl-sheets";

  layout.appendChild(fbar);
  layout.appendChild(scroll);
  layout.appendChild(sheetsBar);
  els.mount.appendChild(layout);

  function renderSheetsBar(data) {
    sheetsBar.innerHTML = "";
    const names = data.sheetNames || [];
    if (names.length <= 1 && isCsv) {
      const info = document.createElement("span");
      info.className = "rp-label";
      info.textContent = `${data.activeSheet} · 分隔符: ${delimiterDisplayLabel(data.delimiter)} · 本地零延迟引擎`;
      sheetsBar.appendChild(info);
      return;
    }
    for (const name of names) {
      const tab = document.createElement("button");
      tab.className = "rp-sheet-tab" + (name === data.activeSheet ? " active" : "");
      tab.textContent = name;
      tab.addEventListener("click", () => {
        state.xlSheet = name;
        state.xlPage = 0;
        state.xlSortCol = -1;
        state.xlSortDir = "none";
        state.xlCustomWidths.clear();
        refreshGrid(true);
      });
      sheetsBar.appendChild(tab);
    }
  }

  function paintTable(data, searchTerm = state.xlSearch) {
    currentData = data;
    selectedTd = null;
    selectedText = "";
    const refReset = document.getElementById("xlRef");
    const fxReset = document.getElementById("xlFx");
    if (refReset) refReset.textContent = "A1";
    if (fxReset) {
      fxReset.textContent = "点击任意单元格查看完整内容 · 点击列标题可排序 · 拖动列边界可调宽";
      fxReset.title = "";
    }

    const prevBtn = document.getElementById("xlPrev");
    const nextBtn = document.getElementById("xlNext");
    const pageLbl = document.getElementById("xlPageLbl");
    const statsEl = document.getElementById("xlStats");

    if (prevBtn) prevBtn.disabled = data.page <= 0;
    if (nextBtn) nextBtn.disabled = data.page + 1 >= data.totalPages;
    if (pageLbl) pageLbl.textContent = `${(data.page || 0) + 1}/${data.totalPages || 1}`;

    const rows = data.rows || [];
    const matched = data.matchedRows ?? data.totalRows;
    if (statsEl) {
      const matchPrefix = String(searchTerm || "").trim() ? `命中 ${matched} / ` : "";
      const rangeStr =
        rows.length > 0
          ? `${data.page * data.pageSize + 1}–${data.page * data.pageSize + rows.length} · `
          : "";
      statsEl.textContent = `${rangeStr}${matchPrefix}共 ${data.totalRows} 行 × ${data.totalCols} 列`;
    }

    renderSheetsBar(data);

    if (data.totalCols === 0 || rows.length === 0) {
      canvas.innerHTML = `<div class="rp-xl-empty">${
        String(searchTerm || "").trim() ? "没有匹配当前搜索条件的数据行。" : "当前表格暂无数据行。"
      }</div>`;
      return;
    }

    const mergeStart = new Map();
    const mergeShadow = new Set();
    for (const m of data.merges || []) {
      mergeStart.set(`${m.s.r},${m.s.c}`, {
        rowspan: m.e.r - m.s.r + 1,
        colspan: m.e.c - m.s.c + 1,
      });
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (r === m.s.r && c === m.s.c) continue;
          mergeShadow.add(`${r},${c}`);
        }
      }
    }

    const table = document.createElement("table");
    table.className = "rp-xl-table" + (state.xlWrapCells ? " wrap-cells" : "");

    const rowHdrW = 50;
    const widths = (data.colWidths || []).map((w, idx) => state.xlCustomWidths.get(idx) ?? w);
    let totalW = rowHdrW + widths.reduce((a, b) => a + b, 0);

    const cg = document.createElement("colgroup");
    const c0 = document.createElement("col");
    c0.style.width = `${rowHdrW}px`;
    cg.appendChild(c0);
    const colEls = widths.map((w) => {
      const col = document.createElement("col");
      col.style.width = `${w}px`;
      cg.appendChild(col);
      return col;
    });
    table.style.width = `${totalW}px`;
    table.appendChild(cg);

    const thead = document.createElement("thead");
    const htr = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "corner-hdr";
    corner.textContent = "#";
    htr.appendChild(corner);

    const letters = data.colLetters || [];
    const headers = data.headers || [];
    const headerStyles = Array.isArray(data.headerStyles) ? data.headerStyles : [];
    const darkSurface = isDarkExcelSurface(scroll || canvas);
    for (let cIdx = 0; cIdx < letters.length; cIdx++) {
      const th = document.createElement("th");
      const isSorted = data.sortCol === cIdx && data.sortDir !== "none";
      th.className = "sortable" + (isSorted ? " sorted" : "");
      th.dataset.col = String(cIdx);
      const headerLabel = data.hasHeader && headers[cIdx] ? headers[cIdx] : "";
      const sortGlyph = isSorted ? (data.sortDir === "asc" ? "▲" : "▼") : "";
      if (data.hasHeader && headerStyles[cIdx]) {
        applyExcelCellStyle(th, headerStyles[cIdx], darkSurface);
      }

      const inner = document.createElement("div");
      inner.className = "rp-th-inner";
      inner.title = headerLabel
        ? `${letters[cIdx]} · ${headerLabel}（点击排序）`
        : `列 ${letters[cIdx]}（点击排序）`;
      inner.innerHTML = headerLabel
        ? `<span class="rp-th-col-tag">${escapeHtml(letters[cIdx])}</span><span class="rp-th-title">${escapeHtml(headerLabel)}</span>${
            sortGlyph ? `<span class="rp-th-sort">${sortGlyph}</span>` : ""
          }`
        : `<span class="rp-th-title" style="text-align:center;">${escapeHtml(letters[cIdx])}</span>${
            sortGlyph ? `<span class="rp-th-sort">${sortGlyph}</span>` : ""
          }`;

      const resizer = document.createElement("div");
      resizer.className = "rp-col-resizer";
      resizer.dataset.resizeCol = String(cIdx);

      th.appendChild(inner);
      th.appendChild(resizer);
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    table.appendChild(thead);

    // Header click = sort; resizer mousedown = smooth drag column width
    thead.addEventListener("click", (e) => {
      if (e.target.closest(".rp-col-resizer")) return;
      const th = e.target.closest("th[data-col]");
      if (!th) return;
      const col = Number(th.dataset.col);
      if (state.xlSortCol === col) {
        state.xlSortDir =
          state.xlSortDir === "asc" ? "desc" : state.xlSortDir === "desc" ? "none" : "asc";
        if (state.xlSortDir === "none") state.xlSortCol = -1;
      } else {
        state.xlSortCol = col;
        state.xlSortDir = "asc";
      }
      state.xlPage = 0;
      refreshGrid(false);
    });

    thead.addEventListener("mousedown", (e) => {
      const handle = e.target.closest(".rp-col-resizer");
      if (!handle) return;
      e.preventDefault();
      e.stopPropagation();
      const cIdx = Number(handle.dataset.resizeCol);
      const startX = e.clientX;
      const startW = widths[cIdx] || 120;
      handle.classList.add("dragging");

      const onMove = (mv) => {
        const nextW = Math.max(64, Math.min(560, startW + (mv.clientX - startX)));
        const delta = nextW - widths[cIdx];
        widths[cIdx] = nextW;
        totalW += delta;
        state.xlCustomWidths.set(cIdx, nextW);
        colEls[cIdx].style.width = `${nextW}px`;
        table.style.width = `${totalW}px`;
      };
      const onUp = () => {
        handle.classList.remove("dragging");
        window.removeEventListener("mousemove", onMove);
        window.removeEventListener("mouseup", onUp);
      };
      window.addEventListener("mousemove", onMove);
      window.addEventListener("mouseup", onUp);
    });

    // Build all body rows via DocumentFragment + ONE delegated click listener
    const tbody = document.createElement("tbody");
    const frag = document.createDocumentFragment();
    const kw = String(searchTerm || "").trim().toLowerCase();

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      const tr = document.createElement("tr");
      const rh = document.createElement("td");
      rh.className = "row-hdr";
      rh.textContent = String(row.rowNumber);
      tr.appendChild(rh);

      const cells = row.cells || [];
      for (let cIdx = 0; cIdx < cells.length; cIdx++) {
        const k = `${rIdx},${cIdx}`;
        if (mergeShadow.has(k)) continue;
        const cell = cells[cIdx];
        const td = document.createElement("td");
        td.dataset.r = String(rIdx);
        td.dataset.c = String(cIdx);
        const m = mergeStart.get(k);
        if (m) {
          if (m.rowspan > 1) td.rowSpan = m.rowspan;
          if (m.colspan > 1) td.colSpan = m.colspan;
        }
        const txt = cell ? cell.w : "";
        const inner = document.createElement("div");
        inner.className = "rp-xl-cell-inner";
        if (cell && cell.t === "b") {
          const pill = document.createElement("span");
          pill.className = "rp-bool-pill " + (txt === "TRUE" ? "is-true" : "is-false");
          pill.textContent = txt;
          inner.appendChild(pill);
        } else {
          inner.textContent = txt;
        }
        td.appendChild(inner);
        if (txt && txt.length > 18) td.title = txt.length > 400 ? `${txt.slice(0, 400)}...` : txt;
        if (cell && cell.t === "n") td.classList.add("num");
        if (cell && cell.s) applyExcelCellStyle(td, cell.s, darkSurface);
        if (kw && txt.toLowerCase().includes(kw)) td.classList.add("hit");
        tr.appendChild(td);
      }
      frag.appendChild(tr);
    }
    tbody.appendChild(frag);
    table.appendChild(tbody);

    // Single delegated click handler for all cells
    tbody.addEventListener("click", (e) => {
      const td = e.target.closest("td[data-r]");
      if (!td) return;
      const rIdx = Number(td.dataset.r);
      const cIdx = Number(td.dataset.c);
      const row = currentData.rows?.[rIdx];
      const cell = row?.cells?.[cIdx];
      if (!row) return;
      if (selectedTd) selectedTd.classList.remove("selected");
      selectedTd = td;
      td.classList.add("selected");
      const colName =
        currentData.hasHeader && currentData.headers?.[cIdx]
          ? `${currentData.colLetters[cIdx]} (${currentData.headers[cIdx]})`
          : currentData.colLetters[cIdx] || "";
      const txt = cell ? cell.w : "";
      selectedText = cell?.f ? `${cell.f}\n=> ${txt}` : txt;
      const refEl = document.getElementById("xlRef");
      const fxEl = document.getElementById("xlFx");
      if (refEl) refEl.textContent = `${currentData.colLetters[cIdx] || ""}${row.rowNumber}`;
      if (fxEl) {
        fxEl.textContent = selectedText ? selectedText : "(空)";
        fxEl.title = colName;
      }
    });

    canvas.replaceChildren(table);
    if (xlInitialScrollPending) {
      xlInitialScrollPending = false;
      const sy = Math.max(0, Math.round(Number(state.savedViewState?.scrollY) || 0));
      const sx = Math.max(0, Math.round(Number(state.savedViewState?.scrollX) || 0));
      xlRestoringScroll = true;
      requestAnimationFrame(() => {
        scroll.scrollTop = sy;
        scroll.scrollLeft = sx;
        setTimeout(() => {
          xlRestoringScroll = false;
        }, 60);
      });
    } else {
      scroll.scrollTop = 0;
    }
  }

  let gridSeq = 0;
  async function refreshGrid(showSpinner = false) {
    const myQuery = ++gridSeq;
    const searchSnap = state.xlSearch;
    if (showSpinner && !isCsv) showLoading("正在加载数据...");
    try {
      const next = await fetchSpreadsheetData(myGen);
      if (!next || myGen !== state.loadGen || myQuery !== gridSeq) return;
      state.xlPage = next.page || 0;
      hideLoading();
      paintTable(next, searchSnap);
      emitXlViewState(false);
    } catch (err) {
      if (myGen !== state.loadGen || myQuery !== gridSeq) return;
      hideLoading();
      showNotice(`表格加载失败：${err?.message || err}`);
    }
  }

  paintTable(initialData, state.xlSearch);

  // Wire persistent toolbar controls once (search input NEVER loses focus while typing!)
  const searchInput = document.getElementById("xlSearch");
  searchInput?.addEventListener("compositionstart", () => {
    isComposing = true;
  });
  searchInput?.addEventListener("compositionend", (e) => {
    isComposing = false;
    state.xlSearch = e.target.value;
    state.xlPage = 0;
    gridSeq++; // Immediately invalidate any in-flight response during debounce window
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => refreshGrid(false), 120);
  });
  searchInput?.addEventListener("input", (e) => {
    if (isComposing) return;
    state.xlSearch = e.target.value;
    state.xlPage = 0;
    gridSeq++; // Immediately invalidate any in-flight response during debounce window
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => refreshGrid(false), isCsv ? 100 : 180);
  });

  document.getElementById("xlHeaderToggle")?.addEventListener("click", () => {
    state.xlHasHeader = !state.xlHasHeader;
    state.xlPage = 0;
    const btn = document.getElementById("xlHeaderToggle");
    btn?.classList.toggle("active", state.xlHasHeader);
    refreshGrid(false);
  });

  document.getElementById("xlWrapToggle")?.addEventListener("click", () => {
    state.xlWrapCells = !state.xlWrapCells;
    const tbl = canvas.querySelector(".rp-xl-table");
    tbl?.classList.toggle("wrap-cells", state.xlWrapCells);
    const btn = document.getElementById("xlWrapToggle");
    if (btn) {
      btn.classList.toggle("active", state.xlWrapCells);
      btn.textContent = state.xlWrapCells ? "已换行" : "单行紧凑";
    }
    emitXlViewState(false);
  });

  document.getElementById("xlDelim")?.addEventListener("change", (e) => {
    state.xlDelimiter = e.target.value;
    state.xlPage = 0;
    state.xlSortCol = -1;
    state.xlSortDir = "none";
    state.xlCustomWidths.clear();
    state.csvParsed = null;
    refreshGrid(false);
  });

  document.getElementById("xlPageSize")?.addEventListener("change", (e) => {
    state.xlPageSize = Number(e.target.value) || 50;
    state.xlPage = 0;
    refreshGrid(false);
  });

  document.getElementById("xlPrev")?.addEventListener("click", () => {
    if (state.xlPage <= 0) return;
    state.xlPage = Math.max(0, state.xlPage - 1);
    refreshGrid(false);
  });

  document.getElementById("xlNext")?.addEventListener("click", () => {
    if (state.xlPage + 1 >= (currentData.totalPages || 1)) return;
    state.xlPage += 1;
    refreshGrid(false);
  });

  document.getElementById("xlCopy")?.addEventListener("click", async () => {
    if (!selectedText) return;
    const ok = await copyTextReliably(selectedText);
    if (ok) showNotice("单元格内容已复制到剪贴板 ✓");
  });

  const onXlScroll = () => {
    if (xlRestoringScroll || document.hidden || scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    emitXlViewState(false);
  };
  scroll.addEventListener("scroll", onXlScroll, { passive: true });
  const onXlWheel = createCtrlWheelZoomHandler((step) => {
    state.xlZoom = clampZoomStep(state.xlZoom || 1, step, 0.5, 2.0);
    applyXlZoom();
    emitXlViewState(false);
  });
  scroll.addEventListener("wheel", onXlWheel, { passive: false });
  document.getElementById("xlZoomReset")?.addEventListener("click", () => {
    state.xlZoom = 1;
    applyXlZoom();
    emitXlViewState(false);
  });
  applyXlZoom();

  state.activeViewCapture = () => {
    if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    state.liveViewState = {
      ...(state.liveViewState || {}),
      xlSheet: state.xlSheet || "",
      xlPage: state.xlPage || 0,
      xlPageSize: state.xlPageSize || 50,
      xlHasHeader: Boolean(state.xlHasHeader),
      xlWrapCells: Boolean(state.xlWrapCells),
      xlSortCol: state.xlSortCol,
      xlSortDir: state.xlSortDir || "none",
      xlSearch: state.xlSearch || "",
      zoomMode: state.xlZoom === 1 ? "fit" : "custom",
      zoom: state.xlZoom || 1,
      scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
    };
  };
  state.activeViewRestore = () => {
    const vs = state.liveViewState || state.savedViewState;
    if (!vs) return;
    const sy = Math.max(0, Math.round(Number(vs.scrollY) || 0));
    const sx = Math.max(0, Math.round(Number(vs.scrollX) || 0));
    if (sy > 0 || sx > 0) {
      xlRestoringScroll = true;
      scroll.scrollTop = sy;
      scroll.scrollLeft = sx;
      setTimeout(() => {
        xlRestoringScroll = false;
      }, 60);
    }
  };

  const disposeXlPan = attachSpacePan(scroll);
  state.cleanup = () => {
    disposeXlPan();
    clearTimeout(searchTimer);
    scroll.removeEventListener("scroll", onXlScroll);
    scroll.removeEventListener("wheel", onXlWheel);
  };
}

// =========================================================================
// Multi-File Session Tabs & Configurable Max Open Tabs (v1.4.0)
// =========================================================================

function ensureOptimisticTab(file) {
  if (!file || !file.resourceUri) return;
  const exists = state.sessionTabs.some((t) => t.resourceUri === file.resourceUri);
  if (!exists) {
    state.sessionTabs.push({
      resourceUri: file.resourceUri,
      name: file.name || "Untitled",
      ext: extOf(file.name),
      pinned: false,
      hasCachedBlob: false,
    });
    const maxTabs = state.settings?.maxOpenTabs || 3;
    while (state.sessionTabs.length > maxTabs) {
      const idx = state.sessionTabs.findIndex(
        (t) => !t.pinned && t.resourceUri !== file.resourceUri
      );
      if (idx >= 0) state.sessionTabs.splice(idx, 1);
      else break;
    }
  }
}

// Single authoritative commit funnel for ALL server session snapshots (retires superseded epochs so late old-server replies can never roll back state!)
function applySessionSnapshot(res, { reconcile = false, preserveOptimisticUri = null, skipHtmlAutoTransition = false } = {}) {
  if (!res || typeof res !== "object") return false;
  if (typeof res.serverEpoch === "string" && res.serverEpoch) {
    if (state.retiredEpochs.has(res.serverEpoch)) {
      return false;
    }
    if (state.lastServerEpoch && state.lastServerEpoch !== res.serverEpoch) {
      state.retiredEpochs.add(state.lastServerEpoch);
      state.lastTabRev = 0;
    }
    state.lastServerEpoch = res.serverEpoch;
  }
  if (typeof res.tabRev === "number") {
    if (res.tabRev < state.lastTabRev) {
      return false;
    }
    state.lastTabRev = res.tabRev;
    if (els.root) els.root.dataset.lastTabRev = String(state.lastTabRev);
  }
  if (res.settings) {
    state.settings = { ...state.settings, ...res.settings };
    markSettingsHydrated();
    if (!skipHtmlAutoTransition && state.category === "html") {
      if (
        state.htmlInteractive &&
        state.settings.defaultTrustHtmlInteractive === false &&
        !hasExplicitUserInteractiveOptIn(state.file, state.loadGen, state.htmlContentVer)
      ) {
        state.htmlInteractive = false;
        teardownInteractiveHtml();
        if (typeof state.rawText === "string") renderHtmlSafeStatic();
      } else if (
        !state.htmlInteractive &&
        state.settings.defaultTrustHtmlInteractive !== false &&
        !state.userExitedInteractiveForCurrentDoc &&
        isCurrentLoadHostVerified(state.file, state.loadGen, state.htmlContentVer) &&
        typeof state.rawText === "string"
      ) {
        // Late settings hydration succeeded after initial fail-closed Safe Static mount -> seamlessly upgrade!
        state.htmlInteractive = true;
        showNotice("");
        void mountNativeHtmlDocument(false);
      } else if (state.htmlMounted) {
        updateHtmlHud();
      }
    }
  }
  if (Array.isArray(res.tabs)) {
    state.sessionTabs = res.tabs.slice();
    // Only keep an unconfirmed optimistic tab when explicitly requested for an in-flight local open
    if (preserveOptimisticUri && state.file?.resourceUri === preserveOptimisticUri) {
      ensureOptimisticTab(state.file);
    }
    if (reconcile && state.file?.resourceUri) {
      const isLocalFallbackUri = /^local-(?:confirmed|picked|link):\/\//i.test(state.file.resourceUri);
      const stillOpen = state.sessionTabs.some((t) => t.resourceUri === state.file.resourceUri);
      if (!stillOpen && !isLocalFallbackUri) {
        state.loadGen++;
        state.localNavHistory = [];
        state.localNavToken = "";
        syncLocalNavBackBtn();
        state.hostVerifiedRead = null;
        state.userInteractiveOptIn = null;
        state.htmlInteractive = false;
        if (state.htmlMounted) teardownInteractiveHtml();
        hideLoading();
        clearMount();
        if (els.controls) els.controls.innerHTML = "";
        state.loadedUri = null;
        state.file = null;
        state.rawText = "";
        state.rawBase64 = "";
        state.rawBytes = null;
        state.sessionBlobKey = null;
        state.sessionBlobPromise = null;
        state.pptBlobKey = null;
        state.xlCacheKey = null;
        state.csvRawText = null;
        state.csvParsed = null;
        state.savedViewState = null;
        state.liveViewState = {};
        state.contentKey = "";
        state.activeViewCapture = null;
        state.activeViewRestore = null;
        clearTimeout(state.viewStateSaveTimer);
        state.viewStateSaveTimer = null;
        state.viewStateDirty = false;
        const fallback = state.sessionTabs[state.sessionTabs.length - 1];
        if (fallback?.resourceUri) {
          void loadFile({
            ...fallback,
            resourceUri: fallback.resourceUri,
            name: fallback.name,
          });
        } else {
          if (els.badge) {
            els.badge.textContent = "FILE";
            delete els.badge.dataset.cat;
          }
          if (els.filename) {
            els.filename.textContent = "未打开文件";
            els.filename.title = "";
          }
          showNotice("");
          if (els.mount) {
            els.mount.innerHTML = `
              <div class="rp-center-card">
                <div class="rp-card-box">
                  <div class="rp-error-title">当前无打开的预览文件</div>
                  <p style="margin:6px 0 0;opacity:0.78;font-size:13px;">点击工作区文件或让 Agent 预览文件即可重新打开。</p>
                </div>
              </div>
            `;
          }
        }
      }
    }
  }
  syncSessionUi();
  return true;
}

async function syncSavedHtmlCrossTab(file, snapshotText) {
  if (!file?.resourceUri) return;
  try {
    // Advance server fenceToken FIRST via invalidate_blob so any in-flight older attach_blob/attach_chunk is fenced out!
    const inv = await callTool("app_session_tabs", {
      action: "invalidate_blob",
      resourceUri: file.resourceUri,
    });
    applySessionSnapshot(inv, { reconcile: false });
    const fencedGen = typeof inv?.contentGen === "string" && inv.contentGen ? inv.contentGen : null;
    if (!fencedGen) return;
    await cacheTabBlobSafely(file, { text: snapshotText }, state.loadGen, state.htmlContentVer, {
      ignoreGenCheck: true,
      expectedContentGen: fencedGen,
    });
  } catch {
    // old blob already invalidated or unreachable
  }
}

async function verifyHostWriteByReadback(uri, expectedText) {
  try {
    const res = await app.readServerResource({ uri });
    const item = res?.contents?.[0];
    if (!item) return false;
    const expected = String(expectedText ?? "");
    if (typeof item.blob === "string") {
      const actualBytes = base64ToUint8Array(item.blob);
      const expectedBytes = new TextEncoder().encode(expected);
      if (actualBytes.length !== expectedBytes.length) return false;
      for (let i = 0; i < actualBytes.length; i++) {
        if (actualBytes[i] !== expectedBytes[i]) return false;
      }
      return true;
    }
    if (typeof item.text === "string") {
      return item.text === expected;
    }
    return false;
  } catch {
    return false;
  }
}

function invalidateAndRecacheHtml(file, snapshotText, myGen, { hostWriteVerified = false } = {}) {
  state.rawText = snapshotText;
  state.rawBytes = new TextEncoder().encode(snapshotText);
  state.rawBase64 = uint8ArrayToBase64(state.rawBytes);
  state.sessionBlobKey = null;
  const prevVer = state.htmlContentVer;
  const nextVer = ++state.htmlContentVer;
  // Content changed: ALWAYS revoke prior interactive opt-in — saving never authorizes script execution on new content!
  state.userInteractiveOptIn = null;
  state.htmlInteractive = false;
  // Bind host-read credential strictly to contentVer: only advance after verified host readback on exact prior (uri, gen, prevVer), else revoke!
  const prevHostOk =
    hostWriteVerified &&
    state.hostVerifiedRead &&
    state.hostVerifiedRead.uri === file.resourceUri &&
    state.hostVerifiedRead.gen === myGen &&
    state.hostVerifiedRead.contentVer === prevVer;
  state.hostVerifiedRead = prevHostOk ? { uri: file.resourceUri, gen: myGen, contentVer: nextVer } : null;
  state.sessionBlobPromise = (async () => {
    try {
      // Advance server fenceToken FIRST so any slower in-flight initial cache upload can NEVER overwrite this save!
      const inv = await callTool("app_session_tabs", {
        action: "invalidate_blob",
        resourceUri: file.resourceUri,
      });
      applySessionSnapshot(inv, { reconcile: false });
      const fencedGen = typeof inv?.contentGen === "string" && inv.contentGen ? inv.contentGen : null;
      if (!fencedGen) return null;
      return await cacheTabBlobSafely(file, { text: snapshotText }, myGen, nextVer, {
        expectedContentGen: fencedGen,
      });
    } catch {
      return null;
    }
  })();
}

async function cacheTabBlobSafely(
  file,
  item,
  myGen,
  myContentVer = state.htmlContentVer,
  { ignoreGenCheck = false, expectedContentGen = null } = {}
) {
  if (!file?.resourceUri || !item) return null;
  // Mandatory server fenceToken: never send an unfenced blob write!
  if (typeof expectedContentGen !== "string" || !expectedContentGen) return null;
  if (!ignoreGenCheck && (myGen !== state.loadGen || myContentVer !== state.htmlContentVer)) return null;
  const isText = typeof item.text === "string";
  const bytes = isText
    ? new TextEncoder().encode(item.text)
    : item._bytes || base64ToUint8Array(item.blob);

  // Allow 0-byte text saves ("") to overwrite old cached HTML; skip empty binary blobs or files > MAX_MCP_APP_BYTES (50 MiB)
  if (!bytes || (!isText && bytes.length === 0) || bytes.length > MAX_MCP_APP_BYTES) return null;

  const CHUNK_BYTES = 420 * 1024; // ~560 KB base64 -> always well below 1 MiB MCP tool limit
  if (bytes.length <= CHUNK_BYTES) {
    const res = await callTool("app_session_tabs", {
      action: "attach_blob",
      resourceUri: file.resourceUri,
      isText,
      expectedContentGen,
      ...(isText ? { text: item.text } : { base64: item.blob || uint8ArrayToBase64(bytes) }),
    });
    const accepted = applySessionSnapshot(res, { reconcile: false });
    if (!accepted || res?.stale) return null;
    if (!ignoreGenCheck && myGen === state.loadGen && myContentVer === state.htmlContentVer && res?.blobKey) {
      state.sessionBlobKey = res.blobKey;
    }
    return res?.blobKey || null;
  }

  const uploadId = `t_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  const totalChunks = Math.ceil(bytes.length / CHUNK_BYTES);
  let finalKey = null;
  for (let i = 0; i < totalChunks; i++) {
    if (!ignoreGenCheck && (myGen !== state.loadGen || myContentVer !== state.htmlContentVer)) return null;
    const slice = bytes.subarray(i * CHUNK_BYTES, Math.min(bytes.length, (i + 1) * CHUNK_BYTES));
    const res = await callTool("app_session_tabs", {
      action: "attach_chunk",
      uploadId,
      resourceUri: file.resourceUri,
      isText,
      ...(i === 0 ? { expectedContentGen } : {}),
      chunkIndex: i,
      totalChunks,
      base64: uint8ArrayToBase64(slice),
    });
    const accepted = applySessionSnapshot(res, { reconcile: false });
    if (!accepted || res?.stale) return null;
    if (res?.blobKey) finalKey = res.blobKey;
  }
  if (!ignoreGenCheck && myGen === state.loadGen && myContentVer === state.htmlContentVer && finalKey) {
    state.sessionBlobKey = finalKey;
  }
  return finalKey;
}

function syncSessionUi() {
  if (state.htmlMounted) updateHtmlHud();
}

async function readResourceWithSessionFallback(file, myGen) {
  // Step 1: Register tiny metadata immediately so EVERY file type & size always appears in the tab bar!
  ensureOptimisticTab(file);
  syncSessionUi();
  const regPromise = callTool("app_session_tabs", {
    action: "register",
    resourceUri: file.resourceUri,
    name: file.name || "Untitled",
  })
    .then((reg) => {
      if (myGen !== state.loadGen) return null;
      applySessionSnapshot(reg, { reconcile: false });
      return typeof reg?.contentGen === "string" && reg.contentGen ? reg.contentGen : null;
    })
    .catch(() => null);

  let hostReadErr = null;
  try {
    const res = await app.readServerResource({ uri: file.resourceUri });
    if (myGen !== state.loadGen) return null;
    const item = res?.contents?.[0];
    const hasText = item && typeof item.text === "string";
    const hasNonEmptyBlob = item && typeof item.blob === "string" && item.blob.trim().length > 0;
    if (hasText || hasNonEmptyBlob) {
      const hostUriMatches = !item.uri || item.uri === file.resourceUri;
      const isHostFileUri =
        typeof file.resourceUri === "string" &&
        /^antigravity-file:\/\/[^\s\u0000-\u001f]+$/i.test(file.resourceUri);
      if (hostUriMatches && isHostFileUri) {
        state.hostVerifiedRead = { uri: file.resourceUri, gen: myGen, contentVer: state.htmlContentVer };
      }
      // Capture content version BEFORE awaiting register AND bind to server's registered fenceToken!
      const initialContentVer = state.htmlContentVer;
      state.sessionBlobPromise = regPromise
        .then((regContentGen) =>
          regContentGen
            ? cacheTabBlobSafely(file, item, myGen, initialContentVer, {
                expectedContentGen: regContentGen,
              })
            : null
        )
        .catch(() => null);
      return item;
    }
    hostReadErr = new Error("宿主 resources/read 返回空内容");
  } catch (err) {
    if (myGen !== state.loadGen) return null;
    hostReadErr = normalizeResourceError(err, "宿主读取失败");
  }

  // Step 2: ONLY when host failure classifies as "oversize" AND reports Antigravity's exact 10 MiB cap,
  // probe authorized local workspaces. A clean unique match (found=true, !ambiguous, !scanIncomplete) auto-loads
  // via immutable FD snapshot (HTML stays Safe Static unless clicked); ambiguous/incomplete matches surface a
  // bounded explicit candidate picker (NEVER auto-loaded).
  let resolveExtra = {};
  let confirmCandidate = null;
  let autoLoadCandidate = null;
  let confirmCandidates = null;
  const oversizeInfo = shouldProbeHostLargeFile(file, hostReadErr);
  if (oversizeInfo) {
    if (oversizeInfo.actualBytes > MAX_MCP_APP_BYTES) {
      resolveExtra = { overLocalCapBytes: oversizeInfo.actualBytes };
    } else {
      try {
        showLoading(`文件大于 10 MiB，正在查找已授权工作区中的匹配文件...`);
        const probed = await callTool("app_probe_large_file", {
          resourceUri: file.resourceUri,
          name: file.name || "",
          expectedBytes: oversizeInfo.actualBytes,
        });
        if (myGen !== state.loadGen) return null;
        if (probed?.found && !probed.ambiguous && !probed.scanIncomplete && probed.confirmToken) {
          confirmCandidate = {
            confirmToken: probed.confirmToken,
            hostResourceUri: file.resourceUri,
            displayHint: probed.displayHint || file.name || "",
            totalBytes: Number(probed.totalBytes || oversizeInfo.actualBytes),
            mtimeIso: probed.mtimeIso || "",
            name: file.name || "",
            ext: probed.ext || state.ext,
            matchScope: probed.matchScope || "",
          };
          autoLoadCandidate = confirmCandidate;
          resolveExtra = {
            candidateHint: confirmCandidate.displayHint,
            candidateBytes: confirmCandidate.totalBytes,
            candidateMtime: confirmCandidate.mtimeIso,
          };
        } else {
          const list = Array.isArray(probed?.candidates)
            ? probed.candidates
                .filter((c) => c && c.confirmToken)
                .slice(0, 5)
                .map((c) => ({
                  confirmToken: String(c.confirmToken),
                  hostResourceUri: file.resourceUri,
                  displayHint: String(c.displayHint || file.name || ""),
                  totalBytes: Number(c.totalBytes || oversizeInfo.actualBytes),
                  mtimeIso: String(c.mtimeIso || ""),
                  name: file.name || "",
                  ext: String(c.ext || state.ext),
                }))
            : [];
          if (list.length > 0) {
            confirmCandidates = list;
            resolveExtra.candidateListCount = list.length;
          }
          if (probed?.ambiguous) {
            resolveExtra.ambiguousCount = Number(probed.matchCount) || Math.max(2, list.length);
            if (probed?.scanIncomplete) resolveExtra.scanIncomplete = true;
          } else if (probed?.scanIncomplete) {
            resolveExtra.scanIncomplete = true;
          }
        }
      } catch {
        if (myGen !== state.loadGen) return null;
        // Fall through cleanly to structured error display
      }
    }
    // Host explicitly reported this URI exceeds 10 MiB: do NOT fall back to a stale <10 MiB session tab blob!
    const showLocalPicker = !resolveExtra?.overLocalCapBytes;
    const outErr = new Error(
      formatResourceReadFailure(file, hostReadErr, null, {
        ...resolveExtra,
        allowLocalPicker: showLocalPicker,
      })
    );
    outErr._showLocalPicker = showLocalPicker;
    outErr._confirmCandidate = confirmCandidate;
    outErr._autoLoadCandidate = autoLoadCandidate;
    outErr._confirmCandidates = confirmCandidates;
    throw outErr;
  }

  // Fallback to cached session tab blob (handles host-scoped antigravity-file:// URIs across tab switches);
  // if cache lookup OR chunked fetch fails, ALWAYS surface the real host error instead of losing hostReadErr!
  try {
    const cached = await callTool("app_session_tabs", {
      action: "get",
      resourceUri: file.resourceUri,
    });
    if (myGen !== state.loadGen) return null;
    if (cached?.chunked && cached.cacheKey) {
      const full = await fetchChunkedBinary(
        cached.cacheKey,
        cached.totalBytes,
        cached.chunkSize || 524288,
        myGen
      );
      if (myGen !== state.loadGen) return null;
      if (!full) {
        throw new Error("分块缓存内容不完整");
      }
      if (cached.blobKey) state.sessionBlobKey = cached.blobKey;
      if (cached.isText) return { text: decodeUtf8(full) };
      return { blob: uint8ArrayToBase64(full), _bytes: full };
    }
    if (typeof cached?.text === "string") {
      if (cached.blobKey) state.sessionBlobKey = cached.blobKey;
      return { text: cached.text };
    }
    if (typeof cached?.base64 === "string" && cached.base64.trim().length > 0) {
      if (cached.blobKey) state.sessionBlobKey = cached.blobKey;
      return { blob: cached.base64 };
    }
    throw new Error("缓存内容缺失");
  } catch (cacheErr) {
    if (myGen !== state.loadGen) return null;
    const showLocalPicker = !resolveExtra?.overLocalCapBytes;
    const outErr = new Error(
      formatResourceReadFailure(file, hostReadErr, cacheErr, {
        ...resolveExtra,
        allowLocalPicker: showLocalPicker,
      })
    );
    outErr._showLocalPicker = showLocalPicker;
    outErr._confirmCandidate = confirmCandidate;
    outErr._autoLoadCandidate = autoLoadCandidate;
    outErr._confirmCandidates = confirmCandidates;
    throw outErr;
  }
}

// =========================================================================
// Main File Loader (Antigravity `antigravity-file://` via `resources/read`)
// =========================================================================

async function renderLoadedState(myGen) {
  if (myGen !== state.loadGen) return;
  state.contentKey = computeFastContentKey();
  const restoredVS = await fetchSavedViewState(state.file, state.contentKey, myGen);
  if (myGen !== state.loadGen) return;
  applySavedViewStateToDefaults(restoredVS);

  if (state.category === "html") {
    await waitForInitialSettings(350);
    if (myGen !== state.loadGen) return;
    if (canEnterInteractiveHtml(state.file, myGen, state.htmlContentVer)) {
      state.htmlInteractive = true;
      await mountNativeHtmlDocument(false);
    } else {
      state.htmlInteractive = false;
      state.userInteractiveOptIn = null;
      renderHtmlSafeStatic();
    }
  } else if (state.category === "ppt") {
    await renderPptFlow("auto", myGen);
  } else if (state.category === "word") {
    if (state.ext === ".docx") {
      await renderDocxFast(myGen);
    } else {
      await renderWordOfficePdf(myGen);
    }
  } else if (state.category === "excel") {
    await renderExcelFlow(state.xlSheet, state.xlPage, state.xlPageSize, myGen);
  } else if (state.category === "pdf") {
    await mountPdfBytesViewer(getRawBytes(), { engine: "PDF.js" }, "pdf", myGen);
  } else if (state.category === "image") {
    renderImageViewer();
  } else {
    hideLoading();
    clearMount();
    const wrap = document.createElement("div");
    wrap.className = "rp-source-wrap";
    const ta = document.createElement("textarea");
    ta.className = "rp-source-editor";
    ta.readOnly = true;
    ta.value = state.rawText || decodeUtf8(getRawBytes());
    let textZoom =
      state.savedViewState?.zoomMode !== "fit" &&
      state.savedViewState?.zoom != null &&
      Number.isFinite(Number(state.savedViewState.zoom)) &&
      Number(state.savedViewState.zoom) >= 0.5 &&
      Number(state.savedViewState.zoom) <= 2.5
        ? Number(state.savedViewState.zoom)
        : 1;
    const applyTextZoom = () => {
      ta.style.fontSize = textZoom === 1 ? "" : `${Math.round(13 * textZoom * 10) / 10}px`;
    };
    applyTextZoom();
    wrap.appendChild(ta);
    els.mount.appendChild(wrap);
    const onTaScroll = () => {
      if (document.hidden || ta.clientHeight <= 40 || ta.clientWidth <= 40) return;
      scheduleSaveViewState({ scrollY: Math.max(0, Math.round(ta.scrollTop || 0)) });
    };
    const onTaWheel = createCtrlWheelZoomHandler((step) => {
      textZoom = clampZoomStep(textZoom, step, 0.5, 2.5);
      applyTextZoom();
      scheduleSaveViewState({ zoomMode: textZoom === 1 ? "fit" : "custom", zoom: textZoom });
    });
    ta.addEventListener("scroll", onTaScroll, { passive: true });
    ta.addEventListener("wheel", onTaWheel, { passive: false });
    const disposeTaPan = attachSpacePan(ta);
    state.activeViewCapture = () => {
      if (ta.clientHeight <= 40 || ta.clientWidth <= 40) return;
      state.liveViewState = {
        ...(state.liveViewState || {}),
        scrollY: Math.max(0, Math.round(ta.scrollTop || 0)),
        zoomMode: textZoom === 1 ? "fit" : "custom",
        zoom: textZoom,
      };
    };
    state.activeViewRestore = () => {
      const sy = Math.max(0, Math.round(Number((state.liveViewState || state.savedViewState)?.scrollY) || 0));
      if (sy > 0) ta.scrollTop = sy;
    };
    state.cleanup = () => {
      disposeTaPan();
      ta.removeEventListener("scroll", onTaScroll);
      ta.removeEventListener("wheel", onTaWheel);
    };
    if (Number(state.savedViewState?.scrollY) > 0) {
      requestAnimationFrame(() => {
        ta.scrollTop = Number(state.savedViewState.scrollY);
      });
    }
  }
}

function resetLocalSessionState(name, resourceUri, ext, category) {
  if (state.file?.resourceUri) {
    captureAndFlushViewState();
  }
  clearTimeout(state.viewStateSaveTimer);
  state.viewStateSaveTimer = null;
  state.viewStateDirty = false;
  state.lastViewStateFlushAt = 0;
  state.lastViewStateFlushSig = "";
  state.savedViewState = null;
  state.liveViewState = {};
  state.contentKey = "";
  state.activeViewCapture = null;
  state.activeViewRestore = null;
  state.hostVerifiedRead = null;
  state.userInteractiveOptIn = null;
  state.userExitedInteractiveForCurrentDoc = false;
  state.activeRetryHandler = null;
  state.activeAllowLocalPicker = false;
  if (state.htmlMounted) teardownInteractiveHtml();
  clearMount();
  if (els.controls) els.controls.innerHTML = "";

  state.loadedUri = resourceUri;
  state.file = { name, resourceUri };
  state.ext = ext;
  state.category = category;
  state.htmlInteractive = false;
  state.htmlStaticMode = "auto";
  state.htmlStaticZoom = "fit";
  state.htmlMode = "auto";
  state.htmlInteractiveZoom = "fit";
  state.pptBlobKey = null;
  state.pptSlideIdx = 0;
  state.pptZoom = "fit";
  state.pptShowThumbs = false;
  state.pptShowNotes = false;
  state.docxZoom = "fit";
  state.pdfZoom = "fit";
  state.imgZoom = "fit";
  state.imgChecker = true;
  state.svgShowSource = false;
  state.sessionBlobKey = null;
  state.sessionBlobPromise = null;
  state.serverBackedBlobKey = null;
  state.serverBackedBytes = 0;
  state.xlCacheKey = null;
  state.xlSheet = null;
  state.xlPage = 0;
  state.xlPageSize = 50;
  state.xlWrapCells = false;
  state.xlHasHeader = isDelimitedExt(ext);
  state.xlSortCol = -1;
  state.xlSortDir = "none";
  state.xlDelimiter = "auto";
  state.xlSearch = "";
  state.xlZoom = 1;
  state.xlCustomWidths.clear();
  state.csvRawText = null;
  state.csvParsed = null;
  state.rawBase64 = "";
  state.rawBytes = null;
  state.rawText = "";
  state.localNavToken = "";

  if (els.badge) {
    els.badge.textContent = isDelimitedExt(ext) ? ext.slice(1).toUpperCase() : badgeLabel(category);
    els.badge.dataset.cat = category;
  }
  if (els.filename) {
    els.filename.textContent = name;
    els.filename.title = name;
  }
  syncLocalNavBackBtn();
  showNotice("");
}

async function loadConfirmedLargeFile(candidate, opts = {}) {
  if (!candidate?.confirmToken) return;
  const autoLoaded = Boolean(opts?.autoLoaded);
  state.localNavHistory = [];
  const confirmGen = ++state.loadGen;
  const name = candidate.name || state.file?.name || "large_file";
  // Independent confirmed session URI so original host antigravity-file:// session cache is NEVER polluted!
  const confirmedUri = `local-confirmed://${Date.now()}_${Math.random().toString(36).slice(2, 8)}/${encodeURIComponent(name)}`;
  const ext = candidate.ext || extOf(name);
  const category = categoryOf(ext);
  resetLocalSessionState(name, confirmedUri, ext, category);
  const hostUri = candidate.hostResourceUri || "";
  state.activeAllowLocalPicker = true;
  state.activeRetryHandler = hostUri
    ? () => {
        state.loadedUri = null;
        void loadFile({ name, resourceUri: hostUri });
      }
    : null;

  try {
    showLoading(
      autoLoaded
        ? `文件大于 10 MiB，正在自动从工作区流式加载 ${name}...`
        : `正在核验并创建大文件快照 ${name}...`
    );
    const snap = await callTool("app_confirm_large_file", {
      confirmToken: candidate.confirmToken,
      resourceUri: hostUri,
    });
    if (confirmGen !== state.loadGen) return;
    if (!snap?.blobKey) {
      throw new Error("未能获取大文件快照，请手动选择本地文件渲染。");
    }
    state.sessionBlobKey = snap.blobKey;
    state.serverBackedBlobKey = snap.blobKey;
    state.serverBackedBytes = Number(snap.totalBytes || candidate.totalBytes || 0);
    if (!isServerRenderedFormat(category, ext)) {
      if (!snap.streamKey) throw new Error("缺少大文件分块读取句柄。");
      showLoading(`正在从不可变快照流式加载 ${name}...`);
      const full = await fetchChunkedBinary(
        snap.streamKey,
        state.serverBackedBytes,
        snap.chunkSize || 524288,
        confirmGen
      );
      if (confirmGen !== state.loadGen) return;
      if (!full) throw new Error("大文件流式读取未完成。");
      state.rawBytes = full;
      // Preserve rawBytes for CSV/TSV so ensureLocalCsvParsed() runs decodeBytesSmart() (GBK/UTF-16/UTF-8 parity!)
      if (category === "html" || category === "other" || ext === ".svg") {
        state.rawText = decodeUtf8(full);
      }
      if (category === "html" && !autoLoaded) {
        // Grant interactive trust ONLY on explicit user click, NEVER on auto-load (HTML stays Safe Static!)
        state.hostVerifiedRead = { uri: confirmedUri, gen: confirmGen, contentVer: state.htmlContentVer };
      }
    }
    await renderLoadedState(confirmGen);
    if (confirmGen === state.loadGen && autoLoaded) {
      const mbStr = (state.serverBackedBytes / (1024 * 1024)).toFixed(2);
      const scopeLabel = candidate.matchScope === "active_workspace" ? "当前工作区" : "已授权工作区";
      if (category === "html") {
        showNotice(
          `已自动从${scopeLabel}安全静态加载大 HTML（${mbStr} MiB）：${candidate.displayHint || name}（为保安全未启用内嵌脚本；如需完整交互请点击右上角「隔离沙箱打开」或手动选择本地文件）`
        );
      } else {
        showNotice(`已自动从${scopeLabel}流式加载大文件（${mbStr} MiB）：${candidate.displayHint || name}`);
      }
    }
  } catch (err) {
    if (confirmGen !== state.loadGen) return;
    showError(err?.message || String(err), {
      allowLocalPicker: true,
      showRetry: Boolean(hostUri),
      onRetry: state.activeRetryHandler,
    });
  }
}

async function loadPickedLocalFile(pickedFile) {
  if (!pickedFile) return;
  state.localNavHistory = [];
  const pickGen = ++state.loadGen;
  const name = pickedFile.name || "local_file";
  // ALWAYS allocate an independent local-picked:// URI so picking file B NEVER overwrites host file A's cache or sameUri check!
  const resourceUri = `local-picked://${Date.now()}_${Math.random().toString(36).slice(2, 8)}/${encodeURIComponent(name)}`;
  const ext = extOf(name);
  const category = categoryOf(ext);
  resetLocalSessionState(name, resourceUri, ext, category);
  state.activeAllowLocalPicker = true;
  state.activeRetryHandler = () => {
    void loadPickedLocalFile(pickedFile);
  };

  let isDeterministicLimitError = false;
  try {
    if (pickedFile.size > MAX_MCP_APP_BYTES) {
      isDeterministicLimitError = true;
      throw new Error(formatOverLimitMessage(pickedFile.size, MAX_MCP_APP_BYTES));
    }
    const isTextFormat = category === "html" || isDelimitedExt(ext) || category === "other";
    if (!isTextFormat && pickedFile.size === 0) {
      isDeterministicLimitError = true;
      throw new Error("所选文件为空（0 字节），无法渲染。");
    }
    showLoading(`正在读取本地文件 ${name}...`);
    const ab = await pickedFile.arrayBuffer();
    if (pickGen !== state.loadGen) return;
    const bytes = new Uint8Array(ab);

    if (isServerRenderedFormat(category, ext)) {
      showLoading(`正在上传 ${name} 至本地渲染引擎（约 ${(bytes.length / (1024 * 1024)).toFixed(1)} MiB）...`);
      await callTool("app_session_tabs", {
        action: "register",
        resourceUri,
        name,
      });
      if (pickGen !== state.loadGen) return;
      const inv = await callTool("app_session_tabs", {
        action: "invalidate_blob",
        resourceUri,
      });
      if (pickGen !== state.loadGen) return;
      applySessionSnapshot(inv, { reconcile: false });
      const fence = typeof inv?.contentGen === "string" && inv.contentGen ? inv.contentGen : null;
      if (!fence) throw new Error("本地分块缓存初始化失败，请重试。");
      const blobKey = await cacheTabBlobSafely(
        { name, resourceUri },
        { _bytes: bytes },
        pickGen,
        state.htmlContentVer,
        { expectedContentGen: fence }
      );
      if (pickGen !== state.loadGen) return;
      if (!blobKey) throw new Error("大文件分块上传未完成，请重试或改用侧边栏「File Preview」面板。");
      state.sessionBlobKey = blobKey;
      state.serverBackedBlobKey = blobKey;
      state.serverBackedBytes = bytes.length;
    } else {
      state.rawBytes = bytes;
      // Preserve rawBytes for CSV/TSV so ensureLocalCsvParsed() runs decodeBytesSmart() (GBK/UTF-16/UTF-8 parity!)
      if (category === "html" || category === "other" || ext === ".svg") {
        state.rawText = decodeUtf8(bytes);
      }
      if (category === "html") {
        // Explicitly picked local disk HTML file by the user
        state.hostVerifiedRead = { uri: resourceUri, gen: pickGen, contentVer: state.htmlContentVer };
      }
    }
    await renderLoadedState(pickGen);
  } catch (err) {
    if (pickGen !== state.loadGen) return;
    showError(err?.message || String(err), {
      allowLocalPicker: true,
      showRetry: !isDeterministicLimitError,
      onRetry: isDeterministicLimitError ? null : state.activeRetryHandler,
    });
  }
}

async function loadFile(file, opts = {}) {
  if (!file || !file.resourceUri) return;
  // Same URI metadata sync: NEVER auto-enable interactive scripts from tool input/result!
  const sameUri = state.loadedUri === file.resourceUri;
  if (sameUri) {
    state.file = { ...state.file, name: file.name || state.file?.name, resourceUri: file.resourceUri };
    if (state.category === "html" && state.htmlInteractive && !canEnterInteractiveHtml(state.file, state.loadGen, state.htmlContentVer)) {
      state.userInteractiveOptIn = null;
      state.htmlInteractive = false;
      teardownInteractiveHtml();
      if (state.rawText) renderHtmlSafeStatic();
    }
    return;
  }

  if (!opts?.preserveHistory) {
    state.localNavHistory = [];
  }
  const myGen = ++state.loadGen;
  const ext = extOf(file.name);
  const category = categoryOf(ext);
  resetLocalSessionState(file.name || "Untitled", file.resourceUri, ext, category);
  showLoading(`正在读取 ${file.name || "文件"}...`);
  syncSessionUi();

  try {
    const item = await readResourceWithSessionFallback(file, myGen);
    if (!item || myGen !== state.loadGen) return;

    // Lazy decoding: avoid wasting CPU on unused base64 <-> Uint8Array conversions!
    if (typeof item.blob === "string") {
      state.rawBase64 = item.blob;
      if (item._bytes) state.rawBytes = item._bytes;
      if (state.category === "html" || state.ext === ".svg") {
        state.rawBytes = item._bytes || base64ToUint8Array(item.blob);
        state.rawText = decodeUtf8(state.rawBytes);
      }
    } else if (typeof item.text === "string") {
      state.rawText = item.text.replace(/^\uFEFF/, "");
    } else {
      throw new Error("不支持的资源内容格式。");
    }

    await renderLoadedState(myGen);
  } catch (err) {
    if (myGen !== state.loadGen) return;
    if (err?._autoLoadCandidate) {
      void loadConfirmedLargeFile(err._autoLoadCandidate, { autoLoaded: true });
      return;
    }
    showError(err?.message || String(err), {
      allowLocalPicker: Boolean(err?._showLocalPicker),
      confirmCandidate: err?._confirmCandidate || null,
      confirmCandidates: err?._confirmCandidates || null,
    });
  }
}

// =========================================================================
// Register MCP App Handlers BEFORE connect()
// =========================================================================

function setPendingToolResultFlag(pending) {
  state.pendingInputAwaitingResult = Boolean(pending);
  if (els.root) {
    els.root.dataset.pendingResult = state.pendingInputAwaitingResult ? "1" : "0";
  }
}

app.ontoolinput = (params) => {
  const file = params?.arguments?.file;
  if (file?.resourceUri) {
    state.hasReceivedToolInput = true;
    const prevCount = state.pendingToolInputCountByUri.get(file.resourceUri) || 0;
    state.pendingToolInputCountByUri.set(file.resourceUri, prevCount + 1);
    state.activeToolInputUri = file.resourceUri;
    setPendingToolResultFlag(true);
    loadFile({ name: file.name, resourceUri: file.resourceUri });
    state.pendingInputLoadGen = state.loadGen;
  }
};

app.ontoolresult = (result) => {
  const sc = result?.structuredContent;
  if (!sc) return;
  const file = sc.file;
  const resultUri = typeof file?.resourceUri === "string" && file.resourceUri.trim() ? file.resourceUri : null;
  if (resultUri && sc.viewState && typeof sc.viewState === "object") {
    const existingVS = state.pendingToolViewStateByUri.get(resultUri);
    const incomingTs = Number(sc.viewState.updatedAt) || 0;
    const existingTs = Number(existingVS?.updatedAt) || 0;
    if (!existingVS || (incomingTs > 0 && incomingTs > existingTs)) {
      cachePendingViewState(resultUri, sc.viewState);
    }
  }

  // Decrement in-flight invocation count ONLY when resultUri positively matches a tracked invocation!
  let matchedTrackedInvocation = false;
  let remainingForUri = 0;
  if (resultUri && state.pendingToolInputCountByUri.has(resultUri)) {
    matchedTrackedInvocation = true;
    remainingForUri = Math.max(0, (state.pendingToolInputCountByUri.get(resultUri) || 0) - 1);
    if (remainingForUri === 0) {
      state.pendingToolInputCountByUri.delete(resultUri);
    } else {
      state.pendingToolInputCountByUri.set(resultUri, remainingForUri);
    }
  }

  // Once ontoolinput has been received from the host, ontoolinput is strictly authoritative for which file is loaded:
  // ontoolresult NEVER reloads or switches the active preview, and a URI-less or unmatched result NEVER clears
  // pendingResult or triggers reconcile! Pending clears ONLY when a positively matched active-URI result drains count to 0.
  if (state.hasReceivedToolInput) {
    const drainedActiveUri = Boolean(
      resultUri && resultUri === state.activeToolInputUri && matchedTrackedInvocation && remainingForUri === 0
    );
    const canReconcile = drainedActiveUri && state.loadGen === state.pendingInputLoadGen;
    if (drainedActiveUri && state.pendingInputAwaitingResult) {
      setPendingToolResultFlag(false);
    }
    applySessionSnapshot(sc, { reconcile: canReconcile });
    return;
  }

  // Cold-boot fallback ONLY when host dispatched ontoolresult without any prior ontoolinput
  const accepted = applySessionSnapshot(sc, { reconcile: true });
  if (!accepted) return;
  if (!resultUri) return;
  const stillOpen = !Array.isArray(sc.tabs) || sc.tabs.some((t) => t.resourceUri === resultUri);
  if (stillOpen) {
    state.activeToolInputUri = resultUri;
    loadFile(file);
    state.pendingInputLoadGen = state.loadGen;
  }
};

app.onhostcontextchanged = (ctx) => {
  applyTheme(ctx);
};

async function boot() {
  try {
    await app.connect();
    applyTheme(app.getHostContext());
    callTool("app_session_tabs", { action: "list" })
      .then((res) => {
        applySessionSnapshot(res, { reconcile: false, preserveOptimisticUri: state.file?.resourceUri || null });
      })
      .catch(() => {
        // Leave settingsHydrated=false on transient list error so HTML fails closed to Safe Static until hydrated or user clicks opt-in
      });
  } catch (err) {
    showError(`MCP App 初始化连接失败：${err?.message || err}`);
  }
}

// Flush & restore reading position when Antigravity hides/unhides (visibilitychange OR CSS display:none) or tears down the viewer webview
let hostWasCollapsed = false;
nativeDocAddEvt("visibilitychange", () => {
  if (document.hidden) {
    captureAndFlushViewState();
  } else {
    requestAnimationFrame(() => {
      try {
        state.activeViewRestore?.();
      } catch {
        // ignore
      }
    });
  }
});
nativeWinAddEvt("pagehide", () => {
  captureAndFlushViewState();
});
try {
  if (typeof ResizeObserver === "function" && document.documentElement) {
    const hostVisRo = new ResizeObserver((entries) => {
      const r = entries?.[0]?.contentRect;
      if (!r) return;
      const collapsed = r.width < 40 || r.height < 40;
      if (collapsed && !hostWasCollapsed) {
        hostWasCollapsed = true;
        captureAndFlushViewState();
      } else if (!collapsed && hostWasCollapsed) {
        hostWasCollapsed = false;
        requestAnimationFrame(() => {
          try {
            state.activeViewRestore?.();
          } catch {
            // ignore
          }
        });
      }
    });
    hostVisRo.observe(document.documentElement);
  }
} catch {
  // ignore
}

boot();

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

// Attach bundled worker directly on globalThis so PDF.js v4 runs completely offline
// without spawning an external Web Worker (which MCP App strict CSP blocks).
globalThis.pdfjsWorker = pdfjsWorker;

const VERSION = typeof __RP_VERSION__ !== "undefined" ? __RP_VERSION__ : "1.3.0";

const app = new App(
  { name: "Rich File Preview", version: VERSION },
  {},
  { autoResize: false }
);

const els = {
  root: document.getElementById("rp-root"),
  viewerStyle: document.getElementById("rp-viewer-style"),
  tabBar: document.getElementById("rp-tabbar"),
  tabList: document.getElementById("rp-tab-list"),
  quotaBtn: document.getElementById("rp-quota-btn"),
  settingsPop: document.getElementById("rp-settings-pop"),
  setUsage: document.getElementById("rp-set-usage"),
  setMinus: document.getElementById("rp-set-minus"),
  setPlus: document.getElementById("rp-set-plus"),
  setRange: document.getElementById("rp-set-range"),
  setVal: document.getElementById("rp-set-val"),
  setClear: document.getElementById("rp-set-clear"),
  setClose: document.getElementById("rp-set-close"),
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
  file: null, // { name, resourceUri }
  settings: { maxOpenTabs: 3, layoutMode: "tabs" },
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
  // HTML interactive-by-default (in opaque sandboxed iframe) + 1-click safe-static toggle
  htmlInteractive: true,
  htmlStaticUris: new Set(),
  htmlStaticMode: "auto", // auto | w1440 | mobile | source
  htmlMode: "auto", // auto | native | w1440 | w1600 | w1920 | mobile | source
  htmlAutoTargetW: null,
  htmlHudCollapsed: true,
  htmlHudUserCollapsed: false,
  htmlMounted: false,
  htmlStageHost: null,
  htmlSandboxFrame: null,
  htmlHudHost: null,
  htmlHudShadow: null,
  htmlHudOutsideHandler: null,
  htmlSourceOpen: false,
  htmlResizeHandler: null,
  sessionBlobKey: null,
  sessionBlobPromise: null,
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
  xlCustomWidths: new Map(),
  csvRawText: null,
  csvParsed: null,
  csvDetectedDelim: ",",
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

function categoryOf(ext) {
  if ([".html", ".htm", ".xhtml"].includes(ext)) return "html";
  if ([".pptx", ".ppt"].includes(ext)) return "ppt";
  if ([".docx", ".doc", ".rtf"].includes(ext)) return "word";
  if ([".xlsx", ".xls", ".xlsm", ".ods", ".csv", ".tsv"].includes(ext)) return "excel";
  return "other";
}

function badgeLabel(cat) {
  return { html: "HTML", ppt: "PPT", word: "WORD", excel: "XLSX" }[cat] || "FILE";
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

function showError(msg) {
  hideLoading();
  clearMount();
  if (!els.mount) return;
  els.mount.innerHTML = `
    <div class="rp-center-card">
      <div class="rp-card-box">
        <div class="rp-error-title">预览加载失败</div>
        <pre class="rp-error-pre">${escapeHtml(msg)}</pre>
        <button class="rp-btn active" id="rp-retry-btn">重试</button>
      </div>
    </div>
  `;
  document.getElementById("rp-retry-btn")?.addEventListener("click", () => {
    if (state.file) {
      state.loadedUri = null;
      loadFile(state.file);
    }
  });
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
  const sample = html.slice(0, 120000);
  return (
    /(?:html|body)[^{]*\{[^}]*(?:height\s*:\s*100(?:%|vh|dvh)|overflow\s*:\s*hidden)/i.test(sample) ||
    /class\s*=\s*["'][^"']*\b(slide|slides|deck|reveal|presentation|swiper-slide|slide-stage|slide-container)\b/i.test(sample)
  );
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
        padding: 5px 7px;
        border-radius: 12px;
        background: rgba(15, 23, 42, 0.88);
        border: 1px solid rgba(148, 163, 184, 0.34);
        backdrop-filter: blur(12px);
        box-shadow: 0 8px 24px rgba(0, 0, 0, 0.42);
        color: #f1f5f9;
        opacity: 0.86;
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
        padding: 3px 9px;
        opacity: 0.78;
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
      .hud-tabs-row {
        flex-wrap: nowrap;
        padding-bottom: 4px;
        border-bottom: 1px solid rgba(148, 163, 184, 0.2);
      }
      .hud-tabs-scroll {
        display: flex;
        align-items: center;
        gap: 4px;
        flex: 1;
        min-width: 0;
        overflow-x: auto;
        scrollbar-width: none;
      }
      .hud-tabs-scroll::-webkit-scrollbar {
        display: none;
      }
      .hud-tab {
        display: inline-flex;
        align-items: center;
        gap: 3px;
        height: 22px;
        max-width: 176px;
        padding: 0 4px 0 8px;
        border-radius: 999px;
        background: rgba(255, 255, 255, 0.08);
        border: 1px solid transparent;
        color: #cbd5e1;
        font-size: 11px;
        cursor: pointer;
        flex-shrink: 0;
      }
      .hud-tab:hover {
        background: rgba(255, 255, 255, 0.15);
        color: #ffffff;
      }
      .hud-tab.active {
        background: #3b82f6;
        color: #ffffff;
      }
      .hud-tab-lbl {
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
        min-width: 0;
      }
      .hud-tab-act {
        display: inline-flex;
        align-items: center;
        justify-content: center;
        width: 16px;
        height: 16px;
        border: none;
        border-radius: 999px;
        background: transparent;
        color: inherit;
        font-size: 11px;
        line-height: 1;
        cursor: pointer;
        padding: 0;
        opacity: 0.72;
        flex-shrink: 0;
      }
      .hud-tab-act:hover {
        background: rgba(0, 0, 0, 0.28);
        opacity: 1;
      }
      .hud-tab-act.pinned {
        color: #fbbf24;
        opacity: 1;
      }
      .hud-tab-close:hover {
        background: rgba(239, 68, 68, 0.85);
        color: #ffffff;
      }
      .hud-set-pop {
        position: fixed;
        top: 52px;
        right: 10px;
        z-index: 2147483647;
        pointer-events: auto;
        width: min(246px, calc(100vw - 16px));
        max-height: calc(100vh - 64px);
        overflow-y: auto;
        padding: 10px 12px;
        border-radius: 10px;
        background: rgba(15, 23, 42, 0.96);
        border: 1px solid rgba(148, 163, 184, 0.34);
        box-shadow: 0 12px 30px rgba(0, 0, 0, 0.5);
        color: #f1f5f9;
        font-family: "Segoe UI", "Microsoft YaHei", system-ui, sans-serif;
        font-size: 11.5px;
        display: flex;
        flex-direction: column;
        gap: 8px;
      }
      .hud-set-pop.hidden {
        display: none;
      }
      .hud-set-head {
        display: flex;
        align-items: center;
        justify-content: space-between;
        font-weight: 600;
      }
      .hud-set-row {
        display: flex;
        align-items: center;
        gap: 6px;
      }
      .hud-set-foot {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding-top: 6px;
        border-top: 1px solid rgba(148, 163, 184, 0.22);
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
    </style>
    <div id="hudWrap" class="hud-wrap"></div>
    <div id="hudSetPop" class="hud-set-pop hidden"></div>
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

  // Dismiss HTML HUD settings popover cleanly when clicking anywhere outside it
  state.htmlHudOutsideHandler = (e) => {
    const pop = shadow.getElementById("hudSetPop");
    if (!pop || pop.classList.contains("hidden")) return;
    const path = typeof e.composedPath === "function" ? e.composedPath() : [];
    const quotaBtn = shadow.getElementById("hudQuota");
    if (!path.includes(pop) && (!quotaBtn || !path.includes(quotaBtn))) {
      pop.classList.add("hidden");
    }
  };
  nativeDocAddEvt("click", state.htmlHudOutsideHandler);

  shadow.getElementById("srcClose")?.addEventListener("click", () => {
    state.htmlSourceOpen = false;
    shadow.getElementById("srcOverlay").classList.add("hidden");
    updateHtmlHud();
  });

  shadow.getElementById("srcCopy")?.addEventListener("click", () => {
    const val = shadow.getElementById("srcTa").value;
    navigator.clipboard?.writeText(val).catch(() => {});
  });

  shadow.getElementById("srcSave")?.addEventListener("click", async () => {
    const btn = shadow.getElementById("srcSave");
    const ta = shadow.getElementById("srcTa");
    const sessionUri = state.file?.resourceUri;
    const snapFileObj = { name: state.file?.name || "preview.html", resourceUri: sessionUri };
    const saveGen = state.loadGen;
    const saveRenderId = state.htmlRenderId;
    const snapshotText = ta.value;
    if (!sessionUri) return;
    try {
      btn.disabled = true;
      btn.textContent = "保存中...";
      await app.request(
        {
          method: "com.google.antigravity/resources/write",
          params: { uri: sessionUri, text: snapshotText },
        },
        PassthroughSchema
      );
      // Always sync saved content to server via bounded chunked transport; invalidate old blob if re-caching fails!
      const stillSameTab = state.file?.resourceUri === sessionUri && state.loadGen === saveGen;
      if (stillSameTab) {
        invalidateAndRecacheHtml(snapFileObj, snapshotText, saveGen);
      } else {
        void syncSavedHtmlCrossTab(snapFileObj, snapshotText);
        return;
      }
      if (state.htmlRenderId !== saveRenderId) return;
      btn.textContent = "已保存";
      setTimeout(() => {
        if (
          state.file?.resourceUri !== sessionUri ||
          state.loadGen !== saveGen ||
          state.htmlRenderId !== saveRenderId ||
          !state.htmlMounted
        ) {
          return;
        }
        btn.disabled = false;
        btn.textContent = "保存并刷新";
        state.htmlSourceOpen = false;
        shadow.getElementById("srcOverlay").classList.add("hidden");
        mountNativeHtmlDocument(true);
      }, 400);
    } catch (err) {
      if (state.file?.resourceUri !== sessionUri || state.loadGen !== saveGen || state.htmlRenderId !== saveRenderId) return;
      btn.disabled = false;
      btn.textContent = `保存失败: ${err?.message || err}`;
    }
  });
}

function updateHtmlHud() {
  if (!state.htmlHudShadow) return;
  const wrap = state.htmlHudShadow.getElementById("hudWrap");
  const setPop = state.htmlHudShadow.getElementById("hudSetPop");
  if (!wrap) return;

  if (state.htmlHudCollapsed) {
    setPop?.classList.add("hidden");
    wrap.className = "hud-wrap collapsed";
    const tabCount = state.sessionTabs.length;
    const maxTabs = state.settings.maxOpenTabs || 3;
    const tag = virtualViewport ? `${virtualViewport.width} (${Math.round(virtualViewport.scale * 100)}%)` : "预览";
    const tabBadge = tabCount > 0 ? `📑${tabCount}/${maxTabs} · ` : "";
    wrap.innerHTML = `<button class="hud-btn" id="hudExpand" title="展开预览视口、多文件标签与设置控制条">${tabBadge}${tag} ▾</button>`;
    state.htmlHudShadow.getElementById("hudExpand")?.addEventListener("click", () => {
      state.htmlHudCollapsed = false;
      state.htmlHudUserCollapsed = false;
      updateHtmlHud();
    });
    return;
  }

  const m = state.htmlMode;
  const pct = virtualViewport ? `${Math.round(virtualViewport.scale * 100)}%` : "100%";
  const dim = virtualViewport ? `${virtualViewport.width}×${virtualViewport.height} (${pct})` : `${getRealWindowWidth()}×${getRealWindowHeight()}`;
  const tabs = state.sessionTabs || [];
  const maxTabs = state.settings.maxOpenTabs || 3;

  const tabsRowHtml =
    tabs.length > 0
      ? `<div class="hud-row hud-tabs-row">
          <div class="hud-tabs-scroll">
            ${tabs
              .map((t) => {
                const active = state.file?.resourceUri === t.resourceUri;
                const shortName = t.name.length > 18 ? `${t.name.slice(0, 17)}…` : t.name;
                return `<div class="hud-tab ${active ? "active" : ""}" data-tab-uri="${escapeHtml(t.resourceUri)}" title="${escapeHtml(t.name)}">
                  <span class="hud-tab-lbl">${escapeHtml(shortName)}</span>
                  <button class="hud-tab-act ${t.pinned ? "pinned" : ""}" data-pin-uri="${escapeHtml(t.resourceUri)}" title="${t.pinned ? "取消固定" : "固定（不被自动关闭）"}">📌</button>
                  <button class="hud-tab-act hud-tab-close" data-close-uri="${escapeHtml(t.resourceUri)}" title="关闭此预览标签">×</button>
                </div>`;
              })
              .join("")}
          </div>
          <span class="hud-sep"></span>
          <button class="hud-btn" id="hudQuota" title="设置最大同时预览窗口数（默认 3）">⚙️${tabs.length}/${maxTabs}</button>
          <button class="hud-btn" id="hudCollapse" title="收起控制条">✕</button>
        </div>`
      : "";

  wrap.className = "hud-wrap";
  wrap.innerHTML = `
    ${tabsRowHtml}
    <div class="hud-row">
      <button class="hud-btn ${m === "auto" ? "active" : ""}" data-m="auto" title="默认原生自适应，仅在页面溢出时自动等比缩放">自动</button>
      <button class="hud-btn ${m === "native" ? "active" : ""}" data-m="native" title="强制 1:1 原生侧边栏尺寸（永不缩放）">原生</button>
      <button class="hud-btn ${m === "w1440" ? "active" : ""}" data-m="w1440" title="按 1440px 宽屏虚拟视口完整缩放">1440</button>
      <button class="hud-btn ${m === "w1600" ? "active" : ""}" data-m="w1600" title="按 1600px 宽屏虚拟视口完整缩放">1600</button>
      <button class="hud-btn ${m === "w1920" ? "active" : ""}" data-m="w1920" title="按 1920px 全高清虚拟视口完整缩放">1920</button>
      <button class="hud-btn ${m === "mobile" ? "active" : ""}" data-m="mobile" title="390px 移动端视口">移动</button>
      <span class="hud-sep"></span>
      <span class="hud-info">${dim}</span>
      <span class="hud-sep"></span>
      <button class="hud-btn ${state.htmlSourceOpen ? "active" : ""}" id="hudSrc">源码</button>
      <button class="hud-btn" id="hudExitSafe" title="切换到 DOMPurify 安全静态视图">安全静态</button>
      ${tabs.length === 0 ? `<button class="hud-btn" id="hudCollapse" title="收起控制条">✕</button>` : ""}
    </div>
  `;

  wrap.querySelectorAll("[data-tab-uri]").forEach((el) => {
    el.addEventListener("click", async (e) => {
      const pinBtn = e.target.closest("[data-pin-uri]");
      if (pinBtn) {
        e.stopPropagation();
        try {
          const res = await callTool("app_session_tabs", {
            action: "pin",
            resourceUri: pinBtn.dataset.pinUri,
          });
          applySessionSnapshot(res, { reconcile: true });
        } catch {
          // ignore
        }
        return;
      }
      const closeBtn = e.target.closest("[data-close-uri]");
      if (closeBtn) {
        e.stopPropagation();
        await closeSessionTab(closeBtn.dataset.closeUri);
        return;
      }
      const uri = el.dataset.tabUri;
      const target = state.sessionTabs.find((t) => t.resourceUri === uri);
      if (target && uri !== state.file?.resourceUri) {
        loadFile({ name: target.name, resourceUri: target.resourceUri });
      }
    });
  });

  const renderHudSettingsPop = () => {
    if (!setPop) return;
    const curMax = state.settings.maxOpenTabs || 3;
    const curCount = (state.sessionTabs || []).length;
    setPop.innerHTML = `
      <div class="hud-set-head">
        <span>最大同时预览窗口数</span>
        <span style="color:#60a5fa;font-family:monospace;">${curCount}/${curMax}</span>
      </div>
      <div class="hud-set-row">
        <button class="hud-btn" id="hSetMinus" ${curMax <= 1 ? "disabled" : ""}>-</button>
        <input id="hSetRange" type="range" min="1" max="8" step="1" value="${curMax}" style="flex:1;accent-color:#3b82f6;" />
        <button class="hud-btn" id="hSetPlus" ${curMax >= 8 ? "disabled" : ""}>+</button>
        <span id="hSetVal" style="min-width:16px;text-align:center;font-weight:700;color:#60a5fa;">${curMax}</span>
      </div>
      <div style="font-size:10.5px;color:#94a3b8;line-height:1.45;">默认 3 个（可设 1–8）。超出上限自动关闭最早未固定标签。</div>
      <div class="hud-set-foot">
        <button class="hud-btn" id="hSetClear">关闭其他/未固定</button>
        <button class="hud-btn active" id="hSetDone">完成</button>
      </div>
    `;
    setPop.querySelector("#hSetMinus")?.addEventListener("click", () => {
      updateSessionSettings({ maxOpenTabs: Math.max(1, curMax - 1) }).then(renderHudSettingsPop);
    });
    setPop.querySelector("#hSetPlus")?.addEventListener("click", () => {
      updateSessionSettings({ maxOpenTabs: Math.min(8, curMax + 1) }).then(renderHudSettingsPop);
    });
    setPop.querySelector("#hSetRange")?.addEventListener("input", (e) => {
      const v = setPop.querySelector("#hSetVal");
      if (v) v.textContent = e.target.value;
    });
    setPop.querySelector("#hSetRange")?.addEventListener("change", (e) => {
      updateSessionSettings({ maxOpenTabs: Number(e.target.value) || 3 }).then(renderHudSettingsPop);
    });
    setPop.querySelector("#hSetClear")?.addEventListener("click", async () => {
      try {
        const res = await callTool("app_session_tabs", { action: "clear_unpinned" });
        setPop.classList.add("hidden");
        applySessionSnapshot(res, { reconcile: true });
      } catch {
        // ignore
      }
    });
    setPop.querySelector("#hSetDone")?.addEventListener("click", () => {
      setPop.classList.add("hidden");
    });
  };

  state.htmlHudShadow.getElementById("hudQuota")?.addEventListener("click", (e) => {
    e.stopPropagation();
    if (!setPop) return;
    const willOpen = setPop.classList.contains("hidden");
    if (willOpen) renderHudSettingsPop();
    setPop.classList.toggle("hidden", !willOpen);
  });

  wrap.querySelectorAll("[data-m]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.htmlMode = btn.dataset.m;
      if (state.htmlMode === "auto") {
        recomputeAutoFit();
      } else {
        applyHtmlViewportMode();
        updateHtmlHud();
      }
    });
  });

  state.htmlHudShadow.getElementById("hudSrc")?.addEventListener("click", () => {
    state.htmlSourceOpen = !state.htmlSourceOpen;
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

  state.htmlHudShadow.getElementById("hudExitSafe")?.addEventListener("click", () => {
    if (state.file?.resourceUri) state.htmlStaticUris.add(state.file.resourceUri);
    state.htmlInteractive = false;
    teardownInteractiveHtml();
    renderHtmlSafeStatic();
  });

  state.htmlHudShadow.getElementById("hudCollapse")?.addEventListener("click", () => {
    state.htmlHudCollapsed = true;
    state.htmlHudUserCollapsed = true;
    setPop?.classList.add("hidden");
    updateHtmlHud();
  });
}

function computeHtmlTargetWidth() {
  const mode = state.htmlMode;
  if (mode === "native") return null;
  if (mode === "w1280") return 1280;
  if (mode === "w1440") return 1440;
  if (mode === "w1600") return 1600;
  if (mode === "w1920") return 1920;
  if (mode === "mobile") return 390;
  // "auto": fit full-viewport presentations smoothly on narrow side panes, otherwise stay 1:1 responsive
  const realW = Math.max(240, getRealWindowWidth());
  if (isFullViewportAppHtml(state.rawText) && realW < 1080) {
    return 1440;
  }
  return null;
}

function recomputeAutoFit() {
  applyHtmlViewportMode();
  updateHtmlHud();
}

function applyHtmlViewportMode() {
  const stage = state.htmlStageHost;
  const iframe = state.htmlSandboxFrame;
  if (!stage || !iframe) return;

  const realW = Math.max(240, getRealWindowWidth());
  const realH = Math.max(200, getRealWindowHeight());
  const targetW = computeHtmlTargetWidth();

  let targetVp = null;
  if (targetW) {
    if (state.htmlMode === "mobile") {
      const s = Math.min(1, realW / 390);
      targetVp = {
        width: 390,
        height: Math.max(760, Math.round(realH / s)),
        scale: s,
        mobile: true,
      };
    } else if (realW < targetW) {
      const scale = realW / targetW;
      const vh = Math.max(360, Math.round(realH / scale));
      targetVp = { width: targetW, height: vh, scale, mobile: false };
    }
  }

  virtualViewport = targetVp;

  if (targetVp) {
    const scaledW = Math.round(targetVp.width * targetVp.scale);
    const scaledH = Math.round(targetVp.height * targetVp.scale);
    const leftOffset = targetVp.mobile ? Math.max(0, Math.floor((realW - scaledW) / 2)) : 0;
    iframe.style.position = "absolute";
    iframe.style.top = "0";
    iframe.style.left = `${leftOffset}px`;
    iframe.style.width = `${targetVp.width}px`;
    iframe.style.height = `${targetVp.height}px`;
    iframe.style.transformOrigin = "top left";
    iframe.style.transform = `scale(${targetVp.scale})`;
    stage.style.overflow = targetVp.mobile ? "auto" : "hidden";
    stage.dataset.scaledSize = `${scaledW}x${scaledH}`;
  } else {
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

function sanitizeCssForStatic(cssText) {
  if (!cssText) return "";
  return String(cssText)
    .replace(/<\/style/gi, "<\\/style")
    .replace(/@import\b[^;]+;?/gi, "")
    .replace(/expression\s*\([^)]*\)/gi, "")
    .replace(/behavior\s*:[^;]+;?/gi, "")
    .replace(/-moz-binding\s*:[^;]+;?/gi, "")
    .replace(/url\s*\(\s*['"]?\s*javascript:[^)]*\)/gi, "none");
}

function buildSafeStaticHtmlDoc(rawHtml) {
  const parsed = new DOMParser().parseFromString(rawHtml || "", "text/html");
  let combinedCss = "";
  parsed.querySelectorAll("style").forEach((st) => {
    combinedCss += `\n${sanitizeCssForStatic(st.textContent || "")}\n`;
  });

  const cleanBodyHtml = DOMPurify.sanitize(parsed.body ? parsed.body.innerHTML : rawHtml || "", {
    FORBID_TAGS: ["script", "iframe", "object", "embed", "base", "meta", "form", "link", "noscript"],
    FORBID_ATTR: [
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
    ],
    ALLOWED_URI_REGEXP: /^(?:https?:|mailto:|#|data:image\/(?:png|jpeg|jpg|gif|webp);base64,)/i,
  });

  const tmp = document.createElement("div");
  tmp.innerHTML = cleanBodyHtml;
  tmp.querySelectorAll("a[href]").forEach((a) => {
    a.setAttribute("rel", "noopener noreferrer");
    a.setAttribute("target", "_blank");
  });

  const safeStyle = combinedCss.replace(/<\/style/gi, "<\\/style");
  return `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'; img-src data: https: http:; font-src data: https: http:;" />
  <style>
    html, body { margin: 0; padding: 0; min-height: 100%; background: #ffffff; color: #111827; box-sizing: border-box; }
    img, svg, video { max-width: 100%; }
    ${safeStyle}
  </style>
</head>
<body>${tmp.innerHTML}</body>
</html>`;
}

function teardownInteractiveHtml() {
  state.htmlRenderId++;
  if (!state.htmlMounted && !state.htmlStageHost && !state.htmlHudHost) return;
  state.htmlMounted = false;
  virtualViewport = null;

  if (state.htmlResizeHandler) {
    nativeWinRemEvt("resize", state.htmlResizeHandler);
    state.htmlResizeHandler = null;
  }
  if (state.htmlHudOutsideHandler) {
    nativeDocRemEvt("click", state.htmlHudOutsideHandler);
    state.htmlHudOutsideHandler = null;
  }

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

  const parsed = new DOMParser().parseFromString(state.rawText || "", "text/html");
  const hasScripts = parsed.querySelectorAll("script").length > 0;
  const m = state.htmlStaticMode;

  els.controls.innerHTML = `
    <div class="rp-group">
      <span class="rp-safe-pill" title="已通过无脚本沙箱 iframe + CSP + DOMPurify 彻底禁止脚本执行">安全静态</span>
      <button class="rp-btn ${m === "auto" ? "active" : ""}" data-sm="auto">自适应</button>
      <button class="rp-btn ${m === "w1440" ? "active" : ""}" data-sm="w1440">1440</button>
      <button class="rp-btn ${m === "mobile" ? "active" : ""}" data-sm="mobile">移动</button>
      <button class="rp-btn ${m === "source" ? "active" : ""}" data-sm="source">源码</button>
    </div>
    <div class="rp-spacer"></div>
    <div class="rp-group">
      <button class="rp-btn warn" id="rpTrustInteractive" title="在独立异源沙箱 iframe 中启用完整交互脚本与演示模式（与宿主完全隔离）">信任并启用交互</button>
      <button class="rp-btn" id="rpOpenSidecar" title="推送至 Sidecar 侧边栏独立沙箱预览">隔离沙箱打开</button>
    </div>
  `;

  els.controls.querySelectorAll("[data-sm]").forEach((btn) => {
    btn.addEventListener("click", () => {
      state.htmlStaticMode = btn.dataset.sm;
      renderHtmlSafeStatic();
    });
  });

  document.getElementById("rpTrustInteractive")?.addEventListener("click", () => {
    if (state.file?.resourceUri) state.htmlStaticUris.delete(state.file.resourceUri);
    state.htmlInteractive = true;
    showNotice("");
    mountNativeHtmlDocument(false);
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
            // Obtain a fresh server fenceToken before uploading fallback large HTML
            const inv = await callTool("app_session_tabs", {
              action: "invalidate_blob",
              resourceUri: snapFile.resourceUri,
            });
            applySessionSnapshot(inv, { reconcile: false });
            const fencedGen = typeof inv?.contentGen === "string" ? inv.contentGen : null;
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
          throw new Error("大文件缓存未就绪或超出 10 MB 限制，请直接在侧边栏中选择本地文件打开。");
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

    document.getElementById("rpStaticCopy")?.addEventListener("click", () => {
      navigator.clipboard?.writeText(ta.value).catch(() => {});
    });
    document.getElementById("rpStaticSave")?.addEventListener("click", async () => {
      const saveBtn = document.getElementById("rpStaticSave");
      const sessionUri = state.file?.resourceUri;
      const snapFileObj = { name: state.file?.name || "preview.html", resourceUri: sessionUri };
      const saveGen = state.loadGen;
      const saveRenderId = renderId;
      const snapshotText = ta.value;
      if (!sessionUri) return;
      try {
        saveBtn.disabled = true;
        saveBtn.textContent = "保存中...";
        await app.request(
          {
            method: "com.google.antigravity/resources/write",
            params: { uri: sessionUri, text: snapshotText },
          },
          PassthroughSchema
        );
        // Always sync saved content to server via bounded chunked transport; invalidate old blob if re-caching fails!
        const stillSameTab = state.file?.resourceUri === sessionUri && state.loadGen === saveGen;
        if (stillSameTab) {
          invalidateAndRecacheHtml(snapFileObj, snapshotText, saveGen);
        } else {
          void syncSavedHtmlCrossTab(snapFileObj, snapshotText);
          return;
        }
        if (state.htmlRenderId !== saveRenderId) return;
        state.htmlStaticMode = "auto";
        renderHtmlSafeStatic();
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
  const frame = document.createElement("iframe");
  frame.className = "rp-html-frame";
  frame.setAttribute("sandbox", "");
  frame.setAttribute("referrerpolicy", "no-referrer");
  frame.style.border = "none";
  frame.srcdoc = buildSafeStaticHtmlDoc(state.rawText || "");

  outer.appendChild(frame);
  els.mount.appendChild(outer);

  const applyStaticScale = () => {
    if (m === "auto") {
      frame.style.width = "100%";
      frame.style.height = "100%";
      frame.style.transform = "none";
      frame.style.margin = "0";
      return;
    }
    const availW = Math.max(240, outer.clientWidth - 16);
    const availH = Math.max(200, outer.clientHeight - 16);
    const vw = m === "mobile" ? 390 : 1440;
    const scale = Math.min(1, availW / vw);
    const vh = m === "mobile" ? 844 : Math.max(900, Math.round(availH / scale));
    frame.style.width = `${vw}px`;
    frame.style.height = `${vh}px`;
    frame.style.transform = `scale(${scale})`;
    frame.style.marginRight = `${-(vw - Math.round(vw * scale))}px`;
    frame.style.marginBottom = `${-(vh - Math.round(vh * scale))}px`;
    frame.style.marginTop = "8px";
  };

  applyStaticScale();
  const ro = new ResizeObserver(applyStaticScale);
  ro.observe(outer);
  state.cleanup = () => {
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
  const myGen = state.loadGen;
  state.htmlRenderId++;
  state.htmlMounted = true;
  hideLoading();

  // Keep viewer shell intact in DOM (hidden) — NEVER execute untrusted document scripts in the viewer's own window!
  if (els.root) {
    els.root.classList.add("rp-hidden");
  }

  // Destroy any previous interactive iframe immediately so old timers/listeners/WebGL terminate cleanly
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
      "position:fixed;inset:0;width:100vw;height:100vh;background:#0b1020;overflow:hidden;z-index:1;";
    document.body.appendChild(stage);
    state.htmlStageHost = stage;
  } else if (isReload) {
    state.htmlStageHost.innerHTML = "";
  }

  // Strictly isolated opaque-origin sandbox iframe: allow-scripts WITHOUT allow-same-origin!
  const iframe = document.createElement("iframe");
  iframe.className = "rp-html-sandbox-frame";
  iframe.setAttribute("sandbox", "allow-scripts allow-forms allow-popups");
  iframe.setAttribute("referrerpolicy", "no-referrer");
  iframe.style.cssText = "display:block;border:none;width:100%;height:100%;background:#ffffff;";
  state.htmlStageHost.appendChild(iframe);
  state.htmlSandboxFrame = iframe;

  ensureHtmlHud();
  applyHtmlViewportMode();
  updateHtmlHud();

  if (myGen !== state.loadGen || !state.htmlMounted) return;
  iframe.srcdoc = state.rawText || "";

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
  const bytes = getRawBytes();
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
    });
    document.getElementById("pOut")?.addEventListener("click", () => {
      const curS = typeof state.pptZoom === "number" ? state.pptZoom : computeFit();
      state.pptZoom = Math.max(0.2, +(curS - 0.15).toFixed(2));
      updateScale();
      renderControls();
    });
    document.getElementById("pIn")?.addEventListener("click", () => {
      const curS = typeof state.pptZoom === "number" ? state.pptZoom : computeFit();
      state.pptZoom = Math.min(2.5, +(curS + 0.15).toFixed(2));
      updateScale();
      renderControls();
    });
    document.getElementById("pThumbs")?.addEventListener("click", () => {
      state.pptShowThumbs = !state.pptShowThumbs;
      thumbs.classList.toggle("rp-hidden", !state.pptShowThumbs);
      if (state.pptShowThumbs) loadThumbs();
      updateScale();
      renderControls();
    });
    document.getElementById("pNotes")?.addEventListener("click", () => {
      state.pptShowNotes = !state.pptShowNotes;
      notes.classList.toggle("rp-hidden", !state.pptShowNotes);
      updateScale();
      renderControls();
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
    if (e.target && ["INPUT", "TEXTAREA"].includes(e.target.tagName)) return;
    if (e.key === "ArrowRight" || e.key === "PageDown" || e.key === " ") {
      e.preventDefault();
      goTo(state.pptSlideIdx + 1);
    } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
      e.preventDefault();
      goTo(state.pptSlideIdx - 1);
    }
  };
  window.addEventListener("keydown", onKey);
  const ro = new ResizeObserver(updateScale);
  ro.observe(stage);

  state.cleanup = () => {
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

    const applyScale = () => {
      const pageEl = inner.querySelector("section.docx") || inner.firstElementChild;
      const nw = pageEl ? pageEl.offsetWidth || 794 : 794;
      const nh = inner.scrollHeight || 1000;
      const aw = Math.max(220, scroll.clientWidth - 20);
      const s = state.docxZoom === "fit" ? Math.min(1.15, aw / nw) : state.docxZoom;
      inner.style.width = `${nw}px`;
      inner.style.transform = `scale(${s})`;
      outer.style.width = `${Math.round(nw * s)}px`;
      outer.style.height = `${Math.round(nh * s)}px`;
    };

    const renderControls = () => {
      els.controls.innerHTML = `
        <div class="rp-group">
          <button class="rp-btn ${state.docxZoom === "fit" ? "active" : ""}" id="dFit">适应宽度</button>
          <button class="rp-btn" id="dOut">-</button>
          <button class="rp-btn ${state.docxZoom === 1 ? "active" : ""}" id="d100">100%</button>
          <button class="rp-btn" id="dIn">+</button>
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
      });
      document.getElementById("d100")?.addEventListener("click", () => {
        state.docxZoom = 1;
        applyScale();
        renderControls();
      });
      document.getElementById("dOut")?.addEventListener("click", () => {
        const b = typeof state.docxZoom === "number" ? state.docxZoom : 0.8;
        state.docxZoom = Math.max(0.35, +(b - 0.15).toFixed(2));
        applyScale();
        renderControls();
      });
      document.getElementById("dIn")?.addEventListener("click", () => {
        const b = typeof state.docxZoom === "number" ? state.docxZoom : 0.8;
        state.docxZoom = Math.min(2.2, +(b + 0.15).toFixed(2));
        applyScale();
        renderControls();
      });
      document.getElementById("dOffice")?.addEventListener("click", () => renderWordOfficePdf());
    };

    renderControls();
    requestAnimationFrame(applyScale);
    const ro = new ResizeObserver(applyScale);
    ro.observe(scroll);
    state.cleanup = () => ro.disconnect();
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

  clearMount();
  const pdfDoc = await pdfjsLib.getDocument({ data: full, disableWorker: true }).promise;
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
  let cachedFirstPage = null;
  let lastValidAnchor = { pageIdx: 0, frac: 0 };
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
    scroll.scrollTop = Math.round(w.offsetTop + w.offsetHeight * anchor.frac);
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

  state.cleanup = () => {
    cancelled = true;
    renderGen++;
    clearTimeout(timer);
    cancelPending();
    ro.disconnect();
    pdfDoc.destroy?.();
  };

  async function paintPages() {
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
    els.controls.innerHTML = `
      <div class="rp-group">
        <span class="rp-label">共 ${numPages} 页</span>
        <input class="rp-input rp-num" id="pdfJump" type="number" min="1" max="${numPages}" value="1" />
      </div>
      <div class="rp-group">
        <button class="rp-btn ${state.pdfZoom === "fit" ? "active" : ""}" id="pdfFit">适应宽度</button>
        <button class="rp-btn" id="pdfOut">-</button>
        <button class="rp-btn" id="pdfIn">+</button>
      </div>
      <div class="rp-spacer"></div>
      <div class="rp-group">
        <span class="rp-label">Office 高保真 (${escapeHtml(meta.engine || "PDF")})</span>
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
      const n = e.target.valueAsNumber;
      if (!Number.isInteger(n) || n < 1 || n > numPages) {
        e.target.value = String(lastValidPdfPage);
        return;
      }
      lastValidPdfPage = n;
      wraps[n - 1]?.scrollIntoView({ behavior: "smooth", block: "start" });
    });
    document.getElementById("pdfFit")?.addEventListener("click", () => {
      state.pdfZoom = "fit";
      renderControls();
      paintPages();
    });
    document.getElementById("pdfOut")?.addEventListener("click", () => {
      const c = typeof state.pdfZoom === "number" ? state.pdfZoom : 1;
      state.pdfZoom = Math.max(0.4, +(c - 0.2).toFixed(2));
      renderControls();
      paintPages();
    });
    document.getElementById("pdfIn")?.addEventListener("click", () => {
      const c = typeof state.pdfZoom === "number" ? state.pdfZoom : 1;
      state.pdfZoom = Math.min(3.0, +(c + 0.2).toFixed(2));
      renderControls();
      paintPages();
    });
    document.getElementById("pdfBackFast")?.addEventListener("click", () => {
      if (sourceKind === "word") renderDocxFast();
      else renderPptFlow("fast");
    });
  };

  renderControls();
  ro.observe(scroll);
  await paintPages();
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
    for (let cIdx = 0; cIdx < letters.length; cIdx++) {
      const th = document.createElement("th");
      const isSorted = data.sortCol === cIdx && data.sortDir !== "none";
      th.className = "sortable" + (isSorted ? " sorted" : "");
      th.dataset.col = String(cIdx);
      const headerLabel = data.hasHeader && headers[cIdx] ? headers[cIdx] : "";
      const sortGlyph = isSorted ? (data.sortDir === "asc" ? "▲" : "▼") : "";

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
    scroll.scrollTop = 0;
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

  document.getElementById("xlCopy")?.addEventListener("click", () => {
    if (selectedText) navigator.clipboard?.writeText(selectedText).catch(() => {});
  });

  state.cleanup = () => {
    clearTimeout(searchTimer);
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
function applySessionSnapshot(res, { reconcile = false, preserveOptimisticUri = null } = {}) {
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
  }
  if (res.settings) {
    state.settings = res.settings;
  }
  if (Array.isArray(res.tabs)) {
    state.sessionTabs = res.tabs.slice();
    // Only keep an unconfirmed optimistic tab when explicitly requested for an in-flight local open
    if (preserveOptimisticUri && state.file?.resourceUri === preserveOptimisticUri) {
      ensureOptimisticTab(state.file);
    }
  }
  if (reconcile) {
    reconcileActiveTabAfterMutation();
  }
  syncSessionUi();
  return true;
}

function reconcileActiveTabAfterMutation() {
  if (!state.file?.resourceUri) return;
  const stillOpen = state.sessionTabs.some((t) => t.resourceUri === state.file.resourceUri);
  if (!stillOpen) {
    if (state.sessionTabs.length > 0) {
      const next = state.sessionTabs[state.sessionTabs.length - 1];
      state.loadedUri = null;
      loadFile({ name: next.name, resourceUri: next.resourceUri });
    } else {
      showEmptyClosedState();
    }
  }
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

function invalidateAndRecacheHtml(file, snapshotText, myGen) {
  state.rawText = snapshotText;
  state.rawBytes = new TextEncoder().encode(snapshotText);
  state.rawBase64 = uint8ArrayToBase64(state.rawBytes);
  state.sessionBlobKey = null;
  const nextVer = ++state.htmlContentVer;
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

  // Allow 0-byte text saves ("") to overwrite old cached HTML; still skip oversized (>10MB) or empty binary blobs
  if (!bytes || (!isText && bytes.length === 0) || bytes.length > 10 * 1024 * 1024) return null;

  const CHUNK_BYTES = 420 * 1024; // ~560 KB base64 -> always well below 1 MiB MCP tool limit
  if (bytes.length <= CHUNK_BYTES) {
    const res = await callTool("app_session_tabs", {
      action: "attach_blob",
      resourceUri: file.resourceUri,
      isText,
      expectedContentGen,
      ...(isText ? { text: item.text } : { base64: item.blob }),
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
  const tabs = state.sessionTabs || [];
  const maxTabs = state.settings?.maxOpenTabs || 3;

  // Auto-expand HTML HUD when >=2 tabs are open (unless user explicitly collapsed it)
  if (tabs.length >= 2 && !state.htmlHudUserCollapsed) {
    state.htmlHudCollapsed = false;
  }

  if (els.quotaBtn) els.quotaBtn.textContent = `⚙️ ${tabs.length}/${maxTabs}`;
  if (els.setUsage) els.setUsage.textContent = `${tabs.length} / ${maxTabs}`;
  if (els.setVal) els.setVal.textContent = String(maxTabs);
  if (els.setRange) els.setRange.value = String(maxTabs);
  if (els.setMinus) els.setMinus.disabled = maxTabs <= 1;
  if (els.setPlus) els.setPlus.disabled = maxTabs >= 8;

  if (els.tabBar && els.tabList) {
    // Always show tab bar once at least 1 file is loaded so user can see quota & open settings
    els.tabBar.classList.toggle("rp-hidden", tabs.length === 0);
    els.tabList.innerHTML = "";
    for (const t of tabs) {
      const cat = categoryOf(t.ext || extOf(t.name));
      const isActive = state.file?.resourceUri === t.resourceUri;
      const item = document.createElement("div");
      item.className = "rp-tab" + (isActive ? " active" : "");
      item.title = t.name;
      item.innerHTML = `
        <span class="rp-badge" data-cat="${escapeHtml(cat)}">${escapeHtml(
          isDelimitedExt(t.ext) ? t.ext.slice(1).toUpperCase() : badgeLabel(cat)
        )}</span>
        <span class="rp-tab-name">${escapeHtml(t.name)}</span>
        <button class="rp-tab-act ${t.pinned ? "pinned" : ""}" data-act="pin" title="${
          t.pinned ? "取消固定" : "固定（不被自动关闭）"
        }">📌</button>
        <button class="rp-tab-act" data-act="close" title="关闭此预览标签">✕</button>
      `;
      item.addEventListener("click", async (e) => {
        if (e.target.closest("[data-act='pin']")) {
          e.stopPropagation();
          try {
            const res = await callTool("app_session_tabs", {
              action: "pin",
              resourceUri: t.resourceUri,
            });
            applySessionSnapshot(res, { reconcile: true });
          } catch {
            // ignore
          }
          return;
        }
        if (e.target.closest("[data-act='close']")) {
          e.stopPropagation();
          await closeSessionTab(t.resourceUri);
          return;
        }
        if (!isActive) {
          loadFile({ name: t.name, resourceUri: t.resourceUri });
        }
      });
      els.tabList.appendChild(item);
    }
  }

  if (state.htmlMounted) updateHtmlHud();
}

function showEmptyClosedState() {
  state.loadGen++;
  if (state.htmlMounted) teardownInteractiveHtml();
  clearMount();
  hideLoading();
  state.file = null;
  state.loadedUri = null;
  state.rawBase64 = "";
  state.rawBytes = null;
  state.rawText = "";
  state.sessionBlobKey = null;
  state.sessionBlobPromise = null;
  if (els.badge) els.badge.textContent = "FILE";
  if (els.filename) els.filename.textContent = "已关闭预览";
  if (els.controls) els.controls.innerHTML = "";
  if (els.mount) {
    els.mount.innerHTML = `
      <div class="rp-center-card">
        <div class="rp-card-box" style="text-align:center;">
          <div style="font-weight:600;font-size:14px;margin-bottom:6px;">预览标签已关闭</div>
          <div style="font-size:12px;color:var(--rp-muted);">点击文件树或对话中的任意支持文件即可重新打开预览。</div>
        </div>
      </div>
    `;
  }
}

async function closeSessionTab(resourceUri) {
  try {
    const res = await callTool("app_session_tabs", { action: "close", resourceUri });
    applySessionSnapshot(res, { reconcile: true });
  } catch {
    // ignore
  }
}

async function updateSessionSettings(partial) {
  try {
    const res = await callTool("app_session_tabs", {
      action: "set_settings",
      ...(partial.maxOpenTabs !== undefined ? { maxOpenTabs: partial.maxOpenTabs } : {}),
      ...(partial.layoutMode !== undefined ? { layoutMode: partial.layoutMode } : {}),
    });
    const accepted = applySessionSnapshot(res, { reconcile: true });
    if (accepted && Array.isArray(res.evicted) && res.evicted.length > 0) {
      showNotice(`上限已设为 ${state.settings.maxOpenTabs}，已自动释放：${res.evicted.join("、")}`);
    }
  } catch (err) {
    showNotice(`保存设置失败：${err?.message || err}`);
  }
}

function wireSettingsPopover() {
  const toggle = (force) => {
    if (!els.settingsPop) return;
    const open =
      typeof force === "boolean" ? force : els.settingsPop.classList.contains("rp-hidden");
    els.settingsPop.classList.toggle("rp-hidden", !open);
    if (open) syncSessionUi();
  };
  els.quotaBtn?.addEventListener("click", (e) => {
    e.stopPropagation();
    toggle();
  });
  els.setClose?.addEventListener("click", () => toggle(false));
  document.addEventListener("click", (e) => {
    if (
      els.settingsPop &&
      !els.settingsPop.classList.contains("rp-hidden") &&
      !els.settingsPop.contains(e.target) &&
      !els.quotaBtn?.contains(e.target)
    ) {
      toggle(false);
    }
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      toggle(false);
      state.htmlHudShadow?.getElementById("hudSetPop")?.classList.add("hidden");
    }
  });
  els.setMinus?.addEventListener("click", () => {
    updateSessionSettings({ maxOpenTabs: Math.max(1, (state.settings.maxOpenTabs || 3) - 1) });
  });
  els.setPlus?.addEventListener("click", () => {
    updateSessionSettings({ maxOpenTabs: Math.min(8, (state.settings.maxOpenTabs || 3) + 1) });
  });
  els.setRange?.addEventListener("input", (e) => {
    if (els.setVal) els.setVal.textContent = e.target.value;
  });
  els.setRange?.addEventListener("change", (e) => {
    updateSessionSettings({ maxOpenTabs: Number(e.target.value) || 3 });
  });
  els.setClear?.addEventListener("click", async () => {
    try {
      const res = await callTool("app_session_tabs", { action: "clear_unpinned" });
      applySessionSnapshot(res, { reconcile: true });
      toggle(false);
    } catch {
      // ignore
    }
  });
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
      const accepted = applySessionSnapshot(reg, { reconcile: true });
      if (accepted && Array.isArray(reg?.evicted) && reg.evicted.length > 0) {
        showNotice(
          `已达最大预览窗口数 (${state.settings.maxOpenTabs})，已自动关闭「${reg.evicted.join("、")}」释放内存。`
        );
      }
      return typeof reg?.contentGen === "string" && reg.contentGen ? reg.contentGen : null;
    })
    .catch(() => null);

  try {
    const res = await app.readServerResource({ uri: file.resourceUri });
    if (myGen !== state.loadGen) return null;
    const item = res?.contents?.[0];
    if (item && (typeof item.blob === "string" || typeof item.text === "string")) {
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
  } catch {
    // Fall through to cached session tab blob (handles host-scoped antigravity-file:// URIs across clicks)
  }

  const cached = await callTool("app_session_tabs", {
    action: "get",
    resourceUri: file.resourceUri,
  });
  if (myGen !== state.loadGen) return null;
  if (cached.blobKey) state.sessionBlobKey = cached.blobKey;
  if (cached.chunked && cached.cacheKey) {
    const full = await fetchChunkedBinary(
      cached.cacheKey,
      cached.totalBytes,
      cached.chunkSize || 524288,
      myGen
    );
    if (!full) return null;
    if (cached.isText) return { text: decodeUtf8(full) };
    return { blob: uint8ArrayToBase64(full), _bytes: full };
  }
  if (typeof cached.text === "string") return { text: cached.text };
  if (typeof cached.base64 === "string") return { blob: cached.base64 };
  throw new Error("宿主未返回文件内容，且缓存已过期。");
}

// =========================================================================
// Main File Loader (Antigravity `antigravity-file://` via `resources/read`)
// =========================================================================

async function loadFile(file) {
  if (!file || !file.resourceUri) return;
  if (state.loadedUri === file.resourceUri) return;

  const myGen = ++state.loadGen;
  if (state.htmlMounted) {
    teardownInteractiveHtml();
  }
  clearMount();
  if (els.controls) els.controls.innerHTML = "";

  state.loadedUri = file.resourceUri;
  state.file = file;
  state.ext = extOf(file.name);
  state.category = categoryOf(state.ext);
  state.htmlInteractive = !state.htmlStaticUris.has(file.resourceUri);
  state.htmlStaticMode = "auto";
  state.pptBlobKey = null;
  state.pptSlideIdx = 0;
  state.sessionBlobKey = null;
  state.sessionBlobPromise = null;
  state.xlCacheKey = null;
  state.xlSheet = null;
  state.xlPage = 0;
  state.xlHasHeader = isDelimitedExt(state.ext);
  state.xlSortCol = -1;
  state.xlSortDir = "none";
  state.xlDelimiter = "auto";
  state.xlSearch = "";
  state.xlCustomWidths.clear();
  state.csvRawText = null;
  state.csvParsed = null;
  state.rawBase64 = "";
  state.rawBytes = null;
  state.rawText = "";

  if (els.badge) {
    els.badge.textContent = isDelimitedExt(state.ext)
      ? state.ext.slice(1).toUpperCase()
      : badgeLabel(state.category);
    els.badge.dataset.cat = state.category;
  }
  if (els.filename) {
    els.filename.textContent = file.name || "Untitled";
    els.filename.title = file.name || "";
  }
  showNotice("");
  showLoading(`正在读取 ${file.name || "文件"}...`);
  syncSessionUi();

  try {
    const item = await readResourceWithSessionFallback(file, myGen);
    if (!item || myGen !== state.loadGen) return;

    // Lazy decoding: avoid wasting CPU on unused base64 <-> Uint8Array conversions!
    if (typeof item.blob === "string") {
      state.rawBase64 = item.blob;
      if (item._bytes) state.rawBytes = item._bytes;
      if (state.category === "html") {
        state.rawBytes = item._bytes || base64ToUint8Array(item.blob);
        state.rawText = decodeUtf8(state.rawBytes);
      }
    } else if (typeof item.text === "string") {
      state.rawText = item.text.replace(/^\uFEFF/, "");
    } else {
      throw new Error("不支持的资源内容格式。");
    }

    if (state.category === "html") {
      if (state.htmlInteractive) {
        await mountNativeHtmlDocument(false);
      } else {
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
      await renderExcelFlow(null, 0, state.xlPageSize, myGen);
    } else {
      hideLoading();
      clearMount();
      const wrap = document.createElement("div");
      wrap.className = "rp-source-wrap";
      const ta = document.createElement("textarea");
      ta.className = "rp-source-editor";
      ta.readOnly = true;
      ta.value = state.rawText || decodeUtf8(getRawBytes());
      wrap.appendChild(ta);
      els.mount.appendChild(wrap);
    }
  } catch (err) {
    if (myGen !== state.loadGen) return;
    showError(err?.message || String(err));
  }
}

// =========================================================================
// Register MCP App Handlers BEFORE connect()
// =========================================================================

app.ontoolinput = (params) => {
  const file = params?.arguments?.file;
  if (file?.resourceUri) {
    loadFile(file);
  }
};

app.ontoolresult = (result) => {
  const sc = result?.structuredContent;
  if (!sc) return;
  const accepted = applySessionSnapshot(sc, { reconcile: false });
  if (!accepted) return;
  const file = sc.file;
  if (file?.resourceUri) {
    const stillOpen = !Array.isArray(sc.tabs) || sc.tabs.some((t) => t.resourceUri === file.resourceUri);
    if (stillOpen) loadFile(file);
  }
};

app.onhostcontextchanged = (ctx) => {
  applyTheme(ctx);
};

async function boot() {
  wireSettingsPopover();
  try {
    await app.connect();
    applyTheme(app.getHostContext());
    callTool("app_session_tabs", { action: "list" })
      .then((res) => {
        applySessionSnapshot(res, { reconcile: false, preserveOptimisticUri: state.file?.resourceUri || null });
      })
      .catch(() => {});
  } catch (err) {
    showError(`MCP App 初始化连接失败：${err?.message || err}`);
  }
}

boot();

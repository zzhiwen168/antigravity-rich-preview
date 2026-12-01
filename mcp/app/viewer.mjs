import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps/app-with-deps";
import * as pdfjsLib from "../../sidecars/file_preview/node_modules/pdfjs-dist/build/pdf.min.mjs";
import * as pdfjsWorker from "../../sidecars/file_preview/node_modules/pdfjs-dist/build/pdf.worker.min.mjs";

// Attach bundled worker directly on globalThis so PDF.js v4 runs completely offline
// without spawning an external Web Worker (which MCP App strict CSP blocks).
globalThis.pdfjsWorker = pdfjsWorker;

const app = new App(
  { name: "Rich File Preview", version: "1.2.2" },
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
  file: null, // { name, resourceUri }
  ext: "",
  category: "",
  rawBase64: "",
  rawBytes: null,
  rawText: "",
  canWrite: false,
  cleanup: null,
  loadedUri: null,
  // HTML native mode state
  htmlMode: "auto", // auto | native | w1440 | w1600 | w1920 | mobile | source
  htmlAutoTargetW: null, // null = native 1:1, or numeric width when real overflow is detected
  htmlHudCollapsed: true,
  htmlMounted: false,
  htmlStyleEls: [],
  htmlInlineStyledEls: [],
  htmlHudHost: null,
  htmlHudShadow: null,
  htmlSourceOpen: false,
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
  // Excel state
  xlCacheKey: null,
  xlSheet: null,
  xlPage: 0,
  xlSearch: "",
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

// Keep genuine native viewport metrics before any virtualization override
const nativeInnerWidthDesc = Object.getOwnPropertyDescriptor(window, "innerWidth");
const nativeInnerHeightDesc = Object.getOwnPropertyDescriptor(window, "innerHeight");
const nativeClientWidthDesc = Object.getOwnPropertyDescriptor(Element.prototype, "clientWidth");
const nativeClientHeightDesc = Object.getOwnPropertyDescriptor(Element.prototype, "clientHeight");
const nativeMatchMedia = window.matchMedia.bind(window);
const nativeDocAddEvt = document.addEventListener.bind(document);
const nativeWinAddEvt = window.addEventListener.bind(window);

let virtualViewport = null; // null | { width, height, scale }
let domContentLoadedShimActive = false;

function getRealWindowWidth() {
  return nativeInnerWidthDesc?.get ? nativeInnerWidthDesc.get.call(window) : window.innerWidth;
}

function getRealWindowHeight() {
  return nativeInnerHeightDesc?.get ? nativeInnerHeightDesc.get.call(window) : window.innerHeight;
}

function installViewportVirtualizer() {
  try {
    Object.defineProperty(window, "innerWidth", {
      configurable: true,
      get() {
        return virtualViewport ? virtualViewport.width : getRealWindowWidth();
      },
    });
    Object.defineProperty(window, "innerHeight", {
      configurable: true,
      get() {
        return virtualViewport ? virtualViewport.height : getRealWindowHeight();
      },
    });
  } catch {
    // non-configurable on some engines
  }

  try {
    Object.defineProperty(document.documentElement, "clientWidth", {
      configurable: true,
      get() {
        if (virtualViewport) return virtualViewport.width;
        return nativeClientWidthDesc?.get
          ? nativeClientWidthDesc.get.call(document.documentElement)
          : getRealWindowWidth();
      },
    });
    Object.defineProperty(document.documentElement, "clientHeight", {
      configurable: true,
      get() {
        if (virtualViewport) return virtualViewport.height;
        return nativeClientHeightDesc?.get
          ? nativeClientHeightDesc.get.call(document.documentElement)
          : getRealWindowHeight();
      },
    });
  } catch {
    // ignore
  }

  window.matchMedia = (query) => {
    if (!virtualViewport || typeof query !== "string") {
      return nativeMatchMedia(query);
    }
    const rewritten = rewriteMediaQueryCondition(query, virtualViewport.width, virtualViewport.height);
    return nativeMatchMedia(rewritten);
  };
}

function installReadyEventShim() {
  document.addEventListener = function (type, listener, options) {
    if (domContentLoadedShimActive && type === "DOMContentLoaded" && typeof listener === "function") {
      queueMicrotask(() => {
        try {
          listener.call(document, new Event("DOMContentLoaded"));
        } catch (err) {
          console.warn("[rich-preview] DOMContentLoaded handler error:", err);
        }
      });
      return;
    }
    return nativeDocAddEvt(type, listener, options);
  };

  window.addEventListener = function (type, listener, options) {
    if (domContentLoadedShimActive && (type === "load" || type === "DOMContentLoaded") && typeof listener === "function") {
      setTimeout(() => {
        try {
          listener.call(window, new Event(type));
        } catch (err) {
          console.warn(`[rich-preview] ${type} handler error:`, err);
        }
      }, 0);
      return;
    }
    return nativeWinAddEvt(type, listener, options);
  };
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

function measureHorizontalOverflowWidth() {
  const realW = Math.max(240, getRealWindowWidth());
  const baseW = virtualViewport ? virtualViewport.width : realW;
  let neededW = 0;

  const docScrollW = Math.max(
    document.documentElement.scrollWidth || 0,
    document.body.scrollWidth || 0
  );
  if (docScrollW > baseW + 20 && docScrollW <= 2600) {
    neededW = Math.max(neededW, docScrollW);
  }

  // Detect horizontal clipping inside any visible block/slide/stage container
  // (catches id-based containers like #deck-stage shrunk by flex-shrink:1!)
  const candidates = document.body.querySelectorAll("div, section, main, article");
  for (const el of candidates) {
    if (el.id === "__rp_html_hud__") continue;
    const cw = el.clientWidth || 0;
    const ch = el.clientHeight || 0;
    const sw = el.scrollWidth || 0;
    if (cw < 240 || ch < 80 || sw <= cw + 18 || sw > 2600) continue;

    const cs = window.getComputedStyle(el);
    if (cs.display === "none" || cs.visibility === "hidden") continue;
    if (cs.whiteSpace === "nowrap") continue;
    // Skip intentionally scrollable containers (tables, carousels, code blocks)
    if (cs.overflowX === "auto" || cs.overflowX === "scroll") continue;

    const estW = Math.max(sw, Math.ceil(baseW * (sw / cw)));
    if (estW > neededW && estW <= 2600) {
      neededW = estW;
    }

    // If a self-scaling stage (has CSS transform, e.g. #deck-stage) is clipped only because
    // its flex parent shrank it (missing flex-shrink: 0), lock flex-shrink: 0 so opening
    // speaker notes or switching viewports never crushes it back into a square.
    const parentCs = el.parentElement ? window.getComputedStyle(el.parentElement) : null;
    if (
      parentCs &&
      (parentCs.display === "flex" || parentCs.display === "inline-flex") &&
      cs.transform &&
      cs.transform !== "none" &&
      cs.flexShrink !== "0"
    ) {
      el.style.flexShrink = "0";
    }
  }

  return neededW > baseW + 18 ? neededW : 0;
}

function rewriteMediaQueryCondition(cond, vw, vh) {
  return cond.replace(
    /\(\s*(min-width|max-width|min-height|max-height)\s*:\s*(\d+(?:\.\d+)?)px\s*\)/gi,
    (full, prop, numStr) => {
      const n = Number(numStr);
      const p = prop.toLowerCase();
      if (p === "max-width") return vw <= n ? "(min-width: 0px)" : "(max-width: 0px)";
      if (p === "min-width") return vw >= n ? "(min-width: 0px)" : "(max-width: 0px)";
      if (p === "max-height") return vh <= n ? "(min-width: 0px)" : "(max-width: 0px)";
      if (p === "min-height") return vh >= n ? "(min-width: 0px)" : "(max-width: 0px)";
      return full;
    }
  );
}

function virtualizeCssText(cssText, vw, vh) {
  if (!vw || !vh) return cssText;
  const pxPerVw = vw / 100;
  const pxPerVh = vh / 100;
  const pxPerVmin = Math.min(vw, vh) / 100;
  const pxPerVmax = Math.max(vw, vh) / 100;

  // 1. Rewrite @media width/height breakpoints against virtual viewport
  let out = cssText.replace(/@media\s+([^{]+)\{/gi, (full, cond) => {
    return `@media ${rewriteMediaQueryCondition(cond, vw, vh)}{`;
  });

  // 2. Rewrite viewport units (vw, vh, dvw, dvh, svw, svh, lvw, lvh, vmin, vmax)
  // Avoid matching inside words by requiring number + unit + boundary
  out = out.replace(
    /(-?\d*\.?\d+)(dvw|svw|lvw|vw|dvh|svh|lvh|vh|vmin|vmax)\b/gi,
    (full, numStr, unit) => {
      const val = Number(numStr);
      if (!Number.isFinite(val)) return full;
      const u = unit.toLowerCase();
      let factor = pxPerVw;
      if (u.endsWith("vh")) factor = pxPerVh;
      else if (u === "vmin") factor = pxPerVmin;
      else if (u === "vmax") factor = pxPerVmax;
      return `${+(val * factor).toFixed(2)}px`;
    }
  );

  return out;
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
        right: 10px;
        z-index: 2147483647;
        pointer-events: auto;
        font-family: "Segoe UI", "Microsoft YaHei", system-ui, sans-serif;
        font-size: 11.5px;
        display: flex;
        align-items: center;
        gap: 4px;
        padding: 4px 6px;
        border-radius: 999px;
        background: rgba(15, 23, 42, 0.84);
        border: 1px solid rgba(148, 163, 184, 0.32);
        backdrop-filter: blur(10px);
        box-shadow: 0 6px 20px rgba(0, 0, 0, 0.35);
        color: #f1f5f9;
        opacity: 0.72;
        transition: opacity 0.16s ease;
        user-select: none;
      }
      .hud-wrap:hover, .hud-wrap.pinned {
        opacity: 1;
      }
      .hud-wrap.collapsed {
        padding: 3px 8px;
        opacity: 0.55;
      }
      .hud-wrap.collapsed:hover {
        opacity: 1;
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

  shadow.getElementById("srcCopy")?.addEventListener("click", () => {
    const val = shadow.getElementById("srcTa").value;
    navigator.clipboard?.writeText(val).catch(() => {});
  });

  shadow.getElementById("srcSave")?.addEventListener("click", async () => {
    const btn = shadow.getElementById("srcSave");
    const ta = shadow.getElementById("srcTa");
    try {
      btn.disabled = true;
      btn.textContent = "保存中...";
      await app.request(
        {
          method: "com.google.antigravity/resources/write",
          params: { uri: state.file.resourceUri, text: ta.value },
        },
        PassthroughSchema
      );
      state.rawText = ta.value;
      btn.textContent = "已保存";
      setTimeout(() => {
        btn.disabled = false;
        btn.textContent = "保存并刷新";
        state.htmlSourceOpen = false;
        shadow.getElementById("srcOverlay").classList.add("hidden");
        mountNativeHtmlDocument(true);
      }, 400);
    } catch (err) {
      btn.disabled = false;
      btn.textContent = `保存失败: ${err?.message || err}`;
    }
  });
}

function updateHtmlHud() {
  if (!state.htmlHudShadow) return;
  const wrap = state.htmlHudShadow.getElementById("hudWrap");
  if (!wrap) return;

  if (state.htmlHudCollapsed) {
    wrap.className = "hud-wrap collapsed";
    const tag = virtualViewport ? `${virtualViewport.width} (${Math.round(virtualViewport.scale * 100)}%)` : "预览";
    wrap.innerHTML = `<button class="hud-btn" id="hudExpand" title="展开预览视口与源码控制条">${tag} ▾</button>`;
    state.htmlHudShadow.getElementById("hudExpand")?.addEventListener("click", () => {
      state.htmlHudCollapsed = false;
      updateHtmlHud();
    });
    return;
  }

  const m = state.htmlMode;
  const pct = virtualViewport ? `${Math.round(virtualViewport.scale * 100)}%` : "100%";
  const dim = virtualViewport ? `${virtualViewport.width}×${virtualViewport.height} (${pct})` : `${getRealWindowWidth()}×${getRealWindowHeight()}`;

  wrap.className = "hud-wrap";
  wrap.innerHTML = `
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
    <button class="hud-btn" id="hudCollapse" title="收起控制条">✕</button>
  `;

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

  state.htmlHudShadow.getElementById("hudCollapse")?.addEventListener("click", () => {
    state.htmlHudCollapsed = true;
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
  // "auto": stays native (null) unless real horizontal overflow was measured!
  return state.htmlAutoTargetW;
}

function recomputeAutoFit() {
  // Always test at genuine native 1:1 first so responsive pages adapt directly to sidebar size!
  state.htmlAutoTargetW = null;
  applyHtmlViewportMode();
  requestAnimationFrame(() => {
    if (state.htmlMode !== "auto") return;
    const realW = Math.max(240, getRealWindowWidth());
    const overflowW = measureHorizontalOverflowWidth();
    if (overflowW > realW + 18) {
      // Snap cleanly to the smallest standard desktop width >= overflowW
      const snapped =
        overflowW <= 1280 ? 1280 :
        overflowW <= 1440 ? 1440 :
        overflowW <= 1600 ? 1600 :
        overflowW <= 1920 ? 1920 : Math.min(2400, overflowW);
      state.htmlAutoTargetW = snapped;
      applyHtmlViewportMode();
      // Second pass in case snapping revealed a still-wider inner card
      requestAnimationFrame(() => {
        if (state.htmlMode !== "auto") return;
        const stillW = measureHorizontalOverflowWidth();
        if (stillW > snapped + 18) {
          state.htmlAutoTargetW =
            stillW <= 1600 ? 1600 :
            stillW <= 1920 ? 1920 : Math.min(2400, stillW);
          applyHtmlViewportMode();
        }
        updateHtmlHud();
      });
      return;
    }
    updateHtmlHud();
  });
}

function applyHtmlViewportMode() {
  const realW = Math.max(240, getRealWindowWidth());
  const realH = Math.max(200, getRealWindowHeight());
  const isFullApp = isFullViewportAppHtml(state.rawText);
  const targetW = computeHtmlTargetWidth();

  let targetVp = null;
  if (targetW) {
    if (state.htmlMode === "mobile") {
      const s = Math.min(1, realW / 390);
      targetVp = {
        width: 390,
        height: Math.max(700, Math.round(realH / s)),
        scale: s,
        mobile: true,
      };
    } else if (realW < targetW) {
      const scale = realW / targetW;
      const vh = Math.max(300, Math.round(realH / scale));
      targetVp = { width: targetW, height: vh, scale, mobile: false };
    } else {
      targetVp = null;
    }
  }

  virtualViewport = targetVp;

  // Rewrite all user <style> blocks from pristine original CSS
  for (const stEl of state.htmlStyleEls) {
    const orig = stEl.dataset.rpOrigCss ?? "";
    stEl.textContent = targetVp ? virtualizeCssText(orig, targetVp.width, targetVp.height) : orig;
  }

  // Rewrite inline style attributes that contain vw/vh units
  for (const el of state.htmlInlineStyledEls) {
    const orig = el.dataset.rpOrigStyle ?? "";
    el.setAttribute(
      "style",
      targetVp ? virtualizeCssText(orig, targetVp.width, targetVp.height) : orig
    );
  }

  // Apply root & body transform cleanly WITHOUT letting html { display: flex/grid } shift body!
  const htmlEl = document.documentElement;
  const bodyEl = document.body;

  if (targetVp) {
    htmlEl.style.setProperty("display", "block", "important");
    htmlEl.style.setProperty("position", "relative", "important");
    htmlEl.style.setProperty("width", `${realW}px`, "important");
    htmlEl.style.setProperty("height", `${realH}px`, "important");
    htmlEl.style.setProperty("margin", "0", "important");
    htmlEl.style.setProperty("padding", "0", "important");
    htmlEl.style.setProperty("overflow-x", "hidden", "important");
    htmlEl.style.setProperty("overflow-y", isFullApp && !targetVp.mobile ? "hidden" : "auto", "important");

    const leftOffset = targetVp.mobile
      ? Math.max(0, Math.floor((realW - targetVp.width * targetVp.scale) / 2))
      : 0;
    bodyEl.style.setProperty("position", "absolute", "important");
    bodyEl.style.setProperty("top", "0", "important");
    bodyEl.style.setProperty("left", `${leftOffset}px`, "important");
    bodyEl.style.setProperty("margin", "0", "important");
    bodyEl.style.setProperty("width", `${targetVp.width}px`, "important");
    bodyEl.style.setProperty("min-width", `${targetVp.width}px`, "important");
    bodyEl.style.setProperty("max-width", `${targetVp.width}px`, "important");
    if (isFullApp && !targetVp.mobile) {
      bodyEl.style.setProperty("height", `${targetVp.height}px`, "important");
      bodyEl.style.setProperty("min-height", `${targetVp.height}px`, "important");
    } else {
      bodyEl.style.removeProperty("height");
      bodyEl.style.setProperty("min-height", `${targetVp.height}px`, "important");
    }
    bodyEl.style.setProperty("transform-origin", "top left", "important");
    bodyEl.style.setProperty("transform", `scale(${targetVp.scale})`, "important");
  } else {
    // Restore pristine original inline styles on <html> and <body>
    const origHtmlStyle = htmlEl.dataset.rpOrigHtmlStyle || "";
    if (origHtmlStyle) htmlEl.setAttribute("style", origHtmlStyle);
    else htmlEl.removeAttribute("style");

    const origBodyStyle = bodyEl.dataset.rpOrigBodyStyle || "";
    if (origBodyStyle) bodyEl.setAttribute("style", origBodyStyle);
    else bodyEl.removeAttribute("style");
  }

  // Notify user scripts (e.g. slide scalers, WebGL/canvas resizers) to recalculate immediately
  window.dispatchEvent(new Event("resize"));
}

function ensureSafeStorage() {
  // Opaque MCP App iframes may throw SecurityError on localStorage/sessionStorage access.
  for (const key of ["localStorage", "sessionStorage"]) {
    try {
      void window[key];
    } catch {
      const mem = new Map();
      const polyfill = {
        getItem: (k) => (mem.has(String(k)) ? mem.get(String(k)) : null),
        setItem: (k, v) => mem.set(String(k), String(v)),
        removeItem: (k) => mem.delete(String(k)),
        clear: () => mem.clear(),
        key: (i) => Array.from(mem.keys())[i] ?? null,
        get length() {
          return mem.size;
        },
      };
      try {
        Object.defineProperty(window, key, { configurable: true, get: () => polyfill });
      } catch {
        // ignore
      }
    }
  }
}

async function mountNativeHtmlDocument(isReload = false) {
  state.htmlMounted = true;
  ensureSafeStorage();
  installViewportVirtualizer();
  installReadyEventShim();

  // Remove our own viewer CSS & #rp-root so ZERO viewer rules or elements touch the user's HTML!
  els.viewerStyle?.remove();
  els.root?.remove();

  // If reloading after edit, clean previous user head/body nodes while keeping our HUD intact
  if (isReload) {
    document.head.querySelectorAll("[data-rp-user-node]").forEach((n) => n.remove());
    document.body.innerHTML = "";
  }

  ensureHtmlHud();

  const parsed = new DOMParser().parseFromString(state.rawText, "text/html");

  // 1. Copy attributes from parsed <html> (e.g. data-theme, class, lang) onto real <html>
  const htmlEl = document.documentElement;
  htmlEl.removeAttribute("data-theme");
  htmlEl.removeAttribute("style");
  for (const attr of Array.from(parsed.documentElement.attributes)) {
    htmlEl.setAttribute(attr.name, attr.value);
  }
  htmlEl.dataset.rpOrigHtmlStyle = parsed.documentElement.getAttribute("style") || "";

  // 2. Copy <title>, allowlisted <link>, and <style> elements into real <head>
  if (parsed.title) document.title = parsed.title;
  state.htmlStyleEls = [];
  state.htmlInlineStyledEls = [];

  parsed.head.querySelectorAll('link[rel="stylesheet"], link[rel="preconnect"]').forEach((lnk) => {
    const href = lnk.getAttribute("href") || "";
    if (/^https:\/\//i.test(href)) {
      const clone = document.createElement("link");
      for (const attr of Array.from(lnk.attributes)) clone.setAttribute(attr.name, attr.value);
      clone.dataset.rpUserNode = "1";
      document.head.appendChild(clone);
    }
  });

  // Collect all <style> elements (from both head & body)
  const allStyles = Array.from(parsed.querySelectorAll("style"));
  for (const st of allStyles) {
    const cssText = st.textContent || "";
    const realSt = document.createElement("style");
    realSt.dataset.rpUserNode = "1";
    realSt.dataset.rpOrigCss = cssText;
    realSt.textContent = cssText;
    document.head.appendChild(realSt);
    state.htmlStyleEls.push(realSt);
    st.remove();
  }

  // Collect all <script> tags in document order before moving DOM
  const scripts = [];
  parsed.querySelectorAll("script").forEach((s) => {
    scripts.push({
      type: (s.getAttribute("type") || "").trim().toLowerCase(),
      src: s.getAttribute("src") || "",
      code: s.textContent || "",
    });
    s.remove();
  });

  // 3. Copy parsed <body> attributes & children into real <body>
  const bodyEl = document.body;
  for (const attr of Array.from(bodyEl.attributes)) bodyEl.removeAttribute(attr.name);
  for (const attr of Array.from(parsed.body.attributes)) {
    bodyEl.setAttribute(attr.name, attr.value);
  }
  bodyEl.dataset.rpOrigBodyStyle = parsed.body.getAttribute("style") || "";
  bodyEl.innerHTML = "";
  while (parsed.body.firstChild) {
    bodyEl.appendChild(document.adoptNode(parsed.body.firstChild));
  }

  // Track any elements with inline style containing vw/vh units
  bodyEl.querySelectorAll("[style]").forEach((el) => {
    const s = el.getAttribute("style") || "";
    if (/\d+(?:dvw|svw|lvw|vw|dvh|svh|lvh|vh|vmin|vmax)\b/i.test(s)) {
      el.dataset.rpOrigStyle = s;
      state.htmlInlineStyledEls.push(el);
    }
  });

  // 4. Apply initial virtual viewport BEFORE scripts execute so initial JS measurements see the exact virtual width!
  applyHtmlViewportMode();
  updateHtmlHud();

  // 5. Execute scripts in order with DOMContentLoaded/load shim active
  domContentLoadedShimActive = true;
  for (const s of scripts) {
    if (s.type && !["text/javascript", "application/javascript", "module"].includes(s.type)) {
      continue;
    }
    try {
      if (s.src) {
        if (!/^https:\/\//i.test(s.src)) continue;
        await new Promise((resolve) => {
          const el = document.createElement("script");
          el.dataset.rpUserNode = "1";
          if (s.type === "module") el.type = "module";
          el.src = s.src;
          el.onload = resolve;
          el.onerror = resolve;
          document.body.appendChild(el);
        });
      } else if (s.code.trim()) {
        const el = document.createElement("script");
        el.dataset.rpUserNode = "1";
        if (s.type === "module") {
          el.type = "module";
          el.textContent = s.code;
        } else {
          el.textContent = s.code;
        }
        document.body.appendChild(el);
      }
    } catch (err) {
      console.warn("[rich-preview] script error:", err);
    }
  }

  // 6. After scripts settle, evaluate auto-fit (stays native 1:1 if page fits; only scales on genuine overflow)
  setTimeout(() => {
    if (state.htmlMode === "auto") {
      recomputeAutoFit();
    } else {
      window.dispatchEvent(new Event("resize"));
    }
  }, 150);

  // Re-fit whenever Antigravity's side pane is resized by the user
  let resizeTimer = null;
  nativeWinAddEvt("resize", (e) => {
    // Only react to real host window resize (trusted events), not our synthetic dispatches
    if (e && e.isTrusted === false) return;
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (state.htmlMode === "auto") {
        recomputeAutoFit();
      } else {
        applyHtmlViewportMode();
        updateHtmlHud();
      }
    }, 60);
  });
}

// =========================================================================
// 2. PPT / PPTX Viewer (Office COM + Pure-JS OOXML Fallback)
// =========================================================================

async function renderPptFlow(mode = "auto") {
  state.pptMode = mode;
  showLoading(mode === "fast" ? "正在极速解析 PPTX..." : "正在渲染幻灯片（首次转换会自动缓存）...");
  try {
    const data = await callTool("app_render_ppt_bytes", {
      filename: state.file.name,
      base64: state.pptBlobKey ? undefined : state.rawBase64,
      cacheKey: state.pptBlobKey || undefined,
      mode,
    });
    if (data.blobKey) state.pptBlobKey = data.blobKey;
    showNotice(data.fallbackNotice || "");
    hideLoading();

    if (data.kind === "pdf-chunked") {
      await fetchAndRenderChunkedPdf(data, "ppt");
      return;
    }
    mountPptPlayer(data);
  } catch (err) {
    showError(err?.message || String(err));
  }
}

function mountPptPlayer(data) {
  clearMount();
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
    const val = isOffice ? res.dataUri : res.html;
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
      const n = Number(e.target.value);
      if (Number.isFinite(n)) goTo(n - 1);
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
      const box = thumbs.children[i]?.querySelector(".rp-ppt-thumb-box");
      if (!box || box.dataset.loaded) continue;
      try {
        const val = await fetchSlide(slides[i].index);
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
      if (state.pptSlideIdx !== clamped) return;
      if (isOffice) {
        frame.innerHTML = `<img src="${val}" alt="Slide ${slide.index}"/>`;
      } else {
        frame.innerHTML = `<div class="rp-ooxml-scaler" style="width:${baseW}px;height:${baseH}px;">${val}</div>`;
      }
      updateScale();
      if (clamped + 1 < total) fetchSlide(slides[clamped + 1].index).catch(() => {});
    } catch (err) {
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

async function renderDocxFast() {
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

    await window.docx.renderAsync(state.rawBytes, inner, null, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      breakPages: true,
      useBase64URL: true,
    });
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
    showError(err?.message || String(err));
  }
}

async function renderWordOfficePdf() {
  showLoading("正在调用 Office 转换为高保真 PDF...");
  try {
    const meta = await callTool("app_render_word_pdf_bytes", {
      filename: state.file.name,
      base64: state.rawBase64,
    });
    await fetchAndRenderChunkedPdf(meta, "word");
  } catch (err) {
    if (state.ext === ".docx") {
      showNotice(`Office 转换失败（${err?.message || err}），已自动回退到 docx-preview。`);
      await renderDocxFast();
    } else {
      showError(err?.message || String(err));
    }
  }
}

async function fetchAndRenderChunkedPdf(meta, sourceKind) {
  showLoading("正在加载 PDF 页面...");
  const totalBytes = meta.totalBytes || 0;
  const chunkSize = meta.chunkSize || 524288;
  const full = new Uint8Array(totalBytes);
  let offset = 0;
  while (offset < totalBytes) {
    const ch = await callTool("app_get_pdf_chunk", {
      cacheKey: meta.cacheKey,
      offset,
      length: Math.min(chunkSize, totalBytes - offset),
    });
    const part = base64ToUint8Array(ch.base64);
    full.set(part, offset);
    offset += part.length;
    if (part.length === 0) break;
  }

  clearMount();
  const pdfDoc = await pdfjsLib.getDocument({ data: full, disableWorker: true }).promise;
  const numPages = pdfDoc.numPages;
  hideLoading();

  const scroll = document.createElement("div");
  scroll.className = "rp-pdf-scroll";
  els.mount.appendChild(scroll);

  let cancelled = false;
  const wraps = [];

  async function paintPages() {
    scroll.innerHTML = "";
    wraps.length = 0;
    const first = await pdfDoc.getPage(1);
    const vp1 = first.getViewport({ scale: 1 });
    const aw = Math.max(200, scroll.clientWidth - 24);
    const scale = state.pdfZoom === "fit" ? Math.min(2.0, aw / vp1.width) : state.pdfZoom;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);

    for (let i = 1; i <= numPages; i++) {
      if (cancelled) return;
      const page = i === 1 ? first : await pdfDoc.getPage(i);
      const vp = page.getViewport({ scale });
      const wrap = document.createElement("div");
      wrap.className = "rp-pdf-page";
      wrap.style.width = `${Math.round(vp.width)}px`;
      wrap.style.height = `${Math.round(vp.height)}px`;

      const canvas = document.createElement("canvas");
      canvas.width = Math.round(vp.width * dpr);
      canvas.height = Math.round(vp.height * dpr);
      canvas.style.width = `${Math.round(vp.width)}px`;
      canvas.style.height = `${Math.round(vp.height)}px`;

      const badge = document.createElement("div");
      badge.className = "rp-pdf-badge";
      badge.textContent = `${i} / ${numPages}`;

      wrap.appendChild(canvas);
      wrap.appendChild(badge);
      scroll.appendChild(wrap);
      wraps.push(wrap);

      const ctx = canvas.getContext("2d");
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
    }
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
    document.getElementById("pdfJump")?.addEventListener("change", (e) => {
      const idx = Math.max(0, Math.min(numPages - 1, Number(e.target.value) - 1));
      wraps[idx]?.scrollIntoView({ behavior: "smooth", block: "start" });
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
  await paintPages();

  let timer = null;
  const ro = new ResizeObserver(() => {
    if (state.pdfZoom !== "fit") return;
    clearTimeout(timer);
    timer = setTimeout(() => {
      if (!cancelled) paintPages();
    }, 180);
  });
  ro.observe(scroll);

  state.cleanup = () => {
    cancelled = true;
    clearTimeout(timer);
    ro.disconnect();
    pdfDoc.destroy?.();
  };
}

// =========================================================================
// 4. Excel / CSV Viewer
// =========================================================================

async function renderExcelFlow(sheet = null, page = 0) {
  showLoading("正在解析表格...");
  try {
    const data = await callTool("app_render_excel_bytes", {
      filename: state.file.name,
      base64: state.xlCacheKey ? undefined : state.rawBase64,
      cacheKey: state.xlCacheKey || undefined,
      sheet: sheet || undefined,
      page,
      pageSize: 250,
    });
    state.xlCacheKey = data.cacheKey;
    state.xlSheet = data.activeSheet;
    state.xlPage = data.page || 0;
    hideLoading();
    mountExcelGrid(data);
  } catch (err) {
    showError(err?.message || String(err));
  }
}

function mountExcelGrid(data) {
  clearMount();

  els.controls.innerHTML = `
    <div class="rp-group">
      <input id="xlSearch" class="rp-input" style="width:140px;" placeholder="搜索单元格..." value="${escapeHtml(state.xlSearch)}" />
    </div>
    <div class="rp-group">
      <button class="rp-btn" id="xlPrev" ${data.page <= 0 ? "disabled" : ""}>上一页</button>
      <span class="rp-label">${(data.page || 0) + 1}/${data.totalPages || 1}</span>
      <button class="rp-btn" id="xlNext" ${data.page + 1 >= data.totalPages ? "disabled" : ""}>下一页</button>
    </div>
    <div class="rp-spacer"></div>
    <span class="rp-label">${data.totalRows} 行 × ${data.totalCols} 列</span>
  `;

  const layout = document.createElement("div");
  layout.className = "rp-xl-layout";

  const fbar = document.createElement("div");
  fbar.className = "rp-xl-formula";
  fbar.innerHTML = `
    <span id="xlRef" class="rp-xl-ref">A1</span>
    <span id="xlFx" class="rp-xl-fx">点击单元格查看内容或公式</span>
    <button id="xlCopy" class="rp-btn">复制</button>
  `;

  const scroll = document.createElement("div");
  scroll.className = "rp-xl-scroll";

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
  table.className = "rp-xl-table";

  const cg = document.createElement("colgroup");
  const c0 = document.createElement("col");
  c0.style.width = "44px";
  cg.appendChild(c0);
  for (const w of data.colWidths || []) {
    const col = document.createElement("col");
    col.style.width = `${w}px`;
    cg.appendChild(col);
  }
  table.appendChild(cg);

  const thead = document.createElement("thead");
  const htr = document.createElement("tr");
  const corner = document.createElement("th");
  corner.className = "corner-hdr";
  corner.textContent = "#";
  htr.appendChild(corner);
  for (const letter of data.colLetters || []) {
    const th = document.createElement("th");
    th.textContent = letter;
    htr.appendChild(th);
  }
  thead.appendChild(htr);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  const kw = state.xlSearch.trim().toLowerCase();
  let selectedTd = null;
  let selectedText = "";

  (data.rows || []).forEach((row, rIdx) => {
    const tr = document.createElement("tr");
    const rh = document.createElement("td");
    rh.className = "row-hdr";
    rh.textContent = String(row.rowNumber);
    tr.appendChild(rh);

    (row.cells || []).forEach((cell, cIdx) => {
      const k = `${rIdx},${cIdx}`;
      if (mergeShadow.has(k)) return;
      const td = document.createElement("td");
      const m = mergeStart.get(k);
      if (m) {
        if (m.rowspan > 1) td.rowSpan = m.rowspan;
        if (m.colspan > 1) td.colSpan = m.colspan;
      }
      const txt = cell ? cell.w : "";
      td.textContent = txt;
      if (cell && cell.t === "n") td.classList.add("num");
      if (kw && txt.toLowerCase().includes(kw)) td.classList.add("hit");
      td.addEventListener("click", () => {
        if (selectedTd) selectedTd.classList.remove("selected");
        selectedTd = td;
        td.classList.add("selected");
        const ref = `${data.colLetters[cIdx] || ""}${row.rowNumber}`;
        selectedText = cell?.f ? `${cell.f}  =>  ${txt}` : txt;
        document.getElementById("xlRef").textContent = ref;
        document.getElementById("xlFx").textContent = selectedText || "(空)";
      });
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  table.appendChild(tbody);
  scroll.appendChild(table);

  const sheetsBar = document.createElement("div");
  sheetsBar.className = "rp-xl-sheets";
  for (const name of data.sheetNames || []) {
    const tab = document.createElement("button");
    tab.className = "rp-sheet-tab" + (name === data.activeSheet ? " active" : "");
    tab.textContent = name;
    tab.addEventListener("click", () => renderExcelFlow(name, 0));
    sheetsBar.appendChild(tab);
  }

  layout.appendChild(fbar);
  layout.appendChild(scroll);
  layout.appendChild(sheetsBar);
  els.mount.appendChild(layout);

  document.getElementById("xlCopy")?.addEventListener("click", () => {
    if (selectedText) navigator.clipboard?.writeText(selectedText).catch(() => {});
  });
  document.getElementById("xlPrev")?.addEventListener("click", () => {
    renderExcelFlow(data.activeSheet, Math.max(0, data.page - 1));
  });
  document.getElementById("xlNext")?.addEventListener("click", () => {
    renderExcelFlow(data.activeSheet, data.page + 1);
  });
  document.getElementById("xlSearch")?.addEventListener("input", (e) => {
    state.xlSearch = e.target.value;
    const q = state.xlSearch.trim().toLowerCase();
    tbody.querySelectorAll("td:not(.row-hdr)").forEach((td) => {
      td.classList.toggle("hit", Boolean(q) && td.textContent.toLowerCase().includes(q));
    });
  });
}

// =========================================================================
// Main File Loader (Antigravity `antigravity-file://` via `resources/read`)
// =========================================================================

async function loadFile(file) {
  if (!file || !file.resourceUri) return;
  if (state.loadedUri === file.resourceUri) return;
  state.loadedUri = file.resourceUri;
  state.file = file;
  state.ext = extOf(file.name);
  state.category = categoryOf(state.ext);
  state.pptBlobKey = null;
  state.pptSlideIdx = 0;
  state.xlCacheKey = null;
  state.xlSheet = null;
  state.xlPage = 0;

  if (els.badge) {
    els.badge.textContent = badgeLabel(state.category);
    els.badge.dataset.cat = state.category;
  }
  if (els.filename) {
    els.filename.textContent = file.name || "Untitled";
    els.filename.title = file.name || "";
  }
  showNotice("");
  showLoading(`正在读取 ${file.name || "文件"}...`);

  try {
    const res = await app.readServerResource({ uri: file.resourceUri });
    const item = res?.contents?.[0];
    if (!item) throw new Error("宿主未返回文件内容。");

    if (typeof item.blob === "string") {
      state.rawBase64 = item.blob;
      state.rawBytes = base64ToUint8Array(item.blob);
      state.rawText = state.category === "html" ? decodeUtf8(state.rawBytes) : "";
    } else if (typeof item.text === "string") {
      state.rawText = item.text.replace(/^\uFEFF/, "");
      state.rawBytes = new TextEncoder().encode(item.text);
      state.rawBase64 = uint8ArrayToBase64(state.rawBytes);
    } else {
      throw new Error("不支持的资源内容格式。");
    }

    if (state.category === "html") {
      await mountNativeHtmlDocument(false);
    } else if (state.category === "ppt") {
      await renderPptFlow("auto");
    } else if (state.category === "word") {
      if (state.ext === ".docx") {
        await renderDocxFast();
      } else {
        await renderWordOfficePdf();
      }
    } else if (state.category === "excel") {
      await renderExcelFlow(null, 0);
    } else {
      hideLoading();
      clearMount();
      const wrap = document.createElement("div");
      wrap.className = "rp-source-wrap";
      const ta = document.createElement("textarea");
      ta.className = "rp-source-editor";
      ta.readOnly = true;
      ta.value = decodeUtf8(state.rawBytes);
      wrap.appendChild(ta);
      els.mount.appendChild(wrap);
    }
  } catch (err) {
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
  const file = result?.structuredContent?.file;
  if (file?.resourceUri) {
    loadFile(file);
  }
};

app.onhostcontextchanged = (ctx) => {
  applyTheme(ctx);
};

async function boot() {
  try {
    await app.connect();
    applyTheme(app.getHostContext());
  } catch (err) {
    showError(`MCP App 初始化连接失败：${err?.message || err}`);
  }
}

boot();

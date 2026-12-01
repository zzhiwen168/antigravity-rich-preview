const BOOT = window.__RICH_PREVIEW_BOOT__ || { viewMode: "aux", isSidecarEnv: false, version: "1.0.0" };

const els = {
  btnToggleDrawer: document.getElementById("btnToggleDrawer"),
  pathForm: document.getElementById("pathForm"),
  pathInput: document.getElementById("pathInput"),
  fileBadge: document.getElementById("fileBadge"),
  filePicker: document.getElementById("filePicker"),
  btnAutoReload: document.getElementById("btnAutoReload"),
  btnRefresh: document.getElementById("btnRefresh"),
  btnOpenExternal: document.getElementById("btnOpenExternal"),
  subToolbar: document.getElementById("subToolbar"),
  noticeBanner: document.getElementById("noticeBanner"),
  fileDrawer: document.getElementById("fileDrawer"),
  drawerSearch: document.getElementById("drawerSearch"),
  filterPills: document.getElementById("filterPills"),
  recentSection: document.getElementById("recentSection"),
  recentList: document.getElementById("recentList"),
  workspaceList: document.getElementById("workspaceList"),
  btnRescan: document.getElementById("btnRescan"),
  addRootForm: document.getElementById("addRootForm"),
  addRootInput: document.getElementById("addRootInput"),
  engineFooter: document.getElementById("engineFooter"),
  stage: document.getElementById("stage"),
  emptyState: document.getElementById("emptyState"),
  emptyRecentWrap: document.getElementById("emptyRecentWrap"),
  emptyRecentList: document.getElementById("emptyRecentList"),
  btnEmptyPick: document.getElementById("btnEmptyPick"),
  btnEmptyDrawer: document.getElementById("btnEmptyDrawer"),
  loadingOverlay: document.getElementById("loadingOverlay"),
  loadingText: document.getElementById("loadingText"),
  errorView: document.getElementById("errorView"),
  errorMessage: document.getElementById("errorMessage"),
  btnErrorRetry: document.getElementById("btnErrorRetry"),
  btnErrorExternal: document.getElementById("btnErrorExternal"),
  viewerMount: document.getElementById("viewerMount"),
  dropOverlay: document.getElementById("dropOverlay"),
};

const appState = {
  currentPath: null,
  currentMode: "auto",
  currentMtimeMs: 0,
  currentMeta: null,
  currentData: null,
  lastSeenSeq: -1,
  autoReload: true,
  drawerOpen: BOOT.viewMode === "sidebar",
  filterCat: "all",
  filterQuery: "",
  workspaceRoots: [],
  workspaceFiles: [],
  recentFiles: [],
  capabilities: null,
  // Format-specific state
  loadGen: 0,
  htmlViewMode: "fill", // fill | deck | desktop | mobile | source
  htmlAllowScripts: true,
  pptSlideIdx: 0,
  pptZoom: "fit", // fit | number
  pptShowThumbs: BOOT.viewMode === "sidebar",
  pptShowNotes: false,
  pptImageCache: new Map(),
  docxZoom: "fit", // fit | number
  pdfZoom: "fit", // fit | number
  mdShowSource: false,
  svgShowSource: false,
  imgZoom: "fit",
  imgChecker: true,
  excelSheet: null,
  excelPage: 0,
  excelPageSize: 50,
  excelWrapCells: false,
  excelHasHeader: true,
  excelSortCol: -1,
  excelSortDir: "none",
  excelDelimiter: "auto",
  excelSearch: "",
  excelCustomWidths: new Map(),
  activeCleanup: null,
};

let pdfjsLibPromise = null;

async function rawFetch(url, options = {}) {
  const fn = window.sidecar && typeof window.sidecar.fetch === "function"
    ? window.sidecar.fetch.bind(window.sidecar)
    : window.fetch.bind(window);
  return fn(url, options);
}

function authHeaders(extra = {}) {
  const h = { ...extra };
  if (BOOT.authToken) h["X-Rich-Preview-Token"] = BOOT.authToken;
  return h;
}

async function apiGet(url) {
  const res = await rawFetch(url, { method: "GET", headers: authHeaders() });
  const text = await res.text();
  try {
    return JSON.parse(text);
  } catch {
    throw new Error(`HTTP ${res.status}: ${text.slice(0, 200)}`);
  }
}

async function apiPost(url, payload = {}) {
  const res = await rawFetch(url, {
    method: "POST",
    headers: authHeaders({ "Content-Type": "application/json" }),
    body: JSON.stringify(payload),
  });
  const text = await res.text();
  try {
    return JSON.parse(text);
  } catch {
    throw new Error(`HTTP ${res.status}: ${text.slice(0, 200)}`);
  }
}

function base64ToUint8Array(base64) {
  const bin = atob(base64);
  const len = bin.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes)) return "";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function categoryFromExt(ext) {
  const e = (ext || "").toLowerCase();
  if ([".html", ".htm", ".xhtml"].includes(e)) return "html";
  if ([".pptx", ".ppt"].includes(e)) return "ppt";
  if ([".docx", ".doc", ".rtf"].includes(e)) return "word";
  if ([".xlsx", ".xls", ".xlsm", ".ods", ".csv", ".tsv"].includes(e)) return "excel";
  if (e === ".pdf") return "pdf";
  if ([".md", ".markdown"].includes(e)) return "markdown";
  if ([".svg", ".png", ".jpg", ".jpeg", ".webp", ".gif", ".bmp", ".ico"].includes(e)) return "image";
  return "code";
}

function labelForCategory(cat) {
  const map = {
    html: "HTML",
    ppt: "PPT",
    word: "WORD",
    excel: "XLSX",
    pdf: "PDF",
    markdown: "MD",
    image: "IMG",
    code: "TEXT",
  };
  return map[cat] || "FILE";
}

function setDrawerOpen(open) {
  appState.drawerOpen = Boolean(open);
  els.fileDrawer.classList.toggle("collapsed", !appState.drawerOpen);
  els.btnToggleDrawer.classList.toggle("active", appState.drawerOpen);
}

function showLoading(msg = "正在渲染文件...") {
  els.loadingText.textContent = msg;
  els.loadingOverlay.classList.remove("hidden");
}

function hideLoading() {
  els.loadingOverlay.classList.add("hidden");
}

function showNotice(text) {
  if (!text) {
    els.noticeBanner.classList.add("hidden");
    els.noticeBanner.innerHTML = "";
    return;
  }
  els.noticeBanner.classList.remove("hidden");
  els.noticeBanner.innerHTML = `<span>${escapeHtml(text)}</span><button class="mini-link" id="btnDismissNotice">关闭</button>`;
  document.getElementById("btnDismissNotice")?.addEventListener("click", () => showNotice(""));
}

function showError(msg) {
  clearActiveViewer();
  els.emptyState.classList.add("hidden");
  els.viewerMount.classList.add("hidden");
  els.subToolbar.classList.add("hidden");
  els.errorMessage.textContent = msg || "未知错误";
  els.errorView.classList.remove("hidden");
}

function clearActiveViewer() {
  if (typeof appState.activeCleanup === "function") {
    try {
      appState.activeCleanup();
    } catch {
      // ignore
    }
    appState.activeCleanup = null;
  }
  els.viewerMount.innerHTML = "";
}

function updateHeaderForFile(meta) {
  if (!meta) {
    els.fileBadge.classList.add("hidden");
    els.btnOpenExternal.disabled = true;
    return;
  }
  els.pathInput.value = meta.path;
  els.fileBadge.textContent = labelForCategory(meta.category);
  els.fileBadge.dataset.cat = meta.category;
  els.fileBadge.classList.remove("hidden");
  els.btnOpenExternal.disabled = false;
}

function renderEngineFooter(caps) {
  if (!caps) return;
  const parts = ["HTML", "docx-preview", "ExcelJS", "PDF.js"];
  if (caps.powerpointCom) parts.push("PowerPoint COM");
  if (caps.wordCom) parts.push("Word COM");
  if (caps.libreOfficePath) parts.push("LibreOffice");
  els.engineFooter.textContent = `引擎就绪：${parts.join(" · ")}`;
}

function buildFileItemButton(item, subtitle) {
  const cat = item.category || categoryFromExt(item.ext);
  const btn = document.createElement("button");
  btn.className = "file-item";
  if (appState.currentPath && item.path.toLowerCase() === appState.currentPath.toLowerCase()) {
    btn.classList.add("active");
  }
  btn.title = item.path;
  btn.innerHTML = `
    <span class="file-badge" data-cat="${escapeHtml(cat)}">${escapeHtml(labelForCategory(cat))}</span>
    <span class="file-item-meta">
      <span class="file-item-name">${escapeHtml(item.name)}</span>
      <span class="file-item-sub">${escapeHtml(subtitle || item.path)}</span>
    </span>
  `;
  btn.addEventListener("click", () => {
    openFile(item.path, { mode: "auto" });
    if (window.innerWidth <= 760) setDrawerOpen(false);
  });
  return btn;
}

function renderFileLists() {
  const q = appState.filterQuery.trim().toLowerCase();
  const cat = appState.filterCat;

  // Recent list
  const recent = appState.recentFiles.filter((f) => {
    const c = categoryFromExt(f.ext);
    if (cat !== "all" && c !== cat) return false;
    if (q && !f.name.toLowerCase().includes(q) && !f.path.toLowerCase().includes(q)) return false;
    return true;
  });

  els.recentList.innerHTML = "";
  if (recent.length > 0) {
    els.recentSection.classList.remove("hidden");
    for (const r of recent.slice(0, 12)) {
      els.recentList.appendChild(buildFileItemButton(r, r.path));
    }
  } else {
    els.recentSection.classList.add("hidden");
  }

  // Empty state recent shortcuts
  els.emptyRecentList.innerHTML = "";
  if (appState.recentFiles.length > 0) {
    els.emptyRecentWrap.classList.remove("hidden");
    for (const r of appState.recentFiles.slice(0, 5)) {
      els.emptyRecentList.appendChild(buildFileItemButton(r, r.path));
    }
  } else {
    els.emptyRecentWrap.classList.add("hidden");
  }

  // Workspace list
  const filtered = appState.workspaceFiles.filter((f) => {
    if (cat !== "all" && f.category !== cat) return false;
    if (q && !f.name.toLowerCase().includes(q) && !(f.relPath || "").toLowerCase().includes(q)) {
      return false;
    }
    return true;
  });

  els.workspaceList.innerHTML = "";
  if (filtered.length === 0) {
    const note = document.createElement("div");
    note.className = "drawer-empty-note";
    note.textContent =
      appState.workspaceRoots.length === 0
        ? "当前未检测到打开的工作区。可在下方输入本地文件夹路径扫描，或直接拖拽/选择文件预览。"
        : "该筛选条件下暂无可预览文件。";
    els.workspaceList.appendChild(note);
  } else {
    for (const f of filtered.slice(0, 150)) {
      const sub = `${f.relPath || f.path} · ${formatBytes(f.size)}`;
      els.workspaceList.appendChild(buildFileItemButton(f, sub));
    }
  }
}

async function discoverWorkspaces() {
  const roots = [];
  try {
    if (window.sidecar && typeof window.sidecar.getWorkspaceUris === "function") {
      const uris = await window.sidecar.getWorkspaceUris();
      if (Array.isArray(uris)) {
        for (const u of uris) {
          if (typeof u === "string") roots.push(u);
          else if (u && typeof u.uri === "string") roots.push(u.uri);
          else if (u && typeof u.path === "string") roots.push(u.path);
        }
      }
    }
  } catch {
    // ignore if unavailable
  }
  return roots;
}

async function refreshFileLists(extraRoots = []) {
  try {
    const discovered = await discoverWorkspaces();
    const combinedRoots = [...extraRoots, ...discovered, ...appState.workspaceRoots].filter(Boolean);
    const res = await apiPost("/api/files", {
      roots: combinedRoots.length > 0 ? combinedRoots : undefined,
      includeCode: false,
    });
    if (res.ok) {
      appState.workspaceRoots = res.workspaceRoots || [];
      appState.workspaceFiles = res.files || [];
      appState.recentFiles = res.recentFiles || [];
      renderFileLists();
    }
  } catch {
    // ignore background scan errors
  }
}

async function ensurePdfJs() {
  if (pdfjsLibPromise) return pdfjsLibPromise;
  pdfjsLibPromise = (async () => {
    const pdfjs = await import("/vendor/pdf.min.mjs");
    try {
      const workerRes = await rawFetch("/vendor/pdf.worker.min.mjs");
      const workerCode = await workerRes.text();
      const blobUrl = URL.createObjectURL(
        new Blob([workerCode], { type: "application/javascript" })
      );
      pdfjs.GlobalWorkerOptions.workerSrc = blobUrl;
    } catch {
      pdfjs.GlobalWorkerOptions.workerSrc = "/vendor/pdf.worker.min.mjs";
    }
    return pdfjs;
  })();
  return pdfjsLibPromise;
}

// =========================================================================
// Main File Opener & Dispatcher
// =========================================================================

async function openFile(filePath, opts = {}) {
  const target = (filePath || "").trim();
  if (!target) return;

  const myGen = ++appState.loadGen;
  const isSameFile =
    appState.currentPath && appState.currentPath.toLowerCase() === target.toLowerCase();
  const mode = opts.mode || (isSameFile ? appState.currentMode : "auto");

  if (!isSameFile) {
    const lowerExt = target.slice(target.lastIndexOf(".")).toLowerCase();
    appState.pptSlideIdx = 0;
    appState.pptImageCache.clear();
    appState.excelSheet = null;
    appState.excelPage = 0;
    appState.excelSearch = "";
    appState.excelHasHeader = lowerExt === ".csv" || lowerExt === ".tsv";
    appState.excelSortCol = -1;
    appState.excelSortDir = "none";
    appState.excelDelimiter = "auto";
    appState.excelCustomWidths.clear();
    appState.mdShowSource = false;
    appState.svgShowSource = false;
  }

  const ext = target.slice(target.lastIndexOf(".")).toLowerCase();
  const isHeavyOffice = [".pptx", ".ppt", ".doc", ".rtf"].includes(ext) || (ext === ".docx" && mode === "office");
  if (!opts.silent) {
    showLoading(isHeavyOffice ? "正在渲染 Office 文档（首次转换会自动缓存）..." : "正在加载预览...");
  }

  try {
    const res = await apiPost("/api/preview", {
      path: target,
      mode,
      sheet: opts.sheet ?? appState.excelSheet ?? undefined,
      page: opts.page ?? appState.excelPage ?? 0,
      pageSize: opts.pageSize ?? appState.excelPageSize ?? 50,
      hasHeader: opts.hasHeader ?? appState.excelHasHeader,
      search: opts.search ?? (appState.excelSearch || undefined),
      sortCol: opts.sortCol ?? appState.excelSortCol,
      sortDir: opts.sortDir ?? appState.excelSortDir,
      delimiter: opts.delimiter ?? appState.excelDelimiter,
      inlineScripts: appState.htmlAllowScripts,
      explicitUserPath: Boolean(opts.explicitUserPath),
      recordRecent: true,
    });

    if (myGen !== appState.loadGen) return;

    if (!res.ok) {
      hideLoading();
      if (res.meta) updateHeaderForFile(res.meta);
      showError(res.error || "预览失败");
      return;
    }

    appState.currentPath = res.meta.path;
    appState.currentMode = mode;
    appState.currentMtimeMs = res.meta.mtimeMs;
    appState.currentMeta = res.meta;
    appState.currentData = res.data;
    if (res.meta.capabilities) {
      appState.capabilities = res.meta.capabilities;
      renderEngineFooter(res.meta.capabilities);
    }

    updateHeaderForFile(res.meta);
    showNotice(res.data.fallbackNotice || "");
    els.emptyState.classList.add("hidden");
    els.errorView.classList.add("hidden");
    els.viewerMount.classList.remove("hidden");

    await renderCurrentContent(isSameFile, myGen);
    if (myGen !== appState.loadGen) return;
    hideLoading();
    refreshFileLists();
  } catch (err) {
    if (myGen !== appState.loadGen) return;
    hideLoading();
    showError(err instanceof Error ? err.message : String(err));
  }
}

async function renderCurrentContent(isRefresh = false, myGen = appState.loadGen) {
  clearActiveViewer();
  if (myGen !== appState.loadGen) return;
  const data = appState.currentData;
  const meta = appState.currentMeta;
  if (!data || !meta) return;

  switch (data.kind) {
    case "html":
      renderHtmlViewer(data, meta, isRefresh);
      break;
    case "ppt-images":
    case "ppt-ooxml":
      renderPptViewer(data, meta, myGen);
      break;
    case "docx":
      await renderDocxViewer(data, meta, myGen);
      break;
    case "pdf":
      await renderPdfViewer(data, meta, myGen);
      break;
    case "excel":
      renderExcelViewer(data, meta, myGen);
      break;
    case "markdown":
      renderMarkdownViewer(data, meta);
      break;
    case "svg":
    case "image":
      renderImageViewer(data, meta);
      break;
    default:
      renderTextViewer(data, meta);
      break;
  }
}

// =========================================================================
// 1. HTML Viewer (with 16:9 Scaled Deck Mode for Narrow Side Panes!)
// =========================================================================

function renderHtmlViewer(data, meta, isRefresh) {
  // Always clean up previous iframe and ResizeObserver before re-rendering
  clearActiveViewer();

  if (!isRefresh) {
    const stageW = els.stage.clientWidth || 500;
    appState.htmlViewMode = data.isPresentation && stageW < 920 ? "deck" : "fill";
  }

  const updateToolbar = () => {
    const m = appState.htmlViewMode;
    els.subToolbar.classList.remove("hidden");
    els.subToolbar.innerHTML = `
      <div class="subtoolbar-group">
        <button class="tb-btn ${m === "fill" ? "active" : ""}" data-hm="fill">自适应</button>
        <button class="tb-btn ${m === "deck" ? "active" : ""}" data-hm="deck" title="将 1280×720 演示页等比缩放至侧边栏宽度">16:9 演示</button>
        <button class="tb-btn ${m === "desktop" ? "active" : ""}" data-hm="desktop" title="以 1440px 桌面宽度缩放预览">桌面 1440</button>
        <button class="tb-btn ${m === "mobile" ? "active" : ""}" data-hm="mobile" title="390×844 移动端视口">移动 390</button>
        <button class="tb-btn ${m === "source" ? "active" : ""}" data-hm="source">源码</button>
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        <button class="tb-btn ${appState.htmlAllowScripts ? "active" : ""}" id="btnHtmlJsToggle" title="切换隔离沙箱内是否允许执行页面脚本（始终与宿主不同源隔离）">JS: ${appState.htmlAllowScripts ? "开" : "关"}</button>
        <span class="tb-label">${data.isPresentation ? "检测到网页演示文稿 · " : ""}${
          data.inlinedAssets > 0 ? `已内联 ${data.inlinedAssets} 个本地资源` : formatBytes(meta.size)
        }</span>
      </div>
    `;
    els.subToolbar.querySelectorAll("[data-hm]").forEach((btn) => {
      btn.addEventListener("click", () => {
        appState.htmlViewMode = btn.dataset.hm;
        renderHtmlViewer(data, meta, true);
      });
    });
    document.getElementById("btnHtmlJsToggle")?.addEventListener("click", () => {
      appState.htmlAllowScripts = !appState.htmlAllowScripts;
      renderHtmlViewer(data, meta, true);
    });
  };

  updateToolbar();

  if (appState.htmlViewMode === "source") {
    const scroll = document.createElement("div");
    scroll.className = "source-scroll";
    const pre = document.createElement("pre");
    pre.className = "source-pre";
    pre.textContent = data.source || "";
    scroll.appendChild(pre);
    els.viewerMount.appendChild(scroll);
    return;
  }

  const wrap = document.createElement("div");
  wrap.className = "html-viewport-wrap" + (appState.htmlViewMode === "fill" ? " fill-mode" : "");

  const host = document.createElement("div");
  host.className = "html-iframe-host";

  const iframe = document.createElement("iframe");
  iframe.className = "html-iframe";
  // Security hardening: NEVER combine allow-scripts with allow-same-origin!
  // Opaque null origin prevents untrusted HTML from accessing window.parent or Sidecar /api/*.
  iframe.setAttribute(
    "sandbox",
    appState.htmlAllowScripts ? "allow-scripts allow-forms allow-downloads" : ""
  );
  iframe.setAttribute("allowfullscreen", "true");
  iframe.srcdoc = data.html;

  host.appendChild(iframe);
  wrap.appendChild(host);
  els.viewerMount.appendChild(wrap);

  const applyScale = () => {
    const mode = appState.htmlViewMode;
    if (mode === "fill") {
      host.style.width = "100%";
      host.style.height = "100%";
      host.style.transform = "none";
      host.style.margin = "0";
      return;
    }

    const availW = Math.max(240, wrap.clientWidth - 16);
    const availH = Math.max(200, wrap.clientHeight - 16);

    let virtualW = 1280;
    let virtualH = 720;
    if (mode === "desktop") {
      virtualW = 1440;
      virtualH = Math.max(900, Math.round((availH / Math.min(1, availW / 1440))));
    } else if (mode === "mobile") {
      virtualW = 390;
      virtualH = 844;
    }

    const scale =
      mode === "deck"
        ? Math.min(1, availW / virtualW, availH / virtualH)
        : Math.min(1, availW / virtualW);

    host.style.width = `${virtualW}px`;
    host.style.height = `${virtualH}px`;
    host.style.transform = `scale(${scale})`;
    const scaledW = Math.round(virtualW * scale);
    const scaledH = Math.round(virtualH * scale);
    host.style.marginRight = `${-(virtualW - scaledW)}px`;
    host.style.marginBottom = `${-(virtualH - scaledH)}px`;
    host.style.marginTop = mode === "deck" ? `${Math.max(8, Math.floor((wrap.clientHeight - scaledH) / 2))}px` : "8px";
  };

  applyScale();
  const ro = new ResizeObserver(applyScale);
  ro.observe(wrap);
  appState.activeCleanup = () => ro.disconnect();
}

// =========================================================================
// 2. PowerPoint Viewer (Office COM PNGs + Pure-JS OOXML Unified Player)
// =========================================================================

function renderPptViewer(data, meta, myGen = appState.loadGen) {
  const slides = data.slides || [];
  const total = slides.length;
  if (total === 0) {
    showError("未在演示文稿中找到任何幻灯片。");
    return;
  }
  if (appState.pptSlideIdx >= total) appState.pptSlideIdx = total - 1;
  if (appState.pptSlideIdx < 0) appState.pptSlideIdx = 0;

  const slideCacheKey = (index) => `${meta.path.toLowerCase()}|${meta.mtimeMs}|${index}`;
  const putSlideCache = (index, uri) => {
    const k = slideCacheKey(index);
    if (appState.pptImageCache.has(k)) appState.pptImageCache.delete(k);
    appState.pptImageCache.set(k, uri);
    while (appState.pptImageCache.size > 30) {
      const oldest = appState.pptImageCache.keys().next().value;
      appState.pptImageCache.delete(oldest);
    }
  };

  if (data.kind === "ppt-images" && data.firstSlideDataUri) {
    putSlideCache(1, data.firstSlideDataUri);
  }

  const isOffice = data.kind === "ppt-images";
  const baseW = data.width || 1280;
  const baseH = data.height || 720;

  const layout = document.createElement("div");
  layout.className = "ppt-layout";

  const mainRow = document.createElement("div");
  mainRow.className = "ppt-main-row";

  const thumbsEl = document.createElement("div");
  thumbsEl.className = "ppt-thumbs" + (appState.pptShowThumbs ? "" : " hidden");

  const stageEl = document.createElement("div");
  stageEl.className = "ppt-stage";

  const frameEl = document.createElement("div");
  frameEl.className = "ppt-slide-frame";
  stageEl.appendChild(frameEl);

  const notesEl = document.createElement("div");
  notesEl.className = "ppt-notes" + (appState.pptShowNotes ? "" : " hidden");

  mainRow.appendChild(thumbsEl);
  mainRow.appendChild(stageEl);
  layout.appendChild(mainRow);
  layout.appendChild(notesEl);
  els.viewerMount.appendChild(layout);

  async function fetchSlideImg(index) {
    const k = slideCacheKey(index);
    if (appState.pptImageCache.has(k)) return appState.pptImageCache.get(k);
    const res = await apiPost("/api/ppt-slide", { path: meta.path, index });
    if (!res.ok) throw new Error(res.error || `加载第 ${index} 页失败`);
    putSlideCache(index, res.dataUri);
    return res.dataUri;
  }

  const updateToolbar = () => {
    const cur = appState.pptSlideIdx + 1;
    els.subToolbar.classList.remove("hidden");
    els.subToolbar.innerHTML = `
      <div class="subtoolbar-group">
        <button class="tb-btn" id="pptPrev" ${cur <= 1 ? "disabled" : ""}>◀</button>
        <input class="tb-input tb-num" id="pptJump" type="number" min="1" max="${total}" value="${cur}" />
        <span class="tb-label">/ ${total}</span>
        <button class="tb-btn" id="pptNext" ${cur >= total ? "disabled" : ""}>▶</button>
      </div>
      <div class="subtoolbar-group">
        <button class="tb-btn ${appState.pptZoom === "fit" ? "active" : ""}" id="pptFit">适应</button>
        <button class="tb-btn" id="pptZoomOut">-</button>
        <button class="tb-btn" id="pptZoomIn">+</button>
      </div>
      <div class="subtoolbar-group">
        <button class="tb-btn ${appState.pptShowThumbs ? "active" : ""}" id="pptThumbsBtn">缩略图</button>
        <button class="tb-btn ${appState.pptShowNotes ? "active" : ""}" id="pptNotesBtn">备注</button>
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        <span class="tb-label">${isOffice ? "Office 高保真" : "极速 OOXML"}${data.fromCache ? " (缓存)" : ""}</span>
        ${
          isOffice && data.canUseFast
            ? `<button class="tb-btn" id="pptSwitchMode">切极速</button>`
            : !isOffice && data.canUseOffice
            ? `<button class="tb-btn" id="pptSwitchMode">切高保真</button>`
            : ""
        }
      </div>
    `;

    document.getElementById("pptPrev")?.addEventListener("click", () => goTo(appState.pptSlideIdx - 1));
    document.getElementById("pptNext")?.addEventListener("click", () => goTo(appState.pptSlideIdx + 1));
    document.getElementById("pptJump")?.addEventListener("change", (e) => {
      const n = Number(e.target.value);
      if (Number.isFinite(n)) goTo(n - 1);
    });
    document.getElementById("pptFit")?.addEventListener("click", () => {
      appState.pptZoom = "fit";
      updateSlideLayout();
      updateToolbar();
    });
    document.getElementById("pptZoomOut")?.addEventListener("click", () => {
      const curScale = typeof appState.pptZoom === "number" ? appState.pptZoom : computeFitScale();
      appState.pptZoom = Math.max(0.25, +(curScale - 0.15).toFixed(2));
      updateSlideLayout();
      updateToolbar();
    });
    document.getElementById("pptZoomIn")?.addEventListener("click", () => {
      const curScale = typeof appState.pptZoom === "number" ? appState.pptZoom : computeFitScale();
      appState.pptZoom = Math.min(2.5, +(curScale + 0.15).toFixed(2));
      updateSlideLayout();
      updateToolbar();
    });
    document.getElementById("pptThumbsBtn")?.addEventListener("click", () => {
      appState.pptShowThumbs = !appState.pptShowThumbs;
      thumbsEl.classList.toggle("hidden", !appState.pptShowThumbs);
      if (appState.pptShowThumbs) loadVisibleThumbnails();
      updateSlideLayout();
      updateToolbar();
    });
    document.getElementById("pptNotesBtn")?.addEventListener("click", () => {
      appState.pptShowNotes = !appState.pptShowNotes;
      notesEl.classList.toggle("hidden", !appState.pptShowNotes);
      updateSlideLayout();
      updateToolbar();
    });
    document.getElementById("pptSwitchMode")?.addEventListener("click", () => {
      openFile(meta.path, { mode: isOffice ? "fast" : "office" });
    });
  };

  function computeFitScale() {
    const pad = 28;
    const availW = Math.max(200, stageEl.clientWidth - pad);
    const availH = Math.max(150, stageEl.clientHeight - pad);
    return Math.min(availW / baseW, availH / baseH);
  }

  function updateSlideLayout() {
    const scale = appState.pptZoom === "fit" ? computeFitScale() : appState.pptZoom;
    const w = Math.max(160, Math.round(baseW * scale));
    const h = Math.max(90, Math.round(baseH * scale));
    frameEl.style.width = `${w}px`;
    frameEl.style.height = `${h}px`;
    const scaler = frameEl.querySelector(".ppt-ooxml-scaler");
    if (scaler) {
      scaler.style.transform = `scale(${scale})`;
    }
  }

  function buildThumbs() {
    thumbsEl.innerHTML = "";
    slides.forEach((s, i) => {
      const item = document.createElement("button");
      item.className = "ppt-thumb-item" + (i === appState.pptSlideIdx ? " active" : "");
      item.dataset.idx = String(i);
      const preview = document.createElement("div");
      preview.className = "ppt-thumb-preview";
      preview.textContent = `#${i + 1}`;
      const label = document.createElement("div");
      label.className = "ppt-thumb-label";
      label.textContent = `${i + 1}. ${s.title || `第 ${i + 1} 页`}`;
      item.appendChild(preview);
      item.appendChild(label);
      item.addEventListener("click", () => goTo(i));
      thumbsEl.appendChild(item);
    });
  }

  async function loadVisibleThumbnails() {
    if (!isOffice) {
      thumbsEl.querySelectorAll(".ppt-thumb-item").forEach((el, i) => {
        const prev = el.querySelector(".ppt-thumb-preview");
        if (!prev || prev.dataset.loaded) return;
        prev.dataset.loaded = "1";
        const thumbScale = (prev.clientWidth || 128) / baseW;
        prev.innerHTML = `<div style="position:absolute;top:0;left:0;transform-origin:top left;transform:scale(${thumbScale});pointer-events:none;">${slides[i].html}</div>`;
      });
      return;
    }
    for (let i = 0; i < Math.min(slides.length, 30); i++) {
      if (myGen !== appState.loadGen) return;
      const el = thumbsEl.children[i];
      if (!el) continue;
      const prev = el.querySelector(".ppt-thumb-preview");
      if (!prev || prev.dataset.loaded) continue;
      try {
        const uri = await fetchSlideImg(slides[i].index);
        if (myGen !== appState.loadGen) return;
        prev.dataset.loaded = "1";
        prev.innerHTML = `<img src="${uri}" alt="Slide ${slides[i].index}" />`;
      } catch {
        // ignore thumbnail error
      }
    }
  }

  async function goTo(idx) {
    if (myGen !== appState.loadGen) return;
    const clamped = Math.max(0, Math.min(total - 1, idx));
    appState.pptSlideIdx = clamped;
    const slide = slides[clamped];

    thumbsEl.querySelectorAll(".ppt-thumb-item").forEach((el, i) => {
      el.classList.toggle("active", i === clamped);
      if (i === clamped && appState.pptShowThumbs) {
        el.scrollIntoView({ block: "nearest" });
      }
    });

    notesEl.innerHTML = `
      <div class="ppt-notes-title">第 ${clamped + 1} 页 演讲者备注</div>
      <div class="ppt-notes-body">${escapeHtml(slide.notes || "（本页无演讲备注）")}</div>
    `;

    updateToolbar();

    if (isOffice) {
      try {
        const uri = await fetchSlideImg(slide.index);
        if (myGen !== appState.loadGen || appState.pptSlideIdx !== clamped) return;
        frameEl.innerHTML = `<img src="${uri}" alt="Slide ${slide.index}" />`;
        updateSlideLayout();
        // Prefetch adjacent slides
        if (clamped + 1 < total) fetchSlideImg(slides[clamped + 1].index).catch(() => {});
        if (clamped - 1 >= 0) fetchSlideImg(slides[clamped - 1].index).catch(() => {});
      } catch (err) {
        if (myGen !== appState.loadGen) return;
        frameEl.innerHTML = `<div style="padding:24px;color:#ef4444;">${escapeHtml(err.message)}</div>`;
      }
    } else {
      frameEl.innerHTML = `<div class="ppt-ooxml-scaler" style="width:${baseW}px;height:${baseH}px;">${slide.html}</div>`;
      updateSlideLayout();
    }
  }

  const onKeyDown = (e) => {
    if (e.target && ["INPUT", "TEXTAREA", "SELECT"].includes(e.target.tagName)) return;
    if (e.key === "ArrowRight" || e.key === "PageDown" || e.key === " ") {
      e.preventDefault();
      goTo(appState.pptSlideIdx + 1);
    } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
      e.preventDefault();
      goTo(appState.pptSlideIdx - 1);
    } else if (e.key === "Home") {
      e.preventDefault();
      goTo(0);
    } else if (e.key === "End") {
      e.preventDefault();
      goTo(total - 1);
    }
  };

  window.addEventListener("keydown", onKeyDown);
  const ro = new ResizeObserver(updateSlideLayout);
  ro.observe(stageEl);

  appState.activeCleanup = () => {
    window.removeEventListener("keydown", onKeyDown);
    ro.disconnect();
  };

  buildThumbs();
  if (appState.pptShowThumbs) loadVisibleThumbnails();
  goTo(appState.pptSlideIdx);
}

// =========================================================================
// 3. Word DOCX Viewer (docx-preview with Auto-Fit Scaling for Narrow Side Panes)
// =========================================================================

async function renderDocxViewer(data, meta, myGen = appState.loadGen) {
  const scroll = document.createElement("div");
  scroll.className = "docx-scroll";
  const outer = document.createElement("div");
  outer.className = "docx-scale-outer";
  const inner = document.createElement("div");
  inner.className = "docx-scale-inner";
  outer.appendChild(inner);
  scroll.appendChild(outer);
  els.viewerMount.appendChild(scroll);

  const bytes = base64ToUint8Array(data.base64);
  if (!window.docx || typeof window.docx.renderAsync !== "function") {
    throw new Error("docx-preview 渲染库未能加载。");
  }

  await window.docx.renderAsync(bytes, inner, null, {
    className: "docx",
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
    ignoreFonts: false,
    breakPages: true,
    useBase64URL: true,
  });
  if (myGen !== appState.loadGen) return;

  const applyScale = () => {
    const pageEl = inner.querySelector("section.docx") || inner.firstElementChild;
    const naturalW = pageEl ? pageEl.offsetWidth || 794 : 794;
    const naturalH = inner.scrollHeight || 1000;
    const availW = Math.max(220, scroll.clientWidth - 24);
    const scale =
      appState.docxZoom === "fit"
        ? Math.min(1.15, availW / naturalW)
        : appState.docxZoom;

    inner.style.width = `${naturalW}px`;
    inner.style.transform = `scale(${scale})`;
    outer.style.width = `${Math.round(naturalW * scale)}px`;
    outer.style.height = `${Math.round(naturalH * scale)}px`;
  };

  const updateToolbar = () => {
    els.subToolbar.classList.remove("hidden");
    els.subToolbar.innerHTML = `
      <div class="subtoolbar-group">
        <button class="tb-btn ${appState.docxZoom === "fit" ? "active" : ""}" id="docxFit">适应宽度</button>
        <button class="tb-btn" id="docxZoomOut">-</button>
        <button class="tb-btn ${appState.docxZoom === 1 ? "active" : ""}" id="docx100">100%</button>
        <button class="tb-btn" id="docxZoomIn">+</button>
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        <span class="tb-label">docx-preview 极速排版</span>
        ${
          data.canUseOfficePdf
            ? `<button class="tb-btn" id="docxToOffice" title="调用本机 Word / LibreOffice 转为高保真 PDF 视图">切 Office 高保真</button>`
            : ""
        }
      </div>
    `;

    document.getElementById("docxFit")?.addEventListener("click", () => {
      appState.docxZoom = "fit";
      applyScale();
      updateToolbar();
    });
    document.getElementById("docx100")?.addEventListener("click", () => {
      appState.docxZoom = 1;
      applyScale();
      updateToolbar();
    });
    document.getElementById("docxZoomOut")?.addEventListener("click", () => {
      const base = typeof appState.docxZoom === "number" ? appState.docxZoom : 0.8;
      appState.docxZoom = Math.max(0.35, +(base - 0.15).toFixed(2));
      applyScale();
      updateToolbar();
    });
    document.getElementById("docxZoomIn")?.addEventListener("click", () => {
      const base = typeof appState.docxZoom === "number" ? appState.docxZoom : 0.8;
      appState.docxZoom = Math.min(2.2, +(base + 0.15).toFixed(2));
      applyScale();
      updateToolbar();
    });
    document.getElementById("docxToOffice")?.addEventListener("click", () => {
      openFile(meta.path, { mode: "office" });
    });
  };

  updateToolbar();
  requestAnimationFrame(applyScale);
  const ro = new ResizeObserver(applyScale);
  ro.observe(scroll);
  appState.activeCleanup = () => ro.disconnect();
}

// =========================================================================
// 4. PDF Viewer (Bundled PDF.js — also renders Word/PPT Office->PDF views)
// =========================================================================

async function renderPdfViewer(data, meta, myGen = appState.loadGen) {
  const pdfjs = await ensurePdfJs();
  if (myGen !== appState.loadGen) return;
  const bytes = base64ToUint8Array(data.base64);

  let pdfDoc;
  try {
    pdfDoc = await pdfjs.getDocument({ data: bytes }).promise;
  } catch {
    pdfDoc = await pdfjs.getDocument({ data: bytes, disableWorker: true }).promise;
  }
  if (myGen !== appState.loadGen) {
    pdfDoc.destroy?.();
    return;
  }

  const numPages = pdfDoc.numPages;
  const scroll = document.createElement("div");
  scroll.className = "pdf-scroll";
  els.viewerMount.appendChild(scroll);

  let cancelled = false;
  let renderGen = 0;
  let io = null;
  let resizeTimer = null;
  const activeTasks = new Set();
  const pageWraps = [];
  const MAX_RENDERED_CANVASES = 24;

  function cancelPendingRenders() {
    if (io) {
      io.disconnect();
      io = null;
    }
    for (const task of activeTasks) {
      try {
        task.cancel();
      } catch {
        // ignore
      }
    }
    activeTasks.clear();
  }

  // Register cleanup BEFORE starting any page render so switching files mid-render never leaks pdfDoc/tasks!
  const ro = new ResizeObserver(() => {
    if (appState.pdfZoom !== "fit") return;
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (!cancelled) renderAllPages();
    }, 180);
  });

  appState.activeCleanup = () => {
    cancelled = true;
    renderGen++;
    clearTimeout(resizeTimer);
    cancelPendingRenders();
    ro.disconnect();
    pdfDoc.destroy?.();
  };

  async function renderAllPages() {
    const curGen = ++renderGen;
    cancelPendingRenders();
    scroll.innerHTML = "";
    pageWraps.length = 0;

    const firstPage = await pdfDoc.getPage(1);
    if (cancelled || curGen !== renderGen) return;
    const vp1 = firstPage.getViewport({ scale: 1 });
    const availW = Math.max(220, scroll.clientWidth - 28);
    const scale =
      appState.pdfZoom === "fit"
        ? Math.min(2.0, availW / vp1.width)
        : appState.pdfZoom;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const estW = Math.round(vp1.width * scale);
    const estH = Math.round(vp1.height * scale);

    const renderedQueue = [];

    const renderSinglePage = async (pageNum, wrap) => {
      if (cancelled || curGen !== renderGen) return;
      if (wrap.dataset.rendered === "1" || wrap.dataset.rendering === "1") return;
      wrap.dataset.rendering = "1";
      try {
        const page = pageNum === 1 ? firstPage : await pdfDoc.getPage(pageNum);
        if (cancelled || curGen !== renderGen) return;
        const viewport = page.getViewport({ scale });
        wrap.style.width = `${Math.round(viewport.width)}px`;
        wrap.style.height = `${Math.round(viewport.height)}px`;

        let canvas = wrap.querySelector("canvas");
        if (!canvas) {
          canvas = document.createElement("canvas");
          wrap.insertBefore(canvas, wrap.firstChild);
        }
        canvas.width = Math.round(viewport.width * dpr);
        canvas.height = Math.round(viewport.height * dpr);
        canvas.style.width = `${Math.round(viewport.width)}px`;
        canvas.style.height = `${Math.round(viewport.height)}px`;

        const ctx = canvas.getContext("2d");
        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        const task = page.render({ canvasContext: ctx, viewport });
        activeTasks.add(task);
        try {
          await task.promise;
        } finally {
          activeTasks.delete(task);
        }
        if (cancelled || curGen !== renderGen) return;
        wrap.dataset.rendered = "1";
        renderedQueue.push(wrap);

        // Recycle far off-screen canvases so multi-hundred-page PDFs stay memory bounded
        while (renderedQueue.length > MAX_RENDERED_CANVASES) {
          const oldest = renderedQueue.shift();
          if (oldest && oldest !== wrap && oldest.dataset.visible !== "1") {
            const oldCanvas = oldest.querySelector("canvas");
            if (oldCanvas) {
              oldCanvas.width = 0;
              oldCanvas.height = 0;
              oldCanvas.remove();
            }
            oldest.dataset.rendered = "0";
          }
        }
      } catch (err) {
        if (err && err.name !== "RenderingCancelledException") {
          // ignore transient cancelled render errors
        }
      } finally {
        wrap.dataset.rendering = "0";
      }
    };

    for (let i = 1; i <= numPages; i++) {
      const wrap = document.createElement("div");
      wrap.className = "pdf-page-wrap";
      wrap.dataset.page = String(i);
      wrap.dataset.rendered = "0";
      wrap.style.width = `${estW}px`;
      wrap.style.height = `${estH}px`;

      const badge = document.createElement("div");
      badge.className = "pdf-page-badge";
      badge.textContent = `${i} / ${numPages}`;
      wrap.appendChild(badge);

      scroll.appendChild(wrap);
      pageWraps.push(wrap);
    }

    io = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          const wrap = entry.target;
          wrap.dataset.visible = entry.isIntersecting ? "1" : "0";
          if (entry.isIntersecting) {
            renderSinglePage(Number(wrap.dataset.page), wrap);
          }
        }
      },
      { root: scroll, rootMargin: "500px 0px" }
    );
    for (const w of pageWraps) io.observe(w);
    // Immediately kick off page 1 for fast first paint
    if (pageWraps[0]) renderSinglePage(1, pageWraps[0]);
  }

  const updateToolbar = () => {
    els.subToolbar.classList.remove("hidden");
    const engineTag =
      data.sourceKind === "word"
        ? `Office 高保真 (${data.engine})`
        : data.sourceKind === "ppt"
        ? `LibreOffice PDF`
        : "PDF.js";
    els.subToolbar.innerHTML = `
      <div class="subtoolbar-group">
        <span class="tb-label">共 ${numPages} 页 · 跳转</span>
        <input class="tb-input tb-num" id="pdfJump" type="number" min="1" max="${numPages}" value="1" />
      </div>
      <div class="subtoolbar-group">
        <button class="tb-btn ${appState.pdfZoom === "fit" ? "active" : ""}" id="pdfFit">适应宽度</button>
        <button class="tb-btn" id="pdfZoomOut">-</button>
        <button class="tb-btn" id="pdfZoomIn">+</button>
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        <span class="tb-label">${escapeHtml(engineTag)}</span>
        ${
          data.canUseFastDocx
            ? `<button class="tb-btn" id="pdfBackFast">切极速 docx-preview</button>`
            : data.canUseFast
            ? `<button class="tb-btn" id="pdfBackFast">切极速 OOXML</button>`
            : ""
        }
      </div>
    `;

    document.getElementById("pdfJump")?.addEventListener("change", (e) => {
      const idx = Math.max(0, Math.min(numPages - 1, Number(e.target.value) - 1));
      pageWraps[idx]?.scrollIntoView({ behavior: "smooth", block: "start" });
    });
    document.getElementById("pdfFit")?.addEventListener("click", () => {
      appState.pdfZoom = "fit";
      updateToolbar();
      renderAllPages();
    });
    document.getElementById("pdfZoomOut")?.addEventListener("click", () => {
      const cur = typeof appState.pdfZoom === "number" ? appState.pdfZoom : 1;
      appState.pdfZoom = Math.max(0.4, +(cur - 0.2).toFixed(2));
      updateToolbar();
      renderAllPages();
    });
    document.getElementById("pdfZoomIn")?.addEventListener("click", () => {
      const cur = typeof appState.pdfZoom === "number" ? appState.pdfZoom : 1;
      appState.pdfZoom = Math.min(3.0, +(cur + 0.2).toFixed(2));
      updateToolbar();
      renderAllPages();
    });
    document.getElementById("pdfBackFast")?.addEventListener("click", () => {
      openFile(meta.path, { mode: "fast" });
    });
  };

  updateToolbar();
  ro.observe(scroll);
  await renderAllPages();
}

// =========================================================================
// 5. Excel / CSV Viewer
// =========================================================================

function delimiterLabel(d) {
  if (d === "\t") return "Tab";
  if (d === ";") return ";";
  if (d === "|") return "|";
  return ",";
}

function renderExcelViewer(initialData, meta, myGen = appState.loadGen) {
  appState.excelSheet = initialData.activeSheet;
  appState.excelPage = initialData.page || 0;
  const isCsv = Boolean(initialData.isDelimited);

  let currentData = initialData;
  let selectedText = "";
  let selectedTd = null;
  let searchTimer = null;
  let isComposing = false;

  els.subToolbar.classList.remove("hidden");
  els.subToolbar.innerHTML = `
    <div class="subtoolbar-group">
      <input id="excelSearchInput" class="tb-input" style="width:146px;" placeholder="全局搜索全部行..." value="${escapeHtml(appState.excelSearch)}" />
      <button class="tb-btn ${appState.excelHasHeader ? "active" : ""}" id="xlHeaderToggle" title="将首行固定为冻结列标题（翻页与滚动时始终可见）">首行表头</button>
      <button class="tb-btn ${appState.excelWrapCells ? "active" : ""}" id="xlWrapToggle" title="切换单行省略（推荐，排版整齐）或受限换行显示">${appState.excelWrapCells ? "已换行" : "单行紧凑"}</button>
      ${
        isCsv
          ? `<select id="xlDelim" class="tb-input" title="CSV/TSV 分隔符" style="width:86px;padding:0 4px;">
              <option value="auto" ${appState.excelDelimiter === "auto" ? "selected" : ""}>自动(${delimiterLabel(initialData.delimiter)})</option>
              <option value="," ${appState.excelDelimiter === "," ? "selected" : ""}>逗号 ,</option>
              <option value="\t" ${appState.excelDelimiter === "\t" ? "selected" : ""}>制表 Tab</option>
              <option value=";" ${appState.excelDelimiter === ";" ? "selected" : ""}>分号 ;</option>
              <option value="|" ${appState.excelDelimiter === "|" ? "selected" : ""}>竖线 |</option>
            </select>`
          : ""
      }
    </div>
    <div class="subtoolbar-group">
      <button class="tb-btn" id="xlPrevPage">◀ 上页</button>
      <span class="tb-label" id="xlPageLabel">第 1 / 1 页</span>
      <button class="tb-btn" id="xlNextPage">下页 ▶</button>
      <select id="xlPageSize" class="tb-input" title="每页显示行数" style="width:74px;padding:0 4px;">
        <option value="50" ${appState.excelPageSize === 50 ? "selected" : ""}>50行/页</option>
        <option value="100" ${appState.excelPageSize === 100 ? "selected" : ""}>100行/页</option>
        <option value="200" ${appState.excelPageSize === 200 ? "selected" : ""}>200行/页</option>
      </select>
    </div>
    <div class="subtoolbar-spacer"></div>
    <span class="tb-label" id="xlStatsLabel"></span>
  `;

  const layout = document.createElement("div");
  layout.className = "excel-layout";

  const formulaBar = document.createElement("div");
  formulaBar.className = "excel-formula-bar";
  formulaBar.innerHTML = `
    <span id="xlCellRef" class="excel-cell-ref">A1</span>
    <div id="xlFormulaText" class="excel-formula-text">点击任意单元格查看完整内容 · 点击列标题排序 · 拖动列边界调宽</div>
    <button id="xlCopyCell" class="tb-btn">复制</button>
  `;

  const gridScroll = document.createElement("div");
  gridScroll.className = "excel-grid-scroll";
  const gridCanvas = document.createElement("div");
  gridCanvas.className = "excel-grid-canvas";
  gridScroll.appendChild(gridCanvas);

  const sheetBar = document.createElement("div");
  sheetBar.className = "excel-sheet-bar";

  layout.appendChild(formulaBar);
  layout.appendChild(gridScroll);
  layout.appendChild(sheetBar);
  els.viewerMount.appendChild(layout);

  async function queryGridOnly() {
    try {
      const res = await apiPost("/api/preview", {
        path: meta.path,
        mode: appState.currentMode,
        sheet: appState.excelSheet ?? undefined,
        page: appState.excelPage,
        pageSize: appState.excelPageSize,
        hasHeader: appState.excelHasHeader,
        search: appState.excelSearch || undefined,
        sortCol: appState.excelSortCol,
        sortDir: appState.excelSortDir,
        delimiter: appState.excelDelimiter,
        recordRecent: false,
      });
      if (myGen !== appState.loadGen) return;
      if (!res.ok) {
        showNotice(res.error || "表格刷新失败");
        return;
      }
      appState.currentData = res.data;
      appState.excelSheet = res.data.activeSheet;
      appState.excelPage = res.data.page || 0;
      paintTable(res.data);
    } catch (err) {
      if (myGen !== appState.loadGen) return;
      showNotice(err instanceof Error ? err.message : String(err));
    }
  }

  function renderSheetsBar(data) {
    sheetBar.innerHTML = "";
    const names = data.sheetNames || [];
    if (names.length <= 1 && isCsv) {
      const info = document.createElement("span");
      info.className = "tb-label";
      info.textContent = `${data.activeSheet} · 分隔符: ${delimiterLabel(data.delimiter)} · 极速切片解析`;
      sheetBar.appendChild(info);
      return;
    }
    for (const name of names) {
      const tab = document.createElement("button");
      tab.className = "sheet-tab" + (name === data.activeSheet ? " active" : "");
      tab.textContent = name;
      tab.addEventListener("click", () => {
        appState.excelSheet = name;
        appState.excelPage = 0;
        appState.excelSortCol = -1;
        appState.excelSortDir = "none";
        appState.excelCustomWidths.clear();
        queryGridOnly();
      });
      sheetBar.appendChild(tab);
    }
  }

  function paintTable(data) {
    currentData = data;
    selectedTd = null;

    const prevBtn = document.getElementById("xlPrevPage");
    const nextBtn = document.getElementById("xlNextPage");
    const pageLbl = document.getElementById("xlPageLabel");
    const statsLbl = document.getElementById("xlStatsLabel");

    if (prevBtn) prevBtn.disabled = data.page <= 0;
    if (nextBtn) nextBtn.disabled = data.page + 1 >= data.totalPages;
    if (pageLbl) pageLbl.textContent = `第 ${(data.page || 0) + 1} / ${data.totalPages || 1} 页`;

    const rows = data.rows || [];
    const matched = data.matchedRows ?? data.totalRows;
    if (statsLbl) {
      const matchPrefix = appState.excelSearch.trim() ? `命中 ${matched} / ` : "";
      const rangeStr =
        rows.length > 0
          ? `第 ${data.page * data.pageSize + 1}–${data.page * data.pageSize + rows.length} 行 · `
          : "";
      statsLbl.textContent = `${rangeStr}${matchPrefix}共 ${data.totalRows} 行 × ${data.totalCols} 列`;
    }

    renderSheetsBar(data);

    if (data.totalCols === 0 || rows.length === 0) {
      gridCanvas.innerHTML = `<div class="excel-empty-state">${
        appState.excelSearch.trim() ? "没有匹配当前搜索条件的数据行。" : "当前表格暂无数据行。"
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
    table.className = "excel-table" + (appState.excelWrapCells ? " wrap-cells" : "");

    const rowHdrWidth = 50;
    const widths = (data.colWidths || []).map((w, idx) => appState.excelCustomWidths.get(idx) ?? w);
    let totalWidth = rowHdrWidth + widths.reduce((a, b) => a + b, 0);

    const colgroup = document.createElement("colgroup");
    const hdrCol = document.createElement("col");
    hdrCol.style.width = `${rowHdrWidth}px`;
    colgroup.appendChild(hdrCol);
    const colEls = widths.map((w) => {
      const col = document.createElement("col");
      col.style.width = `${w}px`;
      colgroup.appendChild(col);
      return col;
    });
    table.style.width = `${totalWidth}px`;
    table.appendChild(colgroup);

    const thead = document.createElement("thead");
    const headTr = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "corner-hdr";
    corner.textContent = "#";
    headTr.appendChild(corner);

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
      inner.className = "excel-th-inner";
      inner.title = headerLabel
        ? `${letters[cIdx]} · ${headerLabel}（点击排序）`
        : `列 ${letters[cIdx]}（点击排序）`;
      inner.innerHTML = headerLabel
        ? `<span class="excel-th-col-tag">${escapeHtml(letters[cIdx])}</span><span class="excel-th-title">${escapeHtml(headerLabel)}</span>${
            sortGlyph ? `<span class="excel-th-sort">${sortGlyph}</span>` : ""
          }`
        : `<span class="excel-th-title" style="text-align:center;">${escapeHtml(letters[cIdx])}</span>${
            sortGlyph ? `<span class="excel-th-sort">${sortGlyph}</span>` : ""
          }`;

      const resizer = document.createElement("div");
      resizer.className = "excel-col-resizer";
      resizer.dataset.resizeCol = String(cIdx);

      th.appendChild(inner);
      th.appendChild(resizer);
      headTr.appendChild(th);
    }
    thead.appendChild(headTr);
    table.appendChild(thead);

    thead.addEventListener("click", (e) => {
      if (e.target.closest(".excel-col-resizer")) return;
      const th = e.target.closest("th[data-col]");
      if (!th) return;
      const col = Number(th.dataset.col);
      if (appState.excelSortCol === col) {
        appState.excelSortDir =
          appState.excelSortDir === "asc" ? "desc" : appState.excelSortDir === "desc" ? "none" : "asc";
        if (appState.excelSortDir === "none") appState.excelSortCol = -1;
      } else {
        appState.excelSortCol = col;
        appState.excelSortDir = "asc";
      }
      appState.excelPage = 0;
      queryGridOnly();
    });

    thead.addEventListener("mousedown", (e) => {
      const handle = e.target.closest(".excel-col-resizer");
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
        totalWidth += delta;
        appState.excelCustomWidths.set(cIdx, nextW);
        colEls[cIdx].style.width = `${nextW}px`;
        table.style.width = `${totalWidth}px`;
      };
      const onUp = () => {
        handle.classList.remove("dragging");
        window.removeEventListener("mousemove", onMove);
        window.removeEventListener("mouseup", onUp);
      };
      window.addEventListener("mousemove", onMove);
      window.addEventListener("mouseup", onUp);
    });

    const tbody = document.createElement("tbody");
    const frag = document.createDocumentFragment();
    const searchLower = appState.excelSearch.trim().toLowerCase();

    for (let rIdx = 0; rIdx < rows.length; rIdx++) {
      const row = rows[rIdx];
      const tr = document.createElement("tr");
      const rowHdr = document.createElement("td");
      rowHdr.className = "row-hdr";
      rowHdr.textContent = String(row.rowNumber);
      tr.appendChild(rowHdr);

      const cells = row.cells || [];
      for (let cIdx = 0; cIdx < cells.length; cIdx++) {
        const key = `${rIdx},${cIdx}`;
        if (mergeShadow.has(key)) continue;
        const cell = cells[cIdx];
        const td = document.createElement("td");
        td.dataset.r = String(rIdx);
        td.dataset.c = String(cIdx);
        const m = mergeStart.get(key);
        if (m) {
          if (m.rowspan > 1) td.rowSpan = m.rowspan;
          if (m.colspan > 1) td.colSpan = m.colspan;
        }
        const txt = cell ? cell.w : "";
        const inner = document.createElement("div");
        inner.className = "excel-cell-inner";
        if (cell && cell.t === "b") {
          const pill = document.createElement("span");
          pill.className = "excel-bool-pill " + (txt === "TRUE" ? "is-true" : "is-false");
          pill.textContent = txt;
          inner.appendChild(pill);
        } else {
          inner.textContent = txt;
        }
        td.appendChild(inner);
        if (txt && txt.length > 18) td.title = txt.length > 400 ? `${txt.slice(0, 400)}...` : txt;
        if (cell && cell.t === "n") td.classList.add("num-cell");
        if (searchLower && txt.toLowerCase().includes(searchLower)) {
          td.classList.add("search-hit");
        }
        tr.appendChild(td);
      }
      frag.appendChild(tr);
    }

    tbody.appendChild(frag);
    table.appendChild(tbody);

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
      const ref = `${currentData.colLetters[cIdx] || ""}${row.rowNumber}`;
      const txt = cell ? cell.w : "";
      selectedText = cell?.f ? `${cell.f}\n=> ${txt}` : txt;
      const refEl = document.getElementById("xlCellRef");
      const fxEl = document.getElementById("xlFormulaText");
      if (refEl) refEl.textContent = ref;
      if (fxEl) fxEl.textContent = selectedText || "(空)";
    });

    gridCanvas.replaceChildren(table);
    gridScroll.scrollTop = 0;
  }

  paintTable(initialData);

  const searchInput = document.getElementById("excelSearchInput");
  searchInput?.addEventListener("compositionstart", () => {
    isComposing = true;
  });
  searchInput?.addEventListener("compositionend", (e) => {
    isComposing = false;
    appState.excelSearch = e.target.value;
    appState.excelPage = 0;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => queryGridOnly(), 150);
  });
  searchInput?.addEventListener("input", (e) => {
    if (isComposing) return;
    appState.excelSearch = e.target.value;
    appState.excelPage = 0;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => queryGridOnly(), 160);
  });

  document.getElementById("xlHeaderToggle")?.addEventListener("click", () => {
    appState.excelHasHeader = !appState.excelHasHeader;
    appState.excelPage = 0;
    document.getElementById("xlHeaderToggle")?.classList.toggle("active", appState.excelHasHeader);
    queryGridOnly();
  });

  document.getElementById("xlWrapToggle")?.addEventListener("click", () => {
    appState.excelWrapCells = !appState.excelWrapCells;
    const tbl = gridCanvas.querySelector(".excel-table");
    tbl?.classList.toggle("wrap-cells", appState.excelWrapCells);
    const btn = document.getElementById("xlWrapToggle");
    if (btn) {
      btn.classList.toggle("active", appState.excelWrapCells);
      btn.textContent = appState.excelWrapCells ? "已换行" : "单行紧凑";
    }
  });

  document.getElementById("xlDelim")?.addEventListener("change", (e) => {
    appState.excelDelimiter = e.target.value;
    appState.excelPage = 0;
    appState.excelSortCol = -1;
    appState.excelSortDir = "none";
    appState.excelCustomWidths.clear();
    queryGridOnly();
  });

  document.getElementById("xlPageSize")?.addEventListener("change", (e) => {
    appState.excelPageSize = Number(e.target.value) || 50;
    appState.excelPage = 0;
    queryGridOnly();
  });

  document.getElementById("xlCopyCell")?.addEventListener("click", () => {
    if (selectedText && navigator.clipboard) {
      navigator.clipboard.writeText(selectedText).catch(() => {});
    }
  });

  document.getElementById("xlPrevPage")?.addEventListener("click", () => {
    if (appState.excelPage <= 0) return;
    appState.excelPage = Math.max(0, appState.excelPage - 1);
    queryGridOnly();
  });

  document.getElementById("xlNextPage")?.addEventListener("click", () => {
    if (appState.excelPage + 1 >= (currentData.totalPages || 1)) return;
    appState.excelPage += 1;
    queryGridOnly();
  });

  appState.activeCleanup = () => {
    clearTimeout(searchTimer);
  };
}

// =========================================================================
// 6. Markdown Viewer
// =========================================================================

function renderMarkdownViewer(data, meta) {
  clearActiveViewer();
  els.subToolbar.classList.remove("hidden");
  els.subToolbar.innerHTML = `
    <div class="subtoolbar-group">
      <button class="tb-btn ${!appState.mdShowSource ? "active" : ""}" id="mdRenderedBtn">渲染视图</button>
      <button class="tb-btn ${appState.mdShowSource ? "active" : ""}" id="mdSourceBtn">源码视图</button>
    </div>
    <div class="subtoolbar-spacer"></div>
    <span class="tb-label">${formatBytes(meta.size)}</span>
  `;

  document.getElementById("mdRenderedBtn")?.addEventListener("click", () => {
    appState.mdShowSource = false;
    renderMarkdownViewer(data, meta);
  });
  document.getElementById("mdSourceBtn")?.addEventListener("click", () => {
    appState.mdShowSource = true;
    renderMarkdownViewer(data, meta);
  });

  if (appState.mdShowSource) {
    const scroll = document.createElement("div");
    scroll.className = "source-scroll";
    const pre = document.createElement("pre");
    pre.className = "source-pre";
    pre.textContent = data.content || "";
    scroll.appendChild(pre);
    els.viewerMount.appendChild(scroll);
    return;
  }

  const scroll = document.createElement("div");
  scroll.className = "md-scroll";
  const body = document.createElement("article");
  body.className = "md-body";
  if (
    window.marked &&
    typeof window.marked.parse === "function" &&
    window.DOMPurify &&
    typeof window.DOMPurify.sanitize === "function"
  ) {
    const rawHtml = window.marked.parse(data.content || "", { gfm: true, breaks: false });
    body.innerHTML = window.DOMPurify.sanitize(rawHtml, {
      FORBID_TAGS: ["script", "iframe", "object", "embed", "form", "style", "meta", "base"],
      FORBID_ATTR: ["onerror", "onload", "onclick", "onmouseover", "onfocus", "formaction"],
      ALLOWED_URI_REGEXP: /^(?:https?:|mailto:|#|data:image\/(?:png|jpeg|jpg|gif|webp);base64,)/i,
    });
    body.querySelectorAll("a[href]").forEach((a) => {
      a.setAttribute("rel", "noopener noreferrer");
      a.setAttribute("target", "_blank");
    });
    body.querySelectorAll("table").forEach((tbl) => {
      const wrap = document.createElement("div");
      wrap.className = "md-table-wrap";
      tbl.parentNode?.insertBefore(wrap, tbl);
      wrap.appendChild(tbl);
    });
  } else {
    // Fail closed to plain text if sanitizer is unavailable
    body.textContent = data.content || "";
  }
  scroll.appendChild(body);
  els.viewerMount.appendChild(scroll);
}

// =========================================================================
// 7. Image & SVG Viewer
// =========================================================================

function renderImageViewer(data, meta) {
  const isSvg = data.kind === "svg";
  els.subToolbar.classList.remove("hidden");
  els.subToolbar.innerHTML = `
    <div class="subtoolbar-group">
      <button class="tb-btn ${appState.imgZoom === "fit" ? "active" : ""}" id="imgFit">适应</button>
      <button class="tb-btn" id="imgZoomOut">-</button>
      <button class="tb-btn ${appState.imgZoom === 1 ? "active" : ""}" id="img100">100%</button>
      <button class="tb-btn" id="imgZoomIn">+</button>
      <button class="tb-btn ${appState.imgChecker ? "active" : ""}" id="imgChecker">棋盘底纹</button>
      ${
        isSvg
          ? `<button class="tb-btn ${appState.svgShowSource ? "active" : ""}" id="svgSourceBtn">SVG源码</button>`
          : ""
      }
    </div>
    <div class="subtoolbar-spacer"></div>
    <span class="tb-label">${formatBytes(meta.size)}</span>
  `;

  document.getElementById("imgFit")?.addEventListener("click", () => {
    appState.imgZoom = "fit";
    renderImageViewer(data, meta);
  });
  document.getElementById("img100")?.addEventListener("click", () => {
    appState.imgZoom = 1;
    renderImageViewer(data, meta);
  });
  document.getElementById("imgZoomOut")?.addEventListener("click", () => {
    const cur = typeof appState.imgZoom === "number" ? appState.imgZoom : 1;
    appState.imgZoom = Math.max(0.2, +(cur - 0.25).toFixed(2));
    renderImageViewer(data, meta);
  });
  document.getElementById("imgZoomIn")?.addEventListener("click", () => {
    const cur = typeof appState.imgZoom === "number" ? appState.imgZoom : 1;
    appState.imgZoom = Math.min(4, +(cur + 0.25).toFixed(2));
    renderImageViewer(data, meta);
  });
  document.getElementById("imgChecker")?.addEventListener("click", () => {
    appState.imgChecker = !appState.imgChecker;
    renderImageViewer(data, meta);
  });
  document.getElementById("svgSourceBtn")?.addEventListener("click", () => {
    appState.svgShowSource = !appState.svgShowSource;
    renderImageViewer(data, meta);
  });

  els.viewerMount.innerHTML = "";
  if (isSvg && appState.svgShowSource) {
    const scroll = document.createElement("div");
    scroll.className = "source-scroll";
    const pre = document.createElement("pre");
    pre.className = "source-pre";
    pre.textContent = data.content || "";
    scroll.appendChild(pre);
    els.viewerMount.appendChild(scroll);
    return;
  }

  const stage = document.createElement("div");
  stage.className = "image-stage" + (appState.imgChecker ? " checker" : "");
  const img = document.createElement("img");
  img.src = data.dataUri;
  img.alt = meta.name;
  if (appState.imgZoom === "fit") {
    img.style.maxWidth = "100%";
    img.style.maxHeight = "100%";
  } else {
    img.style.transform = `scale(${appState.imgZoom})`;
    img.style.transformOrigin = "center center";
  }
  stage.appendChild(img);
  els.viewerMount.appendChild(stage);
}

// =========================================================================
// 8. Text / JSON / Code Fallback Viewer
// =========================================================================

function renderTextViewer(data, meta) {
  els.subToolbar.classList.remove("hidden");
  els.subToolbar.innerHTML = `
    <span class="tb-label">文本 / 代码预览</span>
    <div class="subtoolbar-spacer"></div>
    <button class="tb-btn" id="btnCopyText">复制内容</button>
    <span class="tb-label">${formatBytes(meta.size)}</span>
  `;

  let displayText = data.content || "";
  if (meta.ext === ".json") {
    try {
      displayText = JSON.stringify(JSON.parse(displayText), null, 2);
    } catch {
      // keep raw
    }
  }

  const scroll = document.createElement("div");
  scroll.className = "source-scroll";
  const pre = document.createElement("pre");
  pre.className = "source-pre";
  pre.textContent = displayText;
  scroll.appendChild(pre);
  els.viewerMount.appendChild(scroll);

  document.getElementById("btnCopyText")?.addEventListener("click", () => {
    navigator.clipboard?.writeText(displayText).catch(() => {});
  });
}

// =========================================================================
// Local File Upload & Drag-Drop Support
// =========================================================================

async function handleLocalBrowserFile(file) {
  if (!file) return;
  showLoading(`正在导入 ${file.name}...`);
  try {
    const buf = await file.arrayBuffer();
    const bytes = new Uint8Array(buf);
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    const base64 = btoa(binary);
    const up = await apiPost("/api/upload", { filename: file.name, base64 });
    if (!up.ok) throw new Error(up.error || "导入失败");
    await openFile(up.path, { mode: "auto" });
  } catch (err) {
    hideLoading();
    showError(err instanceof Error ? err.message : String(err));
  }
}

// =========================================================================
// Live Sync (Agent MCP Push) & File Hot-Reload Polling
// =========================================================================

async function pollStateAndWatch() {
  try {
    const st = await apiGet("/api/state");
    if (st.ok) {
      if (st.capabilities && !appState.capabilities) {
        appState.capabilities = st.capabilities;
        renderEngineFooter(st.capabilities);
      }
      if (typeof st.seq === "number" && st.seq > appState.lastSeenSeq) {
        const isFirst = appState.lastSeenSeq === -1;
        appState.lastSeenSeq = st.seq;
        if (st.activeFile && (!isFirst || !appState.currentPath)) {
          await openFile(st.activeFile, { mode: st.preferredMode || "auto" });
          return;
        }
      }
    }
  } catch {
    // ignore transient poll error
  }

  if (appState.autoReload && appState.currentPath) {
    try {
      const w = await apiPost("/api/watch", { path: appState.currentPath });
      if (w.ok && w.exists && w.mtimeMs && w.mtimeMs !== appState.currentMtimeMs) {
        await openFile(appState.currentPath, { mode: appState.currentMode, silent: true });
      }
    } catch {
      // ignore watch error
    }
  }
}

// =========================================================================
// Event Wiring & Bootstrap
// =========================================================================

els.btnToggleDrawer.addEventListener("click", () => setDrawerOpen(!appState.drawerOpen));
els.btnEmptyDrawer.addEventListener("click", () => setDrawerOpen(true));
els.btnEmptyPick.addEventListener("click", () => els.filePicker.click());

els.pathForm.addEventListener("submit", (e) => {
  e.preventDefault();
  const val = els.pathInput.value.trim();
  if (val) openFile(val, { mode: "auto", explicitUserPath: true });
});

els.filePicker.addEventListener("change", (e) => {
  const f = e.target.files?.[0];
  e.target.value = "";
  if (f) handleLocalBrowserFile(f);
});

els.btnAutoReload.addEventListener("click", () => {
  appState.autoReload = !appState.autoReload;
  els.btnAutoReload.classList.toggle("active", appState.autoReload);
  els.btnAutoReload.title = appState.autoReload
    ? "文件保存时自动热刷新（已开启）"
    : "文件保存时自动热刷新（已暂停）";
});

els.btnRefresh.addEventListener("click", () => {
  if (appState.currentPath) {
    openFile(appState.currentPath, { mode: appState.currentMode });
  } else {
    refreshFileLists();
  }
});

els.btnOpenExternal.addEventListener("click", () => {
  if (appState.currentPath) apiPost("/api/open-external", { path: appState.currentPath });
});

els.btnErrorRetry.addEventListener("click", () => {
  if (appState.currentPath) openFile(appState.currentPath, { mode: appState.currentMode });
});

els.btnErrorExternal.addEventListener("click", () => {
  if (appState.currentPath) apiPost("/api/open-external", { path: appState.currentPath });
});

els.drawerSearch.addEventListener("input", (e) => {
  appState.filterQuery = e.target.value;
  renderFileLists();
});

els.filterPills.querySelectorAll(".pill").forEach((pill) => {
  pill.addEventListener("click", () => {
    appState.filterCat = pill.dataset.cat;
    els.filterPills.querySelectorAll(".pill").forEach((p) => p.classList.toggle("active", p === pill));
    renderFileLists();
  });
});

els.btnRescan.addEventListener("click", () => refreshFileLists());

els.addRootForm.addEventListener("submit", async (e) => {
  e.preventDefault();
  const root = els.addRootInput.value.trim();
  if (!root) return;
  els.addRootInput.value = "";
  await refreshFileLists([root]);
});

// Keyboard shortcut Ctrl+B toggles file drawer
window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "b") {
    e.preventDefault();
    setDrawerOpen(!appState.drawerOpen);
  }
});

// Drag & Drop handlers
let dragDepth = 0;
window.addEventListener("dragenter", (e) => {
  e.preventDefault();
  dragDepth++;
  els.dropOverlay.classList.remove("hidden");
});
window.addEventListener("dragover", (e) => {
  e.preventDefault();
});
window.addEventListener("dragleave", (e) => {
  e.preventDefault();
  dragDepth = Math.max(0, dragDepth - 1);
  if (dragDepth === 0) els.dropOverlay.classList.add("hidden");
});
window.addEventListener("drop", (e) => {
  e.preventDefault();
  dragDepth = 0;
  els.dropOverlay.classList.add("hidden");
  const file = e.dataTransfer?.files?.[0];
  if (file) handleLocalBrowserFile(file);
});

// Boot with non-overlapping visibility-aware polling
let pollTimer = null;
let pollInFlight = false;

function scheduleNextPoll() {
  clearTimeout(pollTimer);
  const delay = document.hidden ? 6000 : 1800;
  pollTimer = setTimeout(async () => {
    if (!pollInFlight) {
      pollInFlight = true;
      try {
        await pollStateAndWatch();
      } finally {
        pollInFlight = false;
      }
    }
    scheduleNextPoll();
  }, delay);
}

document.addEventListener("visibilitychange", () => {
  if (!document.hidden && !pollInFlight) {
    clearTimeout(pollTimer);
    pollInFlight = true;
    pollStateAndWatch().finally(() => {
      pollInFlight = false;
      scheduleNextPoll();
    });
  }
});

async function boot() {
  setDrawerOpen(appState.drawerOpen);
  await Promise.all([refreshFileLists(), pollStateAndWatch()]);
  scheduleNextPoll();
}

boot();

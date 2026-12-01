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
  htmlViewMode: "fill", // fill | deck | desktop | mobile | source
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
  excelSearch: "",
  activeCleanup: null,
};

let pdfjsLibPromise = null;

async function rawFetch(url, options = {}) {
  const fn = window.sidecar && typeof window.sidecar.fetch === "function"
    ? window.sidecar.fetch.bind(window.sidecar)
    : window.fetch.bind(window);
  return fn(url, options);
}

async function apiGet(url) {
  const res = await rawFetch(url, { method: "GET" });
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
    headers: { "Content-Type": "application/json" },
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
  const parts = ["HTML", "docx-preview", "SheetJS", "PDF.js"];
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

  const isSameFile =
    appState.currentPath && appState.currentPath.toLowerCase() === target.toLowerCase();
  const mode = opts.mode || (isSameFile ? appState.currentMode : "auto");

  if (!isSameFile) {
    appState.pptSlideIdx = 0;
    appState.pptImageCache.clear();
    appState.excelSheet = null;
    appState.excelPage = 0;
    appState.excelSearch = "";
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
      recordRecent: true,
    });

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

    await renderCurrentContent(isSameFile);
    hideLoading();
    refreshFileLists();
  } catch (err) {
    hideLoading();
    showError(err instanceof Error ? err.message : String(err));
  }
}

async function renderCurrentContent(isRefresh = false) {
  clearActiveViewer();
  const data = appState.currentData;
  const meta = appState.currentMeta;
  if (!data || !meta) return;

  switch (data.kind) {
    case "html":
      renderHtmlViewer(data, meta, isRefresh);
      break;
    case "ppt-images":
    case "ppt-ooxml":
      renderPptViewer(data, meta);
      break;
    case "docx":
      await renderDocxViewer(data, meta);
      break;
    case "pdf":
      await renderPdfViewer(data, meta);
      break;
    case "excel":
      renderExcelViewer(data, meta);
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
      <span class="tb-label">${data.isPresentation ? "检测到网页演示文稿 · " : ""}${
        data.inlinedAssets > 0 ? `已内联 ${data.inlinedAssets} 个本地资源` : formatBytes(meta.size)
      }</span>
    `;
    els.subToolbar.querySelectorAll("[data-hm]").forEach((btn) => {
      btn.addEventListener("click", () => {
        appState.htmlViewMode = btn.dataset.hm;
        renderHtmlViewer(data, meta, true);
      });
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
  iframe.setAttribute(
    "sandbox",
    "allow-scripts allow-same-origin allow-forms allow-popups allow-modals allow-downloads"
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

function renderPptViewer(data, meta) {
  const slides = data.slides || [];
  const total = slides.length;
  if (total === 0) {
    showError("未在演示文稿中找到任何幻灯片。");
    return;
  }
  if (appState.pptSlideIdx >= total) appState.pptSlideIdx = total - 1;
  if (appState.pptSlideIdx < 0) appState.pptSlideIdx = 0;

  if (data.kind === "ppt-images" && data.firstSlideDataUri) {
    appState.pptImageCache.set(1, data.firstSlideDataUri);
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
    if (appState.pptImageCache.has(index)) return appState.pptImageCache.get(index);
    const res = await apiPost("/api/ppt-slide", { path: meta.path, index });
    if (!res.ok) throw new Error(res.error || `加载第 ${index} 页失败`);
    appState.pptImageCache.set(index, res.dataUri);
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
      const el = thumbsEl.children[i];
      if (!el) continue;
      const prev = el.querySelector(".ppt-thumb-preview");
      if (!prev || prev.dataset.loaded) continue;
      try {
        const uri = await fetchSlideImg(slides[i].index);
        prev.dataset.loaded = "1";
        prev.innerHTML = `<img src="${uri}" alt="Slide ${slides[i].index}" />`;
      } catch {
        // ignore thumbnail error
      }
    }
  }

  async function goTo(idx) {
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
        if (appState.pptSlideIdx !== clamped) return;
        frameEl.innerHTML = `<img src="${uri}" alt="Slide ${slide.index}" />`;
        updateSlideLayout();
        // Prefetch adjacent slides
        if (clamped + 1 < total) fetchSlideImg(slides[clamped + 1].index).catch(() => {});
        if (clamped - 1 >= 0) fetchSlideImg(slides[clamped - 1].index).catch(() => {});
      } catch (err) {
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

async function renderDocxViewer(data, meta) {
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

async function renderPdfViewer(data, meta) {
  const pdfjs = await ensurePdfJs();
  const bytes = base64ToUint8Array(data.base64);

  let pdfDoc;
  try {
    pdfDoc = await pdfjs.getDocument({ data: bytes }).promise;
  } catch {
    pdfDoc = await pdfjs.getDocument({ data: bytes, disableWorker: true }).promise;
  }

  const numPages = pdfDoc.numPages;
  const scroll = document.createElement("div");
  scroll.className = "pdf-scroll";
  els.viewerMount.appendChild(scroll);

  let cancelled = false;
  const pageWraps = [];

  async function renderAllPages() {
    scroll.innerHTML = "";
    pageWraps.length = 0;

    const firstPage = await pdfDoc.getPage(1);
    const vp1 = firstPage.getViewport({ scale: 1 });
    const availW = Math.max(220, scroll.clientWidth - 28);
    const scale =
      appState.pdfZoom === "fit"
        ? Math.min(2.0, availW / vp1.width)
        : appState.pdfZoom;
    const dpr = Math.min(window.devicePixelRatio || 1, 2);

    for (let i = 1; i <= numPages; i++) {
      if (cancelled) return;
      const page = i === 1 ? firstPage : await pdfDoc.getPage(i);
      const viewport = page.getViewport({ scale });
      const wrap = document.createElement("div");
      wrap.className = "pdf-page-wrap";
      wrap.style.width = `${Math.round(viewport.width)}px`;
      wrap.style.height = `${Math.round(viewport.height)}px`;

      const canvas = document.createElement("canvas");
      canvas.width = Math.round(viewport.width * dpr);
      canvas.height = Math.round(viewport.height * dpr);
      canvas.style.width = `${Math.round(viewport.width)}px`;
      canvas.style.height = `${Math.round(viewport.height)}px`;

      const badge = document.createElement("div");
      badge.className = "pdf-page-badge";
      badge.textContent = `${i} / ${numPages}`;

      wrap.appendChild(canvas);
      wrap.appendChild(badge);
      scroll.appendChild(wrap);
      pageWraps.push(wrap);

      const ctx = canvas.getContext("2d");
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      await page.render({ canvasContext: ctx, viewport }).promise;
    }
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
  await renderAllPages();

  let resizeTimer = null;
  const ro = new ResizeObserver(() => {
    if (appState.pdfZoom !== "fit") return;
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (!cancelled) renderAllPages();
    }, 180);
  });
  ro.observe(scroll);

  appState.activeCleanup = () => {
    cancelled = true;
    clearTimeout(resizeTimer);
    ro.disconnect();
    pdfDoc.destroy?.();
  };
}

// =========================================================================
// 5. Excel / CSV Viewer
// =========================================================================

function renderExcelViewer(data, meta) {
  appState.excelSheet = data.activeSheet;
  appState.excelPage = data.page || 0;

  els.subToolbar.classList.remove("hidden");
  els.subToolbar.innerHTML = `
    <div class="subtoolbar-group">
      <input id="excelSearchInput" class="tb-input" style="width:150px;" placeholder="搜索当前表单元格..." value="${escapeHtml(appState.excelSearch)}" />
    </div>
    <div class="subtoolbar-group">
      <button class="tb-btn" id="xlPrevPage" ${data.page <= 0 ? "disabled" : ""}>上一页</button>
      <span class="tb-label">第 ${(data.page || 0) + 1} / ${data.totalPages || 1} 页</span>
      <button class="tb-btn" id="xlNextPage" ${data.page + 1 >= data.totalPages ? "disabled" : ""}>下一页</button>
    </div>
    <div class="subtoolbar-spacer"></div>
    <span class="tb-label">${data.totalRows} 行 × ${data.totalCols} 列</span>
  `;

  const layout = document.createElement("div");
  layout.className = "excel-layout";

  const formulaBar = document.createElement("div");
  formulaBar.className = "excel-formula-bar";
  formulaBar.innerHTML = `
    <span id="xlCellRef" class="excel-cell-ref">A1</span>
    <span id="xlFormulaText" class="excel-formula-text">点击单元格查看完整内容或公式</span>
    <button id="xlCopyCell" class="tb-btn">复制</button>
  `;

  const gridScroll = document.createElement("div");
  gridScroll.className = "excel-grid-scroll";

  // Build merge lookup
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
  table.className = "excel-table";

  const colgroup = document.createElement("colgroup");
  const hdrCol = document.createElement("col");
  hdrCol.style.width = "46px";
  colgroup.appendChild(hdrCol);
  for (const w of data.colWidths || []) {
    const col = document.createElement("col");
    col.style.width = `${w}px`;
    colgroup.appendChild(col);
  }
  table.appendChild(colgroup);

  const thead = document.createElement("thead");
  const headTr = document.createElement("tr");
  const corner = document.createElement("th");
  corner.className = "corner-hdr";
  corner.textContent = "#";
  headTr.appendChild(corner);
  for (const letter of data.colLetters || []) {
    const th = document.createElement("th");
    th.textContent = letter;
    headTr.appendChild(th);
  }
  thead.appendChild(headTr);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  const searchLower = appState.excelSearch.trim().toLowerCase();
  let selectedText = "";
  let selectedTd = null;

  (data.rows || []).forEach((row, rIdx) => {
    const tr = document.createElement("tr");
    const rowHdr = document.createElement("td");
    rowHdr.className = "row-hdr";
    rowHdr.textContent = String(row.rowNumber);
    tr.appendChild(rowHdr);

    (row.cells || []).forEach((cell, cIdx) => {
      const key = `${rIdx},${cIdx}`;
      if (mergeShadow.has(key)) return;
      const td = document.createElement("td");
      const m = mergeStart.get(key);
      if (m) {
        if (m.rowspan > 1) td.rowSpan = m.rowspan;
        if (m.colspan > 1) td.colSpan = m.colspan;
      }
      const txt = cell ? cell.w : "";
      td.textContent = txt;
      if (cell && cell.t === "n") td.classList.add("num-cell");
      if (searchLower && txt.toLowerCase().includes(searchLower)) {
        td.classList.add("search-hit");
      }
      td.addEventListener("click", () => {
        if (selectedTd) selectedTd.classList.remove("selected");
        selectedTd = td;
        td.classList.add("selected");
        const ref = `${data.colLetters[cIdx] || ""}${row.rowNumber}`;
        selectedText = cell?.f ? `${cell.f}  =>  ${txt}` : txt;
        document.getElementById("xlCellRef").textContent = ref;
        document.getElementById("xlFormulaText").textContent = selectedText || "(空)";
      });
      tr.appendChild(td);
    });
    tbody.appendChild(tr);
  });

  table.appendChild(tbody);
  gridScroll.appendChild(table);

  // Sheet Tabs Bar
  const sheetBar = document.createElement("div");
  sheetBar.className = "excel-sheet-bar";
  for (const name of data.sheetNames || []) {
    const tab = document.createElement("button");
    tab.className = "sheet-tab" + (name === data.activeSheet ? " active" : "");
    tab.textContent = name;
    tab.addEventListener("click", () => {
      appState.excelSheet = name;
      appState.excelPage = 0;
      openFile(meta.path, { sheet: name, page: 0 });
    });
    sheetBar.appendChild(tab);
  }

  layout.appendChild(formulaBar);
  layout.appendChild(gridScroll);
  layout.appendChild(sheetBar);
  els.viewerMount.appendChild(layout);

  document.getElementById("xlCopyCell")?.addEventListener("click", () => {
    if (selectedText && navigator.clipboard) {
      navigator.clipboard.writeText(selectedText).catch(() => {});
    }
  });
  document.getElementById("xlPrevPage")?.addEventListener("click", () => {
    openFile(meta.path, { sheet: data.activeSheet, page: Math.max(0, data.page - 1) });
  });
  document.getElementById("xlNextPage")?.addEventListener("click", () => {
    openFile(meta.path, { sheet: data.activeSheet, page: data.page + 1 });
  });
  document.getElementById("excelSearchInput")?.addEventListener("input", (e) => {
    appState.excelSearch = e.target.value;
    const kw = appState.excelSearch.trim().toLowerCase();
    tbody.querySelectorAll("td:not(.row-hdr)").forEach((td) => {
      td.classList.toggle("search-hit", Boolean(kw) && td.textContent.toLowerCase().includes(kw));
    });
  });
}

// =========================================================================
// 6. Markdown Viewer
// =========================================================================

function renderMarkdownViewer(data, meta) {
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

  els.viewerMount.innerHTML = "";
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
  if (window.marked && typeof window.marked.parse === "function") {
    body.innerHTML = window.marked.parse(data.content || "", { gfm: true, breaks: false });
  } else {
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
  if (val) openFile(val, { mode: "auto" });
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

// Boot
async function boot() {
  setDrawerOpen(appState.drawerOpen);
  await Promise.all([refreshFileLists(), pollStateAndWatch()]);
  setInterval(pollStateAndWatch, 1600);
}

boot();

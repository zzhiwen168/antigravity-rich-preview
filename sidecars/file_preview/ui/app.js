(function () {
"use strict";

// Defense-in-depth: refuse to initialize Sidecar UI inside an opaque sandboxed preview iframe BEFORE any DOM/event wiring!
if (window.origin === "null" && window.top !== window) {
  return;
}

const BOOT = window.__RICH_PREVIEW_BOOT__ || { viewMode: "aux", isSidecarEnv: false, version: "1.6.17" };

const els = {
  btnToggleDrawer: document.getElementById("btnToggleDrawer"),
  pathForm: document.getElementById("pathForm"),
  pathInput: document.getElementById("pathInput"),
  fileBadge: document.getElementById("fileBadge"),
  filePicker: document.getElementById("filePicker"),
  btnAutoReload: document.getElementById("btnAutoReload"),
  btnRefresh: document.getElementById("btnRefresh"),
  btnCopyActivePath: document.getElementById("btnCopyActivePath"),
  btnOpenExternal: document.getElementById("btnOpenExternal"),
  btnUpdatePill: document.getElementById("btnUpdatePill"),
  btnSettings: document.getElementById("btnSettings"),
  settingsPopover: document.getElementById("settingsPopover"),
  settingsUsage: document.getElementById("settingsUsage"),
  btnMaxTabsMinus: document.getElementById("btnMaxTabsMinus"),
  btnMaxTabsPlus: document.getElementById("btnMaxTabsPlus"),
  settingMaxTabsVal: document.getElementById("settingMaxTabsVal"),
  settingMaxTabsRange: document.getElementById("settingMaxTabsRange"),
  btnSetLayoutTabs: document.getElementById("btnSetLayoutTabs"),
  btnSetLayoutSplit: document.getElementById("btnSetLayoutSplit"),
  updateCurrentVer: document.getElementById("updateCurrentVer"),
  updateStatusText: document.getElementById("updateStatusText"),
  chkDefaultTrustHtml: document.getElementById("chkDefaultTrustHtml"),
  chkAutoUpdate: document.getElementById("chkAutoUpdate"),
  btnCheckUpdate: document.getElementById("btnCheckUpdate"),
  btnApplyUpdate: document.getElementById("btnApplyUpdate"),
  btnCloseUnpinned: document.getElementById("btnCloseUnpinned"),
  btnCloseSettings: document.getElementById("btnCloseSettings"),
  tabBar: document.getElementById("tabBar"),
  tabList: document.getElementById("tabList"),
  btnLayoutTabs: document.getElementById("btnLayoutTabs"),
  btnLayoutSplit: document.getElementById("btnLayoutSplit"),
  btnTabQuota: document.getElementById("btnTabQuota"),
  noticeBanner: document.getElementById("noticeBanner"),
  fileDrawer: document.getElementById("fileDrawer"),
  drawerSearch: document.getElementById("drawerSearch"),
  filterPills: document.getElementById("filterPills"),
  recentSection: document.getElementById("recentSection"),
  recentList: document.getElementById("recentList"),
  workspaceList: document.getElementById("workspaceList"),
  btnToggleAllFiles: document.getElementById("btnToggleAllFiles"),
  btnRescan: document.getElementById("btnRescan"),
  addRootForm: document.getElementById("addRootForm"),
  addRootInput: document.getElementById("addRootInput"),
  btnRefreshSshHosts: document.getElementById("btnRefreshSshHosts"),
  sshBrowseForm: document.getElementById("sshBrowseForm"),
  sshHostSelect: document.getElementById("sshHostSelect"),
  sshPathInput: document.getElementById("sshPathInput"),
  btnSshBrowse: document.getElementById("btnSshBrowse"),
  btnSshOpenFile: document.getElementById("btnSshOpenFile"),
  sshStatusText: document.getElementById("sshStatusText"),
  sshFileList: document.getElementById("sshFileList"),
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
  panesHost: document.getElementById("panesHost"),
  fileContextMenu: document.getElementById("fileContextMenu"),
  toast: document.getElementById("toast"),
  dropOverlay: document.getElementById("dropOverlay"),
};

const appState = {
  settings: {
    maxOpenTabs: 3,
    layoutMode: "tabs", // "tabs" | "split"
    autoUpdate: true,
    defaultTrustHtmlInteractive: true,
  },
  updateStatus: null,
  tabs: [], // TabSession[]
  activeTabId: null,
  nextTabSeq: 1,
  nextLoadSeq: 0,
  lastSeenSeq: -1,
  autoReload: true,
  drawerOpen: BOOT.viewMode === "sidebar",
  filterCat: "all",
  filterQuery: "",
  showAllFiles: false,
  workspaceRoots: [],
  workspaceFiles: [],
  recentFiles: [],
  sshHosts: [],
  sshActiveHost: "",
  sshResolvedRoot: "",
  sshFiles: [],
  sshHostSeq: 0,
  sshListSeq: 0,
  capabilities: null,
};

function isRemotePathString(p) {
  const s = String(p || "").trim();
  if (!s) return false;
  if (/^(?:ssh|sftp):\/\//i.test(s)) return true;
  if (/^[a-zA-Z][a-zA-Z0-9+.-]*:\/\//.test(s) || /^[A-Za-z]:[\\/]/.test(s)) return false;
  return /^(?:[A-Za-z0-9][A-Za-z0-9._-]{0,63}@)?[A-Za-z0-9][A-Za-z0-9._-]{1,252}:(?:\/|~\/|~)/.test(s);
}

function tabMatchKey(pathStr, isRemoteHint = false, canonicalKeyHint = "") {
  if (canonicalKeyHint) return `ssh:${canonicalKeyHint}`;
  const raw = String(pathStr || "").trim();
  if (isRemoteHint || isRemotePathString(raw)) {
    // Preserve POSIX path & user case; lowercase only the host/scheme portion when possible
    const sshM = raw.match(/^(?:ssh|sftp):\/\/(?:([^@]+)@)?([^/:]+)(?::(\d+))?(\/.*)$/i);
    if (sshM) {
      // Match backend ssh-remote.mjs: distinguish home-relative "/~/" BEFORE decoding "/%7E/" (literal "/~/")!
      const rawUriPath = sshM[4];
      const safeDec = (s) => {
        try {
          return decodeURIComponent(s);
        } catch {
          return s;
        }
      };
      let rp;
      if (rawUriPath === "/~") rp = "~";
      else if (rawUriPath.startsWith("/~/")) rp = `~/${safeDec(rawUriPath.slice(3))}`;
      else rp = safeDec(rawUriPath);
      return `ssh:${sshM[1] || ""}@${sshM[2].toLowerCase()}:${sshM[3] || ""}|${rp}`;
    }
    const scpM = raw.match(/^(?:([^@]+)@)?([^:]+):(\/.*|~\/.*|~)$/);
    if (scpM) {
      return `ssh:${scpM[1] || ""}@${scpM[2].toLowerCase()}:|${scpM[3]}`;
    }
    return `ssh:${raw}`;
  }
  // Local Windows paths are case-insensitive; POSIX paths stay exact
  const isWinLocal = /^[A-Za-z]:[\\/]/.test(raw) || raw.includes("\\");
  return isWinLocal ? `local:${raw.toLowerCase()}` : `local:${raw}`;
}

function tabMatchesTarget(tab, pathStr, isRemoteHint = false, canonicalKeyHint = "") {
  if (!tab) return false;
  const targetKey = tabMatchKey(pathStr, isRemoteHint, canonicalKeyHint);
  if (tabMatchKey(tab.path, tab.isRemote, tab.canonicalKey) === targetKey) return true;
  if (!canonicalKeyHint && tab.canonicalKey) {
    if (tabMatchKey(tab.path, tab.isRemote, "") === targetKey) return true;
  }
  return false;
}

function extractDisplayNameFromPath(filePath) {
  const raw = String(filePath || "").trim();
  const cleanPart = isRemotePathString(raw) ? raw.replace(/^(?:ssh|sftp):\/\/[^/]+/i, "").replace(/^[^:]+:/, "") : raw;
  const rawName = cleanPart.split(/[\\/]/).filter(Boolean).pop() || raw;
  return (
    rawName
      .replace(/^\d{12,15}_[0-9a-f]{6,10}_/i, "")
      .replace(/^[0-9a-f]{14}_/i, "") || rawName
  );
}

let pdfjsLibPromise = null;
let globalNoticeTimer = null;
let toastTimer = null;

function showToast(msg, ms = 2200) {
  clearTimeout(toastTimer);
  if (!els.toast || !msg) return;
  els.toast.textContent = msg;
  els.toast.classList.remove("hidden");
  toastTimer = setTimeout(() => {
    els.toast?.classList.add("hidden");
  }, ms);
}

async function copyTextSafe(text, { allowBackendFallback = true } = {}) {
  const val = String(text || "");
  if (!val) return false;
  try {
    if (navigator.clipboard && typeof navigator.clipboard.writeText === "function") {
      await navigator.clipboard.writeText(val);
      return true;
    }
  } catch {
    // fall back to execCommand below
  }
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
    // fall back to OS backend below
  }
  if (allowBackendFallback && new TextEncoder().encode(val).length <= 1024 * 1024) {
    try {
      const res = await apiPost("/api/clipboard", { text: val });
      if (res?.ok) return true;
    } catch {
      // ignore
    }
  }
  return false;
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

async function openExternalUrlSafe(rawUrl) {
  const safeUrl = parseSafeExternalHttpUrl(rawUrl);
  if (!safeUrl) return false;
  // Prefer OS default browser via authenticated Sidecar backend (deterministic ok/error)
  try {
    const res = await apiPost("/api/open-url", { url: safeUrl });
    if (res?.ok) return true;
  } catch {
    // fall back to window.open below
  }
  // Last-resort browser window.open (note HTML spec returns null under noopener even when popup opens)
  try {
    window.open(safeUrl, "_blank", "noopener,noreferrer");
    return true;
  } catch {
    return false;
  }
}

function computeRelativePath(absPath, relPathHint = "") {
  if (relPathHint && relPathHint !== absPath) return relPathHint;
  const norm = String(absPath || "");
  const normLower = norm.toLowerCase();
  for (const root of appState.workspaceRoots || []) {
    if (!root) continue;
    const r = root.replace(/[\\/]+$/, "");
    const rLower = r.toLowerCase();
    if (normLower.startsWith(rLower + "\\") || normLower.startsWith(rLower + "/")) {
      return norm.slice(r.length + 1);
    }
  }
  return norm.split(/[\\/]/).pop() || norm;
}

async function revealInExplorer(filePath) {
  if (!filePath) return;
  try {
    const res = await apiPost("/api/open-external", { path: filePath });
    if (res.ok) {
      showToast("已在资源管理器中定位文件");
    } else {
      showGlobalNotice(res.error || "定位文件失败", 4000);
    }
  } catch (err) {
    showGlobalNotice(err instanceof Error ? err.message : String(err), 4000);
  }
}

function closeContextMenu() {
  els.fileContextMenu?.classList.add("hidden");
}

function openFileContextMenu(event, target) {
  if (!els.fileContextMenu || !target || !target.path) return;
  event.preventDefault();
  event.stopPropagation();

  const filePath = target.path;
  const isRemote = Boolean(target.isRemote || isRemotePathString(filePath));
  const fileName = target.name || extractDisplayNameFromPath(filePath);
  const relPath = isRemote ? target.relPath || filePath : computeRelativePath(filePath, target.relPath || "");
  const existingTab =
    (target.tabId && appState.tabs.find((t) => t.id === target.tabId)) ||
    appState.tabs.find((t) => tabMatchesTarget(t, filePath, isRemote, target.canonicalKey || "")) ||
    null;

  const menu = els.fileContextMenu;
  menu.innerHTML = `
    <div class="ctx-header" title="${escapeHtml(filePath)}">${isRemote ? "🌐 " : ""}${escapeHtml(fileName)}</div>
    <button class="ctx-item" data-act="open">
      <span class="ctx-ico">👁</span>
      <span class="ctx-lbl">${existingTab ? "切换到此窗口" : "预览文件"}</span>
    </button>
    <button class="ctx-item" data-act="split">
      <span class="ctx-ico">◫</span>
      <span class="ctx-lbl">并排分屏打开</span>
    </button>
    <div class="ctx-sep"></div>
    <button class="ctx-item" data-act="copy-path">
      <span class="ctx-ico">📋</span>
      <span class="ctx-lbl">${isRemote ? "复制远程路径" : "复制绝对路径"}</span>
      <span class="ctx-sub">${isRemote ? "SSH URI" : "Copy Path"}</span>
    </button>
    ${
      isRemote
        ? ""
        : `<button class="ctx-item" data-act="copy-rel">
      <span class="ctx-ico">📄</span>
      <span class="ctx-lbl">复制相对路径</span>
      <span class="ctx-sub">Relative</span>
    </button>`
    }
    <button class="ctx-item" data-act="copy-name">
      <span class="ctx-ico">🏷</span>
      <span class="ctx-lbl">复制文件名</span>
    </button>
    <div class="ctx-sep"></div>
    ${
      isRemote
        ? `<button class="ctx-item" data-act="ssh-refresh">
      <span class="ctx-ico">↻</span>
      <span class="ctx-lbl">从远端重新拉取</span>
      <span class="ctx-sub">SSH Sync</span>
    </button>`
        : `<button class="ctx-item" data-act="explorer">
      <span class="ctx-ico">📂</span>
      <span class="ctx-lbl">在资源管理器中显示</span>
      <span class="ctx-sub">Explorer</span>
    </button>`
    }
    ${
      existingTab
        ? `
      <div class="ctx-sep"></div>
      <button class="ctx-item" data-act="pin">
        <span class="ctx-ico">📌</span>
        <span class="ctx-lbl">${existingTab.pinned ? "取消固定窗口" : "固定此窗口"}</span>
      </button>
      <button class="ctx-item danger" data-act="close">
        <span class="ctx-ico">✕</span>
        <span class="ctx-lbl">关闭此预览窗口</span>
      </button>
    `
        : ""
    }
  `;

  menu.querySelectorAll("[data-act]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const act = btn.dataset.act;
      const canonKey = target.canonicalKey || "";
      closeContextMenu();
      if (act === "open") {
        openFile(filePath, { mode: "auto", canonicalKey: canonKey });
      } else if (act === "ssh-refresh") {
        openFile(filePath, { mode: "auto", forceReload: true, forceRefresh: true, canonicalKey: canonKey });
      } else if (act === "split") {
        await applySettings({ layoutMode: "split" }, true);
        await openFile(filePath, { mode: "auto", canonicalKey: canonKey });
      } else if (act === "copy-path") {
        const ok = await copyTextSafe(filePath);
        showToast(ok ? `已复制${isRemote ? "远程" : "绝对"}路径：${filePath}` : "复制失败");
      } else if (act === "copy-rel") {
        const ok = await copyTextSafe(relPath);
        showToast(ok ? `已复制相对路径：${relPath}` : "复制失败");
      } else if (act === "copy-name") {
        const ok = await copyTextSafe(fileName);
        showToast(ok ? `已复制文件名：${fileName}` : "复制失败");
      } else if (act === "explorer") {
        await revealInExplorer(filePath);
      } else if (act === "pin" && existingTab) {
        togglePinTab(existingTab.id);
      } else if (act === "close" && existingTab) {
        closeTab(existingTab.id);
      }
    });
  });

  menu.classList.remove("hidden");
  const rect = menu.getBoundingClientRect();
  const x = Math.max(6, Math.min(event.clientX, window.innerWidth - rect.width - 8));
  const y = Math.max(6, Math.min(event.clientY, window.innerHeight - rect.height - 8));
  menu.style.left = `${x}px`;
  menu.style.top = `${y}px`;
}

async function rawFetch(url, options = {}) {
  const fn =
    window.sidecar && typeof window.sidecar.fetch === "function"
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

function labelForCategory(cat, ext = "") {
  const e = (ext || "").toLowerCase();
  if (e === ".csv") return "CSV";
  if (e === ".tsv") return "TSV";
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

function delimiterLabel(d) {
  if (d === "\t") return "Tab";
  if (d === ";") return ";";
  if (d === "|") return "|";
  return ",";
}

function getActiveTab() {
  return appState.tabs.find((t) => t.id === appState.activeTabId) || null;
}

function setDrawerOpen(open) {
  appState.drawerOpen = Boolean(open);
  els.fileDrawer.classList.toggle("collapsed", !appState.drawerOpen);
  els.btnToggleDrawer.classList.toggle("active", appState.drawerOpen);
}

function showGlobalNotice(text, autoHideMs = 0) {
  clearTimeout(globalNoticeTimer);
  if (!text) {
    els.noticeBanner.classList.add("hidden");
    els.noticeBanner.innerHTML = "";
    return;
  }
  els.noticeBanner.classList.remove("hidden");
  els.noticeBanner.innerHTML = `<span>${escapeHtml(text)}</span><button class="mini-link" data-role="dismiss-notice">关闭</button>`;
  els.noticeBanner.querySelector("[data-role='dismiss-notice']")?.addEventListener("click", () => {
    showGlobalNotice("");
  });
  if (autoHideMs > 0) {
    globalNoticeTimer = setTimeout(() => showGlobalNotice(""), autoHideMs);
  }
}

function updateHeaderForTab(tab) {
  if (!tab) {
    els.fileBadge.classList.add("hidden");
    els.pathInput.value = "";
    els.btnCopyActivePath.disabled = true;
    els.btnOpenExternal.disabled = true;
    return;
  }
  const cat = tab.meta?.category || categoryFromExt(tab.ext);
  const isRemote = Boolean(tab.isRemote || tab.meta?.isRemote);
  els.pathInput.value = tab.path;
  els.fileBadge.textContent = labelForCategory(cat, tab.ext);
  els.fileBadge.dataset.cat = cat;
  els.fileBadge.classList.remove("hidden");
  els.btnCopyActivePath.disabled = false;
  els.btnCopyActivePath.title = isRemote ? "复制远程 SSH 路径" : "复制当前文件绝对路径";
  els.btnOpenExternal.disabled = isRemote;
  els.btnOpenExternal.title = isRemote
    ? "远程 SSH 文件不支持在本地资源管理器中定位"
    : "在资源管理器中显示 (Show in Explorer)";
}

function renderEngineFooter(caps) {
  if (!caps) return;
  const parts = ["HTML", "docx-preview", "ExcelJS", "CSV极速", "PDF.js", "SSH远程"];
  if (caps.powerpointCom) parts.push("PowerPoint COM");
  if (caps.wordCom) parts.push("Word COM");
  if (caps.libreOfficePath) parts.push("LibreOffice");
  els.engineFooter.textContent = `引擎就绪：${parts.join(" · ")}`;
}

// =========================================================================
// Settings & Multi-Tab / Split-View State Management
// =========================================================================

function syncSettingsUi() {
  const maxTabs = appState.settings.maxOpenTabs;
  const layout = appState.settings.layoutMode;
  const count = appState.tabs.length;

  els.settingMaxTabsVal.textContent = String(maxTabs);
  els.settingMaxTabsRange.value = String(maxTabs);
  els.btnMaxTabsMinus.disabled = maxTabs <= 1;
  els.btnMaxTabsPlus.disabled = maxTabs >= 8;
  els.settingsUsage.textContent = `${count} / ${maxTabs}`;
  els.btnTabQuota.textContent = `${count} / ${maxTabs}`;

  els.btnLayoutTabs.classList.toggle("active", layout === "tabs");
  els.btnLayoutSplit.classList.toggle("active", layout === "split");
  els.btnLayoutSplit.textContent = count > 1 ? `分屏 (${count})` : "分屏";
  els.btnSetLayoutTabs.classList.toggle("active", layout === "tabs");
  els.btnSetLayoutSplit.classList.toggle("active", layout === "split");
  if (els.chkDefaultTrustHtml) {
    els.chkDefaultTrustHtml.checked = appState.settings.defaultTrustHtmlInteractive !== false;
  }
  if (els.chkAutoUpdate) els.chkAutoUpdate.checked = appState.settings.autoUpdate !== false;
  if (els.updateCurrentVer) {
    const ver = appState.updateStatus?.currentVersion || BOOT.version || "1.6.17";
    els.updateCurrentVer.textContent = `v${ver}`;
  }

  els.panesHost.classList.toggle("split-mode", layout === "split" && count > 1);
}

async function applySettings(partial, persist = true) {
  if (partial.maxOpenTabs !== undefined) {
    const n = Number(partial.maxOpenTabs);
    if (Number.isFinite(n)) {
      appState.settings.maxOpenTabs = Math.max(1, Math.min(8, Math.round(n)));
    }
  }
  const prevLayout = appState.settings.layoutMode;
  if (partial.layoutMode === "tabs" || partial.layoutMode === "split") {
    appState.settings.layoutMode = partial.layoutMode;
  }
  if (prevLayout !== appState.settings.layoutMode) {
    for (const t of appState.tabs) {
      if (prevLayout === "split" || t.id === appState.activeTabId) {
        captureAndFlushTab(t);
      }
    }
  }
  if (partial.autoUpdate !== undefined) {
    appState.settings.autoUpdate = Boolean(partial.autoUpdate);
  }
  if (partial.defaultTrustHtmlInteractive !== undefined) {
    appState.settings.defaultTrustHtmlInteractive = Boolean(partial.defaultTrustHtmlInteractive);
  }

  // Immediately enforce lowered tab cap to free memory
  const evictedNames = enforceTabQuota();
  if (evictedNames.length > 0) {
    showGlobalNotice(
      `窗口上限已调整为 ${appState.settings.maxOpenTabs}，已自动关闭 ${evictedNames.length} 个最早窗口释放内存。`,
      4500
    );
  }

  renderTabBar();
  syncSettingsUi();
  if (prevLayout !== appState.settings.layoutMode) {
    requestAnimationFrame(() => {
      for (const t of getVisibleTabs()) {
        try {
          t.restoreViewState?.();
        } catch {
          // ignore
        }
      }
    });
  }

  if (persist) {
    try {
      await apiPost("/api/settings", {
        maxOpenTabs: appState.settings.maxOpenTabs,
        layoutMode: appState.settings.layoutMode,
        autoUpdate: appState.settings.autoUpdate,
        defaultTrustHtmlInteractive: appState.settings.defaultTrustHtmlInteractive,
      });
    } catch {
      // ignore offline persist failure
    }
  }
}

function getVisibleTabs() {
  return appState.settings.layoutMode === "split"
    ? appState.tabs
    : appState.tabs.filter((t) => t.id === appState.activeTabId);
}

function viewStateSignature(vs) {
  if (!vs || typeof vs !== "object") return "";
  const entries = Object.entries(vs)
    .filter(([k, v]) => k !== "updatedAt" && v !== undefined)
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
  return JSON.stringify(entries);
}

function flushTabViewState(tab) {
  if (!tab) return Promise.resolve();
  clearTimeout(tab.viewStateSaveTimer);
  tab.viewStateSaveTimer = null;
  const key = tab.viewStateKey || tab.canonicalKey || tab.path;
  if (!key || !tab.viewState || Object.keys(tab.viewState).length === 0) return Promise.resolve();
  const sig = `${key}|${viewStateSignature(tab.viewState)}`;
  if (sig === tab.lastViewStateFlushSig) return Promise.resolve();
  tab.lastViewStateFlushSig = sig;
  tab.lastViewStateFlushAt = performance.now();
  return apiPost("/api/view-state", {
    action: "save",
    key,
    viewState: { ...tab.viewState },
  }).catch(() => {});
}

function scheduleSaveTabViewState(tab, patch, { immediate = false, fromIframe = false } = {}) {
  if (!tab || !patch || typeof patch !== "object") return;
  const merged = { ...(tab.viewState || {}) };
  for (const [k, v] of Object.entries(patch)) {
    if (v === undefined) continue;
    merged[k] = v;
  }
  if (patch.zoomMode === "fit" && patch.zoom === undefined) {
    delete merged.zoom;
  }
  tab.viewState = merged;
  const key = tab.viewStateKey || tab.canonicalKey || tab.path;
  const sig = `${key}|${viewStateSignature(merged)}`;
  if (sig === tab.lastViewStateFlushSig) return;
  // Never allow an untrusted iframe to bypass minimum flush throttling (prevents disk I/O DoS)
  const allowImmediate =
    Boolean(immediate) &&
    (!fromIframe || tab.lastViewStateFlushAt === 0 || performance.now() - tab.lastViewStateFlushAt >= 350);
  if (allowImmediate) {
    void flushTabViewState(tab);
    return;
  }
  clearTimeout(tab.viewStateSaveTimer);
  const myGen = tab.loadGen;
  tab.viewStateSaveTimer = setTimeout(() => {
    if (tab.loadGen !== myGen || !appState.tabs.includes(tab)) return;
    void flushTabViewState(tab);
  }, 450);
}

function captureAndFlushTab(tab) {
  if (!tab) return Promise.resolve();
  try {
    tab.captureViewState?.();
  } catch {
    // ignore
  }
  return flushTabViewState(tab);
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
    el.closest?.(
      "input, select, #settingsPopover, #fileContextMenu, .file-item, [contenteditable=''], [contenteditable='true'], [contenteditable='plaintext-only']"
    )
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

window.addEventListener(
  "keydown",
  (e) => {
    if (!e || e.defaultPrevented) return;
    if (spacePanState.held && e.key === "Escape") {
      resetSpacePan();
      return;
    }
    if (e.ctrlKey || e.metaKey || e.altKey) return;
    if (e.code === "Space" || e.key === " ") {
      if (spacePanState.targets.size === 0) return;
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
window.addEventListener(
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
window.addEventListener("blur", resetSpacePan);
window.addEventListener("contextmenu", resetSpacePan, true);
document.addEventListener("visibilitychange", () => {
  if (document.hidden) resetSpacePan();
});
document.addEventListener(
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
    window.removeEventListener("pointermove", onMove, true);
    window.removeEventListener("pointerup", stopDrag, true);
    window.removeEventListener("pointercancel", stopDrag, true);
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
    window.addEventListener("pointermove", onMove, true);
    window.addEventListener("pointerup", stopDrag, true);
    window.addEventListener("pointercancel", stopDrag, true);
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

function applySavedViewStateToTab(tab, vs) {
  if (!tab) return;
  tab.viewState = vs && typeof vs === "object" ? { ...vs } : {};
  tab.viewStateHydrated = true;
  if (!vs || typeof vs !== "object") return;
  const st = tab.state;
  if (["fill", "deck", "desktop", "mobile"].includes(vs.htmlMode)) {
    st.htmlViewMode = vs.htmlMode;
  }
  if (vs.zoomMode === "fit") {
    st.htmlZoom = "fit";
    st.pptZoom = "fit";
    st.docxZoom = "fit";
    st.pdfZoom = "fit";
    st.imgZoom = "fit";
    st.excelZoom = 1;
    st.mdZoom = 1;
    st.textZoom = 1;
  } else if (vs.zoom != null && Number.isFinite(Number(vs.zoom))) {
    const z = Number(vs.zoom);
    if (z >= 0.1 && z <= 3) st.htmlZoom = z;
    if (z >= 0.25 && z <= 3) st.pptZoom = z;
    if (z >= 0.3 && z <= 3) st.docxZoom = z;
    if (z >= 0.4 && z <= 3) st.pdfZoom = z;
    if (z >= 0.5 && z <= 2) st.excelZoom = z;
    if (z >= 0.5 && z <= 2.5) {
      st.mdZoom = z;
      st.textZoom = z;
    }
    if (z >= 0.2 && z <= 4) st.imgZoom = z;
  }
  if (Number.isInteger(vs.slideIdx) && vs.slideIdx >= 0) st.pptSlideIdx = vs.slideIdx;
  if (typeof vs.pptShowThumbs === "boolean") st.pptShowThumbs = vs.pptShowThumbs;
  if (typeof vs.pptShowNotes === "boolean") st.pptShowNotes = vs.pptShowNotes;
  if (typeof vs.xlSheet === "string" && vs.xlSheet) st.excelSheet = vs.xlSheet;
  if (Number.isInteger(vs.xlPage) && vs.xlPage >= 0) st.excelPage = vs.xlPage;
  if ([50, 100, 200].includes(vs.xlPageSize)) st.excelPageSize = vs.xlPageSize;
  if (typeof vs.xlHasHeader === "boolean") st.excelHasHeader = vs.xlHasHeader;
  if (typeof vs.xlWrapCells === "boolean") st.excelWrapCells = vs.xlWrapCells;
  if (Number.isInteger(vs.xlSortCol) && vs.xlSortCol >= -1) st.excelSortCol = vs.xlSortCol;
  if (["none", "asc", "desc"].includes(vs.xlSortDir)) st.excelSortDir = vs.xlSortDir;
  if (typeof vs.xlSearch === "string") st.excelSearch = vs.xlSearch;
}

function createTabSession(filePath, mode = "auto") {
  const id = `tab_${appState.nextTabSeq++}`;
  const isRemote = isRemotePathString(filePath);
  const cleanName = extractDisplayNameFromPath(filePath);
  const dotIdx = cleanName.lastIndexOf(".");
  const ext = dotIdx >= 0 ? cleanName.slice(dotIdx).toLowerCase() : "";
  const isDelimited = ext === ".csv" || ext === ".tsv";

  const paneEl = document.createElement("section");
  paneEl.className = "preview-pane";
  paneEl.dataset.tabId = id;

  const headerEl = document.createElement("div");
  headerEl.className = "pane-header";

  const toolbarEl = document.createElement("div");
  toolbarEl.className = "pane-toolbar hidden";

  const noticeEl = document.createElement("div");
  noticeEl.className = "pane-notice hidden";

  const mountEl = document.createElement("div");
  mountEl.className = "pane-mount";

  const loadingEl = document.createElement("div");
  loadingEl.className = "pane-loading hidden";
  loadingEl.innerHTML = `<div class="spinner"></div><div class="loading-text" data-role="loading-msg">正在渲染文件...</div>`;

  paneEl.appendChild(headerEl);
  paneEl.appendChild(toolbarEl);
  paneEl.appendChild(noticeEl);
  paneEl.appendChild(mountEl);
  paneEl.appendChild(loadingEl);

  paneEl.addEventListener("mousedown", () => {
    if (appState.activeTabId !== id) {
      activateTab(id);
    }
  });

  const tab = {
    id,
    path: filePath,
    canonicalKey: "",
    name: cleanName,
    ext,
    isRemote,
    mode,
    mtimeMs: 0,
    meta: null,
    data: null,
    pinned: false,
    lastUsedAt: Date.now(),
    loadGen: 0,
    lastReqSeq: 0,
    lastCommittedReqSeq: 0,
    cleanup: null,
    viewStateKey: "",
    viewState: {},
    viewStateHydrated: false,
    viewStateSaveTimer: null,
    lastViewStateFlushAt: 0,
    lastViewStateFlushSig: "",
    captureViewState: null,
    restoreViewState: null,
    applyWheelZoom: null,
    applySpacePan: null,
    paneEl,
    headerEl,
    toolbarEl,
    noticeEl,
    mountEl,
    loadingEl,
    state: {
      htmlViewMode: "fill",
      htmlZoom: "fit",
      // Remote SSH HTML defaults to scriptless zero-network sandbox; local HTML follows defaultTrustHtmlInteractive (default true)
      htmlAllowScripts: !isRemote && appState.settings.defaultTrustHtmlInteractive !== false,
      remoteJsOptInKey: null,
      pptSlideIdx: 0,
      pptZoom: "fit",
      pptShowThumbs: BOOT.viewMode === "sidebar",
      pptShowNotes: false,
      pptImageCache: new Map(),
      docxZoom: "fit",
      pdfZoom: "fit",
      excelSheet: null,
      excelPage: 0,
      excelPageSize: 50,
      excelWrapCells: false,
      excelHasHeader: isDelimited,
      excelSortCol: -1,
      excelSortDir: "none",
      excelDelimiter: "auto",
      excelSearch: "",
      excelZoom: 1,
      excelCustomWidths: new Map(),
      mdShowSource: false,
      mdZoom: 1,
      textZoom: 1,
      svgShowSource: false,
      imgZoom: "fit",
      imgChecker: true,
    },
  };

  renderPaneHeader(tab);
  els.panesHost.appendChild(paneEl);
  return tab;
}

function renderPaneHeader(tab) {
  const cat = tab.meta?.category || categoryFromExt(tab.ext);
  const isRemote = Boolean(tab.isRemote || tab.meta?.isRemote);
  const remoteHost = tab.meta?.remote?.host || "";
  tab.headerEl.innerHTML = `
    <div class="pane-header-left">
      <span class="file-badge" data-cat="${escapeHtml(cat)}">${escapeHtml(labelForCategory(cat, tab.ext))}</span>
      ${isRemote ? `<span class="ssh-tag" title="远程 SSH 文件${remoteHost ? ` (${escapeHtml(remoteHost)})` : ""}">SSH${remoteHost ? `·${escapeHtml(remoteHost)}` : ""}</span>` : ""}
      <span class="pane-header-title" title="${escapeHtml(tab.path)}">${escapeHtml(tab.name)}</span>
    </div>
    <div class="pane-header-actions">
      <button class="tab-pin-btn ${tab.pinned ? "pinned" : ""}" data-role="pane-pin" title="${tab.pinned ? "取消固定" : "固定窗口（不被自动淘汰）"}">📌</button>
      <button class="tab-close-btn" data-role="pane-refresh" title="${isRemote ? "从远端服务器重新拉取并刷新" : "刷新此窗口"}">↻</button>
      <button class="tab-close-btn" data-role="pane-close" title="关闭此窗口">✕</button>
    </div>
  `;
  tab.headerEl.querySelector("[data-role='pane-pin']")?.addEventListener("click", (e) => {
    e.stopPropagation();
    togglePinTab(tab.id);
  });
  tab.headerEl.querySelector("[data-role='pane-refresh']")?.addEventListener("click", (e) => {
    e.stopPropagation();
    loadTabContent(tab, { mode: tab.mode, forceRefresh: isRemote });
  });
  tab.headerEl.querySelector("[data-role='pane-close']")?.addEventListener("click", (e) => {
    e.stopPropagation();
    closeTab(tab.id);
  });
  tab.headerEl.oncontextmenu = (e) => {
    openFileContextMenu(e, { path: tab.path, name: tab.name, tabId: tab.id, isRemote });
  };
}

function clearPaneViewer(tab) {
  tab.captureViewState = null;
  tab.restoreViewState = null;
  tab.applyWheelZoom = null;
  tab.applySpacePan = null;
  if (typeof tab.cleanup === "function") {
    try {
      tab.cleanup();
    } catch {
      // ignore
    }
    tab.cleanup = null;
  }
  // Explicitly clear any iframe srcdoc to release renderer memory immediately
  tab.mountEl.querySelectorAll("iframe").forEach((fr) => {
    try {
      fr.srcdoc = "";
      fr.src = "about:blank";
    } catch {
      // ignore
    }
  });
  tab.mountEl.innerHTML = "";
}

function destroyTab(tab) {
  void captureAndFlushTab(tab);
  clearTimeout(tab.viewStateSaveTimer);
  tab.viewStateSaveTimer = null;
  tab.loadGen++;
  clearPaneViewer(tab);
  tab.state.pptImageCache.clear();
  tab.paneEl.remove();
}

function setPaneLoading(tab, show, msg = "正在加载预览...") {
  if (show) {
    const lbl = tab.loadingEl.querySelector("[data-role='loading-msg']");
    if (lbl) lbl.textContent = msg;
    tab.loadingEl.classList.remove("hidden");
  } else {
    tab.loadingEl.classList.add("hidden");
  }
}

function setPaneNotice(tab, text) {
  if (!text) {
    tab.noticeEl.classList.add("hidden");
    tab.noticeEl.innerHTML = "";
    return;
  }
  tab.noticeEl.classList.remove("hidden");
  tab.noticeEl.innerHTML = `<span>${escapeHtml(text)}</span><button class="mini-link" data-role="dismiss">关闭</button>`;
  tab.noticeEl.querySelector("[data-role='dismiss']")?.addEventListener("click", () => setPaneNotice(tab, ""));
}

function showPaneError(tab, msg) {
  clearPaneViewer(tab);
  tab.toolbarEl.classList.add("hidden");
  const isRemote = Boolean(tab.isRemote || isRemotePathString(tab.path));
  tab.mountEl.innerHTML = `
    <div class="pane-error">
      <div class="error-card">
        <div class="error-title">无法渲染该文件</div>
        <pre class="error-msg">${escapeHtml(msg || "未知错误")}</pre>
        <div class="error-actions">
          <button class="primary-btn" data-role="retry">重试</button>
          ${
            isRemote
              ? `<button class="secondary-btn" data-role="copy-remote">复制远程路径</button>`
              : `<button class="secondary-btn" data-role="reveal">在文件管理器中定位</button>`
          }
        </div>
      </div>
    </div>
  `;
  tab.mountEl.querySelector("[data-role='retry']")?.addEventListener("click", () => {
    loadTabContent(tab, { mode: tab.mode, forceRefresh: isRemote });
  });
  tab.mountEl.querySelector("[data-role='reveal']")?.addEventListener("click", () => {
    void revealInExplorer(tab.path);
  });
  tab.mountEl.querySelector("[data-role='copy-remote']")?.addEventListener("click", async () => {
    const ok = await copyTextSafe(tab.path);
    showToast(ok ? `已复制远程路径：${tab.path}` : "复制失败");
  });
}

function enforceTabQuota(excludeId = null) {
  const maxTabs = appState.settings.maxOpenTabs;
  const evicted = [];
  while (appState.tabs.length > maxTabs) {
    let victimIdx = -1;
    let oldestTs = Infinity;
    for (let i = 0; i < appState.tabs.length; i++) {
      const t = appState.tabs[i];
      if (t.id === excludeId) continue;
      if (!t.pinned && t.lastUsedAt < oldestTs) {
        oldestTs = t.lastUsedAt;
        victimIdx = i;
      }
    }
    if (victimIdx === -1) {
      for (let i = 0; i < appState.tabs.length; i++) {
        const t = appState.tabs[i];
        if (t.id === excludeId) continue;
        if (t.lastUsedAt < oldestTs) {
          oldestTs = t.lastUsedAt;
          victimIdx = i;
        }
      }
    }
    if (victimIdx < 0) break;
    const [victim] = appState.tabs.splice(victimIdx, 1);
    if (victim) {
      evicted.push(victim.name);
      destroyTab(victim);
      if (appState.activeTabId === victim.id) {
        appState.activeTabId = null;
      }
    }
  }
  if (!appState.activeTabId && appState.tabs.length > 0) {
    const mostRecent = [...appState.tabs].sort((a, b) => b.lastUsedAt - a.lastUsedAt)[0];
    activateTab(mostRecent.id);
  }
  updateStageVisibility();
  return evicted;
}

function updateStageVisibility() {
  const hasTabs = appState.tabs.length > 0;
  els.tabBar.classList.toggle("hidden", !hasTabs);
  els.emptyState.classList.toggle("hidden", hasTabs);
  els.errorView.classList.add("hidden");
  els.panesHost.classList.toggle("hidden", !hasTabs);
  if (!hasTabs) {
    updateHeaderForTab(null);
  }
  syncSettingsUi();
}

function activateTab(tabId) {
  const tab = appState.tabs.find((t) => t.id === tabId);
  if (!tab) return;
  const prevTab = getActiveTab();
  const isSwitch = Boolean(prevTab && prevTab.id !== tab.id);
  if (isSwitch) {
    void captureAndFlushTab(prevTab);
  }
  appState.activeTabId = tab.id;
  tab.lastUsedAt = Date.now();
  for (const t of appState.tabs) {
    t.paneEl.classList.toggle("active", t.id === tab.id);
  }
  updateHeaderForTab(tab);
  renderTabBar();
  renderFileLists();
  updateStageVisibility();
  if (isSwitch) {
    requestAnimationFrame(() => {
      if (appState.activeTabId !== tab.id && appState.settings.layoutMode !== "split") return;
      try {
        tab.restoreViewState?.();
      } catch {
        // ignore
      }
    });
  }
}

function togglePinTab(tabId) {
  const tab = appState.tabs.find((t) => t.id === tabId);
  if (!tab) return;
  tab.pinned = !tab.pinned;
  renderPaneHeader(tab);
  renderTabBar();
}

function closeTab(tabId) {
  const idx = appState.tabs.findIndex((t) => t.id === tabId);
  if (idx < 0) return;
  const [removed] = appState.tabs.splice(idx, 1);
  destroyTab(removed);

  if (appState.activeTabId === tabId) {
    appState.activeTabId = null;
    if (appState.tabs.length > 0) {
      const next = [...appState.tabs].sort((a, b) => b.lastUsedAt - a.lastUsedAt)[0];
      activateTab(next.id);
    }
  }
  renderTabBar();
  renderFileLists();
  updateStageVisibility();
}

function closeAllUnpinnedTabs() {
  const toClose = appState.tabs.filter((t) => !t.pinned).map((t) => t.id);
  for (const id of toClose) closeTab(id);
}

function renderTabBar() {
  els.tabList.innerHTML = "";
  for (const tab of appState.tabs) {
    const cat = tab.meta?.category || categoryFromExt(tab.ext);
    const isRemote = Boolean(tab.isRemote || tab.meta?.isRemote);
    const item = document.createElement("div");
    item.className = "tab-item" + (tab.id === appState.activeTabId ? " active" : "");
    item.title = tab.path;
    item.innerHTML = `
      <span class="file-badge" data-cat="${escapeHtml(cat)}">${escapeHtml(labelForCategory(cat, tab.ext))}</span>
      ${isRemote ? `<span class="ssh-tag">SSH</span>` : ""}
      <span class="tab-item-name">${escapeHtml(tab.name)}</span>
      <button class="tab-pin-btn ${tab.pinned ? "pinned" : ""}" data-role="pin" title="${tab.pinned ? "取消固定" : "固定此窗口"}">📌</button>
      <button class="tab-close-btn" data-role="close" title="关闭">✕</button>
    `;
    item.addEventListener("click", (e) => {
      if (e.target.closest("[data-role='pin']")) {
        e.stopPropagation();
        togglePinTab(tab.id);
        return;
      }
      if (e.target.closest("[data-role='close']")) {
        e.stopPropagation();
        closeTab(tab.id);
        return;
      }
      activateTab(tab.id);
    });
    item.addEventListener("contextmenu", (e) => {
      openFileContextMenu(e, { path: tab.path, name: tab.name, tabId: tab.id, isRemote });
    });
    els.tabList.appendChild(item);
  }
  syncSettingsUi();
}

// =========================================================================
// File Drawer & Workspace Lists
// =========================================================================

function buildFileItemButton(item, subtitle) {
  const itemPath = item.path || item.displayUri || "";
  const cat = item.category || categoryFromExt(item.ext);
  const isRemote = Boolean(item.isRemote || item.remote || isRemotePathString(itemPath));
  const itemCanon = item.canonicalKey || item.remote?.canonicalKey || "";
  const activeTab = getActiveTab();
  const isOpen = appState.tabs.some((t) => tabMatchesTarget(t, itemPath, isRemote, itemCanon));
  const row = document.createElement("div");
  row.className = "file-item";
  row.setAttribute("role", "button");
  row.tabIndex = 0;
  if (activeTab && tabMatchesTarget(activeTab, itemPath, isRemote, itemCanon)) {
    row.classList.add("active");
  }
  row.title = isRemote
    ? `${itemPath}\n（右键：复制远程路径 / 重新拉取 / 分屏打开）`
    : `${itemPath}\n（右键：复制路径 / 在资源管理器中显示 / 分屏打开）`;
  row.innerHTML = `
    <span class="file-badge" data-cat="${escapeHtml(cat)}">${escapeHtml(labelForCategory(cat, item.ext))}</span>
    <span class="file-item-meta">
      <span class="file-item-name">${isRemote ? `<span class="ssh-tag">SSH</span> ` : ""}${isOpen ? "● " : ""}${escapeHtml(item.name)}</span>
      <span class="file-item-sub">${escapeHtml(subtitle || itemPath)}</span>
    </span>
    <span class="file-item-actions">
      <button type="button" class="file-act-btn" data-act="copy" title="${isRemote ? "复制远程路径" : "复制绝对路径"}">📋</button>
      ${
        isRemote
          ? `<button type="button" class="file-act-btn" data-act="ssh-refresh" title="从远端重新拉取">↻</button>`
          : `<button type="button" class="file-act-btn" data-act="explorer" title="在资源管理器中显示">📂</button>`
      }
    </span>
  `;
  row.addEventListener("click", async (e) => {
    const actBtn = e.target.closest("[data-act]");
    if (actBtn) {
      e.stopPropagation();
      if (actBtn.dataset.act === "copy") {
        const ok = await copyTextSafe(itemPath);
        showToast(ok ? `已复制${isRemote ? "远程" : "绝对"}路径：${itemPath}` : "复制失败");
      } else if (actBtn.dataset.act === "explorer") {
        await revealInExplorer(itemPath);
      } else if (actBtn.dataset.act === "ssh-refresh") {
        openFile(itemPath, {
          mode: "auto",
          forceReload: true,
          forceRefresh: true,
          explicitUserPath: true,
          canonicalKey: itemCanon,
        });
      }
      return;
    }
    openFile(itemPath, { mode: "auto", explicitUserPath: isRemote, canonicalKey: itemCanon });
    if (window.innerWidth <= 760) setDrawerOpen(false);
  });
  row.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      openFile(itemPath, { mode: "auto", explicitUserPath: isRemote, canonicalKey: itemCanon });
    }
  });
  row.addEventListener("contextmenu", (e) => {
    openFileContextMenu(e, {
      path: itemPath,
      name: item.name,
      relPath: item.relPath || "",
      canonicalKey: item.canonicalKey || item.remote?.canonicalKey || "",
      isRemote,
    });
  });
  return row;
}

function renderFileLists() {
  const q = appState.filterQuery.trim().toLowerCase();
  const cat = appState.filterCat;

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

  els.emptyRecentList.innerHTML = "";
  if (appState.recentFiles.length > 0) {
    els.emptyRecentWrap.classList.remove("hidden");
    for (const r of appState.recentFiles.slice(0, 5)) {
      els.emptyRecentList.appendChild(buildFileItemButton(r, r.path));
    }
  } else {
    els.emptyRecentWrap.classList.add("hidden");
  }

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

  renderSshFileList();
}

function renderSshFileList() {
  if (!els.sshFileList) return;
  const q = appState.filterQuery.trim().toLowerCase();
  const cat = appState.filterCat;
  els.sshFileList.innerHTML = "";
  if (!appState.sshFiles || appState.sshFiles.length === 0) return;

  const filtered = appState.sshFiles.filter((f) => {
    if (cat !== "all" && f.category !== cat) return false;
    if (q && !f.name.toLowerCase().includes(q) && !(f.relPath || "").toLowerCase().includes(q)) {
      return false;
    }
    return true;
  });

  if (filtered.length === 0) {
    const note = document.createElement("div");
    note.className = "drawer-empty-note";
    note.textContent = "该筛选条件下远端目录暂无匹配文件。";
    els.sshFileList.appendChild(note);
    return;
  }

  for (const f of filtered.slice(0, 150)) {
    const sub = `${f.relPath || f.remotePath}${f.size ? ` · ${formatBytes(f.size)}` : ""}`;
    els.sshFileList.appendChild(buildFileItemButton(f, sub));
  }
}

function resetSshDrawerResults(statusMsg = "") {
  appState.sshListSeq++;
  appState.sshFiles = [];
  appState.sshResolvedRoot = "";
  renderSshFileList();
  if (els.btnSshBrowse) els.btnSshBrowse.disabled = false;
  if (els.sshStatusText) {
    if (statusMsg) {
      els.sshStatusText.textContent = statusMsg;
      els.sshStatusText.classList.remove("hidden");
    } else {
      els.sshStatusText.textContent = "";
      els.sshStatusText.classList.add("hidden");
    }
  }
}

async function refreshSshHosts() {
  if (!els.sshHostSelect) return;
  const seq = ++appState.sshHostSeq;
  try {
    const res = await apiGet("/api/ssh/hosts");
    if (seq !== appState.sshHostSeq || !res.ok) return;
    // Capture current user selection AFTER async response arrives so in-flight user changes are preserved!
    const currentSelect = els.sshHostSelect.value || appState.sshActiveHost;
    appState.sshHosts = Array.isArray(res.hosts) ? res.hosts : [];
    els.sshHostSelect.innerHTML = "";
    if (appState.sshHosts.length === 0) {
      const opt = document.createElement("option");
      opt.value = "";
      opt.textContent = "未在 ~/.ssh/config 检测到主机";
      els.sshHostSelect.appendChild(opt);
      const changed = appState.sshActiveHost !== "";
      appState.sshActiveHost = "";
      if (changed) resetSshDrawerResults();
      return;
    }
    for (const h of appState.sshHosts) {
      const opt = document.createElement("option");
      opt.value = h.alias;
      opt.textContent = h.hostName ? `${h.alias} (${h.hostName})` : h.alias;
      els.sshHostSelect.appendChild(opt);
    }
    if (currentSelect && appState.sshHosts.some((h) => h.alias === currentSelect)) {
      els.sshHostSelect.value = currentSelect;
    } else {
      els.sshHostSelect.value = appState.sshHosts[0].alias;
    }
    const nextHost = els.sshHostSelect.value;
    const hostChanged = appState.sshActiveHost && appState.sshActiveHost !== nextHost;
    appState.sshActiveHost = nextHost;
    if (hostChanged) {
      resetSshDrawerResults();
    }
  } catch {
    // ignore
  }
}

function resolveSshDrawerTarget() {
  const host = (els.sshHostSelect?.value || "").trim();
  const rawPath = (els.sshPathInput?.value || "~").trim() || "~";
  return { host, rawPath, isFullRemote: isRemotePathString(rawPath) };
}

function openSshFileDirect() {
  if (!els.sshStatusText) return;
  const { host, rawPath, isFullRemote } = resolveSshDrawerTarget();
  if (!host && !isFullRemote) {
    els.sshStatusText.textContent = "请先在 ~/.ssh/config 配置主机别名后点击「刷新主机」。";
    els.sshStatusText.classList.remove("hidden");
    return;
  }
  const targetUri = isFullRemote ? rawPath : `${host}:${rawPath}`;
  openFile(targetUri, { mode: "auto" });
  if (window.innerWidth <= 760) setDrawerOpen(false);
}

async function browseSshRemote() {
  if (!els.sshStatusText || !els.sshPathInput) return;
  const { host, rawPath, isFullRemote } = resolveSshDrawerTarget();
  if (!host && !isFullRemote) {
    els.sshStatusText.textContent = "请先在 ~/.ssh/config 配置主机别名后点击「刷新主机」。";
    els.sshStatusText.classList.remove("hidden");
    return;
  }

  const seq = ++appState.sshListSeq;
  const reqTargetKey = `${host}|${rawPath}`;
  const isCurrentTarget = () => {
    if (seq !== appState.sshListSeq) return false;
    const cur = resolveSshDrawerTarget();
    return `${cur.host}|${cur.rawPath}` === reqTargetKey;
  };
  els.btnSshBrowse.disabled = true;
  els.sshStatusText.textContent = `正在连接 ${host || "远端服务器"} 扫描目录...`;
  els.sshStatusText.classList.remove("hidden");
  try {
    const res = await apiPost("/api/ssh/list", {
      ...(isFullRemote ? { path: rawPath } : { host, path: rawPath }),
      includeAll: appState.showAllFiles,
    });
    if (!isCurrentTarget()) return;
    if (!res.ok) {
      appState.sshFiles = [];
      renderSshFileList();
      els.sshStatusText.textContent = res.error || "连接远端失败";
      return;
    }
    appState.sshActiveHost = res.host || host;
    appState.sshResolvedRoot = res.resolvedRoot || rawPath;
    appState.sshFiles = Array.isArray(res.files) ? res.files : [];
    renderSshFileList();
    els.sshStatusText.textContent =
      appState.sshFiles.length > 0
        ? `${appState.sshActiveHost}:${appState.sshResolvedRoot}（找到 ${appState.sshFiles.length} 个文件${res.truncated ? "，已截断" : ""}）`
        : `${appState.sshActiveHost}:${appState.sshResolvedRoot}（暂无可预览文件，可点击上方「全部文件」）`;
  } catch (err) {
    if (!isCurrentTarget()) return;
    appState.sshFiles = [];
    renderSshFileList();
    els.sshStatusText.textContent = err instanceof Error ? err.message : String(err);
  } finally {
    if (seq === appState.sshListSeq) els.btnSshBrowse.disabled = false;
  }
}

async function discoverWorkspaces() {
  const roots = [];
  try {
    if (window.sidecar && typeof window.sidecar.getWorkspaceUris === "function") {
      // Never hang forever if Antigravity host has not pushed initial workspace-change yet
      const uris = await Promise.race([
        window.sidecar.getWorkspaceUris(),
        new Promise((resolve) => setTimeout(() => resolve([]), 400)),
      ]);
      if (Array.isArray(uris)) {
        for (const u of uris) {
          if (typeof u === "string") roots.push(u);
          else if (u && typeof u.uri === "string") roots.push(u.uri);
          else if (u && typeof u.path === "string") roots.push(u.path);
        }
      }
    }
  } catch {
    // ignore
  }
  return roots;
}

async function refreshFileLists(extraRoots = []) {
  try {
    const discovered = await discoverWorkspaces();
    const combinedRoots = [...extraRoots, ...discovered, ...appState.workspaceRoots].filter(Boolean);
    const res = await apiPost("/api/files", {
      roots: combinedRoots.length > 0 ? combinedRoots : undefined,
      includeCode: appState.showAllFiles,
      includeAll: appState.showAllFiles,
    });
    if (res.ok) {
      appState.workspaceRoots = res.workspaceRoots || [];
      appState.workspaceFiles = res.files || [];
      appState.recentFiles = res.recentFiles || [];
      renderFileLists();
    }
  } catch {
    // ignore
  }
}

async function ensurePdfJs() {
  if (window.pdfjsLib && typeof window.pdfjsLib.getDocument === "function") {
    return window.pdfjsLib;
  }
  if (pdfjsLibPromise) return pdfjsLibPromise;
  pdfjsLibPromise = new Promise((resolve, reject) => {
    const script = document.createElement("script");
    script.src = `/vendor/pdf-bundle.js?v=${encodeURIComponent(BOOT.version || "1.6.17")}`;
    script.onload = () => {
      if (window.pdfjsLib && typeof window.pdfjsLib.getDocument === "function") {
        resolve(window.pdfjsLib);
      } else {
        pdfjsLibPromise = null;
        reject(new Error("PDF.js 离线引擎未能正确初始化。"));
      }
    };
    script.onerror = () => {
      pdfjsLibPromise = null;
      reject(new Error("无法加载离线 PDF.js 渲染包（/vendor/pdf-bundle.js）。"));
    };
    document.head.appendChild(script);
  });
  return pdfjsLibPromise;
}

// =========================================================================
// Main Multi-Tab File Opener & Dispatcher
// =========================================================================

function remoteHtmlDocKey(pathStr, canonicalKey = "") {
  const c = String(canonicalKey || "").trim();
  const p = String(pathStr || "").trim();
  return c ? `canon:${c}` : p ? `path:${p}` : "";
}

async function openFile(filePath, opts = {}) {
  const target = (filePath || "").trim();
  if (!target) return false;
  const isTargetRemote = isRemotePathString(target);
  const existing = appState.tabs.find((t) => tabMatchesTarget(t, target, isTargetRemote, opts.canonicalKey || ""));
  if (existing) {
    activateTab(existing.id);
    if (opts.forceReload || opts.forceRefresh || opts.initialHash || (opts.mode && opts.mode !== existing.mode)) {
      return loadTabContent(existing, opts);
    }
    if (existing.lastLoadPromise) {
      return existing.lastLoadPromise;
    }
    return Boolean(existing.lastLoadOk);
  }

  const tab = createTabSession(target, opts.mode || "auto");
  appState.tabs.push(tab);
  const evicted = enforceTabQuota(tab.id);
  if (evicted.length > 0) {
    showGlobalNotice(
      `已达同时预览上限 (${appState.settings.maxOpenTabs})，已自动关闭「${evicted.join("、")}」释放内存（点击右上角 ⚙️ 可调上限）。`,
      5000
    );
  }
  activateTab(tab.id);
  return loadTabContent(tab, opts);
}

async function loadTabContent(tab, opts = {}) {
  const myGen = ++tab.loadGen;
  const reqSeq = ++appState.nextLoadSeq;
  tab.lastReqSeq = reqSeq;
  tab.lastLoadOk = false;
  let targetTab = tab;
  let renderGen = myGen;
  const run = (async () => {
    const mode = opts.mode || tab.mode || "auto";
    const isRefresh = Boolean(tab.data);
    const ext = tab.ext;
    const isHeavyOffice =
      [".pptx", ".ppt", ".doc", ".rtf"].includes(ext) || (ext === ".docx" && mode === "office");

    if (!opts.silent) {
      setPaneLoading(
        tab,
        true,
        tab.isRemote
          ? opts.forceRefresh
            ? "正在通过 SSH 从远端重新拉取最新文件..."
            : "正在通过 SSH 拉取远端文件并本地渲染..."
          : isHeavyOffice
          ? "正在渲染 Office 文档（首次转换会自动缓存）..."
          : "正在加载预览..."
      );
    }

    try {
      if (isRefresh) {
        await captureAndFlushTab(tab);
      }
      const res = await apiPost("/api/preview", {
        path: tab.path,
        mode,
        forceRefresh: Boolean(opts.forceRefresh),
        sheet: opts.sheet ?? tab.state.excelSheet ?? undefined,
        page: opts.page ?? tab.state.excelPage ?? 0,
        pageSize: opts.pageSize ?? tab.state.excelPageSize ?? 50,
        hasHeader: opts.hasHeader ?? tab.state.excelHasHeader,
        search: opts.search ?? (tab.state.excelSearch || undefined),
        sortCol: opts.sortCol ?? tab.state.excelSortCol,
        sortDir: opts.sortDir ?? tab.state.excelSortDir,
        delimiter: opts.delimiter ?? tab.state.excelDelimiter,
        inlineScripts: tab.isRemote
          ? Boolean(
              tab.state.htmlAllowScripts &&
                remoteHtmlDocKey(tab.path, tab.canonicalKey) &&
                tab.state.remoteJsOptInKey === remoteHtmlDocKey(tab.path, tab.canonicalKey)
            )
          : Boolean(tab.state.htmlAllowScripts),
        explicitUserPath: Boolean(opts.explicitUserPath),
        recordRecent: opts.silent ? false : true,
        ...(opts.initialHash ? { initialHash: opts.initialHash } : {}),
      });

      if (myGen !== tab.loadGen || !appState.tabs.includes(tab)) return false;

      if (!res.ok) {
        setPaneLoading(tab, false);
        showPaneError(tab, res.error || "预览失败");
        return false;
      }

      const resolvedIsRemote = Boolean(res.meta.isRemote || isRemotePathString(res.meta.path));
      const resolvedCanonKey = res.meta.remote?.canonicalKey || "";
      const canonKey = tabMatchKey(res.meta.path, resolvedIsRemote, resolvedCanonKey);

      // Deterministic canonical deduplication with cross-tab latest-request arbitration:
      const owner = appState.tabs.find(
        (t) => t.id !== tab.id && tabMatchKey(t.path, t.isRemote, t.canonicalKey) === canonKey
      );
      if (owner) {
        const aliasWasActive = appState.activeTabId === tab.id;
        const aliasIdx = appState.tabs.indexOf(tab);
        if (aliasIdx >= 0) appState.tabs.splice(aliasIdx, 1);
        if (tab.pinned) owner.pinned = true;
        destroyTab(tab);
        if (aliasWasActive) appState.activeTabId = owner.id;
        enforceTabQuota(owner.id);
        updateStageVisibility();
        // If the stable owner already has a NEWER request committed or in flight, never overwrite it!
        if (owner.lastCommittedReqSeq > reqSeq || owner.lastReqSeq > reqSeq) {
          renderTabBar();
          if (appState.activeTabId === owner.id) updateHeaderForTab(owner);
          if (owner.lastLoadPromise && owner.lastLoadPromise !== run) {
            return await owner.lastLoadPromise;
          }
          return Boolean(owner.lastLoadOk);
        }
        targetTab = owner;
        renderGen = ++owner.loadGen;
        owner.lastReqSeq = reqSeq;
        owner.lastLoadOk = false;
        owner.lastLoadPromise = run;
      }

      if (targetTab.lastCommittedReqSeq > reqSeq) {
        return false;
      }
      targetTab.lastCommittedReqSeq = reqSeq;
      const prevRemoteDocKey = remoteHtmlDocKey(targetTab.path, targetTab.canonicalKey);
      const nextRemoteDocKey = remoteHtmlDocKey(res.meta.path, resolvedCanonKey);
      targetTab.path = res.meta.path;
      targetTab.canonicalKey = resolvedCanonKey;
      targetTab.name = res.meta.name;
      targetTab.ext = res.meta.ext;
      if (
        (!targetTab.isRemote && resolvedIsRemote) ||
        (resolvedIsRemote && prevRemoteDocKey && nextRemoteDocKey && prevRemoteDocKey !== nextRemoteDocKey)
      ) {
        // Newly resolved or switched remote HTML never inherits local or prior-document script opt-in
        targetTab.state.htmlAllowScripts = false;
        targetTab.state.remoteJsOptInKey = null;
      }
      targetTab.isRemote = resolvedIsRemote;
      targetTab.mode = mode;
      targetTab.mtimeMs = res.meta.mtimeMs;
      targetTab.meta = res.meta;
      targetTab.data = res.data;
      targetTab.viewStateKey = res.meta.viewStateKey || resolvedCanonKey || res.meta.path || targetTab.path;
      if (!targetTab.viewStateHydrated) {
        applySavedViewStateToTab(targetTab, res.meta.viewState || null);
      }
      if (typeof opts.initialHash === "string" && /^#[^\s\u0000-\u001f\u007f]{1,240}$/.test(opts.initialHash)) {
        const {
          scrollY: _sy,
          scrollX: _sx,
          ratioY: _ry,
          outerScrollTop: _ot,
          outerScrollLeft: _ol,
          ...layoutPrefs
        } = targetTab.viewState || {};
        targetTab.viewState = { ...layoutPrefs, hash: opts.initialHash };
      }

      if (res.meta.capabilities) {
        appState.capabilities = res.meta.capabilities;
        renderEngineFooter(res.meta.capabilities);
      }

      renderPaneHeader(targetTab);
      renderTabBar();
      if (appState.activeTabId === targetTab.id) updateHeaderForTab(targetTab);
      const remoteJsActive = Boolean(
        targetTab.state.htmlAllowScripts &&
          nextRemoteDocKey &&
          targetTab.state.remoteJsOptInKey === nextRemoteDocKey
      );
      const remoteStaticHint =
        resolvedIsRemote && res.data.kind === "html" && !remoteJsActive
          ? "远程 SSH HTML 默认处于零脚本安全沙箱（禁用脚本、外链与外部子资源）；若页面可信并需交互，点击右上角「JS: 关」可在异源隔离沙箱中启用脚本（禁止同源/表单/弹窗/子资源请求，但脚本仍可能触发框架内跳转，请仅对可信页面启用）。"
          : "";
      setPaneNotice(targetTab, res.data.fallbackNotice || remoteStaticHint);

      const rendered = await renderTabContent(targetTab, isRefresh && targetTab === tab, renderGen);
      if (renderGen !== targetTab.loadGen || !appState.tabs.includes(targetTab)) return false;
      setPaneLoading(targetTab, false);
      if (rendered === false) return false;
      targetTab.lastLoadOk = true;
      if (!opts.silent) refreshFileLists();
      return true;
    } catch (err) {
      if (renderGen !== targetTab.loadGen || !appState.tabs.includes(targetTab)) return false;
      setPaneLoading(targetTab, false);
      showPaneError(targetTab, err instanceof Error ? err.message : String(err));
      return false;
    }
  })();

  tab.lastLoadPromise = run;
  return run.finally(() => {
    if (tab.lastLoadPromise === run) tab.lastLoadPromise = null;
    if (targetTab && targetTab.lastLoadPromise === run) targetTab.lastLoadPromise = null;
  });
}

async function renderTabContent(tab, isRefresh = false, myGen = tab.loadGen) {
  clearPaneViewer(tab);
  if (myGen !== tab.loadGen) return false;
  const { data, meta } = tab;
  if (!data || !meta) return false;

  switch (data.kind) {
    case "html":
      renderHtmlViewer(tab, data, meta, isRefresh);
      return true;
    case "ppt-images":
    case "ppt-ooxml":
      return renderPptViewer(tab, data, meta, myGen) !== false;
    case "docx":
      await renderDocxViewer(tab, data, meta, myGen);
      return true;
    case "pdf":
      await renderPdfViewer(tab, data, meta, myGen);
      return true;
    case "excel":
      renderExcelViewer(tab, data, meta, myGen);
      return true;
    case "markdown":
      renderMarkdownViewer(tab, data, meta);
      return true;
    case "svg":
    case "image":
      renderImageViewer(tab, data, meta);
      return true;
    default:
      renderTextViewer(tab, data, meta);
      return true;
  }
}

// =========================================================================
// 1. HTML Viewer (Opaque-Origin Sandbox per Pane)
// =========================================================================

// Strict zero-network static HTML/SVG sanitizer for default scriptless remote SSH HTML:
// Uses DOMPurify default non-URI attribute handling (preserving all SVG geometry/typography attrs such as
// viewBox, x, y, width, height, x1/y1/x2/y2, cx/cy/r, d, points, font-size, text-anchor) combined with a scoped
// `uponSanitizeAttribute` hook that strictly enforces zero external/relative URIs across HTML, SVG, and inline CSS!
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

function decodeAllCssEscapes(str) {
  return String(str || "")
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/\\\r?\n/g, "")
    .replace(/\\([0-9a-fA-F]{1,6})[\t\n\f\r ]?/g, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/\\(.)/g, "$1");
}

function normalizeCssControlEscapes(str) {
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

function scanBalancedCssParenEnd(src, openIdx) {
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

function stripBalancedCssFunction(css, fnNameRe, replacement) {
  let out = "";
  let pos = 0;
  fnNameRe.lastIndex = 0;
  let m;
  while ((m = fnNameRe.exec(css)) !== null) {
    const matchStart = m.index;
    const prefixLen = m[1] ? m[1].length : 0;
    const fnStart = matchStart + prefixLen;
    const openIdx = matchStart + m[0].length - 1;
    out += css.slice(pos, fnStart);
    const closeIdx = scanBalancedCssParenEnd(css, openIdx);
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

function sanitizeCssUrlFunctions(css, { allowRasterDataUri = true } = {}) {
  const urlRe = /(^|[^A-Za-z0-9_-])url\s*\(/gi;
  let out = "";
  let pos = 0;
  let m;
  while ((m = urlRe.exec(css)) !== null) {
    const fnStart = m.index + (m[1] ? m[1].length : 0);
    const openIdx = m.index + m[0].length - 1;
    out += css.slice(pos, fnStart);
    const closeIdx = scanBalancedCssParenEnd(css, openIdx);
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
    const decoded = decodeAllCssEscapes(unquoted).trim();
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

function sanitizeSvgUrlRefAttr(rawVal) {
  const norm = normalizeCssControlEscapes(rawVal).trim();
  const urlRe = /(^|[^A-Za-z0-9_-])url\s*\(/gi;
  let out = "";
  let pos = 0;
  let m;
  while ((m = urlRe.exec(norm)) !== null) {
    const fnStart = m.index + (m[1] ? m[1].length : 0);
    const openIdx = m.index + m[0].length - 1;
    out += norm.slice(pos, fnStart);
    const closeIdx = scanBalancedCssParenEnd(norm, openIdx);
    if (closeIdx < 0) return null;
    const rawInner = norm.slice(openIdx + 1, closeIdx).trim();
    const unquoted =
      rawInner.length >= 2 &&
      ((rawInner.startsWith('"') && rawInner.endsWith('"')) ||
        (rawInner.startsWith("'") && rawInner.endsWith("'")))
        ? rawInner.slice(1, -1).trim()
        : rawInner;
    const decoded = decodeAllCssEscapes(unquoted).trim();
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

function sanitizeRemoteStaticCss(cssText) {
  if (!cssText) return "";
  let s = normalizeCssControlEscapes(cssText);
  s = s
    .replace(/<\/style/gi, "<\\/style")
    .replace(/@import\b[^;{}]*(?:;|$)/gi, "")
    .replace(/@charset\b[^;{}]*(?:;|$)/gi, "")
    .replace(/behavior\s*:[^;{}]*;?/gi, "")
    .replace(/-moz-binding\s*:[^;{}]*;?/gi, "");
  s = stripBalancedCssFunction(s, /(^|[^A-Za-z0-9_-])expression\s*\(/gi, "none");
  s = stripBalancedCssFunction(s, /(^|[^A-Za-z0-9_-])(?:-webkit-)?image-set\s*\(/gi, "none");
  s = sanitizeCssUrlFunctions(s, { allowRasterDataUri: true });
  return s.replace(/<\/style/gi, "<\\/style");
}

function buildSafeRemoteStaticHtmlDoc(rawHtml) {
  const dp = window.DOMPurify;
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
              currentNode.setAttribute("title", "远程安全静态模式已禁用外链跳转");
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
      data.attrValue = sanitizeRemoteStaticCss(val);
      return;
    }

    if (STATIC_SVG_URL_REF_ATTRS.has(localName)) {
      const norm = normalizeCssControlEscapes(val);
      if (/(?:^|[^A-Za-z0-9_-])url\s*\(/i.test(norm)) {
        const safeRef = sanitizeSvgUrlRefAttr(val);
        if (safeRef === null) {
          data.keepAttr = false;
          data.attrValue = "";
        } else {
          data.attrValue = safeRef;
        }
      }
    }
  };

  // Single-pass inert sanitization via DOMPurify (WHOLE_DOCUMENT + RETURN_DOM, ZERO raw pre-sanitization DOMParser!)
  let cleanRoot;
  dp.addHook("uponSanitizeAttribute", attrHook);
  try {
    cleanRoot = dp.sanitize(String(rawHtml || ""), {
      WHOLE_DOCUMENT: true,
      RETURN_DOM: true,
      ADD_TAGS: ["style"],
      FORBID_TAGS: STATIC_FORBID_TAGS,
      FORBID_ATTR: STATIC_FORBID_ATTR,
    });
  } finally {
    dp.removeHook("uponSanitizeAttribute", attrHook);
  }
  let combinedCss = "";
  cleanRoot.querySelectorAll("style").forEach((st) => {
    combinedCss += `\n${sanitizeRemoteStaticCss(st.textContent || "")}\n`;
    st.remove();
  });
  const bodyEl = cleanRoot.querySelector("body") || cleanRoot;
  const XLINK_NS = "http://www.w3.org/1999/xlink";
  bodyEl.querySelectorAll("a, area").forEach((a) => {
    const href = (a.getAttribute("href") || a.getAttributeNS(XLINK_NS, "href") || a.getAttribute("xlink:href") || "").trim();
    a.removeAttribute("target");
    if (!href) return;
    if (!STATIC_SAFE_FRAGMENT_RE.test(href)) {
      a.removeAttribute("href");
      a.removeAttribute("xlink:href");
      a.removeAttributeNS(XLINK_NS, "href");
      a.setAttribute("data-blocked-url", href);
      a.setAttribute("title", "远程安全静态模式已禁用外链跳转");
    }
  });
  const isFullViewportPresentationHtml = (html) => {
    const sample = String(html || "").slice(0, 120000);
    if (
      /class\s*=\s*["'](?:[^"']*\s)?(?:slide|slides|deck|reveal|presentation|swiper-slide|slide-stage|slide-container)(?:\s[^"']*)?["']/i.test(sample) ||
      /id\s*=\s*["']deck-stage["']/i.test(sample) ||
      /<(?:script|link)\b[^>]*(?:reveal\.js|swiper)/i.test(sample) ||
      /\bdata-guizang\b|\bguizang-ppt\b|class\s*=\s*["'](?:[^"']*\s)?speaker-notes(?:\s[^"']*)?["']/i.test(sample)
    ) {
      return true;
    }
    let hasVpH = false;
    let hasOvH = false;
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
        if (/(?:^|;)\s*height\s*:\s*100(?:%|vh|dvh|svh|lvh)\b/i.test(body)) hasVpH = true;
        if (/(?:^|;)\s*(?:overflow|overflow-y)\s*:\s*(?:hidden|clip)\b/i.test(body)) hasOvH = true;
      }
    }
    return hasVpH && hasOvH;
  };
  const collectCssTraits = (cssText) => {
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
  };
  const matchesTrait = (el, set) => {
    if (!el || !set || set.size === 0) return false;
    const tag = (el.tagName || "").toLowerCase();
    if (tag && set.has(tag)) return true;
    const id = (el.getAttribute?.("id") || "").trim().toLowerCase();
    if (id && set.has(`#${id}`)) return true;
    const cls = (el.getAttribute?.("class") || "").trim();
    if (cls) {
      for (const c of cls.split(/\s+/)) {
        if (c && set.has(`.${c.toLowerCase()}`)) return true;
      }
    }
    return false;
  };
  const isPresentation = isFullViewportPresentationHtml(rawHtml);
  if (!isPresentation) {
    const traits = collectCssTraits(combinedCss);
    bodyEl.querySelectorAll("div").forEach((div) => {
      const kids = Array.from(div.children);
      if (!kids.some((ch) => ch.tagName === "TABLE")) return;
      if (kids.length > 3 || kids.some((ch) => /^(?:SECTION|ARTICLE|MAIN|HEADER|FOOTER|NAV|H1|H2)$/.test(ch.tagName))) {
        return;
      }
      const ownStyle = (div.getAttribute("style") || "").toLowerCase();
      const isHeightBounded =
        /(?:^|;)\s*(?:max-height|height)\s*:/i.test(ownStyle) ||
        /(?:^|;)\s*overflow-y\s*:\s*(?:auto|scroll)\b/i.test(ownStyle) ||
        matchesTrait(div, traits.heightBounded);
      if (isHeightBounded) return;
      let hasUnsafeAncestor = false;
      let anc = div.parentElement;
      while (anc && anc !== bodyEl && anc.tagName !== "BODY" && anc.tagName !== "HTML") {
        const ast = (anc.getAttribute("style") || "").toLowerCase();
        if (
          /(?:^|;)\s*overflow(?:-[xy])?\s*:\s*(?:hidden|clip|auto|scroll)\b/i.test(ast) ||
          (/(?:^|;)\s*display\s*:\s*(?:flex|inline-flex|grid|inline-grid)\b/i.test(ast) &&
            !/(?:^|;)\s*flex-direction\s*:\s*column(?:-reverse)?\b/i.test(ast)) ||
          matchesTrait(anc, traits.clipping) ||
          matchesTrait(anc, traits.multiCol)
        ) {
          hasUnsafeAncestor = true;
          break;
        }
        anc = anc.parentElement;
      }
      div.setAttribute(hasUnsafeAncestor ? "data-rp-table-scroll" : "data-rp-table-flow", "1");
    });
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

function renderHtmlViewer(tab, data, meta, isRefresh) {
  clearPaneViewer(tab);
  const st = tab.state;

  // Bind strictly to authoritative backend classification (`data.isRemote`):
  // - Missing or conflicting classification fails closed to scriptless static sanitization AND disables JS toggle!
  // - Explicit remote HTML requires per-document user opt-in (`st.remoteJsOptInKey === docOptInKey`), never inherited!
  const backendIsRemote = typeof data.isRemote === "boolean" ? data.isRemote : null;
  const metaIsRemote = Boolean(tab.isRemote || meta.isRemote);
  const hasClassificationConflict = backendIsRemote === null || backendIsRemote !== metaIsRemote;
  const isRemoteHtml = hasClassificationConflict || backendIsRemote === true;
  const docOptInKey = remoteHtmlDocKey(meta.path || tab.path, meta.remote?.canonicalKey || tab.canonicalKey);
  const effectiveAllowScripts = hasClassificationConflict
    ? false
    : isRemoteHtml
    ? Boolean(st.htmlAllowScripts && docOptInKey && st.remoteJsOptInKey === docOptInKey)
    : Boolean(st.htmlAllowScripts);

  if (!isRefresh && !["fill", "deck", "desktop", "mobile"].includes(tab.viewState?.htmlMode)) {
    const stageW = tab.mountEl.clientWidth || els.stage.clientWidth || 500;
    st.htmlViewMode = data.isPresentation && stageW < 920 ? "deck" : "fill";
    st.htmlZoom = "fit";
  }

  let applyScaleRef = null;
  let lastScale = 1;
  const syncZoomUi = () => {
    const pctEl = tab.toolbarEl.querySelector("[data-role='html-zoom-pct']");
    if (pctEl) pctEl.textContent = `${Math.round(lastScale * 100)}%`;
    const isFillMode = st.htmlViewMode === "fill";
    tab.toolbarEl.querySelector("[data-hz='fit']")?.classList.toggle("active", st.htmlZoom === "fit");
    tab.toolbarEl
      .querySelector("[data-hz='100']")
      ?.classList.toggle(
        "active",
        (isFillMode && (st.htmlZoom === "fit" || Math.abs((Number(st.htmlZoom) || 1) - 1) < 0.01)) ||
          (typeof st.htmlZoom === "number" && Math.abs(st.htmlZoom - 1) < 0.01)
      );
  };

  const stepHtmlZoom = (delta, fromIframe = false) => {
    if (st.htmlViewMode === "source") return;
    const minZoom = st.htmlViewMode === "fill" ? 0.25 : 0.1;
    const cur = typeof st.htmlZoom === "number" ? st.htmlZoom : lastScale || 1;
    st.htmlZoom = clampZoomStep(cur, delta, minZoom, 3.0);
    if (applyScaleRef) applyScaleRef();
    scheduleSaveTabViewState(
      tab,
      { htmlMode: st.htmlViewMode, zoomMode: "custom", zoom: st.htmlZoom },
      { fromIframe }
    );
  };

  const updateToolbar = () => {
    const m = st.htmlViewMode;
    const hasVpZoom = m === "deck" || m === "desktop" || m === "mobile";
    const showZoom = m !== "source";
    const isFit = st.htmlZoom === "fit";
    const isOneToOne =
      (!hasVpZoom && (isFit || Math.abs((Number(st.htmlZoom) || 1) - 1) < 0.01)) ||
      (typeof st.htmlZoom === "number" && Math.abs(st.htmlZoom - 1) < 0.01);
    tab.toolbarEl.classList.remove("hidden");
    const jsToggleHtml = hasClassificationConflict
      ? `<span class="tb-label" title="来源分类不一致，已锁定零脚本安全沙箱">JS: 锁定关</span>`
      : `<button class="tb-btn ${effectiveAllowScripts ? "active" : ""}" data-role="js-toggle" title="切换隔离沙箱内是否允许执行页面脚本">JS: ${effectiveAllowScripts ? "开" : "关"}</button>`;
    tab.toolbarEl.innerHTML = `
      <div class="subtoolbar-group">
        <button class="tb-btn ${m === "fill" ? "active" : ""}" data-hm="fill" title="自适应宽度并支持 Ctrl+滚轮缩放与宽表底部横向滚动条">自适应</button>
        <button class="tb-btn ${m === "deck" ? "active" : ""}" data-hm="deck" title="将 1280×720 演示页等比缩放至窗格宽度">16:9</button>
        <button class="tb-btn ${m === "desktop" ? "active" : ""}" data-hm="desktop" title="按 1440px 桌面宽度预览（可切适应或 1:1 横向滚动）">1440</button>
        <button class="tb-btn ${m === "mobile" ? "active" : ""}" data-hm="mobile">移动</button>
        <button class="tb-btn ${m === "source" ? "active" : ""}" data-hm="source">源码</button>
        ${
          showZoom
            ? `<button class="tb-btn" data-hz="out" title="缩小 (Ctrl+滚轮下)">−</button>
        ${hasVpZoom ? `<button class="tb-btn ${isFit ? "active" : ""}" data-hz="fit" title="按窗格宽度等比缩放">适应</button>` : ""}
        <button class="tb-btn ${isOneToOne ? "active" : ""}" data-hz="100" title="恢复 100% 原尺寸">${hasVpZoom ? "1:1" : "100%"}</button>
        <button class="tb-btn" data-hz="in" title="放大 (Ctrl+滚轮上)">+</button>
        <span class="tb-label" data-role="html-zoom-pct"></span>`
            : ""
        }
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        ${jsToggleHtml}
        <span class="tb-label">${
          data.inlinedAssets > 0 ? `内联 ${data.inlinedAssets} 资源` : formatBytes(meta.size)
        }</span>
      </div>
    `;
    tab.toolbarEl.querySelectorAll("[data-hm]").forEach((btn) => {
      btn.addEventListener("click", () => {
        st.htmlViewMode = btn.dataset.hm;
        st.htmlZoom = "fit";
        if (st.htmlViewMode !== "source") {
          scheduleSaveTabViewState(tab, { htmlMode: st.htmlViewMode, zoomMode: "fit" });
        }
        if (tab.data && tab.meta) {
          renderHtmlViewer(tab, tab.data, tab.meta, true);
        }
      });
    });
    tab.toolbarEl.querySelectorAll("[data-hz]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const act = btn.dataset.hz;
        if (act === "fit") {
          st.htmlZoom = "fit";
          scheduleSaveTabViewState(tab, { htmlMode: st.htmlViewMode, zoomMode: "fit" });
          if (applyScaleRef) applyScaleRef();
        } else if (act === "100") {
          st.htmlZoom = hasVpZoom ? 1 : "fit";
          scheduleSaveTabViewState(tab, {
            htmlMode: st.htmlViewMode,
            zoomMode: hasVpZoom ? "custom" : "fit",
            ...(hasVpZoom ? { zoom: 1 } : {}),
          });
          if (applyScaleRef) applyScaleRef();
        } else {
          stepHtmlZoom(act === "in" ? 0.15 : -0.15, false);
        }
      });
    });
    tab.toolbarEl.querySelector("[data-role='js-toggle']")?.addEventListener("click", () => {
      if (hasClassificationConflict) return;
      const nextAllow = !effectiveAllowScripts;
      st.htmlAllowScripts = nextAllow;
      if (isRemoteHtml) {
        st.remoteJsOptInKey = nextAllow && docOptInKey ? docOptInKey : null;
      } else {
        st.remoteJsOptInKey = null;
      }
      // Immediately tear down any running interactive iframe BEFORE waiting for backend response!
      if (!nextAllow) {
        if (tab.data && tab.meta) {
          renderHtmlViewer(tab, tab.data, tab.meta, true);
        } else {
          clearPaneViewer(tab);
        }
      }
      // Reload HTML from backend so inlineScripts stays synced with current policy
      loadTabContent(tab, { mode: tab.mode, silent: true });
    });
  };

  updateToolbar();

  if (hasClassificationConflict) {
    setPaneNotice(
      tab,
      "检测到前后端来源分类不一致（若刚升级插件，请重启或重新打开 File Preview 侧边栏以加载新版后端），当前已锁定零脚本安全沙箱。"
    );
  }

  if (st.htmlViewMode === "source") {
    const scroll = document.createElement("div");
    scroll.className = "source-scroll";
    const pre = document.createElement("pre");
    pre.className = "source-pre";
    pre.textContent = data.source || "";
    scroll.appendChild(pre);
    tab.mountEl.appendChild(scroll);
    let srcZoom = 1;
    const onSrcWheel = createCtrlWheelZoomHandler((step) => {
      srcZoom = clampZoomStep(srcZoom, step, 0.5, 2.5);
      pre.style.zoom = srcZoom === 1 ? "" : String(srcZoom);
    });
    scroll.addEventListener("wheel", onSrcWheel, { passive: false });
    const disposeSrcPan = attachSpacePan(scroll, { isActive: () => appState.activeTabId === tab.id });
    tab.cleanup = () => {
      disposeSrcPan();
      scroll.removeEventListener("wheel", onSrcWheel);
    };
    return;
  }

  const wrap = document.createElement("div");
  wrap.className = "html-viewport-wrap" + (st.htmlViewMode === "fill" ? " fill-mode" : "");

  const sizer = document.createElement("div");
  sizer.className = "html-iframe-sizer";

  const host = document.createElement("div");
  host.className = "html-iframe-host";

  const iframe = document.createElement("iframe");
  iframe.className = "html-iframe";
  // Security hardening: NEVER combine allow-scripts with allow-same-origin, allow-top-navigation, allow-forms, or allow-popups-to-escape-sandbox.
  // Remote or classification-conflicted HTML defaults to sandbox="" + single-pass DOMPurify (neutralizing all external links & scripts);
  // on explicit per-document JS opt-in it uses minimal sandbox="allow-scripts" (no forms/popups/modals/downloads).
  iframe.setAttribute(
    "sandbox",
    !effectiveAllowScripts
      ? ""
      : isRemoteHtml
      ? "allow-scripts"
      : "allow-scripts allow-popups allow-modals allow-downloads"
  );
  if (!isRemoteHtml) {
    iframe.setAttribute("allow", "fullscreen; clipboard-write");
    iframe.setAttribute("allowfullscreen", "true");
    iframe.addEventListener("load", () => {
      try {
        iframe.focus();
      } catch {
        // ignore
      }
    });
  } else if (effectiveAllowScripts) {
    iframe.setAttribute("allow", "clipboard-write");
  }
  iframe.setAttribute("referrerpolicy", "no-referrer");
  if (effectiveAllowScripts && typeof data.bridgeToken === "string" && data.bridgeToken) {
    iframe._rpBridgeToken = data.bridgeToken;
    iframe._rpReplyToken = typeof data.replyToken === "string" ? data.replyToken : "";
    iframe._rpIsRemote = isRemoteHtml;
  } else {
    iframe._rpBridgeToken = "";
    iframe._rpReplyToken = "";
    iframe._rpIsRemote = isRemoteHtml;
  }
  if (isRemoteHtml && !effectiveAllowScripts) {
    if (typeof window.DOMPurify?.sanitize !== "function") {
      showPaneError(tab, "安全静态消毒引擎（DOMPurify）未就绪，已拒绝渲染远程 HTML。");
      return;
    }
    iframe.srcdoc = buildSafeRemoteStaticHtmlDoc(data.html || "");
  } else {
    iframe.srcdoc = data.html;
  }

  host.appendChild(iframe);
  sizer.appendChild(host);
  wrap.appendChild(sizer);
  tab.mountEl.appendChild(wrap);

  const applyScale = () => {
    const mode = st.htmlViewMode;
    if (mode === "fill") {
      const customScale =
        typeof st.htmlZoom === "number" &&
        Number.isFinite(st.htmlZoom) &&
        Math.abs(st.htmlZoom - 1) > 0.005
          ? Math.min(3, Math.max(0.25, st.htmlZoom))
          : 1;
      lastScale = customScale;
      wrap.classList.toggle("fill-zoomed", customScale !== 1);
      if (customScale === 1) {
        sizer.style.width = "100%";
        sizer.style.height = "100%";
        sizer.style.margin = "0";
        host.style.position = "static";
        host.style.width = "100%";
        host.style.height = "100%";
        host.style.transform = "none";
        syncZoomUi();
        return;
      }
      const availW = Math.max(220, wrap.clientWidth);
      const fullH = Math.max(180, wrap.offsetHeight);
      const availH = Math.max(180, wrap.clientHeight);
      const hScrollTaken = wrap.offsetHeight - wrap.clientHeight >= 6;
      const virtualW = Math.max(240, Math.floor(availW / customScale));
      const scaledW = Math.floor(virtualW * customScale);
      const overflowsX = scaledW > availW;
      const effAvailH = overflowsX ? (hScrollTaken ? availH : Math.max(180, availH - 14)) : fullH;
      const virtualH = Math.max(200, Math.floor(effAvailH / customScale));
      const scaledH = Math.floor(virtualH * customScale);
      sizer.style.width = `${scaledW}px`;
      sizer.style.height = `${scaledH}px`;
      sizer.style.margin = "0";
      host.style.position = "absolute";
      host.style.top = "0";
      host.style.left = "0";
      host.style.width = `${virtualW}px`;
      host.style.height = `${virtualH}px`;
      host.style.transform = `scale(${customScale})`;
      syncZoomUi();
      return;
    }

    const availW = Math.max(220, wrap.clientWidth - 16);
    const fullH = Math.max(180, wrap.offsetHeight - 16);
    const availH = Math.max(180, wrap.clientHeight - 16);
    const hScrollTaken = wrap.offsetHeight - wrap.clientHeight >= 6;

    let virtualW = 1280;
    let virtualH = 720;
    if (mode === "desktop") {
      virtualW = 1440;
    } else if (mode === "mobile") {
      virtualW = 390;
    }

    const fitScale =
      mode === "deck"
        ? Math.min(1, availW / virtualW, fullH / 720)
        : Math.min(1, availW / virtualW);
    const scale =
      typeof st.htmlZoom === "number" && Number.isFinite(st.htmlZoom)
        ? Math.min(3, Math.max(0.1, st.htmlZoom))
        : fitScale;
    lastScale = scale;

    const scaledW = Math.round(virtualW * scale);
    const overflowsX = scaledW > availW;
    const effAvailH = overflowsX
      ? (hScrollTaken ? availH : Math.max(180, availH - 14))
      : fullH;
    if (mode === "desktop") {
      virtualH = Math.max(720, Math.round(effAvailH / scale));
    } else if (mode === "mobile") {
      virtualH = Math.max(844, Math.round(effAvailH / scale));
    } else {
      virtualH = 720;
    }
    const scaledH = Math.round(virtualH * scale);
    const marginTop = mode === "deck" ? Math.max(8, Math.floor(((overflowsX ? wrap.clientHeight : wrap.offsetHeight) - scaledH) / 2)) : 8;

    sizer.style.width = `${scaledW}px`;
    sizer.style.height = `${scaledH}px`;
    sizer.style.marginTop = `${marginTop}px`;
    sizer.style.marginBottom = "8px";
    sizer.style.marginLeft = overflowsX ? "8px" : "auto";
    sizer.style.marginRight = overflowsX ? "8px" : "auto";

    host.style.position = "absolute";
    host.style.top = "0";
    host.style.left = "0";
    host.style.width = `${virtualW}px`;
    host.style.height = `${virtualH}px`;
    host.style.transform = `scale(${scale})`;
    syncZoomUi();
  };
  applyScaleRef = applyScale;

  const onWrapScroll = () => {
    if (document.hidden || wrap.clientHeight <= 40 || wrap.clientWidth <= 40) return;
    scheduleSaveTabViewState(tab, {
      outerScrollTop: Math.max(0, Math.round(wrap.scrollTop || 0)),
      outerScrollLeft: Math.max(0, Math.round(wrap.scrollLeft || 0)),
      htmlMode: st.htmlViewMode,
      zoomMode: st.htmlZoom === "fit" ? "fit" : "custom",
      zoom: typeof st.htmlZoom === "number" ? st.htmlZoom : undefined,
    });
  };
  wrap.addEventListener("scroll", onWrapScroll, { passive: true });

  const restoreHtmlView = () => {
    const vs = tab.viewState;
    if (!vs) return;
    if (Number(vs.outerScrollTop) > 0) wrap.scrollTop = Number(vs.outerScrollTop);
    if (Number(vs.outerScrollLeft) > 0) wrap.scrollLeft = Number(vs.outerScrollLeft);
    if (
      iframe.contentWindow &&
      iframe._rpReplyToken &&
      (Number(vs.scrollY) > 0 || Number(vs.scrollX) > 0 || Number(vs.ratioY) > 0 || vs.hash)
    ) {
      try {
        iframe.contentWindow.postMessage(
          {
            __rpReply: iframe._rpReplyToken,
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
  if (isRefresh) {
    iframe.addEventListener(
      "load",
      () => {
        restoreHtmlView();
      },
      { once: true }
    );
  }
  tab.captureViewState = () => {
    const patch = {
      htmlMode: st.htmlViewMode,
      zoomMode: st.htmlZoom === "fit" ? "fit" : "custom",
      ...(typeof st.htmlZoom === "number" ? { zoom: st.htmlZoom } : {}),
    };
    if (wrap.clientHeight > 40 && wrap.clientWidth > 40) {
      patch.outerScrollTop = Math.max(0, Math.round(wrap.scrollTop || 0));
      patch.outerScrollLeft = Math.max(0, Math.round(wrap.scrollLeft || 0));
    }
    tab.viewState = { ...(tab.viewState || {}), ...patch };
  };
  tab.restoreViewState = restoreHtmlView;
  tab.applyWheelZoom = (delta, fromIframe = false) => stepHtmlZoom(delta, fromIframe);
  tab.applySpacePan = (dx, dy) => {
    const s = Math.max(0.1, lastScale || 1);
    wrap.scrollLeft -= dx * s;
    wrap.scrollTop -= dy * s;
  };
  const onWrapWheel = createCtrlWheelZoomHandler((step) => stepHtmlZoom(step, false));
  wrap.addEventListener("wheel", onWrapWheel, { passive: false });

  // Coordinate temporary pointer-events pass-through on the iframe cleanly for:
  // 1) Ctrl/Meta held over scriptless sandbox="" iframes (remote default / JS: 关) so Ctrl+wheel reaches wrap
  // 2) Space held in parent window over ANY HTML iframe so Space+drag pans outer + inner seamlessly
  // Self-heals on keyup, blur, contextmenu, visibilitychange, and any non-modifier pointer/wheel event.
  let htmlModPass = false;
  let htmlSpacePass = false;
  const syncHtmlPass = () => {
    iframe.style.pointerEvents = htmlModPass || htmlSpacePass ? "none" : "";
  };
  let onModKeyDown = null;
  let onModKeyUp = null;
  let onModReset = null;
  let onVisReset = null;
  let onModHeal = null;
  if (!effectiveAllowScripts) {
    onModKeyDown = (e) => {
      if (e.key === "Control" || e.key === "Meta" || e.ctrlKey || e.metaKey) {
        htmlModPass = true;
        syncHtmlPass();
      }
    };
    onModKeyUp = (e) => {
      if (!e.ctrlKey && !e.metaKey) {
        htmlModPass = false;
        syncHtmlPass();
      }
    };
    onModReset = () => {
      htmlModPass = false;
      syncHtmlPass();
    };
    onVisReset = () => {
      if (document.hidden) {
        htmlModPass = false;
        syncHtmlPass();
      }
    };
    onModHeal = (e) => {
      if (!e.ctrlKey && !e.metaKey && htmlModPass) {
        htmlModPass = false;
        syncHtmlPass();
      }
    };
    window.addEventListener("keydown", onModKeyDown, true);
    window.addEventListener("keyup", onModKeyUp, true);
    window.addEventListener("blur", onModReset);
    window.addEventListener("contextmenu", onModReset, true);
    document.addEventListener("visibilitychange", onVisReset);
    wrap.addEventListener("pointerdown", onModHeal, { passive: true });
    wrap.addEventListener("pointermove", onModHeal, { passive: true });
    wrap.addEventListener("wheel", onModHeal, { passive: true });
  }
  const disposeHtmlPan = attachSpacePan(wrap, {
    isActive: () => appState.activeTabId === tab.id,
    onToggle: (active) => {
      htmlSpacePass = Boolean(active);
      syncHtmlPass();
    },
    onPan: (dx, dy, meta) => {
      const prevL = wrap.scrollLeft;
      const prevT = wrap.scrollTop;
      wrap.scrollLeft = prevL - dx;
      wrap.scrollTop = prevT - dy;
      const remX = dx - (prevL - wrap.scrollLeft);
      const remY = dy - (prevT - wrap.scrollTop);
      if ((Math.abs(remX) > 0.5 || Math.abs(remY) > 0.5) && iframe.contentWindow && iframe._rpReplyToken) {
        const scale = Math.max(0.1, lastScale || 1);
        const rect = iframe.getBoundingClientRect();
        const innerX = meta && Number.isFinite(meta.clientX) ? (meta.clientX - rect.left) / scale : undefined;
        const innerY = meta && Number.isFinite(meta.clientY) ? (meta.clientY - rect.top) / scale : undefined;
        try {
          iframe.contentWindow.postMessage(
            { __rpReply: iframe._rpReplyToken, type: "pan-by", dx: remX / scale, dy: remY / scale, clientX: innerX, clientY: innerY },
            "*"
          );
        } catch {
          // ignore
        }
      }
    },
  });

  applyScale();
  requestAnimationFrame(() => {
    if (Number(tab.viewState?.outerScrollTop) > 0) wrap.scrollTop = Number(tab.viewState.outerScrollTop);
    if (Number(tab.viewState?.outerScrollLeft) > 0) wrap.scrollLeft = Number(tab.viewState.outerScrollLeft);
  });
  const ro = new ResizeObserver(applyScale);
  ro.observe(wrap);
  tab.cleanup = () => {
    disposeHtmlPan();
    wrap.removeEventListener("scroll", onWrapScroll);
    wrap.removeEventListener("wheel", onWrapWheel);
    if (onModKeyDown) window.removeEventListener("keydown", onModKeyDown, true);
    if (onModKeyUp) window.removeEventListener("keyup", onModKeyUp, true);
    if (onModReset) {
      window.removeEventListener("blur", onModReset);
      window.removeEventListener("contextmenu", onModReset, true);
    }
    if (onVisReset) document.removeEventListener("visibilitychange", onVisReset);
    if (onModHeal) {
      wrap.removeEventListener("pointerdown", onModHeal);
      wrap.removeEventListener("pointermove", onModHeal);
      wrap.removeEventListener("wheel", onModHeal);
    }
    ro.disconnect();
    try {
      iframe.srcdoc = "";
    } catch {
      // ignore
    }
  };
}

// =========================================================================
// 2. PowerPoint Viewer (Per-Pane Isolated State)
// =========================================================================

function renderPptViewer(tab, data, meta, myGen = tab.loadGen) {
  const st = tab.state;
  const slides = data.slides || [];
  const total = slides.length;
  if (total === 0) {
    showPaneError(tab, "未在演示文稿中找到任何幻灯片。");
    return false;
  }
  if (st.pptSlideIdx >= total) st.pptSlideIdx = total - 1;
  if (st.pptSlideIdx < 0) st.pptSlideIdx = 0;

  const slideCacheKey = (index) => `${meta.path.toLowerCase()}|${meta.mtimeMs}|${index}`;
  const putSlideCache = (index, uri) => {
    const k = slideCacheKey(index);
    if (st.pptImageCache.has(k)) st.pptImageCache.delete(k);
    st.pptImageCache.set(k, uri);
    while (st.pptImageCache.size > 24) {
      const oldest = st.pptImageCache.keys().next().value;
      st.pptImageCache.delete(oldest);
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
  thumbsEl.className = "ppt-thumbs" + (st.pptShowThumbs ? "" : " hidden");

  const stageEl = document.createElement("div");
  stageEl.className = "ppt-stage";

  const frameEl = document.createElement("div");
  frameEl.className = "ppt-slide-frame";
  stageEl.appendChild(frameEl);

  const notesEl = document.createElement("div");
  notesEl.className = "ppt-notes" + (st.pptShowNotes ? "" : " hidden");

  mainRow.appendChild(thumbsEl);
  mainRow.appendChild(stageEl);
  layout.appendChild(mainRow);
  layout.appendChild(notesEl);
  tab.mountEl.appendChild(layout);

  async function fetchSlideImg(index) {
    const k = slideCacheKey(index);
    if (st.pptImageCache.has(k)) return st.pptImageCache.get(k);
    const res = await apiPost("/api/ppt-slide", {
      path: meta.path,
      index,
      ...(data.snapshotId ? { snapshotId: data.snapshotId } : {}),
    });
    if (!res.ok) throw new Error(res.error || `加载第 ${index} 页失败`);
    putSlideCache(index, res.dataUri);
    return res.dataUri;
  }

  function computeFitScale() {
    const pad = 28;
    const availW = Math.max(180, stageEl.clientWidth - pad);
    const availH = Math.max(130, stageEl.clientHeight - pad);
    return Math.min(availW / baseW, availH / baseH);
  }

  let lastPptScale = 1;
  function updateSlideLayout() {
    const scale = st.pptZoom === "fit" ? computeFitScale() : st.pptZoom;
    lastPptScale = scale;
    const w = Math.max(140, Math.round(baseW * scale));
    const h = Math.max(80, Math.round(baseH * scale));
    frameEl.style.width = `${w}px`;
    frameEl.style.height = `${h}px`;
    const scaler = frameEl.querySelector(".ppt-ooxml-scaler");
    if (scaler) scaler.style.transform = `scale(${scale})`;
    const pctEl = tab.toolbarEl.querySelector("[data-role='ppt-zoom-pct']");
    if (pctEl) pctEl.textContent = `${Math.round(scale * 100)}%`;
  }

  const savePptState = (immediate = false) => {
    scheduleSaveTabViewState(
      tab,
      {
        slideIdx: st.pptSlideIdx,
        zoomMode: st.pptZoom === "fit" ? "fit" : "custom",
        zoom: typeof st.pptZoom === "number" ? st.pptZoom : undefined,
        pptShowThumbs: Boolean(st.pptShowThumbs),
        pptShowNotes: Boolean(st.pptShowNotes),
      },
      { immediate }
    );
  };

  const stepPptZoom = (delta) => {
    const curS = typeof st.pptZoom === "number" ? st.pptZoom : computeFitScale();
    st.pptZoom = clampZoomStep(curS, delta, 0.25, 3.0);
    updateSlideLayout();
    tab.toolbarEl.querySelector("[data-role='fit']")?.classList.remove("active");
    savePptState(false);
  };

  const updateToolbar = () => {
    const cur = st.pptSlideIdx + 1;
    tab.toolbarEl.classList.remove("hidden");
    tab.toolbarEl.innerHTML = `
      <div class="subtoolbar-group">
        <button class="tb-btn" data-role="prev" ${cur <= 1 ? "disabled" : ""}>◀</button>
        <input class="tb-input tb-num" data-role="jump" type="number" min="1" max="${total}" value="${cur}" />
        <span class="tb-label">/ ${total}</span>
        <button class="tb-btn" data-role="next" ${cur >= total ? "disabled" : ""}>▶</button>
      </div>
      <div class="subtoolbar-group">
        <button class="tb-btn ${st.pptZoom === "fit" ? "active" : ""}" data-role="fit">适应</button>
        <button class="tb-btn" data-role="zout" title="缩小 (Ctrl+滚轮下)">−</button>
        <button class="tb-btn" data-role="zin" title="放大 (Ctrl+滚轮上)">+</button>
        <span class="tb-label" data-role="ppt-zoom-pct">${Math.round(lastPptScale * 100)}%</span>
      </div>
      <div class="subtoolbar-group">
        <button class="tb-btn ${st.pptShowThumbs ? "active" : ""}" data-role="thumbs">缩略图</button>
        <button class="tb-btn ${st.pptShowNotes ? "active" : ""}" data-role="notes">备注</button>
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        <span class="tb-label">${isOffice ? "Office" : "OOXML"}</span>
        ${
          isOffice && data.canUseFast
            ? `<button class="tb-btn" data-role="switch">切极速</button>`
            : !isOffice && data.canUseOffice
            ? `<button class="tb-btn" data-role="switch">切高保真</button>`
            : ""
        }
      </div>
    `;

    tab.toolbarEl.querySelector("[data-role='prev']")?.addEventListener("click", () => goTo(st.pptSlideIdx - 1));
    tab.toolbarEl.querySelector("[data-role='next']")?.addEventListener("click", () => goTo(st.pptSlideIdx + 1));
    tab.toolbarEl.querySelector("[data-role='jump']")?.addEventListener("change", (e) => {
      const n = e.target.valueAsNumber;
      if (!Number.isInteger(n) || n < 1 || n > total) {
        e.target.value = String(st.pptSlideIdx + 1);
        return;
      }
      goTo(n - 1);
    });
    tab.toolbarEl.querySelector("[data-role='fit']")?.addEventListener("click", () => {
      st.pptZoom = "fit";
      updateSlideLayout();
      updateToolbar();
      savePptState(false);
    });
    tab.toolbarEl.querySelector("[data-role='zout']")?.addEventListener("click", () => {
      stepPptZoom(-0.15);
    });
    tab.toolbarEl.querySelector("[data-role='zin']")?.addEventListener("click", () => {
      stepPptZoom(0.15);
    });
    tab.toolbarEl.querySelector("[data-role='thumbs']")?.addEventListener("click", () => {
      st.pptShowThumbs = !st.pptShowThumbs;
      thumbsEl.classList.toggle("hidden", !st.pptShowThumbs);
      if (st.pptShowThumbs) loadVisibleThumbnails();
      updateSlideLayout();
      updateToolbar();
      savePptState(false);
    });
    tab.toolbarEl.querySelector("[data-role='notes']")?.addEventListener("click", () => {
      st.pptShowNotes = !st.pptShowNotes;
      notesEl.classList.toggle("hidden", !st.pptShowNotes);
      updateSlideLayout();
      updateToolbar();
      savePptState(false);
    });
    tab.toolbarEl.querySelector("[data-role='switch']")?.addEventListener("click", () => {
      loadTabContent(tab, { mode: isOffice ? "fast" : "office" });
    });
  };

  function buildThumbs() {
    thumbsEl.innerHTML = "";
    slides.forEach((s, i) => {
      const item = document.createElement("button");
      item.className = "ppt-thumb-item" + (i === st.pptSlideIdx ? " active" : "");
      item.innerHTML = `
        <div class="ppt-thumb-preview">#${i + 1}</div>
        <div class="ppt-thumb-label">${i + 1}. ${escapeHtml(s.title || `第 ${i + 1} 页`)}</div>
      `;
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
      if (myGen !== tab.loadGen) return;
      const prev = thumbsEl.children[i]?.querySelector(".ppt-thumb-preview");
      if (!prev || prev.dataset.loaded) continue;
      try {
        const uri = await fetchSlideImg(slides[i].index);
        if (myGen !== tab.loadGen) return;
        prev.dataset.loaded = "1";
        prev.innerHTML = `<img src="${uri}" alt="Slide ${slides[i].index}" />`;
      } catch {
        // ignore
      }
    }
  }

  async function goTo(idx) {
    if (myGen !== tab.loadGen) return;
    const clamped = Math.max(0, Math.min(total - 1, idx));
    st.pptSlideIdx = clamped;
    const slide = slides[clamped];

    thumbsEl.querySelectorAll(".ppt-thumb-item").forEach((el, i) => {
      el.classList.toggle("active", i === clamped);
      if (i === clamped && st.pptShowThumbs) el.scrollIntoView({ block: "nearest" });
    });

    notesEl.innerHTML = `
      <div class="ppt-notes-title">第 ${clamped + 1} 页 演讲者备注</div>
      <div class="ppt-notes-body">${escapeHtml(slide.notes || "（本页无演讲备注）")}</div>
    `;
    updateToolbar();
    savePptState(false);

    if (isOffice) {
      try {
        const uri = await fetchSlideImg(slide.index);
        if (myGen !== tab.loadGen || st.pptSlideIdx !== clamped) return;
        frameEl.innerHTML = `<img src="${uri}" alt="Slide ${slide.index}" />`;
        updateSlideLayout();
        if (clamped + 1 < total) fetchSlideImg(slides[clamped + 1].index).catch(() => {});
        if (clamped - 1 >= 0) fetchSlideImg(slides[clamped - 1].index).catch(() => {});
      } catch (err) {
        if (myGen !== tab.loadGen || st.pptSlideIdx !== clamped) return;
        frameEl.innerHTML = `<div style="padding:24px;color:#ef4444;">${escapeHtml(err.message)}</div>`;
      }
    } else {
      frameEl.innerHTML = `<div class="ppt-ooxml-scaler" style="width:${baseW}px;height:${baseH}px;">${slide.html}</div>`;
      updateSlideLayout();
    }
  }

  const onKeyDown = (e) => {
    if (appState.activeTabId !== tab.id || spacePanState.held) return;
    if (e.target && ["INPUT", "TEXTAREA", "SELECT"].includes(e.target.tagName)) return;
    if (e.key === "ArrowRight" || e.key === "PageDown") {
      e.preventDefault();
      goTo(st.pptSlideIdx + 1);
    } else if (e.key === "ArrowLeft" || e.key === "PageUp") {
      e.preventDefault();
      goTo(st.pptSlideIdx - 1);
    } else if (e.key === "Home") {
      e.preventDefault();
      goTo(0);
    } else if (e.key === "End") {
      e.preventDefault();
      goTo(total - 1);
    }
  };

  const onPptWheel = createCtrlWheelZoomHandler((step) => stepPptZoom(step));
  layout.addEventListener("wheel", onPptWheel, { passive: false });
  const disposePptPan = attachSpacePan(stageEl, {
    isActive: () => appState.activeTabId === tab.id,
    onSpaceTap: () => goTo(st.pptSlideIdx + 1),
  });
  window.addEventListener("keydown", onKeyDown);
  const ro = new ResizeObserver(updateSlideLayout);
  ro.observe(stageEl);

  tab.captureViewState = () => {
    tab.viewState = {
      ...(tab.viewState || {}),
      slideIdx: st.pptSlideIdx,
      zoomMode: st.pptZoom === "fit" ? "fit" : "custom",
      ...(typeof st.pptZoom === "number" ? { zoom: st.pptZoom } : {}),
      pptShowThumbs: Boolean(st.pptShowThumbs),
      pptShowNotes: Boolean(st.pptShowNotes),
    };
  };
  tab.restoreViewState = () => {
    updateSlideLayout();
  };

  tab.cleanup = () => {
    disposePptPan();
    layout.removeEventListener("wheel", onPptWheel);
    window.removeEventListener("keydown", onKeyDown);
    ro.disconnect();
  };

  buildThumbs();
  if (st.pptShowThumbs) loadVisibleThumbnails();
  goTo(st.pptSlideIdx);
}

// =========================================================================
// 3. Word DOCX Viewer (Per-Pane)
// =========================================================================

async function renderDocxViewer(tab, data, meta, myGen = tab.loadGen) {
  const st = tab.state;
  const scroll = document.createElement("div");
  scroll.className = "docx-scroll";
  const outer = document.createElement("div");
  outer.className = "docx-scale-outer";
  const inner = document.createElement("div");
  inner.className = "docx-scale-inner";
  outer.appendChild(inner);
  scroll.appendChild(outer);
  tab.mountEl.appendChild(scroll);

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
  if (myGen !== tab.loadGen) return;

  let lastDocxScale = 1;
  let docxUserMoved = false;
  let docxRestoring = false;
  const syncDocxZoomUi = () => {
    const pctEl = tab.toolbarEl.querySelector("[data-role='docx-zoom-pct']");
    if (pctEl) pctEl.textContent = `${Math.round(lastDocxScale * 100)}%`;
    tab.toolbarEl.querySelector("[data-role='fit']")?.classList.toggle("active", st.docxZoom === "fit");
    tab.toolbarEl
      .querySelector("[data-role='z100']")
      ?.classList.toggle("active", typeof st.docxZoom === "number" && Math.abs(st.docxZoom - 1) < 0.01);
  };
  const applyScale = () => {
    const pageEl = inner.querySelector("section.docx") || inner.firstElementChild;
    const naturalW = pageEl ? pageEl.offsetWidth || 794 : 794;
    const naturalH = inner.scrollHeight || 1000;
    const availW = Math.max(200, scroll.clientWidth - 24);
    const scale = st.docxZoom === "fit" ? Math.min(1.15, availW / naturalW) : st.docxZoom;
    lastDocxScale = scale;

    inner.style.width = `${naturalW}px`;
    inner.style.transform = `scale(${scale})`;
    outer.style.width = `${Math.round(naturalW * scale)}px`;
    outer.style.height = `${Math.round(naturalH * scale)}px`;
    syncDocxZoomUi();
  };

  const stepDocxZoom = (delta) => {
    const prevMaxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
    const prevRatioY = prevMaxY > 0 ? scroll.scrollTop / prevMaxY : 0;
    const base = typeof st.docxZoom === "number" ? st.docxZoom : lastDocxScale || 0.8;
    st.docxZoom = clampZoomStep(base, delta, 0.3, 3.0);
    applyScale();
    if (prevMaxY > 0) {
      const nextMaxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
      docxRestoring = true;
      scroll.scrollTop = Math.round(prevRatioY * nextMaxY);
      setTimeout(() => {
        docxRestoring = false;
      }, 60);
    }
    scheduleSaveTabViewState(tab, { zoomMode: "custom", zoom: st.docxZoom });
  };

  const updateToolbar = () => {
    tab.toolbarEl.classList.remove("hidden");
    tab.toolbarEl.innerHTML = `
      <div class="subtoolbar-group">
        <button class="tb-btn ${st.docxZoom === "fit" ? "active" : ""}" data-role="fit">适应宽度</button>
        <button class="tb-btn" data-role="zout" title="缩小 (Ctrl+滚轮下)">−</button>
        <button class="tb-btn ${st.docxZoom === 1 ? "active" : ""}" data-role="z100">100%</button>
        <button class="tb-btn" data-role="zin" title="放大 (Ctrl+滚轮上)">+</button>
        <span class="tb-label" data-role="docx-zoom-pct">${Math.round(lastDocxScale * 100)}%</span>
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        <span class="tb-label">docx-preview</span>
        ${data.canUseOfficePdf ? `<button class="tb-btn" data-role="office">切 Office 高保真</button>` : ""}
      </div>
    `;
    tab.toolbarEl.querySelector("[data-role='fit']")?.addEventListener("click", () => {
      st.docxZoom = "fit";
      applyScale();
      scheduleSaveTabViewState(tab, { zoomMode: "fit" });
    });
    tab.toolbarEl.querySelector("[data-role='z100']")?.addEventListener("click", () => {
      st.docxZoom = 1;
      applyScale();
      scheduleSaveTabViewState(tab, { zoomMode: "custom", zoom: 1 });
    });
    tab.toolbarEl.querySelector("[data-role='zout']")?.addEventListener("click", () => {
      stepDocxZoom(-0.15);
    });
    tab.toolbarEl.querySelector("[data-role='zin']")?.addEventListener("click", () => {
      stepDocxZoom(0.15);
    });
    tab.toolbarEl.querySelector("[data-role='office']")?.addEventListener("click", () => {
      loadTabContent(tab, { mode: "office" });
    });
  };

  const markDocxUser = () => {
    docxUserMoved = true;
  };
  const restoreDocxScroll = (force = false) => {
    if (!force && docxUserMoved) return;
    if (document.hidden || scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    const vs = tab.viewState;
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
    scheduleSaveTabViewState(tab, {
      scrollY: sy,
      scrollX: sx,
      ratioY: maxY > 0 ? Math.min(1, Math.max(0, Number((sy / maxY).toFixed(4)))) : 0,
      zoomMode: st.docxZoom === "fit" ? "fit" : "custom",
      zoom: typeof st.docxZoom === "number" ? st.docxZoom : undefined,
    });
  };
  const onDocxWheel = createCtrlWheelZoomHandler((step) => stepDocxZoom(step));
  scroll.addEventListener("wheel", onDocxWheel, { passive: false });
  scroll.addEventListener("wheel", markDocxUser, { passive: true });
  scroll.addEventListener("touchstart", markDocxUser, { passive: true });
  scroll.addEventListener("pointerdown", markDocxUser, { passive: true });
  scroll.addEventListener("scroll", onDocxScroll, { passive: true });
  tab.captureViewState = () => {
    if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    const maxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
    const sy = Math.max(0, Math.round(scroll.scrollTop || 0));
    tab.viewState = {
      ...(tab.viewState || {}),
      scrollY: sy,
      scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
      ratioY: maxY > 0 ? Math.min(1, Math.max(0, Number((sy / maxY).toFixed(4)))) : 0,
      zoomMode: st.docxZoom === "fit" ? "fit" : "custom",
      ...(typeof st.docxZoom === "number" ? { zoom: st.docxZoom } : {}),
    };
  };
  tab.restoreViewState = () => {
    applyScale();
    restoreDocxScroll(true);
  };

  updateToolbar();
  requestAnimationFrame(() => {
    applyScale();
    restoreDocxScroll(false);
  });
  const docxSettleTimer = setTimeout(() => {
    if (myGen === tab.loadGen && !docxUserMoved) {
      applyScale();
      restoreDocxScroll(false);
    }
  }, 180);
  const ro = new ResizeObserver(applyScale);
  ro.observe(scroll);
  const disposeDocxPan = attachSpacePan(scroll, { isActive: () => appState.activeTabId === tab.id });
  tab.cleanup = () => {
    disposeDocxPan();
    clearTimeout(docxSettleTimer);
    scroll.removeEventListener("wheel", onDocxWheel);
    scroll.removeEventListener("wheel", markDocxUser);
    scroll.removeEventListener("touchstart", markDocxUser);
    scroll.removeEventListener("pointerdown", markDocxUser);
    scroll.removeEventListener("scroll", onDocxScroll);
    ro.disconnect();
  };
}

// =========================================================================
// 4. PDF Viewer (Lazy IntersectionObserver + RenderTask Cancel per Pane)
// =========================================================================

async function renderPdfViewer(tab, data, meta, myGen = tab.loadGen) {
  const st = tab.state;
  const pdfjs = await ensurePdfJs();
  if (myGen !== tab.loadGen) return;
  const bytes = base64ToUint8Array(data.base64);

  // Always run in bundled worker-free mode to avoid Sidecar CSP worker/blob restrictions
  const pdfDoc = await pdfjs.getDocument({ data: bytes, disableWorker: true }).promise;
  if (myGen !== tab.loadGen) {
    pdfDoc.destroy?.();
    return;
  }

  const numPages = pdfDoc.numPages;
  const scroll = document.createElement("div");
  scroll.className = "pdf-scroll";
  tab.mountEl.appendChild(scroll);

  let cancelled = false;
  let renderGen = 0;
  let io = null;
  let scrollHandler = null;
  let scrollRaf = 0;
  let resizeTimer = null;
  let pdfWheelTimer = null;
  let lastLayoutWidth = 0;
  let lastPdfScale = 1;
  let cachedFirstPage = null;
  let pdfRestoring = false;
  let lastValidAnchor = {
    pageIdx: Number.isInteger(tab.viewState?.pageIdx)
      ? Math.max(0, Math.min(numPages - 1, tab.viewState.pageIdx))
      : 0,
    frac: Number.isFinite(Number(tab.viewState?.pageFrac))
      ? Math.max(0, Math.min(1, Number(tab.viewState.pageFrac)))
      : 0,
  };
  const activeTasks = new Set();
  const pageWraps = [];
  const MAX_RENDERED_CANVASES = 10;
  const MAX_PDF_TOTAL_PIXELS = 12_000_000; // ~48 MB RGBA hard cap across live + in-flight canvases per pane
  const MAX_CONCURRENT_RENDERS = 2;

  function captureScrollAnchor() {
    if (!pageWraps.length) return lastValidAnchor;
    if (scroll.scrollTop <= 0) {
      lastValidAnchor = { pageIdx: 0, frac: 0 };
      return lastValidAnchor;
    }
    const topPos = scroll.scrollTop;
    for (let i = 0; i < pageWraps.length; i++) {
      const top = pageWraps[i].offsetTop;
      const h = Math.max(1, pageWraps[i].offsetHeight);
      if (top + h >= topPos) {
        lastValidAnchor = { pageIdx: i, frac: Math.max(0, Math.min(1, (topPos - top) / h)) };
        return lastValidAnchor;
      }
    }
    lastValidAnchor = { pageIdx: pageWraps.length - 1, frac: 0 };
    return lastValidAnchor;
  }

  function restoreScrollAnchor(anchor) {
    if (!anchor || !pageWraps.length) return;
    const w = pageWraps[Math.max(0, Math.min(pageWraps.length - 1, anchor.pageIdx))];
    if (!w) return;
    pdfRestoring = true;
    scroll.scrollTop = Math.round(w.offsetTop + w.offsetHeight * anchor.frac);
    setTimeout(() => {
      pdfRestoring = false;
    }, 60);
  }

  function isInStrictViewport(wrap) {
    const sr = scroll.getBoundingClientRect();
    const wr = wrap.getBoundingClientRect();
    return wr.bottom > sr.top && wr.top < sr.bottom;
  }

  function cancelPendingRenders() {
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

  const ro = new ResizeObserver(() => {
    if (st.pdfZoom !== "fit") return;
    const cw = scroll.clientWidth;
    if (cw < 120 || Math.abs(cw - lastLayoutWidth) <= 8) return;
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      if (!cancelled && scroll.clientWidth >= 120 && Math.abs(scroll.clientWidth - lastLayoutWidth) > 8) {
        renderAllPages();
      }
    }, 180);
  });

  const syncPdfZoomUi = (displayScale = lastPdfScale) => {
    const pctEl = tab.toolbarEl.querySelector("[data-role='pdf-zoom-pct']");
    if (pctEl) pctEl.textContent = `${Math.round(displayScale * 100)}%`;
    tab.toolbarEl.querySelector("[data-role='fit']")?.classList.toggle("active", st.pdfZoom === "fit");
  };

  const stepPdfZoom = (delta, immediate = false) => {
    const cur = typeof st.pdfZoom === "number" ? st.pdfZoom : lastPdfScale || 1;
    st.pdfZoom = clampZoomStep(cur, delta, 0.4, 3.0);
    lastPdfScale = st.pdfZoom;
    syncPdfZoomUi(st.pdfZoom);
    scheduleSaveTabViewState(tab, { zoomMode: "custom", zoom: st.pdfZoom });
    clearTimeout(pdfWheelTimer);
    if (immediate) {
      renderAllPages();
    } else {
      pdfWheelTimer = setTimeout(() => {
        if (!cancelled) renderAllPages();
      }, 120);
    }
  };

  const onPdfWheel = createCtrlWheelZoomHandler((step) => stepPdfZoom(step, false));
  scroll.addEventListener("wheel", onPdfWheel, { passive: false });
  const disposePdfPan = attachSpacePan(scroll, { isActive: () => appState.activeTabId === tab.id });

  tab.cleanup = () => {
    disposePdfPan();
    cancelled = true;
    renderGen++;
    clearTimeout(resizeTimer);
    clearTimeout(pdfWheelTimer);
    scroll.removeEventListener("wheel", onPdfWheel);
    cancelPendingRenders();
    ro.disconnect();
    pdfDoc.destroy?.();
  };

  async function renderAllPages() {
    const anchor = captureScrollAnchor();
    const curGen = ++renderGen;
    cancelPendingRenders();

    const firstPage = cachedFirstPage || (cachedFirstPage = await pdfDoc.getPage(1));
    if (cancelled || curGen !== renderGen) return;

    scroll.innerHTML = "";
    pageWraps.length = 0;

    const vp1 = firstPage.getViewport({ scale: 1 });
    lastLayoutWidth = scroll.clientWidth;
    const availW = Math.max(200, lastLayoutWidth - 28);
    const scale = st.pdfZoom === "fit" ? Math.min(1.6, availW / vp1.width) : st.pdfZoom;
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
        const page = pageNum === 1 ? firstPage : await pdfDoc.getPage(pageNum);
        if (cancelled || curGen !== renderGen) return;
        const viewport = page.getViewport({ scale });
        wrap.style.width = `${Math.round(viewport.width)}px`;
        wrap.style.height = `${Math.round(viewport.height)}px`;

        const rawPixels = Math.max(1, viewport.width * viewport.height);
        let effDpr = Math.min(dpr, Math.sqrt(MAX_CANVAS_PIXELS / rawPixels));
        let cw = Math.max(1, Math.round(viewport.width * effDpr));
        let ch = Math.max(1, Math.round(viewport.height * effDpr));
        let pagePixels = cw * ch;

        const targetInView = isInStrictViewport(wrap);
        const hasBudget = evictForBudget(pagePixels, wrap, targetInView);
        if (!hasBudget) {
          if (!targetInView) {
            deferredWraps.add(wrap);
            return;
          }
          // Hard ceiling guarantee: even for in-viewport pages, dynamically scale DPR to fit remaining 12MP budget!
          const prevPxCur = allocatedWraps.get(wrap) || 0;
          const availPixels = MAX_PDF_TOTAL_PIXELS - (totalAllocatedPixels - prevPxCur);
          if (availPixels < 150_000) {
            deferredWraps.add(wrap);
            return;
          }
          effDpr = Math.min(effDpr, Math.sqrt(availPixels / rawPixels));
          cw = Math.max(1, Math.floor(viewport.width * effDpr));
          ch = Math.max(1, Math.floor(viewport.height * effDpr));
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
        canvas.style.width = `${Math.round(viewport.width)}px`;
        canvas.style.height = `${Math.round(viewport.height)}px`;

        const ctx = canvas.getContext("2d");
        ctx.setTransform(effDpr, 0, 0, effDpr, 0, 0);
        const task = page.render({ canvasContext: ctx, viewport });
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
        wrap.querySelector(".pdf-page-err")?.remove();
        evictForBudget(0, wrap, true);
      } catch (err) {
        if (reserved) releaseWrapPixels(wrap, true);
        if (err && err.name !== "RenderingCancelledException") {
          console.error(`[rich-preview] PDF page ${pageNum} render error:`, err);
          let errEl = wrap.querySelector(".pdf-page-err");
          if (!errEl) {
            errEl = document.createElement("div");
            errEl.className = "pdf-page-err";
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
        const jumpEl = tab.toolbarEl.querySelector("[data-role='jump']");
        if (jumpEl && document.activeElement !== jumpEl) {
          jumpEl.value = String(a.pageIdx + 1);
        }
        scheduleSaveTabViewState(tab, {
          pageIdx: a.pageIdx,
          pageFrac: Number(a.frac.toFixed(4)),
          scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
          scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
          zoomMode: st.pdfZoom === "fit" ? "fit" : "custom",
          zoom: typeof st.pdfZoom === "number" ? st.pdfZoom : undefined,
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
    for (const w of pageWraps) io.observe(w);
    const initialIdx = Math.max(0, Math.min(pageWraps.length - 1, anchor.pageIdx));
    if (pageWraps[initialIdx]) enqueuePage(initialIdx + 1, pageWraps[initialIdx]);
  }

  const updateToolbar = () => {
    tab.toolbarEl.classList.remove("hidden");
    const engineTag =
      data.sourceKind === "word"
        ? `Office (${data.engine})`
        : data.sourceKind === "ppt"
        ? "LibreOffice PDF"
        : "PDF.js";
    tab.toolbarEl.innerHTML = `
      <div class="subtoolbar-group">
        <span class="tb-label">共 ${numPages} 页</span>
        <input class="tb-input tb-num" data-role="jump" type="number" min="1" max="${numPages}" value="${lastValidAnchor.pageIdx + 1}" />
      </div>
      <div class="subtoolbar-group">
        <button class="tb-btn ${st.pdfZoom === "fit" ? "active" : ""}" data-role="fit">适应宽度</button>
        <button class="tb-btn" data-role="zout" title="缩小 (Ctrl+滚轮下)">−</button>
        <button class="tb-btn" data-role="zin" title="放大 (Ctrl+滚轮上)">+</button>
        <span class="tb-label" data-role="pdf-zoom-pct">${Math.round(lastPdfScale * 100)}%</span>
      </div>
      <div class="subtoolbar-spacer"></div>
      <div class="subtoolbar-group">
        <span class="tb-label">${escapeHtml(engineTag)}</span>
        ${
          data.canUseFastDocx
            ? `<button class="tb-btn" data-role="fast">切极速排版</button>`
            : data.canUseFast
            ? `<button class="tb-btn" data-role="fast">切极速 OOXML</button>`
            : ""
        }
      </div>
    `;
    let lastValidPdfPage = 1;
    tab.toolbarEl.querySelector("[data-role='jump']")?.addEventListener("change", (e) => {
      const n = e.target.valueAsNumber;
      if (!Number.isInteger(n) || n < 1 || n > numPages) {
        e.target.value = String(lastValidPdfPage);
        return;
      }
      lastValidPdfPage = n;
      pageWraps[n - 1]?.scrollIntoView({ behavior: "smooth", block: "start" });
    });
    tab.toolbarEl.querySelector("[data-role='fit']")?.addEventListener("click", () => {
      clearTimeout(pdfWheelTimer);
      st.pdfZoom = "fit";
      syncPdfZoomUi();
      renderAllPages();
      scheduleSaveTabViewState(tab, { zoomMode: "fit" });
    });
    tab.toolbarEl.querySelector("[data-role='zout']")?.addEventListener("click", () => {
      stepPdfZoom(-0.2, true);
    });
    tab.toolbarEl.querySelector("[data-role='zin']")?.addEventListener("click", () => {
      stepPdfZoom(0.2, true);
    });
    tab.toolbarEl.querySelector("[data-role='fast']")?.addEventListener("click", () => {
      loadTabContent(tab, { mode: "fast" });
    });
  };

  tab.captureViewState = () => {
    if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    const a = captureScrollAnchor();
    tab.viewState = {
      ...(tab.viewState || {}),
      pageIdx: a.pageIdx,
      pageFrac: Number(a.frac.toFixed(4)),
      scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
      zoomMode: st.pdfZoom === "fit" ? "fit" : "custom",
      ...(typeof st.pdfZoom === "number" ? { zoom: st.pdfZoom } : {}),
    };
  };
  tab.restoreViewState = () => {
    if (scroll.scrollTop <= 2 && (lastValidAnchor.pageIdx > 0 || lastValidAnchor.frac > 0.01)) {
      restoreScrollAnchor(lastValidAnchor);
    }
  };

  updateToolbar();
  ro.observe(scroll);
  await renderAllPages();
}

// =========================================================================
// 5. High-Speed Excel / CSV Viewer (Per-Pane Isolated Controls)
// =========================================================================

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
  if (s < 0.18) return null;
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

function renderExcelViewer(tab, initialData, meta, myGen = tab.loadGen) {
  const st = tab.state;
  const savedVS = tab.viewState && typeof tab.viewState === "object" ? tab.viewState : null;
  const desiredSheet = st.excelSheet || initialData.activeSheet;
  const desiredPage = Number.isInteger(st.excelPage) && st.excelPage >= 0 ? st.excelPage : 0;
  const sheetDiff =
    Boolean(desiredSheet && desiredSheet !== initialData.activeSheet && (initialData.sheetNames || []).includes(desiredSheet));
  const needsSavedRequery =
    Boolean(savedVS) &&
    (sheetDiff ||
      (desiredPage > 0 && desiredPage !== (initialData.page || 0)) ||
      (st.excelPageSize && st.excelPageSize !== initialData.pageSize) ||
      Boolean(st.excelSearch && !initialData.search) ||
      (st.excelSortCol >= 0 &&
        st.excelSortDir !== "none" &&
        (st.excelSortCol !== initialData.sortCol || st.excelSortDir !== initialData.sortDir)) ||
      (typeof savedVS.xlHasHeader === "boolean" && Boolean(st.excelHasHeader) !== Boolean(initialData.hasHeader)));
  if (needsSavedRequery) {
    st.excelSheet = sheetDiff ? desiredSheet : initialData.activeSheet;
    st.excelPage = desiredPage;
  } else {
    st.excelSheet = initialData.activeSheet;
    st.excelPage = initialData.page || 0;
  }
  const isCsv = Boolean(initialData.isDelimited);

  let currentData = initialData;
  let selectedText = "";
  let selectedTd = null;
  let searchTimer = null;
  let isComposing = false;
  let xlRestoringScroll = false;
  let xlInitialScrollPending = Boolean(
    savedVS && ((Number(savedVS.scrollY) || 0) > 0 || (Number(savedVS.scrollX) || 0) > 0)
  );

  tab.toolbarEl.classList.remove("hidden");
  tab.toolbarEl.innerHTML = `
    <div class="subtoolbar-group">
      <input data-role="search" class="tb-input" style="width:136px;" placeholder="全局搜索全部行..." value="${escapeHtml(st.excelSearch)}" />
      <button class="tb-btn ${st.excelHasHeader ? "active" : ""}" data-role="hdr-toggle" title="将首行固定为冻结列标题">首行表头</button>
      <button class="tb-btn ${st.excelWrapCells ? "active" : ""}" data-role="wrap-toggle" title="切换单行省略或受限换行">${st.excelWrapCells ? "已换行" : "单行紧凑"}</button>
      ${
        isCsv
          ? `<select data-role="delim" class="tb-input" title="分隔符" style="width:82px;padding:0 4px;">
              <option value="auto" ${st.excelDelimiter === "auto" ? "selected" : ""}>自动(${delimiterLabel(initialData.delimiter)})</option>
              <option value="," ${st.excelDelimiter === "," ? "selected" : ""}>逗号 ,</option>
              <option value="\t" ${st.excelDelimiter === "\t" ? "selected" : ""}>制表 Tab</option>
              <option value=";" ${st.excelDelimiter === ";" ? "selected" : ""}>分号 ;</option>
              <option value="|" ${st.excelDelimiter === "|" ? "selected" : ""}>竖线 |</option>
            </select>`
          : ""
      }
    </div>
    <div class="subtoolbar-group">
      <button class="tb-btn" data-role="prev">◀</button>
      <span class="tb-label" data-role="page-lbl">1/1</span>
      <button class="tb-btn" data-role="next">▶</button>
      <select data-role="page-size" class="tb-input" title="每页行数" style="width:72px;padding:0 4px;">
        <option value="50" ${st.excelPageSize === 50 ? "selected" : ""}>50行/页</option>
        <option value="100" ${st.excelPageSize === 100 ? "selected" : ""}>100行/页</option>
        <option value="200" ${st.excelPageSize === 200 ? "selected" : ""}>200行/页</option>
      </select>
    </div>
    <div class="subtoolbar-spacer"></div>
    <button class="tb-btn hidden" data-role="xl-zoom-reset" title="点击恢复 100%（支持 Ctrl+滚轮缩放）">100%</button>
    <span class="tb-label" data-role="stats-lbl"></span>
  `;

  const layout = document.createElement("div");
  layout.className = "excel-layout";

  const formulaBar = document.createElement("div");
  formulaBar.className = "excel-formula-bar";
  formulaBar.innerHTML = `
    <span data-role="cell-ref" class="excel-cell-ref">A1</span>
    <div data-role="cell-fx" class="excel-formula-text">点击单元格查看完整内容 · 点击列标题排序 · 拖动列边界调宽</div>
    <button data-role="copy-cell" class="tb-btn">复制</button>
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
  tab.mountEl.appendChild(layout);

  const xlZoomBtn = tab.toolbarEl.querySelector("[data-role='xl-zoom-reset']");
  const applyXlZoom = () => {
    const z = Number.isFinite(Number(st.excelZoom)) ? Math.min(2, Math.max(0.5, Number(st.excelZoom))) : 1;
    st.excelZoom = z;
    gridCanvas.style.zoom = Math.abs(z - 1) < 0.005 ? "" : String(z);
    if (xlZoomBtn) {
      xlZoomBtn.textContent = `${Math.round(z * 100)}%`;
      xlZoomBtn.classList.toggle("hidden", Math.abs(z - 1) < 0.005);
    }
  };
  applyXlZoom();

  function emitXlState(immediate = false) {
    const z = Number.isFinite(Number(st.excelZoom)) ? Number(st.excelZoom) : 1;
    scheduleSaveTabViewState(
      tab,
      {
        xlSheet: st.excelSheet || "",
        xlPage: st.excelPage || 0,
        xlPageSize: st.excelPageSize || 50,
        xlHasHeader: Boolean(st.excelHasHeader),
        xlWrapCells: Boolean(st.excelWrapCells),
        xlSortCol: st.excelSortCol,
        xlSortDir: st.excelSortDir || "none",
        xlSearch: st.excelSearch || "",
        zoomMode: Math.abs(z - 1) < 0.005 ? "fit" : "custom",
        ...(Math.abs(z - 1) >= 0.005 ? { zoom: z } : {}),
        scrollY: Math.max(0, Math.round(gridScroll.scrollTop || 0)),
        scrollX: Math.max(0, Math.round(gridScroll.scrollLeft || 0)),
      },
      { immediate }
    );
  }

  let querySeq = 0;
  async function queryGridOnly(isInitialRestore = false) {
    const myQuery = ++querySeq;
    const searchSnap = st.excelSearch;
    try {
      const res = await apiPost("/api/preview", {
        path: meta.path,
        mode: tab.mode,
        sheet: st.excelSheet ?? undefined,
        page: st.excelPage,
        pageSize: st.excelPageSize,
        hasHeader: st.excelHasHeader,
        search: searchSnap || undefined,
        sortCol: st.excelSortCol,
        sortDir: st.excelSortDir,
        delimiter: st.excelDelimiter,
        recordRecent: false,
      });
      if (myGen !== tab.loadGen || myQuery !== querySeq) return;
      if (!res.ok) {
        setPaneNotice(tab, res.error || "表格刷新失败");
        return;
      }
      tab.data = res.data;
      st.excelSheet = res.data.activeSheet;
      st.excelPage = res.data.page || 0;
      paintTable(res.data, searchSnap, isInitialRestore);
      if (!isInitialRestore) emitXlState(false);
    } catch (err) {
      if (myGen !== tab.loadGen || myQuery !== querySeq) return;
      setPaneNotice(tab, err instanceof Error ? err.message : String(err));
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
      const btn = document.createElement("button");
      btn.className = "sheet-tab" + (name === data.activeSheet ? " active" : "");
      btn.textContent = name;
      btn.addEventListener("click", () => {
        st.excelSheet = name;
        st.excelPage = 0;
        st.excelSortCol = -1;
        st.excelSortDir = "none";
        st.excelCustomWidths.clear();
        queryGridOnly();
      });
      sheetBar.appendChild(btn);
    }
  }

  function paintTable(data, searchTerm = st.excelSearch, allowSavedScroll = false) {
    currentData = data;
    selectedTd = null;
    selectedText = "";
    const refReset = formulaBar.querySelector("[data-role='cell-ref']");
    const fxReset = formulaBar.querySelector("[data-role='cell-fx']");
    if (refReset) refReset.textContent = "A1";
    if (fxReset) fxReset.textContent = "点击任意单元格查看完整内容 · 点击列标题可排序 · 拖动列边界可调宽";

    const prevBtn = tab.toolbarEl.querySelector("[data-role='prev']");
    const nextBtn = tab.toolbarEl.querySelector("[data-role='next']");
    const pageLbl = tab.toolbarEl.querySelector("[data-role='page-lbl']");
    const statsLbl = tab.toolbarEl.querySelector("[data-role='stats-lbl']");

    if (prevBtn) prevBtn.disabled = data.page <= 0;
    if (nextBtn) nextBtn.disabled = data.page + 1 >= data.totalPages;
    if (pageLbl) pageLbl.textContent = `${(data.page || 0) + 1}/${data.totalPages || 1}`;

    const rows = data.rows || [];
    const matched = data.matchedRows ?? data.totalRows;
    if (statsLbl) {
      const matchPrefix = String(searchTerm || "").trim() ? `命中 ${matched} / ` : "";
      const rangeStr =
        rows.length > 0
          ? `${data.page * data.pageSize + 1}–${data.page * data.pageSize + rows.length} · `
          : "";
      statsLbl.textContent = `${rangeStr}${matchPrefix}共 ${data.totalRows} 行 × ${data.totalCols} 列`;
    }

    renderSheetsBar(data);

    if (data.totalCols === 0 || rows.length === 0) {
      gridCanvas.innerHTML = `<div class="excel-empty-state">${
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
    table.className = "excel-table" + (st.excelWrapCells ? " wrap-cells" : "");

    const rowHdrWidth = 50;
    const widths = (data.colWidths || []).map((w, idx) => st.excelCustomWidths.get(idx) ?? w);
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
    const headerStyles = Array.isArray(data.headerStyles) ? data.headerStyles : [];
    const darkSurface = isDarkExcelSurface(gridScroll || gridCanvas);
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
      if (st.excelSortCol === col) {
        st.excelSortDir =
          st.excelSortDir === "asc" ? "desc" : st.excelSortDir === "desc" ? "none" : "asc";
        if (st.excelSortDir === "none") st.excelSortCol = -1;
      } else {
        st.excelSortCol = col;
        st.excelSortDir = "asc";
      }
      st.excelPage = 0;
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
        st.excelCustomWidths.set(cIdx, nextW);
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
    const searchLower = String(searchTerm || "").trim().toLowerCase();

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
        if (cell && cell.s) applyExcelCellStyle(td, cell.s, darkSurface);
        if (searchLower && txt.toLowerCase().includes(searchLower)) td.classList.add("search-hit");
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
      const refEl = formulaBar.querySelector("[data-role='cell-ref']");
      const fxEl = formulaBar.querySelector("[data-role='cell-fx']");
      if (refEl) refEl.textContent = ref;
      if (fxEl) fxEl.textContent = selectedText || "(空)";
    });

    gridCanvas.replaceChildren(table);
    if (allowSavedScroll && xlInitialScrollPending) {
      xlInitialScrollPending = false;
      const sy = Math.max(0, Math.round(Number(tab.viewState?.scrollY) || 0));
      const sx = Math.max(0, Math.round(Number(tab.viewState?.scrollX) || 0));
      xlRestoringScroll = true;
      requestAnimationFrame(() => {
        gridScroll.scrollTop = sy;
        gridScroll.scrollLeft = sx;
        setTimeout(() => {
          xlRestoringScroll = false;
        }, 60);
      });
    } else {
      gridScroll.scrollTop = 0;
    }
  }

  if (needsSavedRequery) {
    paintTable(initialData, st.excelSearch, false);
    void queryGridOnly(true);
  } else {
    paintTable(initialData, st.excelSearch, true);
  }

  const searchInput = tab.toolbarEl.querySelector("[data-role='search']");
  searchInput?.addEventListener("compositionstart", () => {
    isComposing = true;
  });
  searchInput?.addEventListener("compositionend", (e) => {
    isComposing = false;
    st.excelSearch = e.target.value;
    st.excelPage = 0;
    querySeq++; // Immediately invalidate any in-flight response during debounce window
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => queryGridOnly(), 150);
  });
  searchInput?.addEventListener("input", (e) => {
    if (isComposing) return;
    st.excelSearch = e.target.value;
    st.excelPage = 0;
    querySeq++; // Immediately invalidate any in-flight response during debounce window
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => queryGridOnly(), 160);
  });

  tab.toolbarEl.querySelector("[data-role='hdr-toggle']")?.addEventListener("click", (e) => {
    st.excelHasHeader = !st.excelHasHeader;
    st.excelPage = 0;
    e.currentTarget.classList.toggle("active", st.excelHasHeader);
    queryGridOnly();
  });

  tab.toolbarEl.querySelector("[data-role='wrap-toggle']")?.addEventListener("click", (e) => {
    st.excelWrapCells = !st.excelWrapCells;
    gridCanvas.querySelector(".excel-table")?.classList.toggle("wrap-cells", st.excelWrapCells);
    e.currentTarget.classList.toggle("active", st.excelWrapCells);
    e.currentTarget.textContent = st.excelWrapCells ? "已换行" : "单行紧凑";
    emitXlState(false);
  });

  tab.toolbarEl.querySelector("[data-role='delim']")?.addEventListener("change", (e) => {
    st.excelDelimiter = e.target.value;
    st.excelPage = 0;
    st.excelSortCol = -1;
    st.excelSortDir = "none";
    st.excelCustomWidths.clear();
    queryGridOnly();
  });

  tab.toolbarEl.querySelector("[data-role='page-size']")?.addEventListener("change", (e) => {
    st.excelPageSize = Number(e.target.value) || 50;
    st.excelPage = 0;
    queryGridOnly();
  });

  formulaBar.querySelector("[data-role='copy-cell']")?.addEventListener("click", () => {
    if (selectedText && navigator.clipboard) {
      navigator.clipboard.writeText(selectedText).catch(() => {});
    }
  });

  tab.toolbarEl.querySelector("[data-role='prev']")?.addEventListener("click", () => {
    if (st.excelPage <= 0) return;
    st.excelPage = Math.max(0, st.excelPage - 1);
    queryGridOnly();
  });

  tab.toolbarEl.querySelector("[data-role='next']")?.addEventListener("click", () => {
    if (st.excelPage + 1 >= (currentData.totalPages || 1)) return;
    st.excelPage += 1;
    queryGridOnly();
  });

  xlZoomBtn?.addEventListener("click", () => {
    st.excelZoom = 1;
    applyXlZoom();
    emitXlState(false);
  });

  const onXlWheel = createCtrlWheelZoomHandler((step) => {
    st.excelZoom = clampZoomStep(st.excelZoom || 1, step, 0.5, 2.0);
    applyXlZoom();
    emitXlState(false);
  });
  gridScroll.addEventListener("wheel", onXlWheel, { passive: false });

  const onXlScroll = () => {
    if (xlRestoringScroll || xlInitialScrollPending || document.hidden || gridScroll.clientHeight <= 40 || gridScroll.clientWidth <= 40) return;
    emitXlState(false);
  };
  gridScroll.addEventListener("scroll", onXlScroll, { passive: true });
  tab.captureViewState = () => {
    if (gridScroll.clientHeight <= 40 || gridScroll.clientWidth <= 40) return;
    const z = Number.isFinite(Number(st.excelZoom)) ? Number(st.excelZoom) : 1;
    tab.viewState = {
      ...(tab.viewState || {}),
      xlSheet: st.excelSheet || "",
      xlPage: st.excelPage || 0,
      xlPageSize: st.excelPageSize || 50,
      xlHasHeader: Boolean(st.excelHasHeader),
      xlWrapCells: Boolean(st.excelWrapCells),
      xlSortCol: st.excelSortCol,
      xlSortDir: st.excelSortDir || "none",
      xlSearch: st.excelSearch || "",
      zoomMode: Math.abs(z - 1) < 0.005 ? "fit" : "custom",
      ...(Math.abs(z - 1) >= 0.005 ? { zoom: z } : {}),
      ...(xlInitialScrollPending
        ? {}
        : {
            scrollY: Math.max(0, Math.round(gridScroll.scrollTop || 0)),
            scrollX: Math.max(0, Math.round(gridScroll.scrollLeft || 0)),
          }),
    };
  };
  tab.restoreViewState = () => {
    const vs = tab.viewState;
    if (!vs) return;
    const sy = Math.max(0, Math.round(Number(vs.scrollY) || 0));
    const sx = Math.max(0, Math.round(Number(vs.scrollX) || 0));
    if (sy > 0 || sx > 0) {
      xlRestoringScroll = true;
      gridScroll.scrollTop = sy;
      gridScroll.scrollLeft = sx;
      setTimeout(() => {
        xlRestoringScroll = false;
      }, 60);
    }
  };

  const disposeXlPan = attachSpacePan(gridScroll, { isActive: () => appState.activeTabId === tab.id });
  tab.cleanup = () => {
    disposeXlPan();
    clearTimeout(searchTimer);
    gridScroll.removeEventListener("wheel", onXlWheel);
    gridScroll.removeEventListener("scroll", onXlScroll);
  };
}

// =========================================================================
// 6. Markdown Viewer (DOMPurify Sanitized per Pane)
// =========================================================================

function renderMarkdownViewer(tab, data, meta) {
  clearPaneViewer(tab);
  const st = tab.state;

  tab.toolbarEl.classList.remove("hidden");
  tab.toolbarEl.innerHTML = `
    <div class="subtoolbar-group">
      <button class="tb-btn ${!st.mdShowSource ? "active" : ""}" data-role="md-render">渲染视图</button>
      <button class="tb-btn ${st.mdShowSource ? "active" : ""}" data-role="md-src">源码视图</button>
    </div>
    <div class="subtoolbar-spacer"></div>
    <button class="tb-btn hidden" data-role="md-zoom-reset" title="点击恢复 100%（支持 Ctrl+滚轮缩放）">100%</button>
    <span class="tb-label">${formatBytes(meta.size)}</span>
  `;

  const mdZoomBtn = tab.toolbarEl.querySelector("[data-role='md-zoom-reset']");
  const mdZoomPatch = () => {
    const z = Number.isFinite(Number(st.mdZoom)) ? Math.min(2.5, Math.max(0.5, Number(st.mdZoom))) : 1;
    st.mdZoom = z;
    return Math.abs(z - 1) < 0.005 ? { zoomMode: "fit" } : { zoomMode: "custom", zoom: z };
  };
  const applyMdZoom = (targetEl) => {
    const z = Number.isFinite(Number(st.mdZoom)) ? Math.min(2.5, Math.max(0.5, Number(st.mdZoom))) : 1;
    st.mdZoom = z;
    if (targetEl) targetEl.style.zoom = Math.abs(z - 1) < 0.005 ? "" : String(z);
    if (mdZoomBtn) {
      mdZoomBtn.textContent = `${Math.round(z * 100)}%`;
      mdZoomBtn.classList.toggle("hidden", Math.abs(z - 1) < 0.005);
    }
  };

  tab.toolbarEl.querySelector("[data-role='md-render']")?.addEventListener("click", () => {
    st.mdShowSource = false;
    renderMarkdownViewer(tab, data, meta);
  });
  tab.toolbarEl.querySelector("[data-role='md-src']")?.addEventListener("click", () => {
    st.mdShowSource = true;
    renderMarkdownViewer(tab, data, meta);
  });

  if (st.mdShowSource) {
    const scroll = document.createElement("div");
    scroll.className = "source-scroll";
    const pre = document.createElement("pre");
    pre.className = "source-pre";
    pre.textContent = data.content || "";
    scroll.appendChild(pre);
    tab.mountEl.appendChild(scroll);
    applyMdZoom(pre);
    mdZoomBtn?.addEventListener("click", () => {
      st.mdZoom = 1;
      applyMdZoom(pre);
      scheduleSaveTabViewState(tab, mdZoomPatch());
    });
    const onSrcWheel = createCtrlWheelZoomHandler((step) => {
      st.mdZoom = clampZoomStep(st.mdZoom || 1, step, 0.5, 2.5);
      applyMdZoom(pre);
      scheduleSaveTabViewState(tab, mdZoomPatch());
    });
    scroll.addEventListener("wheel", onSrcWheel, { passive: false });
    const onSrcScroll = () => {
      if (document.hidden || scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
      scheduleSaveTabViewState(tab, { scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)), ...mdZoomPatch() });
    };
    scroll.addEventListener("scroll", onSrcScroll, { passive: true });
    tab.captureViewState = () => {
      if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
      tab.viewState = {
        ...(tab.viewState || {}),
        scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
        ...mdZoomPatch(),
      };
    };
    tab.restoreViewState = () => {
      const sy = Math.max(0, Math.round(Number(tab.viewState?.scrollY) || 0));
      if (sy > 0) scroll.scrollTop = sy;
    };
    const disposeMdSrcPan = attachSpacePan(scroll, { isActive: () => appState.activeTabId === tab.id });
    tab.cleanup = () => {
      disposeMdSrcPan();
      scroll.removeEventListener("wheel", onSrcWheel);
      scroll.removeEventListener("scroll", onSrcScroll);
    };
    if (Number(tab.viewState?.scrollY) > 0) {
      requestAnimationFrame(() => {
        scroll.scrollTop = Number(tab.viewState.scrollY);
      });
    }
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
    const isRemoteMd = Boolean(tab.isRemote || meta.isRemote);
    const MD_SAFE_LINK_RE = /^(?:https?:|mailto:|#)/i;
    const MD_LOCAL_IMG_RE = /^(?:https?:|data:image\/(?:png|jpeg|jpg|gif|webp);base64,[A-Za-z0-9+/=\s]+)$/i;
    const mdAttrHook = (currentNode, hookData) => {
      const rawName = String(hookData.attrName || "").toLowerCase();
      const localName = rawName.includes(":") ? rawName.split(":").pop() : rawName;
      const tagName = String(currentNode?.tagName || "").toLowerCase();
      const val = String(hookData.attrValue || "").trim();
      if (rawName === "xml:base" || localName === "base") {
        hookData.keepAttr = false;
        hookData.attrValue = "";
        return;
      }
      if (localName === "href") {
        if (tagName === "a" || tagName === "area") {
          // Namespaced SVG xlink:href in Markdown only permits internal #fragment; plain href allows https/http/mailto/#
          const allowed = rawName === "href" ? MD_SAFE_LINK_RE.test(val) : STATIC_SAFE_FRAGMENT_RE.test(val);
          if (!allowed) {
            hookData.keepAttr = false;
            hookData.attrValue = "";
          }
          return;
        }
        if (tagName === "image" || tagName === "feimage") {
          if (!STATIC_SAFE_RASTER_DATA_URI_RE.test(val)) {
            hookData.keepAttr = false;
            hookData.attrValue = "";
          }
          return;
        }
        if (!STATIC_STRICT_SVG_ID_REF_RE.test(val)) {
          hookData.keepAttr = false;
          hookData.attrValue = "";
        }
        return;
      }
      if (localName === "src") {
        const allowImg = isRemoteMd ? STATIC_SAFE_RASTER_DATA_URI_RE.test(val) : MD_LOCAL_IMG_RE.test(val);
        if (!(tagName === "img" && allowImg)) {
          hookData.keepAttr = false;
          hookData.attrValue = "";
        }
        return;
      }
      if (STATIC_BLOCKED_URI_ATTRS.has(localName)) {
        hookData.keepAttr = false;
        hookData.attrValue = "";
        return;
      }
      if (STATIC_SVG_URL_REF_ATTRS.has(localName)) {
        const norm = normalizeCssControlEscapes(val);
        if (/(?:^|[^A-Za-z0-9_-])url\s*\(/i.test(norm)) {
          const safeRef = sanitizeSvgUrlRefAttr(val);
          if (safeRef === null) {
            hookData.keepAttr = false;
            hookData.attrValue = "";
          } else {
            hookData.attrValue = safeRef;
          }
        }
      }
    };
    window.DOMPurify.addHook("uponSanitizeAttribute", mdAttrHook);
    try {
      body.innerHTML = window.DOMPurify.sanitize(rawHtml, {
        FORBID_TAGS: [...STATIC_FORBID_TAGS, "style"],
        FORBID_ATTR: [...STATIC_FORBID_ATTR, "style"],
      });
    } finally {
      window.DOMPurify.removeHook("uponSanitizeAttribute", mdAttrHook);
    }
    const XLINK_NS = "http://www.w3.org/1999/xlink";
    body.querySelectorAll("a, area").forEach((a) => {
      const xh = (a.getAttributeNS(XLINK_NS, "href") || a.getAttribute("xlink:href") || "").trim();
      if (xh && !STATIC_SAFE_FRAGMENT_RE.test(xh)) {
        a.removeAttribute("xlink:href");
        a.removeAttributeNS(XLINK_NS, "href");
      }
      const h = (a.getAttribute("href") || "").trim();
      if (!h || h.startsWith("#")) {
        a.removeAttribute("target");
      } else {
        a.setAttribute("rel", "noopener noreferrer");
        a.setAttribute("target", "_blank");
      }
    });
    body.querySelectorAll("table").forEach((tbl) => {
      const wrap = document.createElement("div");
      wrap.className = "md-table-wrap";
      tbl.parentNode?.insertBefore(wrap, tbl);
      wrap.appendChild(tbl);
    });
  } else {
    body.textContent = data.content || "";
  }
  scroll.appendChild(body);
  tab.mountEl.appendChild(scroll);
  applyMdZoom(body);
  mdZoomBtn?.addEventListener("click", () => {
    st.mdZoom = 1;
    applyMdZoom(body);
    scheduleSaveTabViewState(tab, mdZoomPatch());
  });
  const onMdWheel = createCtrlWheelZoomHandler((step) => {
    st.mdZoom = clampZoomStep(st.mdZoom || 1, step, 0.5, 2.5);
    applyMdZoom(body);
    scheduleSaveTabViewState(tab, mdZoomPatch());
  });
  scroll.addEventListener("wheel", onMdWheel, { passive: false });
  const onMdScroll = () => {
    if (document.hidden || scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    const maxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
    const sy = Math.max(0, Math.round(scroll.scrollTop || 0));
    scheduleSaveTabViewState(tab, {
      scrollY: sy,
      ratioY: maxY > 0 ? Math.min(1, Math.max(0, Number((sy / maxY).toFixed(4)))) : 0,
      ...mdZoomPatch(),
    });
  };
  scroll.addEventListener("scroll", onMdScroll, { passive: true });
  tab.captureViewState = () => {
    if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    const maxY = Math.max(0, scroll.scrollHeight - scroll.clientHeight);
    const sy = Math.max(0, Math.round(scroll.scrollTop || 0));
    tab.viewState = {
      ...(tab.viewState || {}),
      scrollY: sy,
      ratioY: maxY > 0 ? Math.min(1, Math.max(0, Number((sy / maxY).toFixed(4)))) : 0,
      ...mdZoomPatch(),
    };
  };
  tab.restoreViewState = () => {
    const sy = Math.max(0, Math.round(Number(tab.viewState?.scrollY) || 0));
    if (sy > 0) scroll.scrollTop = sy;
  };
  const disposeMdPan = attachSpacePan(scroll, { isActive: () => appState.activeTabId === tab.id });
  tab.cleanup = () => {
    disposeMdPan();
    scroll.removeEventListener("wheel", onMdWheel);
    scroll.removeEventListener("scroll", onMdScroll);
  };
  if (Number(tab.viewState?.scrollY) > 0) {
    requestAnimationFrame(() => {
      scroll.scrollTop = Number(tab.viewState.scrollY);
    });
  }
  if (data.truncated) {
    setPaneNotice(tab, "文件较大，当前仅预览前 4 MB 内容。");
  }
}

// =========================================================================
// 7. Image & SVG Viewer (Per-Pane)
// =========================================================================

function renderImageViewer(tab, data, meta) {
  clearPaneViewer(tab);
  const st = tab.state;
  const isSvg = data.kind === "svg";
  const inSvgSource = Boolean(isSvg && st.svgShowSource);

  tab.toolbarEl.classList.remove("hidden");
  tab.toolbarEl.innerHTML = `
    <div class="subtoolbar-group">
      ${
        !inSvgSource
          ? `<button class="tb-btn ${st.imgZoom === "fit" ? "active" : ""}" data-role="fit">适应</button>
      <button class="tb-btn" data-role="zout" title="缩小 (Ctrl+滚轮下)">−</button>
      <button class="tb-btn ${st.imgZoom === 1 ? "active" : ""}" data-role="z100">100%</button>
      <button class="tb-btn" data-role="zin" title="放大 (Ctrl+滚轮上)">+</button>
      <span class="tb-label" data-role="img-zoom-pct"></span>
      <button class="tb-btn ${st.imgChecker ? "active" : ""}" data-role="checker">棋盘底纹</button>`
          : ""
      }
      ${isSvg ? `<button class="tb-btn ${st.svgShowSource ? "active" : ""}" data-role="svg-src">SVG源码</button>` : ""}
    </div>
    <div class="subtoolbar-spacer"></div>
    <span class="tb-label">${formatBytes(meta.size)}</span>
  `;

  tab.toolbarEl.querySelector("[data-role='svg-src']")?.addEventListener("click", () => {
    st.svgShowSource = !st.svgShowSource;
    renderImageViewer(tab, data, meta);
  });

  if (inSvgSource) {
    const scroll = document.createElement("div");
    scroll.className = "source-scroll";
    const pre = document.createElement("pre");
    pre.className = "source-pre";
    pre.textContent = data.content || "";
    scroll.appendChild(pre);
    tab.mountEl.appendChild(scroll);
    let svgSrcZoom = 1;
    const onSvgSrcWheel = createCtrlWheelZoomHandler((step) => {
      svgSrcZoom = clampZoomStep(svgSrcZoom, step, 0.5, 2.5);
      pre.style.zoom = svgSrcZoom === 1 ? "" : String(svgSrcZoom);
    });
    scroll.addEventListener("wheel", onSvgSrcWheel, { passive: false });
    const disposeSvgSrcPan = attachSpacePan(scroll, { isActive: () => appState.activeTabId === tab.id });
    tab.cleanup = () => {
      disposeSvgSrcPan();
      scroll.removeEventListener("wheel", onSvgSrcWheel);
    };
    return;
  }

  const stage = document.createElement("div");
  stage.className = "image-stage" + (st.imgChecker ? " checker" : "");
  const img = document.createElement("img");
  img.src = data.dataUri;
  img.alt = meta.name;

  const getCurrentImgScale = () => {
    if (typeof st.imgZoom === "number" && Number.isFinite(st.imgZoom)) return st.imgZoom;
    if (img.naturalWidth > 0 && img.clientWidth > 0) return img.clientWidth / img.naturalWidth;
    return 1;
  };
  const applyImgZoomAndUi = () => {
    if (st.imgZoom === "fit") {
      img.style.width = "";
      img.style.height = "";
      img.style.maxWidth = "100%";
      img.style.maxHeight = "100%";
    } else {
      img.style.maxWidth = "none";
      img.style.maxHeight = "none";
      const nw = img.naturalWidth || 0;
      if (nw > 0) {
        // Set width only with height:auto so extreme aspect ratios never stretch
        img.style.width = `${Math.max(16, Math.round(nw * st.imgZoom))}px`;
        img.style.height = "auto";
      } else {
        // Fallback for intrinsic-dimensionless SVGs
        const baseW = Math.max(240, stage.clientWidth - 32);
        img.style.width = `${Math.max(32, Math.round(baseW * st.imgZoom))}px`;
        img.style.height = "auto";
      }
    }
    const pctEl = tab.toolbarEl.querySelector("[data-role='img-zoom-pct']");
    if (pctEl) {
      pctEl.textContent = st.imgZoom === "fit" ? "适应" : `${Math.round(st.imgZoom * 100)}%`;
    }
    tab.toolbarEl.querySelector("[data-role='fit']")?.classList.toggle("active", st.imgZoom === "fit");
    tab.toolbarEl
      .querySelector("[data-role='z100']")
      ?.classList.toggle("active", typeof st.imgZoom === "number" && Math.abs(st.imgZoom - 1) < 0.01);
  };
  const stepImgZoom = (delta) => {
    st.imgZoom = clampZoomStep(getCurrentImgScale(), delta, 0.2, 4.0);
    applyImgZoomAndUi();
    scheduleSaveTabViewState(tab, { zoomMode: "custom", zoom: st.imgZoom });
  };

  tab.toolbarEl.querySelector("[data-role='fit']")?.addEventListener("click", () => {
    st.imgZoom = "fit";
    applyImgZoomAndUi();
    scheduleSaveTabViewState(tab, { zoomMode: "fit" });
  });
  tab.toolbarEl.querySelector("[data-role='z100']")?.addEventListener("click", () => {
    st.imgZoom = 1;
    applyImgZoomAndUi();
    scheduleSaveTabViewState(tab, { zoomMode: "custom", zoom: 1 });
  });
  tab.toolbarEl.querySelector("[data-role='zout']")?.addEventListener("click", () => {
    stepImgZoom(-0.25);
  });
  tab.toolbarEl.querySelector("[data-role='zin']")?.addEventListener("click", () => {
    stepImgZoom(0.25);
  });
  tab.toolbarEl.querySelector("[data-role='checker']")?.addEventListener("click", (e) => {
    st.imgChecker = !st.imgChecker;
    stage.classList.toggle("checker", st.imgChecker);
    e.currentTarget.classList.toggle("active", st.imgChecker);
  });

  const onImgWheel = createCtrlWheelZoomHandler((step) => stepImgZoom(step));
  stage.addEventListener("wheel", onImgWheel, { passive: false });
  img.addEventListener("load", applyImgZoomAndUi);
  stage.appendChild(img);
  tab.mountEl.appendChild(stage);
  applyImgZoomAndUi();
  tab.captureViewState = () => {
    tab.viewState = {
      ...(tab.viewState || {}),
      zoomMode: st.imgZoom === "fit" ? "fit" : "custom",
      ...(typeof st.imgZoom === "number" ? { zoom: st.imgZoom } : {}),
    };
  };
  const disposeImgPan = attachSpacePan(stage, { isActive: () => appState.activeTabId === tab.id });
  tab.cleanup = () => {
    disposeImgPan();
    img.removeEventListener("load", applyImgZoomAndUi);
    stage.removeEventListener("wheel", onImgWheel);
  };
}

// =========================================================================
// 8. Text / JSON / Code Fallback Viewer (Per-Pane)
// =========================================================================

function renderTextViewer(tab, data, meta) {
  clearPaneViewer(tab);
  const st = tab.state;
  tab.toolbarEl.classList.remove("hidden");
  tab.toolbarEl.innerHTML = `
    <span class="tb-label">文本 / 代码预览</span>
    <div class="subtoolbar-spacer"></div>
    <button class="tb-btn hidden" data-role="text-zoom-reset" title="点击恢复 100%（支持 Ctrl+滚轮缩放）">100%</button>
    <button class="tb-btn" data-role="copy">复制内容</button>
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
  tab.mountEl.appendChild(scroll);

  const textZoomBtn = tab.toolbarEl.querySelector("[data-role='text-zoom-reset']");
  const textZoomPatch = () => {
    const z = Number.isFinite(Number(st.textZoom)) ? Math.min(2.5, Math.max(0.5, Number(st.textZoom))) : 1;
    st.textZoom = z;
    return Math.abs(z - 1) < 0.005 ? { zoomMode: "fit" } : { zoomMode: "custom", zoom: z };
  };
  const applyTextZoom = () => {
    const z = Number.isFinite(Number(st.textZoom)) ? Math.min(2.5, Math.max(0.5, Number(st.textZoom))) : 1;
    st.textZoom = z;
    pre.style.zoom = Math.abs(z - 1) < 0.005 ? "" : String(z);
    if (textZoomBtn) {
      textZoomBtn.textContent = `${Math.round(z * 100)}%`;
      textZoomBtn.classList.toggle("hidden", Math.abs(z - 1) < 0.005);
    }
  };
  applyTextZoom();
  textZoomBtn?.addEventListener("click", () => {
    st.textZoom = 1;
    applyTextZoom();
    scheduleSaveTabViewState(tab, textZoomPatch());
  });
  const onTextWheel = createCtrlWheelZoomHandler((step) => {
    st.textZoom = clampZoomStep(st.textZoom || 1, step, 0.5, 2.5);
    applyTextZoom();
    scheduleSaveTabViewState(tab, textZoomPatch());
  });
  scroll.addEventListener("wheel", onTextWheel, { passive: false });

  const onTextScroll = () => {
    if (document.hidden || scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    scheduleSaveTabViewState(tab, {
      scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
      ...textZoomPatch(),
    });
  };
  scroll.addEventListener("scroll", onTextScroll, { passive: true });
  tab.captureViewState = () => {
    if (scroll.clientHeight <= 40 || scroll.clientWidth <= 40) return;
    tab.viewState = {
      ...(tab.viewState || {}),
      scrollY: Math.max(0, Math.round(scroll.scrollTop || 0)),
      scrollX: Math.max(0, Math.round(scroll.scrollLeft || 0)),
      ...textZoomPatch(),
    };
  };
  tab.restoreViewState = () => {
    const sy = Math.max(0, Math.round(Number(tab.viewState?.scrollY) || 0));
    const sx = Math.max(0, Math.round(Number(tab.viewState?.scrollX) || 0));
    if (sy > 0) scroll.scrollTop = sy;
    if (sx > 0) scroll.scrollLeft = sx;
  };
  const disposeTextPan = attachSpacePan(scroll, { isActive: () => appState.activeTabId === tab.id });
  tab.cleanup = () => {
    disposeTextPan();
    scroll.removeEventListener("wheel", onTextWheel);
    scroll.removeEventListener("scroll", onTextScroll);
  };
  if (Number(tab.viewState?.scrollY) > 0 || Number(tab.viewState?.scrollX) > 0) {
    requestAnimationFrame(() => {
      if (Number(tab.viewState?.scrollY) > 0) scroll.scrollTop = Number(tab.viewState.scrollY);
      if (Number(tab.viewState?.scrollX) > 0) scroll.scrollLeft = Number(tab.viewState.scrollX);
    });
  }
  if (data.truncated) {
    setPaneNotice(tab, "文本文件较大，当前仅预览前 4 MB 内容。");
  }

  tab.toolbarEl.querySelector("[data-role='copy']")?.addEventListener("click", () => {
    navigator.clipboard?.writeText(displayText).catch(() => {});
  });
}

// =========================================================================
// Local File Upload & Drag-Drop (Supports Dropping Multiple Files at Once!)
// =========================================================================

function bytesToBase64(bytes) {
  let binary = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + step));
  }
  return btoa(binary);
}

function setGlobalLoading(show, msg = "正在加载文件...") {
  if (!els.loadingOverlay) return;
  if (els.loadingText) els.loadingText.textContent = msg;
  els.loadingOverlay.classList.toggle("hidden", !show);
}

async function uploadSingleLocalFile(file) {
  const MAX_LOCAL_UPLOAD_BYTES = 50 * 1024 * 1024;
  if (file.size > MAX_LOCAL_UPLOAD_BYTES) {
    throw new Error("文件超过 50 MB 预览上限。");
  }
  const SINGLE_LIMIT = 1500 * 1024; // <= 1.5 MB single POST
  const CHUNK_BYTES = 1200 * 1024; // ~1.6 MB base64 per chunk -> safe under any Sidecar proxy limit

  if (file.size <= SINGLE_LIMIT) {
    const buf = await file.arrayBuffer();
    const up = await apiPost("/api/upload", {
      filename: file.name,
      base64: bytesToBase64(new Uint8Array(buf)),
    });
    if (!up.ok) throw new Error(up.error || "导入失败");
    return up;
  }

  // Stream chunk-by-chunk via file.slice() so multi-tens-of-MB files never spike browser RAM
  const uploadId = `u_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  const totalChunks = Math.ceil(file.size / CHUNK_BYTES);
  let lastRes = null;
  for (let i = 0; i < totalChunks; i++) {
    const pct = Math.round(((i + 1) / totalChunks) * 100);
    setGlobalLoading(true, `正在导入 ${file.name} (${pct}%)...`);
    const start = i * CHUNK_BYTES;
    const end = Math.min(file.size, start + CHUNK_BYTES);
    const sliceBuf = await file.slice(start, end).arrayBuffer();
    const res = await apiPost("/api/upload-chunk", {
      uploadId,
      filename: file.name,
      chunkIndex: i,
      totalChunks,
      base64: bytesToBase64(new Uint8Array(sliceBuf)),
    });
    if (!res.ok) throw new Error(res.error || "分块上传失败");
    lastRes = res;
  }
  if (!lastRes || !lastRes.path) throw new Error("文件上传未完成。");
  return lastRes;
}

async function handleLocalBrowserFiles(fileList) {
  const all = Array.from(fileList || []);
  if (all.length === 0) return;
  const maxTabs = appState.settings.maxOpenTabs || 3;
  const files = all.slice(0, maxTabs);
  const skipped = all.length - files.length;
  if (skipped > 0) {
    showGlobalNotice(`本次选择了 ${all.length} 个文件，已按窗口上限 (${maxTabs}) 仅载入前 ${files.length} 个，跳过其余 ${skipped} 个。`, 6000);
  }
  for (const file of files) {
    try {
      setGlobalLoading(true, `正在导入 ${file.name}...`);
      const up = await uploadSingleLocalFile(file);
      setGlobalLoading(false);
      const rendered = await openFile(up.path, { mode: "auto", forceReload: true });
      if (rendered) {
        showToast(`已载入预览：${file.name}`);
      } else {
        showToast(`已导入但预览失败：${file.name}`, 3500);
      }
    } catch (err) {
      setGlobalLoading(false);
      showGlobalNotice(`导入 ${file.name} 失败：${err instanceof Error ? err.message : err}`, 6000);
    }
  }
}

// =========================================================================
// Auto-Update UI & Post-Upgrade Live Reload
// =========================================================================

function renderUpdateUi(status) {
  if (!status) return;
  appState.updateStatus = status;
  if (els.updateCurrentVer) {
    els.updateCurrentVer.textContent = `v${status.currentVersion || BOOT.version || "1.6.17"}`;
  }
  if (els.chkAutoUpdate && typeof status.autoUpdate === "boolean") {
    els.chkAutoUpdate.checked = status.autoUpdate;
  }
  const hasUpdate = Boolean(status.updateAvailable);
  els.btnSettings?.classList.toggle("has-update", hasUpdate);
  if (els.btnUpdatePill) {
    els.btnUpdatePill.classList.toggle("hidden", !hasUpdate);
    if (hasUpdate) {
      els.btnUpdatePill.textContent = `⬆ v${status.latestVersion}`;
      els.btnUpdatePill.title = `发现新版本 v${status.latestVersion}（当前 v${status.currentVersion}），点击打开更新面板`;
    }
  }
  if (els.btnApplyUpdate) {
    els.btnApplyUpdate.classList.toggle("hidden", !hasUpdate);
    els.btnApplyUpdate.disabled = Boolean(status.isUpdating);
    els.btnApplyUpdate.textContent = status.isUpdating
      ? "正在更新..."
      : hasUpdate
      ? `立即更新至 v${status.latestVersion}`
      : "立即更新";
  }
  if (els.btnCheckUpdate) {
    els.btnCheckUpdate.disabled = Boolean(status.isChecking || status.isUpdating);
    els.btnCheckUpdate.textContent = status.isChecking ? "检查中..." : "检查更新";
  }
  if (els.updateStatusText) {
    if (status.isUpdating) {
      els.updateStatusText.textContent = "正在下载并校验更新包，请稍候...";
    } else if (status.isChecking) {
      els.updateStatusText.textContent = "正在连接 GitHub 检查最新版本...";
    } else if (hasUpdate) {
      els.updateStatusText.textContent = `发现新版本 v${status.latestVersion}（当前 v${status.currentVersion}），支持一键无感更新。`;
    } else if (status.lastError) {
      els.updateStatusText.textContent = `上次检查提示：${status.lastError}`;
    } else if (status.checkedAt) {
      const t = new Date(status.checkedAt).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
      els.updateStatusText.textContent = `已是最新版本（上次检查 ${t}）`;
    } else {
      els.updateStatusText.textContent = `当前版本 v${status.currentVersion || BOOT.version}，支持自动检查 GitHub 发布。`;
    }
  }
}

async function refreshUpdateStatus() {
  try {
    const res = await apiGet("/api/update-status");
    if (res && res.currentVersion) renderUpdateUi(res);
  } catch {
    // ignore
  }
}

async function checkUpdateNow() {
  if (els.btnCheckUpdate) {
    els.btnCheckUpdate.disabled = true;
    els.btnCheckUpdate.textContent = "检查中...";
  }
  if (els.updateStatusText) els.updateStatusText.textContent = "正在连接 GitHub 检查最新版本...";
  try {
    const res = await apiPost("/api/check-update", { force: true });
    renderUpdateUi(res);
    if (res.updateAvailable) {
      showToast(`发现新版本 v${res.latestVersion}！`);
    } else if (res.ok) {
      showToast(`已是最新版本 v${res.currentVersion}`);
    } else if (res.error) {
      showToast(`检查更新失败：${res.error}`);
    }
  } catch (err) {
    if (els.updateStatusText) {
      els.updateStatusText.textContent = `检查更新失败：${err instanceof Error ? err.message : err}`;
    }
  } finally {
    if (els.btnCheckUpdate) {
      els.btnCheckUpdate.disabled = false;
      els.btnCheckUpdate.textContent = "检查更新";
    }
  }
}

function waitForRestartAndReload(targetVersion) {
  let attempts = 0;
  const poll = async () => {
    attempts++;
    try {
      const h = await apiGet("/api/health");
      if (h && h.ok && (!targetVersion || h.version === targetVersion)) {
        window.location.reload();
        return;
      }
    } catch {
      // sidecar restarting
    }
    if (attempts < 28) {
      setTimeout(poll, 700);
    } else {
      if (els.updateStatusText) {
        els.updateStatusText.textContent = `已安装 v${targetVersion}，请手动刷新面板或重启插件以生效。`;
      }
      showGlobalNotice(`已安装 v${targetVersion}，等待自动重载超时，请手动重新打开侧边栏生效。`, 7000);
    }
  };
  setTimeout(poll, 900);
}

async function applyUpdateNow() {
  if (els.btnApplyUpdate) {
    els.btnApplyUpdate.disabled = true;
    els.btnApplyUpdate.textContent = "正在更新...";
  }
  if (els.updateStatusText) els.updateStatusText.textContent = "正在下载更新包并执行安全校验...";
  try {
    const res = await apiPost("/api/apply-update", {});
    if (res.ok) {
      showToast(res.message || `已升级至 v${res.currentVersion}`);
      if (els.updateStatusText) {
        els.updateStatusText.textContent = res.restarting
          ? res.message || `已升级至 v${res.currentVersion}，正在重载...`
          : `已升级至 v${res.currentVersion}，重启服务或重新打开侧边栏生效。`;
      }
      if (res.restarting) {
        waitForRestartAndReload(res.currentVersion);
      } else {
        await refreshUpdateStatus();
      }
      return;
    }
    showGlobalNotice(res.message || "更新未执行", 5000);
    await refreshUpdateStatus();
  } catch (err) {
    showGlobalNotice(`更新失败：${err instanceof Error ? err.message : err}`, 5000);
    await refreshUpdateStatus();
  }
}

// =========================================================================
// Live Sync (Agent MCP Push & Settings Sync) + Multi-Pane Hot-Reload Polling
// =========================================================================

async function pollStateAndWatch() {
  try {
    const st = await apiGet("/api/state");
    if (st.ok) {
      if (st.capabilities && !appState.capabilities) {
        appState.capabilities = st.capabilities;
        renderEngineFooter(st.capabilities);
      }
      if (st.settings) {
        const changed =
          st.settings.maxOpenTabs !== appState.settings.maxOpenTabs ||
          st.settings.layoutMode !== appState.settings.layoutMode ||
          Boolean(st.settings.autoUpdate !== false) !== Boolean(appState.settings.autoUpdate !== false) ||
          Boolean(st.settings.defaultTrustHtmlInteractive !== false) !==
            Boolean(appState.settings.defaultTrustHtmlInteractive !== false);
        if (changed) {
          applySettings(st.settings, false);
        }
      }
      if (typeof st.seq === "number" && st.seq > appState.lastSeenSeq) {
        const isFirst = appState.lastSeenSeq === -1;
        appState.lastSeenSeq = st.seq;
        if (st.activeFile && (!isFirst || appState.tabs.length === 0)) {
          await openFile(st.activeFile, { mode: st.preferredMode || "auto", forceReload: true });
          return;
        }
      }
    }
  } catch {
    // ignore transient poll error
  }

  if (appState.autoReload && appState.tabs.length > 0) {
    const toWatch =
      appState.settings.layoutMode === "split"
        ? [...appState.tabs]
        : [getActiveTab()].filter(Boolean);
    for (const tab of toWatch) {
      if (tab.isRemote) continue;
      const watchId = tab.id;
      const watchPath = tab.path;
      const watchGen = tab.loadGen;
      const watchMtime = tab.mtimeMs;
      if (!watchPath || !watchMtime) continue;
      try {
        const w = await apiPost("/api/watch", { path: watchPath });
        const liveTab = appState.tabs.find((t) => t.id === watchId);
        if (!liveTab || liveTab.path !== watchPath || liveTab.loadGen !== watchGen) continue;
        if (w.ok && w.exists && w.mtimeMs && liveTab.mtimeMs === watchMtime && w.mtimeMs !== watchMtime) {
          await loadTabContent(liveTab, { mode: liveTab.mode, silent: true });
        }
      } catch {
        // ignore
      }
    }
  }
}

// =========================================================================
// Event Wiring & Bootstrap
// =========================================================================

els.btnToggleDrawer?.addEventListener("click", () => setDrawerOpen(!appState.drawerOpen));
els.btnEmptyDrawer?.addEventListener("click", () => setDrawerOpen(true));
els.btnEmptyPick?.addEventListener("keydown", (e) => {
  if (e.key === "Enter" || e.key === " ") {
    e.preventDefault();
    els.filePicker?.click();
  }
});

els.pathForm?.addEventListener("submit", (e) => {
  e.preventDefault();
  const val = els.pathInput?.value.trim() || "";
  if (val) openFile(val, { mode: "auto", explicitUserPath: true });
});

els.filePicker?.setAttribute("multiple", "true");
els.filePicker?.addEventListener("change", (e) => {
  const files = e.target.files ? Array.from(e.target.files) : [];
  e.target.value = "";
  if (files.length > 0) {
    handleLocalBrowserFiles(files);
  }
});

els.btnUpdatePill?.addEventListener("click", (e) => {
  e.stopPropagation();
  toggleSettingsPopover(true);
});

els.chkDefaultTrustHtml?.addEventListener("change", (e) => {
  applySettings({ defaultTrustHtmlInteractive: Boolean(e.target.checked) }, true);
});

els.chkAutoUpdate?.addEventListener("change", (e) => {
  applySettings({ autoUpdate: Boolean(e.target.checked) }, true);
});

// One-way nonce-authenticated iframe postMessage bridge for HTML clipboard-write, Ctrl+wheel zoom, and local external http(s) link opening
let lastSidecarBridgeOpenAt = 0;
let lastSidecarBridgeCopyAt = 0;
let lastSidecarBridgeNotifyAt = 0;
let lastSidecarBridgeZoomAt = 0;
window.addEventListener("message", (ev) => {
  const d = ev.data;
  if (!d || typeof d !== "object" || typeof d.__rpBridge !== "string" || !d.__rpBridge) return;
  // Telemetry-only reading-position sync (nonce-authenticated against any mounted tab iframe so blur/pagehide/tab-switch flushes succeed!)
  if (d.type === "view-state") {
    let vsTab = null;
    for (const t of appState.tabs) {
      const ifr = t.mountEl?.querySelector("iframe.html-iframe");
      if (ifr && ifr.contentWindow && ifr.contentWindow === ev.source && ifr._rpBridgeToken === d.__rpBridge) {
        vsTab = t;
        break;
      }
    }
    if (!vsTab) return;
    const sy = Number(d.scrollY);
    const sx = Number(d.scrollX);
    const ry = Number(d.ratioY);
    const hash = typeof d.hash === "string" && /^#[^\s\u0000-\u001f\u007f]{1,240}$/.test(d.hash) ? d.hash : "";
    scheduleSaveTabViewState(
      vsTab,
      {
        scrollY: Number.isFinite(sy) ? Math.min(5_000_000, Math.max(0, Math.round(sy))) : 0,
        scrollX: Number.isFinite(sx) ? Math.min(5_000_000, Math.max(0, Math.round(sx))) : 0,
        ratioY: Number.isFinite(ry) ? Math.min(1, Math.max(0, Number(ry.toFixed(4)))) : 0,
        hash,
        htmlMode: vsTab.state.htmlViewMode,
        zoomMode: vsTab.state.htmlZoom === "fit" ? "fit" : "custom",
        zoom: typeof vsTab.state.htmlZoom === "number" ? vsTab.state.htmlZoom : undefined,
      },
      { immediate: Boolean(d.immediate), fromIframe: true }
    );
    return;
  }
  // Nonce-authenticated Ctrl/Cmd+wheel zoom forwarding from a visible interactive HTML iframe
  // (allowed on hover without prior click focus; rate-limited & clamped; zero privilege impact)
  if (d.type === "wheel-zoom") {
    let zTab = null;
    for (const t of getVisibleTabs()) {
      const ifr = t.mountEl?.querySelector("iframe.html-iframe");
      if (ifr && ifr.contentWindow && ifr.contentWindow === ev.source && ifr._rpBridgeToken === d.__rpBridge) {
        zTab = t;
        break;
      }
    }
    if (!zTab || typeof zTab.applyWheelZoom !== "function") return;
    const now = performance.now();
    if (lastSidecarBridgeZoomAt > 0 && now - lastSidecarBridgeZoomAt < 25) return;
    const rawDelta = Number(d.delta);
    if (!Number.isFinite(rawDelta) || rawDelta === 0) return;
    lastSidecarBridgeZoomAt = now;
    const clampedDelta = Math.max(-0.25, Math.min(0.25, rawDelta));
    zTab.applyWheelZoom(clampedDelta, true);
    return;
  }
  // Nonce-authenticated Space + Drag / Arrow outer-pan overflow from a visible interactive HTML iframe
  if (d.type === "space-pan") {
    if (document.hidden) return;
    let pTab = null;
    for (const t of getVisibleTabs()) {
      const ifr = t.mountEl?.querySelector("iframe.html-iframe");
      if (ifr && ifr.contentWindow && ifr.contentWindow === ev.source && ifr._rpBridgeToken === d.__rpBridge) {
        pTab = t;
        break;
      }
    }
    if (!pTab || typeof pTab.applySpacePan !== "function") return;
    const rawDx = Number(d.dx);
    const rawDy = Number(d.dy);
    const dx = Number.isFinite(rawDx) ? Math.max(-500, Math.min(500, rawDx)) : 0;
    const dy = Number.isFinite(rawDy) ? Math.max(-500, Math.min(500, rawDy)) : 0;
    if (dx === 0 && dy === 0) return;
    pTab.applySpacePan(dx, dy);
    return;
  }
  // Strictly accept privileged actions ONLY from a currently visible & focused HTML iframe (never background tabs or unfocused panes!)
  const visibleTabs = getVisibleTabs();
  let matchedIframe = null;
  let matchedTab = null;
  for (const t of visibleTabs) {
    const ifr = t.mountEl?.querySelector("iframe.html-iframe");
    if (ifr && ifr.contentWindow && ifr.contentWindow === ev.source && ifr._rpBridgeToken === d.__rpBridge) {
      matchedIframe = ifr;
      matchedTab = t;
      break;
    }
  }
  if (!matchedIframe) return;
  if (document.activeElement !== matchedIframe) return;
  const isRemoteFrame = Boolean(matchedIframe._rpIsRemote);
  const parentUserActive = !navigator.userActivation || Boolean(navigator.userActivation.isActive);

  if (d.type === "clipboard-notify" && d.ok) {
    if (!d.userActivated || !parentUserActive) return;
    const now = performance.now();
    if (lastSidecarBridgeNotifyAt > 0 && now - lastSidecarBridgeNotifyAt < 300) return;
    lastSidecarBridgeNotifyAt = now;
    showToast("已复制到剪贴板 ✓", 2200);
    return;
  }

  if (d.type === "clipboard-write") {
    const id = typeof d.id === "string" ? d.id : "";
    const text = typeof d.text === "string" ? d.text : "";
    const replyToken = matchedIframe._rpReplyToken || "";
    const reply = (ok, error = "") => {
      try {
        if (matchedIframe.contentWindow && replyToken) {
          // Strictly use separate replyToken — NEVER echo write-only bridgeToken back into the iframe!
          matchedIframe.contentWindow.postMessage({ __rpReply: replyToken, type: "clipboard-result", id, ok, error }, "*");
        }
      } catch {
        // ignore
      }
    };
    if (!d.userActivated || !parentUserActive) {
      reply(false, "需要用户主动点击才能写入剪贴板。");
      return;
    }
    if (!text || text.length > 1024 * 1024 || new TextEncoder().encode(text).length > 1024 * 1024) {
      reply(false, "复制文本为空或超出 1 MiB 限制。");
      return;
    }
    const now = performance.now();
    if (lastSidecarBridgeCopyAt > 0 && now - lastSidecarBridgeCopyAt < 150) {
      reply(false, "操作过于频繁");
      return;
    }
    lastSidecarBridgeCopyAt = now;
    void (async () => {
      // Remote SSH HTML NEVER invokes OS backend clipboard fallback; browser clipboard only!
      const ok = await copyTextSafe(text, { allowBackendFallback: !isRemoteFrame });
      reply(ok, ok ? "" : "剪贴板写入受限");
      showToast(ok ? "已复制到剪贴板 ✓" : "复制失败，请手动 Ctrl+C", 2400);
    })();
    return;
  }

  if (d.type === "open-link") {
    // Strictly block external URL bridge for remote SSH HTML!
    if (isRemoteFrame) return;
    if (!d.userActivated || !parentUserActive) return;
    const now = performance.now();
    if (lastSidecarBridgeOpenAt > 0 && now - lastSidecarBridgeOpenAt < 300) return;
    const safeUrl = parseSafeExternalHttpUrl(d.url);
    if (!safeUrl) return;
    lastSidecarBridgeOpenAt = now;
    void (async () => {
      const ok = await openExternalUrlSafe(safeUrl);
      showToast(ok ? "已在浏览器中打开外部链接 ↗" : "打开链接失败，请复制 URL 在浏览器中打开", 2600);
    })();
    return;
  }

  if (d.type === "open-local-link") {
    // Strictly block local link navigation for remote SSH HTML!
    if (isRemoteFrame || !matchedTab || matchedTab.isRemote || !matchedTab.path) return;
    if (!d.userActivated || !parentUserActive) return;
    const now = performance.now();
    if (lastSidecarBridgeOpenAt > 0 && now - lastSidecarBridgeOpenAt < 300) return;
    const rawHref = typeof d.href === "string" ? d.href.trim() : "";
    if (!rawHref || rawHref.length > 2048) return;
    lastSidecarBridgeOpenAt = now;
    const basePath = matchedTab.path;
    void (async () => {
      try {
        const res = await apiPost("/api/resolve-link", { basePath, href: rawHref });
        if (res.ok && res.path) {
          const opened = await openFile(res.path, {
            mode: "auto",
            ...(res.hash ? { initialHash: res.hash } : {}),
          });
          if (opened) {
            showToast(`已打开「${res.name || "目标文件"}」`, 2000);
          }
        } else {
          showToast(res.error || "无法打开该本地链接", 3200);
        }
      } catch (err) {
        showToast(err instanceof Error ? err.message : "本地链接跳转失败", 3200);
      }
    })();
  }
});

els.btnCheckUpdate?.addEventListener("click", () => {
  void checkUpdateNow();
});

els.btnApplyUpdate?.addEventListener("click", () => {
  void applyUpdateNow();
});

els.btnAutoReload.addEventListener("click", () => {
  appState.autoReload = !appState.autoReload;
  els.btnAutoReload.classList.toggle("active", appState.autoReload);
  els.btnAutoReload.title = appState.autoReload
    ? "文件保存时自动热刷新（已开启）"
    : "文件保存时自动热刷新（已暂停）";
});

els.btnRefresh.addEventListener("click", () => {
  const active = getActiveTab();
  if (active) {
    loadTabContent(active, { mode: active.mode, forceRefresh: Boolean(active.isRemote) });
  } else {
    refreshFileLists();
  }
});

els.btnCopyActivePath.addEventListener("click", async () => {
  const active = getActiveTab();
  if (!active) return;
  const ok = await copyTextSafe(active.path);
  showToast(ok ? `已复制${active.isRemote ? "远程" : "绝对"}路径：${active.path}` : "复制失败");
});

els.btnOpenExternal.addEventListener("click", () => {
  const active = getActiveTab();
  if (active) revealInExplorer(active.path);
});

els.btnToggleAllFiles?.addEventListener("click", () => {
  appState.showAllFiles = !appState.showAllFiles;
  els.btnToggleAllFiles.classList.toggle("active", appState.showAllFiles);
  els.btnToggleAllFiles.textContent = appState.showAllFiles ? "全部文件 ✓" : "全部文件";
  refreshFileLists();
});

// Close context menu on outside click / Escape / blur / scroll
document.addEventListener("click", (e) => {
  if (els.fileContextMenu && !els.fileContextMenu.classList.contains("hidden") && !els.fileContextMenu.contains(e.target)) {
    closeContextMenu();
  }
});
window.addEventListener("blur", closeContextMenu);
window.addEventListener("keydown", (e) => {
  if (e.key === "Escape") closeContextMenu();
});

// Settings Popover Controls
const toggleSettingsPopover = (force) => {
  const open =
    typeof force === "boolean" ? force : els.settingsPopover.classList.contains("hidden");
  els.settingsPopover.classList.toggle("hidden", !open);
  els.btnSettings.classList.toggle("active", open);
  if (open) {
    syncSettingsUi();
    void refreshUpdateStatus();
  }
};

els.btnSettings.addEventListener("click", (e) => {
  e.stopPropagation();
  toggleSettingsPopover();
});
els.btnTabQuota.addEventListener("click", (e) => {
  e.stopPropagation();
  toggleSettingsPopover();
});
els.btnCloseSettings.addEventListener("click", () => toggleSettingsPopover(false));
document.addEventListener("click", (e) => {
  if (
    els.settingsPopover &&
    !els.settingsPopover.classList.contains("hidden") &&
    !els.settingsPopover.contains(e.target) &&
    !els.btnSettings?.contains(e.target) &&
    !els.btnTabQuota?.contains(e.target) &&
    !els.btnUpdatePill?.contains(e.target)
  ) {
    toggleSettingsPopover(false);
  }
});

els.btnMaxTabsMinus.addEventListener("click", () => {
  applySettings({ maxOpenTabs: appState.settings.maxOpenTabs - 1 }, true);
});
els.btnMaxTabsPlus.addEventListener("click", () => {
  applySettings({ maxOpenTabs: appState.settings.maxOpenTabs + 1 }, true);
});
els.settingMaxTabsRange.addEventListener("input", (e) => {
  els.settingMaxTabsVal.textContent = e.target.value;
});
els.settingMaxTabsRange.addEventListener("change", (e) => {
  applySettings({ maxOpenTabs: Number(e.target.value) }, true);
});

els.btnLayoutTabs.addEventListener("click", () => applySettings({ layoutMode: "tabs" }, true));
els.btnLayoutSplit.addEventListener("click", () => applySettings({ layoutMode: "split" }, true));
els.btnSetLayoutTabs.addEventListener("click", () => applySettings({ layoutMode: "tabs" }, true));
els.btnSetLayoutSplit.addEventListener("click", () => applySettings({ layoutMode: "split" }, true));
els.btnCloseUnpinned.addEventListener("click", () => {
  closeAllUnpinnedTabs();
  toggleSettingsPopover(false);
});

els.drawerSearch.addEventListener("input", (e) => {
  appState.filterQuery = e.target.value;
  renderFileLists();
});

els.filterPills.querySelectorAll(".pill").forEach((pill) => {
  pill.addEventListener("click", () => {
    appState.filterCat = pill.dataset.cat;
    els.filterPills
      .querySelectorAll(".pill")
      .forEach((p) => p.classList.toggle("active", p === pill));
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

els.btnRefreshSshHosts?.addEventListener("click", () => {
  void refreshSshHosts();
});
els.sshHostSelect?.addEventListener("change", () => {
  appState.sshActiveHost = els.sshHostSelect.value || "";
  resetSshDrawerResults();
});
els.sshPathInput?.addEventListener("input", () => {
  resetSshDrawerResults();
});
els.sshBrowseForm?.addEventListener("submit", (e) => {
  e.preventDefault();
  void browseSshRemote();
});
els.btnSshOpenFile?.addEventListener("click", () => {
  openSshFileDirect();
});

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "b") {
    e.preventDefault();
    setDrawerOpen(!appState.drawerOpen);
  }
});

// Drag & Drop handlers (supports dropping multiple files at once!)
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
  const files = e.dataTransfer?.files;
  if (files && files.length > 0) handleLocalBrowserFiles(files);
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
  if (document.hidden) {
    for (const t of getVisibleTabs()) {
      void captureAndFlushTab(t);
    }
    return;
  }
  requestAnimationFrame(() => {
    for (const t of getVisibleTabs()) {
      try {
        t.restoreViewState?.();
      } catch {
        // ignore
      }
    }
  });
  if (!pollInFlight) {
    clearTimeout(pollTimer);
    pollInFlight = true;
    pollStateAndWatch().finally(() => {
      pollInFlight = false;
      scheduleNextPoll();
    });
  }
});
window.addEventListener("pagehide", () => {
  for (const t of getVisibleTabs()) {
    void captureAndFlushTab(t);
  }
});
try {
  if (typeof ResizeObserver === "function" && document.documentElement) {
    let sidecarCollapsed = false;
    const sidecarVisRo = new ResizeObserver((entries) => {
      const r = entries?.[0]?.contentRect;
      if (!r) return;
      const collapsed = r.width < 40 || r.height < 40;
      if (collapsed && !sidecarCollapsed) {
        sidecarCollapsed = true;
        for (const t of getVisibleTabs()) {
          void captureAndFlushTab(t);
        }
      } else if (!collapsed && sidecarCollapsed) {
        sidecarCollapsed = false;
        requestAnimationFrame(() => {
          for (const t of getVisibleTabs()) {
            try {
              t.restoreViewState?.();
            } catch {
              // ignore
            }
          }
        });
      }
    });
    sidecarVisRo.observe(document.documentElement);
  }
} catch {
  // ignore
}

async function boot() {
  setDrawerOpen(appState.drawerOpen);
  syncSettingsUi();
  try {
    if (window.sidecar && typeof window.sidecar.onWorkspaceChange === "function") {
      window.sidecar.onWorkspaceChange((uris) => {
        if (Array.isArray(uris) && uris.length > 0) {
          void refreshFileLists(uris);
        }
      });
    }
  } catch {
    // ignore
  }
  await Promise.all([refreshFileLists(), refreshSshHosts(), pollStateAndWatch(), refreshUpdateStatus()]);
  scheduleNextPoll();
}

window.addEventListener("error", (ev) => {
  if (ev?.message) showGlobalNotice(`界面异常：${ev.message}`, 6000);
});

boot();
})();

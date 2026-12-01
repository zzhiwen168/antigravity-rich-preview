import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";

const MAX_RECENT = 30;
const MAX_CACHE_ENTRIES = 60;
const MAX_UPLOADS = 25;

let resolvedPaths = null;

function tryPrepareDir(baseDir) {
  try {
    fs.mkdirSync(baseDir, { recursive: true });
    const cacheDir = path.join(baseDir, "cache");
    const uploadsDir = path.join(baseDir, "uploads");
    fs.mkdirSync(cacheDir, { recursive: true });
    fs.mkdirSync(uploadsDir, { recursive: true });
    // Verify actual write permission
    const probe = path.join(baseDir, `.probe_${process.pid}_${Date.now()}`);
    fs.writeFileSync(probe, "1", "utf8");
    fs.unlinkSync(probe);
    return {
      dataDir: baseDir,
      cacheDir,
      uploadsDir,
      stateFile: path.join(baseDir, "state.json"),
    };
  } catch {
    return null;
  }
}

export function getDataPaths() {
  if (resolvedPaths) return resolvedPaths;
  const candidates = [
    process.env.RICH_PREVIEW_DATA_DIR,
    path.join(os.homedir(), ".gemini", "antigravity", "sidecar_data", "rich-preview"),
    path.join(os.tmpdir(), "antigravity-rich-preview"),
  ].filter(Boolean);

  for (const dir of candidates) {
    const ok = tryPrepareDir(dir);
    if (ok) {
      resolvedPaths = ok;
      return resolvedPaths;
    }
  }
  // Last-resort in-memory paths (should never be reached if temp dir works)
  const fallback = path.join(os.tmpdir(), "antigravity-rich-preview");
  resolvedPaths = {
    dataDir: fallback,
    cacheDir: path.join(fallback, "cache"),
    uploadsDir: path.join(fallback, "uploads"),
    stateFile: path.join(fallback, "state.json"),
  };
  return resolvedPaths;
}

export function ensureDataDirs() {
  return getDataPaths();
}

export function normalizeFilePath(input) {
  if (!input || typeof input !== "string") return "";
  let p = input.trim().replace(/^["']|["']$/g, "");
  if (!p) return "";
  if (p.toLowerCase().startsWith("file://")) {
    try {
      const u = new URL(p);
      p = decodeURIComponent(u.pathname);
      if (process.platform === "win32" && /^\/[A-Za-z]:/.test(p)) {
        p = p.slice(1);
      }
    } catch {
      p = p.replace(/^file:\/\/\/?/i, "");
      if (process.platform === "win32" && /^\/[A-Za-z]:/.test(p)) {
        p = p.slice(1);
      }
    }
  }
  return path.resolve(p);
}

export function defaultState() {
  return {
    seq: 0,
    activeFile: null,
    preferredMode: "auto",
    workspaceRoots: [],
    recentFiles: [],
    updatedAt: new Date().toISOString(),
  };
}

export function readState() {
  const { stateFile } = getDataPaths();
  try {
    if (!fs.existsSync(stateFile)) return defaultState();
    const raw = fs.readFileSync(stateFile, "utf8");
    const parsed = JSON.parse(raw);
    return {
      ...defaultState(),
      ...parsed,
      workspaceRoots: Array.isArray(parsed.workspaceRoots) ? parsed.workspaceRoots : [],
      recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles : [],
    };
  } catch {
    return defaultState();
  }
}

export function writeState(nextState) {
  const { stateFile } = getDataPaths();
  try {
    const tmp = `${stateFile}.${process.pid}.${Date.now()}.tmp`;
    fs.writeFileSync(tmp, JSON.stringify(nextState, null, 2), "utf8");
    fs.renameSync(tmp, stateFile);
  } catch {
    // non-fatal if storage temporarily read-only
  }
  return nextState;
}

export function setActiveFile(filePath, options = {}) {
  const normalized = normalizeFilePath(filePath);
  if (!normalized) return readState();
  const state = readState();
  const mode = options.mode || "auto";
  const ext = path.extname(normalized).toLowerCase();
  const name = path.basename(normalized);
  const now = new Date().toISOString();

  const recent = [
    { path: normalized, name, ext, openedAt: now },
    ...state.recentFiles.filter(
      (item) => item && item.path && item.path.toLowerCase() !== normalized.toLowerCase()
    ),
  ].slice(0, MAX_RECENT);

  let roots = state.workspaceRoots;
  if (options.workspaceRoot) {
    const normRoot = normalizeFilePath(options.workspaceRoot);
    if (normRoot && !roots.some((r) => r.toLowerCase() === normRoot.toLowerCase())) {
      roots = [normRoot, ...roots].slice(0, 12);
    }
  }

  return writeState({
    ...state,
    seq: (Number(state.seq) || 0) + 1,
    activeFile: normalized,
    preferredMode: mode,
    workspaceRoots: roots,
    recentFiles: recent,
    updatedAt: now,
  });
}

export function recordRecentFile(filePath) {
  const normalized = normalizeFilePath(filePath);
  if (!normalized) return readState();
  const state = readState();
  const ext = path.extname(normalized).toLowerCase();
  const name = path.basename(normalized);
  const now = new Date().toISOString();
  const recent = [
    { path: normalized, name, ext, openedAt: now },
    ...state.recentFiles.filter(
      (item) => item && item.path && item.path.toLowerCase() !== normalized.toLowerCase()
    ),
  ].slice(0, MAX_RECENT);
  return writeState({
    ...state,
    recentFiles: recent,
    updatedAt: now,
  });
}

export function mergeWorkspaceRoots(newRoots = []) {
  const state = readState();
  const existing = new Map();
  for (const r of [...newRoots, ...state.workspaceRoots]) {
    const norm = normalizeFilePath(r);
    if (!norm) continue;
    try {
      if (fs.existsSync(norm) && fs.statSync(norm).isDirectory()) {
        existing.set(norm.toLowerCase(), norm);
      }
    } catch {
      // ignore inaccessible roots
    }
  }
  const merged = Array.from(existing.values()).slice(0, 12);
  const changed =
    merged.length !== state.workspaceRoots.length ||
    merged.some((v, i) => v !== state.workspaceRoots[i]);
  if (!changed) return state;
  return writeState({
    ...state,
    workspaceRoots: merged,
    updatedAt: new Date().toISOString(),
  });
}

export function saveUploadedFile(filename, buffer) {
  const { uploadsDir } = getDataPaths();
  const safeBase = path
    .basename(filename || "uploaded-file")
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, "_");
  const stamp = crypto.randomBytes(4).toString("hex");
  const dest = path.join(uploadsDir, `${Date.now()}_${stamp}_${safeBase}`);
  fs.writeFileSync(dest, buffer);
  pruneDirectory(uploadsDir, MAX_UPLOADS);
  return dest;
}

export function pruneCache() {
  const { cacheDir } = getDataPaths();
  pruneDirectory(cacheDir, MAX_CACHE_ENTRIES);
}

function pruneDirectory(dirPath, maxEntries) {
  try {
    const entries = fs.readdirSync(dirPath).map((name) => {
      const full = path.join(dirPath, name);
      try {
        const st = fs.statSync(full);
        return { full, mtimeMs: st.mtimeMs };
      } catch {
        return { full, mtimeMs: 0 };
      }
    });
    if (entries.length <= maxEntries) return;
    entries.sort((a, b) => b.mtimeMs - a.mtimeMs);
    for (const stale of entries.slice(maxEntries)) {
      try {
        fs.rmSync(stale.full, { recursive: true, force: true });
      } catch {
        // ignore busy cache entry
      }
    }
  } catch {
    // ignore
  }
}

import fs from "node:fs";
import path from "node:path";
import { getDataPaths, normalizeFilePath } from "./shared-state.mjs";
import { isPathInsideDir, isSensitivePath, safeRealpath } from "./path-auth.mjs";

export const CATEGORY_BY_EXT = {
  ".html": "html",
  ".htm": "html",
  ".xhtml": "html",
  ".pptx": "ppt",
  ".ppt": "ppt",
  ".docx": "word",
  ".doc": "word",
  ".rtf": "word",
  ".xlsx": "excel",
  ".xls": "excel",
  ".xlsm": "excel",
  ".ods": "excel",
  ".csv": "excel",
  ".tsv": "excel",
  ".pdf": "pdf",
  ".md": "markdown",
  ".markdown": "markdown",
  ".svg": "image",
  ".png": "image",
  ".jpg": "image",
  ".jpeg": "image",
  ".webp": "image",
  ".gif": "image",
  ".bmp": "image",
  ".ico": "image",
  ".avif": "image",
  ".json": "code",
  ".xml": "code",
  ".yaml": "code",
  ".yml": "code",
  ".txt": "code",
};

const SKIP_DIRS = new Set([
  "node_modules",
  ".git",
  ".hg",
  ".svn",
  ".next",
  ".nuxt",
  ".svelte-kit",
  "dist",
  "build",
  "out",
  "target",
  "__pycache__",
  ".venv",
  "venv",
  ".tox",
  ".cache",
  ".parcel-cache",
  ".turbo",
  "coverage",
  ".idea",
  ".vscode",
  "$recycle.bin",
  "system volume information",
]);

export function classifyFile(filePath) {
  const ext = path.extname(filePath || "").toLowerCase();
  return CATEGORY_BY_EXT[ext] || "code";
}

export function scanWorkspaces(roots = [], options = {}) {
  const maxDepth = options.maxDepth ?? 5;
  const maxFiles = options.maxFiles ?? 400;
  const includeCode = Boolean(options.includeCode);
  const includeAll = Boolean(options.includeAll);
  const query = (options.query || "").trim().toLowerCase();

  const results = [];
  const seen = new Set();
  const { cacheDir } = getDataPaths();
  const remoteCacheRoot = path.join(cacheDir, "remote_ssh");
  const realRemoteCacheRoot = safeRealpath(remoteCacheRoot);
  const isInRemoteCache = (p) => {
    try {
      if (isPathInsideDir(p, remoteCacheRoot) || isPathInsideDir(p, realRemoteCacheRoot)) return true;
      const rp = safeRealpath(p);
      return isPathInsideDir(rp, remoteCacheRoot) || isPathInsideDir(rp, realRemoteCacheRoot);
    } catch {
      return true;
    }
  };

  for (const rawRoot of roots) {
    const root = normalizeFilePath(rawRoot);
    if (!root || isInRemoteCache(root)) continue;
    let st;
    try {
      st = fs.statSync(root);
    } catch {
      continue;
    }
    if (!st.isDirectory()) continue;

    const stack = [{ dir: root, depth: 0 }];
    while (stack.length > 0 && results.length < maxFiles) {
      const { dir, depth } = stack.pop();
      if (isInRemoteCache(dir)) continue;
      let dirents;
      try {
        dirents = fs.readdirSync(dir, { withFileTypes: true });
      } catch {
        continue;
      }

      for (const entry of dirents) {
        if (results.length >= maxFiles) break;
        const name = entry.name;
        if (!name || name.startsWith("~$")) continue; // skip Office temp lock files

        const full = path.join(dir, name);
        if (isInRemoteCache(full)) continue;
        if (entry.isDirectory()) {
          if (depth < maxDepth && !SKIP_DIRS.has(name.toLowerCase())) {
            stack.push({ dir: full, depth: depth + 1 });
          }
          continue;
        }
        if (!entry.isFile()) continue;

        const ext = path.extname(name).toLowerCase();
        let category = CATEGORY_BY_EXT[ext];
        if (!category) {
          if (!includeAll) continue;
          category = "code";
        }
        if (category === "code" && !includeCode && !includeAll) continue;
        if (isSensitivePath(full)) continue;

        const key = full.toLowerCase();
        if (seen.has(key)) continue;
        seen.add(key);

        const relPath = path.relative(root, full);
        if (query && !name.toLowerCase().includes(query) && !relPath.toLowerCase().includes(query)) {
          continue;
        }

        let fileStat;
        try {
          fileStat = fs.statSync(full);
        } catch {
          continue;
        }

        results.push({
          path: full,
          name,
          relPath,
          root,
          rootName: path.basename(root) || root,
          ext,
          category,
          size: fileStat.size,
          mtimeMs: fileStat.mtimeMs,
        });
      }
    }
  }

  results.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return results;
}

import fs from "node:fs";
import net from "node:net";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import { spawn } from "node:child_process";

const MAX_RECENT = 30;
const MAX_CACHE_ENTRIES = 60;
const MAX_UPLOADS = 25;
const MAX_UPLOADS_BYTES = 200 * 1024 * 1024;
const MAX_BLOBS = 40;
const MAX_BLOBS_BYTES = 120 * 1024 * 1024;
export const DEFAULT_MAX_OPEN_TABS = 3;
export const MIN_OPEN_TABS = 1;
export const MAX_OPEN_TABS_LIMIT = 8;

let resolvedPaths = null;

function tryPrepareDir(baseDir) {
  try {
    fs.mkdirSync(baseDir, { recursive: true });
    const cacheDir = path.join(baseDir, "cache");
    const remoteCacheDir = path.join(cacheDir, "remote_ssh");
    const uploadsDir = path.join(baseDir, "uploads");
    const locksDir = path.join(baseDir, "locks");
    fs.mkdirSync(cacheDir, { recursive: true });
    fs.mkdirSync(remoteCacheDir, { recursive: true });
    fs.mkdirSync(uploadsDir, { recursive: true });
    fs.mkdirSync(locksDir, { recursive: true });
    const probe = path.join(baseDir, `.probe_${process.pid}_${Date.now()}`);
    fs.writeFileSync(probe, "1", "utf8");
    fs.unlinkSync(probe);
    return {
      dataDir: baseDir,
      cacheDir,
      remoteCacheDir,
      uploadsDir,
      locksDir,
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
  const fallback = path.join(os.tmpdir(), "antigravity-rich-preview");
  resolvedPaths = {
    dataDir: fallback,
    cacheDir: path.join(fallback, "cache"),
    remoteCacheDir: path.join(fallback, "cache", "remote_ssh"),
    uploadsDir: path.join(fallback, "uploads"),
    locksDir: path.join(fallback, "locks"),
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

// Synchronous short cross-process lock for state.json read-modify-write
function sleepSync(ms) {
  const arr = new Int32Array(new SharedArrayBuffer(4));
  Atomics.wait(arr, 0, 0, ms);
}

export function withSyncFileLock(lockName, fn, options = {}) {
  const { locksDir } = getDataPaths();
  fs.mkdirSync(locksDir, { recursive: true });
  const lockPath = path.join(locksDir, `${lockName}.lock`);
  const timeoutMs = options.timeoutMs ?? 5000;
  const staleMs = options.staleMs ?? 15000;
  const deadline = Date.now() + timeoutMs;

  let acquired = false;
  while (Date.now() < deadline) {
    try {
      const fd = fs.openSync(lockPath, "wx");
      try {
        fs.writeFileSync(fd, JSON.stringify({ pid: process.pid, ts: Date.now() }), "utf8");
      } finally {
        fs.closeSync(fd);
      }
      acquired = true;
      break;
    } catch (err) {
      if (err && err.code === "EEXIST") {
        try {
          const st = fs.statSync(lockPath);
          if (Date.now() - st.mtimeMs > staleMs) {
            fs.unlinkSync(lockPath);
            continue;
          }
        } catch {
          continue;
        }
        sleepSync(20);
        continue;
      }
      break;
    }
  }

  try {
    return fn();
  } finally {
    if (acquired) {
      try {
        fs.unlinkSync(lockPath);
      } catch {
        // ignore
      }
    }
  }
}

function isProcessAlive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err?.code === "EPERM";
  }
}

async function tryAcquireKernelSocketLock(socketPath) {
  return new Promise((resolve, reject) => {
    const server = net.createServer();
    server.unref?.();
    const onError = (err) => {
      try {
        server.close();
      } catch {}
      if (err && (err.code === "EADDRINUSE" || err.code === "EACCES")) {
        resolve(null);
      } else {
        reject(err);
      }
    };
    server.once("error", onError);
    server.listen({ path: socketPath, exclusive: true }, () => {
      server.removeListener("error", onError);
      resolve(server);
    });
  });
}

function tryAcquireDarwinKernelFlock(lockPath) {
  return new Promise((resolve) => {
    // Use macOS built-in Perl Fcntl flock(LOCK_EX|LOCK_NB): OS kernel holds the lock on the fd and auto-releases on SIGKILL!
    const script =
      'use Fcntl qw(:flock); open(my $fh, ">>", $ARGV[0]) or exit(2); flock($fh, LOCK_EX | LOCK_NB) or exit(1); $|=1; print "OK\\n"; scalar <STDIN>;';
    let child;
    try {
      child = spawn("/usr/bin/perl", ["-e", script, lockPath], { stdio: ["pipe", "pipe", "ignore"] });
    } catch {
      resolve({ status: "unavailable" });
      return;
    }
    let settled = false;
    const finish = (res) => {
      if (settled) return;
      settled = true;
      resolve(res);
    };
    let out = "";
    child.stdout.on("data", (d) => {
      out += d.toString("utf8");
      if (out.includes("OK")) {
        finish({
          status: "acquired",
          release: () =>
            new Promise((r) => {
              const t = setTimeout(() => {
                try {
                  child.kill("SIGKILL");
                } catch {}
                r();
              }, 1500);
              child.once("exit", () => {
                clearTimeout(t);
                r();
              });
              try {
                child.stdin.end();
              } catch {
                try {
                  child.kill("SIGTERM");
                } catch {}
              }
            }),
        });
      }
    });
    child.once("error", () => finish({ status: "unavailable" }));
    child.once("exit", (code) => {
      finish(code === 1 ? { status: "busy" } : { status: "unavailable" });
    });
  });
}

export async function withAsyncFileLock(lockName, fn, options = {}) {
  const { locksDir } = getDataPaths();
  fs.mkdirSync(locksDir, { recursive: true });
  const timeoutMs = options.timeoutMs ?? 90000;
  const deadline = Date.now() + timeoutMs;

  // Primary OS-kernel-enforced mutex on Windows (named pipe) & Linux (abstract namespace socket):
  // The kernel strictly forbids two holders AND automatically releases the lock on process crash/SIGKILL!
  const scopeHash = crypto
    .createHash("sha256")
    .update(`${path.resolve(locksDir).toLowerCase()}|${lockName}`)
    .digest("hex")
    .slice(0, 24);
  const kernelLockPath =
    process.platform === "win32"
      ? `\\\\.\\pipe\\antigravity-rich-preview-${scopeHash}`
      : process.platform === "linux"
      ? `\0antigravity-rich-preview-${scopeHash}`
      : null;

  if (kernelLockPath) {
    let server = null;
    while (Date.now() < deadline) {
      server = await tryAcquireKernelSocketLock(kernelLockPath);
      if (server) break;
      await new Promise((r) => setTimeout(r, 120));
    }
    if (!server) {
      throw new Error(`Timed out waiting for cross-process lock: ${lockName}`);
    }
    try {
      return await fn();
    } finally {
      await new Promise((resolve) => {
        try {
          server.close(() => resolve());
        } catch {
          resolve();
        }
      });
    }
  }

  // macOS (darwin): OS-kernel flock(LOCK_EX | LOCK_NB) auto-released by kernel on crash/SIGKILL!
  const lockPath = path.join(locksDir, `${lockName}.lock`);
  if (process.platform === "darwin") {
    let releaseFlock = null;
    let flockSupported = true;
    while (Date.now() < deadline) {
      const attempt = await tryAcquireDarwinKernelFlock(lockPath);
      if (attempt.status === "acquired") {
        releaseFlock = attempt.release;
        break;
      }
      if (attempt.status === "unavailable") {
        flockSupported = false;
        break;
      }
      await new Promise((r) => setTimeout(r, 120));
    }
    if (flockSupported) {
      if (!releaseFlock) {
        throw new Error(`Timed out waiting for cross-process lock: ${lockName}`);
      }
      try {
        return await fn();
      } finally {
        await releaseFlock();
      }
    }
  }

  // Generic fallback: non-preempting O_EXCL lockfile (never races to delete another holder's lock)
  const lockToken = `${process.pid}:${Date.now()}:${crypto.randomBytes(6).toString("hex")}`;
  let acquired = false;
  while (Date.now() < deadline) {
    try {
      const fd = fs.openSync(lockPath, "wx");
      try {
        fs.writeFileSync(fd, JSON.stringify({ pid: process.pid, ts: Date.now(), token: lockToken }), "utf8");
      } finally {
        fs.closeSync(fd);
      }
      acquired = true;
      break;
    } catch (err) {
      if (err && err.code === "EEXIST") {
        await new Promise((r) => setTimeout(r, 120));
        continue;
      }
      throw err;
    }
  }
  if (!acquired) {
    throw new Error(`Timed out waiting for cross-process lock: ${lockName}`);
  }
  try {
    return await fn();
  } finally {
    try {
      const parsed = JSON.parse(fs.readFileSync(lockPath, "utf8"));
      if (parsed?.token === lockToken) {
        fs.unlinkSync(lockPath);
      }
    } catch {
      // ignore
    }
  }
}

export function normalizeSettings(raw = {}) {
  const n = Number(raw?.maxOpenTabs);
  const maxOpenTabs = Number.isFinite(n)
    ? Math.max(MIN_OPEN_TABS, Math.min(MAX_OPEN_TABS_LIMIT, Math.round(n)))
    : DEFAULT_MAX_OPEN_TABS;
  const layoutMode = raw?.layoutMode === "split" ? "split" : "tabs";
  const autoUpdate = raw?.autoUpdate !== false;
  return { maxOpenTabs, layoutMode, autoUpdate };
}

export function defaultState() {
  return {
    seq: 0,
    activeFile: null,
    activeFileRemote: null,
    preferredMode: "auto",
    workspaceRoots: [],
    recentFiles: [],
    sessionTabs: [],
    updateInfo: {
      checkedAt: null,
      latestVersion: null,
      releaseUrl: null,
      releaseNotes: "",
      downloadUrl: null,
      lastUpdatedAt: null,
      lastError: null,
    },
    settings: normalizeSettings(),
    updatedAt: new Date().toISOString(),
  };
}

export function readState() {
  const { stateFile } = getDataPaths();
  if (!fs.existsSync(stateFile)) return defaultState();
  try {
    const raw = fs.readFileSync(stateFile, "utf8");
    const parsed = JSON.parse(raw);
    const base = defaultState();
    return {
      ...base,
      ...parsed,
      workspaceRoots: Array.isArray(parsed.workspaceRoots) ? parsed.workspaceRoots : [],
      recentFiles: Array.isArray(parsed.recentFiles) ? parsed.recentFiles : [],
      sessionTabs: Array.isArray(parsed.sessionTabs) ? parsed.sessionTabs : [],
      updateInfo: {
        ...base.updateInfo,
        ...(parsed.updateInfo && typeof parsed.updateInfo === "object" ? parsed.updateInfo : {}),
      },
      settings: normalizeSettings(parsed.settings),
    };
  } catch (err) {
    // Preserve corrupt state file for debugging instead of silently losing it
    try {
      fs.renameSync(stateFile, `${stateFile}.corrupt.${Date.now()}`);
    } catch {
      // ignore
    }
    return defaultState();
  }
}

export function saveUpdateInfo(partial = {}) {
  return withSyncFileLock("state", () => {
    const state = readState();
    return writeState({
      ...state,
      updateInfo: {
        ...state.updateInfo,
        ...(partial || {}),
      },
      updatedAt: new Date().toISOString(),
    });
  });
}

export function saveSessionTabs(tabs = []) {
  return withSyncFileLock("state", () => {
    const state = readState();
    const cleaned = (Array.isArray(tabs) ? tabs : [])
      .filter((t) => t && typeof t.resourceUri === "string" && t.resourceUri)
      .slice(0, MAX_OPEN_TABS_LIMIT)
      .map((t) => ({
        resourceUri: t.resourceUri,
        name: String(t.name || "Untitled"),
        ext: String(t.ext || ""),
        blobPath: t.blobPath || null,
        isText: Boolean(t.isText),
        pinned: Boolean(t.pinned),
        lastUsedAt: Number(t.lastUsedAt) || Date.now(),
      }));
    return writeState({
      ...state,
      sessionTabs: cleaned,
      updatedAt: new Date().toISOString(),
    });
  });
}

export function updateSettings(partial = {}, options = {}) {
  return withSyncFileLock("state", () => {
    const state = readState();
    const merged = normalizeSettings({ ...state.settings, ...(partial || {}) });
    return writeState(
      {
        ...state,
        settings: merged,
        updatedAt: new Date().toISOString(),
      },
      { throwOnError: Boolean(options.throwOnError) }
    );
  });
}

export function writeState(nextState, { throwOnError = false } = {}) {
  const { stateFile } = getDataPaths();
  const tmp = `${stateFile}.${process.pid}.${Date.now()}.${crypto.randomBytes(3).toString("hex")}.tmp`;
  try {
    fs.writeFileSync(tmp, JSON.stringify(nextState, null, 2), "utf8");
    fs.renameSync(tmp, stateFile);
    return nextState;
  } catch (err) {
    try {
      if (fs.existsSync(tmp)) fs.unlinkSync(tmp);
    } catch {
      // ignore
    }
    if (throwOnError) throw err;
    return nextState;
  }
}

const SSH_HOST_RE = /^[A-Za-z0-9][A-Za-z0-9._-]{0,252}$/;
const SSH_USER_RE = /^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/;

function sanitizeRemoteMeta(remote) {
  if (!remote || typeof remote !== "object") return null;
  const host = String(remote.host || "").trim();
  if (!host || !SSH_HOST_RE.test(host)) return null;
  const rawUser = remote.user ? String(remote.user).trim() : null;
  const user = rawUser && SSH_USER_RE.test(rawUser) ? rawUser : null;
  if (rawUser && !user) return null;
  const rawPort = remote.port !== undefined && remote.port !== null && remote.port !== "" ? Number(remote.port) : null;
  const port = rawPort !== null && Number.isInteger(rawPort) && rawPort >= 1 && rawPort <= 65535 ? rawPort : null;
  if (rawPort !== null && port === null) return null;
  const rawRemotePath = remote.realRemotePath ?? remote.remotePath ?? "";
  const remotePath = typeof rawRemotePath === "string" ? rawRemotePath : "";
  if (
    !remotePath ||
    remotePath.length > 2048 ||
    /[\x00-\x1f\x7f]/.test(remotePath) ||
    !(remotePath.startsWith("/") || remotePath === "~" || remotePath.startsWith("~/"))
  ) {
    return null;
  }
  let encodedUriPath;
  if (remotePath === "~" || remotePath.startsWith("~/")) {
    const tail = remotePath === "~" ? "" : remotePath.slice(2);
    encodedUriPath =
      "/~" +
      (tail
        ? "/" +
          tail
            .split("/")
            .map((seg) => encodeURIComponent(seg))
            .join("/")
        : "");
  } else {
    // Match ssh-remote.mjs lossless encoding: literal "/~/..." encodes leading "~" as "%7E" so "~/" and "/~/" stay distinct!
    encodedUriPath = remotePath
      .split("/")
      .map((seg, idx) => {
        const enc = encodeURIComponent(seg);
        if (idx === 1 && seg === "~") return "%7E";
        return enc;
      })
      .join("/");
  }
  const displayUri =
    user || port
      ? `ssh://${user ? `${user}@` : ""}${host}${port ? `:${port}` : ""}${encodedUriPath}`
      : `${host}:${remotePath}`;
  const canonicalKey = `${user || ""}@${host.toLowerCase()}:${port || ""}|${remotePath}`;
  const name = remote.name ? String(remote.name) : path.posix.basename(remotePath) || "remote-file";
  return { host, user, port, remotePath, displayUri, canonicalKey, name };
}

function recentEntryDedupKey(item) {
  if (!item || !item.path) return "";
  if (item.isRemote || item.remote) {
    const clean = sanitizeRemoteMeta(item.remote);
    if (clean) return `ssh:${clean.canonicalKey}`;
    return `ssh_raw:${String(item.path)}`;
  }
  return process.platform === "win32" ? `local:${String(item.path).toLowerCase()}` : `local:${String(item.path)}`;
}

export function setActiveFile(filePath, options = {}) {
  const remoteMeta = options.remote ? sanitizeRemoteMeta(options.remote) : null;
  if (options.remote && !remoteMeta) {
    throw new Error("Invalid remote file metadata.");
  }
  const normalized = remoteMeta ? remoteMeta.displayUri : normalizeFilePath(filePath);
  if (!normalized) return readState();
  return withSyncFileLock("state", () => {
    const state = readState();
    const mode = options.mode || "auto";
    const rawName = remoteMeta?.name || path.basename(normalized);
    const name = remoteMeta
      ? rawName
      : rawName
          .replace(/^\d{12,15}_[0-9a-f]{6,10}_/i, "")
          .replace(/^[0-9a-f]{14}_/i, "") || rawName;
    const ext = path.extname(name).toLowerCase();
    const now = new Date().toISOString();

    const recentEntry = {
      path: normalized,
      name,
      ext,
      openedAt: now,
      ...(remoteMeta ? { remote: remoteMeta, isRemote: true, canonicalKey: remoteMeta.canonicalKey } : {}),
    };
    const targetKey = recentEntryDedupKey(recentEntry);

    const recent = [
      recentEntry,
      ...state.recentFiles.filter((item) => item && item.path && recentEntryDedupKey(item) !== targetKey),
    ].slice(0, MAX_RECENT);

    let roots = state.workspaceRoots;
    if (!remoteMeta && options.workspaceRoot) {
      const normRoot = normalizeFilePath(options.workspaceRoot);
      if (normRoot && !roots.some((r) => r.toLowerCase() === normRoot.toLowerCase())) {
        roots = [normRoot, ...roots].slice(0, 12);
      }
    }

    return writeState(
      {
        ...state,
        seq: (Number(state.seq) || 0) + 1,
        activeFile: normalized,
        activeFileRemote: remoteMeta,
        preferredMode: mode,
        workspaceRoots: roots,
        recentFiles: recent,
        updatedAt: now,
      },
      { throwOnError: Boolean(options.throwOnError) }
    );
  });
}

export function recordRecentFile(filePath, options = {}) {
  const remoteMeta = options.remote ? sanitizeRemoteMeta(options.remote) : null;
  if (options.remote && !remoteMeta) return readState();
  const normalized = remoteMeta ? remoteMeta.displayUri : normalizeFilePath(filePath);
  if (!normalized) return readState();
  return withSyncFileLock("state", () => {
    const state = readState();
    const rawName = remoteMeta?.name || path.basename(normalized);
    const name = remoteMeta
      ? rawName
      : rawName
          .replace(/^\d{12,15}_[0-9a-f]{6,10}_/i, "")
          .replace(/^[0-9a-f]{14}_/i, "") || rawName;
    const ext = path.extname(name).toLowerCase();
    const now = new Date().toISOString();
    const recentEntry = {
      path: normalized,
      name,
      ext,
      openedAt: now,
      ...(remoteMeta ? { remote: remoteMeta, isRemote: true, canonicalKey: remoteMeta.canonicalKey } : {}),
    };
    const targetKey = recentEntryDedupKey(recentEntry);
    const recent = [
      recentEntry,
      ...state.recentFiles.filter((item) => item && item.path && recentEntryDedupKey(item) !== targetKey),
    ].slice(0, MAX_RECENT);
    return writeState({
      ...state,
      recentFiles: recent,
      updatedAt: now,
    });
  });
}

export function mergeWorkspaceRoots(newRoots = []) {
  return withSyncFileLock("state", () => {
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
  pruneDirectory(uploadsDir, MAX_UPLOADS, MAX_UPLOADS_BYTES);
  return dest;
}

export function pruneMcpBlobs() {
  const { cacheDir } = getDataPaths();
  const blobsDir = path.join(cacheDir, "mcp_blobs");
  if (fs.existsSync(blobsDir)) {
    pruneDirectory(blobsDir, MAX_BLOBS, MAX_BLOBS_BYTES);
  }
}

export function pruneCache() {
  const { cacheDir } = getDataPaths();
  pruneDirectory(cacheDir, MAX_CACHE_ENTRIES, 400 * 1024 * 1024, new Set(["mcp_blobs", "remote_ssh"]));
  pruneMcpBlobs();
}

function getEntrySize(fullPath) {
  try {
    const st = fs.statSync(fullPath);
    if (st.isFile()) return st.size;
    if (st.isDirectory()) {
      let total = 0;
      for (const name of fs.readdirSync(fullPath)) {
        total += getEntrySize(path.join(fullPath, name));
      }
      return total;
    }
  } catch {
    // ignore
  }
  return 0;
}

function pruneDirectory(dirPath, maxEntries, maxBytes = Infinity, skipNames = new Set()) {
  try {
    const entries = fs
      .readdirSync(dirPath)
      .filter((name) => !skipNames.has(name) && !name.startsWith(".tmp_"))
      .map((name) => {
        const full = path.join(dirPath, name);
        try {
          const st = fs.statSync(full);
          return { full, mtimeMs: st.mtimeMs, size: getEntrySize(full) };
        } catch {
          return { full, mtimeMs: 0, size: 0 };
        }
      });

    entries.sort((a, b) => b.mtimeMs - a.mtimeMs);
    let totalBytes = 0;
    const keepCount = [];
    for (let i = 0; i < entries.length; i++) {
      const e = entries[i];
      const overCount = i >= maxEntries;
      const overBytes = totalBytes + e.size > maxBytes && i > 0;
      if (overCount || overBytes) {
        try {
          fs.rmSync(e.full, { recursive: true, force: true });
        } catch {
          // ignore busy entry
        }
      } else {
        totalBytes += e.size;
        keepCount.push(e);
      }
    }
    return keepCount.length;
  } catch {
    return 0;
  }
}

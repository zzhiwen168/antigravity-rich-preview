import fs from "node:fs";
import net from "node:net";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import { spawn } from "node:child_process";
import { Worker } from "node:worker_threads";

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

function isProcessAlive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    // Only ESRCH positively proves the PID does not exist; EPERM or uncertain errors MUST be treated as alive (not proven dead)!
    return err?.code !== "ESRCH";
  }
}

// Cross-process lock scope helper shared identically by both withSyncFileLock and withAsyncFileLock
// so sync and async callers contending on the same lockName serialize on the exact same OS kernel primitive.
// Exactly ONE crash-released backend per supported OS (fail closed if unavailable; zero uncoordinated fallback).
function getKernelLockTarget(locksDir, lockName) {
  const scopeHash = crypto
    .createHash("sha256")
    .update(`${path.resolve(locksDir).toLowerCase()}|${lockName}`)
    .digest("hex")
    .slice(0, 32);
  if (process.platform === "win32") {
    return { kind: "socket", scopeKey: scopeHash, target: `\\\\.\\pipe\\antigravity-rich-preview-${scopeHash}` };
  }
  if (process.platform === "linux") {
    return { kind: "socket", scopeKey: scopeHash, target: `\0antigravity-rich-preview-${scopeHash}` };
  }
  if (process.platform === "darwin") {
    // Stable inode file held via /usr/bin/perl flock(LOCK_EX | LOCK_NB); parent death closes helper stdin so helper exits and kernel releases flock.
    return { kind: "darwin_flock", scopeKey: scopeHash, target: path.join(locksDir, `${lockName}.lock`) };
  }
  return { kind: "unsupported", scopeKey: scopeHash, target: path.join(locksDir, `${lockName}.lock`) };
}

// Lazy, unref'd in-process Worker that owns OS-kernel crash-released locks for synchronous callers:
// - Windows: Named Pipe (exclusive: true -> FILE_FLAG_FIRST_PIPE_INSTANCE), auto-destroyed by kernel on crash/TerminateProcess
// - Linux: Abstract Namespace Unix Socket (exclusive: true), auto-freed by kernel on crash/SIGKILL
// - macOS: /usr/bin/perl flock(LOCK_EX | LOCK_NB), released when helper exits upon parent death/stdin EOF
// Zero persistent reclaim markers, zero stale-lock unlink races, zero uncoordinated fallback!
const SYNC_KERNEL_LOCK_WORKER_CODE = `
const { parentPort } = require("node:worker_threads");
const net = require("node:net");
const { spawn } = require("node:child_process");

const STATUS_ACQUIRED = 1;
const STATUS_TIMEOUT = 2;
const STATUS_ERROR = 3;
const STATUS_UNAVAILABLE = 4;

const heldLocks = new Map();

function tryAcquireSocket(socketPath) {
  return new Promise((resolve, reject) => {
    const sockets = new Set();
    const server = net.createServer((sock) => {
      sockets.add(sock);
      sock.once("close", () => sockets.delete(sock));
      sock.destroy();
    });
    if (typeof server.unref === "function") server.unref();
    const onError = (err) => {
      try { server.close(); } catch {}
      if (err && (err.code === "EADDRINUSE" || err.code === "EACCES")) {
        resolve(null);
      } else {
        reject(err);
      }
    };
    server.once("error", onError);
    server.listen({ path: socketPath, exclusive: true }, () => {
      server.removeListener("error", onError);
      resolve({
        release: () =>
          new Promise((done) => {
            for (const s of sockets) {
              try { s.destroy(); } catch {}
            }
            sockets.clear();
            try { server.close(() => done()); } catch { done(); }
          }),
      });
    });
  });
}

function tryAcquireDarwinFlock(lockPath, maxWaitMs = 5000) {
  return new Promise((resolve) => {
    const script =
      'use Fcntl qw(:flock); open(my $fh, ">>", $ARGV[0]) or exit(2); flock($fh, LOCK_EX | LOCK_NB) or exit(1); $|=1; print "OK", chr(10); scalar <STDIN>;';
    let child;
    try {
      child = spawn("/usr/bin/perl", ["-e", script, lockPath], { stdio: ["pipe", "pipe", "ignore"] });
    } catch {
      resolve({ status: "unavailable" });
      return;
    }
    let settled = false;
    let cancelled = false;
    let helperExited = false;
    const exitPromise = new Promise((done) => {
      child.once("exit", () => {
        helperExited = true;
        done();
      });
    });
    const finish = (res) => {
      if (settled) return;
      settled = true;
      clearTimeout(watchdog);
      resolve(res);
    };
    const watchdog = setTimeout(async () => {
      if (settled) return;
      cancelled = true;
      try { child.kill("SIGKILL"); } catch {}
      await exitPromise;
      finish({ status: "busy" });
    }, Math.max(50, maxWaitMs));
    let out = "";
    child.stdout.on("data", (d) => {
      if (cancelled || settled) return;
      out += d.toString("utf8");
      if (out.includes("OK")) {
        finish({
          status: "acquired",
          isAlive: () => !helperExited,
          release: async () => {
            const wasAlive = !helperExited;
            if (!helperExited) {
              const killTimer = setTimeout(() => {
                try { child.kill("SIGKILL"); } catch {}
              }, 1500);
              try {
                child.stdin.end();
              } catch {
                try { child.kill("SIGTERM"); } catch {}
              }
              await exitPromise;
              clearTimeout(killTimer);
            }
            if (!wasAlive) {
              throw new Error("macOS flock helper exited prematurely while lock was held");
            }
          },
        });
      }
    });
    child.once("error", () => {
      if (cancelled) return;
      finish({ status: "unavailable" });
    });
    child.once("exit", (code) => {
      if (cancelled) return;
      finish(code === 1 ? { status: "busy" } : { status: "unavailable" });
    });
  });
}

parentPort.on("message", async (msg) => {
  // ctrl[0]: status (0=pending, 1=acquired, 2=timeout, 3=error, 4=unavailable)
  // ctrl[1]: handshake (0=live, 1=abandoned by caller, 2=committed by worker)
  const ctrl = new Int32Array(msg.sab);
  try {
    if (msg.action === "acquire") {
      // Strictly monotonic hrtime.bigint() shared across main thread & worker (immune to wall-clock adjustments!)
      const deadlineNs = typeof msg.deadlineNs === "bigint"
        ? msg.deadlineNs
        : (process.hrtime.bigint() + BigInt(Math.max(1, Math.ceil(Number(msg.timeoutMs) || 5000))) * 1_000_000n);
      const remainingMs = () => Number((deadlineNs - process.hrtime.bigint()) / 1_000_000n);
      const commitOrRelease = async (handle) => {
        if (!handle) {
          Atomics.store(ctrl, 0, STATUS_TIMEOUT);
          Atomics.notify(ctrl, 0);
          return;
        }
        const deadHelper = typeof handle.isAlive === "function" && !handle.isAlive();
        if (deadHelper || process.hrtime.bigint() > deadlineNs || Atomics.compareExchange(ctrl, 1, 0, 2) !== 0) {
          // Caller's monotonic deadline passed, helper died, or caller abandoned wait -> release immediately!
          try { await handle.release(); } catch {}
          Atomics.store(ctrl, 0, deadHelper ? STATUS_ERROR : STATUS_TIMEOUT);
          Atomics.notify(ctrl, 0);
          return;
        }
        heldLocks.set(msg.id, handle);
        Atomics.store(ctrl, 0, STATUS_ACQUIRED);
        Atomics.notify(ctrl, 0);
      };
      if (msg.kind === "socket") {
        let handle = null;
        while (process.hrtime.bigint() <= deadlineNs && Atomics.load(ctrl, 1) === 0) {
          handle = await tryAcquireSocket(msg.target);
          if (handle) {
            if (process.hrtime.bigint() > deadlineNs || Atomics.load(ctrl, 1) !== 0) {
              await handle.release();
              handle = null;
              break;
            }
            break;
          }
          const rem = remainingMs();
          if (rem <= 0) break;
          await new Promise((r) => setTimeout(r, Math.min(15, Math.max(1, rem))));
        }
        await commitOrRelease(handle);
        return;
      }
      if (msg.kind === "darwin_flock") {
        let handle = null;
        let unavailable = false;
        while (process.hrtime.bigint() <= deadlineNs && Atomics.load(ctrl, 1) === 0) {
          const rem = remainingMs();
          if (rem <= 0) break;
          const attempt = await tryAcquireDarwinFlock(msg.target, rem);
          if (attempt.status === "acquired") {
            handle = { release: attempt.release, isAlive: attempt.isAlive };
            if (!handle.isAlive() || process.hrtime.bigint() > deadlineNs || Atomics.load(ctrl, 1) !== 0) {
              try { await handle.release(); } catch {}
              handle = null;
              break;
            }
            break;
          }
          if (attempt.status === "unavailable") {
            unavailable = true;
            break;
          }
          const rem2 = remainingMs();
          if (rem2 <= 0) break;
          await new Promise((r) => setTimeout(r, Math.min(25, Math.max(1, rem2))));
        }
        if (unavailable) {
          Atomics.store(ctrl, 0, STATUS_UNAVAILABLE);
          Atomics.notify(ctrl, 0);
        } else {
          await commitOrRelease(handle);
        }
        return;
      }
      Atomics.store(ctrl, 0, STATUS_UNAVAILABLE);
      Atomics.notify(ctrl, 0);
      return;
    }

    if (msg.action === "release") {
      const handle = heldLocks.get(msg.id);
      heldLocks.delete(msg.id);
      if (handle) {
        await handle.release();
      }
      Atomics.store(ctrl, 0, STATUS_ACQUIRED);
      Atomics.notify(ctrl, 0);
      return;
    }
  } catch {
    Atomics.store(ctrl, 0, STATUS_ERROR);
    Atomics.notify(ctrl, 0);
  }
});
`;

const SYNC_LOCK_STATUS_ACQUIRED = 1;
const SYNC_LOCK_STATUS_TIMEOUT = 2;
const SYNC_LOCK_STATUS_UNAVAILABLE = 4;

let syncLockWorker = null;
let syncLockNextId = 1;
let activeSyncWaitCtrl = null;
const activeSyncLocks = new Set();

function getSyncLockWorker() {
  if (syncLockWorker) return syncLockWorker;
  // Pass execArgv: [] so worker evaluates cleanly as CJS even when parent runs under --input-type=module or custom flags!
  const worker = new Worker(SYNC_KERNEL_LOCK_WORKER_CODE, { eval: true, execArgv: [] });
  worker.unref();
  const onWorkerDown = () => {
    if (syncLockWorker === worker) {
      syncLockWorker = null;
    }
    if (activeSyncWaitCtrl) {
      Atomics.store(activeSyncWaitCtrl, 0, 3);
      Atomics.notify(activeSyncWaitCtrl, 0);
    }
  };
  worker.on("exit", onWorkerDown);
  worker.on("error", onWorkerDown);
  syncLockWorker = worker;
  return worker;
}

function callSyncLockWorker(msg, waitCeilingMs, { allowTerminateOnHang = false } = {}) {
  const worker = getSyncLockWorker();
  const sab = new SharedArrayBuffer(8);
  const ctrl = new Int32Array(sab);
  activeSyncWaitCtrl = ctrl;
  try {
    worker.postMessage({ ...msg, sab });
    const waitRes = Atomics.wait(ctrl, 0, 0, waitCeilingMs);
    if (waitRes === "timed-out") {
      // Atomically mark request abandoned so if the worker finishes late it MUST release the lock instead of retaining it!
      const prevHandshake = Atomics.compareExchange(ctrl, 1, 0, 1);
      if (prevHandshake === 2) {
        // Worker had already committed the lock just as wait returned -> caller owns lockId and must release it!
        return SYNC_LOCK_STATUS_ACQUIRED;
      }
      // NEVER terminate the shared worker while an outer lock on this thread is still live!
      if (allowTerminateOnHang && activeSyncLocks.size === 0) {
        try {
          worker.terminate();
        } catch {
          // ignore
        }
        if (syncLockWorker === worker) syncLockWorker = null;
      }
      return 3;
    }
    return Atomics.load(ctrl, 0);
  } finally {
    if (activeSyncWaitCtrl === ctrl) activeSyncWaitCtrl = null;
  }
}

export function withSyncFileLock(lockName, fn, options = {}) {
  const { locksDir } = getDataPaths();
  fs.mkdirSync(locksDir, { recursive: true });
  const rawTimeout = options.timeoutMs ?? 5000;
  if (typeof rawTimeout !== "number" || !Number.isFinite(rawTimeout) || rawTimeout <= 0) {
    throw new RangeError(`Invalid sync lock timeoutMs: ${rawTimeout}`);
  }
  const timeoutMs = Math.ceil(rawTimeout);
  const deadlineNs = process.hrtime.bigint() + BigInt(timeoutMs) * 1_000_000n;
  const kernelTarget = getKernelLockTarget(locksDir, lockName);

  if (activeSyncLocks.has(kernelTarget.scopeKey)) {
    throw new Error(`Reentrant sync lock acquisition rejected: ${lockName}`);
  }
  if (kernelTarget.kind !== "socket" && kernelTarget.kind !== "darwin_flock") {
    throw new Error(`No crash-released OS kernel lock backend available on platform "${process.platform}" for sync lock: ${lockName}`);
  }

  const lockId = syncLockNextId++;
  const ownerWorker = getSyncLockWorker();
  const status = callSyncLockWorker(
    { id: lockId, action: "acquire", kind: kernelTarget.kind, target: kernelTarget.target, timeoutMs, deadlineNs },
    timeoutMs + 5000,
    { allowTerminateOnHang: activeSyncLocks.size === 0 }
  );
  if (status === SYNC_LOCK_STATUS_TIMEOUT) {
    throw new Error(`Timed out waiting for sync file lock: ${lockName}`);
  }
  if (status === SYNC_LOCK_STATUS_UNAVAILABLE) {
    throw new Error(`OS kernel lock backend unavailable on platform "${process.platform}" for sync lock: ${lockName}`);
  }
  if (status !== SYNC_LOCK_STATUS_ACQUIRED) {
    throw new Error(`OS kernel lock worker failed for sync lock: ${lockName}`);
  }

  // Enforce caller-established monotonic deadline strictly BEFORE admitting callback
  if (process.hrtime.bigint() > deadlineNs) {
    if (syncLockWorker === ownerWorker && ownerWorker !== null) {
      callSyncLockWorker({ id: lockId, action: "release" }, 5000, { allowTerminateOnHang: activeSyncLocks.size === 0 });
    }
    throw new Error(`Timed out waiting for sync file lock: ${lockName}`);
  }

  activeSyncLocks.add(kernelTarget.scopeKey);
  let callbackThrew = false;
  try {
    return fn();
  } catch (err) {
    callbackThrew = true;
    throw err;
  } finally {
    activeSyncLocks.delete(kernelTarget.scopeKey);
    if (syncLockWorker === ownerWorker && ownerWorker !== null) {
      const relStatus = callSyncLockWorker(
        { id: lockId, action: "release" },
        5000,
        { allowTerminateOnHang: activeSyncLocks.size === 0 }
      );
      if (relStatus !== SYNC_LOCK_STATUS_ACQUIRED && !callbackThrew) {
        throw new Error(`Failed to release OS kernel sync lock: ${lockName}`);
      }
    } else if (!callbackThrew) {
      throw new Error(`OS kernel lock worker exited while holding sync lock: ${lockName}`);
    }
  }
}

async function tryAcquireKernelSocketLock(socketPath) {
  return new Promise((resolve, reject) => {
    const sockets = new Set();
    const server = net.createServer((sock) => {
      sockets.add(sock);
      sock.once("close", () => sockets.delete(sock));
      sock.destroy();
    });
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
      resolve({
        release: () =>
          new Promise((done) => {
            for (const s of sockets) {
              try { s.destroy(); } catch {}
            }
            sockets.clear();
            try {
              server.close(() => done());
            } catch {
              done();
            }
          }),
      });
    });
  });
}

function tryAcquireDarwinKernelFlock(lockPath, maxWaitMs = 5000) {
  return new Promise((resolve) => {
    // Use macOS built-in Perl Fcntl flock(LOCK_EX|LOCK_NB) with attempt watchdog and confirmed exit on release.
    const script =
      'use Fcntl qw(:flock); open(my $fh, ">>", $ARGV[0]) or exit(2); flock($fh, LOCK_EX | LOCK_NB) or exit(1); $|=1; print "OK", chr(10); scalar <STDIN>;';
    let child;
    try {
      child = spawn("/usr/bin/perl", ["-e", script, lockPath], { stdio: ["pipe", "pipe", "ignore"] });
    } catch {
      resolve({ status: "unavailable" });
      return;
    }
    let settled = false;
    let cancelled = false;
    let helperExited = false;
    const exitPromise = new Promise((done) => {
      child.once("exit", () => {
        helperExited = true;
        done();
      });
    });
    const finish = (res) => {
      if (settled) return;
      settled = true;
      clearTimeout(watchdog);
      resolve(res);
    };
    const watchdog = setTimeout(async () => {
      if (settled) return;
      cancelled = true;
      try { child.kill("SIGKILL"); } catch {}
      await exitPromise;
      finish({ status: "busy" });
    }, Math.max(50, maxWaitMs));
    let out = "";
    child.stdout.on("data", (d) => {
      if (cancelled || settled) return;
      out += d.toString("utf8");
      if (out.includes("OK")) {
        finish({
          status: "acquired",
          isAlive: () => !helperExited,
          release: async () => {
            const wasAlive = !helperExited;
            if (!helperExited) {
              const killTimer = setTimeout(() => {
                try { child.kill("SIGKILL"); } catch {}
              }, 1500);
              try {
                child.stdin.end();
              } catch {
                try { child.kill("SIGTERM"); } catch {}
              }
              await exitPromise;
              clearTimeout(killTimer);
            }
            if (!wasAlive) {
              throw new Error("macOS flock helper exited prematurely while lock was held");
            }
          },
        });
      }
    });
    child.once("error", () => {
      if (cancelled) return;
      finish({ status: "unavailable" });
    });
    child.once("exit", (code) => {
      if (cancelled) return;
      finish(code === 1 ? { status: "busy" } : { status: "unavailable" });
    });
  });
}

export async function withAsyncFileLock(lockName, fn, options = {}) {
  const { locksDir } = getDataPaths();
  fs.mkdirSync(locksDir, { recursive: true });
  const rawTimeout = options.timeoutMs ?? 90000;
  if (typeof rawTimeout !== "number" || !Number.isFinite(rawTimeout) || rawTimeout <= 0) {
    throw new RangeError(`Invalid async lock timeoutMs: ${rawTimeout}`);
  }
  const deadlineNs = process.hrtime.bigint() + BigInt(Math.ceil(rawTimeout)) * 1_000_000n;
  const remainingMs = () => Number((deadlineNs - process.hrtime.bigint()) / 1_000_000n);

  // Single crash-released OS-kernel backend per supported platform, shared identically with withSyncFileLock.
  // Fails closed if unavailable (zero uncoordinated lockfile fallback).
  const kernelTarget = getKernelLockTarget(locksDir, lockName);

  if (kernelTarget.kind === "socket") {
    let handle = null;
    while (process.hrtime.bigint() <= deadlineNs) {
      handle = await tryAcquireKernelSocketLock(kernelTarget.target);
      if (handle) {
        if (process.hrtime.bigint() > deadlineNs) {
          await handle.release();
          handle = null;
          break;
        }
        break;
      }
      const rem = remainingMs();
      if (rem <= 0) break;
      await new Promise((r) => setTimeout(r, Math.min(120, Math.max(1, rem))));
    }
    if (!handle) {
      throw new Error(`Timed out waiting for cross-process lock: ${lockName}`);
    }
    try {
      return await fn();
    } finally {
      await handle.release();
    }
  }

  // macOS (darwin): OS-kernel flock(LOCK_EX | LOCK_NB); helper exits on parent death (stdin EOF) releasing flock.
  const lockPath = kernelTarget.target;
  if (kernelTarget.kind === "darwin_flock") {
    let releaseFlock = null;
    while (process.hrtime.bigint() <= deadlineNs) {
      const rem = remainingMs();
      if (rem <= 0) break;
      const attempt = await tryAcquireDarwinKernelFlock(lockPath, rem);
      if (attempt.status === "acquired") {
        if (!attempt.isAlive() || process.hrtime.bigint() > deadlineNs) {
          try { await attempt.release(); } catch {}
          break;
        }
        releaseFlock = attempt.release;
        break;
      }
      if (attempt.status === "unavailable") {
        throw new Error(`OS kernel flock backend unavailable on darwin for cross-process lock: ${lockName}`);
      }
      const rem2 = remainingMs();
      if (rem2 <= 0) break;
      await new Promise((r) => setTimeout(r, Math.min(120, Math.max(1, rem2))));
    }
    if (!releaseFlock) {
      throw new Error(`Timed out waiting for cross-process lock: ${lockName}`);
    }
    try {
      return await fn();
    } finally {
      await releaseFlock();
    }
  }

  throw new Error(`No crash-released OS kernel lock backend available on platform "${process.platform}" for cross-process lock: ${lockName}`);
}

export function normalizeSettings(raw = {}) {
  const n = Number(raw?.maxOpenTabs);
  const maxOpenTabs = Number.isFinite(n)
    ? Math.max(MIN_OPEN_TABS, Math.min(MAX_OPEN_TABS_LIMIT, Math.round(n)))
    : DEFAULT_MAX_OPEN_TABS;
  const layoutMode = raw?.layoutMode === "split" ? "split" : "tabs";
  const autoUpdate = raw?.autoUpdate !== false;
  const defaultTrustHtmlInteractive = raw?.defaultTrustHtmlInteractive !== false;
  return { maxOpenTabs, layoutMode, autoUpdate, defaultTrustHtmlInteractive };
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
    viewStates: {},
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
      viewStates: cloneSafeViewStatesMap(parsed.viewStates),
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
  fs.writeFileSync(dest, buffer, { mode: 0o600 });
  pruneDirectory(uploadsDir, MAX_UPLOADS, MAX_UPLOADS_BYTES);
  return dest;
}

export function saveUploadedFileFromFd(
  filename,
  srcFd,
  expectedSize,
  maxBytes = 50 * 1024 * 1024,
  verifyAfterCopy = null
) {
  if (!Number.isSafeInteger(expectedSize) || expectedSize < 0 || expectedSize > maxBytes) {
    throw new Error(`Uploaded file size out of range (max ${maxBytes} bytes).`);
  }
  const { uploadsDir } = getDataPaths();
  const safeBase = path
    .basename(filename || "uploaded-file")
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, "_");
  const stamp = crypto.randomBytes(4).toString("hex");
  const tmpPath = path.join(uploadsDir, `.tmp_${process.pid}_${Date.now()}_${stamp}`);
  const dest = path.join(uploadsDir, `${Date.now()}_${stamp}_${safeBase}`);
  const ioBuf = Buffer.allocUnsafe(512 * 1024);
  let dstFd = null;
  let totalRead = 0;
  try {
    dstFd = fs.openSync(tmpPath, "wx", 0o600);
    while (totalRead < expectedSize) {
      const toRead = Math.min(ioBuf.length, expectedSize - totalRead);
      const n = fs.readSync(srcFd, ioBuf, 0, toRead, totalRead);
      if (n <= 0) {
        throw new Error("源文件在复制到侧边栏期间被截断，请重试。");
      }
      totalRead += n;
      if (totalRead > maxBytes) {
        throw new Error("源文件体积超过 50 MiB 上限。");
      }
      let off = 0;
      while (off < n) {
        off += fs.writeSync(dstFd, ioBuf, off, n - off);
      }
    }
    const probe = Buffer.allocUnsafe(1);
    if (fs.readSync(srcFd, probe, 0, 1, totalRead) > 0) {
      throw new Error("源文件在复制到侧边栏期间发生变更，请重试。");
    }
    if (typeof verifyAfterCopy === "function") {
      verifyAfterCopy(srcFd, totalRead);
    }
    fs.closeSync(dstFd);
    dstFd = null;
    fs.renameSync(tmpPath, dest);
    pruneDirectory(uploadsDir, MAX_UPLOADS, MAX_UPLOADS_BYTES);
    return dest;
  } catch (err) {
    if (dstFd !== null) {
      try {
        fs.closeSync(dstFd);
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

function getSharedSafeReadFlags() {
  let flags = fs.constants.O_RDONLY;
  if (process.platform !== "win32") {
    if (typeof fs.constants.O_NOFOLLOW === "number") flags |= fs.constants.O_NOFOLLOW;
    if (typeof fs.constants.O_NONBLOCK === "number") flags |= fs.constants.O_NONBLOCK;
  }
  return flags;
}

export function verifyContentAddressedFile(finalPath, expectedHash, expectedSize) {
  const expected = String(expectedHash || "").toLowerCase();
  if (!/^[0-9a-f]{24,64}$/.test(expected)) return false;
  let lst;
  try {
    lst = fs.lstatSync(finalPath, { bigint: true });
  } catch {
    return false;
  }
  if (lst.isSymbolicLink() || !lst.isFile() || lst.size !== BigInt(expectedSize)) {
    return false;
  }
  let fd;
  try {
    fd = fs.openSync(finalPath, getSharedSafeReadFlags());
  } catch {
    return false;
  }
  try {
    const fst = fs.fstatSync(fd, { bigint: true });
    if (!fst.isFile() || fst.size !== BigInt(expectedSize) || fst.dev !== lst.dev || fst.ino !== lst.ino) {
      return false;
    }
    const hasher = crypto.createHash("sha256");
    const ioBuf = Buffer.allocUnsafe(256 * 1024);
    let pos = 0;
    while (pos < expectedSize) {
      const toRead = Math.min(ioBuf.length, expectedSize - pos);
      const n = fs.readSync(fd, ioBuf, 0, toRead, pos);
      if (n <= 0) return false;
      hasher.update(ioBuf.subarray(0, n));
      pos += n;
    }
    const probe = Buffer.allocUnsafe(1);
    if (fs.readSync(fd, probe, 0, 1, pos) > 0) return false;
    const digest = hasher.digest("hex");
    // Verify full 256-bit SHA-256 when 64-hex expectedHash is provided (or exact prefix length for legacy 24-hex callers)
    return expected.length === 64 ? digest === expected : digest.slice(0, expected.length) === expected;
  } catch {
    return false;
  } finally {
    fs.closeSync(fd);
  }
}

export function publishTempContentAddressedFile(
  tmpPath,
  targetDir,
  hash,
  ext,
  expectedSize,
  expectedFullHash = null,
  { renameFn = null } = {}
) {
  const shortHash = String(hash || "").slice(0, 24);
  const verifyHash = expectedFullHash || hash;
  const finalPath = path.join(targetDir, `${shortHash}${ext}`);
  const doRename = typeof renameFn === "function" ? renameFn : fs.renameSync;
  if (verifyContentAddressedFile(finalPath, verifyHash, expectedSize)) {
    try {
      fs.unlinkSync(tmpPath);
    } catch {
      // ignore
    }
    return finalPath;
  }
  try {
    doRename(tmpPath, finalPath);
    return finalPath;
  } catch (err) {
    if (verifyContentAddressedFile(finalPath, verifyHash, expectedSize)) {
      try {
        fs.unlinkSync(tmpPath);
      } catch {
        // ignore
      }
      return finalPath;
    }
    // Fail closed without non-atomic unlink(finalPath)+rename: clean up our temp file and propagate error!
    try {
      if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    } catch {
      // ignore
    }
    throw err;
  }
}

export function snapshotFdToContentAddressedFile(
  srcFd,
  filename,
  expectedSize,
  expectedIdentity = null,
  { blobsDir = null, maxBytes = 50 * 1024 * 1024, onBeforePostVerify = null } = {}
) {
  if (!Number.isSafeInteger(expectedSize) || expectedSize < 0 || expectedSize > maxBytes) {
    throw new Error("目标大文件体积超过 50 MiB 预览上限。");
  }
  const rawExt = path.extname(String(filename || "")).toLowerCase();
  const ext = /^\.[a-z0-9]{1,8}$/.test(rawExt) ? rawExt : ".bin";
  const targetDir = blobsDir || path.join(getDataPaths().cacheDir, "mcp_blobs");
  fs.mkdirSync(targetDir, { recursive: true });
  // Always use .tmp_ prefix so pruneDirectory() excludes in-progress snapshots cleanly!
  const tmpPath = path.join(targetDir, `.tmp_snap_${process.pid}_${Date.now()}_${crypto.randomBytes(6).toString("hex")}`);
  const hasher = crypto.createHash("sha256");
  const ioBuf = Buffer.allocUnsafe(512 * 1024);
  let totalRead = 0;
  let dstFd = null;
  try {
    dstFd = fs.openSync(tmpPath, "wx", 0o600);
    while (totalRead < expectedSize) {
      const toRead = Math.min(ioBuf.length, expectedSize - totalRead);
      const n = fs.readSync(srcFd, ioBuf, 0, toRead, totalRead);
      if (n <= 0) {
        throw new Error("目标大文件在读取期间被截断，请重新打开。");
      }
      totalRead += n;
      if (totalRead > maxBytes) {
        throw new Error("目标大文件体积超过 50 MiB 预览上限。");
      }
      const view = ioBuf.subarray(0, n);
      hasher.update(view);
      let off = 0;
      while (off < n) {
        off += fs.writeSync(dstFd, view, off, n - off);
      }
    }
    const probe = Buffer.allocUnsafe(1);
    if (fs.readSync(srcFd, probe, 0, 1, totalRead) > 0) {
      throw new Error("目标大文件在读取期间发生变更，请重新打开。");
    }
    if (typeof onBeforePostVerify === "function") {
      onBeforePostVerify(srcFd, totalRead);
    }
    // Re-check fstat(srcFd) AFTER full copy & BEFORE publishing snapshot (catches same-length in-place overwrites!)
    if (expectedIdentity) {
      const postFst = fs.fstatSync(srcFd, { bigint: true });
      if (
        !postFst.isFile() ||
        postFst.size !== expectedIdentity.size ||
        postFst.dev !== expectedIdentity.dev ||
        postFst.ino !== expectedIdentity.ino ||
        postFst.mtimeNs !== expectedIdentity.mtimeNs ||
        postFst.ctimeNs !== expectedIdentity.ctimeNs
      ) {
        throw new Error("目标大文件在创建快照期间发生原地修改，已中止并丢弃临时文件，请重新确认。");
      }
    }
    fs.closeSync(dstFd);
    dstFd = null;
    const fullHash = hasher.digest("hex");
    const hash = fullHash.slice(0, 24);
    const finalPath = publishTempContentAddressedFile(tmpPath, targetDir, hash, ext, totalRead, fullHash);
    return { filePath: finalPath, hash, fullHash, ext, totalRead };
  } catch (err) {
    if (dstFd !== null) {
      try {
        fs.closeSync(dstFd);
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

const STALE_TEMP_MAX_AGE_MS = 60 * 60 * 1000; // Minimum age guard before reaping a dead-PID crash leftover

function parseTempOwnerPid(name) {
  const m = String(name || "").match(/^\.(?:tmp|snap)_(?:[a-z]+_)?(\d+)_/);
  if (!m) return null;
  const pid = Number(m[1]);
  return Number.isInteger(pid) && pid > 0 ? pid : null;
}

function pruneDirectory(dirPath, maxEntries, maxBytes = Infinity, skipNames = new Set(), { staleTempMaxAgeMs = STALE_TEMP_MAX_AGE_MS } = {}) {
  try {
    const now = Date.now();
    const entries = [];
    for (const name of fs.readdirSync(dirPath)) {
      if (skipNames.has(name)) continue;
      const full = path.join(dirPath, name);
      if (name.startsWith(".tmp_") || name.startsWith(".snap_")) {
        // NEVER reap a temp file unless we have POSITIVE evidence its owner PID is dead (AND aged past PID-reuse guard)!
        // Any temp file owned by a live PID (even if paused >1h) or without a parseable owner PID is preserved!
        try {
          const ownerPid = parseTempOwnerPid(name);
          if (ownerPid !== null && !isProcessAlive(ownerPid)) {
            const st = fs.lstatSync(full);
            if (now - st.mtimeMs > staleTempMaxAgeMs) {
              fs.rmSync(full, { recursive: true, force: true });
            }
          }
        } catch {
          // ignore busy or already-removed temp entry
        }
        continue;
      }
      try {
        const st = fs.statSync(full);
        entries.push({ full, mtimeMs: st.mtimeMs, size: getEntrySize(full) });
      } catch {
        entries.push({ full, mtimeMs: 0, size: 0 });
      }
    }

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

export const MAX_EXTERNAL_URL_CHARS = 4096;
export const MAX_OS_CLIPBOARD_BYTES = 1024 * 1024; // 1 MiB UTF-8 cap
export const MAX_VIEW_STATES = 60;

const RESERVED_VIEW_KEYS = new Set(["__proto__", "constructor", "prototype"]);

export function normalizeViewKey(rawKey) {
  if (typeof rawKey !== "string") return "";
  const trimmed = rawKey.trim();
  if (!trimmed || trimmed.length > 320 || /[\u0000-\u001f\u007f]/.test(trimmed)) return "";
  if (
    RESERVED_VIEW_KEYS.has(trimmed.toLowerCase()) ||
    Object.prototype.hasOwnProperty.call(Object.prototype, trimmed)
  ) {
    return "";
  }
  // Normalize Windows drive-letter casing so C:\foo and c:\foo share one key
  if (/^[A-Za-z]:[\\/]/.test(trimmed)) {
    return trimmed.replace(/\//g, "\\").toLowerCase();
  }
  return trimmed;
}

function cloneSafeViewStatesMap(rawMap) {
  const out = Object.create(null);
  if (!rawMap || typeof rawMap !== "object" || Array.isArray(rawMap)) return out;
  for (const [rawK, rawV] of Object.entries(rawMap)) {
    const k = normalizeViewKey(rawK);
    if (!k || !rawV || typeof rawV !== "object" || Array.isArray(rawV)) continue;
    out[k] = rawV;
  }
  return out;
}

function viewStatesEqual(a, b) {
  if (!a || !b) return false;
  const ka = Object.keys(a).filter((k) => k !== "updatedAt");
  const kb = Object.keys(b).filter((k) => k !== "updatedAt");
  if (ka.length !== kb.length) return false;
  for (const k of ka) {
    if (a[k] !== b[k]) return false;
  }
  return true;
}

export function sanitizeViewState(raw = {}) {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const out = {};
  const num = (k, min, max, round = false) => {
    const rawVal = raw[k];
    if (typeof rawVal !== "number" && (typeof rawVal !== "string" || rawVal.trim() === "")) return;
    const v = Number(rawVal);
    if (Number.isFinite(v)) {
      const clamped = Math.max(min, Math.min(max, v));
      out[k] = round ? Math.round(clamped) : Number(clamped.toFixed(4));
    }
  };
  const str = (k, maxLen = 128, re = null) => {
    if (typeof raw[k] !== "string") return;
    const s = raw[k].slice(0, maxLen);
    if (/[\u0000-\u001f\u007f]/.test(s)) return;
    if (re && !re.test(s)) return;
    out[k] = s;
  };
  const bool = (k) => {
    if (typeof raw[k] === "boolean") out[k] = raw[k];
  };
  num("scrollY", 0, 5_000_000, true);
  num("scrollX", 0, 5_000_000, true);
  num("ratioY", 0, 1, false);
  num("outerScrollTop", 0, 5_000_000, true);
  num("outerScrollLeft", 0, 5_000_000, true);
  num("pageIdx", 0, 100_000, true);
  num("pageFrac", 0, 1, false);
  num("slideIdx", 0, 10_000, true);
  num("xlPage", 0, 1_000_000, true);
  num("xlPageSize", 10, 500, true);
  num("xlSortCol", -1, 10_000, true);
  num("zoom", 0.1, 4, false);
  str("zoomMode", 16, /^(?:fit|custom|num)$/);
  str("htmlMode", 24, /^(?:auto|native|fill|deck|desktop|w1280|w1440|w1600|w1920|mobile|source)$/);
  str("hash", 256, /^(?:|#[^\s\u0000-\u001f\u007f]{1,240})$/);
  str("xlSheet", 128);
  str("xlSortDir", 12, /^(?:none|asc|desc)$/);
  str("xlSearch", 256);
  bool("xlHasHeader");
  bool("xlWrapCells");
  bool("pptShowThumbs");
  bool("pptShowNotes");
  if (Object.keys(out).length === 0) return null;
  out.updatedAt = Date.now();
  return out;
}

export function getViewState(primaryKey, fallbackKey = "") {
  const k1 = normalizeViewKey(primaryKey);
  const k2 = normalizeViewKey(fallbackKey);
  if (!k1 && !k2) return null;
  const st = readState();
  const map = cloneSafeViewStatesMap(st.viewStates);
  const raw =
    (k1 && Object.prototype.hasOwnProperty.call(map, k1) ? map[k1] : null) ||
    (k2 && Object.prototype.hasOwnProperty.call(map, k2) ? map[k2] : null);
  return raw ? sanitizeViewState(raw) : null;
}

export function saveViewState(primaryKey, patch = {}, { fallbackKey = "" } = {}) {
  const k1 = normalizeViewKey(primaryKey);
  const k2 = normalizeViewKey(fallbackKey);
  if (!k1 && !k2) return null;
  const cleanPatch = sanitizeViewState(patch);
  if (!cleanPatch) return null;
  return withSyncFileLock("state", () => {
    const st = readState();
    const map = cloneSafeViewStatesMap(st.viewStates);
    let changed = false;
    const mergeKey = (k) => {
      if (!k) return;
      const existing = Object.prototype.hasOwnProperty.call(map, k) ? sanitizeViewState(map[k]) : null;
      const merged = { ...(existing || {}), ...cleanPatch, updatedAt: Date.now() };
      if (cleanPatch.zoomMode === "fit") {
        delete merged.zoom;
      }
      if (!existing || !viewStatesEqual(existing, merged)) {
        map[k] = merged;
        changed = true;
      }
    };
    mergeKey(k1);
    if (k2 && k2 !== k1) mergeKey(k2);

    // Bounded LRU eviction to keep state.json tiny and fast
    const keys = Object.keys(map);
    if (keys.length > MAX_VIEW_STATES) {
      keys.sort((a, b) => (Number(map[b]?.updatedAt) || 0) - (Number(map[a]?.updatedAt) || 0));
      for (const oldKey of keys.slice(MAX_VIEW_STATES)) {
        delete map[oldKey];
        changed = true;
      }
    }
    if (changed) {
      writeState({
        ...st,
        viewStates: map,
        updatedAt: new Date().toISOString(),
      });
    }
    return map[k1 || k2] || cleanPatch;
  });
}

/**
 * Strictly validates an external web URL for system-browser launch.
 * Only permits well-formed http: / https: URLs without embedded credentials or control chars.
 */
export function parseSafeExternalHttpUrl(rawUrl) {
  if (typeof rawUrl !== "string") return null;
  const trimmed = rawUrl.trim();
  if (!trimmed || trimmed.length > MAX_EXTERNAL_URL_CHARS) return null;
  if (/[\u0000-\u001f\u007f]/.test(trimmed)) return null;
  let parsed;
  try {
    parsed = new URL(trimmed);
  } catch {
    return null;
  }
  if (parsed.protocol !== "https:" && parsed.protocol !== "http:") return null;
  if (!parsed.hostname) return null;
  if (parsed.username || parsed.password) return null;
  const href = parsed.href;
  if (!href || href.length > MAX_EXTERNAL_URL_CHARS || /[\u0000-\u001f\u007f]/.test(href)) return null;
  return href;
}

function runProcessWithStdin(cmd, args, { inputBuf = null, env = undefined, timeoutMs = 5000 } = {}) {
  return new Promise((resolve) => {
    let settled = false;
    let errText = "";
    let child;
    try {
      child = spawn(cmd, args, {
        shell: false,
        windowsHide: true,
        env: env || process.env,
        stdio: [inputBuf !== null ? "pipe" : "ignore", "ignore", "pipe"],
      });
    } catch (err) {
      resolve({ ok: false, error: err instanceof Error ? err.message : String(err) });
      return;
    }
    const done = (res) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      resolve(res);
    };
    const timer = setTimeout(() => {
      try {
        child.kill();
      } catch {
        // ignore
      }
      done({ ok: false, error: `${cmd} timed out after ${timeoutMs}ms` });
    }, timeoutMs);
    if (child.stderr) {
      child.stderr.on("data", (d) => {
        if (errText.length < 1024) errText += String(d);
      });
    }
    child.once("error", (err) => {
      done({ ok: false, error: err instanceof Error ? err.message : String(err) });
    });
    child.once("close", (code) => {
      if (code === 0) {
        done({ ok: true });
      } else {
        done({ ok: false, error: errText.trim() || `${cmd} exited with code ${code}` });
      }
    });
    if (inputBuf !== null && child.stdin) {
      child.stdin.on("error", () => {});
      child.stdin.end(inputBuf);
    }
  });
}

/**
 * Opens a strictly validated http(s) URL in the OS default browser with zero shell interpolation.
 */
export async function openOsExternalUrl(rawUrl) {
  const safeHref = parseSafeExternalHttpUrl(rawUrl);
  if (!safeHref) {
    return { ok: false, error: "仅允许打开合法的 http:// 或 https:// 外部链接（禁止凭据及危险协议）。" };
  }
  if (process.platform === "win32") {
    return runProcessWithStdin(
      "powershell.exe",
      [
        "-NoProfile",
        "-NonInteractive",
        "-WindowStyle",
        "Hidden",
        "-Command",
        "Start-Process -FilePath ([Environment]::GetEnvironmentVariable('RP_OPEN_URL'))",
      ],
      { env: { ...process.env, RP_OPEN_URL: safeHref }, timeoutMs: 6000 }
    );
  }
  if (process.platform === "darwin") {
    return runProcessWithStdin("open", [safeHref], { timeoutMs: 6000 });
  }
  return runProcessWithStdin("xdg-open", [safeHref], { timeoutMs: 6000 });
}

const WIN32_REVEAL_PS_SCRIPT = [
  "$ErrorActionPreference = 'Stop'",
  "$ProgressPreference = 'SilentlyContinue'",
  "$p = [Environment]::GetEnvironmentVariable('RP_REVEAL_PATH')",
  "if (-not $p -or -not (Test-Path -LiteralPath $p)) { throw 'Target path not found' }",
  "$fullPath = [System.IO.Path]::GetFullPath($p)",
  "$fullNorm = $fullPath.TrimEnd('\\').ToLowerInvariant()",
  "$parentDir = [System.IO.Path]::GetDirectoryName($fullPath)",
  "$fileName = [System.IO.Path]::GetFileName($fullPath)",
  "$isDir = Test-Path -LiteralPath $fullPath -PathType Container",
  "$parentNorm = if ($parentDir) { [System.IO.Path]::GetFullPath($parentDir).TrimEnd('\\').ToLowerInvariant() } else { $fullNorm }",
  'Add-Type -TypeDefinition @"',
  "using System;",
  "using System.Runtime.InteropServices;",
  "public static class RpShellReveal {",
  '  [DllImport("shell32.dll", CharSet = CharSet.Unicode)]',
  "  public static extern IntPtr ILCreateFromPathW(string pszPath);",
  '  [DllImport("shell32.dll")]',
  "  public static extern IntPtr ILClone(IntPtr pidl);",
  '  [DllImport("shell32.dll")]',
  "  public static extern bool ILRemoveLastID(IntPtr pidl);",
  '  [DllImport("shell32.dll")]',
  "  public static extern IntPtr ILFindLastID(IntPtr pidl);",
  '  [DllImport("shell32.dll")]',
  "  public static extern void ILFree(IntPtr pidl);",
  '  [DllImport("shell32.dll")]',
  "  public static extern int SHOpenFolderAndSelectItems(IntPtr pidlFolder, uint cidl, [MarshalAs(UnmanagedType.LPArray)] IntPtr[] apidl, uint dwFlags);",
  '  [DllImport("shell32.dll")]',
  "  public static extern int SHOpenFolderAndSelectItems(IntPtr pidlFolder, uint cidl, IntPtr apidl, uint dwFlags);",
  '  [DllImport("user32.dll")]',
  "  public static extern IntPtr GetForegroundWindow();",
  '  [DllImport("user32.dll")]',
  "  public static extern bool IsIconic(IntPtr hWnd);",
  '  [DllImport("user32.dll")]',
  "  public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);",
  '  [DllImport("user32.dll")]',
  "  public static extern bool BringWindowToTop(IntPtr hWnd);",
  '  [DllImport("user32.dll")]',
  "  public static extern bool SetForegroundWindow(IntPtr hWnd);",
  '  [DllImport("user32.dll")]',
  "  public static extern bool AllowSetForegroundWindow(int dwProcessId);",
  '  [DllImport("user32.dll")]',
  "  public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);",
  "  public static int Reveal(string fullPath, bool selectInParent) {",
  "    AllowSetForegroundWindow(-1);",
  "    IntPtr fullPidl = ILCreateFromPathW(fullPath);",
  "    if (fullPidl == IntPtr.Zero) return -2147024894;",
  "    IntPtr folderPidl = IntPtr.Zero;",
  "    try {",
  "      if (selectInParent) {",
  "        folderPidl = ILClone(fullPidl);",
  "        if (folderPidl != IntPtr.Zero && ILRemoveLastID(folderPidl)) {",
  "          IntPtr childPidl = ILFindLastID(fullPidl);",
  "          if (childPidl != IntPtr.Zero) {",
  "            int hr2 = SHOpenFolderAndSelectItems(folderPidl, 1, new IntPtr[] { childPidl }, 0);",
  "            if (hr2 == 0) return 0;",
  "          }",
  "        }",
  "      }",
  "      return SHOpenFolderAndSelectItems(fullPidl, 0, IntPtr.Zero, 0);",
  "    } finally {",
  "      if (folderPidl != IntPtr.Zero) ILFree(folderPidl);",
  "      ILFree(fullPidl);",
  "    }",
  "  }",
  "  public static void BringToFront(IntPtr hwnd) {",
  "    if (hwnd == IntPtr.Zero) return;",
  "    AllowSetForegroundWindow(-1);",
  "    ShowWindowAsync(hwnd, IsIconic(hwnd) ? 9 : 5);",
  "    SetWindowPos(hwnd, new IntPtr(-1), 0, 0, 0, 0, 0x0001 | 0x0002);",
  "    SetWindowPos(hwnd, new IntPtr(-2), 0, 0, 0, 0, 0x0001 | 0x0002);",
  "    BringWindowToTop(hwnd);",
  "    SetForegroundWindow(hwnd);",
  "  }",
  "}",
  '"@',
  "$shell = New-Object -ComObject Shell.Application",
  "$beforeHwnds = New-Object 'System.Collections.Generic.HashSet[int64]'",
  "foreach ($w in @($shell.Windows())) { try { [void]$beforeHwnds.Add([int64]$w.HWND) } catch {} }",
  "$selectInParent = [bool]($parentDir -and $fileName)",
  "$hr = [RpShellReveal]::Reveal($fullPath, $selectInParent)",
  'if ($hr -ne 0) { throw ("SHOpenFolderAndSelectItems failed: 0x{0:X8}" -f $hr) }',
  "function Test-WindowSelected($win, $wantNorm) {",
  "  try {",
  "    foreach ($si in @($win.Document.SelectedItems())) {",
  "      if ($si -and $si.Path -and ([System.IO.Path]::GetFullPath($si.Path).TrimEnd('\\').ToLowerInvariant() -eq $wantNorm)) { return $true }",
  "    }",
  "  } catch {}",
  "  return $false",
  "}",
  "$targetWin = $null",
  "for ($attempt = 0; $attempt -lt 25; $attempt++) {",
  "  $newMatch = $null; $selMatch = $null; $fgMatch = $null; $anyMatch = $null",
  "  $fgHwnd = [int64][RpShellReveal]::GetForegroundWindow()",
  "  foreach ($w in @($shell.Windows())) {",
  "    try {",
  "      $url = $w.LocationURL",
  "      if (-not $url -or -not $url.StartsWith('file://', [System.StringComparison]::OrdinalIgnoreCase)) { continue }",
  "      $local = ([System.Uri]$url).LocalPath.TrimEnd('\\').ToLowerInvariant()",
  "      if ($local -eq $parentNorm -or ($isDir -and $local -eq $fullNorm)) {",
  "        $anyMatch = $w",
  "        $wh = [int64]$w.HWND",
  "        if (-not $beforeHwnds.Contains($wh)) { $newMatch = $w }",
  "        if ($wh -eq $fgHwnd) { $fgMatch = $w }",
  "        if ($selectInParent -and (Test-WindowSelected $w $fullNorm)) { $selMatch = $w }",
  "      }",
  "    } catch {}",
  "  }",
  "  $cand = if ($newMatch) { $newMatch } elseif ($selMatch) { $selMatch } elseif ($attempt -ge 3) { if ($fgMatch) { $fgMatch } else { $anyMatch } } else { $null }",
  "  if ($cand) {",
  "    $docReady = $false",
  "    try { $docReady = ($null -ne $cand.Document -and $null -ne $cand.Document.Folder) } catch {}",
  "    if ($docReady) { $targetWin = $cand; break }",
  "  }",
  "  Start-Sleep -Milliseconds 60",
  "}",
  "if ($targetWin) {",
  "  $targetHwnd = [IntPtr][int64]$targetWin.HWND",
  "  [RpShellReveal]::BringToFront($targetHwnd)",
  "  $targetLocal = ''",
  "  try { $targetLocal = ([System.Uri]$targetWin.LocationURL).LocalPath.TrimEnd('\\').ToLowerInvariant() } catch {}",
  "  if ($selectInParent -and $targetLocal -eq $parentNorm) {",
  "    for ($sTry = 0; $sTry -lt 8; $sTry++) {",
  "      try {",
  "        $item = $targetWin.Document.Folder.ParseName($fileName)",
  "        if ($item) {",
  "          # 29 = SVSI_SELECT(1) | SVSI_DESELECTOTHERS(4) | SVSI_ENSUREVISIBLE(8) | SVSI_FOCUSED(16)",
  "          $targetWin.Document.SelectItem($item, 29)",
  "        }",
  "      } catch {}",
  "      if (Test-WindowSelected $targetWin $fullNorm) {",
  "        Start-Sleep -Milliseconds 120",
  "        try {",
  "          $item2 = $targetWin.Document.Folder.ParseName($fileName)",
  "          if ($item2) { $targetWin.Document.SelectItem($item2, 29) }",
  "        } catch {}",
  "        break",
  "      }",
  "      Start-Sleep -Milliseconds 80",
  "    }",
  "  }",
  "}",
].join("\n");

const WIN32_REVEAL_PS_ENCODED = Buffer.from(WIN32_REVEAL_PS_SCRIPT, "utf16le").toString("base64");

function spawnWindowsExplorerFallback(realPath) {
  return new Promise((resolve) => {
    if (realPath.includes('"')) {
      resolve({ ok: false, error: "目标路径包含不受支持的引号字符。" });
      return;
    }
    const sysRoot = process.env.SystemRoot || "C:\\Windows";
    const explorerExe = fs.existsSync(path.join(sysRoot, "explorer.exe"))
      ? path.join(sysRoot, "explorer.exe")
      : "explorer.exe";
    let child;
    try {
      child = spawn(explorerExe, [`/select,"${realPath}"`], {
        windowsVerbatimArguments: true,
        windowsHide: false,
        detached: true,
        stdio: "ignore",
      });
    } catch (err) {
      resolve({ ok: false, error: err instanceof Error ? err.message : String(err) });
      return;
    }
    let settled = false;
    const done = (res) => {
      if (settled) return;
      settled = true;
      resolve(res);
    };
    child.once("error", (err) => {
      done({ ok: false, error: err instanceof Error ? err.message : String(err) });
    });
    child.once("spawn", () => {
      try {
        child.unref();
      } catch {
        // ignore
      }
      done({ ok: true });
    });
  });
}

/**
 * Reveals/selects an already-authorized local file or directory in the OS file manager
 * and brings the file manager window to the foreground (zero shell interpolation).
 */
export async function revealFileInOsManager(realPath) {
  if (typeof realPath !== "string") {
    return { ok: false, error: "文件路径无效。" };
  }
  const clean = realPath.trim();
  if (!clean || clean.length > 4096 || /[\u0000-\u001f\u007f]/.test(clean) || !path.isAbsolute(clean)) {
    return { ok: false, error: "仅支持绝对本地路径。" };
  }
  if (process.platform === "win32") {
    const sysRoot = process.env.SystemRoot || "C:\\Windows";
    const psExeCandidate = path.join(sysRoot, "System32", "WindowsPowerShell", "v1.0", "powershell.exe");
    const psExe = fs.existsSync(psExeCandidate) ? psExeCandidate : "powershell.exe";
    const primary = await runProcessWithStdin(
      psExe,
      [
        "-NoProfile",
        "-NonInteractive",
        "-STA",
        "-WindowStyle",
        "Hidden",
        "-EncodedCommand",
        WIN32_REVEAL_PS_ENCODED,
      ],
      { env: { ...process.env, RP_REVEAL_PATH: clean }, timeoutMs: 8000 }
    );
    if (primary.ok) return { ok: true };
    // Fallback when Add-Type is blocked (e.g. corporate ConstrainedLanguage policy)
    const fallback = await spawnWindowsExplorerFallback(clean);
    if (fallback.ok) return { ok: true };
    return { ok: false, error: fallback.error || primary.error || "在资源管理器中定位文件失败。" };
  }
  if (process.platform === "darwin") {
    return runProcessWithStdin("open", ["-R", clean], { timeoutMs: 6000 });
  }
  return runProcessWithStdin("xdg-open", [path.dirname(clean)], { timeoutMs: 6000 });
}

/**
 * Writes lossless UTF-8 text to the OS clipboard via stdin pipe (zero temp files, zero shell injection).
 */
export async function writeOsClipboardText(text) {
  if (typeof text !== "string") {
    return { ok: false, error: "剪贴板文本必须为字符串。" };
  }
  const buf = Buffer.from(text, "utf8");
  if (buf.length > MAX_OS_CLIPBOARD_BYTES) {
    return { ok: false, error: "复制文本超过 1 MiB 上限。" };
  }
  if (process.platform === "win32") {
    return runProcessWithStdin(
      "powershell.exe",
      [
        "-NoProfile",
        "-NonInteractive",
        "-STA",
        "-WindowStyle",
        "Hidden",
        "-Command",
        "[Console]::InputEncoding=[System.Text.UTF8Encoding]::new($false); $t=[Console]::In.ReadToEnd(); Add-Type -AssemblyName System.Windows.Forms; [System.Windows.Forms.Clipboard]::SetDataObject($t,$true,8,40)",
      ],
      { inputBuf: buf, timeoutMs: 6000 }
    );
  }
  if (process.platform === "darwin") {
    return runProcessWithStdin("pbcopy", [], { inputBuf: buf, timeoutMs: 5000 });
  }
  const linuxCandidates = [
    ["wl-copy", []],
    ["xclip", ["-selection", "clipboard"]],
    ["xsel", ["--clipboard", "--input"]],
  ];
  let lastErr = "未检测到可用的系统剪贴板工具（wl-copy / xclip / xsel）。";
  for (const [cmd, args] of linuxCandidates) {
    const res = await runProcessWithStdin(cmd, args, { inputBuf: buf, timeoutMs: 5000 });
    if (res.ok) return res;
    if (res.error) lastErr = res.error;
  }
  return { ok: false, error: lastErr };
}

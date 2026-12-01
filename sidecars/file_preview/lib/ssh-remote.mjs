import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import { execFileSync, spawn } from "node:child_process";
import { getDataPaths, withSyncFileLock } from "./shared-state.mjs";
import { isBlockedExecutable, isPathInsideDir, isSensitivePath, safeRealpath } from "./path-auth.mjs";
import { CATEGORY_BY_EXT } from "./file-scanner.mjs";

export const MAX_REMOTE_FILE_BYTES = 64 * 1024 * 1024; // 64 MB hard cap
const MAX_SSH_CONFIG_BYTES = 256 * 1024;
const MAX_PREAMBLE_BYTES = 64 * 1024;
const MAX_LIST_OUTPUT_BYTES = 2 * 1024 * 1024;
const MAX_REMOTE_CACHE_FILES = 40;
const MAX_REMOTE_CACHE_BYTES = 200 * 1024 * 1024;
const STALE_TMP_MS = 10 * 60 * 1000;
const STAT_TIMEOUT_MS = 18_000;
const FETCH_TIMEOUT_MS = 45_000;
const LIST_TIMEOUT_MS = 22_000;
const MAX_GLOBAL_SSH_CONCURRENCY = 4;
const MAX_PER_HOST_SSH_CONCURRENCY = 2;
const MAX_SSH_QUEUE_LEN = 12;
const MAX_SSH_QUEUE_WAIT_MS = 15_000;

const REMOTE_SENSITIVE_FILENAMES = new Set([
  ".env",
  ".npmrc",
  ".pypirc",
  ".netrc",
  "id_rsa",
  "id_dsa",
  "id_ecdsa",
  "id_ed25519",
  "known_hosts",
  "authorized_keys",
  "credentials",
  "credentials.json",
  "secrets.json",
  "shadow",
  "gshadow",
  "passwd",
  "master.passwd",
  "sudoers",
  "sam",
  "ntuser.dat",
  ".bash_history",
  ".zsh_history",
]);

const REMOTE_SENSITIVE_EXTS = new Set([".pem", ".key", ".p12", ".pfx", ".jks", ".kdbx"]);

const REMOTE_SENSITIVE_DIRS = new Set([
  ".ssh",
  ".aws",
  ".gnupg",
  ".gpg",
  ".kube",
  ".azure",
  ".docker",
]);

const REMOTE_BLOCKED_TOP_DIRS = new Set(["proc", "sys", "dev"]);

const SAFE_CACHE_EXTS = new Set([
  ...Object.keys(CATEGORY_BY_EXT),
  ".css",
  ".js",
  ".ts",
  ".tsx",
  ".jsx",
  ".py",
  ".go",
  ".rs",
  ".java",
  ".c",
  ".cpp",
  ".h",
  ".hpp",
  ".sql",
  ".toml",
  ".ini",
  ".log",
  ".r",
  ".rmd",
  ".tex",
  ".ipynb",
]);

const HOST_RE = /^[A-Za-z0-9][A-Za-z0-9._-]{0,252}$/;
const USER_RE = /^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/;
const URL_SCHEME_RE = /^[a-zA-Z][a-zA-Z0-9+.-]*:\/\//;
const SSH_URI_RE =
  /^(?:ssh|sftp):\/\/(?:([A-Za-z0-9][A-Za-z0-9._-]{0,63})@)?([A-Za-z0-9][A-Za-z0-9._-]{0,252})(?::(\d{1,5}))?(\/.*)$/i;
const SCP_SHORTHAND_RE =
  /^(?:([A-Za-z0-9][A-Za-z0-9._-]{0,63})@)?([A-Za-z0-9][A-Za-z0-9._-]{1,252}):(\/.*|~\/.*|~)$/;
const CACHE_PRUNE_GRACE_MS = 60 * 1000;

const inflightFetches = new Map();
let activeGlobalSsh = 0;
const activePerHostSsh = new Map();
const sshWaiters = [];

function sanitizeErrorSnippet(text) {
  return String(text || "")
    .replace(/\r\n?/g, "\n")
    .replace(/[\x00-\x08\x0b-\x1f\x7f]/g, "")
    .trim()
    .slice(0, 400);
}

let cachedSshBinary = null;
function resolveTrustedSshBinary() {
  if (cachedSshBinary) return cachedSshBinary;
  let candidates;
  if (process.platform === "win32") {
    const sysRoot =
      typeof process.env.SystemRoot === "string" && /^[A-Za-z]:\\Windows$/i.test(process.env.SystemRoot.trim())
        ? process.env.SystemRoot.trim()
        : "C:\\Windows";
    candidates = [
      path.join(sysRoot, "System32", "OpenSSH", "ssh.exe"),
      "C:\\Windows\\System32\\OpenSSH\\ssh.exe",
      "C:\\Program Files\\OpenSSH\\ssh.exe",
    ];
  } else {
    candidates = ["/usr/bin/ssh", "/bin/ssh", "/usr/local/bin/ssh", "/opt/homebrew/bin/ssh"];
  }
  const seen = new Set();
  for (const cand of candidates) {
    const resolvedCand = path.resolve(cand);
    const dedupKey = process.platform === "win32" ? resolvedCand.toLowerCase() : resolvedCand;
    if (seen.has(dedupKey)) continue;
    seen.add(dedupKey);
    try {
      const st = fs.lstatSync(resolvedCand);
      if (!st.isFile() || st.isSymbolicLink()) continue;
      const realCand = fs.realpathSync(resolvedCand);
      const samePath =
        process.platform === "win32"
          ? realCand.toLowerCase() === resolvedCand.toLowerCase()
          : realCand === resolvedCand;
      if (!samePath) continue;
      if (process.platform !== "win32") {
        const dirSt = fs.statSync(path.dirname(realCand));
        if ((dirSt.mode & 0o002) !== 0) continue; // reject world-writable bin dir
      }
      cachedSshBinary = realCand;
      return cachedSshBinary;
    } catch {
      // try next
    }
  }
  throw Object.assign(
    new Error("未在系统可信目录中找到 OpenSSH 客户端（ssh），拒绝从不可信 PATH 启动。"),
    { statusCode: 500 }
  );
}

async function acquireSshConcurrencySlot(hostKey) {
  const key = String(hostKey || "").toLowerCase();
  const canTakeNow =
    activeGlobalSsh < MAX_GLOBAL_SSH_CONCURRENCY &&
    (activePerHostSsh.get(key) || 0) < MAX_PER_HOST_SSH_CONCURRENCY;

  if (canTakeNow) {
    activeGlobalSsh++;
    activePerHostSsh.set(key, (activePerHostSsh.get(key) || 0) + 1);
  } else {
    if (sshWaiters.length >= MAX_SSH_QUEUE_LEN) {
      throw Object.assign(new Error("SSH 并发请求过多，请稍后重试。"), { statusCode: 429 });
    }
    await new Promise((resolve, reject) => {
      const waiter = { key, resolve, reject, settled: false, timer: null };
      waiter.timer = setTimeout(() => {
        if (waiter.settled) return;
        waiter.settled = true;
        const idx = sshWaiters.indexOf(waiter);
        if (idx >= 0) sshWaiters.splice(idx, 1);
        reject(Object.assign(new Error("等待 SSH 并发名额超时，请稍后重试。"), { statusCode: 503 }));
      }, MAX_SSH_QUEUE_WAIT_MS);
      sshWaiters.push(waiter);
    });
    // Slot was reserved atomically BEFORE waiter.resolve() was invoked!
  }

  let released = false;
  return function releaseSshConcurrencySlot() {
    if (released) return;
    released = true;
    activeGlobalSsh = Math.max(0, activeGlobalSsh - 1);
    const nextCount = (activePerHostSsh.get(key) || 1) - 1;
    if (nextCount <= 0) activePerHostSsh.delete(key);
    else activePerHostSsh.set(key, nextCount);

    for (let i = 0; i < sshWaiters.length; i++) {
      const w = sshWaiters[i];
      if (w.settled) {
        sshWaiters.splice(i, 1);
        i--;
        continue;
      }
      if (
        activeGlobalSsh < MAX_GLOBAL_SSH_CONCURRENCY &&
        (activePerHostSsh.get(w.key) || 0) < MAX_PER_HOST_SSH_CONCURRENCY
      ) {
        sshWaiters.splice(i, 1);
        w.settled = true;
        clearTimeout(w.timer);
        // Reserve BOTH global and per-host slots synchronously BEFORE resolving promise!
        activeGlobalSsh++;
        activePerHostSsh.set(w.key, (activePerHostSsh.get(w.key) || 0) + 1);
        w.resolve();
        break;
      }
    }
  };
}

export function validateSshHost(host) {
  const h = String(host || "").trim();
  if (!h || !HOST_RE.test(h)) {
    throw Object.assign(new Error(`无效的 SSH 主机名：${h || "(空)"}`), { statusCode: 400 });
  }
  return h;
}

export function validateSshUser(user) {
  if (user === undefined || user === null || user === "") return null;
  const u = String(user).trim();
  if (!USER_RE.test(u)) {
    throw Object.assign(new Error(`无效的 SSH 用户名：${u}`), { statusCode: 400 });
  }
  return u;
}

export function validateSshPort(port) {
  if (port === undefined || port === null || port === "") return null;
  const n = Number(port);
  if (!Number.isInteger(n) || n < 1 || n > 65535) {
    throw Object.assign(new Error(`无效的 SSH 端口：${port}`), { statusCode: 400 });
  }
  return n;
}

function safeDecodeUriPath(rawPath) {
  if (!/%[0-9a-fA-F]{2}/.test(rawPath)) return rawPath;
  try {
    return decodeURIComponent(rawPath);
  } catch {
    return rawPath;
  }
}

export function normalizeRemotePosixPath(rawPath, { allowEmpty = false, preserveWhitespace = false } = {}) {
  let s = typeof rawPath === "string" ? rawPath : "";
  if (!preserveWhitespace) {
    s = s.trim().replace(/^["']|["']$/g, "");
  }
  if (!s) {
    if (allowEmpty) return "~";
    throw Object.assign(new Error("请提供有效的远端文件路径。"), { statusCode: 400 });
  }
  if (s.length > 2048) {
    throw Object.assign(new Error("远端路径超过 2048 字符上限。"), { statusCode: 400 });
  }
  if (/[\x00-\x1f\x7f]/.test(s)) {
    throw Object.assign(new Error("远端路径包含非法控制字符。"), { statusCode: 400 });
  }
  if (!(s.startsWith("/") || s === "~" || s.startsWith("~/"))) {
    throw Object.assign(
      new Error("远端路径必须为绝对路径（以 / 开头）或家目录路径（以 ~/ 开头）。"),
      { statusCode: 400 }
    );
  }
  if (s === "~") return "~";
  if (s.startsWith("~/")) {
    const rest = s.slice(2).replace(/\/+/g, "/").replace(/\/+$/, "");
    return rest ? `~/${rest}` : "~";
  }
  const collapsed = s.replace(/\/+/g, "/");
  return collapsed.length > 1 ? collapsed.replace(/\/+$/, "") : "/";
}

export function formatRemoteDisplayUri({ host, user = null, port = null, remotePath }) {
  const rp = remotePath || "~";
  if (user || port || String(host || "").length < 2) {
    const auth = user ? `${user}@` : "";
    const portSuffix = port ? `:${port}` : "";
    let encodedPath;
    if (rp === "~" || rp.startsWith("~/")) {
      const tail = rp === "~" ? "" : rp.slice(2);
      encodedPath =
        "/~" +
        (tail
          ? "/" +
            tail
              .split("/")
              .map((seg) => encodeURIComponent(seg))
              .join("/")
          : "");
    } else {
      // Literal absolute paths (including rare literal "/~/...") percent-encode leading "~" as "%7E" so "~/" and "/~/" stay 100% distinct!
      const segs = rp.split("/");
      encodedPath = segs
        .map((seg, idx) => {
          const enc = encodeURIComponent(seg);
          if (idx === 1 && seg === "~") return "%7E";
          return enc;
        })
        .join("/");
    }
    return `ssh://${auth}${host}${portSuffix}${encodedPath}`;
  }
  return `${host}:${rp}`;
}

export function buildRemoteCanonicalKey({ host, user = null, port = null, remotePath }) {
  // Lowercase ONLY host (DNS/SSH alias); preserve exact case & whitespace of POSIX remotePath and user!
  return `${user || ""}@${String(host || "").toLowerCase()}:${port || ""}|${remotePath || ""}`;
}

function stripPairedOuterQuotes(str) {
  if (str.length >= 2) {
    if ((str.startsWith('"') && str.endsWith('"')) || (str.startsWith("'") && str.endsWith("'"))) {
      return str.slice(1, -1);
    }
  }
  return str;
}

export function parseRemotePathSpec(input, explicit = {}) {
  const hasExplicitHost = Boolean(explicit && typeof explicit.sshHost === "string" && explicit.sshHost.trim());
  const raw =
    typeof input === "string"
      ? hasExplicitHost
        ? input
        : stripPairedOuterQuotes(input)
      : "";
  const trimmedHead = raw.trimStart();

  let parsed = null;
  if (trimmedHead) {
    if (/^(?:ssh|sftp):\/\//i.test(trimmedHead)) {
      if (/[\x00-\x1f\x7f]/.test(trimmedHead)) {
        throw Object.assign(new Error("远端路径包含非法控制字符。"), { statusCode: 400 });
      }
      const m = trimmedHead.match(SSH_URI_RE);
      if (!m) {
        throw Object.assign(
          new Error(`无法解析 SSH 路径（格式应为 ssh://[user@]host[:port]/path）：${trimmedHead}`),
          { statusCode: 400 }
        );
      }
      const user = validateSshUser(m[1] || null);
      const host = validateSshHost(m[2]);
      const port = validateSshPort(m[3] || null);
      // Distinguish home-relative "/~/" (unencoded tilde) from literal "/%7E/" BEFORE decoding!
      const rawUriPath = m[4];
      let rp;
      if (rawUriPath === "/~") {
        rp = "~";
      } else if (rawUriPath.startsWith("/~/")) {
        rp = `~/${safeDecodeUriPath(rawUriPath.slice(3))}`;
      } else {
        rp = safeDecodeUriPath(rawUriPath);
      }
      const remotePath = normalizeRemotePosixPath(rp, { preserveWhitespace: true });
      parsed = { host, user, port, remotePath };
    } else if (!URL_SCHEME_RE.test(trimmedHead) && !/^[A-Za-z]:[\\/]/.test(trimmedHead)) {
      if (
        /^(?:[A-Za-z0-9][A-Za-z0-9._-]{0,63}@)?[A-Za-z0-9][A-Za-z0-9._-]{1,252}:(?:\/|~)/.test(trimmedHead) &&
        /[\x00-\x1f\x7f]/.test(trimmedHead)
      ) {
        throw Object.assign(new Error("远端路径包含非法控制字符。"), { statusCode: 400 });
      }
      const m = trimmedHead.match(SCP_SHORTHAND_RE);
      if (m) {
        const user = validateSshUser(m[1] || null);
        const host = validateSshHost(m[2]);
        const remotePath = normalizeRemotePosixPath(m[3], { preserveWhitespace: true });
        parsed = { host, user, port: null, remotePath };
      }
    }
  }

  if (hasExplicitHost) {
    const host = validateSshHost(explicit.sshHost);
    const user = validateSshUser(explicit.sshUser ?? parsed?.user ?? null);
    const port = validateSshPort(explicit.sshPort ?? parsed?.port ?? null);
    if (parsed && parsed.host.toLowerCase() !== host.toLowerCase()) {
      throw Object.assign(
        new Error(`SSH 主机参数冲突：路径中为 ${parsed.host}，sshHost 为 ${host}。`),
        { statusCode: 400 }
      );
    }
    const remotePath = parsed
      ? parsed.remotePath
      : normalizeRemotePosixPath(raw || "~", {
          allowEmpty: Boolean(explicit.allowEmptyPath),
          preserveWhitespace: raw.startsWith("/") || raw.startsWith("~/"),
        });
    return {
      host,
      user,
      port,
      remotePath,
      displayUri: formatRemoteDisplayUri({ host, user, port, remotePath }),
      canonicalKey: buildRemoteCanonicalKey({ host, user, port, remotePath }),
    };
  }

  if (!parsed) return null;
  return {
    ...parsed,
    displayUri: formatRemoteDisplayUri(parsed),
    canonicalKey: buildRemoteCanonicalKey(parsed),
  };
}

export function normalizeValidatedSpec(specInput, options = {}) {
  if (typeof specInput === "string") {
    const parsed = parseRemotePathSpec(specInput, options);
    if (!parsed) {
      throw Object.assign(new Error("无效的远端 SSH 文件路径。"), { statusCode: 400 });
    }
    return parsed;
  }
  if (!specInput || typeof specInput !== "object") {
    throw Object.assign(new Error("无效的远端 SSH 目标对象。"), { statusCode: 400 });
  }
  const host = validateSshHost(specInput.host ?? options.sshHost);
  const user = validateSshUser(specInput.user ?? options.sshUser ?? null);
  const port = validateSshPort(specInput.port ?? options.sshPort ?? null);
  const rawRp = specInput.remotePath ?? "~";
  const remotePath = normalizeRemotePosixPath(rawRp, {
    allowEmpty: Boolean(options.allowEmptyPath),
    preserveWhitespace: typeof rawRp === "string" && (rawRp.startsWith("/") || rawRp.startsWith("~/")),
  });
  return {
    host,
    user,
    port,
    remotePath,
    displayUri: formatRemoteDisplayUri({ host, user, port, remotePath }),
    canonicalKey: buildRemoteCanonicalKey({ host, user, port, remotePath }),
  };
}

function resolveEffectiveSshIdentity(alias, configPath) {
  try {
    const sshBin = resolveTrustedSshBinary();
    const args = ["-G"];
    if (configPath) args.push("-F", configPath);
    args.push("--", alias);
    const out = execFileSync(sshBin, args, {
      encoding: "utf8",
      timeout: 5000,
      windowsHide: true,
      stdio: ["ignore", "pipe", "pipe"],
    });
    let user = null;
    let port = null;
    let hostName = null;
    for (const line of out.split(/\r?\n/)) {
      const sp = line.indexOf(" ");
      if (sp <= 0) continue;
      const k = line.slice(0, sp).toLowerCase();
      const v = line.slice(sp + 1).trim();
      if (k === "user" && !user && USER_RE.test(v)) user = v;
      else if (k === "port" && !port) {
        const p = Number(v);
        if (Number.isInteger(p) && p >= 1 && p <= 65535) port = p;
      } else if (k === "hostname" && !hostName && HOST_RE.test(v)) hostName = v;
    }
    return { ok: true, user, port, hostName };
  } catch {
    return { ok: false, user: null, port: null, hostName: null };
  }
}

// Strict SSH target authorization: ONLY configured ~/.ssh/config aliases are allowed,
// and requests may NOT override user/port to a different identity than OpenSSH's effective config!
export function assertAuthorizedSshTarget(spec, options = {}) {
  const configPath = options.sshConfigPath
    ? path.resolve(String(options.sshConfigPath))
    : path.join(os.homedir(), ".ssh", "config");
  const configured = listSshConfigHosts(configPath);
  const entry = configured.find((h) => h.alias.toLowerCase() === spec.host.toLowerCase());
  if (!entry) {
    throw Object.assign(
      new Error(
        `安全策略拒绝连接未在 ~/.ssh/config 中配置的主机「${spec.host}」。请先将其添加到 ~/.ssh/config 后再预览。`
      ),
      { statusCode: 403 }
    );
  }
  let effectiveUser = entry.user;
  let effectivePort = entry.port;
  let effectiveHostName = entry.hostName;
  // When caller specifies user/port or config contains Include/Match directives, verify strictly against OpenSSH's own effective config (`ssh -G -F <configPath>`)!
  if (spec.user || spec.port || entry._hasAdvancedDirectives) {
    const eff = resolveEffectiveSshIdentity(entry.alias, configPath);
    if (eff.ok) {
      // Never fall back to static parser values once OpenSSH evaluated effective config
      effectiveUser = eff.user;
      effectivePort = eff.port;
      effectiveHostName = eff.hostName || effectiveHostName;
    } else if (spec.user || spec.port || entry._hasAdvancedDirectives) {
      throw Object.assign(
        new Error(`无法通过 OpenSSH 验证主机「${entry.alias}」的有效配置，已拒绝连接。`),
        { statusCode: 403 }
      );
    }
  }
  if (spec.user && (!effectiveUser || spec.user !== effectiveUser)) {
    throw Object.assign(
      new Error(`安全策略禁止覆盖 ~/.ssh/config 中主机「${entry.alias}」的有效用户名。`),
      { statusCode: 403 }
    );
  }
  if (spec.port && (!effectivePort || spec.port !== effectivePort)) {
    throw Object.assign(
      new Error(`安全策略禁止覆盖 ~/.ssh/config 中主机「${entry.alias}」的有效端口。`),
      { statusCode: 403 }
    );
  }
  return {
    ...entry,
    hostName: effectiveHostName,
    user: effectiveUser,
    port: effectivePort,
    configPath,
  };
}

export function isSensitiveRemotePath(remotePath, { isDir = false } = {}) {
  if (!remotePath || typeof remotePath !== "string") return true;
  if (/[\x00-\x1f\x7f]/.test(remotePath)) return true;

  const norm = remotePath.replace(/\\/g, "/");
  const lower = norm.toLowerCase();
  const segments = lower.split("/").filter(Boolean);

  if (lower.startsWith("/") && segments.length > 0 && REMOTE_BLOCKED_TOP_DIRS.has(segments[0])) {
    return true;
  }
  if (
    lower.startsWith("/etc/shadow") ||
    lower.startsWith("/etc/gshadow") ||
    lower.startsWith("/etc/sudoers") ||
    lower === "/etc/master.passwd"
  ) {
    return true;
  }
  for (const seg of segments) {
    if (REMOTE_SENSITIVE_DIRS.has(seg)) return true;
  }
  if (lower.includes("/.gemini/config/config.json") || lower.includes("/.gemini/antigravity/oauth")) {
    return true;
  }

  if (!isDir) {
    const base = segments[segments.length - 1] || "";
    const dotIdx = base.lastIndexOf(".");
    const ext = dotIdx >= 0 ? base.slice(dotIdx) : "";
    if (REMOTE_SENSITIVE_FILENAMES.has(base)) return true;
    if (base.startsWith(".env.")) return true;
    if (REMOTE_SENSITIVE_EXTS.has(ext)) return true;
  }
  return false;
}

export function assertSafeRemotePath(remotePath, { isDir = false } = {}) {
  const norm = normalizeRemotePosixPath(remotePath, { preserveWhitespace: true });
  if (isSensitiveRemotePath(norm, { isDir })) {
    throw Object.assign(
      new Error(`安全策略拒绝访问远端敏感凭证或系统路径：${norm}`),
      { statusCode: 403 }
    );
  }
  if (!isDir && isBlockedExecutable(norm)) {
    throw Object.assign(
      new Error(`安全策略拒绝预览远端可执行程序或脚本文件：${norm}`),
      { statusCode: 403 }
    );
  }
  return norm;
}

function sshPatternMatchesAlias(pattern, alias) {
  const escaped = pattern.replace(/[.+^${}()|[\]\\]/g, "\\$&").replace(/\*/g, ".*").replace(/\?/g, ".");
  return new RegExp(`^${escaped}$`, "i").test(alias);
}

export function parseSshConfigText(text) {
  const hosts = [];
  const byLower = new Map();
  const blocks = [];
  const lines = String(text || "").split(/\r?\n/);

  // First pass: collect ordered Host blocks (preserving global defaults before any Host, concrete aliases, and wildcard patterns)
  let currentBlock = { patterns: ["*"], isGlobal: true, isMatch: false, hostName: null, user: null, port: null };
  blocks.push(currentBlock);

  let hasAdvancedDirectives = false;
  for (const rawLine of lines) {
    const line = rawLine.replace(/#.*$/, "").trim();
    if (!line) continue;
    const m = line.match(/^([A-Za-z][A-Za-z0-9]*)\s*(?:=|\s+)\s*(.+)$/);
    if (!m) continue;
    const key = m[1].toLowerCase();
    const val = m[2].trim();
    if (key === "include") {
      hasAdvancedDirectives = true;
      continue;
    }
    if (key === "host") {
      const tokens = val.split(/\s+/).filter(Boolean);
      const negPatterns = tokens.filter((t) => t.startsWith("!")).map((t) => t.slice(1));
      currentBlock = { patterns: tokens, isGlobal: false, isMatch: false, hostName: null, user: null, port: null };
      blocks.push(currentBlock);
      for (const tok of tokens) {
        if (tok.includes("*") || tok.includes("?") || tok.startsWith("!")) continue;
        if (!HOST_RE.test(tok)) continue;
        // Never register an alias if negated in the same Host line (e.g., "Host foo !foo" or "Host foo !*")
        if (negPatterns.some((np) => sshPatternMatchesAlias(np, tok))) continue;
        const lowerTok = tok.toLowerCase();
        if (!byLower.has(lowerTok)) {
          const entry = { alias: tok, hostName: null, user: null, port: null };
          byLower.set(lowerTok, entry);
          hosts.push(entry);
        }
      }
    } else if (key === "match") {
      hasAdvancedDirectives = true;
      currentBlock = { patterns: [], isGlobal: false, isMatch: true, hostName: null, user: null, port: null };
    } else if (!currentBlock.isMatch) {
      if (key === "hostname" && !currentBlock.hostName) {
        const clean = stripPairedOuterQuotes(val).trim();
        if (HOST_RE.test(clean)) currentBlock.hostName = clean;
      } else if (key === "user" && !currentBlock.user) {
        const clean = stripPairedOuterQuotes(val).trim();
        if (USER_RE.test(clean)) currentBlock.user = clean;
      } else if (key === "port" && !currentBlock.port) {
        const p = Number(val);
        if (Number.isInteger(p) && p >= 1 && p <= 65535) currentBlock.port = p;
      }
    }
  }

  // Second pass: OpenSSH first-match-wins across matching Host blocks (including negations "!foo" and wildcards)
  for (const entry of hosts) {
    Object.defineProperty(entry, "_hasAdvancedDirectives", {
      value: hasAdvancedDirectives,
      enumerable: false,
      configurable: true,
    });
    for (const blk of blocks) {
      if (blk.isMatch) continue;
      let matched = false;
      let negated = false;
      if (blk.isGlobal) {
        matched = true;
      } else {
        for (const tok of blk.patterns) {
          if (tok.startsWith("!")) {
            if (sshPatternMatchesAlias(tok.slice(1), entry.alias)) {
              negated = true;
              break;
            }
          } else if (sshPatternMatchesAlias(tok, entry.alias)) {
            matched = true;
          }
        }
      }
      if (!matched || negated) continue;
      if (!entry.hostName && blk.hostName) entry.hostName = blk.hostName;
      if (!entry.user && blk.user) entry.user = blk.user;
      if (!entry.port && blk.port) entry.port = blk.port;
    }
  }
  return hosts;
}

export function listSshConfigHosts(sshConfigPath = path.join(os.homedir(), ".ssh", "config")) {
  let fd = null;
  try {
    fd = fs.openSync(sshConfigPath, "r");
    const st = fs.fstatSync(fd);
    if (!st.isFile() || st.size <= 0 || st.size > MAX_SSH_CONFIG_BYTES) return [];
    const buf = Buffer.alloc(st.size);
    let offset = 0;
    while (offset < st.size) {
      const n = fs.readSync(fd, buf, offset, st.size - offset, offset);
      if (n <= 0) break;
      offset += n;
    }
    return parseSshConfigText(buf.subarray(0, offset).toString("utf8"));
  } catch {
    return [];
  } finally {
    if (fd !== null) {
      try {
        fs.closeSync(fd);
      } catch {}
    }
  }
}

function posixSingleQuote(str) {
  if (/[\x00-\x1f\x7f]/.test(str)) {
    throw Object.assign(new Error("远端路径包含非法控制字符。"), { statusCode: 400 });
  }
  return `'${String(str).replace(/'/g, "'\\''")}'`;
}

function buildRemotePathExpr(remotePath) {
  if (remotePath === "~") return '"$HOME"';
  if (remotePath.startsWith("~/")) {
    return `"$HOME"/${posixSingleQuote(remotePath.slice(2))}`;
  }
  return posixSingleQuote(remotePath);
}

function buildSshArgs(alias, configPath = null) {
  // Always bind OpenSSH to the exact authorized config file & verified alias (no user/port override flags!)
  const args = ["-T"];
  if (configPath) {
    args.push("-F", configPath);
  }
  args.push(
    "-o",
    "BatchMode=yes",
    "-o",
    "StrictHostKeyChecking=yes",
    "-o",
    "ConnectTimeout=10",
    "-o",
    "ServerAliveInterval=15",
    "-o",
    "ServerAliveCountMax=2",
    "-o",
    "ClearAllForwardings=yes",
    "-o",
    "ForwardAgent=no",
    "-o",
    "ForwardX11=no",
    "-o",
    "PermitLocalCommand=no",
    "--",
    alias,
    "sh"
  );
  return args;
}

function formatSshFailure(host, code, stderr) {
  const detail = sanitizeErrorSnippet(stderr);
  if (/permission denied|publickey/i.test(detail)) {
    return `SSH 免密认证失败（${host}）：请确认 ~/.ssh/config 已配置可用私钥（BatchMode 不支持交互输密码）。\n${detail}`;
  }
  if (/host key verification failed|known_hosts/i.test(detail)) {
    return `SSH 主机公钥未信任（${host}）：请先在终端手动运行一次 "ssh ${host}" 确认主机指纹。\n${detail}`;
  }
  if (/could not resolve hostname|connection timed out|connection refused|network is unreachable/i.test(detail)) {
    return `无法连接远端主机（${host}）：请检查网络与 ~/.ssh/config 配置。\n${detail}`;
  }
  return `SSH 执行失败（${host}, exit=${code}）：${detail || "未知错误"}`;
}

// Shared remote Python sensitive-path policy matching Node-side isSensitiveRemotePath + executable blocklist
const REMOTE_PY_POLICY = `
SENS_DIRS = {".ssh",".aws",".gnupg",".gpg",".kube",".azure",".docker"}
TOP_BLOCK = {"proc","sys","dev"}
SENS_NAMES = {".env",".npmrc",".pypirc",".netrc","id_rsa","id_dsa","id_ecdsa","id_ed25519","known_hosts","authorized_keys","credentials","credentials.json","secrets.json","shadow","gshadow","passwd","master.passwd","sudoers","sam","ntuser.dat",".bash_history",".zsh_history"}
SENS_EXTS = {".pem",".key",".p12",".pfx",".jks",".kdbx"}
EXEC_EXTS = {".exe",".dll",".bat",".cmd",".com",".msi",".msp",".scr",".lnk",".pif",".cpl",".reg",".vbs",".vbe",".wsf",".wsh",".hta",".ps1",".psm1",".psd1",".jar",".app",".sh",".command"}

def is_sensitive(p, is_dir=False):
    if not p or not p.startswith("/") or any(ord(c) < 32 or ord(c) == 127 for c in p):
        return True
    norm = p.replace("\\\\", "/")
    low = norm.lower()
    segs = [s for s in low.split("/") if s]
    if segs and segs[0] in TOP_BLOCK:
        return True
    if low.startswith("/etc/shadow") or low.startswith("/etc/gshadow") or low.startswith("/etc/sudoers") or low == "/etc/master.passwd":
        return True
    if any(s in SENS_DIRS for s in segs):
        return True
    if "/.gemini/config/config.json" in low or "/.gemini/antigravity/oauth" in low:
        return True
    if not is_dir and segs:
        base = segs[-1]
        dot_idx = base.rfind(".")
        ext = base[dot_idx:] if dot_idx >= 0 else ""
        if base in SENS_NAMES or base.startswith(".env.") or ext in SENS_EXTS or ext in EXEC_EXTS:
            return True
    return False

def open_dir_no_symlink(rp):
    if not hasattr(os, "O_NOFOLLOW") or not hasattr(os, "O_DIRECTORY"):
        return None, 45
    parts = [c for c in rp.split("/") if c]
    dfd = os.open("/", os.O_RDONLY | os.O_DIRECTORY)
    try:
        for seg in parts:
            if seg in (".", ".."):
                os.close(dfd)
                return None, 42
            nfd = os.open(seg, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=dfd)
            os.close(dfd)
            dfd = nfd
        return dfd, 0
    except PermissionError:
        try:
            os.close(dfd)
        except OSError:
            pass
        return None, 46
    except OSError:
        try:
            os.close(dfd)
        except OSError:
            pass
        return None, 42

def open_realpath_no_symlink(rp):
    if not hasattr(os, "O_NOFOLLOW") or not hasattr(os, "O_DIRECTORY"):
        return None, 45
    parts = [c for c in rp.split("/") if c]
    if not parts:
        return None, 42
    dfd = os.open("/", os.O_RDONLY | os.O_DIRECTORY)
    try:
        for seg in parts[:-1]:
            if seg in (".", ".."):
                return None, 42
            nfd = os.open(seg, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=dfd)
            os.close(dfd)
            dfd = nfd
        leaf = parts[-1]
        if leaf in (".", ".."):
            return None, 42
        # Use O_NONBLOCK so FIFOs/named pipes fail immediately in fstat(S_ISREG) instead of hanging open()!
        fd = os.open(leaf, os.O_RDONLY | os.O_NOFOLLOW | getattr(os, "O_NONBLOCK", 0), dir_fd=dfd)
        return fd, 0
    except PermissionError:
        return None, 46
    except OSError:
        return None, 42
    finally:
        try:
            os.close(dfd)
        except OSError:
            pass
`;

async function runSshTextScript(
  alias,
  scriptText,
  { timeoutMs = STAT_TIMEOUT_MS, maxStdoutBytes = MAX_LIST_OUTPUT_BYTES, configPath = null } = {}
) {
  const releaseSlot = await acquireSshConcurrencySlot(alias);
  return new Promise((resolve, reject) => {
    let sshBin;
    try {
      sshBin = resolveTrustedSshBinary();
    } catch (err) {
      releaseSlot();
      reject(err);
      return;
    }
    const args = buildSshArgs(alias, configPath);
    let child;
    try {
      child = spawn(sshBin, args, {
        shell: false,
        windowsHide: true,
        stdio: ["pipe", "pipe", "pipe"],
      });
    } catch (err) {
      releaseSlot();
      reject(Object.assign(new Error(`无法启动本地 ssh 客户端：${err.message}`), { statusCode: 500 }));
      return;
    }

    let settled = false;
    const chunks = [];
    let totalOut = 0;
    let errText = "";

    const scheduleForceKill = () => {
      try {
        child.kill("SIGKILL");
      } catch {}
    };

    const finish = (err, data) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (err) reject(err);
      else resolve(data);
    };

    const timer = setTimeout(() => {
      scheduleForceKill();
      finish(
        Object.assign(
          new Error(`SSH 操作超时（${alias}，>${Math.round(timeoutMs / 1000)}s）。`),
          { statusCode: 504 }
        )
      );
    }, timeoutMs);

    child.stdout.on("data", (buf) => {
      if (settled) return;
      totalOut += buf.length;
      if (totalOut > maxStdoutBytes) {
        scheduleForceKill();
        finish(Object.assign(new Error("远端返回数据超出安全上限。"), { statusCode: 413 }));
        return;
      }
      chunks.push(buf);
    });

    child.stderr.on("data", (buf) => {
      if (errText.length < 4096) errText += buf.toString("utf8");
    });

    child.once("error", (err) => {
      releaseSlot();
      finish(Object.assign(new Error(`启动 ssh 失败：${err.message}`), { statusCode: 500 }));
    });

    child.once("close", (code) => {
      releaseSlot();
      finish(null, {
        code: code ?? -1,
        stdout: Buffer.concat(chunks),
        stderr: errText,
      });
    });

    child.stdin.on("error", () => {});
    child.stdin.end(`${scriptText}\n`, "utf8");
  });
}

// Descriptor-bound stat: resolves realpath, checks remote policy, opens target step-by-step with O_NOFOLLOW
// (verifying current read permission!), and reports fstat(fd) size & mtime.
export async function statRemoteFile(specInput, options = {}) {
  const spec = normalizeValidatedSpec(specInput, options);
  const cfgEntry = assertAuthorizedSshTarget(spec, options);
  const safeReqPath = assertSafeRemotePath(spec.remotePath, { isDir: false });
  const nonce = crypto.randomBytes(10).toString("hex");
  const marker = `__RP_STAT_${nonce}__`;
  const pathExpr = buildRemotePathExpr(safeReqPath);
  const needsHome = safeReqPath === "~" || safeReqPath.startsWith("~/");

  const script = `
${needsHome ? 'case "$HOME" in /*) ;; *) printf "__RP_STAT_%s__ERR:INVALID_HOME\\n" \'' + nonce + '\'; exit 0;; esac' : ""}
P=${pathExpr}
if ! command -v python3 >/dev/null 2>&1; then
  printf '__RP_STAT_%s__ERR:NO_PYTHON3\\n' '${nonce}'
  exit 0
fi
python3 - "$P" "${nonce}" "${MAX_REMOTE_FILE_BYTES}" << 'PY_EOF'
import os, stat, sys
p, nonce, max_bytes = sys.argv[1], sys.argv[2], int(sys.argv[3])
${REMOTE_PY_POLICY}
if not os.path.exists(p):
    print(f"__RP_STAT_{nonce}__ERR:NOT_FOUND")
    sys.exit(0)
rp = os.path.realpath(p)
if is_sensitive(rp, is_dir=False):
    print(f"__RP_STAT_{nonce}__ERR:FORBIDDEN")
    sys.exit(0)
fd, code = open_realpath_no_symlink(rp)
if code == 46:
    print(f"__RP_STAT_{nonce}__ERR:EACCES")
    sys.exit(0)
if code != 0 or fd is None:
    print(f"__RP_STAT_{nonce}__ERR:NOT_FILE")
    sys.exit(0)
try:
    st = os.fstat(fd)
    if not stat.S_ISREG(st.st_mode):
        print(f"__RP_STAT_{nonce}__ERR:NOT_FILE")
        sys.exit(0)
    if st.st_size > max_bytes:
        print(f"__RP_STAT_{nonce}__ERR:TOO_LARGE\\t{st.st_size}")
        sys.exit(0)
    print(f"__RP_STAT_{nonce}__OK\\t{st.st_size}\\t{int(st.st_mtime_ns)}\\t{int(st.st_dev)}\\t{int(st.st_ino)}\\t{rp}")
finally:
    os.close(fd)
PY_EOF
`;

  const res = await runSshTextScript(cfgEntry.alias, script, {
    timeoutMs: STAT_TIMEOUT_MS,
    maxStdoutBytes: 128 * 1024,
    configPath: cfgEntry.configPath,
  });

  if (res.code !== 0) {
    throw Object.assign(new Error(formatSshFailure(cfgEntry.alias, res.code, res.stderr)), {
      statusCode: 502,
    });
  }
  const text = res.stdout.toString("utf8");
  const idx = text.indexOf(marker);
  if (idx < 0 || idx > MAX_PREAMBLE_BYTES) {
    throw Object.assign(new Error(formatSshFailure(cfgEntry.alias, res.code, res.stderr)), {
      statusCode: 502,
    });
  }
  const line = text.slice(idx + marker.length).split(/\r?\n/)[0];
  if (line === "ERR:NOT_FOUND") {
    throw Object.assign(new Error(`远端文件不存在：${spec.displayUri}`), { statusCode: 404 });
  }
  if (line === "ERR:FORBIDDEN") {
    throw Object.assign(new Error(`安全策略拒绝访问远端敏感凭证或可执行文件：${spec.displayUri}`), {
      statusCode: 403,
    });
  }
  if (line === "ERR:EACCES") {
    throw Object.assign(new Error(`当前 SSH 账号无权读取该远端文件：${spec.displayUri}`), { statusCode: 403 });
  }
  if (line === "ERR:NOT_FILE") {
    throw Object.assign(new Error(`远端目标不是普通文件：${spec.displayUri}`), { statusCode: 400 });
  }
  if (line.startsWith("ERR:TOO_LARGE")) {
    throw Object.assign(
      new Error(`远端文件超过 ${Math.round(MAX_REMOTE_FILE_BYTES / 1024 / 1024)} MB 安全预览上限。`),
      { statusCode: 413 }
    );
  }
  if (line === "ERR:NO_PYTHON3" || line === "ERR:INVALID_HOME") {
    throw Object.assign(
      new Error(`远端服务器缺少安全描述符读取能力（${line}）：${spec.displayUri}`),
      { statusCode: 502 }
    );
  }
  if (!line.startsWith("OK\t")) {
    throw Object.assign(new Error(`远端文件信息解析失败：${spec.displayUri}`), { statusCode: 502 });
  }
  const parts = line.split("\t");
  const size = Number(parts[1]);
  const mtimeNsStr = parts[2] || "0";
  const devStr = parts[3] || "";
  const inoStr = parts[4] || "";
  const realRemotePath = parts.slice(5).join("\t");
  if (
    !Number.isInteger(size) ||
    size < 0 ||
    !/^-?\d+$/.test(mtimeNsStr) ||
    !/^\d+$/.test(devStr) ||
    !/^\d+$/.test(inoStr) ||
    !realRemotePath ||
    !realRemotePath.startsWith("/")
  ) {
    throw Object.assign(new Error(`远端文件元数据无效：${spec.displayUri}`), { statusCode: 502 });
  }
  if (size > MAX_REMOTE_FILE_BYTES) {
    throw Object.assign(
      new Error(`远端文件超过 ${Math.round(MAX_REMOTE_FILE_BYTES / 1024 / 1024)} MB 安全预览上限。`),
      { statusCode: 413 }
    );
  }
  assertSafeRemotePath(realRemotePath, { isDir: false });
  const mtimeMsRaw = Math.floor(Number(mtimeNsStr) / 1e6);
  const mtimeSec = Math.floor(Number(mtimeNsStr) / 1e9);
  return {
    realRemotePath,
    size,
    mtimeNs: mtimeNsStr,
    dev: devStr,
    ino: inoStr,
    mtimeMs: Number.isFinite(mtimeMsRaw) && mtimeMsRaw > 0 ? mtimeMsRaw : Date.now(),
    mtimeSec: Number.isFinite(mtimeSec) ? mtimeSec : 0,
  };
}

export function getRemoteCacheDirs() {
  const { cacheDir } = getDataPaths();
  const root = path.join(cacheDir, "remote_ssh");
  fs.mkdirSync(root, { recursive: true, mode: 0o700 });
  if (fs.lstatSync(root).isSymbolicLink()) {
    throw Object.assign(new Error("远端缓存目录异常（检测到符号链接/重解析点）。"), { statusCode: 500 });
  }
  const dataDir = path.join(root, "data");
  const indexDir = path.join(root, "index");
  const tmpDir = path.join(root, "tmp");
  for (const d of [dataDir, indexDir, tmpDir]) {
    fs.mkdirSync(d, { recursive: true, mode: 0o700 });
    if (fs.lstatSync(d).isSymbolicLink()) {
      throw Object.assign(new Error("远端缓存子目录异常（检测到符号链接/重解析点）。"), { statusCode: 500 });
    }
  }
  return { root, dataDir, indexDir, tmpDir };
}

export function isInsideRemoteCacheDir(filePath) {
  if (!filePath || typeof filePath !== "string") return false;
  try {
    const { cacheDir } = getDataPaths();
    const remoteRoot = path.join(cacheDir, "remote_ssh");
    if (isPathInsideDir(filePath, remoteRoot)) return true;
    const realRoot = safeRealpath(remoteRoot);
    const realFile = safeRealpath(filePath);
    return isPathInsideDir(realFile, realRoot) || isPathInsideDir(realFile, remoteRoot) || isPathInsideDir(filePath, realRoot);
  } catch {
    // Fail closed if cache path cannot be inspected
    return true;
  }
}

export function assertRemoteCachedFile(filePath) {
  if (!filePath || typeof filePath !== "string") {
    throw Object.assign(new Error("无效的远端缓存文件路径。"), { statusCode: 400 });
  }
  const { dataDir } = getRemoteCacheDirs();
  const realDataDir = safeRealpath(dataDir);
  const realPath = safeRealpath(filePath);
  if (!isPathInsideDir(realPath, realDataDir)) {
    throw Object.assign(new Error("安全策略拒绝访问远端缓存区外的路径。"), { statusCode: 403 });
  }
  const lstat = fs.lstatSync(realPath);
  if (!lstat.isFile() || lstat.isSymbolicLink()) {
    throw Object.assign(new Error("远端缓存目标不是普通文件。"), { statusCode: 403 });
  }
  if (isSensitivePath(realPath) || isBlockedExecutable(realPath)) {
    throw Object.assign(new Error("安全策略拒绝预览敏感或可执行缓存文件。"), { statusCode: 403 });
  }
  return { realPath, stat: lstat };
}

function computeFileSha256Sync(filePath, expectedSize) {
  const fd = fs.openSync(filePath, "r");
  try {
    const st = fs.fstatSync(fd);
    if (!st.isFile() || (typeof expectedSize === "number" && st.size !== expectedSize)) {
      return null;
    }
    const hasher = crypto.createHash("sha256");
    const buf = Buffer.allocUnsafe(65536);
    let offset = 0;
    while (offset < st.size) {
      const n = fs.readSync(fd, buf, 0, Math.min(buf.length, st.size - offset), offset);
      if (n <= 0) break;
      hasher.update(buf.subarray(0, n));
      offset += n;
    }
    if (offset !== st.size) return null;
    return hasher.digest("hex");
  } finally {
    fs.closeSync(fd);
  }
}

function getSafeCacheExt(rawBase) {
  const ext = path.posix.extname(rawBase || "").toLowerCase();
  if (SAFE_CACHE_EXTS.has(ext) && !isBlockedExecutable(`file${ext}`)) {
    return ext;
  }
  return ".txt";
}

function getIndexPathForCanonical(canonicalKey) {
  const { indexDir } = getRemoteCacheDirs();
  const keyHash = crypto.createHash("sha256").update(canonicalKey).digest("hex").slice(0, 32);
  return path.join(indexDir, `${keyHash}.json`);
}

function writeExclusiveFileSync(filePath, content) {
  const fd = fs.openSync(filePath, "wx", 0o600);
  try {
    fs.writeFileSync(fd, content);
  } finally {
    fs.closeSync(fd);
  }
}

function pruneRemoteCacheUnlocked(protectedDataFiles = new Set()) {
  try {
    const { dataDir, indexDir, tmpDir } = getRemoteCacheDirs();
    const now = Date.now();

    for (const f of fs.readdirSync(tmpDir, { withFileTypes: true })) {
      const full = path.join(tmpDir, f.name);
      try {
        const st = fs.lstatSync(full);
        if (now - st.mtimeMs > STALE_TMP_MS) {
          fs.rmSync(full, { recursive: true, force: true });
        }
      } catch {}
    }

    const entries = [];
    for (const f of fs.readdirSync(indexDir, { withFileTypes: true })) {
      if (!f.isFile() || !f.name.endsWith(".json")) continue;
      const idxPath = path.join(indexDir, f.name);
      try {
        const meta = JSON.parse(fs.readFileSync(idxPath, "utf8"));
        const dataFile = meta?.dataFile ? path.basename(meta.dataFile) : null;
        const dataPath = dataFile ? path.join(dataDir, dataFile) : null;
        if (!dataPath || !fs.existsSync(dataPath)) {
          fs.unlinkSync(idxPath);
          continue;
        }
        const st = fs.lstatSync(dataPath);
        if (!st.isFile() || st.isSymbolicLink()) {
          fs.unlinkSync(idxPath);
          continue;
        }
        const idxSt = fs.lstatSync(idxPath);
        const lastUsedMs = Math.max(st.mtimeMs, idxSt.mtimeMs);
        entries.push({
          idxPath,
          dataFile,
          size: st.size,
          mtimeMs: lastUsedMs,
          inGraceWindow: now - lastUsedMs < CACHE_PRUNE_GRACE_MS,
          protected: protectedDataFiles.has(dataFile),
        });
      } catch {
        try {
          fs.unlinkSync(idxPath);
        } catch {}
      }
    }

    entries.sort((a, b) => b.mtimeMs - a.mtimeMs);
    let totalBytes = 0;
    const keptData = new Set(protectedDataFiles);
    for (let i = 0; i < entries.length; i++) {
      const e = entries[i];
      const overCount = i >= MAX_REMOTE_CACHE_FILES;
      const overBytes = totalBytes + e.size > MAX_REMOTE_CACHE_BYTES && i > 0;
      const hardOverBytes = totalBytes + e.size > MAX_REMOTE_CACHE_BYTES * 2 && i > 0;
      // Preserve recently accessed blobs during grace window unless hard 2x byte cap is exceeded
      const shouldEvict = !e.protected && ((overCount || overBytes) && (!e.inGraceWindow || hardOverBytes));
      if (shouldEvict) {
        let removedIdx = false;
        try {
          fs.unlinkSync(e.idxPath);
          removedIdx = true;
        } catch {
          // Windows EBUSY/EPERM: retain dataFile so index stays valid and retryable on next prune
        }
        if (!removedIdx) {
          totalBytes += e.size;
          keptData.add(e.dataFile);
        }
      } else {
        totalBytes += e.size;
        keptData.add(e.dataFile);
      }
    }

    for (const f of fs.readdirSync(dataDir, { withFileTypes: true })) {
      if (!f.isFile()) continue;
      if (!keptData.has(f.name)) {
        try {
          const full = path.join(dataDir, f.name);
          const st = fs.lstatSync(full);
          if (now - st.mtimeMs >= CACHE_PRUNE_GRACE_MS || totalBytes > MAX_REMOTE_CACHE_BYTES) {
            fs.unlinkSync(full);
          }
        } catch {}
      }
    }
  } catch {
    // non-fatal
  }
}

export function pruneRemoteCache(protectedDataFiles = new Set()) {
  return withSyncFileLock("remote_ssh_cache", () => pruneRemoteCacheUnlocked(protectedDataFiles));
}

// Compute maximum suffix length of buf that is a prefix of needle (for chunk-split boundary safety)
function trailingPrefixMatchLen(buf, needle) {
  const maxCheck = Math.min(buf.length, needle.length - 1);
  for (let len = maxCheck; len > 0; len--) {
    let ok = true;
    const start = buf.length - len;
    for (let i = 0; i < len; i++) {
      if (buf[start + i] !== needle[i]) {
        ok = false;
        break;
      }
    }
    if (ok) return len;
  }
  return 0;
}

// Atomic single-descriptor component-by-component O_NOFOLLOW open + fstat + exact bounded stream!
async function streamRemoteFileToTemp(alias, realRemotePath, tmpDir, configPath = null) {
  const releaseSlot = await acquireSshConcurrencySlot(alias);
  return new Promise((resolve, reject) => {
    let sshBin;
    try {
      sshBin = resolveTrustedSshBinary();
    } catch (err) {
      releaseSlot();
      reject(err);
      return;
    }
    const nonce = crypto.randomBytes(12).toString("hex");
    const headerPrefix = Buffer.from(`__RP_DATA_${nonce}:`, "utf8");
    const rpExpr = posixSingleQuote(realRemotePath);
    const maxCap = MAX_REMOTE_FILE_BYTES;
    const script = `
RP=${rpExpr}
if ! command -v python3 >/dev/null 2>&1; then
  exit 45
fi
python3 - "$RP" "${nonce}" "${maxCap}" << 'PY_EOF'
import os, stat, sys
rp, nonce, max_bytes = sys.argv[1], sys.argv[2], int(sys.argv[3])
${REMOTE_PY_POLICY}
if is_sensitive(rp, is_dir=False):
    sys.exit(42)
fd, code = open_realpath_no_symlink(rp)
if code != 0 or fd is None:
    sys.exit(code or 42)
try:
    st = os.fstat(fd)
    if not stat.S_ISREG(st.st_mode):
        sys.exit(42)
    if st.st_size > max_bytes:
        sys.exit(43)
    out = sys.stdout.buffer
    out.write(f"__RP_DATA_{nonce}:{st.st_size}:{int(st.st_mtime_ns)}:{int(st.st_dev)}:{int(st.st_ino)}__\\n".encode("ascii"))
    out.flush()
    rem = st.st_size
    while rem > 0:
        chunk = os.read(fd, min(65536, rem))
        if not chunk:
            sys.exit(44)
        out.write(chunk)
        rem -= len(chunk)
    out.flush()
finally:
    os.close(fd)
PY_EOF
`;

    const tmpName = `fetch_${process.pid}_${Date.now()}_${crypto.randomBytes(6).toString("hex")}.part`;
    const tmpPath = path.join(tmpDir, tmpName);
    let ws = null;
    let settled = false;
    let foundHeader = false;
    let declaredSize = -1;
    let declaredMtimeNs = "0";
    let declaredDev = "";
    let declaredIno = "";
    let preamble = Buffer.alloc(0);
    let writtenBytes = 0;
    let errText = "";
    const hasher = crypto.createHash("sha256");

    try {
      const fd = fs.openSync(tmpPath, "wx", 0o600);
      ws = fs.createWriteStream(tmpPath, { fd, autoClose: true });
    } catch (err) {
      releaseSlot();
      reject(Object.assign(new Error(`创建本地缓存临时文件失败：${err.message}`), { statusCode: 500 }));
      return;
    }

    let child;
    try {
      child = spawn(sshBin, buildSshArgs(alias, configPath), {
        shell: false,
        windowsHide: true,
        stdio: ["pipe", "pipe", "pipe"],
      });
    } catch (err) {
      try {
        ws.destroy();
      } catch {}
      try {
        fs.unlinkSync(tmpPath);
      } catch {}
      releaseSlot();
      reject(Object.assign(new Error(`无法启动本地 ssh 客户端：${err.message}`), { statusCode: 500 }));
      return;
    }

    const scheduleForceKill = () => {
      try {
        child.kill("SIGKILL");
      } catch {}
    };

    const cleanupTmp = () => {
      try {
        if (ws) {
          ws.destroy();
          ws = null;
        }
      } catch {}
      try {
        if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
      } catch {}
    };

    const finish = (err, result) => {
      if (settled) return;
      settled = true;
      clearTimeout(timer);
      if (err) {
        scheduleForceKill();
        cleanupTmp();
        reject(err);
      } else {
        resolve(result);
      }
    };

    ws.on("error", (e) => {
      finish(Object.assign(new Error(`写入本地缓存失败：${e.message}`), { statusCode: 500 }));
    });

    const timer = setTimeout(() => {
      finish(
        Object.assign(
          new Error(`从 ${alias} 拉取文件超时（>${Math.round(FETCH_TIMEOUT_MS / 1000)}s）。`),
          { statusCode: 504 }
        )
      );
    }, FETCH_TIMEOUT_MS);

    const writePayload = (chunk) => {
      if (!chunk || chunk.length === 0) return;
      writtenBytes += chunk.length;
      if (writtenBytes > MAX_REMOTE_FILE_BYTES || (declaredSize >= 0 && writtenBytes > declaredSize)) {
        finish(
          Object.assign(
            new Error(`远端文件流字节数超出声明值或 ${Math.round(MAX_REMOTE_FILE_BYTES / 1024 / 1024)} MB 安全上限。`),
            { statusCode: 413 }
          )
        );
        return;
      }
      hasher.update(chunk);
      if (!ws.write(chunk)) {
        child.stdout.pause();
        ws.once("drain", () => {
          if (!settled) child.stdout.resume();
        });
      }
    };

    child.stdout.on("data", (buf) => {
      if (settled) return;
      if (foundHeader) {
        writePayload(buf);
        return;
      }
      preamble = Buffer.concat([preamble, buf]);
      const idx = preamble.indexOf(headerPrefix);
      if (idx > MAX_PREAMBLE_BYTES) {
        finish(
          Object.assign(
            new Error(`SSH 登录输出噪声过大，未定位到文件边界（${alias}）。`),
            { statusCode: 502 }
          )
        );
        return;
      }
      if (idx < 0) {
        // Account for partial headerPrefix split across chunk boundaries before enforcing MAX_PREAMBLE_BYTES
        const partialTail = trailingPrefixMatchLen(preamble, headerPrefix);
        const confirmedPreambleLen = preamble.length - partialTail;
        if (confirmedPreambleLen > MAX_PREAMBLE_BYTES) {
          finish(
            Object.assign(
              new Error(`SSH 登录输出噪声过大，未定位到文件边界（${alias}）。`),
              { statusCode: 502 }
            )
          );
        }
        return;
      }
      const nlIdx = preamble.indexOf(0x0a, idx + headerPrefix.length);
      if (nlIdx < 0) {
        if (preamble.length - idx > 256) {
          finish(Object.assign(new Error("远端文件流帧头损坏。"), { statusCode: 502 }));
        }
        return;
      }
      const headerTail = preamble.subarray(idx + headerPrefix.length, nlIdx).toString("ascii");
      const m = headerTail.match(/^(\d+):(-?\d+):(\d+):(\d+)__$/);
      if (!m) {
        finish(Object.assign(new Error("远端文件流帧头格式无效。"), { statusCode: 502 }));
        return;
      }
      declaredSize = Number(m[1]);
      declaredMtimeNs = m[2];
      declaredDev = m[3];
      declaredIno = m[4];
      const mtimeNsNum = Number(declaredMtimeNs);
      if (
        !Number.isInteger(declaredSize) ||
        declaredSize < 0 ||
        declaredSize > MAX_REMOTE_FILE_BYTES ||
        !Number.isFinite(mtimeNsNum) ||
        Math.abs(mtimeNsNum) > 1e20
      ) {
        finish(Object.assign(new Error("远端文件流声明元数据超出安全范围。"), { statusCode: 413 }));
        return;
      }
      foundHeader = true;
      const remainder = preamble.subarray(nlIdx + 1);
      preamble = Buffer.alloc(0);
      writePayload(remainder);
    });

    child.stderr.on("data", (buf) => {
      if (errText.length < 4096) errText += buf.toString("utf8");
    });

    child.once("error", (err) => {
      releaseSlot();
      finish(Object.assign(new Error(`启动 ssh 失败：${err.message}`), { statusCode: 500 }));
    });

    child.once("close", (code) => {
      releaseSlot();
      if (settled) return;
      if (code === 42) {
        finish(Object.assign(new Error(`远端文件不可读、已变更为符号链接或非普通文件：${realRemotePath}`), { statusCode: 403 }));
        return;
      }
      if (code === 46) {
        finish(Object.assign(new Error(`当前 SSH 账号无权读取该远端文件：${realRemotePath}`), { statusCode: 403 }));
        return;
      }
      if (code === 43) {
        finish(Object.assign(new Error(`远端文件超出 ${Math.round(MAX_REMOTE_FILE_BYTES / 1024 / 1024)} MB 安全预览上限。`), { statusCode: 413 }));
        return;
      }
      if (code === 45) {
        finish(Object.assign(new Error("远端服务器缺少安全描述符读取能力（python3 / O_NOFOLLOW），拒绝降级读取。"), { statusCode: 502 }));
        return;
      }
      if (code !== 0 || !foundHeader) {
        finish(Object.assign(new Error(formatSshFailure(alias, code, errText)), { statusCode: 502 }));
        return;
      }
      if (writtenBytes !== declaredSize) {
        finish(
          Object.assign(
            new Error(`远端文件传输不完整（声明 ${declaredSize} 字节，实收 ${writtenBytes} 字节），已拒绝缓存。`),
            { statusCode: 502 }
          )
        );
        return;
      }
      // Wait for underlying OS fd 'close' before renaming (critical on Windows!)
      ws.once("close", () => {
        const mtimeSec = Math.floor(Number(declaredMtimeNs) / 1e9);
        finish(null, {
          tmpPath,
          size: writtenBytes,
          mtimeNs: declaredMtimeNs,
          dev: declaredDev,
          ino: declaredIno,
          mtimeSec: Number.isFinite(mtimeSec) ? mtimeSec : 0,
          sha256: hasher.digest("hex"),
        });
      });
      ws.end();
    });

    child.stdin.on("error", () => {});
    child.stdin.end(`${script}\n`, "utf8");
  });
}

export async function fetchRemoteFile(specInput, options = {}) {
  const spec = normalizeValidatedSpec(specInput, options);
  const cfgEntry = assertAuthorizedSshTarget(spec, options);

  const forceRefresh = Boolean(options.forceRefresh);
  // Scope inflight deduplication & persisted index via JSON.stringify arrays (unambiguous field boundaries even if POSIX paths contain "|")!
  const scopeTuple = [cfgEntry.configPath || "", cfgEntry.hostName || "", cfgEntry.user || "", cfgEntry.port || 0];
  const inflightKey = JSON.stringify([...scopeTuple, spec.canonicalKey, forceRefresh ? "fresh" : "cached"]);
  if (inflightFetches.has(inflightKey)) {
    return inflightFetches.get(inflightKey);
  }

  const run = (async () => {
    // 1. Descriptor-bound stat (also re-verifies CURRENT remote read permission!)
    const statInfo = await statRemoteFile(spec, options);
    const canonicalDisplayUri = formatRemoteDisplayUri({
      host: cfgEntry.alias,
      user: null,
      port: null,
      remotePath: statInfo.realRemotePath,
    });
    const canonicalKey = buildRemoteCanonicalKey({
      host: cfgEntry.alias,
      user: cfgEntry.user,
      port: cfgEntry.port,
      remotePath: statInfo.realRemotePath,
    });
    const cleanName = path.posix.basename(statInfo.realRemotePath) || "remote-file";
    const { dataDir, tmpDir } = getRemoteCacheDirs();
    const indexPath = getIndexPathForCanonical(JSON.stringify([...scopeTuple, canonicalKey]));

    // 2. Coordinated cache hit check under cross-process cache lock (high-res mtimeNs + dev + ino + local SHA-256 verification!)
    if (!forceRefresh) {
      const hit = withSyncFileLock("remote_ssh_cache", () => {
        if (!fs.existsSync(indexPath)) return null;
        try {
          const cachedMeta = JSON.parse(fs.readFileSync(indexPath, "utf8"));
          const dataFile = cachedMeta?.dataFile ? path.basename(cachedMeta.dataFile) : "";
          const dataPath = dataFile ? path.join(dataDir, dataFile) : "";
          if (
            dataPath &&
            fs.existsSync(dataPath) &&
            cachedMeta.canonicalKey === canonicalKey &&
            cachedMeta.realRemotePath === statInfo.realRemotePath &&
            cachedMeta.size === statInfo.size &&
            cachedMeta.mtimeNs === statInfo.mtimeNs &&
            cachedMeta.dev === statInfo.dev &&
            cachedMeta.ino === statInfo.ino &&
            typeof cachedMeta.sha256 === "string" &&
            /^[0-9a-f]{64}$/i.test(cachedMeta.sha256)
          ) {
            const { realPath, stat } = assertRemoteCachedFile(dataPath);
            if (stat.size === statInfo.size) {
              const actualSha = computeFileSha256Sync(realPath, statInfo.size);
              if (actualSha && actualSha === cachedMeta.sha256) {
                const now = new Date();
                try {
                  fs.utimesSync(indexPath, now, now);
                  fs.utimesSync(realPath, now, now);
                } catch {}
                return {
                  localPath: realPath,
                  remote: {
                    host: cfgEntry.alias,
                    user: cfgEntry.user,
                    port: cfgEntry.port,
                    remotePath: statInfo.realRemotePath,
                    realRemotePath: statInfo.realRemotePath,
                    displayUri: canonicalDisplayUri,
                    canonicalKey,
                    name: cleanName,
                    size: statInfo.size,
                    mtimeNs: statInfo.mtimeNs,
                    dev: statInfo.dev,
                    ino: statInfo.ino,
                    mtimeMs: statInfo.mtimeMs,
                    sha256: cachedMeta.sha256,
                    cached: true,
                  },
                };
              }
            }
          }
        } catch {
          // fall through to fresh fetch
        }
        return null;
      });
      if (hit) return hit;
    }

    // 3. Atomic single-descriptor download (returns size + mtimeNs + dev + ino from the SAME opened fd!)
    const { tmpPath, size, mtimeNs, dev, ino, mtimeSec, sha256 } = await streamRemoteFileToTemp(
      cfgEntry.alias,
      statInfo.realRemotePath,
      tmpDir,
      cfgEntry.configPath
    );
    const safeExt = getSafeCacheExt(cleanName);
    const dataFile = `${sha256.slice(0, 32)}${safeExt}`;
    const dataPath = path.join(dataDir, dataFile);
    const mtimeMsFromNs = Math.floor(Number(mtimeNs) / 1e6);
    const actualMtimeMs = Number.isFinite(mtimeMsFromNs) && mtimeMsFromNs > 0 ? mtimeMsFromNs : Date.now();

    // 4. Coordinate immutable blob publish (self-healing if an existing file fails SHA-256) + index commit + prune in ONE atomic critical section!
    const published = withSyncFileLock("remote_ssh_cache", () => {
      try {
        let reuseExisting = false;
        if (fs.existsSync(dataPath)) {
          try {
            assertRemoteCachedFile(dataPath);
            const existingSha = computeFileSha256Sync(dataPath, size);
            if (existingSha && existingSha === sha256) {
              reuseExisting = true;
            }
          } catch {
            reuseExisting = false;
          }
        }
        if (reuseExisting) {
          try {
            fs.unlinkSync(tmpPath);
          } catch {}
        } else {
          if (fs.existsSync(dataPath)) {
            fs.unlinkSync(dataPath);
          }
          fs.renameSync(tmpPath, dataPath);
        }
      } catch (err) {
        try {
          if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
        } catch {}
        throw Object.assign(new Error(`发布远端缓存文件失败：${err.message}`), { statusCode: 500 });
      }

      const { realPath } = assertRemoteCachedFile(dataPath);
      const now = new Date();
      try {
        fs.utimesSync(realPath, now, now);
      } catch {}
      const metaPayload = {
        host: cfgEntry.alias,
        user: cfgEntry.user,
        port: cfgEntry.port,
        remotePath: statInfo.realRemotePath,
        realRemotePath: statInfo.realRemotePath,
        displayUri: canonicalDisplayUri,
        canonicalKey,
        name: cleanName,
        dataFile,
        size,
        sha256,
        mtimeNs,
        dev,
        ino,
        mtimeSec,
        mtimeMs: actualMtimeMs,
        fetchedAt: now.toISOString(),
      };
      const tmpIdx = path.join(tmpDir, `idx_${process.pid}_${Date.now()}_${crypto.randomBytes(5).toString("hex")}.json`);
      try {
        writeExclusiveFileSync(tmpIdx, JSON.stringify(metaPayload, null, 2));
        fs.renameSync(tmpIdx, indexPath);
      } catch (err) {
        try {
          if (fs.existsSync(tmpIdx)) fs.unlinkSync(tmpIdx);
        } catch {}
        throw Object.assign(new Error(`提交远端缓存索引失败：${err.message}`), { statusCode: 500 });
      }
      // Run prune inside the SAME critical section with the newly published blob explicitly protected!
      pruneRemoteCacheUnlocked(new Set([dataFile]));
      return { localPath: realPath, metaPayload };
    });

    return {
      localPath: published.localPath,
      remote: {
        ...published.metaPayload,
        cached: false,
      },
    };
  })();

  inflightFetches.set(inflightKey, run);
  try {
    return await run;
  } finally {
    if (inflightFetches.get(inflightKey) === run) {
      inflightFetches.delete(inflightKey);
    }
  }
}

// Descriptor-bound Python remote directory walker:
// - Opens root & child directories strictly via O_DIRECTORY | O_NOFOLLOW (dir_fd), zero symlink/TOCTOU traversal
// - Applies sensitive policy, extension/includeAll/includeCode & query filtering BEFORE record quota
// - Emits strictly valid UTF-8 NUL-terminated records parsed as raw bytes on Node
export async function listRemoteFiles(specInput, options = {}) {
  const spec = normalizeValidatedSpec(specInput, { ...options, allowEmptyPath: true });
  const cfgEntry = assertAuthorizedSshTarget(spec, options);
  const dirPath = assertSafeRemotePath(spec.remotePath || "~", { isDir: true });

  const maxFiles = Math.max(1, Math.min(400, Number(options.maxFiles) || 200));
  const includeAll = Boolean(options.includeAll);
  const includeCode = Boolean(options.includeCode);
  const query = String(options.query || "").trim().toLowerCase();
  const allowedExts = Object.entries(CATEGORY_BY_EXT)
    .filter(([, cat]) => cat !== "code" || includeCode || includeAll)
    .map(([ext]) => ext);
  const filterConfigJson = JSON.stringify({
    includeAll,
    allowedExts,
    query,
  });
  const nonce = crypto.randomBytes(10).toString("hex");
  const beginMarker = `__RP_LIST_BEGIN_${nonce}__`;
  const endMarker = `__RP_LIST_END_${nonce}__`;
  const metaMarker = `__RP_LIST_META_${nonce}__`;
  const errMarker = `__RP_LIST_ERR_${nonce}__`;
  const pathExpr = buildRemotePathExpr(dirPath);
  const filterExpr = posixSingleQuote(filterConfigJson);
  const needsHome = dirPath === "~" || dirPath.startsWith("~/");

  const script = `
${needsHome ? 'case "$HOME" in /*) ;; *) printf "%sINVALID_HOME\\n" \'' + errMarker + '\'; exit 0;; esac' : ""}
P=${pathExpr}
FLT=${filterExpr}
if ! command -v python3 >/dev/null 2>&1; then
  printf '%sNO_PYTHON3\\n' '${errMarker}'
  exit 0
fi
python3 - "$P" "${nonce}" "$FLT" << 'PY_EOF'
import json, os, stat, sys
p, nonce, flt_raw = sys.argv[1], sys.argv[2], sys.argv[3]
flt = json.loads(flt_raw)
include_all = bool(flt.get("includeAll"))
allowed_exts = set(flt.get("allowedExts") or [])
query_l = str(flt.get("query") or "").lower()
${REMOTE_PY_POLICY}
SKIP_DIRS = {".git","node_modules","__pycache__",".venv","venv",".ssh",".aws",".gnupg",".gpg",".kube",".azure",".docker",".next","target",".cache"}
MAX_RECORDS = 1500
MAX_BYTES = 1500000
MAX_VISITED = 20000

if not os.path.exists(p):
    print(f"__RP_LIST_ERR_{nonce}__NOT_FOUND")
    sys.exit(0)
rp = os.path.realpath(p)
if is_sensitive(rp, is_dir=True):
    print(f"__RP_LIST_ERR_{nonce}__FORBIDDEN")
    sys.exit(0)

root_fd, rcode = open_dir_no_symlink(rp)
if rcode == 45:
    print(f"__RP_LIST_ERR_{nonce}__NO_DIRFD")
    sys.exit(0)
if rcode == 46:
    print(f"__RP_LIST_ERR_{nonce}__EACCES")
    sys.exit(0)
if rcode != 0 or root_fd is None:
    print(f"__RP_LIST_ERR_{nonce}__NOT_DIR")
    sys.exit(0)

records = []
total_bytes = 0
visited = 0
truncated = False
root_prefix = "/" if rp == "/" else (rp + "/")

def walk_fd(dfd, cur_path, depth, is_root=False):
    global total_bytes, visited, truncated
    try:
        names = os.listdir(dfd)
    except PermissionError:
        if is_root:
            print(f"__RP_LIST_ERR_{nonce}__EACCES")
            sys.exit(0)
        return
    except OSError:
        if is_root:
            print(f"__RP_LIST_ERR_{nonce}__NOT_DIR")
            sys.exit(0)
        return

    sub_dirs = []
    for name in names:
        visited += 1
        if visited > MAX_VISITED:
            truncated = True
            return
        if not name or name in (".", "..") or name.startswith("~$"):
            continue
        # Strictly verify UTF-8 round-trip safety (skip non-UTF-8 bytes that JS strings cannot address accurately)
        try:
            name.encode("utf-8", errors="strict")
        except UnicodeEncodeError:
            continue
        if any(ord(c) < 32 or ord(c) == 127 for c in name):
            continue
        try:
            st = os.lstat(name, dir_fd=dfd)
        except OSError:
            continue
        if stat.S_ISLNK(st.st_mode):
            continue
        full = (cur_path.rstrip("/") + "/" + name) if cur_path != "/" else ("/" + name)
        if stat.S_ISDIR(st.st_mode):
            if depth < 4 and name.lower() not in SKIP_DIRS and not is_sensitive(full, is_dir=True):
                sub_dirs.append((name, full))
            continue
        if not stat.S_ISREG(st.st_mode):
            continue
        if is_sensitive(full, is_dir=False):
            continue
        low_name = name.lower()
        dot_idx = low_name.rfind(".")
        ext = low_name[dot_idx:] if dot_idx >= 0 else ""
        if not include_all and ext not in allowed_exts:
            continue
        rel = full[len(root_prefix):] if full.startswith(root_prefix) else name
        if query_l and (query_l not in low_name) and (query_l not in rel.lower()):
            continue
        try:
            rec = f"{st.st_size}\\t{int(st.st_mtime)}\\t{full}\\0".encode("utf-8", errors="strict")
        except UnicodeEncodeError:
            continue
        if b"\\x00" in rec[:-1]:
            continue
        if len(records) >= MAX_RECORDS or total_bytes + len(rec) > MAX_BYTES:
            truncated = True
            return
        records.append(rec)
        total_bytes += len(rec)

    for dname, full_d in sub_dirs:
        if truncated:
            return
        try:
            child_fd = os.open(dname, os.O_RDONLY | os.O_DIRECTORY | os.O_NOFOLLOW, dir_fd=dfd)
        except OSError:
            continue
        try:
            walk_fd(child_fd, full_d, depth + 1, is_root=False)
        finally:
            try:
                os.close(child_fd)
            except OSError:
                pass

try:
    walk_fd(root_fd, rp, 0, is_root=True)
finally:
    try:
        os.close(root_fd)
    except OSError:
        pass

out = sys.stdout.buffer
out.write(f"__RP_LIST_META_{nonce}__{1 if truncated else 0}\\t{rp}\\n".encode("utf-8", errors="strict"))
out.write(f"__RP_LIST_BEGIN_{nonce}__\\n".encode("ascii"))
for r in records:
    out.write(r)
out.write(f"\\n__RP_LIST_END_{nonce}__\\n".encode("ascii"))
out.flush()
PY_EOF
`;

  const res = await runSshTextScript(cfgEntry.alias, script, {
    timeoutMs: LIST_TIMEOUT_MS,
    maxStdoutBytes: MAX_LIST_OUTPUT_BYTES,
    configPath: cfgEntry.configPath,
  });

  if (res.code !== 0) {
    throw Object.assign(new Error(formatSshFailure(cfgEntry.alias, res.code, res.stderr)), {
      statusCode: 502,
    });
  }

  const stdoutBuf = res.stdout;
  const errMarkerBuf = Buffer.from(errMarker, "utf8");
  const errIdx = stdoutBuf.indexOf(errMarkerBuf);
  if (errIdx >= 0 && errIdx <= MAX_PREAMBLE_BYTES) {
    const errCode = stdoutBuf.subarray(errIdx + errMarkerBuf.length).toString("utf8").split(/\r?\n/)[0];
    if (errCode === "FORBIDDEN" || errCode === "EACCES") {
      throw Object.assign(
        new Error(
          errCode === "EACCES"
            ? `当前 SSH 账号无权读取该远端目录：${spec.displayUri}`
            : `安全策略拒绝扫描远端敏感目录：${spec.displayUri}`
        ),
        { statusCode: 403 }
      );
    }
    throw Object.assign(new Error(`远端目录不存在或不可访问（${errCode}）：${spec.displayUri}`), {
      statusCode: errCode === "NOT_DIR" || errCode === "NOT_FOUND" ? 404 : 502,
    });
  }

  const metaMarkerBuf = Buffer.from(metaMarker, "utf8");
  const beginMarkerBuf = Buffer.from(`${beginMarker}\n`, "utf8");
  const endMarkerBuf = Buffer.from(`\n${endMarker}\n`, "utf8");
  const metaIdx = stdoutBuf.indexOf(metaMarkerBuf);
  const beginIdx = stdoutBuf.indexOf(beginMarkerBuf);
  if (metaIdx < 0 || beginIdx < 0 || metaIdx > MAX_PREAMBLE_BYTES || beginIdx < metaIdx) {
    throw Object.assign(new Error(formatSshFailure(cfgEntry.alias, res.code, res.stderr)), { statusCode: 502 });
  }
  const metaLine = stdoutBuf.subarray(metaIdx + metaMarkerBuf.length, beginIdx).toString("utf8").split(/\r?\n/)[0];
  const tabPos = metaLine.indexOf("\t");
  const remoteTruncated = tabPos >= 0 && metaLine.slice(0, tabPos) === "1";
  const resolvedRoot = tabPos >= 0 ? metaLine.slice(tabPos + 1) : "";
  if (!resolvedRoot || !resolvedRoot.startsWith("/") || resolvedRoot.includes("\uFFFD")) {
    throw Object.assign(new Error(`远端目录规范路径无效：${spec.displayUri}`), { statusCode: 502 });
  }
  assertSafeRemotePath(resolvedRoot, { isDir: true });

  const payloadStart = beginIdx + beginMarkerBuf.length;
  const endIdx = stdoutBuf.indexOf(endMarkerBuf, payloadStart);
  if (endIdx < 0) {
    throw Object.assign(new Error(`远端目录扫描响应不完整：${spec.displayUri}`), { statusCode: 502 });
  }
  const payloadBuf = stdoutBuf.subarray(payloadStart, endIdx);
  // Strict framing: non-empty payload MUST end with NUL byte (0x00), else treat as protocol error!
  if (payloadBuf.length > 0 && payloadBuf[payloadBuf.length - 1] !== 0x00) {
    throw Object.assign(new Error(`远端目录扫描记录帧尾缺失 NUL 分隔符：${spec.displayUri}`), { statusCode: 502 });
  }

  const files = [];
  const rootPrefix = resolvedRoot === "/" ? "/" : `${resolvedRoot}/`;
  let cursor = 0;
  while (cursor < payloadBuf.length) {
    const nulPos = payloadBuf.indexOf(0x00, cursor);
    if (nulPos < 0) break;
    const recBuf = payloadBuf.subarray(cursor, nulPos);
    cursor = nulPos + 1;
    if (recBuf.length === 0) continue;
    const rec = recBuf.toString("utf8");
    // Skip any record that cannot round-trip cleanly through UTF-8 (contains U+FFFD replacement)
    if (rec.includes("\uFFFD")) continue;
    const t1 = rec.indexOf("\t");
    if (t1 < 0) continue;
    const t2 = rec.indexOf("\t", t1 + 1);
    if (t2 < 0) continue;
    const size = Number(rec.slice(0, t1));
    const mtimeSec = Number(rec.slice(t1 + 1, t2));
    const fullRemote = rec.slice(t2 + 1);
    if (!fullRemote || !fullRemote.startsWith(rootPrefix) || /[\x00-\x1f\x7f]/.test(fullRemote)) {
      continue;
    }

    const name = path.posix.basename(fullRemote);
    if (!name || name.startsWith("~$")) continue;
    if (isSensitiveRemotePath(fullRemote, { isDir: false }) || isBlockedExecutable(fullRemote)) continue;

    const ext = path.posix.extname(name).toLowerCase();
    let category = CATEGORY_BY_EXT[ext];
    if (!category) {
      if (!includeAll) continue;
      category = "code";
    }
    if (category === "code" && !includeCode && !includeAll) continue;

    const relPath = fullRemote.slice(rootPrefix.length);
    if (query && !name.toLowerCase().includes(query) && !relPath.toLowerCase().includes(query)) {
      continue;
    }

    const displayUri = formatRemoteDisplayUri({
      host: cfgEntry.alias,
      user: null,
      port: null,
      remotePath: fullRemote,
    });
    const canonicalKey = buildRemoteCanonicalKey({
      host: cfgEntry.alias,
      user: cfgEntry.user,
      port: cfgEntry.port,
      remotePath: fullRemote,
    });
    files.push({
      path: displayUri,
      remotePath: fullRemote,
      displayUri,
      canonicalKey,
      name,
      relPath,
      host: cfgEntry.alias,
      user: cfgEntry.user,
      port: cfgEntry.port,
      ext,
      category,
      size: Number.isFinite(size) ? size : 0,
      mtimeMs: Number.isFinite(mtimeSec) && mtimeSec > 0 ? Math.round(mtimeSec * 1000) : 0,
      isRemote: true,
    });
  }

  files.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return {
    host: cfgEntry.alias,
    user: cfgEntry.user,
    port: cfgEntry.port,
    root: dirPath,
    resolvedRoot,
    truncated: remoteTruncated || files.length > maxFiles,
    files: files.slice(0, maxFiles),
  };
}

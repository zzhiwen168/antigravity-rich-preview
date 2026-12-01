import fs from "node:fs";
import os from "node:os";
import path from "node:path";

const BLOCKED_EXECUTABLES = new Set([
  ".exe",
  ".dll",
  ".bat",
  ".cmd",
  ".com",
  ".msi",
  ".msp",
  ".scr",
  ".lnk",
  ".pif",
  ".cpl",
  ".reg",
  ".vbs",
  ".vbe",
  ".wsf",
  ".wsh",
  ".hta",
  ".ps1",
  ".psm1",
  ".psd1",
  ".jar",
  ".app",
  ".sh",
  ".command",
]);

const SENSITIVE_FILENAMES = new Set([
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
  "passwd",
  "sam",
  "ntuser.dat",
]);

const SENSITIVE_EXTS = new Set([".pem", ".key", ".p12", ".pfx", ".jks", ".kdbx"]);

const SENSITIVE_DIR_SEGMENTS = new Set([
  ".ssh",
  ".aws",
  ".gnupg",
  ".gpg",
  ".kube",
  ".azure",
  ".docker",
]);

export function safeRealpath(p) {
  try {
    return fs.realpathSync(p);
  } catch {
    return path.resolve(p);
  }
}

export function isPathInsideDir(targetPath, rootDir) {
  if (!targetPath || !rootDir) return false;
  const realTarget = safeRealpath(targetPath);
  const realRoot = safeRealpath(rootDir);
  const normTarget = process.platform === "win32" ? realTarget.toLowerCase() : realTarget;
  const normRoot = process.platform === "win32" ? realRoot.toLowerCase() : realRoot;
  if (normTarget === normRoot) return true;
  const prefix = normRoot.endsWith(path.sep) ? normRoot : normRoot + path.sep;
  return normTarget.startsWith(prefix);
}

export function isSensitivePath(filePath) {
  const real = safeRealpath(filePath);
  const lower = real.toLowerCase();
  const base = path.basename(lower);
  const ext = path.extname(lower);

  if (SENSITIVE_FILENAMES.has(base)) return true;
  if (base.startsWith(".env.")) return true;
  if (SENSITIVE_EXTS.has(ext)) return true;

  const segments = lower.split(/[\\/]+/).filter(Boolean);
  for (const seg of segments) {
    if (SENSITIVE_DIR_SEGMENTS.has(seg)) return true;
  }

  // Block Antigravity's own config/credentials files
  const geminiCfg = path.join(os.homedir(), ".gemini", "config", "config.json").toLowerCase();
  if (lower === geminiCfg) return true;
  if (lower.includes(`${path.sep}.gemini${path.sep}antigravity${path.sep}oauth`)) return true;

  return false;
}

export function isBlockedExecutable(filePath) {
  const ext = path.extname(filePath || "").toLowerCase();
  return BLOCKED_EXECUTABLES.has(ext);
}

export function assertReadablePreviewFile(filePath, options = {}) {
  const { allowedRoots = [], allowOutsideRoots = false } = options;
  if (!filePath || typeof filePath !== "string") {
    throw Object.assign(new Error("请提供有效的文件路径。"), { statusCode: 400 });
  }
  if (!fs.existsSync(filePath)) {
    throw Object.assign(new Error(`文件不存在：${filePath}`), { statusCode: 404 });
  }
  const st = fs.statSync(filePath);
  if (!st.isFile()) {
    throw Object.assign(new Error(`目标不是普通文件：${filePath}`), { statusCode: 400 });
  }

  const realPath = safeRealpath(filePath);
  if (isSensitivePath(realPath)) {
    throw Object.assign(new Error("安全策略拒绝预览敏感凭证或密钥文件。"), { statusCode: 403 });
  }
  if (isBlockedExecutable(realPath)) {
    throw Object.assign(new Error("安全策略拒绝预览或打开可执行程序/脚本文件。"), {
      statusCode: 403,
    });
  }

  if (!allowOutsideRoots && Array.isArray(allowedRoots) && allowedRoots.length > 0) {
    const inside = allowedRoots.some((root) => isPathInsideDir(realPath, root));
    if (!inside) {
      throw Object.assign(
        new Error("该文件不在已授权的工作区或导入目录范围内。请先将所在目录添加到工作区，或使用「选择本地文件」导入。"),
        { statusCode: 403 }
      );
    }
  }

  return { realPath, stat: st };
}

export function assertRevealableFile(filePath, options = {}) {
  const { allowedRoots = [], allowOutsideRoots = false } = options;
  if (!filePath || typeof filePath !== "string") {
    throw Object.assign(new Error("请提供有效的文件路径。"), { statusCode: 400 });
  }
  if (!fs.existsSync(filePath)) {
    throw Object.assign(new Error(`文件不存在：${filePath}`), { statusCode: 404 });
  }
  const st = fs.statSync(filePath);
  if (!st.isFile() && !st.isDirectory()) {
    throw Object.assign(new Error(`无效目标：${filePath}`), { statusCode: 400 });
  }
  const realPath = safeRealpath(filePath);
  if (isSensitivePath(realPath)) {
    throw Object.assign(new Error("安全策略拒绝定位敏感凭证或密钥文件。"), { statusCode: 403 });
  }
  if (!allowOutsideRoots && Array.isArray(allowedRoots) && allowedRoots.length > 0) {
    const inside = allowedRoots.some((root) => isPathInsideDir(realPath, root));
    if (!inside) {
      throw Object.assign(
        new Error("该路径不在已授权的工作区或导入目录范围内。"),
        { statusCode: 403 }
      );
    }
  }
  return { realPath, stat: st };
}

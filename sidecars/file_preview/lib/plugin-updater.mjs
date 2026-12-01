import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { execFile } from "node:child_process";
import { fileURLToPath } from "node:url";
import { getDataPaths, readState, saveUpdateInfo } from "./shared-state.mjs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

export const OFFICIAL_GITHUB_REPO = "zzhiwen168/antigravity-rich-preview";
export const RELEASE_API_URL = `https://api.github.com/repos/${OFFICIAL_GITHUB_REPO}/releases/latest`;
export const RAW_MANIFEST_URL = `https://raw.githubusercontent.com/${OFFICIAL_GITHUB_REPO}/main/plugin.json`;
export const AUTO_CHECK_TTL_MS = 6 * 60 * 60 * 1000; // 6 hours
export const RETRY_COOLDOWN_MS = 15 * 60 * 1000; // 15 minutes
const MAX_ZIP_BYTES = 45 * 1024 * 1024;
const ALLOWED_DOWNLOAD_HOSTS = new Set([
  "github.com",
  "api.github.com",
  "codeload.github.com",
  "objects.githubusercontent.com",
  "release-assets.githubusercontent.com",
  "raw.githubusercontent.com",
]);

const RUNTIME_COPY_ITEMS = [
  "plugin.json",
  "README.md",
  "mcp_config.json",
  "assets",
  "rules",
  "skills",
  "mcp/dist",
  "sidecars/file_preview/sidecar.json",
  "sidecars/file_preview/dist",
  "sidecars/file_preview/lib/scripts",
  "sidecars/file_preview/ui",
];

const SKIP_COPY_NAMES = new Set([".git", "node_modules", ".DS_Store", "Thumbs.db"]);

const runtimeState = {
  checkingPromise: null,
  updatingPromise: null,
  updatingIsAuto: false,
  isChecking: false,
  isUpdating: false,
  lastAttemptMs: 0,
  lastAutoAttemptVersion: null,
  lastResult: null,
  lastError: null,
};

export function isValidSemver(v) {
  return /^v?\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/.test(String(v || "").trim());
}

export function normalizeSemver(v) {
  const s = String(v || "").trim().replace(/^v/i, "");
  return isValidSemver(s) ? s : "";
}

export function compareSemver(a, b) {
  const sa = normalizeSemver(a);
  const sb = normalizeSemver(b);
  if (!sa || !sb) return 0;
  const [aMain, aPre = ""] = sa.split("-", 2);
  const [bMain, bPre = ""] = sb.split("-", 2);
  const pa = aMain.split(".").map((n) => Number(n));
  const pb = bMain.split(".").map((n) => Number(n));
  for (let i = 0; i < 3; i++) {
    if (pa[i] !== pb[i]) return pa[i] > pb[i] ? 1 : -1;
  }
  if (!aPre && bPre) return 1;
  if (aPre && !bPre) return -1;
  if (aPre !== bPre) return aPre > bPre ? 1 : -1;
  return 0;
}

export function resolvePluginRoot(startDir = __dirname) {
  let cur = path.resolve(startDir);
  for (let i = 0; i < 8; i++) {
    const manifest = path.join(cur, "plugin.json");
    if (fs.existsSync(manifest)) {
      try {
        const parsed = JSON.parse(fs.readFileSync(manifest, "utf8"));
        if (parsed && parsed.name === "rich-preview") {
          return cur;
        }
      } catch {
        // continue walking
      }
    }
    const parent = path.dirname(cur);
    if (parent === cur) break;
    cur = parent;
  }
  const installed = path.join(os.homedir(), ".gemini", "config", "plugins", "rich-preview");
  if (fs.existsSync(path.join(installed, "plugin.json"))) {
    return installed;
  }
  return path.resolve(startDir, "..", "..", "..");
}

export function isInstalledPluginDir(pluginRoot) {
  const norm = String(pluginRoot || "").replace(/\\/g, "/").toLowerCase();
  return norm.includes("/.gemini/config/plugins/");
}

export function readInstalledVersion(pluginRoot = resolvePluginRoot()) {
  try {
    const manifest = JSON.parse(fs.readFileSync(path.join(pluginRoot, "plugin.json"), "utf8"));
    return normalizeSemver(manifest?.version) || "0.0.0";
  } catch {
    return "0.0.0";
  }
}

function runExecFile(cmd, args, opts = {}) {
  return new Promise((resolve, reject) => {
    execFile(cmd, args, { windowsHide: true, timeout: 30000, ...opts }, (err, stdout, stderr) => {
      if (err) {
        const detail = String(stderr || stdout || err.message || "").trim();
        reject(new Error(detail || err.message));
        return;
      }
      resolve({ stdout: String(stdout || ""), stderr: String(stderr || "") });
    });
  });
}

function assertAllowedDownloadUrl(rawUrl) {
  let u;
  try {
    u = new URL(rawUrl);
  } catch {
    throw new Error("无效的更新下载地址。");
  }
  if (u.protocol !== "https:" || !ALLOWED_DOWNLOAD_HOSTS.has(u.hostname.toLowerCase())) {
    throw new Error(`安全策略拒绝从非官方域名下载更新：${u.hostname}`);
  }
  return u.toString();
}

function copyFiltered(src, dest) {
  const st = fs.statSync(src);
  if (st.isDirectory()) {
    fs.mkdirSync(dest, { recursive: true });
    for (const entry of fs.readdirSync(src)) {
      if (SKIP_COPY_NAMES.has(entry) || entry.startsWith(".update-staging-")) continue;
      copyFiltered(path.join(src, entry), path.join(dest, entry));
    }
  } else {
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.copyFileSync(src, dest);
  }
}

function locateExtractedPluginRoot(extractDir) {
  if (fs.existsSync(path.join(extractDir, "plugin.json"))) return extractDir;
  try {
    for (const name of fs.readdirSync(extractDir)) {
      const sub = path.join(extractDir, name);
      if (fs.existsSync(path.join(sub, "plugin.json"))) return sub;
    }
  } catch {
    // ignore
  }
  return null;
}

async function verifyExtractedBundleSyntax(rootDir) {
  const nodeBin = process.execPath || "node";
  const checks = [
    path.join(rootDir, "mcp", "dist", "server.mjs"),
    path.join(rootDir, "sidecars", "file_preview", "dist", "main.mjs"),
    path.join(rootDir, "sidecars", "file_preview", "ui", "app.js"),
  ];
  for (const file of checks) {
    if (fs.existsSync(file)) {
      await runExecFile(nodeBin, ["--check", file], { timeout: 15000 });
    }
  }
}

export async function triggerHostMcpRefresh() {
  const lsAddr = process.env.ANTIGRAVITY_LS_ADDRESS;
  const csrf = process.env.ANTIGRAVITY_CSRF_TOKEN;
  if (!lsAddr || !csrf || lsAddr === "test.invalid") return false;
  const url = `http://${lsAddr}/exa.language_server_pb.LanguageServerService/RefreshMcpServers`;
  try {
    const res = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "X-Codeium-Csrf-Token": csrf,
      },
      body: "{}",
      signal: AbortSignal.timeout(4000),
    });
    return res.ok;
  } catch {
    return false;
  }
}

export function getUpdateStateSnapshot(pluginRoot = resolvePluginRoot()) {
  const state = readState();
  const currentVersion = readInstalledVersion(pluginRoot);
  const info = state.updateInfo || {};
  const latestVersion = normalizeSemver(info.latestVersion) || currentVersion;
  const updateAvailable = compareSemver(latestVersion, currentVersion) > 0;
  const hasGit = fs.existsSync(path.join(pluginRoot, ".git"));
  const installed = isInstalledPluginDir(pluginRoot);
  return {
    ok: true,
    currentVersion,
    latestVersion,
    updateAvailable,
    releaseUrl: info.releaseUrl || `https://github.com/${OFFICIAL_GITHUB_REPO}/releases`,
    releaseNotes: info.releaseNotes || "",
    downloadUrl: info.downloadUrl || "",
    checkedAt: info.checkedAt || null,
    lastUpdatedAt: info.lastUpdatedAt || null,
    autoUpdate: state.settings?.autoUpdate !== false,
    installMode: hasGit ? "git" : "zip",
    isInstalledPluginDir: installed,
    canAutoUpdate: installed,
    isChecking: runtimeState.isChecking,
    isUpdating: runtimeState.isUpdating,
    lastResult: runtimeState.lastResult,
    lastError: runtimeState.lastError || info.lastError || null,
  };
}

export async function checkForUpdates({
  force = false,
  pluginRoot = resolvePluginRoot(),
  fetchImpl = globalThis.fetch,
} = {}) {
  if (runtimeState.checkingPromise) return runtimeState.checkingPromise;

  const state = readState();
  const prevInfo = state.updateInfo || {};
  const now = Date.now();
  const lastCheckedMs = prevInfo.checkedAt ? Date.parse(prevInfo.checkedAt) : 0;

  if (!force) {
    if (lastCheckedMs > 0 && now - lastCheckedMs < AUTO_CHECK_TTL_MS && prevInfo.latestVersion) {
      return getUpdateStateSnapshot(pluginRoot);
    }
    if (runtimeState.lastAttemptMs > 0 && now - runtimeState.lastAttemptMs < RETRY_COOLDOWN_MS) {
      return getUpdateStateSnapshot(pluginRoot);
    }
  }

  const checkJob = (async () => {
    runtimeState.isChecking = true;
    runtimeState.lastAttemptMs = Date.now();
    runtimeState.lastError = null;
    const currentVersion = readInstalledVersion(pluginRoot);

    try {
      if (typeof fetchImpl !== "function") {
        throw new Error("当前运行环境不支持网络请求。");
      }

      let latestVersion = "";
      let releaseUrl = `https://github.com/${OFFICIAL_GITHUB_REPO}/releases`;
      let releaseNotes = "";
      let downloadUrl = "";

      // 1. Primary: GitHub Releases API
      try {
        const res = await fetchImpl(RELEASE_API_URL, {
          method: "GET",
          headers: {
            Accept: "application/vnd.github+json",
            "User-Agent": `antigravity-rich-preview/${currentVersion}`,
          },
          signal: AbortSignal.timeout(8000),
        });
        if (res.ok) {
          const data = await res.json();
          const tagVer = normalizeSemver(data?.tag_name || data?.name);
          if (tagVer) {
            latestVersion = tagVer;
            releaseUrl = data?.html_url || `${releaseUrl}/tag/v${tagVer}`;
            releaseNotes = String(data?.body || "").slice(0, 1200);
            downloadUrl = `https://github.com/${OFFICIAL_GITHUB_REPO}/archive/refs/tags/v${tagVer}.zip`;
          }
        }
      } catch {
        // fall back to raw plugin.json below
      }

      // 2. Fallback: raw main/plugin.json (avoids GitHub API rate-limit issues)
      if (!latestVersion) {
        const res = await fetchImpl(`${RAW_MANIFEST_URL}?_t=${Date.now()}`, {
          method: "GET",
          headers: {
            "User-Agent": `antigravity-rich-preview/${currentVersion}`,
            "Cache-Control": "no-cache",
          },
          signal: AbortSignal.timeout(8000),
        });
        if (!res.ok) {
          throw new Error(`检查更新失败 (HTTP ${res.status})`);
        }
        const manifest = await res.json();
        const ver = normalizeSemver(manifest?.version);
        if (!ver) throw new Error("远端 plugin.json 版本号格式无效。");
        latestVersion = ver;
        releaseUrl = `https://github.com/${OFFICIAL_GITHUB_REPO}/releases/tag/v${ver}`;
        downloadUrl = `https://github.com/${OFFICIAL_GITHUB_REPO}/archive/refs/heads/main.zip`;
      }

      saveUpdateInfo({
        checkedAt: new Date().toISOString(),
        latestVersion,
        releaseUrl,
        releaseNotes,
        downloadUrl,
        lastError: null,
      });

      return getUpdateStateSnapshot(pluginRoot);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      runtimeState.lastError = msg;
      saveUpdateInfo({
        checkedAt: prevInfo.checkedAt || null,
        lastError: msg,
      });
      return {
        ...getUpdateStateSnapshot(pluginRoot),
        ok: false,
        error: msg,
      };
    }
  })();

  runtimeState.checkingPromise = checkJob;
  checkJob.finally(() => {
    runtimeState.isChecking = false;
    if (runtimeState.checkingPromise === checkJob) {
      runtimeState.checkingPromise = null;
    }
  });
  return checkJob;
}

export async function performPluginUpdate({
  isAuto = false,
  pluginRoot = resolvePluginRoot(),
  fetchImpl = globalThis.fetch,
  scheduleRestart = null,
} = {}) {
  if (runtimeState.updatingPromise) {
    if (isAuto || !runtimeState.updatingIsAuto) return runtimeState.updatingPromise;
    await runtimeState.updatingPromise.catch(() => {});
    if (runtimeState.updatingPromise) return runtimeState.updatingPromise;
  }

  runtimeState.updatingIsAuto = Boolean(isAuto);
  const updateJob = (async () => {
    runtimeState.isUpdating = true;
    runtimeState.lastError = null;
    const previousVersion = readInstalledVersion(pluginRoot);
    const installed = isInstalledPluginDir(pluginRoot);
    const hasGit = fs.existsSync(path.join(pluginRoot, ".git"));

    try {
      // Gate 0: Never silently overwrite a local development repo outside ~/.gemini/config/plugins/
      if (isAuto && !installed) {
        const res = {
          ok: false,
          skipped: true,
          reason: "dev_repo_auto_disabled",
          mode: hasGit ? "git" : "zip",
          previousVersion,
          currentVersion: previousVersion,
          message: "当前处于本地开发仓库，已跳过后台自动更新。",
          updatedAtMs: Date.now(),
        };
        runtimeState.lastResult = res;
        return res;
      }

      // Ensure fresh version check before applying
      const status = await checkForUpdates({ force: !isAuto, pluginRoot, fetchImpl });
      const targetVersion = normalizeSemver(status.latestVersion);
      if (!targetVersion || compareSemver(targetVersion, previousVersion) <= 0) {
        const res = {
          ok: false,
          skipped: true,
          upToDate: true,
          reason: "already_up_to_date",
          mode: hasGit ? "git" : "zip",
          previousVersion,
          currentVersion: previousVersion,
          message: `当前已是最新版本 (v${previousVersion})。`,
          updatedAtMs: Date.now(),
        };
        runtimeState.lastResult = res;
        return res;
      }

      // Channel A: Git fast-forward (if installed via git clone)
      if (hasGit) {
        const stRes = await runExecFile("git", ["-C", pluginRoot, "status", "--porcelain"]);
        if (stRes.stdout.trim().length > 0) {
          const msg = "本地插件目录有未提交改动，已跳过覆盖更新。";
          const res = {
            ok: false,
            skipped: true,
            reason: "dirty_worktree",
            mode: "git",
            previousVersion,
            currentVersion: previousVersion,
            message: msg,
            updatedAtMs: Date.now(),
          };
          runtimeState.lastResult = res;
          if (!isAuto) runtimeState.lastError = msg;
          return res;
        }

        const brRes = await runExecFile("git", ["-C", pluginRoot, "rev-parse", "--abbrev-ref", "HEAD"]);
        const branch = brRes.stdout.trim();
        if (branch !== "main") {
          const msg = `当前分支为 ${branch}（非 main），已跳过自动更新。`;
          const res = {
            ok: false,
            skipped: true,
            reason: "not_on_main_branch",
            mode: "git",
            previousVersion,
            currentVersion: previousVersion,
            message: msg,
            updatedAtMs: Date.now(),
          };
          runtimeState.lastResult = res;
          if (!isAuto) runtimeState.lastError = msg;
          return res;
        }

        await runExecFile("git", ["-C", pluginRoot, "fetch", "origin", "main", "--tags"]);
        const showRes = await runExecFile("git", ["-C", pluginRoot, "show", "origin/main:plugin.json"]);
        const remoteVer = normalizeSemver(JSON.parse(showRes.stdout || "{}")?.version);
        if (!remoteVer || compareSemver(remoteVer, previousVersion) <= 0) {
          const res = {
            ok: false,
            skipped: true,
            upToDate: true,
            reason: "already_up_to_date",
            mode: "git",
            previousVersion,
            currentVersion: previousVersion,
            message: `当前已是最新版本 (v${previousVersion})。`,
            updatedAtMs: Date.now(),
          };
          runtimeState.lastResult = res;
          return res;
        }

        try {
          await runExecFile("git", ["-C", pluginRoot, "merge-base", "--is-ancestor", "HEAD", "origin/main"]);
        } catch {
          const msg = "本地分支与远端已分叉，已跳过自动更新。";
          const res = {
            ok: false,
            skipped: true,
            reason: "diverged_worktree",
            mode: "git",
            previousVersion,
            currentVersion: previousVersion,
            message: msg,
            updatedAtMs: Date.now(),
          };
          runtimeState.lastResult = res;
          if (!isAuto) runtimeState.lastError = msg;
          return res;
        }

        await runExecFile("git", ["-C", pluginRoot, "pull", "--ff-only", "origin", "main"]);
        await verifyExtractedBundleSyntax(pluginRoot);

        const currentVersion = readInstalledVersion(pluginRoot);
        saveUpdateInfo({
          latestVersion: currentVersion,
          lastUpdatedAt: new Date().toISOString(),
          lastError: null,
        });
        await triggerHostMcpRefresh();
        const res = {
          ok: true,
          mode: "git",
          previousVersion,
          currentVersion,
          restarting: typeof scheduleRestart === "function",
          message: `已成功更新至 v${currentVersion}，正在重新加载面板…`,
          updatedAtMs: Date.now(),
        };
        runtimeState.lastResult = res;
        if (typeof scheduleRestart === "function") scheduleRestart();
        return res;
      }

      // Channel B: Release / Main ZIP archive (works for install.mjs & ZIP installs)
      const candidates = [
        status.downloadUrl || `https://github.com/${OFFICIAL_GITHUB_REPO}/archive/refs/tags/v${targetVersion}.zip`,
        `https://github.com/${OFFICIAL_GITHUB_REPO}/archive/refs/heads/main.zip`,
      ].filter((v, idx, arr) => v && arr.indexOf(v) === idx);

      const { dataDir } = getDataPaths();
      let lastErr = null;

      for (const rawUrl of candidates) {
        const safeUrl = assertAllowedDownloadUrl(rawUrl);
        const stagingDir = path.join(dataDir, `.update-staging-${Date.now()}_${process.pid}`);
        const zipPath = path.join(stagingDir, "release.zip");
        const extractDir = path.join(stagingDir, "extracted");
        const backupDir = path.join(stagingDir, "backup");

        try {
          fs.mkdirSync(extractDir, { recursive: true });
          const dlRes = await fetchImpl(safeUrl, {
            method: "GET",
            headers: { "User-Agent": `antigravity-rich-preview/${previousVersion}` },
            signal: AbortSignal.timeout(45000),
          });
          if (!dlRes.ok) {
            throw new Error(`下载更新包失败 (HTTP ${dlRes.status})`);
          }
          const buf = Buffer.from(await dlRes.arrayBuffer());
          if (buf.length < 4096 || buf.length > MAX_ZIP_BYTES || buf[0] !== 0x50 || buf[1] !== 0x4b) {
            throw new Error("下载的更新包格式或体积校验未通过。");
          }
          fs.writeFileSync(zipPath, buf);

          if (process.platform === "win32") {
            const psCmd = `Add-Type -AssemblyName System.IO.Compression.FileSystem; [System.IO.Compression.ZipFile]::ExtractToDirectory('${zipPath.replace(/'/g, "''")}', '${extractDir.replace(/'/g, "''")}')`;
            await runExecFile("powershell.exe", ["-NoProfile", "-NonInteractive", "-Command", psCmd], {
              timeout: 45000,
            });
          } else {
            await runExecFile("unzip", ["-oq", zipPath, "-d", extractDir], { timeout: 45000 });
          }

          const extractedRoot = locateExtractedPluginRoot(extractDir);
          const requiredFiles = [
            "plugin.json",
            "mcp/dist/server.mjs",
            "mcp/dist/file-viewer.html",
            "sidecars/file_preview/dist/main.mjs",
            "sidecars/file_preview/ui/index.html",
            "sidecars/file_preview/ui/app.js",
          ];
          if (!extractedRoot || !requiredFiles.every((rel) => fs.existsSync(path.join(extractedRoot, rel)))) {
            throw new Error("更新包缺少核心预构建运行文件，已中止覆盖。");
          }

          const extractedVer = readInstalledVersion(extractedRoot);
          if (!extractedVer || compareSemver(extractedVer, previousVersion) <= 0) {
            throw new Error(
              `下载包版本 (v${extractedVer || "未知"}) 不高于当前版本 (v${previousVersion})，已拒绝降级覆盖。`
            );
          }

          // Syntax preflight BEFORE touching live installation
          await verifyExtractedBundleSyntax(extractedRoot);

          // Backup current runtime files before overwriting
          fs.mkdirSync(backupDir, { recursive: true });
          for (const rel of RUNTIME_COPY_ITEMS) {
            const cur = path.join(pluginRoot, rel);
            if (fs.existsSync(cur)) {
              copyFiltered(cur, path.join(backupDir, rel));
            }
          }

          try {
            for (const rel of RUNTIME_COPY_ITEMS) {
              const src = path.join(extractedRoot, rel);
              if (fs.existsSync(src)) {
                copyFiltered(src, path.join(pluginRoot, rel));
              }
            }
          } catch (copyErr) {
            // Roll back on partial write error
            for (const rel of RUNTIME_COPY_ITEMS) {
              const bak = path.join(backupDir, rel);
              if (fs.existsSync(bak)) {
                try {
                  copyFiltered(bak, path.join(pluginRoot, rel));
                } catch {
                  // ignore rollback secondary error
                }
              }
            }
            throw copyErr;
          }

          try {
            fs.rmSync(stagingDir, { recursive: true, force: true });
          } catch {
            // ignore cleanup error
          }

          const currentVersion = readInstalledVersion(pluginRoot);
          saveUpdateInfo({
            latestVersion: currentVersion,
            lastUpdatedAt: new Date().toISOString(),
            lastError: null,
          });
          await triggerHostMcpRefresh();

          const res = {
            ok: true,
            mode: "zip",
            previousVersion,
            currentVersion,
            restarting: typeof scheduleRestart === "function",
            message: `已下载并升级至 v${currentVersion}，正在重新加载面板…`,
            updatedAtMs: Date.now(),
          };
          runtimeState.lastResult = res;
          if (typeof scheduleRestart === "function") scheduleRestart();
          return res;
        } catch (err) {
          lastErr = err;
          try {
            fs.rmSync(stagingDir, { recursive: true, force: true });
          } catch {
            // ignore
          }
        }
      }

      throw lastErr || new Error("未能下载可用的插件更新包。");
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      runtimeState.lastError = msg;
      saveUpdateInfo({ lastError: msg });
      const res = {
        ok: false,
        mode: hasGit ? "git" : "zip",
        previousVersion,
        currentVersion: readInstalledVersion(pluginRoot),
        message: msg,
        updatedAtMs: Date.now(),
      };
      runtimeState.lastResult = res;
      return res;
    }
  })();

  runtimeState.updatingPromise = updateJob;
  updateJob.finally(() => {
    runtimeState.isUpdating = false;
    runtimeState.updatingIsAuto = false;
    if (runtimeState.updatingPromise === updateJob) {
      runtimeState.updatingPromise = null;
    }
  });
  return updateJob;
}

export function startBackgroundAutoUpdateLoop({
  pluginRoot = resolvePluginRoot(),
  scheduleRestart = null,
} = {}) {
  if (
    process.env.RICH_PREVIEW_DISABLE_AUTO_UPDATE === "1" ||
    process.env.ANTIGRAVITY_LS_ADDRESS === "test.invalid"
  ) {
    return () => {};
  }

  const runOnce = async () => {
    try {
      const st = await checkForUpdates({ force: false, pluginRoot });
      if (
        st.updateAvailable &&
        st.autoUpdate &&
        st.canAutoUpdate &&
        !runtimeState.isUpdating &&
        runtimeState.lastAutoAttemptVersion !== st.latestVersion
      ) {
        runtimeState.lastAutoAttemptVersion = st.latestVersion;
        await performPluginUpdate({ isAuto: true, pluginRoot, scheduleRestart });
      }
    } catch {
      // background check should never crash sidecar
    }
  };

  const initialTimer = setTimeout(() => {
    void runOnce();
  }, 6000);
  initialTimer.unref?.();

  const periodicTimer = setInterval(() => {
    void runOnce();
  }, AUTO_CHECK_TTL_MS);
  periodicTimer.unref?.();

  return () => {
    clearTimeout(initialTimer);
    clearInterval(periodicTimer);
  };
}

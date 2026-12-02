#!/usr/bin/env node
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { pruneLegacyPreBundleArtifacts } from "../sidecars/file_preview/lib/plugin-updater.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, "..");
function parseTargetArg() {
  const argv = process.argv.slice(2);
  let targetVal = null;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === "--target") {
      const next = argv[i + 1];
      if (!next || next.startsWith("--") || !next.trim()) {
        console.error("Error: --target requires a non-empty directory path.");
        process.exit(1);
      }
      targetVal = path.resolve(next);
      i++;
    } else if (arg.startsWith("--target=")) {
      const val = arg.slice("--target=".length);
      if (!val || !val.trim()) {
        console.error("Error: --target= requires a non-empty directory path.");
        process.exit(1);
      }
      targetVal = path.resolve(val);
    }
  }
  return targetVal || path.join(os.homedir(), ".gemini", "config", "plugins", "rich-preview");
}

const TARGET_DIR = parseTargetArg();
const REBUILD = process.argv.includes("--rebuild");

const COPY_ITEMS = [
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

const SKIP_NAMES = new Set(["node_modules", ".git", ".DS_Store", "Thumbs.db"]);

function isRelativeParentTraversal(rel) {
  return rel === ".." || rel.startsWith(`..${path.sep}`);
}

function isSameOrNestedPath(a, b) {
  const normA = process.platform === "win32" ? path.resolve(a).toLowerCase() : path.resolve(a);
  const normB = process.platform === "win32" ? path.resolve(b).toLowerCase() : path.resolve(b);
  if (normA === normB) return true;
  const relAB = path.relative(normA, normB);
  const relBA = path.relative(normB, normA);
  return (
    (Boolean(relAB) && !isRelativeParentTraversal(relAB) && !path.isAbsolute(relAB)) ||
    (Boolean(relBA) && !isRelativeParentTraversal(relBA) && !path.isAbsolute(relBA))
  );
}

// Verify EVERY existing path component under realTargetRoot is a real non-symlink file/dir strictly inside realTargetRoot
function assertSafeTargetPath(realTargetRoot, targetPath, expectDir) {
  const rel = path.relative(realTargetRoot, targetPath);
  if (!rel || isRelativeParentTraversal(rel) || path.isAbsolute(rel)) {
    throw new Error(`Refusing to write outside target install root: ${targetPath}`);
  }
  const parts = rel.split(/[\\/]+/).filter(Boolean);
  let cur = realTargetRoot;
  for (let i = 0; i < parts.length; i++) {
    cur = path.join(cur, parts[i]);
    let lst;
    try {
      lst = fs.lstatSync(cur);
    } catch (err) {
      if (err && err.code === "ENOENT") {
        // Remaining segments do not exist yet — safe to create inside verified real parent
        break;
      }
      throw err;
    }
    if (lst.isSymbolicLink()) {
      throw new Error(`Refusing to write through symlink/junction: ${cur}`);
    }
    const isLast = i === parts.length - 1;
    if (!isLast && !lst.isDirectory()) {
      throw new Error(`Expected directory at target ancestor, found non-directory: ${cur}`);
    }
    if (isLast && expectDir && !lst.isDirectory()) {
      throw new Error(`Expected directory at target path, found file: ${cur}`);
    }
    if (isLast && !expectDir && !lst.isFile()) {
      throw new Error(`Expected regular file at target path, found non-file: ${cur}`);
    }
    const realCur = fs.realpathSync(cur);
    const realRel = path.relative(realTargetRoot, realCur);
    if (!realRel || isRelativeParentTraversal(realRel) || path.isAbsolute(realRel)) {
      throw new Error(`Target path escapes install root after realpath resolution: ${cur}`);
    }
  }
}

// Upfront read-only preflight over the entire copy tree BEFORE writing a single byte to TARGET_DIR!
function preflightCopyTree(src, dest, realTargetRoot) {
  const st = fs.lstatSync(src);
  if (st.isSymbolicLink()) {
    throw new Error(`Refusing to copy symlink from source tree: ${src}`);
  }
  if (st.isDirectory()) {
    assertSafeTargetPath(realTargetRoot, dest, true);
    for (const entry of fs.readdirSync(src)) {
      if (SKIP_NAMES.has(entry)) continue;
      preflightCopyTree(path.join(src, entry), path.join(dest, entry), realTargetRoot);
    }
  } else {
    assertSafeTargetPath(realTargetRoot, dest, false);
  }
}

// Atomic exclusive-create temp file + renameSync replacement:
// Never overwrites an existing destination inode in place, so even a pre-existing hardlink inside targetDir
// is safely unlinked/replaced without mutating any external file sharing that inode!
function copyFileAtomicReplace(src, dest, parentDir) {
  const data = fs.readFileSync(src);
  const tmpName = `.rp-install-${process.pid}-${crypto.randomBytes(8).toString("hex")}.tmp`;
  const tmpPath = path.join(parentDir, tmpName);
  let fd = null;
  try {
    fd = fs.openSync(tmpPath, "wx", 0o600);
    fs.writeFileSync(fd, data);
    fs.closeSync(fd);
    fd = null;
    fs.renameSync(tmpPath, dest);
  } catch (err) {
    if (fd !== null) {
      try {
        fs.closeSync(fd);
      } catch {
        // ignore
      }
    }
    try {
      fs.unlinkSync(tmpPath);
    } catch {
      // ignore
    }
    throw err;
  }
}

function copyFilteredSafe(src, dest, realTargetRoot) {
  const st = fs.lstatSync(src);
  if (st.isSymbolicLink()) {
    throw new Error(`Refusing to copy symlink from source tree: ${src}`);
  }
  if (st.isDirectory()) {
    assertSafeTargetPath(realTargetRoot, dest, true);
    fs.mkdirSync(dest, { recursive: true });
    for (const entry of fs.readdirSync(src)) {
      if (SKIP_NAMES.has(entry)) continue;
      copyFilteredSafe(path.join(src, entry), path.join(dest, entry), realTargetRoot);
    }
  } else {
    assertSafeTargetPath(realTargetRoot, dest, false);
    const parentDir = path.dirname(dest);
    if (parentDir !== realTargetRoot) {
      assertSafeTargetPath(realTargetRoot, parentDir, true);
    }
    fs.mkdirSync(parentDir, { recursive: true });
    assertSafeTargetPath(realTargetRoot, dest, false);
    copyFileAtomicReplace(src, dest, parentDir);
  }
}

function prepareVerifiedTargetRoot(targetDir, repoRoot) {
  const resolvedTarget = path.resolve(targetDir);
  const realRepo = fs.realpathSync(repoRoot);

  // Check whether targetDir itself already exists as a symlink/junction BEFORE creating or writing anything!
  let existed = false;
  try {
    const lst = fs.lstatSync(resolvedTarget);
    existed = true;
    if (lst.isSymbolicLink() || !lst.isDirectory()) {
      throw new Error(`Refusing to install into symlink/junction or non-directory target: ${resolvedTarget}`);
    }
  } catch (err) {
    if (!err || err.code !== "ENOENT") throw err;
  }

  // For a non-existent target, verify EVERY existing ancestor AND check overlap with realRepo BEFORE mkdirSync!
  if (!existed) {
    const parsed = path.parse(resolvedTarget);
    const parts = resolvedTarget.slice(parsed.root.length).split(/[\\/]+/).filter(Boolean);
    let cur = parsed.root;
    let deepestExisting = parsed.root;
    let missingIdx = parts.length;
    for (let i = 0; i < parts.length; i++) {
      cur = path.join(cur, parts[i]);
      try {
        const lst = fs.lstatSync(cur);
        if (lst.isSymbolicLink()) {
          throw new Error(`Refusing to install under symlinked ancestor: ${cur}`);
        }
        if (!lst.isDirectory()) {
          throw new Error(`Cannot create install directory under non-directory: ${cur}`);
        }
        deepestExisting = cur;
      } catch (err) {
        if (err && err.code === "ENOENT") {
          missingIdx = i;
          break;
        }
        throw err;
      }
    }
    const realAncestor = fs.realpathSync(deepestExisting);
    const projectedTarget = path.join(realAncestor, ...parts.slice(missingIdx));
    if (isSameOrNestedPath(projectedTarget, realRepo)) {
      throw new Error(`Refusing to install into or overlapping source repository: ${projectedTarget}`);
    }
    fs.mkdirSync(resolvedTarget, { recursive: true });
  }

  const realTarget = fs.realpathSync(resolvedTarget);
  if (isSameOrNestedPath(realTarget, realRepo)) {
    throw new Error(`Refusing to install into or overlapping source repository: ${realTarget}`);
  }
  return { realTarget, realRepo };
}

function run(cmd, args, cwd) {
  console.log(`> ${cmd} ${args.join(" ")}`);
  const res = spawnSync(cmd, args, {
    cwd,
    stdio: "inherit",
    shell: process.platform === "win32",
  });
  if (res.status !== 0) process.exit(res.status || 1);
}

const prebuiltMissing =
  !fs.existsSync(path.join(REPO_ROOT, "mcp", "dist", "server.mjs")) ||
  !fs.existsSync(path.join(REPO_ROOT, "mcp", "dist", "file-viewer.html")) ||
  !fs.existsSync(path.join(REPO_ROOT, "sidecars", "file_preview", "dist", "main.mjs"));

if (REBUILD || prebuiltMissing) {
  const npmCmd = process.platform === "win32" ? "npm.cmd" : "npm";
  run(npmCmd, ["run", "setup"], REPO_ROOT);
  run(process.execPath, [path.join(REPO_ROOT, "scripts", "build.mjs")], REPO_ROOT);
}

console.log(`Installing self-contained Rich File Preview into: ${TARGET_DIR}`);
const { realTarget, realRepo } = prepareVerifiedTargetRoot(TARGET_DIR, REPO_ROOT);

// Preflight EVERY target path BEFORE copying a single file so symlink/junction redirects fail atomically with zero writes!
for (const item of COPY_ITEMS) {
  const from = path.join(REPO_ROOT, item);
  const to = path.join(realTarget, item);
  if (fs.existsSync(from)) {
    preflightCopyTree(from, to, realTarget);
  }
}

for (const item of COPY_ITEMS) {
  const from = path.join(REPO_ROOT, item);
  const to = path.join(realTarget, item);
  if (fs.existsSync(from)) {
    copyFilteredSafe(from, to, realTarget);
  }
}

// Symlink- & junction-safe pruning of obsolete pre-bundle v1.0.0 legacy files from verified realTarget
const legacyCleanup = pruneLegacyPreBundleArtifacts(realTarget, {
  disallowRealpath: realRepo,
  requireInstalledPluginDir: false,
});
if (legacyCleanup.removed.length > 0) {
  console.log(`Cleaned ${legacyCleanup.removed.length} obsolete legacy artifact(s) from target install dir.`);
}
if (legacyCleanup.remaining.length > 0) {
  console.warn(
    `[WARN] ${legacyCleanup.remaining.length} legacy item(s) could not be removed cleanly:\n` +
      legacyCleanup.remaining.map((r) => `  - ${r.rel}: ${r.reason}`).join("\n")
  );
}

console.log("\nRich File Preview installed successfully (zero npm install required)!");
console.log("Next steps in Antigravity Desktop:");
console.log("  1. Open Customizations -> Installed -> Rich File Preview.");
console.log("  2. Ensure the plugin and its Rich File Preview sidecar are enabled (restart MCP if upgrading).");
console.log("  3. Click any .html / .pptx / .docx / .xlsx / .csv file to render it directly in the side pane!");

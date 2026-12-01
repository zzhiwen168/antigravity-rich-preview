#!/usr/bin/env node
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, "..");
const TARGET_DIR = path.join(os.homedir(), ".gemini", "config", "plugins", "rich-preview");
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

function copyFiltered(src, dest) {
  const st = fs.statSync(src);
  if (st.isDirectory()) {
    fs.mkdirSync(dest, { recursive: true });
    for (const entry of fs.readdirSync(src)) {
      if (SKIP_NAMES.has(entry)) continue;
      copyFiltered(path.join(src, entry), path.join(dest, entry));
    }
  } else {
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.copyFileSync(src, dest);
  }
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
fs.mkdirSync(TARGET_DIR, { recursive: true });

for (const item of COPY_ITEMS) {
  const from = path.join(REPO_ROOT, item);
  const to = path.join(TARGET_DIR, item);
  if (fs.existsSync(from)) {
    copyFiltered(from, to);
  }
}

// Clean obsolete ESM-only pdfjs vendor copies superseded by classic pdf-bundle.js
for (const oldVendor of ["pdf.min.mjs", "pdf.worker.min.mjs"]) {
  const obsoletePath = path.join(TARGET_DIR, "sidecars", "file_preview", "ui", "vendor", oldVendor);
  if (fs.existsSync(obsoletePath)) {
    try {
      fs.unlinkSync(obsoletePath);
    } catch {
      // ignore
    }
  }
}

console.log("\nRich File Preview installed successfully (zero npm install required)!");
console.log("Next steps in Antigravity Desktop:");
console.log("  1. Open Customizations -> Installed -> Rich File Preview.");
console.log("  2. Ensure the plugin and its Rich File Preview sidecar are enabled (restart MCP if upgrading).");
console.log("  3. Click any .html / .pptx / .docx / .xlsx / .csv file to render it directly in the side pane!");

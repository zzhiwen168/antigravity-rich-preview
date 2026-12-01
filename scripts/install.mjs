#!/usr/bin/env node
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, "..");
const TARGET_DIR = path.join(os.homedir(), ".gemini", "config", "plugins", "rich-preview");

const COPY_ITEMS = [
  "plugin.json",
  "mcp_config.json",
  "assets",
  "rules",
  "skills",
  "mcp",
  "sidecars",
];

const SKIP_NAMES = new Set(["node_modules", "dist", ".git", ".DS_Store", "Thumbs.db"]);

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
  if (res.status !== 0) {
    process.exit(res.status || 1);
  }
}

console.log(`Installing Rich File Preview into: ${TARGET_DIR}`);
fs.mkdirSync(TARGET_DIR, { recursive: true });

for (const item of COPY_ITEMS) {
  const from = path.join(REPO_ROOT, item);
  const to = path.join(TARGET_DIR, item);
  if (fs.existsSync(from)) {
    copyFiltered(from, to);
  }
}

const npmCmd = process.platform === "win32" ? "npm.cmd" : "npm";
run(npmCmd, ["--prefix", path.join(TARGET_DIR, "sidecars", "file_preview"), "install", "--no-audit", "--no-fund"], TARGET_DIR);
run(npmCmd, ["--prefix", path.join(TARGET_DIR, "mcp"), "install", "--no-audit", "--no-fund"], TARGET_DIR);
run(process.execPath, [path.join(TARGET_DIR, "mcp", "build-app.mjs")], TARGET_DIR);

console.log("\nRich File Preview installed successfully!");
console.log("Next steps in Antigravity Desktop:");
console.log("  1. Open Customizations -> Installed -> Rich File Preview.");
console.log("  2. Ensure the plugin and its Rich File Preview sidecar are enabled (restart MCP if upgrading).");
console.log("  3. Click any .html / .pptx / .docx / .xlsx / .csv file to render it directly in the side pane!");

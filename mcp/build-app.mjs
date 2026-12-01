import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const APP_DIR = path.join(__dirname, "app");
const DIST_DIR = path.join(__dirname, "dist");
const SIDECAR_NM = path.join(__dirname, "..", "sidecars", "file_preview", "node_modules");

const outPath = process.argv[2] ? path.resolve(process.argv[2]) : path.join(DIST_DIR, "file-viewer.html");
fs.mkdirSync(path.dirname(outPath), { recursive: true });

const result = await build({
  entryPoints: [path.join(APP_DIR, "viewer.mjs")],
  bundle: true,
  minify: true,
  format: "iife",
  platform: "browser",
  target: ["es2022"],
  write: false,
  define: {
    "process.env.NODE_ENV": '"production"',
  },
});

const bundledJs = result.outputFiles[0].text.replace(/<\/script/gi, "<\\/script");
const css = fs.readFileSync(path.join(APP_DIR, "viewer.css"), "utf8");
const jszipJs = fs
  .readFileSync(path.join(SIDECAR_NM, "jszip", "dist", "jszip.min.js"), "utf8")
  .replace(/<\/script/gi, "<\\/script");
const docxPreviewJs = fs
  .readFileSync(path.join(SIDECAR_NM, "docx-preview", "dist", "docx-preview.min.js"), "utf8")
  .replace(/<\/script/gi, "<\\/script");

const html = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Rich File Preview</title>
  <style id="rp-viewer-style">${css}</style>
</head>
<body>
  <div id="rp-root">
    <header id="rp-topbar">
      <div class="rp-file-meta">
        <span id="rp-badge" class="rp-badge">FILE</span>
        <span id="rp-filename" class="rp-filename">加载中...</span>
      </div>
      <div id="rp-controls" class="rp-controls"></div>
    </header>
    <div id="rp-notice" class="rp-hidden"></div>
    <main id="rp-stage">
      <div id="rp-loading">
        <div class="rp-spinner"></div>
        <div id="rp-loading-text" class="rp-loading-text">正在连接 Antigravity 视图...</div>
      </div>
      <div id="rp-mount"></div>
    </main>
  </div>
  <script>${jszipJs}</script>
  <script>${docxPreviewJs}</script>
  <script>${bundledJs}</script>
</body>
</html>
`;

fs.writeFileSync(outPath, html, "utf8");
const sizeKb = (Buffer.byteLength(html, "utf8") / 1024).toFixed(1);
console.log(`Built ${outPath} (${sizeKb} KB)`);

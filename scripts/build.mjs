#!/usr/bin/env node
import fs from "node:fs";
import path from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = path.resolve(__dirname, "..");

function parseArg(flag) {
  const idx = process.argv.indexOf(flag);
  return idx >= 0 && process.argv[idx + 1] ? path.resolve(process.argv[idx + 1]) : null;
}

const DEPS_ROOT = parseArg("--deps-root") || REPO_ROOT;
const MCP_NM = path.join(DEPS_ROOT, "mcp", "node_modules");
const SIDECAR_NM = path.join(DEPS_ROOT, "sidecars", "file_preview", "node_modules");

if (!fs.existsSync(path.join(MCP_NM, "esbuild"))) {
  console.error(`Missing esbuild in ${MCP_NM}. Run "npm run setup" first.`);
  process.exit(1);
}

const mcpRequire = createRequire(path.join(DEPS_ROOT, "mcp", "package.json"));
const { build } = mcpRequire("esbuild");

const NODE_PATHS = [MCP_NM, SIDECAR_NM];
const PLUGIN_MANIFEST = JSON.parse(fs.readFileSync(path.join(REPO_ROOT, "plugin.json"), "utf8"));
const PLUGIN_VERSION = PLUGIN_MANIFEST.version || "1.3.0";
const ESM_CJS_BANNER =
  'import { createRequire as __rpCreateRequire } from "node:module"; const require = __rpCreateRequire(import.meta.url);';

async function buildMcpAppHtml() {
  const appEntry = path.join(REPO_ROOT, "mcp", "app", "viewer.mjs");
  const cssPath = path.join(REPO_ROOT, "mcp", "app", "viewer.css");
  const outPath = path.join(REPO_ROOT, "mcp", "dist", "file-viewer.html");
  fs.mkdirSync(path.dirname(outPath), { recursive: true });

  // Resolve pdfjs-dist imports from SIDECAR_NM even when DEPS_ROOT !== REPO_ROOT
  const pdfAliasPlugin = {
    name: "resolve-deps-root",
    setup(b) {
      b.onResolve({ filter: /pdfjs-dist\/build\/(pdf(?:\.worker)?\.min\.mjs)$/ }, (args) => {
        const m = args.path.match(/(pdf(?:\.worker)?\.min\.mjs)$/);
        return { path: path.join(SIDECAR_NM, "pdfjs-dist", "build", m[1]) };
      });
    },
  };

  const res = await build({
    entryPoints: [appEntry],
    bundle: true,
    minify: true,
    format: "iife",
    platform: "browser",
    target: ["es2022"],
    charset: "utf8",
    nodePaths: NODE_PATHS,
    plugins: [pdfAliasPlugin],
    write: false,
    define: {
      "process.env.NODE_ENV": '"production"',
      __RP_VERSION__: JSON.stringify(PLUGIN_VERSION),
    },
  });

  const bundledJs = res.outputFiles[0].text.replace(/<\/script/gi, "<\\/script");
  const css = fs.readFileSync(cssPath, "utf8");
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
    <div id="rp-tabbar" class="rp-hidden">
      <div id="rp-tab-list" class="rp-tab-list"></div>
      <div class="rp-tabbar-right">
        <button id="rp-quota-btn" class="rp-quota-btn" title="设置最大同时预览窗口数（默认 3）">⚙️ 1/3</button>
      </div>
    </div>
    <div id="rp-settings-pop" class="rp-settings-pop rp-hidden">
      <div class="rp-set-head">
        <span>多文件预览上限</span>
        <span id="rp-set-usage" class="rp-set-usage">1 / 3</span>
      </div>
      <div class="rp-set-row">
        <button type="button" id="rp-set-minus" class="rp-btn">-</button>
        <input id="rp-set-range" type="range" min="1" max="8" step="1" value="3" style="flex:1;accent-color:var(--rp-accent);" />
        <button type="button" id="rp-set-plus" class="rp-btn">+</button>
        <span id="rp-set-val" class="rp-set-val">3</span>
      </div>
      <div class="rp-set-hint">默认 3 个（可设 1–8）。超出上限自动关闭最早未固定标签以节省内存。</div>
      <div class="rp-set-foot">
        <button type="button" id="rp-set-clear" class="rp-btn">关闭未固定</button>
        <button type="button" id="rp-set-close" class="rp-btn active">完成</button>
      </div>
    </div>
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
  console.log(`[1/4] Built mcp/dist/file-viewer.html (${(Buffer.byteLength(html) / 1024).toFixed(1)} KB)`);
}

async function buildMcpServer() {
  const outPath = path.join(REPO_ROOT, "mcp", "dist", "server.mjs");
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  await build({
    entryPoints: [path.join(REPO_ROOT, "mcp", "server.mjs")],
    outfile: outPath,
    bundle: true,
    minify: true,
    platform: "node",
    format: "esm",
    target: ["node20"],
    nodePaths: NODE_PATHS,
    define: { __RP_VERSION__: JSON.stringify(PLUGIN_VERSION) },
    banner: { js: ESM_CJS_BANNER },
  });
  const kb = (fs.statSync(outPath).size / 1024).toFixed(1);
  console.log(`[2/4] Built mcp/dist/server.mjs (${kb} KB)`);
}

async function buildSidecarServer() {
  const outPath = path.join(REPO_ROOT, "sidecars", "file_preview", "dist", "main.mjs");
  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  await build({
    entryPoints: [path.join(REPO_ROOT, "sidecars", "file_preview", "main.mjs")],
    outfile: outPath,
    bundle: true,
    minify: true,
    platform: "node",
    format: "esm",
    target: ["node20"],
    external: ["sidecar_sdk"],
    nodePaths: NODE_PATHS,
    define: { __RP_VERSION__: JSON.stringify(PLUGIN_VERSION) },
    banner: { js: ESM_CJS_BANNER },
  });
  const kb = (fs.statSync(outPath).size / 1024).toFixed(1);
  console.log(`[3/4] Built sidecars/file_preview/dist/main.mjs (${kb} KB)`);
}

async function buildSidecarPdfBundle() {
  const vendorDir = path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "vendor");
  fs.mkdirSync(vendorDir, { recursive: true });
  const outPath = path.join(vendorDir, "pdf-bundle.js");
  const pdfMain = path.join(SIDECAR_NM, "pdfjs-dist", "build", "pdf.min.mjs");
  const pdfWorker = path.join(SIDECAR_NM, "pdfjs-dist", "build", "pdf.worker.min.mjs");
  await build({
    stdin: {
      contents: `
        import * as pdfjsLib from ${JSON.stringify(pdfMain)};
        import * as pdfjsWorker from ${JSON.stringify(pdfWorker)};
        globalThis.pdfjsWorker = pdfjsWorker;
        globalThis.pdfjsLib = pdfjsLib;
        if (typeof window !== "undefined") window.pdfjsLib = pdfjsLib;
      `,
      resolveDir: REPO_ROOT,
      loader: "js",
    },
    outfile: outPath,
    bundle: true,
    minify: true,
    format: "iife",
    platform: "browser",
    target: ["es2022"],
    charset: "utf8",
  });
  const kb = (fs.statSync(outPath).size / 1024).toFixed(1);
  console.log(`[4/5] Built sidecars/file_preview/ui/vendor/pdf-bundle.js (${kb} KB)`);
}

function copySidecarVendors() {
  const vendorDir = path.join(REPO_ROOT, "sidecars", "file_preview", "ui", "vendor");
  fs.mkdirSync(vendorDir, { recursive: true });
  // Remove obsolete ESM-only pdfjs copies superseded by classic pdf-bundle.js
  for (const oldName of ["pdf.min.mjs", "pdf.worker.min.mjs"]) {
    const oldPath = path.join(vendorDir, oldName);
    if (fs.existsSync(oldPath)) {
      try {
        fs.unlinkSync(oldPath);
      } catch {
        // ignore
      }
    }
  }
  const files = [
    ["jszip.min.js", ["jszip", "dist", "jszip.min.js"]],
    ["docx-preview.min.js", ["docx-preview", "dist", "docx-preview.min.js"]],
    ["marked.min.js", ["marked", "marked.min.js"]],
    ["purify.min.js", ["dompurify", "dist", "purify.min.js"]],
  ];
  let totalBytes = 0;
  for (const [name, relParts] of files) {
    const src = path.join(SIDECAR_NM, ...relParts);
    const dst = path.join(vendorDir, name);
    fs.copyFileSync(src, dst);
    totalBytes += fs.statSync(dst).size;
  }
  console.log(`[5/5] Copied ${files.length} sidecar vendor bundles (${(totalBytes / 1024).toFixed(1)} KB)`);
}

await buildMcpAppHtml();
await buildMcpServer();
await buildSidecarServer();
await buildSidecarPdfBundle();
copySidecarVendors();
console.log("All zero-dependency plugin bundles built successfully!");

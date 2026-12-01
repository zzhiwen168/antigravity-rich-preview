import fs from "node:fs";
import path from "node:path";
import { isPathInsideDir, isSensitivePath, safeRealpath } from "./path-auth.mjs";

const MAX_HTML_BYTES = 15 * 1024 * 1024;
const MAX_INLINE_ASSET_BYTES = 6 * 1024 * 1024;
const MAX_TOTAL_INLINE_BYTES = 16 * 1024 * 1024;
const MAX_SOURCE_CHARS = 2 * 1024 * 1024;

const MIME_MAP = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon",
  ".bmp": "image/bmp",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".ttf": "font/ttf",
  ".otf": "font/otf",
  ".eot": "application/vnd.ms-fontobject",
  ".css": "text/css",
  ".js": "application/javascript",
  ".mjs": "application/javascript",
  ".mp3": "audio/mpeg",
  ".wav": "audio/wav",
  ".mp4": "video/mp4",
  ".webm": "video/webm",
};

const MEDIA_ASSET_EXTS = new Set([
  ".png",
  ".jpg",
  ".jpeg",
  ".gif",
  ".webp",
  ".svg",
  ".ico",
  ".bmp",
  ".woff",
  ".woff2",
  ".ttf",
  ".otf",
  ".eot",
  ".mp3",
  ".wav",
  ".mp4",
  ".webm",
]);

const OPAQUE_STORAGE_SHIM = `<script data-rp-shim="1">(function(){for(var k of["localStorage","sessionStorage"]){try{void window[k]}catch{var m=new Map(),p={getItem:function(x){return m.has(String(x))?m.get(String(x)):null},setItem:function(x,v){m.set(String(x),String(v))},removeItem:function(x){m.delete(String(x))},clear:function(){m.clear()},key:function(i){return Array.from(m.keys())[i]||null},get length(){return m.size}};try{Object.defineProperty(window,k,{configurable:true,get:function(){return p}})}catch{}}}})();</script>`;

function escapeAttr(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/"/g, "&quot;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function isExternalOrSpecial(ref) {
  if (!ref) return true;
  const trimmed = ref.trim();
  if (!trimmed) return true;
  return /^(https?:|data:|blob:|mailto:|tel:|javascript:|#|\/\/)/i.test(trimmed);
}

function resolveConfinedAsset(baseDir, boundaryRoot, ref, allowedExts) {
  if (isExternalOrSpecial(ref)) return null;
  const clean = ref.split("#")[0].split("?")[0].trim();
  if (!clean) return null;
  let decoded = clean;
  try {
    decoded = decodeURIComponent(clean);
  } catch {
    return null;
  }
  const candidate = path.resolve(baseDir, decoded);
  try {
    if (!fs.existsSync(candidate) || !fs.statSync(candidate).isFile()) return null;
    const realCandidate = safeRealpath(candidate);
    // Strict confinement: NEVER read assets outside the HTML file's directory (or authorized root)
    if (!isPathInsideDir(realCandidate, boundaryRoot)) return null;
    if (isSensitivePath(realCandidate)) return null;
    const ext = path.extname(realCandidate).toLowerCase();
    if (allowedExts && !allowedExts.has(ext)) return null;
    return realCandidate;
  } catch {
    return null;
  }
}

function toDataUri(filePath, budget) {
  try {
    const st = fs.statSync(filePath);
    if (st.size > MAX_INLINE_ASSET_BYTES) return null;
    if (budget.used + st.size > MAX_TOTAL_INLINE_BYTES) return null;
    const ext = path.extname(filePath).toLowerCase();
    const mime = MIME_MAP[ext];
    if (!mime) return null;
    const buf = fs.readFileSync(filePath);
    budget.used += buf.length;
    return `data:${mime};base64,${buf.toString("base64")}`;
  } catch {
    return null;
  }
}

function inlineCssUrls(cssText, cssDir, boundaryRoot, budget) {
  return cssText.replace(/url\(\s*(['"]?)([^)'"]+)\1\s*\)/gi, (full, quote, ref) => {
    const localPath = resolveConfinedAsset(cssDir, boundaryRoot, ref, MEDIA_ASSET_EXTS);
    if (!localPath) return full;
    const dataUri = toDataUri(localPath, budget);
    return dataUri ? `url("${dataUri}")` : full;
  });
}

function detectPresentationHint(html) {
  const sample = html.slice(0, 80000);
  return (
    /class\s*=\s*["'][^"']*\b(slide|slides|deck|reveal|presentation|swiper-slide)\b/i.test(sample) ||
    /guizang|reveal\.js|slide-container|presentation-mode|speaker-notes/i.test(sample) ||
    /id\s*=\s*["']deck-stage["']/i.test(sample)
  );
}

function extractHtmlTitle(html, fallbackName) {
  const m = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  if (m && m[1]) return m[1].replace(/\s+/g, " ").trim();
  return fallbackName;
}

export function renderHtmlFile(filePath, options = {}) {
  const st = fs.statSync(filePath);
  if (st.size > MAX_HTML_BYTES) {
    throw new Error(`HTML 文件超过 ${Math.round(MAX_HTML_BYTES / 1024 / 1024)} MB 预览上限。`);
  }

  const inlineScripts = options.inlineScripts !== false;
  const rawBuf = fs.readFileSync(filePath);
  const rawHtml = rawBuf.toString("utf8").replace(/^\uFEFF/, "");
  const realFile = safeRealpath(filePath);
  const baseDir = path.dirname(realFile);
  // Strictly confine all relative asset reads to the HTML file's own directory tree
  const boundaryRoot = baseDir;
  const budget = { used: rawBuf.length };

  let inlinedCount = 0;
  let blockedAssets = 0;
  let bundled = rawHtml;

  // 1. Inline local <link rel="stylesheet" href="...">
  bundled = bundled.replace(
    /<link\b([^>]*?)\brel\s*=\s*["']stylesheet["']([^>]*?)>/gi,
    (tag) => {
      const hrefMatch = tag.match(/\bhref\s*=\s*["']([^"']+)["']/i);
      if (!hrefMatch || isExternalOrSpecial(hrefMatch[1])) return tag;
      const localPath = resolveConfinedAsset(baseDir, boundaryRoot, hrefMatch[1], new Set([".css"]));
      if (!localPath) {
        blockedAssets++;
        return tag;
      }
      try {
        const assetSt = fs.statSync(localPath);
        if (assetSt.size > MAX_INLINE_ASSET_BYTES || budget.used + assetSt.size > MAX_TOTAL_INLINE_BYTES) {
          return tag;
        }
        budget.used += assetSt.size;
        const css = inlineCssUrls(
          fs.readFileSync(localPath, "utf8"),
          path.dirname(localPath),
          boundaryRoot,
          budget
        );
        inlinedCount++;
        return `<style data-inlined-from="${escapeAttr(path.basename(localPath))}">\n${css}\n</style>`;
      } catch {
        return tag;
      }
    }
  );

  // 2. Inline local <script src="..."></script> only when interactive mode permits scripts
  bundled = bundled.replace(
    /<script\b([^>]*?)\bsrc\s*=\s*["']([^"']+)["']([^>]*)>\s*<\/script>/gi,
    (tag, pre, src, post) => {
      if (isExternalOrSpecial(src)) return tag;
      if (!inlineScripts) {
        blockedAssets++;
        return "";
      }
      const localPath = resolveConfinedAsset(baseDir, boundaryRoot, src, new Set([".js", ".mjs"]));
      if (!localPath) {
        blockedAssets++;
        return tag;
      }
      try {
        const assetSt = fs.statSync(localPath);
        if (assetSt.size > MAX_INLINE_ASSET_BYTES || budget.used + assetSt.size > MAX_TOTAL_INLINE_BYTES) {
          return tag;
        }
        budget.used += assetSt.size;
        const js = fs.readFileSync(localPath, "utf8").replace(/<\/script/gi, "<\\/script");
        const attrs = `${pre} ${post}`.replace(/\bsrc\s*=\s*["'][^"']+["']/gi, "").trim();
        inlinedCount++;
        return `<script ${attrs} data-inlined-from="${escapeAttr(path.basename(localPath))}">\n${js}\n</script>`;
      } catch {
        return tag;
      }
    }
  );

  // 3. Inline local url(...) inside <style> blocks
  bundled = bundled.replace(/<style\b([^>]*)>([\s\S]*?)<\/style>/gi, (full, attrs, css) => {
    const rewritten = inlineCssUrls(css, baseDir, boundaryRoot, budget);
    if (rewritten !== css) inlinedCount++;
    return `<style${attrs}>${rewritten}</style>`;
  });

  // 4. Inline local src/poster attributes on img, source, video, audio
  bundled = bundled.replace(
    /(<(?:img|source|video|audio)\b[^>]*?\b(?:src|poster)\s*=\s*)(["'])([^"']+)\2/gi,
    (full, prefix, quote, ref) => {
      if (isExternalOrSpecial(ref)) return full;
      const localPath = resolveConfinedAsset(baseDir, boundaryRoot, ref, MEDIA_ASSET_EXTS);
      if (!localPath) {
        blockedAssets++;
        return full;
      }
      const dataUri = toDataUri(localPath, budget);
      if (!dataUri) return full;
      inlinedCount++;
      return `${prefix}${quote}${dataUri}${quote}`;
    }
  );

  // Inject safe in-memory storage shim so opaque-origin sandbox="allow-scripts" iframes don't throw on localStorage
  if (/<head\b[^>]*>/i.test(bundled)) {
    bundled = bundled.replace(/<head\b[^>]*>/i, (m) => `${m}\n${OPAQUE_STORAGE_SHIM}`);
  } else {
    bundled = `${OPAQUE_STORAGE_SHIM}\n${bundled}`;
  }

  const isPresentation = detectPresentationHint(rawHtml);
  const title = extractHtmlTitle(rawHtml, path.basename(filePath));
  const sourceTruncated = rawHtml.length > MAX_SOURCE_CHARS;

  return {
    kind: "html",
    title,
    html: bundled,
    source: sourceTruncated ? rawHtml.slice(0, MAX_SOURCE_CHARS) : rawHtml,
    sourceTruncated,
    inlinedAssets: inlinedCount,
    blockedAssets,
    isPresentation,
    size: rawBuf.length,
  };
}

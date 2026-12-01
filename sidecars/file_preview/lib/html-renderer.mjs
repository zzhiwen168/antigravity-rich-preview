import fs from "node:fs";
import path from "node:path";

const MAX_INLINE_ASSET_BYTES = 8 * 1024 * 1024;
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
  ".json": "application/json",
  ".mp3": "audio/mpeg",
  ".wav": "audio/wav",
  ".mp4": "video/mp4",
  ".webm": "video/webm",
};

function isExternalOrSpecial(ref) {
  if (!ref) return true;
  const trimmed = ref.trim();
  if (!trimmed) return true;
  return /^(https?:|data:|blob:|mailto:|tel:|javascript:|#|\/\/)/i.test(trimmed);
}

function resolveLocalAsset(baseDir, ref) {
  if (isExternalOrSpecial(ref)) return null;
  const clean = ref.split("#")[0].split("?")[0].trim();
  if (!clean) return null;
  let decoded = clean;
  try {
    decoded = decodeURIComponent(clean);
  } catch {
    // keep raw
  }
  const candidate = path.resolve(baseDir, decoded);
  try {
    if (fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
      return candidate;
    }
  } catch {
    // ignore
  }
  return null;
}

function toDataUri(filePath) {
  try {
    const st = fs.statSync(filePath);
    if (st.size > MAX_INLINE_ASSET_BYTES) return null;
    const ext = path.extname(filePath).toLowerCase();
    const mime = MIME_MAP[ext] || "application/octet-stream";
    const buf = fs.readFileSync(filePath);
    return `data:${mime};base64,${buf.toString("base64")}`;
  } catch {
    return null;
  }
}

function inlineCssUrls(cssText, cssDir) {
  return cssText.replace(/url\(\s*(['"]?)([^)'"]+)\1\s*\)/gi, (full, quote, ref) => {
    const localPath = resolveLocalAsset(cssDir, ref);
    if (!localPath) return full;
    const dataUri = toDataUri(localPath);
    return dataUri ? `url("${dataUri}")` : full;
  });
}

function detectPresentationHint(html) {
  const sample = html.slice(0, 80000);
  return (
    /class\s*=\s*["'][^"']*\b(slide|slides|deck|reveal|presentation|swiper-slide)\b/i.test(sample) ||
    /guizang|reveal\.js|slide-container|presentation-mode|speaker-notes/i.test(sample) ||
    /aspect-ratio\s*:\s*16\s*\/\s*9/i.test(sample) ||
    /(1920px|1280px).*(1080px|720px)/is.test(sample)
  );
}

function extractHtmlTitle(html, fallbackName) {
  const m = html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);
  if (m && m[1]) {
    return m[1].replace(/\s+/g, " ").trim();
  }
  return fallbackName;
}

export function renderHtmlFile(filePath) {
  const rawBuf = fs.readFileSync(filePath);
  const rawHtml = rawBuf.toString("utf8").replace(/^\uFEFF/, "");
  const baseDir = path.dirname(filePath);

  let inlinedCount = 0;
  let bundled = rawHtml;

  // 1. Inline local <link rel="stylesheet" href="...">
  bundled = bundled.replace(
    /<link\b([^>]*?)\brel\s*=\s*["']stylesheet["']([^>]*?)>/gi,
    (tag) => {
      const hrefMatch = tag.match(/\bhref\s*=\s*["']([^"']+)["']/i);
      if (!hrefMatch) return tag;
      const localPath = resolveLocalAsset(baseDir, hrefMatch[1]);
      if (!localPath) return tag;
      try {
        const st = fs.statSync(localPath);
        if (st.size > MAX_INLINE_ASSET_BYTES) return tag;
        const css = inlineCssUrls(fs.readFileSync(localPath, "utf8"), path.dirname(localPath));
        inlinedCount++;
        return `<style data-inlined-from="${path.basename(localPath)}">\n${css}\n</style>`;
      } catch {
        return tag;
      }
    }
  );

  // 2. Inline local <script src="..."></script>
  bundled = bundled.replace(
    /<script\b([^>]*?)\bsrc\s*=\s*["']([^"']+)["']([^>]*)>\s*<\/script>/gi,
    (tag, pre, src, post) => {
      const localPath = resolveLocalAsset(baseDir, src);
      if (!localPath) return tag;
      try {
        const st = fs.statSync(localPath);
        if (st.size > MAX_INLINE_ASSET_BYTES) return tag;
        const js = fs
          .readFileSync(localPath, "utf8")
          .replace(/<\/script/gi, "<\\/script");
        const attrs = `${pre} ${post}`.replace(/\bsrc\s*=\s*["'][^"']+["']/gi, "").trim();
        inlinedCount++;
        return `<script ${attrs} data-inlined-from="${path.basename(localPath)}">\n${js}\n</script>`;
      } catch {
        return tag;
      }
    }
  );

  // 3. Inline local url(...) inside <style> blocks
  bundled = bundled.replace(/<style\b([^>]*)>([\s\S]*?)<\/style>/gi, (full, attrs, css) => {
    const rewritten = inlineCssUrls(css, baseDir);
    if (rewritten !== css) inlinedCount++;
    return `<style${attrs}>${rewritten}</style>`;
  });

  // 4. Inline local src/poster attributes on img, source, video, audio
  bundled = bundled.replace(
    /(<(?:img|source|video|audio)\b[^>]*?\b(?:src|poster)\s*=\s*)(["'])([^"']+)\2/gi,
    (full, prefix, quote, ref) => {
      const localPath = resolveLocalAsset(baseDir, ref);
      if (!localPath) return full;
      const dataUri = toDataUri(localPath);
      if (!dataUri) return full;
      inlinedCount++;
      return `${prefix}${quote}${dataUri}${quote}`;
    }
  );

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
    isPresentation,
    size: rawBuf.length,
  };
}

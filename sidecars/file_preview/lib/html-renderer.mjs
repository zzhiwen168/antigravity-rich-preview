import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { isPathInsideDir, isSensitivePath, safeRealpath } from "./path-auth.mjs";
import { getDataPaths } from "./shared-state.mjs";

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

function buildOpaqueStorageShim(isRemote = false) {
  const linkPolicy = isRemote
    ? `e.preventDefault()`
    : `if(/^(?:https?:|mailto:|tel:)/i.test(raw)){el.setAttribute("target","_blank");el.setAttribute("rel","noopener noreferrer");return}e.preventDefault()`;
  const auxGuard = isRemote
    ? `document.addEventListener("auxclick",function(e){var el=e.target&&e.target.closest?e.target.closest("a[href],area[href]"):null;if(!el)return;var raw=(el.getAttribute("href")||"").trim();if(!raw||raw.charAt(0)!=="#")e.preventDefault()},true);`
    : "";
  return `<script data-rp-shim="1">(function(){for(var k of["localStorage","sessionStorage"]){try{void window[k]}catch(err){if(err&&err.name!=="SecurityError")continue;var m=new Map(),p={getItem:function(x){return m.has(String(x))?m.get(String(x)):null},setItem:function(x,v){m.set(String(x),String(v))},removeItem:function(x){m.delete(String(x))},clear:function(){m.clear()},key:function(i){var ks=Array.from(m.keys());return i>=0&&i<ks.length?ks[i]:null},get length(){return m.size}};try{Object.defineProperty(window,k,{configurable:true,get:function(){return p}})}catch{}}}try{var h=window.history;if(h){["pushState","replaceState"].forEach(function(fn){var orig=h[fn];if(typeof orig==="function"){h[fn]=function(st,t,u){try{return orig.apply(this,arguments)}catch(err){if(!err||err.name!=="SecurityError")throw err;if(typeof u==="string"&&u.indexOf("#")>=0){var hash=u.slice(u.indexOf("#"));try{if(fn==="replaceState"){location.replace(hash)}else{location.hash=hash}}catch{}}}}}})}}catch{}try{if(typeof window.BroadcastChannel==="function"){var OrigBC=window.BroadcastChannel;try{var probe=new OrigBC("__rp_probe__");probe.close()}catch(err){if(err&&err.name==="SecurityError"){window.BroadcastChannel=function(name){this.name=String(name||"");this.onmessage=null;this.onmessageerror=null};window.BroadcastChannel.prototype={postMessage:function(){},close:function(){},addEventListener:function(){},removeEventListener:function(){},dispatchEvent:function(){return false}}}}}}catch{}document.addEventListener("click",function(e){if(e.defaultPrevented)return;var el=e.target&&e.target.closest?e.target.closest("a[href],area[href]"):null;if(!el)return;var raw=(el.getAttribute("href")||"").trim();if(!raw){e.preventDefault();return}if(raw.charAt(0)==="#"){e.preventDefault();var frag=raw.slice(1);if(!frag){try{location.replace("#")}catch{}window.scrollTo({top:0,behavior:"smooth"});return}var dec=frag;try{dec=decodeURIComponent(frag)}catch{}try{location.hash=raw}catch{}var target=document.getElementById(dec)||document.getElementById(frag);if(!target&&typeof document.getElementsByName==="function"){var named=document.getElementsByName(dec);for(var i=0;i<named.length;i++){if(named[i]&&named[i].tagName==="A"){target=named[i];break}}}if(target&&typeof target.scrollIntoView==="function"){target.scrollIntoView({behavior:"smooth",block:"start"})}return}${linkPolicy}},false);${auxGuard}document.addEventListener("submit",function(e){if(!e.defaultPrevented)e.preventDefault()},${isRemote ? "true" : "false"});})();<\\/script>`.replace(
    "<\\/script>",
    "</" + "script>"
  );
}

function isRemoteCacheFile(filePath) {
  try {
    const { cacheDir } = getDataPaths();
    const remoteRoot = path.join(cacheDir, "remote_ssh");
    const realRoot = safeRealpath(remoteRoot);
    const realFile = safeRealpath(filePath);
    return (
      isPathInsideDir(filePath, remoteRoot) ||
      isPathInsideDir(realFile, remoteRoot) ||
      isPathInsideDir(filePath, realRoot) ||
      isPathInsideDir(realFile, realRoot)
    );
  } catch {
    // Fail closed: if cache path check errors, treat as untrusted remote file
    return true;
  }
}

function readBoundedFileSync(filePath, maxBytes) {
  const fd = fs.openSync(filePath, "r");
  try {
    const st = fs.fstatSync(fd);
    if (!st.isFile()) return null;
    if (st.size > maxBytes) {
      return { tooLarge: true, size: st.size };
    }
    const buf = Buffer.allocUnsafe(st.size);
    let offset = 0;
    while (offset < st.size) {
      const n = fs.readSync(fd, buf, offset, st.size - offset, offset);
      if (n <= 0) break;
      offset += n;
    }
    return { tooLarge: false, buf: buf.subarray(0, offset), size: offset };
  } finally {
    fs.closeSync(fd);
  }
}

function findHtmlCommentEnd(src, startIdx) {
  // HTML5 tokenizer accepts both "-->" and "--!>" as comment end markers
  const end1 = src.indexOf("-->", startIdx);
  const end2 = src.indexOf("--!>", startIdx);
  if (end1 < 0 && end2 < 0) return src.length;
  if (end1 < 0) return end2 + 4;
  if (end2 < 0) return end1 + 3;
  return end1 < end2 ? end1 + 3 : end2 + 4;
}

function decodeMinimalHtmlEntities(str) {
  return String(str || "")
    .replace(/&#x([0-9a-f]+);?/gi, (_, hex) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    })
    .replace(/&#(\d+);?/g, (_, dec) => {
      const cp = parseInt(dec, 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : "";
    });
}

function isDangerousMetaTag(tagText, isRemote) {
  const decoded = decodeMinimalHtmlEntities(tagText);
  if (/(?:^|[\t\n\f\r /])http-equiv\s*=\s*(?:["']?\s*refresh\b)/i.test(decoded)) {
    return true;
  }
  if (isRemote && /(?:^|[\t\n\f\r /])http-equiv\s*=/i.test(decoded)) {
    // For remote HTML, strip all author http-equiv directives except benign content-type
    return !/(?:^|[\t\n\f\r /])http-equiv\s*=\s*["']?\s*content-type\b/i.test(decoded);
  }
  return false;
}

function neutralizeExternalLinksInTag(tagText) {
  // Neutralize both HTML href and SVG xlink:href attributes on non-# links
  return tagText.replace(
    /([\t\n\f\r /])(?:xlink:)?href\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+))/gi,
    (full, sep, dval, sval, uval) => {
      const raw = (dval ?? sval ?? uval ?? "").trim();
      const decoded = decodeMinimalHtmlEntities(raw).trim();
      if (decoded.startsWith("#")) return full;
      return `${sep}data-blocked-href="${escapeAttr(raw)}" title="远程安全静态模式已禁用外链跳转"`;
    }
  );
}

// Zero-tokenizer fixed HTML5 preamble insertion:
// Only skips leading ASCII whitespace + optional exact simple `<!DOCTYPE html>` (no attributes/comments/tags),
// guaranteeing <base href="about:srcdoc"> and <meta http-equiv="Content-Security-Policy"> are ALWAYS parsed by the browser
// inside <head> BEFORE byte 0 of any author markup (HTML5 tree construction automatically merges a subsequent author <html>/<head>!).
function findSafeHeadInsertOffset(src) {
  const m = src.match(/^[\t\n\f\r ]*(?:<!doctype[\t\n\f\r ]+html[\t\n\f\r ]*>)?/i);
  return m ? m[0].length : 0;
}

// Tag-aware HTML rewriter: strips author <base> & dangerous <meta http-equiv> outside comments/raw-text HTML containers
// (does NOT skip <svg>/<math> so <foreignObject> integration points cannot hide tags), neutralizes external links in remote scriptless mode,
// and injects trusted <base href="about:srcdoc" /> + CSP meta + optional shim at a strict HTML5-verified head preamble offset!
export function rewriteHtmlSrcdocHead(
  rawHtml,
  { includeShim, isRemote = false, allowScripts } = {}
) {
  const src = String(rawHtml || "");
  // Fail-closed: remote HTML requires explicit allowScripts === true (even when calling rewriteHtmlSrcdocHead directly!)
  const effectiveAllowScripts = isRemote
    ? allowScripts === true
    : (allowScripts !== undefined ? allowScripts : includeShim !== false) !== false;
  const effectiveIncludeShim = effectiveAllowScripts && includeShim !== false;
  const cspContent = isRemote
    ? effectiveAllowScripts
      ? "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; media-src data: blob:; base-uri about:; form-action 'none'; connect-src 'none'; frame-src 'none'; object-src 'none';"
      : "default-src 'none'; script-src 'none'; style-src 'unsafe-inline'; img-src data:; font-src data:; base-uri about:; form-action 'none'; connect-src 'none'; frame-src 'none'; object-src 'none';"
    : effectiveAllowScripts
    ? "base-uri about:; form-action 'none';"
    : "script-src 'none'; base-uri about:; form-action 'none';";
  const inject =
    `<base href="about:srcdoc" />\n` +
    `<meta http-equiv="Content-Security-Policy" content="${cspContent}" />\n` +
    (effectiveIncludeShim ? `${buildOpaqueStorageShim(isRemote)}\n` : "");

  const RAW_OR_INERT_TAGS = new Set([
    "script",
    "style",
    "textarea",
    "title",
    "xmp",
    "template",
    "iframe",
    "noembed",
    "noframes",
    // Only skip <noscript> when scripting is enabled (when scripts are disabled, browsers parse <noscript> contents as real markup!)
    ...(effectiveAllowScripts ? ["noscript"] : []),
  ]);
  const stripExternalLinks = isRemote && !effectiveAllowScripts;
  let out = "";
  let pos = 0;
  const len = src.length;

  while (pos < len) {
    const lt = src.indexOf("<", pos);
    if (lt < 0) {
      out += src.slice(pos);
      break;
    }
    if (lt > pos) out += src.slice(pos, lt);

    // HTML comment <!-- ... --> or <!-- ... --!>
    if (src.startsWith("<!--", lt)) {
      const nextPos = findHtmlCommentEnd(src, lt + 4);
      out += src.slice(lt, nextPos);
      pos = nextPos;
      continue;
    }

    // Doctype / declaration <! ... >
    if (src.startsWith("<!", lt)) {
      const gt = src.indexOf(">", lt + 2);
      const nextPos = gt < 0 ? len : gt + 1;
      out += src.slice(lt, nextPos);
      pos = nextPos;
      continue;
    }

    // Parse tag end respecting quoted attribute values
    let i = lt + 1;
    let quote = 0;
    while (i < len) {
      const ch = src.charCodeAt(i);
      if (quote) {
        if (ch === quote) quote = 0;
      } else if (ch === 34 || ch === 39) {
        quote = ch;
      } else if (ch === 62) {
        break;
      }
      i++;
    }
    const nextPos = i < len ? i + 1 : len;
    const tagText = src.slice(lt, nextPos);
    // Strict HTML5 tag-name delimiter check: must be followed by ASCII whitespace, "/", or ">"
    const nameMatch = tagText.match(/^<(\/?)([A-Za-z][A-Za-z0-9:-]*)(?=[\t\n\f\r />]|$)/);

    if (!nameMatch) {
      out += tagText;
      pos = nextPos;
      continue;
    }

    const isClose = nameMatch[1] === "/";
    const tagName = nameMatch[2].toLowerCase();

    if (tagName === "base") {
      pos = nextPos;
      continue;
    }
    if (!isClose && tagName === "meta" && isDangerousMetaTag(tagText, isRemote)) {
      pos = nextPos;
      continue;
    }
    if (stripExternalLinks && !isClose && (tagName === "a" || tagName === "area")) {
      out += neutralizeExternalLinksInTag(tagText);
      pos = nextPos;
      continue;
    }

    out += tagText;
    pos = nextPos;

    if (!isClose && RAW_OR_INERT_TAGS.has(tagName) && !/\/>\s*$/.test(tagText)) {
      const closeRe = new RegExp(`</${tagName}[\\t\\n\\f\\r ]*>`, "ig");
      closeRe.lastIndex = pos;
      const m = closeRe.exec(src);
      const endRaw = m ? m.index + m[0].length : len;
      out += src.slice(pos, endRaw);
      pos = endRaw;
    }
  }

  const insertAt = findSafeHeadInsertOffset(out);
  return `${out.slice(0, insertAt)}\n${inject}${out.slice(insertAt)}`;
}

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
    const ext = path.extname(filePath).toLowerCase();
    const mime = MIME_MAP[ext];
    if (!mime) return null;
    const cap = Math.min(MAX_INLINE_ASSET_BYTES, Math.max(0, MAX_TOTAL_INLINE_BYTES - budget.used));
    if (cap <= 0) return null;
    const readRes = readBoundedFileSync(filePath, cap);
    if (!readRes || readRes.tooLarge) return null;
    budget.used += readRes.size;
    return `data:${mime};base64,${readRes.buf.toString("base64")}`;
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
  // Classify BOTH raw input path and resolved realpath BEFORE opening/reading the file (never short-circuit either check!)
  const rawInRemoteCache = isRemoteCacheFile(filePath);
  const realFile = safeRealpath(filePath);
  const realInRemoteCache = isRemoteCacheFile(realFile);
  const isKnownLocal = options.source === "local";
  const remoteFile = Boolean(options.isRemote) || !isKnownLocal || rawInRemoteCache || realInRemoteCache;
  // Remote HTML defaults to scriptless inside html-renderer itself (requires explicit inlineScripts: true opt-in!)
  const inlineScripts = remoteFile ? options.inlineScripts === true : options.inlineScripts !== false;

  const readRes = readBoundedFileSync(realFile, MAX_HTML_BYTES);
  if (!readRes) {
    throw new Error("目标不是普通 HTML 文件。");
  }
  if (readRes.tooLarge) {
    throw new Error(`HTML 文件超过 ${Math.round(MAX_HTML_BYTES / 1024 / 1024)} MB 预览上限。`);
  }

  const rawBuf = readRes.buf;
  const rawHtml = rawBuf.toString("utf8").replace(/^\uFEFF/, "");
  // Strict fail-closed policy: ONLY inline sibling local assets when caller explicitly marks trusted source="local" AND neither raw nor resolved path is inside remote cache!
  const allowLocalAssetInlining = !remoteFile && options.allowLocalAssetInlining === true;
  const baseDir = path.dirname(realFile);
  // Strictly confine all relative asset reads to the HTML file's own directory tree
  const boundaryRoot = baseDir;
  const budget = { used: rawBuf.length };

  let inlinedCount = 0;
  let blockedAssets = 0;
  let bundled = rawHtml;

  if (allowLocalAssetInlining) {
    // Per-call cryptographic nonce prevents author text from colliding with temporary mask placeholders
    const nonce = crypto.randomBytes(8).toString("hex");
    const maskedComments = [];
    const maskedInlineScripts = [];
    const maskedRawBlocks = [];

    // 0. Mask HTML comments and inline (non-src) <script> bodies FIRST so JS string literals are never rewritten!
    bundled = bundled.replace(/<!--[\s\S]*?(?:--!?>|$)/g, (c) => {
      const token = `__RP_${nonce}_CMT_${maskedComments.length}__`;
      maskedComments.push(c);
      return token;
    });
    bundled = bundled.replace(/<script\b([^>]*)>([\s\S]*?)<\/script\s*>/gi, (full, attrs) => {
      if (/(?:^|[\s/])src\s*=/i.test(attrs)) return full;
      const token = `__RP_${nonce}_ISCR_${maskedInlineScripts.length}__`;
      maskedInlineScripts.push(full);
      return token;
    });

    // 1. Inline local <link rel="stylesheet" href="..."> (preserving media attribute & escaping </style>)
    bundled = bundled.replace(
      /<link\b([^>]*?(?:^|[\s/])rel\s*=\s*["']stylesheet["'][^>]*?)>/gi,
      (tag) => {
        const hrefMatch = tag.match(/(?:^|[\s/])href\s*=\s*["']([^"']+)["']/i);
        if (!hrefMatch || isExternalOrSpecial(hrefMatch[1])) return tag;
        const localPath = resolveConfinedAsset(baseDir, boundaryRoot, hrefMatch[1], new Set([".css"]));
        if (!localPath) {
          blockedAssets++;
          return tag;
        }
        try {
          const cap = Math.min(MAX_INLINE_ASSET_BYTES, Math.max(0, MAX_TOTAL_INLINE_BYTES - budget.used));
          if (cap <= 0) return tag;
          const assetRead = readBoundedFileSync(localPath, cap);
          if (!assetRead || assetRead.tooLarge) return tag;
          budget.used += assetRead.size;
          const css = inlineCssUrls(
            assetRead.buf.toString("utf8"),
            path.dirname(localPath),
            boundaryRoot,
            budget
          ).replace(/<\/style/gi, "<\\/style");
          const mediaMatch = tag.match(/(?:^|[\s/])media\s*=\s*("[^"]*"|'[^']*')/i);
          const mediaAttr = mediaMatch ? ` media=${mediaMatch[1]}` : "";
          inlinedCount++;
          return `<style${mediaAttr} data-inlined-from="${escapeAttr(path.basename(localPath))}">\n${css}\n</style>`;
        } catch {
          return tag;
        }
      }
    );

    // 2. Inline local <script src="..."></script> only when interactive mode permits scripts
    bundled = bundled.replace(
      /<script\b([^>]*?)(?:^|[\s/])src\s*=\s*["']([^"']+)["']([^>]*)>\s*<\/script>/gi,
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
          const cap = Math.min(MAX_INLINE_ASSET_BYTES, Math.max(0, MAX_TOTAL_INLINE_BYTES - budget.used));
          if (cap <= 0) return tag;
          const assetRead = readBoundedFileSync(localPath, cap);
          if (!assetRead || assetRead.tooLarge) return tag;
          budget.used += assetRead.size;
          const js = assetRead.buf.toString("utf8").replace(/<\/script/gi, "<\\/script");
          const attrs = `${pre} ${post}`.replace(/(?:^|[\s/])src\s*=\s*["'][^"']+["']/gi, "").trim();
          inlinedCount++;
          return `<script ${attrs} data-inlined-from="${escapeAttr(path.basename(localPath))}">\n${js}\n</script>`;
        } catch {
          return tag;
        }
      }
    );

    // 3. Inline local url(...) inside <style> blocks
    bundled = bundled.replace(/<style\b([^>]*)>([\s\S]*?)<\/style>/gi, (full, attrs, css) => {
      const rewritten = inlineCssUrls(css, baseDir, boundaryRoot, budget).replace(/<\/style/gi, "<\\/style");
      if (rewritten !== css) inlinedCount++;
      return `<style${attrs}>${rewritten}</style>`;
    });

    // 4. Mask all <script> and <style> blocks before rewriting media element attributes
    bundled = bundled.replace(/<(script|style)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, (blk) => {
      const token = `__RP_${nonce}_RAW_${maskedRawBlocks.length}__`;
      maskedRawBlocks.push(blk);
      return token;
    });

    // 5. Inline local src/poster attributes on img, source, video, audio (requiring whitespace/slash before attribute name so data-src is untouched!)
    bundled = bundled.replace(
      /(<(?:img|source|video|audio)\b[^>]*?[\s/](?:src|poster)\s*=\s*)(["'])([^"']+)\2/gi,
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

    const rawRe = new RegExp(`__RP_${nonce}_RAW_(\\d+)__`, "g");
    const iscrRe = new RegExp(`__RP_${nonce}_ISCR_(\\d+)__`, "g");
    const cmtRe = new RegExp(`__RP_${nonce}_CMT_(\\d+)__`, "g");
    bundled = bundled.replace(rawRe, (_, i) => maskedRawBlocks[Number(i)] || "");
    bundled = bundled.replace(iscrRe, (_, i) => maskedInlineScripts[Number(i)] || "");
    bundled = bundled.replace(cmtRe, (_, i) => maskedComments[Number(i)] || "");
  }

  bundled = rewriteHtmlSrcdocHead(bundled, {
    includeShim: inlineScripts,
    isRemote: remoteFile,
    allowScripts: inlineScripts,
  });

  const isPresentation = detectPresentationHint(rawHtml);
  const title = extractHtmlTitle(rawHtml, path.basename(filePath));
  const sourceTruncated = rawHtml.length > MAX_SOURCE_CHARS;

  return {
    kind: "html",
    title,
    isRemote: remoteFile,
    html: bundled,
    source: sourceTruncated ? rawHtml.slice(0, MAX_SOURCE_CHARS) : rawHtml,
    sourceTruncated,
    inlinedAssets: inlinedCount,
    blockedAssets,
    isPresentation,
    size: rawBuf.length,
  };
}

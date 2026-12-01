import fs from "node:fs";
import path from "node:path";
import JSZip from "jszip";

const MAX_PPTX_BYTES = 50 * 1024 * 1024;
const MAX_EXTRACT_BYTES = 64 * 1024 * 1024;
const MAX_SLIDES = 300;
const SAFE_COLOR_RE = /^(#[0-9a-fA-F]{6}|rgba?\(\d{1,3},\s*\d{1,3},\s*\d{1,3}(?:,\s*[0-9.]+)?\))$/;

const MIME_BY_EXT = {
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".svg": "image/svg+xml",
  ".bmp": "image/bmp",
};

function decodeXmlEntities(str) {
  if (!str) return "";
  return str
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

function escapeHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function safeColor(val, fallback = null) {
  if (typeof val === "string" && SAFE_COLOR_RE.test(val.trim())) return val.trim();
  return fallback;
}

function getAttr(tag, name) {
  const re = new RegExp(`\\b${name}\\s*=\\s*["']([^"']*)["']`, "i");
  const m = tag.match(re);
  return m ? decodeXmlEntities(m[1]) : null;
}

function parseRels(xml) {
  const map = new Map();
  if (!xml) return map;
  const re = /<Relationship\b([^>]+?)\/?>/gi;
  let m;
  while ((m = re.exec(xml))) {
    const attrs = m[1];
    const id = getAttr(attrs, "Id");
    const target = getAttr(attrs, "Target");
    const type = getAttr(attrs, "Type") || "";
    if (id && target) map.set(id, { target, type });
  }
  return map;
}

function resolveZipTarget(baseZipPath, target) {
  if (!target) return null;
  if (target.startsWith("/")) return target.replace(/^\/+/, "");
  const baseDir = path.posix.dirname(baseZipPath);
  return path.posix.normalize(path.posix.join(baseDir, target)).replace(/^\/+/, "");
}

function parseThemeColors(themeXml) {
  const scheme = {
    dk1: "#1a1a1a",
    lt1: "#ffffff",
    dk2: "#334155",
    lt2: "#f1f5f9",
    accent1: "#2563eb",
    accent2: "#ea580c",
    accent3: "#64748b",
    accent4: "#eab308",
    accent5: "#0ea5e9",
    accent6: "#16a34a",
    tx1: "#1a1a1a",
    tx2: "#334155",
    bg1: "#ffffff",
    bg2: "#f8fafc",
    hlink: "#2563eb",
  };
  if (!themeXml) return scheme;
  const clrMatch = themeXml.match(/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/i);
  if (!clrMatch) return scheme;
  const block = clrMatch[1];
  for (const key of Object.keys(scheme)) {
    const m = block.match(new RegExp(`<a:${key}\\b[^>]*>([\\s\\S]*?)<\\/a:${key}>`, "i"));
    if (!m) continue;
    const srgb = m[1].match(/<a:srgbClr\b[^>]*val=["']([0-9A-Fa-f]{6})["']/i);
    if (srgb) {
      scheme[key] = `#${srgb[1]}`;
      continue;
    }
    const sys = m[1].match(/<a:sysClr\b[^>]*lastClr=["']([0-9A-Fa-f]{6})["']/i);
    if (sys) scheme[key] = `#${sys[1]}`;
  }
  scheme.tx1 = scheme.dk1;
  scheme.tx2 = scheme.dk2;
  scheme.bg1 = scheme.lt1;
  scheme.bg2 = scheme.lt2;
  return scheme;
}

function resolveColorFromXml(xmlFragment, themeColors) {
  if (!xmlFragment) return null;
  const srgb = xmlFragment.match(/<a:srgbClr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:srgbClr>)/i);
  if (srgb) {
    const val = getAttr(srgb[1], "val");
    if (val && /^[0-9a-fA-F]{6}$/.test(val)) {
      const alphaM = (srgb[2] || "").match(/<a:alpha\b[^>]*val=["'](\d+)["']/i);
      if (alphaM) {
        const a = Math.max(0, Math.min(1, Number(alphaM[1]) / 100000));
        const r = parseInt(val.slice(0, 2), 16);
        const g = parseInt(val.slice(2, 4), 16);
        const b = parseInt(val.slice(4, 6), 16);
        return `rgba(${r},${g},${b},${a.toFixed(3)})`;
      }
      return `#${val}`;
    }
  }
  const scheme = xmlFragment.match(/<a:schemeClr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:schemeClr>)/i);
  if (scheme) {
    const val = getAttr(scheme[1], "val");
    if (val && themeColors[val]) return safeColor(themeColors[val]);
  }
  return null;
}

function parseTransform(xmlBlock, slideW, slideH) {
  const xfrmMatch = xmlBlock.match(/<(?:a|p):xfrm\b([^>]*)>([\s\S]*?)<\/(?:a|p):xfrm>/i);
  if (!xfrmMatch) return null;
  const attrs = xfrmMatch[1];
  const inner = xfrmMatch[2];
  const off = inner.match(/<a:off\b([^>]+)\/?>/i);
  const ext = inner.match(/<a:ext\b([^>]+)\/?>/i);
  if (!off || !ext) return null;
  const x = Number(getAttr(off[1], "x") || 0);
  const y = Number(getAttr(off[1], "y") || 0);
  const cx = Number(getAttr(ext[1], "cx") || 0);
  const cy = Number(getAttr(ext[1], "cy") || 0);
  if (cx <= 0 || cy <= 0) return null;
  const rotRaw = getAttr(attrs, "rot");
  const rotDeg = rotRaw ? Number(rotRaw) / 60000 : 0;
  return {
    leftPct: (x / slideW) * 100,
    topPct: (y / slideH) * 100,
    widthPct: (cx / slideW) * 100,
    heightPct: (cy / slideH) * 100,
    rotDeg,
  };
}

function renderParagraphs(txBodyXml, themeColors, defaultColor = "#1f2937") {
  const pMatches = txBodyXml.match(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/gi) || [];
  const htmlParts = [];
  const plainParts = [];

  for (const pXml of pMatches) {
    const pPrMatch = pXml.match(/<a:pPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:pPr>)/i);
    const pPrAttrs = pPrMatch ? pPrMatch[1] : "";
    const pPrInner = pPrMatch ? pPrMatch[2] || "" : "";
    const algn = getAttr(pPrAttrs, "algn");
    const lvl = Math.max(0, Math.min(8, Number(getAttr(pPrAttrs, "lvl") || 0)));
    const alignCss =
      algn === "ctr" ? "center" : algn === "r" ? "right" : algn === "just" ? "justify" : "left";

    const hasBulletNone = /<a:buNone\b/i.test(pPrInner);
    const buCharM = pPrInner.match(/<a:buChar\b[^>]*char=["']([^"']+)["']/i);
    const hasAutoNum = /<a:buAutoNum\b/i.test(pPrInner);
    let bulletPrefix = "";
    if (!hasBulletNone) {
      if (buCharM) bulletPrefix = `${decodeXmlEntities(buCharM[1])} `;
      else if (hasAutoNum) bulletPrefix = "• ";
    }

    const runs = [];
    const runRe = /<a:(r|br|fld)\b[^>]*>([\s\S]*?)<\/a:\1>|<a:br\s*\/>/gi;
    let rm;
    while ((rm = runRe.exec(pXml))) {
      if (rm[0].startsWith("<a:br")) {
        runs.push("<br/>");
        continue;
      }
      const runInner = rm[2] || "";
      const tMatch = runInner.match(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/i);
      if (!tMatch) continue;
      const text = decodeXmlEntities(tMatch[1]);
      if (!text) continue;
      plainParts.push(text);

      const rPrMatch = runInner.match(/<a:rPr\b([^>]*?)(?:\/>|>([\s\S]*?)<\/a:rPr>)/i);
      const rPrAttrs = rPrMatch ? rPrMatch[1] : "";
      const rPrInner = rPrMatch ? rPrMatch[2] || "" : "";

      const sz = getAttr(rPrAttrs, "sz");
      const bold = getAttr(rPrAttrs, "b") === "1";
      const italic = getAttr(rPrAttrs, "i") === "1";
      const underline = getAttr(rPrAttrs, "u") && getAttr(rPrAttrs, "u") !== "none";
      const solidFillM = rPrInner.match(/<a:solidFill\b[^>]*>([\s\S]*?)<\/a:solidFill>/i);
      const color =
        safeColor(resolveColorFromXml(solidFillM ? solidFillM[1] : "", themeColors)) ||
        safeColor(defaultColor, "#1f2937");
      const fontPt = sz ? Math.max(8, Math.min(96, Number(sz) / 100)) : 16;

      const styles = [`font-size:${(fontPt * 1.15).toFixed(1)}px`, `color:${color}`];
      if (bold) styles.push("font-weight:700");
      if (italic) styles.push("font-style:italic");
      if (underline) styles.push("text-decoration:underline");

      runs.push(`<span style="${styles.join(";")}">${escapeHtml(text)}</span>`);
    }

    const padLeft = lvl > 0 ? lvl * 20 : 0;
    const innerHtml = runs.length > 0 ? `${escapeHtml(bulletPrefix)}${runs.join("")}` : "&nbsp;";
    htmlParts.push(
      `<p style="margin:0 0 0.35em 0;padding-left:${padLeft}px;text-align:${alignCss};line-height:1.35;word-break:break-word;">${innerHtml}</p>`
    );
  }

  return {
    html: htmlParts.join(""),
    plain: plainParts.join(" ").replace(/\s+/g, " ").trim(),
  };
}

function renderTable(tblXml, themeColors) {
  const rows = tblXml.match(/<a:tr\b[^>]*>[\s\S]*?<\/a:tr>/gi) || [];
  const rowHtmls = [];
  const plainParts = [];

  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const cells = rows[rIdx].match(/<a:tc\b[^>]*>[\s\S]*?<\/a:tc>/gi) || [];
    const cellHtmls = [];
    for (const cellXml of cells) {
      const tcPrM = cellXml.match(/<a:tcPr\b[^>]*>([\s\S]*?)<\/a:tcPr>/i);
      const fillM = tcPrM ? tcPrM[1].match(/<a:solidFill\b[^>]*>([\s\S]*?)<\/a:solidFill>/i) : null;
      const bg = safeColor(resolveColorFromXml(fillM ? fillM[1] : "", themeColors));
      const txBodyM = cellXml.match(/<a:txBody\b[^>]*>([\s\S]*?)<\/a:txBody>/i);
      const rendered = txBodyM
        ? renderParagraphs(txBodyM[1], themeColors, "#1f2937")
        : { html: "", plain: "" };
      if (rendered.plain) plainParts.push(rendered.plain);
      const cellBg = bg || (rIdx === 0 ? "rgba(37,99,235,0.12)" : "rgba(255,255,255,0.75)");
      cellHtmls.push(
        `<td style="border:1px solid rgba(100,116,139,0.35);padding:6px 8px;vertical-align:middle;background:${cellBg};">${rendered.html}</td>`
      );
    }
    rowHtmls.push(`<tr>${cellHtmls.join("")}</tr>`);
  }

  return {
    html: `<table style="width:100%;height:100%;border-collapse:collapse;table-layout:fixed;font-size:13px;">${rowHtmls.join("")}</table>`,
    plain: plainParts.join(" "),
  };
}

async function readZipEntryBounded(zip, zipPath, budget, type = "string") {
  const entry = zip.file(zipPath);
  if (!entry) return null;
  const buf = await entry.async("nodebuffer");
  if (budget.extracted + buf.length > MAX_EXTRACT_BYTES) {
    throw new Error("PPTX 解压内容超过 64 MB 安全预算限制。");
  }
  budget.extracted += buf.length;
  return type === "base64" ? buf.toString("base64") : buf.toString("utf8");
}

async function resolveMediaDataUri(zip, zipPath, mediaCache, budget) {
  if (!zipPath) return null;
  if (mediaCache.has(zipPath)) return mediaCache.get(zipPath);
  const ext = path.posix.extname(zipPath).toLowerCase();
  const mime = MIME_BY_EXT[ext];
  if (!mime) return null;
  const b64 = await readZipEntryBounded(zip, zipPath, budget, "base64");
  if (!b64) return null;
  const uri = `data:${mime};base64,${b64}`;
  mediaCache.set(zipPath, uri);
  return uri;
}

function parsePlaceholderKey(xml) {
  const phM = xml.match(/<p:ph\b([^>]+)\/?>/i);
  if (!phM) return null;
  const type = (getAttr(phM[1], "type") || "").toLowerCase();
  const idx = getAttr(phM[1], "idx") || "";
  if (!type && !idx) return null;
  return `${type}#${idx}`;
}

function parseLayoutPlaceholders(layoutXml, slideW, slideH) {
  const map = new Map();
  if (!layoutXml) return map;
  const spRe = /<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/gi;
  let m;
  while ((m = spRe.exec(layoutXml))) {
    const key = parsePlaceholderKey(m[0]);
    const box = parseTransform(m[0], slideW, slideH);
    if (key && box) {
      map.set(key, box);
      const typeOnly = key.split("#")[0];
      if (typeOnly && !map.has(`${typeOnly}#`)) map.set(`${typeOnly}#`, box);
    }
  }
  return map;
}

function defaultPlaceholderBox(xml) {
  const phM = xml.match(/<p:ph\b([^>]+)\/?>/i);
  if (!phM) return null;
  const type = (getAttr(phM[1], "type") || "").toLowerCase();
  if (type === "ctrtitle") return { leftPct: 8, topPct: 26, widthPct: 84, heightPct: 22, rotDeg: 0 };
  if (type === "subtitle") return { leftPct: 12, topPct: 52, widthPct: 76, heightPct: 18, rotDeg: 0 };
  if (type === "title") return { leftPct: 6, topPct: 6, widthPct: 88, heightPct: 14, rotDeg: 0 };
  if (type === "body" || type === "obj" || type === "") {
    return { leftPct: 6, topPct: 23, widthPct: 88, heightPct: 68, rotDeg: 0 };
  }
  if (type === "ftr") return { leftPct: 6, topPct: 92, widthPct: 50, heightPct: 6, rotDeg: 0 };
  if (type === "sldnum") return { leftPct: 85, topPct: 92, widthPct: 10, heightPct: 6, rotDeg: 0 };
  return null;
}

async function extractBackgroundCss(slideXml, themeColors, zip, slidePath, slideRels, mediaCache, budget) {
  const bgM = slideXml.match(/<p:bg\b[^>]*>([\s\S]*?)<\/p:bg>/i);
  if (!bgM) return "#ffffff";
  const bgInner = bgM[1];
  const blipM = bgInner.match(/<a:blip\b([^>]+)\/?>/i);
  if (blipM) {
    const rid = getAttr(blipM[1], "r:embed");
    const rel = rid ? slideRels.get(rid) : null;
    if (rel) {
      const mediaZipPath = resolveZipTarget(slidePath, rel.target);
      const dataUri = await resolveMediaDataUri(zip, mediaZipPath, mediaCache, budget);
      // Use single quotes inside url('...') so double-quoted style="..." attributes never break!
      if (dataUri && /^data:image\/[a-z0-9.+-]+;base64,[A-Za-z0-9+/=]+$/i.test(dataUri)) {
        return `url('${dataUri}') center/cover no-repeat`;
      }
    }
  }
  const gradM = bgInner.match(/<a:gradFill\b[^>]*>([\s\S]*?)<\/a:gradFill>/i);
  if (gradM) {
    const stops = [];
    const gsRe = /<a:gs\b([^>]*)>([\s\S]*?)<\/a:gs>/gi;
    let m;
    while ((m = gsRe.exec(gradM[1]))) {
      const pos = Math.max(0, Math.min(100, Math.round(Number(getAttr(m[1], "pos") || 0) / 1000)));
      const col = safeColor(resolveColorFromXml(m[2], themeColors));
      if (col) stops.push(`${col} ${pos}%`);
    }
    if (stops.length >= 2) {
      return `linear-gradient(135deg, ${stops.join(", ")})`;
    }
  }
  const solidM = bgInner.match(/<a:solidFill\b[^>]*>([\s\S]*?)<\/a:solidFill>/i);
  if (solidM) {
    const col = safeColor(resolveColorFromXml(solidM[1], themeColors));
    if (col) return col;
  }
  const bgRefM = bgInner.match(/<p:bgRef\b[^>]*>([\s\S]*?)<\/p:bgRef>/i);
  if (bgRefM) {
    const col = safeColor(resolveColorFromXml(bgRefM[1], themeColors));
    if (col) return col;
  }
  return "#ffffff";
}

function extractElementsInOrder(spTreeXml) {
  const items = [];
  const tokenRe = /<p:(sp|pic|graphicFrame)\b[^>]*>[\s\S]*?<\/p:\1>/gi;
  let m;
  while ((m = tokenRe.exec(spTreeXml))) {
    items.push({ type: m[1].toLowerCase(), xml: m[0] });
  }
  return items;
}

export async function renderPptxOoxml(filePath) {
  const st = fs.statSync(filePath);
  if (st.size > MAX_PPTX_BYTES) {
    throw new Error(`PPTX 文件超过 ${Math.round(MAX_PPTX_BYTES / 1024 / 1024)} MB 限制。`);
  }

  const buf = await fs.promises.readFile(filePath);
  const zip = await JSZip.loadAsync(buf);
  const budget = { extracted: 0 };

  const presXml = (await readZipEntryBounded(zip, "ppt/presentation.xml", budget)) || "";
  const presRelsXml = (await readZipEntryBounded(zip, "ppt/_rels/presentation.xml.rels", budget)) || "";
  const presRels = parseRels(presRelsXml);

  const sldSzM = presXml.match(/<p:sldSz\b([^>]+)\/?>/i);
  const slideW = Number(sldSzM ? getAttr(sldSzM[1], "cx") : 0) || 12192000;
  const slideH = Number(sldSzM ? getAttr(sldSzM[1], "cy") : 0) || 6858000;
  const aspectRatio = slideW / slideH;
  const canvasW = 1280;
  const canvasH = Math.round(canvasW / aspectRatio);

  const themeEntry = zip.file(/^ppt\/theme\/theme\d+\.xml$/i)[0];
  const themeXml = themeEntry ? (await readZipEntryBounded(zip, themeEntry.name, budget)) || "" : "";
  const themeColors = parseThemeColors(themeXml);

  const slidePaths = [];
  const sldIdRe = /<p:sldId\b([^>]+)\/?>/gi;
  let sm;
  while ((sm = sldIdRe.exec(presXml))) {
    const rid = getAttr(sm[1], "r:id");
    const rel = rid ? presRels.get(rid) : null;
    if (rel) {
      const resolved = resolveZipTarget("ppt/presentation.xml", rel.target);
      if (resolved && zip.file(resolved)) slidePaths.push(resolved);
    }
  }
  if (slidePaths.length === 0) {
    const fallbackSlides = zip
      .file(/^ppt\/slides\/slide\d+\.xml$/i)
      .map((f) => f.name)
      .sort((a, b) => {
        const na = Number(a.match(/slide(\d+)/i)?.[1] || 0);
        const nb = Number(b.match(/slide(\d+)/i)?.[1] || 0);
        return na - nb;
      });
    slidePaths.push(...fallbackSlides);
  }

  const limitedSlidePaths = slidePaths.slice(0, MAX_SLIDES);
  const mediaCache = new Map();
  const slides = [];

  for (let idx = 0; idx < limitedSlidePaths.length; idx++) {
    const slidePath = limitedSlidePaths[idx];
    const slideXml = (await readZipEntryBounded(zip, slidePath, budget)) || "";
    const relPath = path.posix.join(
      path.posix.dirname(slidePath),
      "_rels",
      `${path.posix.basename(slidePath)}.rels`
    );
    const slideRelsXml = (await readZipEntryBounded(zip, relPath, budget)) || "";
    const slideRels = parseRels(slideRelsXml);

    let notes = "";
    for (const rel of slideRels.values()) {
      if (rel.type.includes("notesSlide")) {
        const notesZipPath = resolveZipTarget(slidePath, rel.target);
        const notesXml = notesZipPath
          ? (await readZipEntryBounded(zip, notesZipPath, budget)) || ""
          : "";
        if (notesXml) {
          const noteTexts = [];
          const tRe = /<a:t\b[^>]*>([\s\S]*?)<\/a:t>/gi;
          let tm;
          while ((tm = tRe.exec(notesXml))) {
            const val = decodeXmlEntities(tm[1]).trim();
            if (val && !/^\d+$/.test(val)) noteTexts.push(val);
          }
          notes = noteTexts.join("\n").trim();
        }
        break;
      }
    }

    let layoutPlaceholders = new Map();
    for (const rel of slideRels.values()) {
      if (rel.type.includes("slideLayout")) {
        const layoutZipPath = resolveZipTarget(slidePath, rel.target);
        const layoutXml = layoutZipPath
          ? (await readZipEntryBounded(zip, layoutZipPath, budget)) || ""
          : "";
        if (layoutXml) layoutPlaceholders = parseLayoutPlaceholders(layoutXml, slideW, slideH);
        break;
      }
    }

    const bgCss = await extractBackgroundCss(
      slideXml,
      themeColors,
      zip,
      slidePath,
      slideRels,
      mediaCache,
      budget
    );
    const spTreeM = slideXml.match(/<p:spTree\b[^>]*>([\s\S]*?)<\/p:spTree>/i);
    const elements = spTreeM ? extractElementsInOrder(spTreeM[1]) : [];

    const layerHtmls = [];
    const textChunks = [];
    let slideTitle = "";

    for (const el of elements) {
      let box = parseTransform(el.xml, slideW, slideH);
      if (!box && el.type === "sp") {
        const phKey = parsePlaceholderKey(el.xml);
        if (phKey) {
          box =
            layoutPlaceholders.get(phKey) ||
            layoutPlaceholders.get(`${phKey.split("#")[0]}#`) ||
            defaultPlaceholderBox(el.xml);
        }
      }
      if (!box) continue;
      const transformCss = box.rotDeg ? `transform:rotate(${box.rotDeg.toFixed(2)}deg);` : "";
      const posCss = `position:absolute;left:${box.leftPct.toFixed(3)}%;top:${box.topPct.toFixed(3)}%;width:${box.widthPct.toFixed(3)}%;height:${box.heightPct.toFixed(3)}%;box-sizing:border-box;${transformCss}`;

      if (el.type === "pic") {
        const blipM = el.xml.match(/<a:blip\b([^>]+)\/?>/i);
        const rid = blipM ? getAttr(blipM[1], "r:embed") : null;
        const rel = rid ? slideRels.get(rid) : null;
        if (rel) {
          const mediaZipPath = resolveZipTarget(slidePath, rel.target);
          const dataUri = await resolveMediaDataUri(zip, mediaZipPath, mediaCache, budget);
          if (dataUri) {
            layerHtmls.push(
              `<div style="${posCss}overflow:hidden;"><img src="${dataUri}" style="width:100%;height:100%;object-fit:contain;display:block;"/></div>`
            );
          }
        }
      } else if (el.type === "graphicframe") {
        const tblM = el.xml.match(/<a:tbl\b[^>]*>[\s\S]*?<\/a:tbl>/i);
        if (tblM) {
          const rendered = renderTable(tblM[0], themeColors);
          if (rendered.plain) textChunks.push(rendered.plain);
          layerHtmls.push(`<div style="${posCss}overflow:auto;">${rendered.html}</div>`);
        }
      } else if (el.type === "sp") {
        const spPrM = el.xml.match(/<p:spPr\b[^>]*>([\s\S]*?)<\/p:spPr>/i);
        const spPrInner = spPrM ? spPrM[1] : "";
        const fillM = spPrInner.match(/<a:solidFill\b[^>]*>([\s\S]*?)<\/a:solidFill>/i);
        const bgColor = safeColor(resolveColorFromXml(fillM ? fillM[1] : "", themeColors));
        const lnM = spPrInner.match(/<a:ln\b[^>]*>([\s\S]*?)<\/a:ln>/i);
        const borderColor = lnM ? safeColor(resolveColorFromXml(lnM[1], themeColors)) : null;
        const isRoundRect = /prst=["']roundRect["']/i.test(spPrInner);
        const isEllipse = /prst=["']ellipse["']/i.test(spPrInner);

        const shapeStyles = [posCss, "overflow:hidden", "padding:6px 10px"];
        if (bgColor) shapeStyles.push(`background:${bgColor}`);
        if (borderColor) shapeStyles.push(`border:1.5px solid ${borderColor}`);
        if (isRoundRect) shapeStyles.push("border-radius:10px");
        if (isEllipse) shapeStyles.push("border-radius:50%");

        const txBodyM = el.xml.match(/<p:txBody\b[^>]*>([\s\S]*?)<\/p:txBody>/i);
        const rendered = txBodyM
          ? renderParagraphs(txBodyM[1], themeColors, themeColors.tx1 || "#1f2937")
          : { html: "", plain: "" };
        if (rendered.plain) {
          textChunks.push(rendered.plain);
          const isTitlePh = /<p:ph\b[^>]*type=["'](title|ctrTitle)["']/i.test(el.xml);
          if (isTitlePh && !slideTitle) slideTitle = rendered.plain.slice(0, 120);
        }

        if (bgColor || borderColor || rendered.plain) {
          layerHtmls.push(`<div style="${shapeStyles.join(";")}">${rendered.html}</div>`);
        }
      }
    }

    if (!slideTitle && textChunks.length > 0) {
      slideTitle = textChunks[0].slice(0, 80);
    }

    const slideHtml = `<div class="ooxml-slide" style="position:relative;width:${canvasW}px;height:${canvasH}px;background:${bgCss};overflow:hidden;font-family:'Microsoft YaHei','PingFang SC',system-ui,sans-serif;">${layerHtmls.join("")}</div>`;

    slides.push({
      index: idx + 1,
      title: slideTitle || `第 ${idx + 1} 页`,
      notes,
      searchText: textChunks.join(" "),
      html: slideHtml,
    });
  }

  return {
    kind: "ppt-ooxml",
    engine: "ooxml-fast",
    width: canvasW,
    height: canvasH,
    slideCount: slides.length,
    truncated: slidePaths.length > MAX_SLIDES,
    slides,
  };
}

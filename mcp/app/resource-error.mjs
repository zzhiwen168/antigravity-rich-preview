export const HOST_RESOURCE_READ_LIMIT_BYTES = 10 * 1024 * 1024;
export const MAX_MCP_INLINE_BYTES = 12 * 1024 * 1024;
export const MAX_MCP_APP_BYTES = 50 * 1024 * 1024;

export function extractErrorText(err) {
  if (err == null) return "";
  if (typeof err === "string") return err.trim();
  if (typeof err === "object") {
    if (typeof err.message === "string" && err.message.trim()) return err.message.trim();
    if (typeof err.error?.message === "string" && err.error.message.trim()) return err.error.message.trim();
    if (typeof err.reason === "string" && err.reason.trim()) return err.reason.trim();
    return "";
  }
  return String(err).trim();
}

export function normalizeResourceError(err, fallbackMsg = "宿主读取失败") {
  if (err && typeof err === "object") return err;
  return new Error(String(err || fallbackMsg));
}

export function formatByteCount(n) {
  return Number(n).toLocaleString("en-US");
}

export function formatOverLimitMessage(byteLength, maxBytes = MAX_MCP_APP_BYTES) {
  const approxMib = (Math.ceil((byteLength / (1024 * 1024)) * 100) / 100).toFixed(2);
  const limitMib = Math.round(maxBytes / (1024 * 1024));
  return (
    `文件体积约 ${approxMib} MiB（精确 ${formatByteCount(byteLength)} 字节），超过 MCP App 单次 ${limitMib} MiB（${formatByteCount(maxBytes)} 字节）渲染上限。\n` +
    `请改用侧边栏「File Preview」面板打开（支持最大 50 MiB 的本地与远端文件）。`
  );
}

function escapeRegExp(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function parseStructuredErrorCode(hostErr) {
  if (!hostErr || typeof hostErr !== "object") {
    return { kind: null, statusCode: NaN, errCodeStr: "", matchedDisplay: "" };
  }
  const candidates = [
    hostErr.status,
    hostErr.statusCode,
    hostErr.error?.status,
    hostErr.error?.statusCode,
    hostErr.data?.status,
    hostErr.data?.statusCode,
    hostErr.code,
    hostErr.error?.code,
    hostErr.data?.code,
  ];
  let firstNumeric = NaN;
  let firstCodeStr = "";
  for (const raw of candidates) {
    if (raw == null) continue;
    if (typeof raw === "number") {
      if (!Number.isFinite(raw)) continue;
      if (!Number.isFinite(firstNumeric)) firstNumeric = raw;
      if (raw === 413) return { kind: "oversize", statusCode: 413, errCodeStr: "", matchedDisplay: "HTTP 413" };
      if (raw === 404) return { kind: "expired", statusCode: 404, errCodeStr: "", matchedDisplay: "HTTP 404" };
      continue;
    }
    if (typeof raw === "string") {
      const trimmed = raw.trim();
      if (!trimmed) continue;
      if (/^-?\d+$/.test(trimmed)) {
        const n = Number(trimmed);
        if (Number.isFinite(n)) {
          if (!Number.isFinite(firstNumeric)) firstNumeric = n;
          if (n === 413) return { kind: "oversize", statusCode: 413, errCodeStr: "", matchedDisplay: "HTTP 413" };
          if (n === 404) return { kind: "expired", statusCode: 404, errCodeStr: "", matchedDisplay: "HTTP 404" };
        }
        continue;
      }
      if (!firstCodeStr) firstCodeStr = trimmed;
      if (trimmed.toUpperCase() === "ENOENT") {
        return { kind: "expired", statusCode: NaN, errCodeStr: trimmed, matchedDisplay: trimmed };
      }
    }
  }
  return { kind: null, statusCode: firstNumeric, errCodeStr: firstCodeStr, matchedDisplay: "" };
}

function stripPathsAndUrisForClassification(rawText, fileName = "") {
  if (!rawText) return "";
  let s = rawText;
  // 1. Replace scheme:// URIs while preserving a trailing ":" separator, and preserving a no-space ":reason"
  //    suffix ONLY on host file URIs (antigravity-file:// or file://) outside any query (?...) or fragment (#...)
  //    and containing NO path separators ("/" or "\") inside the suffix.
  s = s.replace(/\b(antigravity-file|https?|file):\/\/[^\s"'<>)\]]+/gi, (match, scheme) => {
    const schemeEnd = match.indexOf("://") + 3;
    const rest = match.slice(schemeEnd);
    if (rest.endsWith(":")) {
      return " <URI>: ";
    }
    if (!/[?#]/.test(rest) && /^(?:antigravity-file|file)$/i.test(scheme)) {
      const sepMatch = rest.match(/^([^?#]*\.[A-Za-z0-9]{1,10})(:[^/\\?#]+)$/);
      if (sepMatch) {
        return ` <URI>${sepMatch[2]} `;
      }
    }
    return " <URI> ";
  });
  // 2. Replace full Windows/POSIX file paths greedily up to the final .ext (handles dotted/spaced dir names
  //    like "/reports.v2 archive/file too large.xlsx" without stopping early at ".v2", while stopping before
  //    error delimiters ":;,\"'" or a second whitespace-separated absolute path).
  s = s.replace(
    /(^|[\s(\["'`])(?:[A-Za-z]:[\\/]|\/)(?:(?!\s+(?:\/|[A-Za-z]:[\\/]))[^\r\n"'<>|:;,])*\.[A-Za-z0-9]{1,10}(?=$|[\s)\]"'`,;:])/g,
    "$1<PATH>"
  );
  // 3. Replace literal filename mentions (e.g. "10MB_report.xlsx", "file too large.xlsx")
  const cleanName = typeof fileName === "string" ? fileName.trim() : "";
  if (cleanName && cleanName.length >= 3) {
    s = s.replace(new RegExp(escapeRegExp(cleanName), "gi"), " <FILE> ");
  }
  return s;
}

const OVERSIZE_TEXT_RE =
  /(?:(?:payload|entity|file|resource|message|content|response|body|request|<PATH>|<URI>|<FILE>)(?:\s+(?:<PATH>|<URI>|<FILE>))?\s+(?:is\s+)?too\s+large|exceed(?:s|ed)?\s+(?:the\s+)?(?:max(?:imum)?\s+)?(?:file\s+|message\s+|payload\s+|response\s+|resource\s+)?(?:size|bytes?|length|limit)|(?:size|byte|length|message|payload|file)\s+limit\s+exceeded|max(?:imum)?\s+(?:file\s+|message\s+|payload\s+|response\s+|resource\s+)?(?:size|bytes?|length)\s+exceeded|exceed(?:s|ed)?\s+\d+(?:\.\d+)?\s*[kmgt]?i?b\b|(?:limit|cap|max(?:imum)?)\s*(?:of|is|:|=)\s*10\s*mi?b\b|\b10485760\s*bytes?\b|out\s+of\s+memory|memory\s+limit\s+exceeded|(?:http|status(?:\s+code)?)\s*[:=]?\s*413\b)/i;

const EXPIRED_HANDLE_TEXT_RE =
  /(?:resource\s+(?:not\s+found|expired|revoked|closed)|file\s+(?:not\s+found|expired)|handle\s+(?:expired|invalid|not\s+found|revoked|closed)|expired\s+(?:<URI>|handle|token|uri|resource)|no\s+such\s+(?:file|resource)|<URI>(?:\s*:\s*|\s+)(?:is\s+)?(?:not\s+found|expired|invalid|unknown|revoked|closed)|(?:http|status(?:\s+code)?)\s*[:=]?\s*404\b|\bENOENT\b)/i;

export function parseHostOversizeBytes(hostErr, fileName = "") {
  const raw = extractErrorText(hostErr);
  if (!raw) return null;
  const scrubbed = stripPathsAndUrisForClassification(raw, fileName);
  // Matches Antigravity host error: "... is 11433187 bytes, exceeds limit of 10485760"
  const m = scrubbed.match(
    /\b(\d{7,10})\s*bytes?\b[^\n]{0,60}?\bexceed(?:s|ed)?\b[^\n]{0,40}?\b(?:limit|max(?:imum)?|cap)(?:\s+of)?\s*(\d{7,10})(?:\s*bytes?)?\b/i
  );
  if (!m) return null;
  const actualBytes = Number(m[1]);
  const limitBytes = Number(m[2]);
  if (
    Number.isSafeInteger(actualBytes) &&
    Number.isSafeInteger(limitBytes) &&
    limitBytes > 0 &&
    actualBytes > limitBytes
  ) {
    return { actualBytes, limitBytes };
  }
  return null;
}

export function classifyHostFailure(file, hostErr) {
  const rawHostMsg = extractErrorText(hostErr);
  const parsed = parseStructuredErrorCode(hostErr);
  let kind = parsed.kind;
  if (!kind && rawHostMsg) {
    const scrubbed = stripPathsAndUrisForClassification(rawHostMsg, file?.name || "");
    if (OVERSIZE_TEXT_RE.test(scrubbed)) {
      kind = "oversize";
    } else if (EXPIRED_HANDLE_TEXT_RE.test(scrubbed)) {
      kind = "expired";
    }
  }
  return { kind, parsed, rawHostMsg };
}

export function isHostOversizeFailure(file, hostErr) {
  return classifyHostFailure(file, hostErr).kind === "oversize";
}

export function shouldProbeHostLargeFile(file, hostErr) {
  if (!isHostOversizeFailure(file, hostErr)) return null;
  const info = parseHostOversizeBytes(hostErr, file?.name || "");
  if (!info || info.limitBytes !== HOST_RESOURCE_READ_LIMIT_BYTES) return null;
  return info;
}

export function formatResourceReadFailure(file, hostErr, cacheErr, extra = {}) {
  const name = file?.name || "该文件";
  const { kind, parsed, rawHostMsg } = classifyHostFailure(file, hostErr);
  const rawCacheMsg = extractErrorText(cacheErr);
  const hostMsg = rawHostMsg.length > 320 ? `${rawHostMsg.slice(0, 320)}…` : rawHostMsg;
  const cacheMsg = rawCacheMsg.length > 200 ? `${rawCacheMsg.slice(0, 200)}…` : rawCacheMsg;

  const statusFallback = Number.isFinite(parsed.statusCode)
    ? parsed.statusCode >= 100 && parsed.statusCode <= 599
      ? `HTTP ${parsed.statusCode}`
      : `code ${parsed.statusCode}`
    : "";
  const hostDisplay = hostMsg || parsed.matchedDisplay || parsed.errCodeStr || statusFallback;

  const effectiveAllowPicker =
    !extra?.overLocalCapBytes &&
    (extra?.allowLocalPicker !== undefined ? Boolean(extra.allowLocalPicker) : kind === "oversize");

  if (hostDisplay) {
    if (kind === "oversize") {
      let extraHint = "";
      if (extra?.candidateHint) {
        const sizeStr = Number.isFinite(extra.candidateBytes) ? `${formatByteCount(extra.candidateBytes)} 字节` : "";
        const mtimeStr = extra.candidateMtime ? ` · 修改于 ${extra.candidateMtime}` : "";
        extraHint =
          `已授权工作区匹配到唯一候选文件：${extra.candidateHint}（${sizeStr}${mtimeStr}）。\n` +
          `请核对文件名与目录后，点击下方「确认并直接渲染该工作区文件」一键加载` +
          (effectiveAllowPicker ? `；若非目标文件，请点击「选择本地文件直接渲染」。\n` : `。\n`);
      } else if (extra?.candidateListCount > 0 && extra?.ambiguousCount >= 2) {
        const countLabel = extra?.scanIncomplete ? `至少 ${extra.ambiguousCount}` : `${extra.ambiguousCount}`;
        extraHint =
          `说明：在已授权工作区中发现 ${countLabel} 个同名且同体积的文件，未自动猜测。` +
          `请核对下方目录后直接点击对应项渲染` +
          (effectiveAllowPicker ? `，或手动选择本地文件。\n` : `。\n`);
      } else if (extra?.candidateListCount > 0 && extra?.scanIncomplete) {
        extraHint =
          `说明：已在已授权工作区中找到同名且同体积的匹配文件，但因其他目录过深或未完整扫描，无法自动确认全局唯一性。` +
          `请核对下方路径后直接点击渲染` +
          (effectiveAllowPicker ? `；若非目标文件，请手动选择本地文件。\n` : `。\n`);
      } else if (extra?.ambiguousCount >= 2) {
        extraHint = `说明：在已注册工作区中发现 ${extra.ambiguousCount} 个同名且同体积的文件，为避免误读未自动匹配。\n`;
      } else if (extra?.scanIncomplete) {
        extraHint = effectiveAllowPicker
          ? `说明：工作区目录过大或部分子目录不可读，无法确认候选文件唯一性，请手动选择本地文件。\n`
          : `说明：工作区目录过大或部分子目录不可读，无法确认候选文件唯一性。\n`;
      } else if (extra?.overLocalCapBytes) {
        extraHint = `说明：该文件约 ${(Math.ceil((extra.overLocalCapBytes / (1024 * 1024)) * 100) / 100).toFixed(2)} MiB，超出内置 50 MiB 预览上限。\n`;
      }
      return (
        `无法通过 MCP App 直接读取「${name}」：文件体积可能超出宿主单次读取上限（通常为 10 MiB）。\n` +
        `宿主返回：${hostDisplay}\n` +
        extraHint +
        (extra?.candidateHint || extra?.candidateListCount > 0
          ? ""
          : effectiveAllowPicker
            ? `\n建议：请点击下方「选择本地文件直接渲染」（或拖拽文件到此处，支持最大 50 MiB），或改用侧边栏「File Preview」面板打开。`
            : `\n建议：请改用侧边栏「File Preview」面板打开（支持最大 50 MiB 的本地与远端文件）。`)
      );
    }
    if (kind === "expired") {
      return (
        `无法读取「${name}」：宿主文件句柄已失效或已重置（常见于插件更新、热重载或复用旧标签页）。\n` +
        `宿主返回：${hostDisplay}\n\n` +
        (effectiveAllowPicker
          ? `建议：请重新从文件树或对话链接点击该文件打开；也可点击下方「选择本地文件直接渲染」（支持最大 50 MiB）或改用侧边栏「File Preview」面板。`
          : `建议：请重新从文件树或对话链接点击该文件打开，或改用侧边栏「File Preview」面板。`)
      );
    }
    return (
      `宿主读取「${name}」失败：${hostDisplay}\n` +
      (cacheMsg ? `（会话缓存无可用副本：${cacheMsg}）\n\n` : "\n") +
      `常见原因：原文件可能已被重命名、移动或删除，或旧标签页读取会话已随服务重启重置。\n` +
      (effectiveAllowPicker
        ? `建议：请确认文件仍在原路径并从文件树重新点击打开；也可点击下方「选择本地文件直接渲染」（支持最大 50 MiB）或改用侧边栏「File Preview」面板。`
        : `建议：请确认文件仍在原路径并从文件树重新点击打开，或改用侧边栏「File Preview」面板（支持最大 50 MiB）。`)
    );
  }
  return (
    `无法读取「${name}」：宿主未返回文件内容，且会话缓存无可用副本` +
    (cacheMsg ? `（${cacheMsg}）` : "") +
    `。\n\n` +
    (effectiveAllowPicker
      ? `建议：请重新从文件树点击文件打开；也可点击下方「选择本地文件直接渲染」（支持最大 50 MiB）或改用侧边栏「File Preview」面板。`
      : `建议：请重新从文件树点击文件打开，或改用侧边栏「File Preview」面板（支持最大 50 MiB）。`)
  );
}

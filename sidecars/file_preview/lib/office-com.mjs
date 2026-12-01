import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { fileURLToPath } from "node:url";
import { getDataPaths, pruneCache, withAsyncFileLock } from "./shared-state.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));

function resolveScriptPath(filename) {
  const candidates = [
    path.join(__dirname, "scripts", filename),
    path.join(__dirname, "..", "lib", "scripts", filename),
    path.join(__dirname, "..", "..", "sidecars", "file_preview", "lib", "scripts", filename),
  ];
  for (const c of candidates) {
    if (fs.existsSync(c)) return c;
  }
  return candidates[0];
}

const PPT_SCRIPT = resolveScriptPath("export-ppt.ps1");
const WORD_SCRIPT = resolveScriptPath("export-word-pdf.ps1");

const inFlight = new Map();
let cachedCapabilities = null;
let capabilitiesPromise = null;

function execFileAsync(cmd, args, options = {}) {
  return new Promise((resolve, reject) => {
    execFile(
      cmd,
      args,
      {
        windowsHide: true,
        maxBuffer: 16 * 1024 * 1024,
        ...options,
      },
      (err, stdout, stderr) => {
        if (err) {
          const rawDetail = (stderr || stdout || err.message || "").toString().trim();
          const firstLine =
            rawDetail
              .split(/\r?\n/)
              .map((s) => s.trim())
              .find((s) => s && !s.startsWith("+") && !s.startsWith("所在位置") && !s.startsWith("At line:")) ||
            `Command failed: ${cmd}`;
          const e = new Error(firstLine.slice(0, 240));
          e.code = err.code;
          e.stdout = stdout;
          e.stderr = stderr;
          reject(e);
        } else {
          resolve({ stdout: stdout.toString(), stderr: stderr.toString() });
        }
      }
    );
  });
}

function findLibreOffice() {
  const candidates = [
    "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
    "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
    "/usr/bin/soffice",
    "/usr/local/bin/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
  ];
  for (const c of candidates) {
    try {
      if (fs.existsSync(c)) return c;
    } catch {
      // ignore
    }
  }
  return null;
}

export function getCachedOfficeCapabilities() {
  return (
    cachedCapabilities || {
      powerpointCom: false,
      wordCom: false,
      libreOfficePath: findLibreOffice(),
      pending: true,
    }
  );
}

export function warmOfficeCapabilities() {
  if (!cachedCapabilities && !capabilitiesPromise) {
    detectOfficeCapabilities(false).catch(() => {});
  }
}

export async function detectOfficeCapabilities(force = false) {
  if (cachedCapabilities && !force) return cachedCapabilities;
  if (capabilitiesPromise && !force) return capabilitiesPromise;

  capabilitiesPromise = (async () => {
    const caps = {
      powerpointCom: false,
      wordCom: false,
      libreOfficePath: findLibreOffice(),
    };

    if (process.platform === "win32") {
      try {
        const { stdout } = await execFileAsync(
          "powershell.exe",
          [
            "-NoProfile",
            "-NonInteractive",
            "-Command",
            "@{p=[bool][Type]::GetTypeFromProgID('PowerPoint.Application');w=[bool][Type]::GetTypeFromProgID('Word.Application')}|ConvertTo-Json -Compress",
          ],
          { timeout: 8000 }
        );
        const parsed = JSON.parse(stdout.trim());
        caps.powerpointCom = Boolean(parsed.p);
        caps.wordCom = Boolean(parsed.w);
      } catch {
        // keep false
      }
    }

    cachedCapabilities = caps;
    capabilitiesPromise = null;
    return caps;
  })();

  return capabilitiesPromise;
}

function buildCacheDir(filePath, tag) {
  const { cacheDir } = getDataPaths();
  const st = fs.statSync(filePath);
  const key = crypto
    .createHash("sha256")
    .update(`${filePath.toLowerCase()}|${st.size}|${Math.floor(st.mtimeMs)}|${tag}`)
    .digest("hex")
    .slice(0, 24);
  return {
    cacheRoot: cacheDir,
    key,
    dir: path.join(cacheDir, `${tag}_${key}`),
    stat: st,
  };
}

function makeTempWorkDir(cacheRoot, tag) {
  const name = `.tmp_${tag}_${process.pid}_${Date.now()}_${crypto.randomBytes(4).toString("hex")}`;
  const tmpDir = path.join(cacheRoot, name);
  fs.mkdirSync(tmpDir, { recursive: true });
  return tmpDir;
}

function safeRmDir(dirPath) {
  try {
    if (dirPath && fs.existsSync(dirPath)) {
      fs.rmSync(dirPath, { recursive: true, force: true });
    }
  } catch {
    // ignore cleanup errors
  }
}

function isValidPdfFile(pdfPath) {
  try {
    if (!fs.existsSync(pdfPath)) return false;
    const st = fs.statSync(pdfPath);
    if (st.size < 8) return false;
    const fd = fs.openSync(pdfPath, "r");
    try {
      const hdr = Buffer.alloc(5);
      const n = fs.readSync(fd, hdr, 0, 5, 0);
      return n === 5 && hdr.toString("ascii") === "%PDF-";
    } finally {
      fs.closeSync(fd);
    }
  } catch {
    return false;
  }
}

function readValidPptManifest(dirPath) {
  const manifestPath = path.join(dirPath, "manifest.json");
  if (!fs.existsSync(manifestPath)) return null;
  try {
    const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
    if (!manifest || !Array.isArray(manifest.slides)) return null;
    return manifest;
  } catch {
    return null;
  }
}

function publishCacheDirAtomically(tmpDir, finalDir, validator) {
  try {
    fs.renameSync(tmpDir, finalDir);
    return finalDir;
  } catch (err) {
    // If another process published the exact same cache dir first, verify and reuse it
    if (validator(finalDir)) {
      safeRmDir(tmpDir);
      return finalDir;
    }
    // Otherwise remove stale/incomplete target and retry once
    safeRmDir(finalDir);
    try {
      fs.renameSync(tmpDir, finalDir);
      return finalDir;
    } catch {
      safeRmDir(tmpDir);
      throw err;
    }
  }
}

export async function convertPptWithOfficeCom(filePath) {
  const caps = await detectOfficeCapabilities();
  if (!caps.powerpointCom) {
    throw new Error("Microsoft PowerPoint COM is not available on this machine.");
  }

  const { cacheRoot, dir } = buildCacheDir(filePath, "ppt_com");
  const lockKey = `ppt:${dir}`;
  if (inFlight.has(lockKey)) return inFlight.get(lockKey);

  const cachedManifest = readValidPptManifest(dir);
  if (cachedManifest) {
    return { cacheDir: dir, manifest: cachedManifest, fromCache: true };
  }

  const job = (async () => {
    try {
      return await withAsyncFileLock("office_ppt", async () => {
        // Re-check cache after acquiring cross-process lock
        const afterLockManifest = readValidPptManifest(dir);
        if (afterLockManifest) {
          return { cacheDir: dir, manifest: afterLockManifest, fromCache: true };
        }

        const tmpDir = makeTempWorkDir(cacheRoot, "ppt_com");
        try {
          await execFileAsync(
            "powershell.exe",
            [
              "-NoProfile",
              "-NonInteractive",
              "-ExecutionPolicy",
              "Bypass",
              "-File",
              PPT_SCRIPT,
              "-InputPath",
              filePath,
              "-OutputDir",
              tmpDir,
              "-TargetWidth",
              "1600",
            ],
            { timeout: 60000 }
          );

          const manifest = readValidPptManifest(tmpDir);
          if (!manifest) {
            throw new Error("PowerPoint COM finished without generating a valid manifest.json");
          }

          publishCacheDirAtomically(tmpDir, dir, (d) => Boolean(readValidPptManifest(d)));
          pruneCache();
          return { cacheDir: dir, manifest, fromCache: false };
        } catch (err) {
          safeRmDir(tmpDir);
          throw err;
        }
      });
    } finally {
      inFlight.delete(lockKey);
    }
  })();

  inFlight.set(lockKey, job);
  return job;
}

export async function convertOfficeToPdf(filePath, kind = "word") {
  const caps = await detectOfficeCapabilities();
  const { cacheRoot, dir } = buildCacheDir(filePath, `${kind}_pdf`);
  const outPdf = path.join(dir, "output.pdf");
  const lockKey = `pdf:${dir}`;
  if (inFlight.has(lockKey)) return inFlight.get(lockKey);

  if (isValidPdfFile(outPdf)) {
    return { pdfPath: outPdf, engine: "cache", fromCache: true };
  }

  const job = (async () => {
    try {
      let wordErr = null;
      let loErr = null;

      // 1. Try Word COM (serialized across processes via office_word lock)
      if (kind === "word" && caps.wordCom) {
        try {
          const wordResult = await withAsyncFileLock("office_word", async () => {
            if (isValidPdfFile(outPdf)) {
              return { pdfPath: outPdf, engine: "cache", fromCache: true };
            }
            const tmpDir = makeTempWorkDir(cacheRoot, `${kind}_pdf`);
            const tmpPdf = path.join(tmpDir, "output.pdf");
            try {
              await execFileAsync(
                "powershell.exe",
                [
                  "-NoProfile",
                  "-NonInteractive",
                  "-ExecutionPolicy",
                  "Bypass",
                  "-File",
                  WORD_SCRIPT,
                  "-InputPath",
                  filePath,
                  "-OutputPdf",
                  tmpPdf,
                ],
                { timeout: 60000 }
              );
              if (!isValidPdfFile(tmpPdf)) {
                throw new Error("Word COM did not produce a valid PDF file.");
              }
              publishCacheDirAtomically(tmpDir, dir, (d) => isValidPdfFile(path.join(d, "output.pdf")));
              pruneCache();
              return { pdfPath: outPdf, engine: "word-com", fromCache: false };
            } catch (err) {
              safeRmDir(tmpDir);
              throw err;
            }
          });
          if (wordResult) return wordResult;
        } catch (err) {
          wordErr = err instanceof Error ? err.message : String(err);
        }
      }

      // 2. Fallback to LibreOffice headless (now reachable even when Word COM fails!)
      if (caps.libreOfficePath) {
        try {
          const loResult = await withAsyncFileLock("office_lo", async () => {
            if (isValidPdfFile(outPdf)) {
              return { pdfPath: outPdf, engine: "cache", fromCache: true };
            }
            const tmpDir = makeTempWorkDir(cacheRoot, `${kind}_lo`);
            const profileDir = path.join(tmpDir, "_lo_profile");
            fs.mkdirSync(profileDir, { recursive: true });
            try {
              const profileUri = `file:///${profileDir.replace(/\\/g, "/")}`;
              await execFileAsync(
                caps.libreOfficePath,
                [
                  `-env:UserInstallation=${profileUri}`,
                  "--headless",
                  "--norestore",
                  "--convert-to",
                  "pdf",
                  "--outdir",
                  tmpDir,
                  filePath,
                ],
                { timeout: 60000 }
              );
              safeRmDir(profileDir);
              const generated = fs
                .readdirSync(tmpDir)
                .find((n) => n.toLowerCase().endsWith(".pdf"));
              if (!generated) {
                throw new Error("LibreOffice finished without producing a PDF file.");
              }
              const genPath = path.join(tmpDir, generated);
              const tmpPdf = path.join(tmpDir, "output.pdf");
              if (genPath !== tmpPdf) fs.renameSync(genPath, tmpPdf);
              if (!isValidPdfFile(tmpPdf)) {
                throw new Error("LibreOffice produced an invalid PDF file.");
              }
              publishCacheDirAtomically(tmpDir, dir, (d) => isValidPdfFile(path.join(d, "output.pdf")));
              pruneCache();
              return { pdfPath: outPdf, engine: "libreoffice", fromCache: false };
            } catch (err) {
              safeRmDir(tmpDir);
              throw err;
            }
          });
          if (loResult) return loResult;
        } catch (err) {
          loErr = err instanceof Error ? err.message : String(err);
        }
      }

      const details = [wordErr ? `Word COM: ${wordErr}` : "", loErr ? `LibreOffice: ${loErr}` : ""]
        .filter(Boolean)
        .join("; ");
      throw new Error(
        details ||
          "No Office PDF converter available (requires Microsoft Office COM or LibreOffice)."
      );
    } finally {
      inFlight.delete(lockKey);
    }
  })();

  inFlight.set(lockKey, job);
  return job;
}

import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { execFile } from "node:child_process";
import { fileURLToPath } from "node:url";
import { getDataPaths, pruneCache } from "./shared-state.mjs";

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
          const e = new Error(firstLine.slice(0, 220));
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

export async function detectOfficeCapabilities(force = false) {
  if (cachedCapabilities && !force) return cachedCapabilities;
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
  return caps;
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
    key,
    dir: path.join(cacheDir, `${tag}_${key}`),
    stat: st,
  };
}

export async function convertPptWithOfficeCom(filePath) {
  const caps = await detectOfficeCapabilities();
  if (!caps.powerpointCom) {
    throw new Error("Microsoft PowerPoint COM is not available on this machine.");
  }

  const { dir } = buildCacheDir(filePath, "ppt_com");
  const manifestPath = path.join(dir, "manifest.json");
  if (fs.existsSync(manifestPath)) {
    const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
    return { cacheDir: dir, manifest, fromCache: true };
  }

  const lockKey = `ppt:${dir}`;
  if (inFlight.has(lockKey)) return inFlight.get(lockKey);

  const job = (async () => {
    fs.mkdirSync(dir, { recursive: true });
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
          dir,
          "-TargetWidth",
          "1600",
        ],
        { timeout: 60000 }
      );
      if (!fs.existsSync(manifestPath)) {
        throw new Error("PowerPoint COM finished without generating manifest.json");
      }
      const manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
      pruneCache();
      return { cacheDir: dir, manifest, fromCache: false };
    } catch (err) {
      try {
        fs.rmSync(dir, { recursive: true, force: true });
      } catch {
        // ignore
      }
      throw err;
    } finally {
      inFlight.delete(lockKey);
    }
  })();

  inFlight.set(lockKey, job);
  return job;
}

export async function convertOfficeToPdf(filePath, kind = "word") {
  const caps = await detectOfficeCapabilities();
  const { dir } = buildCacheDir(filePath, `${kind}_pdf`);
  const outPdf = path.join(dir, "output.pdf");
  if (fs.existsSync(outPdf) && fs.statSync(outPdf).size > 0) {
    return { pdfPath: outPdf, engine: "cache", fromCache: true };
  }

  const lockKey = `pdf:${dir}`;
  if (inFlight.has(lockKey)) return inFlight.get(lockKey);

  const job = (async () => {
    fs.mkdirSync(dir, { recursive: true });
    try {
      if (kind === "word" && caps.wordCom) {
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
            outPdf,
          ],
          { timeout: 60000 }
        );
        if (fs.existsSync(outPdf) && fs.statSync(outPdf).size > 0) {
          pruneCache();
          return { pdfPath: outPdf, engine: "word-com", fromCache: false };
        }
      }

      if (caps.libreOfficePath) {
        const profileDir = path.join(dir, "_lo_profile");
        fs.mkdirSync(profileDir, { recursive: true });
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
            dir,
            filePath,
          ],
          { timeout: 60000 }
        );
        try {
          fs.rmSync(profileDir, { recursive: true, force: true });
        } catch {
          // ignore
        }
        const generated = fs
          .readdirSync(dir)
          .find((n) => n.toLowerCase().endsWith(".pdf"));
        if (generated) {
          const genPath = path.join(dir, generated);
          if (genPath !== outPdf) fs.renameSync(genPath, outPdf);
          pruneCache();
          return { pdfPath: outPdf, engine: "libreoffice", fromCache: false };
        }
      }

      throw new Error(
        "No Office PDF converter available (requires Microsoft Office COM or LibreOffice)."
      );
    } catch (err) {
      try {
        fs.rmSync(dir, { recursive: true, force: true });
      } catch {
        // ignore
      }
      throw err;
    } finally {
      inFlight.delete(lockKey);
    }
  })();

  inFlight.set(lockKey, job);
  return job;
}

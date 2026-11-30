import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  registerAppTool,
  registerAppResource,
  RESOURCE_MIME_TYPE,
} from "@modelcontextprotocol/ext-apps/server";
import { z } from "zod";
import * as fs from "node:fs";
import * as fsp from "node:fs/promises";
import * as path from "node:path";
import * as os from "node:os";
import * as crypto from "node:crypto";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { fileURLToPath, pathToFileURL } from "node:url";

const execFileAsync = promisify(execFile);

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, "..");

const APP_URI = "ui://word-viewer/viewer.html";
const ALLOWED_EXTS = new Set([".docx", ".doc"]);
const MAX_CHUNK_BYTES = 524288; // 512 KiB raw -> ~683 KiB base64 (safe < 1 MiB)
const MAX_PDF_CACHE_ENTRIES = 30;
const MAX_RECENT_FILES = 12;

function parseDataDir(): string {
  for (let i = 2; i < process.argv.length; i++) {
    const arg = process.argv[i];
    if (arg.startsWith("--data-dir=")) {
      const val = arg.slice("--data-dir=".length).trim();
      if (val && !val.includes("${")) return expandHome(val);
    } else if (arg === "--data-dir" && process.argv[i + 1]) {
      const val = process.argv[i + 1].trim();
      if (val && !val.includes("${")) return expandHome(val);
    }
  }
  return path.join(PLUGIN_ROOT, ".cache");
}

function expandHome(p: string): string {
  const trimmed = p.trim();
  if (trimmed === "~") return os.homedir();
  if (trimmed.startsWith("~/")) {
    return path.join(os.homedir(), trimmed.slice(2));
  }
  return trimmed;
}

function resolveFileInput(rawPath: string): string {
  let cleaned = rawPath.trim();
  if (
    (cleaned.startsWith('"') && cleaned.endsWith('"')) ||
    (cleaned.startsWith("'") && cleaned.endsWith("'"))
  ) {
    cleaned = cleaned.slice(1, -1).trim();
  }
  if (cleaned.startsWith("file://")) {
    cleaned = fileURLToPath(cleaned);
  }
  return path.resolve(expandHome(cleaned));
}

function findExecutable(candidates: string[]): string | null {
  for (const c of candidates) {
    try {
      fs.accessSync(c, fs.constants.X_OK);
      return c;
    } catch {
      // continue
    }
  }
  const pathEnv = process.env.PATH || "";
  for (const dir of pathEnv.split(path.delimiter)) {
    if (!dir) continue;
    for (const c of candidates) {
      if (c.includes(path.sep)) continue;
      const full = path.join(dir, c);
      try {
        fs.accessSync(full, fs.constants.X_OK);
        return full;
      } catch {
        // continue
      }
    }
  }
  return null;
}

const DATA_DIR = parseDataDir();
const PDF_CACHE_DIR = path.join(DATA_DIR, "pdf-cache");
const UPLOAD_DIR = path.join(DATA_DIR, "uploads");
const RECENT_FILE = path.join(DATA_DIR, "recent.json");

const SOFFICE_PATH = findExecutable([
  "/opt/homebrew/bin/soffice",
  "/usr/local/bin/soffice",
  "/Applications/LibreOffice.app/Contents/MacOS/soffice",
  "soffice",
  "libreoffice",
]);

const PDFTOPPM_PATH = findExecutable([
  "/opt/homebrew/bin/pdftoppm",
  "/usr/local/bin/pdftoppm",
  "pdftoppm",
]);

const PDFINFO_PATH = findExecutable([
  "/opt/homebrew/bin/pdfinfo",
  "/usr/local/bin/pdfinfo",
  "pdfinfo",
]);

fs.mkdirSync(PDF_CACHE_DIR, { recursive: true });
fs.mkdirSync(UPLOAD_DIR, { recursive: true });

interface RecentEntry {
  path: string;
  name: string;
  size: number;
  ext: string;
  openedAt: number;
}

async function loadRecentFiles(): Promise<RecentEntry[]> {
  try {
    const raw = await fsp.readFile(RECENT_FILE, "utf8");
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    const existing: RecentEntry[] = [];
    for (const item of parsed) {
      if (!item || typeof item.path !== "string") continue;
      try {
        const st = await fsp.stat(item.path);
        if (st.isFile()) {
          existing.push({
            path: item.path,
            name: path.basename(item.path),
            size: st.size,
            ext: path.extname(item.path).toLowerCase(),
            openedAt: Number(item.openedAt) || st.mtimeMs,
          });
        }
      } catch {
        // skip deleted or unmounted files
      }
    }
    return existing.slice(0, MAX_RECENT_FILES);
  } catch {
    return [];
  }
}

async function recordRecentFile(filePath: string, size: number): Promise<void> {
  try {
    const list = await loadRecentFiles();
    const filtered = list.filter((x) => x.path !== filePath);
    filtered.unshift({
      path: filePath,
      name: path.basename(filePath),
      size,
      ext: path.extname(filePath).toLowerCase(),
      openedAt: Date.now(),
    });
    await fsp.writeFile(
      RECENT_FILE,
      JSON.stringify(filtered.slice(0, MAX_RECENT_FILES), null, 2),
      "utf8"
    );
  } catch (err) {
    console.error("[word-viewer] failed to save recent files:", err);
  }
}

async function validateWordFile(rawPath: string): Promise<{
  path: string;
  name: string;
  size: number;
  ext: string;
  mtimeMs: number;
}> {
  const abs = resolveFileInput(rawPath);
  const ext = path.extname(abs).toLowerCase();
  if (!ALLOWED_EXTS.has(ext)) {
    throw new Error(`Unsupported file type "${ext || "(none)"}". Only .docx and .doc files are supported.`);
  }
  const st = await fsp.stat(abs);
  if (!st.isFile()) {
    throw new Error(`Path is not a file: ${abs}`);
  }
  return {
    path: abs,
    name: path.basename(abs),
    size: st.size,
    ext,
    mtimeMs: st.mtimeMs,
  };
}

function isSubPath(parentDir: string, candidatePath: string): boolean {
  const rel = path.relative(path.resolve(parentDir), path.resolve(candidatePath));
  return !!rel && !rel.startsWith("..") && !path.isAbsolute(rel);
}

function sanitizeBaseName(name: string): string {
  const base = path.basename(name, path.extname(name));
  const cleaned = base.replace(/[^\p{L}\p{N}._\- ]+/gu, "_").trim().slice(0, 80);
  return cleaned || "document";
}

async function hashFile(filePath: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const h = crypto.createHash("sha256");
    const stream = fs.createReadStream(filePath);
    stream.on("data", (chunk) => h.update(chunk));
    stream.on("end", () => resolve(h.digest("hex")));
    stream.on("error", reject);
  });
}

async function countPdfPages(pdfPath: string): Promise<number> {
  if (PDFINFO_PATH) {
    try {
      const { stdout } = await execFileAsync(PDFINFO_PATH, [pdfPath], {
        timeout: 10000,
      });
      const m = stdout.match(/^Pages:\s+(\d+)/m);
      if (m) return Math.max(1, parseInt(m[1], 10));
    } catch {
      // fall through
    }
  }
  try {
    const buf = await fsp.readFile(pdfPath);
    const text = buf.toString("latin1");
    const matches = text.match(/\/Type\s*\/Page\b(?!s)/g);
    if (matches && matches.length > 0) return matches.length;
  } catch {
    // ignore
  }
  return 1;
}

async function pruneOldUploads(): Promise<void> {
  try {
    const entries = await fsp.readdir(UPLOAD_DIR);
    const cutoff = Date.now() - 60 * 60 * 1000;
    for (const entry of entries) {
      const full = path.join(UPLOAD_DIR, entry);
      try {
        const st = await fsp.stat(full);
        if (st.mtimeMs < cutoff) {
          await fsp.rm(full, { recursive: true, force: true });
        }
      } catch {
        // ignore
      }
    }
  } catch {
    // ignore
  }
}

async function prunePdfCache(): Promise<void> {
  try {
    const entries = await fsp.readdir(PDF_CACHE_DIR);
    if (entries.length <= MAX_PDF_CACHE_ENTRIES) return;
    const stats = await Promise.all(
      entries.map(async (name) => {
        const full = path.join(PDF_CACHE_DIR, name);
        try {
          const st = await fsp.stat(full);
          return { full, mtimeMs: st.mtimeMs };
        } catch {
          return { full, mtimeMs: 0 };
        }
      })
    );
    stats.sort((a, b) => b.mtimeMs - a.mtimeMs);
    for (const stale of stats.slice(MAX_PDF_CACHE_ENTRIES)) {
      await fsp.rm(stale.full, { recursive: true, force: true });
    }
  } catch {
    // ignore
  }
}

async function convertToPdfCached(
  inputPath: string,
  displayName: string
): Promise<{
  pdfPath: string;
  pdfUri: string;
  pageCount: number;
  cacheHit: boolean;
}> {
  if (!SOFFICE_PATH) {
    throw new Error(
      "LibreOffice (soffice) was not found on this machine. Install LibreOffice to enable PDF fidelity rendering and .doc conversion."
    );
  }
  const sha = await hashFile(inputPath);
  const cacheSubdir = path.join(PDF_CACHE_DIR, sha.slice(0, 24));
  const targetPdf = path.join(cacheSubdir, `${sanitizeBaseName(displayName)}.pdf`);

  try {
    const st = await fsp.stat(targetPdf);
    if (st.isFile() && st.size > 0) {
      const now = new Date();
      await fsp.utimes(cacheSubdir, now, now).catch(() => {});
      const pageCount = await countPdfPages(targetPdf);
      return {
        pdfPath: targetPdf,
        pdfUri: pathToFileURL(targetPdf).href,
        pageCount,
        cacheHit: true,
      };
    }
  } catch {
    // cache miss
  }

  await fsp.mkdir(cacheSubdir, { recursive: true });
  const tmpRunDir = await fsp.mkdtemp(path.join(os.tmpdir(), "ag-word-pdf-"));
  const profileDir = path.join(tmpRunDir, "lo-profile");
  const outDir = path.join(tmpRunDir, "out");
  await fsp.mkdir(profileDir, { recursive: true });
  await fsp.mkdir(outDir, { recursive: true });

  try {
    await execFileAsync(
      SOFFICE_PATH,
      [
        `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
        "--headless",
        "--nologo",
        "--nofirststartwizard",
        "--norestore",
        "--convert-to",
        "pdf",
        "--outdir",
        outDir,
        inputPath,
      ],
      { timeout: 120000, maxBuffer: 10 * 1024 * 1024 }
    );

    const outFiles = (await fsp.readdir(outDir)).filter((f) =>
      f.toLowerCase().endsWith(".pdf")
    );
    if (outFiles.length === 0) {
      throw new Error("LibreOffice finished without producing a PDF file.");
    }
    const producedPdf = path.join(outDir, outFiles[0]);
    await fsp.copyFile(producedPdf, targetPdf);
    const pageCount = await countPdfPages(targetPdf);
    void prunePdfCache();
    return {
      pdfPath: targetPdf,
      pdfUri: pathToFileURL(targetPdf).href,
      pageCount,
      cacheHit: false,
    };
  } finally {
    await fsp.rm(tmpRunDir, { recursive: true, force: true }).catch(() => {});
  }
}

async function renderPdfPageImage(
  pdfPath: string,
  page: number,
  dpi: number
): Promise<{ page: number; mimeType: string; dataBase64: string }> {
  const absPdf = path.resolve(pdfPath);
  if (!isSubPath(PDF_CACHE_DIR, absPdf)) {
    throw new Error("Access denied: PDF path is outside the plugin cache directory.");
  }
  if (!PDFTOPPM_PATH) {
    throw new Error("pdftoppm is not installed. Use 'Open in Built-in PDF Viewer' instead.");
  }
  const cacheDir = path.dirname(absPdf);
  const pngFile = path.join(cacheDir, `page-${page}-r${dpi}.png`);
  const jpgFile = path.join(cacheDir, `page-${page}-r${dpi}.jpg`);

  for (const [candidate, mime] of [
    [pngFile, "image/png"],
    [jpgFile, "image/jpeg"],
  ] as const) {
    try {
      const buf = await fsp.readFile(candidate);
      if (buf.length > 0 && buf.length <= 680000) {
        return { page, mimeType: mime, dataBase64: buf.toString("base64") };
      }
    } catch {
      // miss
    }
  }

  const pngPrefix = path.join(cacheDir, `page-${page}-r${dpi}`);
  await execFileAsync(
    PDFTOPPM_PATH,
    [
      "-png",
      "-r",
      String(dpi),
      "-f",
      String(page),
      "-l",
      String(page),
      "-singlefile",
      absPdf,
      pngPrefix,
    ],
    { timeout: 30000 }
  );

  let pngBuf = await fsp.readFile(pngFile);
  if (pngBuf.length <= 650000) {
    return {
      page,
      mimeType: "image/png",
      dataBase64: pngBuf.toString("base64"),
    };
  }

  // Large rasterized page: re-render as JPEG to stay well below 1 MiB tool-result limit
  await fsp.rm(pngFile, { force: true }).catch(() => {});
  await execFileAsync(
    PDFTOPPM_PATH,
    [
      "-jpeg",
      "-jpegopt",
      "quality=86",
      "-r",
      String(Math.min(dpi, 150)),
      "-f",
      String(page),
      "-l",
      String(page),
      "-singlefile",
      absPdf,
      pngPrefix,
    ],
    { timeout: 30000 }
  );

  const jpgBuf = await fsp.readFile(jpgFile);
  return {
    page,
    mimeType: "image/jpeg",
    dataBase64: jpgBuf.toString("base64"),
  };
}

interface UploadSession {
  dir: string;
  ext: string;
  fileName: string;
  totalChunks: number;
  received: Set<number>;
}

const uploadSessions = new Map<string, UploadSession>();

function getCapabilities() {
  return {
    libreOffice: Boolean(SOFFICE_PATH),
    pdftoppm: Boolean(PDFTOPPM_PATH),
  };
}

const server = new McpServer({
  name: "word-viewer",
  version: "1.0.0",
});

// 1. UI HTML Resource (read fresh on each view open)
registerAppResource(
  server,
  "Word Viewer UI",
  APP_URI,
  {
    description: "Interactive Word (.docx / .doc) side-panel reader for Antigravity.",
    mimeType: RESOURCE_MIME_TYPE,
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const htmlPath =
      process.env.WORD_VIEWER_HTML || path.join(PLUGIN_ROOT, "dist", "viewer.html");
    const html = await fsp.readFile(htmlPath, "utf8");
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: RESOURCE_MIME_TYPE,
          text: html,
          _meta: {
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  }
);

// 2. Host-invoked Custom File Viewer (auto-claims .docx and .doc in side panel)
registerAppTool(
  server,
  "view_word_file",
  {
    title: "Word Viewer",
    description: "Custom file viewer for Microsoft Word (.docx, .doc) files in the side panel.",
    inputSchema: {
      file: z
        .object({
          name: z.string(),
          resourceUri: z.string(),
        })
        .optional(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Word Viewer",
            extensions: [".docx", ".doc"],
          },
        ],
      },
    },
  },
  async (args) => {
    const file = args?.file;
    const name = file?.name || "Word Document";
    return {
      content: [{ type: "text", text: `Opened ${name} in Word Viewer.` }],
      structuredContent: {
        mode: file?.resourceUri ? "file" : "empty",
        file: file || null,
        capabilities: getCapabilities(),
      },
    };
  }
);

// 3. Model-callable & side-panel "+" launcher (supports local files of any size >10 MiB)
registerAppTool(
  server,
  "open_word_reader",
  {
    title: "Word Reader",
    description:
      "Open a local Microsoft Word (.docx or .doc) file in the Antigravity side panel reader. Works for files of any size (including >10 MiB manuscripts with high-resolution figures). Call with no arguments to open the reader picker.",
    inputSchema: {
      path: z
        .string()
        .optional()
        .describe("Optional absolute path (or ~/ path) to a local .docx or .doc file."),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "aux_pane",
            title: "Word Reader",
          },
        ],
      },
    },
  },
  async (args) => {
    const recentFiles = await loadRecentFiles();
    if (!args?.path || !args.path.trim()) {
      return {
        content: [
          {
            type: "text",
            text: "Opened Word Reader in the side panel. Drop a .docx/.doc file or enter a local file path to view.",
          },
        ],
        structuredContent: {
          mode: "empty",
          recentFiles,
          capabilities: getCapabilities(),
        },
      };
    }

    try {
      const info = await validateWordFile(args.path);
      await recordRecentFile(info.path, info.size);
      const updatedRecent = await loadRecentFiles();
      return {
        content: [
          {
            type: "text",
            text: `Opened "${info.name}" (${(info.size / 1024).toFixed(1)} KB) in the Word Reader side panel.`,
          },
        ],
        structuredContent: {
          mode: "local",
          localFile: info,
          recentFiles: updatedRecent,
          capabilities: getCapabilities(),
        },
      };
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `Failed to open Word file: ${message}` }],
        structuredContent: {
          mode: "error",
          error: message,
          recentFiles,
          capabilities: getCapabilities(),
        },
      };
    }
  }
);

// 4. App-only: resolve a local path entered inside the UI
registerAppTool(
  server,
  "resolve_local_file",
  {
    title: "Resolve Local Word File",
    description: "Validate and return metadata for a local .docx/.doc path.",
    inputSchema: {
      path: z.string(),
    },
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async ({ path: rawPath }) => {
    const info = await validateWordFile(rawPath);
    await recordRecentFile(info.path, info.size);
    const recentFiles = await loadRecentFiles();
    return {
      content: [{ type: "text", text: `Resolved ${info.name}` }],
      structuredContent: {
        localFile: info,
        recentFiles,
      },
    };
  }
);

// 4b. App-only: lightweight stat check for live auto-reload (zero disk writes)
registerAppTool(
  server,
  "stat_local_file",
  {
    title: "Stat Local Word File",
    description: "Check size and modification timestamp of a local .docx/.doc file without modifying recent history.",
    inputSchema: {
      path: z.string(),
    },
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async ({ path: rawPath }) => {
    const info = await validateWordFile(rawPath);
    return {
      content: [{ type: "text", text: `Stat ${info.name}` }],
      structuredContent: {
        localFile: info,
      },
    };
  }
);

// 4c. App-only: open the original .docx/.doc file in desktop Microsoft Word for direct editing
registerAppTool(
  server,
  "open_in_word",
  {
    title: "Open in Microsoft Word",
    description: "Open a local .docx/.doc file in desktop Microsoft Word (or default system editor) for direct editing.",
    inputSchema: {
      path: z.string(),
      reveal: z.boolean().optional(),
    },
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async ({ path: rawPath, reveal }) => {
    const info = await validateWordFile(rawPath);
    if (process.platform === "darwin") {
      if (reveal) {
        await execFileAsync("open", ["-R", info.path], { timeout: 10000 });
        return {
          content: [{ type: "text", text: `Revealed ${info.name} in Finder.` }],
          structuredContent: { opened: true, method: "finder", path: info.path },
        };
      }
      try {
        await execFileAsync("open", ["-a", "Microsoft Word", info.path], { timeout: 10000 });
        return {
          content: [{ type: "text", text: `Opened ${info.name} in Microsoft Word.` }],
          structuredContent: { opened: true, method: "Microsoft Word", path: info.path },
        };
      } catch {
        await execFileAsync("open", [info.path], { timeout: 10000 });
        return {
          content: [{ type: "text", text: `Opened ${info.name} in default app.` }],
          structuredContent: { opened: true, method: "default", path: info.path },
        };
      }
    } else if (process.platform === "win32") {
      await execFileAsync("cmd", ["/c", "start", "", info.path], { timeout: 10000 });
    } else {
      await execFileAsync("xdg-open", [info.path], { timeout: 10000 });
    }
    return {
      content: [{ type: "text", text: `Opened ${info.name}.` }],
      structuredContent: { opened: true, method: "default", path: info.path },
    };
  }
);

// 5. App-only: list recent files
registerAppTool(
  server,
  "get_recent_files",
  {
    title: "Get Recent Word Files",
    description: "Return recently opened local Word files.",
    inputSchema: {},
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async () => {
    const recentFiles = await loadRecentFiles();
    return {
      content: [{ type: "text", text: `${recentFiles.length} recent files` }],
      structuredContent: { recentFiles },
    };
  }
);

// 6. App-only: stream chunks of large local .docx/.doc files (bypasses 10 MiB antigravity-file limit)
registerAppTool(
  server,
  "read_local_file_chunk",
  {
    title: "Read Local Word File Chunk",
    description: "Read a binary chunk from a local Word file.",
    inputSchema: {
      path: z.string(),
      offset: z.number().int().min(0),
      length: z.number().int().min(1).max(MAX_CHUNK_BYTES).optional(),
    },
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async ({ path: rawPath, offset, length }) => {
    const info = await validateWordFile(rawPath);
    const chunkLen = Math.min(length ?? MAX_CHUNK_BYTES, MAX_CHUNK_BYTES);
    const remaining = Math.max(0, info.size - offset);
    const toRead = Math.min(chunkLen, remaining);
    let chunkBase64 = "";
    if (toRead > 0) {
      const fh = await fsp.open(info.path, "r");
      try {
        const buf = Buffer.alloc(toRead);
        const res = await fh.read(buf, 0, toRead, offset);
        chunkBase64 = buf.subarray(0, res.bytesRead).toString("base64");
      } finally {
        await fh.close();
      }
    }
    const nextOffset = offset + toRead;
    return {
      content: [{ type: "text", text: `Read ${toRead} bytes` }],
      structuredContent: {
        chunkBase64,
        offset,
        bytesRead: toRead,
        totalSize: info.size,
        eof: nextOffset >= info.size,
      },
    };
  }
);

// 7. App-only: upload chunks from browser memory (for antigravity-file:// -> LibreOffice PDF conversion)
registerAppTool(
  server,
  "upload_temp_chunk",
  {
    title: "Upload Temporary Word Chunk",
    description: "Upload a chunk of an in-memory Word file for LibreOffice PDF conversion.",
    inputSchema: {
      uploadId: z.string().regex(/^[a-zA-Z0-9_-]{6,64}$/),
      chunkIndex: z.number().int().min(0),
      totalChunks: z.number().int().min(1).max(200),
      chunkBase64: z.string(),
      fileName: z.string(),
    },
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async ({ uploadId, chunkIndex, totalChunks, chunkBase64, fileName }) => {
    void pruneOldUploads();
    const ext = path.extname(fileName).toLowerCase();
    if (!ALLOWED_EXTS.has(ext)) {
      throw new Error(`Unsupported file extension: ${ext}`);
    }
    let session = uploadSessions.get(uploadId);
    if (!session) {
      const dir = path.join(UPLOAD_DIR, uploadId);
      await fsp.mkdir(dir, { recursive: true });
      session = {
        dir,
        ext,
        fileName,
        totalChunks,
        received: new Set<number>(),
      };
      uploadSessions.set(uploadId, session);
    }

    const chunkPath = path.join(session.dir, `chunk-${String(chunkIndex).padStart(5, "0")}.bin`);
    await fsp.writeFile(chunkPath, Buffer.from(chunkBase64, "base64"));
    session.received.add(chunkIndex);

    if (session.received.size < session.totalChunks) {
      return {
        content: [{ type: "text", text: `Received chunk ${chunkIndex + 1}/${totalChunks}` }],
        structuredContent: {
          uploadId,
          received: session.received.size,
          totalChunks,
          ready: false,
          tempPath: null,
        },
      };
    }

    const assembledPath = path.join(session.dir, `assembled${session.ext}`);
    const outStream = fs.createWriteStream(assembledPath);
    try {
      for (let i = 0; i < session.totalChunks; i++) {
        const p = path.join(session.dir, `chunk-${String(i).padStart(5, "0")}.bin`);
        const data = await fsp.readFile(p);
        outStream.write(data);
        await fsp.rm(p, { force: true }).catch(() => {});
      }
      await new Promise<void>((resolve, reject) => {
        outStream.end(() => resolve());
        outStream.on("error", reject);
      });
    } catch (err) {
      outStream.destroy();
      throw err;
    }

    uploadSessions.delete(uploadId);
    return {
      content: [{ type: "text", text: `Assembled ${fileName}` }],
      structuredContent: {
        uploadId,
        received: totalChunks,
        totalChunks,
        ready: true,
        tempPath: assembledPath,
      },
    };
  }
);

// 8. App-only: convert Word (.docx or .doc) to cached high-fidelity PDF via LibreOffice
registerAppTool(
  server,
  "convert_word_to_pdf",
  {
    title: "Convert Word to PDF",
    description: "Convert a .docx or .doc document to a cached PDF using LibreOffice.",
    inputSchema: {
      path: z.string().optional(),
      tempPath: z.string().optional(),
      fileName: z.string().optional(),
    },
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async ({ path: localPath, tempPath, fileName }) => {
    let sourcePath: string;
    let displayName: string;

    if (localPath) {
      const info = await validateWordFile(localPath);
      sourcePath = info.path;
      displayName = fileName || info.name;
    } else if (tempPath) {
      const absTemp = path.resolve(tempPath);
      if (!isSubPath(UPLOAD_DIR, absTemp)) {
        throw new Error("Invalid temporary upload path.");
      }
      await fsp.access(absTemp, fs.constants.R_OK);
      sourcePath = absTemp;
      displayName = fileName || path.basename(absTemp);
    } else {
      throw new Error("Either path or tempPath must be provided.");
    }

    const res = await convertToPdfCached(sourcePath, displayName);
    return {
      content: [{ type: "text", text: `Converted ${displayName} to PDF (${res.pageCount} pages).` }],
      structuredContent: res,
    };
  }
);

// 9. App-only: render a single PDF page to PNG/JPEG for in-tab PDF fidelity view
registerAppTool(
  server,
  "render_pdf_page",
  {
    title: "Render PDF Page",
    description: "Render a single page of a cached PDF to PNG/JPEG.",
    inputSchema: {
      pdfPath: z.string(),
      page: z.number().int().min(1),
      dpi: z.number().int().min(72).max(220).optional(),
    },
    _meta: {
      ui: {
        visibility: ["app"],
      },
    },
  },
  async ({ pdfPath, page, dpi }) => {
    const res = await renderPdfPageImage(pdfPath, page, dpi ?? 150);
    return {
      content: [{ type: "text", text: `Rendered page ${page}` }],
      structuredContent: res,
    };
  }
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error(
    `[word-viewer] MCP server running (dataDir=${DATA_DIR}, soffice=${Boolean(SOFFICE_PATH)}, pdftoppm=${Boolean(PDFTOPPM_PATH)})`
  );
}

main().catch((err) => {
  console.error("[word-viewer] Fatal error:", err);
  process.exit(1);
});

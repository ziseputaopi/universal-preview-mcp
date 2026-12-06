import { createHash, randomUUID } from "node:crypto";
import { execFile } from "node:child_process";
import {
  appendFileSync,
  copyFileSync,
  createReadStream,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  readSync,
  readdirSync,
  renameSync,
  rmSync,
  statSync,
  unlinkSync,
  writeFileSync,
  closeSync,
} from "node:fs";
import { homedir, tmpdir } from "node:os";
import { basename, dirname, extname, isAbsolute, join, normalize, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  registerAppResource,
  registerAppTool,
  RESOURCE_MIME_TYPE,
} from "@modelcontextprotocol/ext-apps/server";
import { z } from "zod";

const __dirname = dirname(fileURLToPath(import.meta.url));
const PLUGIN_ROOT = process.env.PLUGIN_ROOT || resolve(__dirname, "..");

function parseCacheDirArg() {
  for (let i = 2; i < process.argv.length; i++) {
    const arg = process.argv[i];
    if (arg.startsWith("--cache-dir=")) {
      return arg.slice("--cache-dir=".length).trim();
    }
    if (arg === "--cache-dir" && process.argv[i + 1]) {
      return process.argv[i + 1].trim();
    }
  }
  return process.env.PLUGIN_DATA || join(tmpdir(), "universal-preview-data");
}

const DATA_DIR = resolve(parseCacheDirArg());
const BLOBS_DIR = join(DATA_DIR, "tab-blobs");
const PDF_CACHE_DIR = join(DATA_DIR, "pdf-cache");
const TMP_UPLOADS_DIR = join(DATA_DIR, "tmp-uploads");
const TMP_WORK_DIR = join(DATA_DIR, "tmp-work");
const TABS_JSON_PATH = join(DATA_DIR, "open-tabs.json");
const VIEWER_HTML_PATH = process.env.UNIVERSAL_PREVIEW_HTML || join(PLUGIN_ROOT, "dist", "viewer.html");
const PDFJS_DIST_DIR = join(PLUGIN_ROOT, "node_modules", "pdfjs-dist");

for (const d of [DATA_DIR, BLOBS_DIR, PDF_CACHE_DIR, TMP_UPLOADS_DIR, TMP_WORK_DIR]) {
  mkdirSync(d, { recursive: true });
}

export const APP_URI = "ui://universal-preview/viewer.html";
export const MAX_CHUNK_BYTES = 512 * 1024; // 512 KiB per chunk

export const CLAIMED_EXTENSIONS = [
  // PDF
  ".pdf",
  // Presentations
  ".ppt", ".pptx", ".odp", ".ppsx", ".dps",
  // Word / Rich Text
  ".doc", ".docx", ".odt", ".rtf", ".wps",
  // Spreadsheets / Tabular
  ".xls", ".xlsx", ".ods", ".csv", ".tsv", ".et",
  // Web / Vector
  ".html", ".htm", ".xhtml", ".svg",
  // Ebook / Archive
  ".epub", ".zip",
  // Audio / Video
  ".mp3", ".wav", ".ogg", ".flac", ".m4a", ".aac", ".mp4", ".webm", ".mov",
  // Fonts
  ".ttf", ".otf", ".woff", ".woff2",
];

const OFFICE_SLIDE_OR_DOC_EXTS = new Set([
  ".ppt", ".pptx", ".odp", ".ppsx", ".dps",
  ".doc", ".docx", ".odt", ".rtf", ".wps",
]);
const SPREADSHEET_EXTS = new Set([
  ".xls", ".xlsx", ".ods", ".csv", ".tsv", ".et",
]);
const AUDIO_EXTS = new Set([".mp3", ".wav", ".ogg", ".flac", ".m4a", ".aac"]);
const VIDEO_EXTS = new Set([".mp4", ".webm", ".mov"]);
const FONT_EXTS = new Set([".ttf", ".otf", ".woff", ".woff2"]);
const IMAGE_EXTS = new Set([".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".ico"]);
const CODE_OR_TEXT_EXTS = new Set([
  ".md", ".markdown", ".txt", ".log", ".json", ".jsonc", ".jsonl",
  ".yaml", ".yml", ".toml", ".ini", ".cfg", ".conf", ".xml",
  ".js", ".mjs", ".cjs", ".ts", ".tsx", ".jsx", ".py", ".java",
  ".c", ".cpp", ".h", ".hpp", ".cs", ".go", ".rs", ".rb", ".php",
  ".sh", ".ps1", ".bat", ".cmd", ".sql", ".css", ".scss", ".less", ".vue",
]);

const MIME_BY_EXT = {
  ".pdf": "application/pdf",
  ".svg": "image/svg+xml",
  ".html": "text/html",
  ".htm": "text/html",
  ".xhtml": "application/xhtml+xml",
  ".mp3": "audio/mpeg",
  ".wav": "audio/wav",
  ".ogg": "audio/ogg",
  ".flac": "audio/flac",
  ".m4a": "audio/mp4",
  ".aac": "audio/aac",
  ".mp4": "video/mp4",
  ".webm": "video/webm",
  ".mov": "video/quicktime",
  ".ttf": "font/ttf",
  ".otf": "font/otf",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".png": "image/png",
  ".jpg": "image/jpeg",
  ".jpeg": "image/jpeg",
  ".gif": "image/gif",
  ".webp": "image/webp",
  ".zip": "application/zip",
  ".epub": "application/epub+zip",
};

function classifyFileKind(ext) {
  const e = (ext || "").toLowerCase();
  if (e === ".pdf") return "pdf";
  if (OFFICE_SLIDE_OR_DOC_EXTS.has(e)) return "office";
  if (SPREADSHEET_EXTS.has(e)) return "spreadsheet";
  if (e === ".html" || e === ".htm" || e === ".xhtml") return "html";
  if (e === ".svg") return "svg";
  if (e === ".epub") return "epub";
  if (e === ".zip") return "zip";
  if (AUDIO_EXTS.has(e)) return "audio";
  if (VIDEO_EXTS.has(e)) return "video";
  if (FONT_EXTS.has(e)) return "font";
  if (IMAGE_EXTS.has(e)) return "image";
  if (e === ".md" || e === ".markdown") return "markdown";
  if (CODE_OR_TEXT_EXTS.has(e)) return "text";
  return "binary";
}

function normalizeLocalPath(raw) {
  if (!raw || typeof raw !== "string") return "";
  let s = raw.trim().replace(/^["']|["']$/g, "");
  if (s.startsWith("file:///")) {
    try {
      s = decodeURIComponent(s.slice(8));
    } catch {
      s = s.slice(8);
    }
  } else if (s.startsWith("file://")) {
    try {
      s = decodeURIComponent(s.slice(7));
    } catch {
      s = s.slice(7);
    }
  }
  if (process.platform === "win32") {
    s = s.replace(/\//g, "\\");
  }
  return normalize(s);
}

async function computeFileSha256(filePath) {
  const st = statSync(filePath);
  // For huge files (>150 MiB), hash first 4 MiB + last 4 MiB + size + mtime so 500 MiB videos register instantaneously
  if (st.size > 150 * 1024 * 1024) {
    const h = createHash("sha256");
    h.update(`large:${st.size}:${Math.floor(st.mtimeMs)}:`);
    const fd = openSync(filePath, "r");
    try {
      const buf = Buffer.alloc(4 * 1024 * 1024);
      const n1 = readSync(fd, buf, 0, buf.length, 0);
      h.update(buf.subarray(0, n1));
      const n2 = readSync(fd, buf, 0, buf.length, Math.max(0, st.size - buf.length));
      h.update(buf.subarray(0, n2));
    } finally {
      closeSync(fd);
    }
    return h.digest("hex");
  }
  return new Promise((resolvePromise, rejectPromise) => {
    const h = createHash("sha256");
    const stream = createReadStream(filePath);
    stream.on("data", (chunk) => h.update(chunk));
    stream.on("error", rejectPromise);
    stream.on("end", () => resolvePromise(h.digest("hex")));
  });
}

function findSofficeExecutable() {
  const home = homedir();
  const candidates = [
    process.env.SOFFICE_BIN,
    "C:\\Program Files\\LibreOffice\\program\\soffice.com",
    "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
    join(home, ".local", "programs", "LibreOffice", "program", "soffice.com"),
    join(home, ".local", "programs", "LibreOffice", "program", "soffice.exe"),
    join(home, ".local", "programs", "LibreOffice", "LibreOffice", "program", "soffice.com"),
    join(home, ".local", "programs", "LibreOffice", "LibreOffice", "program", "soffice.exe"),
    "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.com",
    "/usr/bin/soffice",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
  ].filter(Boolean);
  for (const c of candidates) {
    if (existsSync(c)) return c;
  }
  return "soffice";
}

function findEdgeExecutable() {
  const candidates = [
    process.env.MSEDGE_BIN,
    "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe",
    "C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe",
    "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe",
  ].filter(Boolean);
  for (const c of candidates) {
    if (existsSync(c)) return c;
  }
  return null;
}

const inFlightConversions = new Map();

async function convertWithLibreOffice(inputPath, ext, sha256) {
  // Fast path: if an up-to-date exact sibling .pdf already exists right next to .pptx/.docx, reuse it instantaneously!
  const safeExtCheck = (ext || extname(inputPath) || "").toLowerCase();
  if (safeExtCheck === ".pptx" || safeExtCheck === ".ppt" || safeExtCheck === ".docx" || safeExtCheck === ".doc") {
    const baseNoExt = inputPath.slice(0, inputPath.length - extname(inputPath).length);
    const siblingPdf = `${baseNoExt}.pdf`;
    try {
      if (existsSync(siblingPdf)) {
        const stSrc = statSync(inputPath);
        const stPdf = statSync(siblingPdf);
        if (stPdf.isFile() && stPdf.size > 500 && stPdf.mtimeMs + 10000 >= stSrc.mtimeMs) {
          return siblingPdf;
        }
      }
    } catch {}
  }

  const cachedPdf = join(PDF_CACHE_DIR, `${sha256}_lo.pdf`);
  if (existsSync(cachedPdf) && statSync(cachedPdf).size > 100) {
    return cachedPdf;
  }
  const lockKey = `lo:${sha256}`;
  if (inFlightConversions.has(lockKey)) {
    return inFlightConversions.get(lockKey);
  }

  const job = (async () => {
    const runId = randomUUID().slice(0, 12);
    const workDir = join(TMP_WORK_DIR, `lo-${runId}`);
    const profileDir = join(workDir, "profile");
    const outDir = join(workDir, "out");
    mkdirSync(profileDir, { recursive: true });
    mkdirSync(outDir, { recursive: true });

    const safeExt = (ext || extname(inputPath) || ".bin").toLowerCase();
    const asciiInput = join(workDir, `input${safeExt}`);
    copyFileSync(inputPath, asciiInput);

    const soffice = findSofficeExecutable();
    const userInstallArg = `-env:UserInstallation=${pathToFileURL(profileDir).href}`;
    const args = [
      "--headless",
      "--norestore",
      "--nolockcheck",
      "--nodefault",
      "--nofirststartwizard",
      userInstallArg,
      "--convert-to",
      "pdf",
      "--outdir",
      outDir,
      asciiInput,
    ];

    try {
      await new Promise((res, rej) => {
        execFile(
          soffice,
          args,
          { timeout: 120_000, windowsHide: true, maxBuffer: 8 * 1024 * 1024 },
          (err, stdout, stderr) => {
            if (err) {
              rej(new Error(`LibreOffice 转换失败: ${stderr || stdout || err.message}`));
            } else {
              res();
            }
          },
        );
      });

      const expectedPdf = join(outDir, "input.pdf");
      if (!existsSync(expectedPdf) || statSync(expectedPdf).size === 0) {
        const anyPdf = readdirSync(outDir).find((f) => f.toLowerCase().endsWith(".pdf"));
        if (!anyPdf) {
          throw new Error("LibreOffice 未生成输出 PDF 文件");
        }
        copyFileSync(join(outDir, anyPdf), cachedPdf);
      } else {
        copyFileSync(expectedPdf, cachedPdf);
      }
      return cachedPdf;
    } finally {
      setTimeout(() => {
        try {
          rmSync(workDir, { recursive: true, force: true, maxRetries: 6, retryDelay: 300 });
        } catch {}
      }, 1200).unref();
      inFlightConversions.delete(lockKey);
    }
  })();

  inFlightConversions.set(lockKey, job);
  return job;
}

async function convertHtmlWithEdge(inputPath, sha256) {
  const cachedPdf = join(PDF_CACHE_DIR, `${sha256}_edge.pdf`);
  if (existsSync(cachedPdf) && statSync(cachedPdf).size > 100) {
    return cachedPdf;
  }
  const edgeBin = findEdgeExecutable();
  if (!edgeBin) {
    throw new Error("未检测到本机 Microsoft Edge (msedge.exe)");
  }

  const lockKey = `edge:${sha256}`;
  if (inFlightConversions.has(lockKey)) {
    return inFlightConversions.get(lockKey);
  }

  const job = (async () => {
    const runId = randomUUID().slice(0, 12);
    const workDir = join(TMP_WORK_DIR, `edge-${runId}`);
    const profileDir = join(workDir, "edge-profile");
    mkdirSync(profileDir, { recursive: true });
    const tempPdf = join(workDir, "rendered.pdf");
    const targetUrl = pathToFileURL(inputPath).href;

    const args = [
      "--headless=new",
      "--disable-gpu",
      "--no-first-run",
      "--no-default-browser-check",
      "--allow-file-access-from-files",
      `--user-data-dir=${profileDir}`,
      "--no-pdf-header-footer",
      `--print-to-pdf=${tempPdf}`,
      targetUrl,
    ];

    try {
      await new Promise((res, rej) => {
        execFile(
          edgeBin,
          args,
          { timeout: 60_000, windowsHide: true, maxBuffer: 8 * 1024 * 1024 },
          (err, stdout, stderr) => {
            if (existsSync(tempPdf) && statSync(tempPdf).size > 100) {
              res();
            } else {
              rej(new Error(`Edge 无头渲染失败: ${stderr || stdout || err?.message || "未产出 PDF"}`));
            }
          },
        );
      });
      copyFileSync(tempPdf, cachedPdf);
      return cachedPdf;
    } finally {
      setTimeout(() => {
        try {
          rmSync(workDir, { recursive: true, force: true, maxRetries: 6, retryDelay: 300 });
        } catch {}
      }, 1200).unref();
      inFlightConversions.delete(lockKey);
    }
  })();

  inFlightConversions.set(lockKey, job);
  return job;
}

function loadTabsState() {
  try {
    if (existsSync(TABS_JSON_PATH)) {
      const parsed = JSON.parse(readFileSync(TABS_JSON_PATH, "utf-8"));
      if (parsed && Array.isArray(parsed.tabs)) {
        return {
          tabs: parsed.tabs,
          activeTabId: parsed.activeTabId || (parsed.tabs[0]?.id ?? null),
          lastDir: parsed.lastDir || "",
        };
      }
    }
  } catch {}
  return { tabs: [], activeTabId: null, lastDir: "" };
}

function saveTabsState(state) {
  const tmp = `${TABS_JSON_PATH}.${process.pid}.tmp`;
  writeFileSync(tmp, JSON.stringify(state, null, 2), "utf-8");
  renameSync(tmp, TABS_JSON_PATH);
}

function resolveTabBackingPath(tab) {
  if (tab.localPath && existsSync(tab.localPath)) {
    return tab.localPath;
  }
  if (tab.blobFile) {
    const bp = join(BLOBS_DIR, tab.blobFile);
    if (existsSync(bp)) return bp;
  }
  return null;
}

function pruneMissingTabs(state) {
  let dirty = false;
  const kept = [];
  for (const t of state.tabs) {
    const backing = resolveTabBackingPath(t);
    if (backing) {
      try {
        const st = statSync(backing);
        t.size = st.size;
        t.mtimeMs = Math.round(st.mtimeMs);
      } catch {}
      kept.push(t);
    } else {
      dirty = true;
    }
  }
  state.tabs = kept;
  if (state.activeTabId && !kept.some((t) => t.id === state.activeTabId)) {
    state.activeTabId = kept.length ? kept[kept.length - 1].id : null;
    dirty = true;
  }
  if (dirty) saveTabsState(state);
  return state;
}

function publicTabSummary(tab) {
  return {
    id: tab.id,
    name: tab.name,
    ext: tab.ext,
    kind: tab.kind,
    size: tab.size,
    mtimeMs: tab.mtimeMs,
    sha256: tab.sha256,
    localPath: tab.localPath || null,
    fileUri: tab.localPath ? pathToFileURL(tab.localPath).href : null,
    updatedAt: tab.updatedAt,
  };
}

async function upsertLocalPathTab(rawPath) {
  const norm = normalizeLocalPath(rawPath);
  if (!norm || !isAbsolute(norm) || !existsSync(norm)) {
    throw new Error(`文件不存在: ${rawPath}`);
  }
  const st = statSync(norm);
  if (!st.isFile()) {
    throw new Error(`路径不是文件: ${norm}`);
  }
  const sha256 = await computeFileSha256(norm);
  const name = basename(norm);
  const ext = extname(name).toLowerCase();
  const kind = classifyFileKind(ext);
  const state = pruneMissingTabs(loadTabsState());

  const normKey = process.platform === "win32" ? norm.toLowerCase() : norm;
  let existing = state.tabs.find(
    (t) => t.localPath && (process.platform === "win32" ? t.localPath.toLowerCase() : t.localPath) === normKey,
  );

  if (existing) {
    existing.name = name;
    existing.ext = ext;
    existing.kind = kind;
    existing.size = st.size;
    existing.mtimeMs = Math.round(st.mtimeMs);
    existing.sha256 = sha256;
    existing.updatedAt = Date.now();
  } else {
    existing = {
      id: `tab_${randomUUID().slice(0, 10)}`,
      name,
      ext,
      kind,
      size: st.size,
      mtimeMs: Math.round(st.mtimeMs),
      sha256,
      localPath: norm,
      blobFile: null,
      updatedAt: Date.now(),
    };
    state.tabs.push(existing);
  }
  state.activeTabId = existing.id;
  state.lastDir = dirname(norm);
  saveTabsState(state);
  return { tab: existing, state };
}

function cleanupUnreferencedBlobs(state) {
  const used = new Set(state.tabs.map((t) => t.blobFile).filter(Boolean));
  try {
    for (const f of readdirSync(BLOBS_DIR)) {
      if (!used.has(f)) {
        try {
          unlinkSync(join(BLOBS_DIR, f));
        } catch {}
      }
    }
  } catch {}
}

function readSliceBase64(filePath, offset, length) {
  const st = statSync(filePath);
  const totalBytes = st.size;
  const safeOffset = Math.max(0, Math.min(totalBytes, offset));
  const safeLen = Math.max(0, Math.min(MAX_CHUNK_BYTES, length, totalBytes - safeOffset));
  if (safeLen === 0) {
    return { totalBytes, offset: safeOffset, chunkBytes: 0, eof: true, chunkBase64: "" };
  }
  const buf = Buffer.allocUnsafe(safeLen);
  const fd = openSync(filePath, "r");
  let bytesRead = 0;
  try {
    bytesRead = readSync(fd, buf, 0, safeLen, safeOffset);
  } finally {
    closeSync(fd);
  }
  const slice = buf.subarray(0, bytesRead);
  const eof = safeOffset + bytesRead >= totalBytes;
  return {
    totalBytes,
    offset: safeOffset,
    chunkBytes: bytesRead,
    eof,
    chunkBase64: slice.toString("base64"),
  };
}

function listWindowsDrives() {
  if (process.platform !== "win32") return ["/"];
  const drives = [];
  for (let code = 67; code <= 90; code++) {
    const d = `${String.fromCharCode(code)}:\\`;
    try {
      if (existsSync(d)) drives.push(d);
    } catch {}
  }
  return drives;
}

const server = new McpServer({
  name: "universal-preview",
  version: "1.0.0",
});

// UI Resource (shared by preview_file and open_preview_panel)
registerAppResource(
  server,
  "Universal File Preview UI",
  APP_URI,
  {
    mimeType: RESOURCE_MIME_TYPE,
    description: "Self-contained multi-tab universal document & media previewer",
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const html = readFileSync(VIEWER_HTML_PATH, "utf-8");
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
  },
);

function findBestLocalFile(fileName, resourceUri = "") {
  if (!fileName && !resourceUri) return null;
  // 1. Check if resourceUri encodes a Windows path directly
  if (resourceUri) {
    try {
      const dec = decodeURIComponent(resourceUri);
      const m = /([A-Za-z]:[\\/][^\s"'<>?#|]+)/.exec(dec);
      if (m) {
        const cand = normalizeLocalPath(m[1]);
        if (existsSync(cand) && statSync(cand).isFile()) return cand;
      }
    } catch {}
  }

  const targetName = basename(fileName || "").trim();
  if (!targetName) return null;
  const targetLow = targetName.normalize("NFC").toLowerCase();

  // 2. Check already-known tabs first
  try {
    const state = loadTabsState();
    for (const t of state.tabs || []) {
      if (t.localPath && basename(t.localPath).normalize("NFC").toLowerCase() === targetLow && existsSync(t.localPath)) {
        return t.localPath;
      }
    }
  } catch {}

  // 3. Fast bounded walk across configured roots & standard user directories
  const home = homedir();
  const envRoots = (process.env.UNIVERSAL_PREVIEW_ROOTS || "")
    .split(process.platform === "win32" ? ";" : ":")
    .map((s) => s.trim())
    .filter(Boolean);
  const roots = [
    ...envRoots,
    process.cwd(),
    join(home, "Documents"),
    join(home, "Desktop"),
    join(home, "Downloads"),
  ];
  const skipDirs = new Set([
    ".git", "node_modules", ".venvs", "__pycache__", ".system_generated",
    "pets", "avatars", "wallpapers", "AppData", "$RECYCLE.BIN", "System Volume Information",
  ]);

  let bestPath = null;
  let bestMtime = -1;

  const walk = (dir, depth, maxDepth) => {
    if (depth > maxDepth || !existsSync(dir)) return;
    let ents;
    try {
      ents = readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const e of ents) {
      if (e.isFile()) {
        if (e.name.normalize("NFC").toLowerCase() === targetLow) {
          const fp = join(dir, e.name);
          try {
            const mt = statSync(fp).mtimeMs;
            if (mt > bestMtime) {
              bestMtime = mt;
              bestPath = fp;
            }
          } catch {}
        }
      } else if (e.isDirectory() && depth < maxDepth && !e.name.startsWith(".") && !skipDirs.has(e.name)) {
        walk(join(dir, e.name), depth + 1, maxDepth);
      }
    }
  };

  for (const r of roots) {
    walk(r, 0, 3);
    if (bestPath) return bestPath;
  }
  return bestPath;
}

// Entrypoint 1: Custom File Viewer (`file` entrypoint - hidden from model by Antigravity App)
registerAppTool(
  server,
  "preview_file",
  {
    title: "Universal File Preview",
    description: "Preview Office documents, PDFs, spreadsheets, HTML, SVG, EPUB, ZIP, media, and fonts in a persistent multi-tab viewer.",
    inputSchema: {
      file: z
        .object({
          name: z.string(),
          resourceUri: z.string(),
        })
        .optional(),
      path: z.string().optional(),
    },
    _meta: {
      ui: { resourceUri: APP_URI },
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Universal File Preview",
            extensions: CLAIMED_EXTENSIONS,
          },
        ],
      },
    },
  },
  async (args) => {
    if (args?.path) {
      const { tab, state } = await upsertLocalPathTab(args.path);
      return {
        content: [{ type: "text", text: `Opened ${tab.name} in Universal File Preview (${tab.kind}).` }],
        structuredContent: {
          mode: "local_path",
          activeTabId: tab.id,
          tab: publicTabSummary(tab),
          tabs: state.tabs.map(publicTabSummary),
          initialDir: state.lastDir || process.cwd(),
        },
      };
    }

    const fileObj = args?.file || null;
    if (fileObj) {
      const resolvedLocal = findBestLocalFile(fileObj.name, fileObj.resourceUri);
      if (resolvedLocal) {
        const { tab, state } = await upsertLocalPathTab(resolvedLocal);
        return {
          content: [
            {
              type: "text",
              text: `Opened local file ${tab.name} (${(tab.size / (1024 * 1024)).toFixed(2)} MiB) directly from disk.`,
            },
          ],
          structuredContent: {
            mode: "local_path",
            activeTabId: tab.id,
            tab: publicTabSummary(tab),
            tabs: state.tabs.map(publicTabSummary),
            initialDir: dirname(resolvedLocal),
          },
        };
      }
    }

    const state = pruneMissingTabs(loadTabsState());
    return {
      content: [
        {
          type: "text",
          text: fileObj
            ? `Opening ${fileObj.name} in Universal File Preview.`
            : "Opened Universal File Preview.",
        },
      ],
      structuredContent: {
        mode: fileObj ? "host_file" : "panel",
        file: fileObj,
        activeTabId: state.activeTabId,
        tabs: state.tabs.map(publicTabSummary),
        initialDir: state.lastDir || process.cwd(),
      },
    };
  },
);

// Entrypoint 2: Side Panel (`aux_pane`) + Sidebar Full-Page (`global`) + Model-callable tool
registerAppTool(
  server,
  "open_preview_panel",
  {
    title: "Universal File Preview",
    description:
      "Open the multi-tab Universal File Preview panel to inspect any local file (including >10 MiB PDFs, PPTX/DOCX/XLSX, HTML, media, Markdown, JSON, or code) or browse workspace directories.",
    inputSchema: {
      path: z
        .string()
        .optional()
        .describe("Optional absolute file or directory path to open immediately."),
      directory: z
        .string()
        .optional()
        .describe("Optional directory path to browse in the file explorer sidebar."),
    },
    _meta: {
      ui: { resourceUri: APP_URI },
      "com.google.antigravity/ui": {
        entrypoints: [
          { type: "aux_pane", title: "Universal File Preview" },
          { type: "global", title: "Universal File Preview" },
        ],
      },
    },
  },
  async (args) => {
    const rawTarget = args?.path || args?.directory || "";
    if (rawTarget) {
      const norm = normalizeLocalPath(rawTarget);
      if (existsSync(norm)) {
        const st = statSync(norm);
        if (st.isFile()) {
          const { tab, state } = await upsertLocalPathTab(norm);
          return {
            content: [
              {
                type: "text",
                text: `Opened ${tab.name} (${(tab.size / 1024).toFixed(1)} KiB) in Universal File Preview.`,
              },
            ],
            structuredContent: {
              mode: "panel",
              activeTabId: tab.id,
              tab: publicTabSummary(tab),
              tabs: state.tabs.map(publicTabSummary),
              initialDir: dirname(norm),
            },
          };
        }
        if (st.isDirectory()) {
          const state = pruneMissingTabs(loadTabsState());
          state.lastDir = norm;
          saveTabsState(state);
          return {
            content: [{ type: "text", text: `Browsing directory ${norm} in Universal File Preview.` }],
            structuredContent: {
              mode: "panel",
              activeTabId: state.activeTabId,
              tabs: state.tabs.map(publicTabSummary),
              initialDir: norm,
            },
          };
        }
      }
    }

    const state = pruneMissingTabs(loadTabsState());
    const initialDir = state.lastDir && existsSync(state.lastDir) ? state.lastDir : process.cwd();
    return {
      content: [
        {
          type: "text",
          text: `Opened Universal File Preview (${state.tabs.length} persisted tab(s)).`,
        },
      ],
      structuredContent: {
        mode: "panel",
        activeTabId: state.activeTabId,
        tabs: state.tabs.map(publicTabSummary),
        initialDir,
      },
    };
  },
);

// App-only Tool 1: Upsert a tab (either via chunked Base64 upload from antigravity-file:// or via localPath)
registerAppTool(
  server,
  "app_upsert_tab",
  {
    title: "Upsert Preview Tab",
    description: "App-only: save/update a tab via chunked upload or local filesystem path.",
    inputSchema: {
      localPath: z.string().optional(),
      uploadId: z.string().optional(),
      name: z.string().optional(),
      chunkIndex: z.number().int().min(0).optional(),
      totalChunks: z.number().int().min(1).optional(),
      chunkBase64: z.string().optional(),
    },
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args) => {
    if (args.localPath) {
      const { tab, state } = await upsertLocalPathTab(args.localPath);
      return {
        content: [{ type: "text", text: "ok" }],
        structuredContent: {
          done: true,
          tab: publicTabSummary(tab),
          activeTabId: state.activeTabId,
          tabs: state.tabs.map(publicTabSummary),
        },
      };
    }

    const fileName = basename(args.name || "untitled.bin");
    const uploadId = (args.uploadId || "up_default").replace(/[^a-zA-Z0-9_-]/g, "");
    const chunkIndex = args.chunkIndex ?? 0;
    const totalChunks = args.totalChunks ?? 1;
    const partPath = join(TMP_UPLOADS_DIR, `${uploadId}.part`);
    const buf = args.chunkBase64 ? Buffer.from(args.chunkBase64, "base64") : Buffer.alloc(0);

    if (chunkIndex === 0) {
      writeFileSync(partPath, buf);
    } else {
      appendFileSync(partPath, buf);
    }

    if (chunkIndex + 1 < totalChunks) {
      return {
        content: [{ type: "text", text: "chunk_ok" }],
        structuredContent: {
          done: false,
          chunkIndex,
          totalChunks,
        },
      };
    }

    const sha256 = await computeFileSha256(partPath);
    const ext = extname(fileName).toLowerCase();
    const kind = classifyFileKind(ext);
    const blobFile = `${sha256}${ext || ".bin"}`;
    const finalBlobPath = join(BLOBS_DIR, blobFile);

    if (!existsSync(finalBlobPath)) {
      renameSync(partPath, finalBlobPath);
    } else {
      try {
        unlinkSync(partPath);
      } catch {}
    }

    const st = statSync(finalBlobPath);
    const state = pruneMissingTabs(loadTabsState());
    let existing = state.tabs.find(
      (t) =>
        (t.sha256 === sha256 && t.name === fileName) ||
        (!t.localPath && t.name === fileName),
    );

    if (existing) {
      existing.ext = ext;
      existing.kind = kind;
      existing.size = st.size;
      existing.mtimeMs = Math.round(st.mtimeMs);
      existing.sha256 = sha256;
      if (!existing.localPath) {
        existing.blobFile = blobFile;
      }
      existing.updatedAt = Date.now();
    } else {
      existing = {
        id: `tab_${randomUUID().slice(0, 10)}`,
        name: fileName,
        ext,
        kind,
        size: st.size,
        mtimeMs: Math.round(st.mtimeMs),
        sha256,
        localPath: null,
        blobFile,
        updatedAt: Date.now(),
      };
      state.tabs.push(existing);
    }

    state.activeTabId = existing.id;
    cleanupUnreferencedBlobs(state);
    saveTabsState(state);

    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: {
        done: true,
        tab: publicTabSummary(existing),
        activeTabId: state.activeTabId,
        tabs: state.tabs.map(publicTabSummary),
      },
    };
  },
);

// App-only Tool 2: Get persisted tabs (and optionally update activeTabId)
registerAppTool(
  server,
  "app_get_tabs",
  {
    title: "Get Persisted Preview Tabs",
    description: "App-only: retrieve all open persisted tabs and active tab ID.",
    inputSchema: {
      activeTabId: z.string().optional(),
    },
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args) => {
    const state = pruneMissingTabs(loadTabsState());
    if (args?.activeTabId && state.tabs.some((t) => t.id === args.activeTabId)) {
      state.activeTabId = args.activeTabId;
      saveTabsState(state);
    }
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: {
        activeTabId: state.activeTabId,
        tabs: state.tabs.map(publicTabSummary),
        lastDir: state.lastDir || process.cwd(),
      },
    };
  },
);

// App-only Tool 3: Close a tab (or close others / all)
registerAppTool(
  server,
  "app_close_tab",
  {
    title: "Close Preview Tab",
    description: "App-only: close one or all persisted preview tabs.",
    inputSchema: {
      tabId: z.string().optional(),
      closeAll: z.boolean().optional(),
    },
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args) => {
    const state = pruneMissingTabs(loadTabsState());
    if (args?.closeAll) {
      state.tabs = [];
      state.activeTabId = null;
    } else if (args?.tabId) {
      const idx = state.tabs.findIndex((t) => t.id === args.tabId);
      if (idx !== -1) {
        state.tabs.splice(idx, 1);
        if (state.activeTabId === args.tabId) {
          const nextIdx = Math.min(idx, state.tabs.length - 1);
          state.activeTabId = nextIdx >= 0 ? state.tabs[nextIdx].id : null;
        }
      }
    }
    cleanupUnreferencedBlobs(state);
    saveTabsState(state);
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: {
        activeTabId: state.activeTabId,
        tabs: state.tabs.map(publicTabSummary),
      },
    };
  },
);

// App-only Tool 4: Read cached/converted/raw file in 512 KiB chunks
registerAppTool(
  server,
  "app_read_cache_chunk",
  {
    title: "Read Preview Cache Chunk",
    description: "App-only: convert if needed (LibreOffice / Edge) and read 512 KiB chunks.",
    inputSchema: {
      tabId: z.string(),
      target: z.enum(["raw", "libreoffice_pdf", "edge_pdf"]).optional(),
      offset: z.number().int().min(0).optional(),
      length: z.number().int().min(1).max(MAX_CHUNK_BYTES).optional(),
    },
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args) => {
    const state = pruneMissingTabs(loadTabsState());
    const tab = state.tabs.find((t) => t.id === args.tabId);
    if (!tab) {
      throw new Error(`标签页不存在或已被移除: ${args.tabId}`);
    }
    const backingPath = resolveTabBackingPath(tab);
    if (!backingPath) {
      throw new Error(`源文件已不存在: ${tab.name}`);
    }

    const target = args.target || "raw";
    const offset = args.offset ?? 0;
    const length = Math.min(MAX_CHUNK_BYTES, args.length ?? MAX_CHUNK_BYTES);

    let targetFile = backingPath;
    let mimeType = MIME_BY_EXT[tab.ext] || "application/octet-stream";

    if (target === "libreoffice_pdf") {
      targetFile = await convertWithLibreOffice(backingPath, tab.ext, tab.sha256);
      mimeType = "application/pdf";
    } else if (target === "edge_pdf") {
      targetFile = await convertHtmlWithEdge(backingPath, tab.sha256);
      mimeType = "application/pdf";
    }

    const slice = readSliceBase64(targetFile, offset, length);
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: {
        tabId: tab.id,
        target,
        mimeType,
        ...slice,
      },
    };
  },
);

// App-only Tool 5: Read offline pdfjs-dist CMap and standard_fonts assets
registerAppTool(
  server,
  "app_read_pdf_asset",
  {
    title: "Read Offline PDF.js Asset",
    description: "App-only: read bundled pdfjs-dist cmaps and standard_fonts for CJK PDF rendering.",
    inputSchema: {
      assetType: z.enum(["cmap", "standard_font"]),
      name: z.string(),
    },
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args) => {
    const cleanName = basename(args.name || "");
    if (!cleanName) {
      return {
        content: [{ type: "text", text: "missing" }],
        structuredContent: { found: false },
      };
    }

    const subDir = args.assetType === "cmap" ? "cmaps" : "standard_fonts";
    const folder = join(PDFJS_DIST_DIR, subDir);
    const candidates =
      args.assetType === "cmap"
        ? [
            cleanName,
            cleanName.endsWith(".bcmap") ? cleanName : `${cleanName}.bcmap`,
            cleanName.replace(/\.bcmap$/i, ""),
          ]
        : [cleanName];

    for (const cand of candidates) {
      const full = join(folder, cand);
      if (existsSync(full) && statSync(full).isFile()) {
        const buf = readFileSync(full);
        return {
          content: [{ type: "text", text: "ok" }],
          structuredContent: {
            found: true,
            name: cand,
            isCompressed: cand.toLowerCase().endsWith(".bcmap"),
            dataBase64: buf.toString("base64"),
          },
        };
      }
    }

    return {
      content: [{ type: "text", text: "not_found" }],
      structuredContent: { found: false, name: cleanName },
    };
  },
);

// App-only Tool 6: Directory browser for side panel / global view
registerAppTool(
  server,
  "app_list_dir",
  {
    title: "List Local Directory",
    description: "App-only: list directory entries for the side-panel file browser.",
    inputSchema: {
      dirPath: z.string().optional(),
    },
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args) => {
    const drives = listWindowsDrives();
    const raw = (args?.dirPath || "").trim();
    const targetDir = raw ? normalizeLocalPath(raw) : process.cwd();

    if (!existsSync(targetDir) || !statSync(targetDir).isDirectory()) {
      throw new Error(`目录不存在或无法访问: ${targetDir}`);
    }

    const parentDir = dirname(targetDir) !== targetDir ? dirname(targetDir) : "";
    const dirents = readdirSync(targetDir, { withFileTypes: true });
    const entries = [];

    for (const d of dirents) {
      if (d.name === "$RECYCLE.BIN" || d.name === "System Volume Information") continue;
      const fp = join(targetDir, d.name);
      try {
        const isDir = d.isDirectory();
        const isFile = d.isFile();
        if (!isDir && !isFile) continue;
        const st = statSync(fp);
        const ext = isFile ? extname(d.name).toLowerCase() : "";
        entries.push({
          name: d.name,
          path: fp,
          isDir,
          size: isFile ? st.size : 0,
          mtimeMs: Math.round(st.mtimeMs),
          ext,
          kind: isDir ? "dir" : classifyFileKind(ext),
        });
      } catch {}
    }

    entries.sort((a, b) => {
      if (a.isDir !== b.isDir) return a.isDir ? -1 : 1;
      return a.name.localeCompare(b.name, "zh-CN", { numeric: true });
    });

    const state = loadTabsState();
    state.lastDir = targetDir;
    saveTabsState(state);

    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: {
        currentDir: targetDir,
        parentDir,
        drives,
        entries: entries.slice(0, 500),
      },
    };
  },
);

// App-only Tool 7: Open in WPS/default app or Reveal in Explorer (brought to front)
registerAppTool(
  server,
  "app_open_native",
  {
    title: "Open or Reveal Local File",
    description: "App-only: open file in native desktop app or reveal and bring Explorer to front.",
    inputSchema: {
      tabId: z.string(),
      mode: z.enum(["open", "reveal"]).optional(),
    },
    _meta: {
      ui: { visibility: ["app"] },
    },
  },
  async (args) => {
    const state = pruneMissingTabs(loadTabsState());
    const tab = state.tabs.find((t) => t.id === args.tabId);
    if (!tab) throw new Error("标签页不存在");
    const backingPath = resolveTabBackingPath(tab);
    if (!backingPath) throw new Error("源文件不存在");

    const mode = args.mode || "open";
    const childEnv = { ...process.env };
    delete childEnv.ELECTRON_RUN_AS_NODE;

    await new Promise((res, rej) => {
      let cmd, cmdArgs;
      if (process.platform === "win32") {
        if (mode === "reveal") {
          cmd = "explorer.exe";
          cmdArgs = [`/select,${backingPath}`];
        } else {
          cmd = "cmd.exe";
          cmdArgs = ["/c", "start", "", backingPath];
        }
      } else if (process.platform === "darwin") {
        cmd = "open";
        cmdArgs = mode === "reveal" ? ["-R", backingPath] : [backingPath];
      } else {
        cmd = "xdg-open";
        cmdArgs = [mode === "reveal" ? dirname(backingPath) : backingPath];
      }
      execFile(
        cmd,
        cmdArgs,
        { timeout: 12000, windowsHide: true, env: childEnv },
        (err, stdout, stderr) => {
          // explorer.exe often exits with code 1 even when it succeeds
          if (err && !(process.platform === "win32" && mode === "reveal")) {
            rej(new Error((stderr || err.message).trim()));
          } else {
            res(stdout);
          }
        },
      );
    });
    return {
      content: [{ type: "text", text: "ok" }],
      structuredContent: { ok: true, mode, path: backingPath },
    };
  },
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error("[universal-preview] Fatal error:", err);
  process.exit(1);
});

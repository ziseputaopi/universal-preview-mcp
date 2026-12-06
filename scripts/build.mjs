import { copyFileSync, mkdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import * as esbuild from "esbuild";

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(__dirname, "..");
const DIST = join(ROOT, "dist");
mkdirSync(DIST, { recursive: true });

// 1. Copy / validate server.mjs into dist/server.mjs (keeps node_modules external so Node resolves @modelcontextprotocol/sdk cleanly)
copyFileSync(join(ROOT, "src", "server.mjs"), join(DIST, "server.mjs"));

// 2. Bundle viewer.js (including pdfjs-dist + pdf.worker.mjs, xlsx, jszip, docx-preview, marked, @modelcontextprotocol/ext-apps)
const bundleResult = await esbuild.build({
  entryPoints: [join(ROOT, "src", "viewer.js")],
  bundle: true,
  write: false,
  format: "esm",
  platform: "browser",
  target: ["es2022"],
  minify: true,
  legalComments: "none",
  define: {
    "process.env.NODE_ENV": '"production"',
  },
});

const jsCode = bundleResult.outputFiles[0].text;
const cssCode = readFileSync(join(ROOT, "src", "viewer.css"), "utf-8");
const template = readFileSync(join(ROOT, "src", "template.html"), "utf-8");

// Safely escape closing </script> or </style> tags inside inline bundle
const safeJs = jsCode.replace(/<\/script>/gi, "<\\/script>");
const safeCss = cssCode.replace(/<\/style>/gi, "<\\/style>");

const finalHtml = template
  .replace("/*__INLINE_CSS__*/", () => safeCss)
  .replace("/*__INLINE_JS__*/", () => safeJs);

const viewerHtmlPath = join(DIST, "viewer.html");
writeFileSync(viewerHtmlPath, finalHtml, "utf-8");

const sizeBytes = statSync(viewerHtmlPath).size;
const sizeMiB = (sizeBytes / (1024 * 1024)).toFixed(2);
console.log(`[build] dist/viewer.html = ${sizeBytes} bytes (${sizeMiB} MiB)`);
if (sizeBytes >= 10 * 1024 * 1024) {
  throw new Error(`dist/viewer.html exceeds 10 MiB limit (${sizeMiB} MiB)!`);
}
console.log("[build] dist/server.mjs copied OK");

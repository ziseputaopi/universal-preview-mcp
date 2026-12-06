import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import * as pdfjsWorker from "pdfjs-dist/build/pdf.worker.mjs";
import * as pdfjsLib from "pdfjs-dist/build/pdf.mjs";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { renderAsync as renderDocxAsync } from "docx-preview";
import { marked } from "marked";
import { z } from "zod";

// Force main-thread fake worker so default CSP (`default-src 'none'`) never blocks Worker creation
globalThis.pdfjsWorker = pdfjsWorker;

const CHUNK_SIZE = 512 * 1024; // 512 KiB

const $ = (id) => document.getElementById(id);

function esc(str) {
  return String(str ?? "").replace(
    /[&<>"']/g,
    (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]),
  );
}

function fmtSize(bytes) {
  const n = Number(bytes || 0);
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KiB`;
  return `${(n / (1024 * 1024)).toFixed(2)} MiB`;
}

function base64ToUint8(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function uint8ToBase64(u8) {
  const step = 0x8000;
  const parts = [];
  for (let i = 0; i < u8.length; i += step) {
    parts.push(String.fromCharCode.apply(null, u8.subarray(i, i + step)));
  }
  return btoa(parts.join(""));
}

function showToast(msg) {
  const el = $("toast");
  el.textContent = msg;
  el.classList.add("show");
  clearTimeout(showToast._t);
  showToast._t = setTimeout(() => el.classList.remove("show"), 2200);
}

async function copyText(txt) {
  try {
    await navigator.clipboard.writeText(txt);
    showToast("已复制到剪贴板");
  } catch {
    const ta = document.createElement("textarea");
    ta.value = txt;
    document.body.appendChild(ta);
    ta.select();
    document.execCommand("copy");
    ta.remove();
    showToast("已复制到剪贴板");
  }
}

const app = new App({ name: "Universal File Preview", version: "1.0.0" }, {});

// Offline CMap & StandardFont caches + pdf.js custom factories
const cmapMemCache = new Map();
const stdFontMemCache = new Map();

class McpCMapReaderFactory {
  constructor({ baseUrl = null, isCompressed = true } = {}) {
    this.baseUrl = baseUrl;
    this.isCompressed = isCompressed;
  }
  async fetch({ name }) {
    if (!name) throw new Error("CMap name required");
    if (cmapMemCache.has(name)) {
      return cmapMemCache.get(name);
    }
    const res = await app.callServerTool({
      name: "app_read_pdf_asset",
      arguments: { assetType: "cmap", name },
    });
    const sc = res?.structuredContent;
    if (!sc?.found || !sc.dataBase64) {
      throw new Error(`CMap not found: ${name}`);
    }
    const entry = {
      cMapData: base64ToUint8(sc.dataBase64),
      isCompressed: Boolean(sc.isCompressed),
    };
    cmapMemCache.set(name, entry);
    return entry;
  }
}

class McpStandardFontDataFactory {
  constructor({ baseUrl = null } = {}) {
    this.baseUrl = baseUrl;
  }
  async fetch({ filename }) {
    if (!filename) throw new Error("Standard font filename required");
    if (stdFontMemCache.has(filename)) {
      return stdFontMemCache.get(filename).slice();
    }
    const res = await app.callServerTool({
      name: "app_read_pdf_asset",
      arguments: { assetType: "standard_font", name: filename },
    });
    const sc = res?.structuredContent;
    if (!sc?.found || !sc.dataBase64) {
      throw new Error(`Standard font not found: ${filename}`);
    }
    const bytes = base64ToUint8(sc.dataBase64);
    stdFontMemCache.set(filename, bytes);
    return bytes.slice();
  }
}

// Application State
const state = {
  connected: false,
  tabs: [],
  activeTabId: null,
  tabSubModes: new Map(), // tabId -> subMode string
  tabPdfScale: new Map(), // tabId -> { mode: 'fit' | 'custom', scale: number }
  byteCache: new Map(),   // `${sha256}:${target}` -> Uint8Array
  blobUrls: new Map(),    // tabId -> Set<string>
  pdfObserver: null,
  activePdfDoc: null,
  renderToken: 0,
  currentDir: "",
  parentDir: "",
  pendingToolInput: null,
  pendingToolResult: null,
};

function registerBlobUrl(tabId, url) {
  if (!state.blobUrls.has(tabId)) {
    state.blobUrls.set(tabId, new Set());
  }
  state.blobUrls.get(tabId).add(url);
  return url;
}

function revokeTabBlobUrls(tabId) {
  const urls = state.blobUrls.get(tabId);
  if (urls) {
    for (const u of urls) {
      try {
        URL.revokeObjectURL(u);
      } catch {}
    }
    state.blobUrls.delete(tabId);
  }
}

function syncThemeFromContext(ctx) {
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    document.documentElement.dataset.theme = ctx.theme === "dark" ? "dark" : "light";
  }
  if (ctx.styles?.variables) {
    applyHostStyleVariables(ctx.styles.variables);
  }
}

function badgeLabel(tab) {
  const ext = (tab.ext || "").replace(/^\./, "").toUpperCase();
  return ext.slice(0, 5) || tab.kind.toUpperCase().slice(0, 4);
}

function renderTabBar() {
  const bar = $("tabBar");
  const spacer = bar.querySelector(".tabbar-spacer");
  bar.querySelectorAll(".tab-item").forEach((el) => el.remove());

  for (const tab of state.tabs) {
    const item = document.createElement("div");
    item.className = `tab-item${tab.id === state.activeTabId ? " active" : ""}`;
    item.dataset.tabId = tab.id;
    item.title = tab.localPath ? `${tab.name}\n${tab.localPath}` : tab.name;
    item.innerHTML = `
      <span class="tab-badge">${esc(badgeLabel(tab))}</span>
      <span class="tab-title">${esc(tab.name)}</span>
      <button class="tab-close" data-close-id="${esc(tab.id)}" title="关闭此标签页（中键亦可关闭）">×</button>
    `;
    item.addEventListener("click", (e) => {
      if (e.target.closest("[data-close-id]")) return;
      activateTab(tab.id);
    });
    item.addEventListener("auxclick", (e) => {
      if (e.button === 1) {
        e.preventDefault();
        closeTab(tab.id);
      }
    });
    item.querySelector("[data-close-id]").addEventListener("click", (e) => {
      e.stopPropagation();
      closeTab(tab.id);
    });
    bar.insertBefore(item, spacer);
  }
}

async function activateTab(tabId) {
  if (!tabId) return;
  state.activeTabId = tabId;
  renderTabBar();
  app
    .callServerTool({ name: "app_get_tabs", arguments: { activeTabId: tabId } })
    .catch(() => {});
  await renderActiveTab();
}

async function closeTab(tabId) {
  revokeTabBlobUrls(tabId);
  try {
    const res = await app.callServerTool({
      name: "app_close_tab",
      arguments: { tabId },
    });
    const sc = res?.structuredContent;
    if (sc) {
      state.tabs = sc.tabs || [];
      state.activeTabId = sc.activeTabId || null;
    }
  } catch (err) {
    showToast(`关闭失败: ${err.message}`);
  }
  renderTabBar();
  await renderActiveTab();
}

function setLoadingState(title, pct = null, subtitle = "") {
  const vp = $("viewport");
  const barHtml =
    pct !== null
      ? `<div class="progress-track"><div class="progress-fill" style="width:${Math.max(4, Math.min(100, pct))}%"></div></div>`
      : "";
  vp.innerHTML = `
    <div class="center-state">
      <div style="font-weight:600;color:var(--up-ink)">${esc(title)}</div>
      ${barHtml}
      ${subtitle ? `<div style="font-size:12px;color:var(--up-ink-muted)">${esc(subtitle)}</div>` : ""}
    </div>
  `;
}

async function fetchTabBytes(tab, target = "raw", token) {
  const cacheKey = `${tab.sha256}:${target}`;
  if (state.byteCache.has(cacheKey)) {
    return state.byteCache.get(cacheKey);
  }

  const labelMap = {
    raw: `正在读取 ${tab.name}...`,
    libreoffice_pdf: `正在通过 LibreOffice 无头转换高保真排版：${tab.name}...`,
    edge_pdf: `正在通过 Microsoft Edge 无头渲染完整网页：${tab.name}...`,
  };
  setLoadingState(labelMap[target] || `正在加载 ${tab.name}...`, 8, "首次转换完成后自动写入 SHA-256 缓存");

  const firstRes = await app.callServerTool({
    name: "app_read_cache_chunk",
    arguments: { tabId: tab.id, target, offset: 0, length: CHUNK_SIZE },
  });
  if (firstRes?.isError) {
    const errTxt = firstRes.content?.[0]?.text || "读取失败";
    throw new Error(errTxt);
  }
  const first = firstRes.structuredContent;
  const totalBytes = first.totalBytes || 0;
  const out = new Uint8Array(totalBytes);
  if (first.chunkBase64) {
    out.set(base64ToUint8(first.chunkBase64), 0);
  }

  let offset = first.chunkBytes || 0;
  while (offset < totalBytes) {
    if (token !== state.renderToken) throw new Error("__ABORTED__");
    // Up to 3 chunks concurrently (strictly < 4 concurrent calls limit)
    const batchOffsets = [];
    for (let k = 0; k < 3 && offset < totalBytes; k++) {
      batchOffsets.push(offset);
      offset += CHUNK_SIZE;
    }
    const results = await Promise.all(
      batchOffsets.map((off) =>
        app.callServerTool({
          name: "app_read_cache_chunk",
          arguments: { tabId: tab.id, target, offset: off, length: CHUNK_SIZE },
        }),
      ),
    );
    for (const r of results) {
      if (r?.isError) throw new Error(r.content?.[0]?.text || "分片读取失败");
      const sc = r.structuredContent;
      if (sc?.chunkBase64) {
        out.set(base64ToUint8(sc.chunkBase64), sc.offset);
      }
    }
    const pct = Math.round((Math.min(offset, totalBytes) / Math.max(1, totalBytes)) * 100);
    setLoadingState(`正在传输 ${tab.name}...`, pct, `${fmtSize(Math.min(offset, totalBytes))} / ${fmtSize(totalBytes)}`);
  }

  // Keep up to ~120 MiB in client RAM LRU so tab switching is instantaneous
  if (out.byteLength <= 60 * 1024 * 1024) {
    if (state.byteCache.size > 8) {
      const oldestKey = state.byteCache.keys().next().value;
      state.byteCache.delete(oldestKey);
    }
    state.byteCache.set(cacheKey, out);
  }
  return out;
}

function cleanupPdfState() {
  if (state.pdfObserver) {
    state.pdfObserver.disconnect();
    state.pdfObserver = null;
  }
  if (state.activePdfDoc) {
    try {
      state.activePdfDoc.destroy();
    } catch {}
    state.activePdfDoc = null;
  }
}

async function renderPdfBytes(tab, pdfBytes, token, extraModeButtonsHtml = "", bindExtraButtons = null) {
  cleanupPdfState();
  const loadingTask = pdfjsLib.getDocument({
    data: pdfBytes.slice(),
    cMapUrl: "mcp://cmaps/",
    cMapPacked: true,
    standardFontDataUrl: "mcp://standard_fonts/",
    useWorkerFetch: false,
    isEvalSupported: false,
    isOffscreenCanvasSupported: false,
    CMapReaderFactory: McpCMapReaderFactory,
    StandardFontDataFactory: McpStandardFontDataFactory,
  });

  const pdfDoc = await loadingTask.promise;
  if (token !== state.renderToken) {
    pdfDoc.destroy();
    return;
  }
  state.activePdfDoc = pdfDoc;
  const numPages = pdfDoc.numPages;

  const firstPage = await pdfDoc.getPage(1);
  const unscaledVp = firstPage.getViewport({ scale: 1 });

  const vp = $("viewport");
  const availWidth = Math.max(320, vp.clientWidth - 40);
  const fitScale = Math.max(0.45, Math.min(2.4, availWidth / Math.max(1, unscaledVp.width)));

  const savedScale = state.tabPdfScale.get(tab.id) || { mode: "fit", scale: fitScale };
  let curScale = savedScale.mode === "fit" ? fitScale : savedScale.scale;
  let currentPage = 1;

  const updateControls = () => {
    const modeBox = $("modeControls");
    modeBox.innerHTML = `
      ${extraModeButtonsHtml}
      <button class="btn" id="pdfPrevBtn" title="上一页">◀</button>
      <input class="input-sm" id="pdfPageInput" value="${currentPage}" style="width:46px;text-align:center" />
      <span style="font-size:12px;color:var(--up-ink-muted)">/ ${numPages}</span>
      <button class="btn" id="pdfNextBtn" title="下一页">▶</button>
      <button class="btn" id="pdfZoomOutBtn" title="缩小">−</button>
      <span id="pdfZoomLabel" style="font-size:12px;min-width:42px;text-align:center">${Math.round(curScale * 100)}%</span>
      <button class="btn" id="pdfZoomInBtn" title="放大">+</button>
      <button class="btn${savedScale.mode === "fit" ? " active" : ""}" id="pdfFitBtn" title="适应侧栏宽度">适应宽度</button>
    `;

    if (bindExtraButtons) bindExtraButtons(modeBox);

    const jumpTo = (p) => {
      const target = Math.max(1, Math.min(numPages, Number(p) || 1));
      const slot = vp.querySelector(`.pdf-page-slot[data-page="${target}"]`);
      if (slot) slot.scrollIntoView({ behavior: "smooth", block: "start" });
    };

    $("pdfPrevBtn").onclick = () => jumpTo(currentPage - 1);
    $("pdfNextBtn").onclick = () => jumpTo(currentPage + 1);
    $("pdfPageInput").onchange = (e) => jumpTo(e.target.value);
    $("pdfZoomOutBtn").onclick = () => {
      const next = Math.max(0.4, Math.round((curScale - 0.15) * 100) / 100);
      state.tabPdfScale.set(tab.id, { mode: "custom", scale: next });
      renderPdfBytes(tab, pdfBytes, token, extraModeButtonsHtml, bindExtraButtons);
    };
    $("pdfZoomInBtn").onclick = () => {
      const next = Math.min(3.0, Math.round((curScale + 0.15) * 100) / 100);
      state.tabPdfScale.set(tab.id, { mode: "custom", scale: next });
      renderPdfBytes(tab, pdfBytes, token, extraModeButtonsHtml, bindExtraButtons);
    };
    $("pdfFitBtn").onclick = () => {
      state.tabPdfScale.set(tab.id, { mode: "fit", scale: fitScale });
      renderPdfBytes(tab, pdfBytes, token, extraModeButtonsHtml, bindExtraButtons);
    };
  };

  updateControls();

  const container = document.createElement("div");
  container.className = "pdf-container";

  const estW = Math.round(unscaledVp.width * curScale);
  const estH = Math.round(unscaledVp.height * curScale);

  const renderSlotPage = async (slot) => {
    if (slot.dataset.rendered || slot.dataset.rendering) return;
    slot.dataset.rendering = "1";
    const pageNo = Number(slot.dataset.page);
    try {
      const page = await pdfDoc.getPage(pageNo);
      if (token !== state.renderToken) return;
      const pageVp = page.getViewport({ scale: curScale });
      const dpr = Math.min(2.25, window.devicePixelRatio || 1);
      const canvas = document.createElement("canvas");
      canvas.width = Math.floor(pageVp.width * dpr);
      canvas.height = Math.floor(pageVp.height * dpr);
      canvas.style.width = `${Math.floor(pageVp.width)}px`;
      canvas.style.height = `${Math.floor(pageVp.height)}px`;

      const ctx2d = canvas.getContext("2d", { alpha: false });
      ctx2d.scale(dpr, dpr);
      await page.render({ canvasContext: ctx2d, viewport: pageVp }).promise;
      if (token !== state.renderToken) return;

      slot.style.width = `${Math.floor(pageVp.width)}px`;
      slot.style.minHeight = "";
      slot.innerHTML = "";
      slot.appendChild(canvas);
      const badge = document.createElement("span");
      badge.className = "pdf-page-badge";
      badge.textContent = `${pageNo} / ${numPages}`;
      slot.appendChild(badge);
      slot.dataset.rendered = "1";
    } catch (err) {
      slot.innerHTML = `<div style="padding:20px;color:var(--up-danger);font-size:12px">第 ${pageNo} 页渲染失败：${esc(err.message)}</div>`;
    } finally {
      delete slot.dataset.rendering;
    }
  };

  state.pdfObserver = new IntersectionObserver(
    (entries) => {
      for (const ent of entries) {
        if (!ent.isIntersecting) continue;
        const slot = ent.target;
        const p = Number(slot.dataset.page);
        currentPage = p;
        const inp = $("pdfPageInput");
        if (inp && document.activeElement !== inp) inp.value = String(p);
        renderSlotPage(slot);
        const nextSlot = container.querySelector(`.pdf-page-slot[data-page="${p + 1}"]`);
        if (nextSlot) renderSlotPage(nextSlot);
      }
    },
    { root: vp, rootMargin: "420px 0px" },
  );

  for (let p = 1; p <= numPages; p++) {
    const slot = document.createElement("div");
    slot.className = "pdf-page-slot";
    slot.dataset.page = String(p);
    slot.style.width = `${estW}px`;
    slot.style.minHeight = `${estH}px`;
    slot.innerHTML = `<span style="color:#94a3b8;font-size:12px">第 ${p} 页加载中...</span><span class="pdf-page-badge">${p} / ${numPages}</span>`;
    container.appendChild(slot);
    state.pdfObserver.observe(slot);
  }

  vp.innerHTML = "";
  vp.appendChild(container);
}

async function renderOfficeTab(tab, token) {
  const isDocx = tab.ext === ".docx";
  const subMode = state.tabSubModes.get(tab.id) || "lo_pdf";

  const extraHtml = isDocx
    ? `
      <button class="btn${subMode === "lo_pdf" ? " active" : ""}" data-sub="lo_pdf">LibreOffice 高保真版</button>
      <button class="btn${subMode === "docx_js" ? " active" : ""}" data-sub="docx_js">docx-preview 视图</button>
    `
    : "";

  const bindExtra = isDocx
    ? (root) => {
        root.querySelectorAll("[data-sub]").forEach((btn) => {
          btn.onclick = () => {
            state.tabSubModes.set(tab.id, btn.dataset.sub);
            renderActiveTab();
          };
        });
      }
    : null;

  if (isDocx && subMode === "docx_js") {
    $("modeControls").innerHTML = extraHtml;
    if (bindExtra) bindExtra($("modeControls"));
    const rawBytes = await fetchTabBytes(tab, "raw", token);
    if (token !== state.renderToken) return;
    const vp = $("viewport");
    vp.innerHTML = `<div class="docx-host" id="docxHost"></div>`;
    await renderDocxAsync(rawBytes.buffer, $("docxHost"), undefined, {
      inWrapper: true,
      ignoreWidth: false,
      breakPages: true,
    });
    return;
  }

  try {
    const pdfBytes = await fetchTabBytes(tab, "libreoffice_pdf", token);
    if (token !== state.renderToken) return;
    await renderPdfBytes(tab, pdfBytes, token, extraHtml, bindExtra);
  } catch (err) {
    if (err.message === "__ABORTED__") return;
    if (isDocx) {
      showToast("LibreOffice 转换异常，已自动切至 docx-preview 兜底渲染");
      state.tabSubModes.set(tab.id, "docx_js");
      await renderOfficeTab(tab, token);
      return;
    }
    throw err;
  }
}

async function renderSpreadsheetTab(tab, token) {
  const defaultSub = tab.ext === ".et" ? "lo_pdf" : "sheetjs";
  const subMode = state.tabSubModes.get(tab.id) || defaultSub;

  const modeButtonsHtml = `
    <button class="btn${subMode === "sheetjs" ? " active" : ""}" data-sub="sheetjs">交互表格 (SheetJS)</button>
    <button class="btn${subMode === "lo_pdf" ? " active" : ""}" data-sub="lo_pdf">LibreOffice 打印版</button>
  `;
  const bindButtons = (root) => {
    root.querySelectorAll("[data-sub]").forEach((btn) => {
      btn.onclick = () => {
        state.tabSubModes.set(tab.id, btn.dataset.sub);
        renderActiveTab();
      };
    });
  };

  if (subMode === "lo_pdf") {
    const pdfBytes = await fetchTabBytes(tab, "libreoffice_pdf", token);
    if (token !== state.renderToken) return;
    await renderPdfBytes(tab, pdfBytes, token, modeButtonsHtml, bindButtons);
    return;
  }

  $("modeControls").innerHTML = modeButtonsHtml;
  bindButtons($("modeControls"));

  const rawBytes = await fetchTabBytes(tab, "raw", token);
  if (token !== state.renderToken) return;

  let workbook;
  if (tab.ext === ".csv" || tab.ext === ".tsv") {
    const text = new TextDecoder("utf-8").decode(rawBytes);
    workbook = XLSX.read(text, { type: "string", FS: tab.ext === ".tsv" ? "\t" : "," });
  } else {
    workbook = XLSX.read(rawBytes, { type: "array" });
  }

  const sheetNames = workbook.SheetNames || [];
  if (!sheetNames.length) {
    $("viewport").innerHTML = `<div class="center-state">工作簿中没有任何工作表</div>`;
    return;
  }

  let activeSheetIdx = 0;
  let filterKw = "";

  const vp = $("viewport");
  vp.innerHTML = `
    <div class="sheet-container">
      <div class="sheet-bar">
        <div id="sheetTabsWrap" style="display:flex;gap:4px;flex-wrap:wrap;flex:1"></div>
        <input class="input-sm" id="sheetFilterInput" placeholder="输入关键词实时筛选行..." style="width:200px" />
        <span id="sheetCountInfo" style="font-size:11.5px;color:var(--up-ink-muted)"></span>
      </div>
      <div class="sheet-table-wrap" id="sheetTableWrap"></div>
    </div>
  `;

  const renderGrid = () => {
    const shName = sheetNames[activeSheetIdx];
    const ws = workbook.Sheets[shName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });

    $("sheetTabsWrap").innerHTML = sheetNames
      .map(
        (n, idx) =>
          `<button class="btn${idx === activeSheetIdx ? " active" : ""}" data-sidx="${idx}">${esc(n)}</button>`,
      )
      .join("");
    $("sheetTabsWrap").querySelectorAll("[data-sidx]").forEach((b) => {
      b.onclick = () => {
        activeSheetIdx = Number(b.dataset.sidx);
        renderGrid();
      };
    });

    if (!rows.length) {
      $("sheetCountInfo").textContent = "0 行";
      $("sheetTableWrap").innerHTML = `<div class="center-state">当前工作表为空</div>`;
      return;
    }

    const headerRow = rows[0];
    const bodyRows = rows.slice(1);
    const kw = filterKw.trim().toLowerCase();
    const matched = kw
      ? bodyRows.filter((r) => r.some((cell) => String(cell ?? "").toLowerCase().includes(kw)))
      : bodyRows;

    const capped = matched.slice(0, 1500);
    $("sheetCountInfo").textContent = kw
      ? `匹配 ${matched.length} / ${bodyRows.length} 行`
      : `共 ${bodyRows.length} 行 · ${headerRow.length} 列`;

    const colCount = Math.max(
      headerRow.length,
      ...capped.slice(0, 50).map((r) => r.length),
    );

    let html = `<table class="data-grid"><thead><tr><th>#</th>`;
    for (let c = 0; c < colCount; c++) {
      html += `<th>${esc(headerRow[c] ?? XLSX.utils.encode_col(c))}</th>`;
    }
    html += `</tr></thead><tbody>`;
    for (let rIdx = 0; rIdx < capped.length; rIdx++) {
      const r = capped[rIdx];
      html += `<tr><td style="color:var(--up-ink-muted)">${rIdx + 1}</td>`;
      for (let c = 0; c < colCount; c++) {
        const v = r[c] ?? "";
        html += `<td title="${esc(v)}">${esc(v)}</td>`;
      }
      html += `</tr>`;
    }
    html += `</tbody></table>`;
    $("sheetTableWrap").innerHTML = html;
  };

  $("sheetFilterInput").addEventListener("input", (e) => {
    filterKw = e.target.value || "";
    renderGrid();
  });

  renderGrid();
}

async function renderHtmlTab(tab, token) {
  const subMode = state.tabSubModes.get(tab.id) || "shadow_light";

  const bindControls = (rawText) => {
    const modeBox = $("modeControls");
    const isShadow = subMode === "shadow_light" || subMode === "shadow_dark";
    modeBox.innerHTML = `
      <button class="btn${isShadow ? " active" : ""}" id="htmlModeShadow">静态即时预览</button>
      ${
        isShadow
          ? `<button class="btn" id="htmlBgToggle">${subMode === "shadow_dark" ? "☀️ 切亮底" : "🌙 切暗底"}</button>`
          : ""
      }
      <button class="btn${subMode === "edge_pdf" ? " active" : ""}" id="htmlModeEdge">Edge 完整渲染</button>
      <button class="btn${subMode === "source" ? " active" : ""}" id="htmlModeSrc">源码</button>
      ${subMode === "source" ? `<button class="btn" id="htmlCopySrc">📋 复制源码</button>` : ""}
    `;
    $("htmlModeShadow").onclick = () => {
      state.tabSubModes.set(tab.id, "shadow_light");
      renderActiveTab();
    };
    if ($("htmlBgToggle")) {
      $("htmlBgToggle").onclick = () => {
        state.tabSubModes.set(tab.id, subMode === "shadow_dark" ? "shadow_light" : "shadow_dark");
        renderActiveTab();
      };
    }
    $("htmlModeEdge").onclick = () => {
      state.tabSubModes.set(tab.id, "edge_pdf");
      renderActiveTab();
    };
    $("htmlModeSrc").onclick = () => {
      state.tabSubModes.set(tab.id, "source");
      renderActiveTab();
    };
    if ($("htmlCopySrc") && rawText !== null) {
      $("htmlCopySrc").onclick = () => copyText(rawText);
    }
  };

  if (subMode === "edge_pdf") {
    const extraHtml = `
      <button class="btn" data-hmode="shadow_light">静态即时预览</button>
      <button class="btn active" data-hmode="edge_pdf">Edge 完整渲染</button>
      <button class="btn" data-hmode="source">源码</button>
    `;
    const bindExtra = (root) => {
      root.querySelectorAll("[data-hmode]").forEach((b) => {
        b.onclick = () => {
          state.tabSubModes.set(tab.id, b.dataset.hmode);
          renderActiveTab();
        };
      });
    };
    const pdfBytes = await fetchTabBytes(tab, "edge_pdf", token);
    if (token !== state.renderToken) return;
    await renderPdfBytes(tab, pdfBytes, token, extraHtml, bindExtra);
    return;
  }

  const rawBytes = await fetchTabBytes(tab, "raw", token);
  if (token !== state.renderToken) return;
  const htmlText = new TextDecoder("utf-8").decode(rawBytes);
  bindControls(htmlText);

  const vp = $("viewport");
  if (subMode === "source") {
    vp.innerHTML = `<pre class="source-view">${esc(htmlText)}</pre>`;
    return;
  }

  vp.innerHTML = `
    <div class="html-stage">
      <div class="html-card ${subMode === "shadow_dark" ? "bg-dark" : "bg-light"}" id="shadowHost"></div>
    </div>
  `;
  const host = $("shadowHost");
  const shadow = host.attachShadow({ mode: "open" });

  // Parse HTML safely for static Shadow DOM preview (strip executable <script> tags; Edge mode executes full JS)
  const doc = new DOMParser().parseFromString(htmlText, "text/html");
  doc.querySelectorAll("script").forEach((s) => s.remove());
  const styles = Array.from(doc.querySelectorAll("style"))
    .map((s) => s.outerHTML)
    .join("\n");
  shadow.innerHTML = `${styles}<div class="up-shadow-body">${doc.body ? doc.body.innerHTML : htmlText}</div>`;
}

async function renderSvgTab(tab, token) {
  const subMode = state.tabSubModes.get(tab.id) || "preview";
  const rawBytes = await fetchTabBytes(tab, "raw", token);
  if (token !== state.renderToken) return;
  const svgText = new TextDecoder("utf-8").decode(rawBytes);

  let zoom = 100;
  let checker = true;

  const updateToolbar = () => {
    $("modeControls").innerHTML = `
      <button class="btn${subMode === "preview" ? " active" : ""}" id="svgBtnPrev">图形预览</button>
      <button class="btn${subMode === "source" ? " active" : ""}" id="svgBtnSrc">SVG 源码</button>
      ${
        subMode === "preview"
          ? `
            <button class="btn${checker ? " active" : ""}" id="svgBtnChecker">棋盘格底纹</button>
            <button class="btn" id="svgZoomOut">−</button>
            <span id="svgZoomVal" style="font-size:12px">${zoom}%</span>
            <button class="btn" id="svgZoomIn">+</button>
          `
          : `<button class="btn" id="svgBtnCopy">📋 复制源码</button>`
      }
    `;
    $("svgBtnPrev").onclick = () => {
      state.tabSubModes.set(tab.id, "preview");
      renderActiveTab();
    };
    $("svgBtnSrc").onclick = () => {
      state.tabSubModes.set(tab.id, "source");
      renderActiveTab();
    };
    if ($("svgBtnCopy")) $("svgBtnCopy").onclick = () => copyText(svgText);
    if ($("svgBtnChecker")) {
      $("svgBtnChecker").onclick = () => {
        checker = !checker;
        $("svgStageBox")?.classList.toggle("checkerboard", checker);
        updateToolbar();
      };
    }
    if ($("svgZoomOut")) {
      $("svgZoomOut").onclick = () => {
        zoom = Math.max(20, zoom - 20);
        if ($("svgImgEl")) $("svgImgEl").style.transform = `scale(${zoom / 100})`;
        $("svgZoomVal").textContent = `${zoom}%`;
      };
    }
    if ($("svgZoomIn")) {
      $("svgZoomIn").onclick = () => {
        zoom = Math.min(400, zoom + 20);
        if ($("svgImgEl")) $("svgImgEl").style.transform = `scale(${zoom / 100})`;
        $("svgZoomVal").textContent = `${zoom}%`;
      };
    }
  };

  updateToolbar();
  const vp = $("viewport");
  if (subMode === "source") {
    vp.innerHTML = `<pre class="source-view">${esc(svgText)}</pre>`;
    return;
  }

  const blobUrl = registerBlobUrl(
    tab.id,
    URL.createObjectURL(new Blob([rawBytes], { type: "image/svg+xml" })),
  );
  vp.innerHTML = `
    <div id="svgStageBox" class="media-stage checkerboard" style="overflow:auto">
      <img id="svgImgEl" src="${esc(blobUrl)}" alt="${esc(tab.name)}" style="max-width:90%;max-height:82vh;transform-origin:center center;transition:transform 120ms ease" />
    </div>
  `;
}

async function renderZipOrEpubTab(tab, token) {
  $("modeControls").innerHTML = "";
  const rawBytes = await fetchTabBytes(tab, "raw", token);
  if (token !== state.renderToken) return;

  const zip = await JSZip.loadAsync(rawBytes);
  const vp = $("viewport");

  if (tab.kind === "epub") {
    // Parse EPUB container -> OPF -> spine chapters
    let opfPath = "";
    const containerFile = zip.file("META-INF/container.xml");
    if (containerFile) {
      const xml = await containerFile.async("string");
      const doc = new DOMParser().parseFromString(xml, "application/xml");
      opfPath = doc.querySelector("rootfile")?.getAttribute("full-path") || "";
    }
    if (!opfPath) {
      opfPath = Object.keys(zip.files).find((k) => k.toLowerCase().endsWith(".opf")) || "";
    }

    if (opfPath && zip.file(opfPath)) {
      const opfDir = opfPath.includes("/") ? opfPath.slice(0, opfPath.lastIndexOf("/") + 1) : "";
      const opfXml = await zip.file(opfPath).async("string");
      const opfDoc = new DOMParser().parseFromString(opfXml, "application/xml");

      const manifest = new Map();
      opfDoc.querySelectorAll("manifest > item").forEach((it) => {
        manifest.set(it.getAttribute("id"), {
          href: it.getAttribute("href") || "",
          mediaType: it.getAttribute("media-type") || "",
        });
      });

      const chapters = [];
      opfDoc.querySelectorAll("spine > itemref").forEach((ref, idx) => {
        const idref = ref.getAttribute("idref");
        const m = manifest.get(idref);
        if (m?.href) {
          const full = decodeURIComponent(opfDir + m.href).replace(/\/\.\//g, "/");
          chapters.push({ label: `第 ${idx + 1} 节 · ${m.href.split("/").pop()}`, path: full });
        }
      });

      if (chapters.length) {
        vp.innerHTML = `
          <div class="split-view">
            <div class="split-sidebar" id="epubToc"></div>
            <div class="split-content"><div class="html-card bg-light" id="epubReader"></div></div>
          </div>
        `;
        const toc = $("epubToc");
        const readerHost = $("epubReader");
        const shadow = readerHost.attachShadow({ mode: "open" });

        const openChapter = async (idx) => {
          const ch = chapters[idx];
          toc.querySelectorAll(".dir-entry").forEach((el, i) => {
            el.style.fontWeight = i === idx ? "600" : "400";
            el.style.background = i === idx ? "var(--up-bg-subtle)" : "";
          });
          const zf = zip.file(ch.path);
          if (!zf) {
            shadow.innerHTML = `<p>无法读取章节: ${esc(ch.path)}</p>`;
            return;
          }
          const rawCh = await zf.async("string");
          const chDoc = new DOMParser().parseFromString(rawCh, "text/html");
          chDoc.querySelectorAll("script").forEach((s) => s.remove());
          const chDir = ch.path.includes("/") ? ch.path.slice(0, ch.path.lastIndexOf("/") + 1) : "";

          // Inline chapter images as Blob URLs
          for (const img of Array.from(chDoc.querySelectorAll("img"))) {
            const src = img.getAttribute("src");
            if (src && !src.startsWith("data:") && !src.startsWith("http")) {
              const resolved = new URL(src, `https://epub.local/${chDir}`).pathname.slice(1);
              const imgEntry = zip.file(decodeURIComponent(resolved));
              if (imgEntry) {
                const u8 = await imgEntry.async("uint8array");
                const bUrl = registerBlobUrl(tab.id, URL.createObjectURL(new Blob([u8])));
                img.setAttribute("src", bUrl);
              }
            }
          }
          shadow.innerHTML = `<style>:host{font-family:serif;line-height:1.8;color:#1e293b} img{max-width:100%;height:auto}</style><div>${chDoc.body ? chDoc.body.innerHTML : rawCh}</div>`;
        };

        toc.innerHTML = chapters
          .map(
            (c, i) =>
              `<div class="dir-entry" data-cidx="${i}"><span class="dir-entry-name">📖 ${esc(c.label)}</span></div>`,
          )
          .join("");
        toc.querySelectorAll("[data-cidx]").forEach((el) => {
          el.onclick = () => openChapter(Number(el.dataset.cidx));
        });
        await openChapter(0);
        return;
      }
    }
  }

  // Generic ZIP archive tree + inline file inspector
  const files = Object.values(zip.files).filter((f) => !f.dir);
  vp.innerHTML = `
    <div class="split-view">
      <div class="split-sidebar" id="zipTree"></div>
      <div class="split-content" id="zipPreviewPane">
        <div class="center-state">共 ${files.length} 个归档文件 · 点击左侧条目直接预览内容</div>
      </div>
    </div>
  `;

  const tree = $("zipTree");
  tree.innerHTML = files
    .map(
      (f, i) => `
      <div class="dir-entry" data-zidx="${i}" title="${esc(f.name)}">
        <span class="dir-entry-name">📄 ${esc(f.name)}</span>
        <span class="dir-entry-size">${fmtSize(f._data?.uncompressedSize || 0)}</span>
      </div>
    `,
    )
    .join("");

  tree.querySelectorAll("[data-zidx]").forEach((el) => {
    el.onclick = async () => {
      const entry = files[Number(el.dataset.zidx)];
      const lower = entry.name.toLowerCase();
      const pane = $("zipPreviewPane");
      if (/\.(png|jpg|jpeg|gif|webp|svg)$/.test(lower)) {
        const u8 = await entry.async("uint8array");
        const mime = lower.endsWith(".svg") ? "image/svg+xml" : "image/png";
        const url = registerBlobUrl(tab.id, URL.createObjectURL(new Blob([u8], { type: mime })));
        pane.innerHTML = `<div class="media-stage checkerboard"><img src="${esc(url)}" style="max-width:95%;max-height:78vh" /></div>`;
      } else {
        const u8 = await entry.async("uint8array");
        if (u8.byteLength > 2 * 1024 * 1024) {
          pane.innerHTML = `<div class="center-state">文件较大 (${fmtSize(u8.byteLength)})，仅展示归档元信息</div>`;
          return;
        }
        const txt = new TextDecoder("utf-8", { fatal: false }).decode(u8);
        pane.innerHTML = `<pre class="source-view">${esc(txt)}</pre>`;
      }
    };
  });
}

async function renderMediaOrImageTab(tab, token) {
  $("modeControls").innerHTML = "";
  const rawBytes = await fetchTabBytes(tab, "raw", token);
  if (token !== state.renderToken) return;

  const mimeMap = {
    ".mp3": "audio/mpeg",
    ".wav": "audio/wav",
    ".ogg": "audio/ogg",
    ".flac": "audio/flac",
    ".m4a": "audio/mp4",
    ".aac": "audio/aac",
    ".mp4": "video/mp4",
    ".webm": "video/webm",
    ".mov": "video/quicktime",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
  };
  const mime = mimeMap[tab.ext] || "application/octet-stream";
  const url = registerBlobUrl(tab.id, URL.createObjectURL(new Blob([rawBytes], { type: mime })));

  const vp = $("viewport");
  if (tab.kind === "video") {
    vp.innerHTML = `<div class="media-stage"><video controls autoplay src="${esc(url)}"></video></div>`;
  } else if (tab.kind === "audio") {
    vp.innerHTML = `
      <div class="media-stage">
        <div style="font-size:15px;font-weight:600">${esc(tab.name)}</div>
        <audio controls autoplay src="${esc(url)}"></audio>
      </div>
    `;
  } else {
    vp.innerHTML = `<div class="media-stage checkerboard"><img src="${esc(url)}" style="max-width:94%;max-height:84vh" /></div>`;
  }
}

async function renderFontTab(tab, token) {
  $("modeControls").innerHTML = "";
  const rawBytes = await fetchTabBytes(tab, "raw", token);
  if (token !== state.renderToken) return;

  const familyName = `PreviewFont_${tab.sha256.slice(0, 10)}`;
  try {
    const face = new FontFace(familyName, rawBytes.slice().buffer);
    await face.load();
    document.fonts.add(face);
  } catch (err) {
    showToast(`字体加载提示: ${err.message}`);
  }

  const defaultSample =
    "天地玄黄，宇宙洪荒。椭圆及其标准方程：x²/a² + y²/b² = 1 (a > b > 0) · The quick brown fox jumps over 0123456789.";
  const sizes = [14, 18, 24, 34, 48];

  const vp = $("viewport");
  vp.innerHTML = `
    <div class="font-stage">
      <div style="display:flex;gap:8px;align-items:center">
        <span style="font-weight:600">试打样张文字：</span>
        <input class="input-sm" id="fontSampleInput" value="${esc(defaultSample)}" style="flex:1" />
      </div>
      <div id="fontWaterfall"></div>
    </div>
  `;

  const renderSamples = (text) => {
    $("fontWaterfall").innerHTML = sizes
      .map(
        (sz) => `
        <div class="font-sample-row">
          <div style="font-size:11px;color:var(--up-ink-muted);margin-bottom:4px">${sz}px</div>
          <div style="font-family:'${familyName}',sans-serif;font-size:${sz}px;line-height:1.4">${esc(text)}</div>
        </div>
      `,
      )
      .join("");
  };

  renderSamples(defaultSample);
  $("fontSampleInput").addEventListener("input", (e) => renderSamples(e.target.value || defaultSample));
}

async function renderTextOrMarkdownTab(tab, token) {
  const rawBytes = await fetchTabBytes(tab, "raw", token);
  if (token !== state.renderToken) return;
  const text = new TextDecoder("utf-8", { fatal: false }).decode(rawBytes);

  if (tab.kind === "markdown") {
    const subMode = state.tabSubModes.get(tab.id) || "rendered";
    $("modeControls").innerHTML = `
      <button class="btn${subMode === "rendered" ? " active" : ""}" id="mdBtnRender">Markdown 视图</button>
      <button class="btn${subMode === "source" ? " active" : ""}" id="mdBtnSrc">源码</button>
      <button class="btn" id="mdBtnCopy">📋 复制</button>
    `;
    $("mdBtnRender").onclick = () => {
      state.tabSubModes.set(tab.id, "rendered");
      renderActiveTab();
    };
    $("mdBtnSrc").onclick = () => {
      state.tabSubModes.set(tab.id, "source");
      renderActiveTab();
    };
    $("mdBtnCopy").onclick = () => copyText(text);

    if (subMode === "source") {
      $("viewport").innerHTML = `<pre class="source-view">${esc(text)}</pre>`;
    } else {
      const rawHtml = marked.parse(text);
      const cleanDoc = new DOMParser().parseFromString(rawHtml, "text/html");
      cleanDoc.querySelectorAll("script").forEach((s) => s.remove());
      $("viewport").innerHTML = `<div class="markdown-view">${cleanDoc.body.innerHTML}</div>`;
    }
    return;
  }

  let formatted = text;
  if (tab.ext === ".json") {
    try {
      formatted = JSON.stringify(JSON.parse(text), null, 2);
    } catch {}
  }
  $("modeControls").innerHTML = `<button class="btn" id="txtCopyBtn">📋 复制内容</button>`;
  $("txtCopyBtn").onclick = () => copyText(formatted);
  $("viewport").innerHTML = `<pre class="source-view">${esc(formatted)}</pre>`;
}

async function renderActiveTab() {
  cleanupPdfState();
  const token = ++state.renderToken;
  const tab = state.tabs.find((t) => t.id === state.activeTabId) || null;

  if (!tab) {
    $("fileMetaText").textContent = "暂无打开的标签页 · 点击聊天文件链接或从左侧「目录浏览」选择文件";
    $("modeControls").innerHTML = "";
    $("btnDetachTab").style.display = "none";
    $("viewport").innerHTML = `
      <div class="center-state">
        <div style="font-size:15px;font-weight:600;color:var(--up-ink)">Universal File Preview</div>
        <div>点击聊天中的任意文档/网页/表格/媒体链接即可自动常驻于顶部多标签栏，切换对话或点开新文件均不会丢失旧标签</div>
      </div>
    `;
    return;
  }

  $("fileMetaText").textContent = `${tab.name} · ${fmtSize(tab.size)}${tab.localPath ? ` · ${tab.localPath}` : ""}`;
  const openNativeBtn = $("btnOpenNativeUp");
  const revealBtn = $("btnRevealUp");
  if (openNativeBtn && revealBtn) {
    openNativeBtn.style.display = "inline-flex";
    revealBtn.style.display = tab.localPath ? "inline-flex" : "none";
    openNativeBtn.onclick = async () => {
      try {
        await app.callServerTool({ name: "app_open_native", arguments: { tabId: tab.id, mode: "open" } });
        showToast("已调起本机 WPS / 默认程序打开");
      } catch (e) {
        showToast("打开失败：" + (e?.message || e));
      }
    };
    revealBtn.onclick = async () => {
      try {
        await app.callServerTool({ name: "app_open_native", arguments: { tabId: tab.id, mode: "reveal" } });
        showToast("已在资源管理器中打开并选中该文件");
      } catch (e) {
        showToast("定位文件夹失败：" + (e?.message || e));
      }
    };
  }
  const detachBtn = $("btnDetachTab");
  if (tab.fileUri) {
    detachBtn.style.display = "inline-flex";
    detachBtn.onclick = async () => {
      try {
        const res = await app.request(
          {
            method: "com.google.antigravity/toggle-aux-pane",
            params: { tabType: "fileView", uri: tab.fileUri },
          },
          z.object({ isError: z.boolean().optional() }).passthrough(),
        );
        if (res?.isError) {
          showToast("当前全屏表面不支持独立侧栏标签页");
        }
      } catch {
        showToast("当前宿主不支持独立标签页扩展");
      }
    };
  } else {
    detachBtn.style.display = "none";
  }

  try {
    switch (tab.kind) {
      case "pdf": {
        const bytes = await fetchTabBytes(tab, "raw", token);
        if (token !== state.renderToken) return;
        await renderPdfBytes(tab, bytes, token);
        break;
      }
      case "office":
        await renderOfficeTab(tab, token);
        break;
      case "spreadsheet":
        await renderSpreadsheetTab(tab, token);
        break;
      case "html":
        await renderHtmlTab(tab, token);
        break;
      case "svg":
        await renderSvgTab(tab, token);
        break;
      case "epub":
      case "zip":
        await renderZipOrEpubTab(tab, token);
        break;
      case "audio":
      case "video":
      case "image":
        await renderMediaOrImageTab(tab, token);
        break;
      case "font":
        await renderFontTab(tab, token);
        break;
      case "markdown":
      case "text":
        await renderTextOrMarkdownTab(tab, token);
        break;
      default: {
        // Attempt LibreOffice fallback or hex/text snippet
        $("modeControls").innerHTML = "";
        const bytes = await fetchTabBytes(tab, "raw", token);
        if (token !== state.renderToken) return;
        const previewSlice = bytes.subarray(0, 4096);
        const hex = Array.from(previewSlice)
          .map((b) => b.toString(16).padStart(2, "0"))
          .join(" ");
        $("viewport").innerHTML = `<pre class="source-view">二进制文件 (${fmtSize(tab.size)}) 前 4 KiB Hex 预览：\n\n${esc(hex)}</pre>`;
      }
    }
  } catch (err) {
    if (err?.message === "__ABORTED__") return;
    $("viewport").innerHTML = `
      <div class="center-state">
        <div style="font-weight:600;color:var(--up-danger)">预览加载失败</div>
        <div style="max-width:520px;word-break:break-word">${esc(err?.message || String(err))}</div>
        <button class="btn btn-primary" id="btnRetryRender">重试渲染</button>
      </div>
    `;
    const retry = $("btnRetryRender");
    if (retry) retry.onclick = () => renderActiveTab();
  }
}

// Ingest a host `antigravity-file://<uuid>/...` resource and upload in 512 KiB chunks to persist in multi-tab bar
async function ingestHostFileResource(fileObj) {
  if (!fileObj?.resourceUri) return;
  setLoadingState(`正在从宿主读取文件：${fileObj.name}...`, 10);

  const readRes = await app.readServerResource({ uri: fileObj.resourceUri });
  const item = readRes?.contents?.[0];
  if (!item) {
    throw new Error(`宿主未返回文件内容: ${fileObj.name}`);
  }

  let bytes;
  if (typeof item.blob === "string") {
    bytes = base64ToUint8(item.blob);
  } else if (typeof item.text === "string") {
    bytes = new TextEncoder().encode(item.text);
  } else {
    bytes = new Uint8Array(0);
  }

  const totalChunks = Math.max(1, Math.ceil(bytes.byteLength / CHUNK_SIZE));
  const uploadId = `up_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;

  let lastResult = null;
  for (let i = 0; i < totalChunks; i++) {
    const start = i * CHUNK_SIZE;
    const slice = bytes.subarray(start, Math.min(bytes.byteLength, start + CHUNK_SIZE));
    const chunkBase64 = uint8ToBase64(slice);
    const pct = Math.round(((i + 1) / totalChunks) * 100);
    setLoadingState(`正在同步至多标签栏缓存：${fileObj.name}...`, pct, `分片 ${i + 1} / ${totalChunks}`);

    const res = await app.callServerTool({
      name: "app_upsert_tab",
      arguments: {
        uploadId,
        name: fileObj.name,
        chunkIndex: i,
        totalChunks,
        chunkBase64,
      },
    });
    if (res?.isError) {
      throw new Error(res.content?.[0]?.text || "保存标签页失败");
    }
    lastResult = res.structuredContent;
  }

  if (lastResult?.done && lastResult.tab) {
    if (bytes.byteLength <= 60 * 1024 * 1024) {
      state.byteCache.set(`${lastResult.tab.sha256}:raw`, bytes);
    }
    state.tabs = lastResult.tabs || [];
    state.activeTabId = lastResult.activeTabId || lastResult.tab.id;
    renderTabBar();
    await renderActiveTab();
  }
}

// Directory Explorer Logic
async function browseDirectory(dirPath = "") {
  try {
    const res = await app.callServerTool({
      name: "app_list_dir",
      arguments: { dirPath },
    });
    if (res?.isError) {
      throw new Error(res.content?.[0]?.text || "无法读取目录");
    }
    const sc = res.structuredContent;
    state.currentDir = sc.currentDir || "";
    state.parentDir = sc.parentDir || "";
    $("curDirLabel").textContent = state.currentDir;
    $("curDirLabel").title = state.currentDir;
    $("pathBarInput").value = state.currentDir;

    $("driveChips").innerHTML = (sc.drives || [])
      .map((d) => `<button class="btn" data-drive="${esc(d)}" style="height:22px;padding:0 6px;font-size:11px">${esc(d)}</button>`)
      .join("");
    $("driveChips").querySelectorAll("[data-drive]").forEach((b) => {
      b.onclick = () => browseDirectory(b.dataset.drive);
    });

    const list = $("explorerList");
    list.innerHTML = (sc.entries || [])
      .map(
        (ent) => `
        <div class="dir-entry" data-epath="${esc(ent.path)}" data-isdir="${ent.isDir ? "1" : "0"}" title="${esc(ent.path)}">
          <span>${ent.isDir ? "📁" : "📄"}</span>
          <span class="dir-entry-name">${esc(ent.name)}</span>
          ${ent.isDir ? "" : `<span class="dir-entry-size">${fmtSize(ent.size)}</span>`}
        </div>
      `,
      )
      .join("");

    list.querySelectorAll("[data-epath]").forEach((row) => {
      row.onclick = () => {
        if (row.dataset.isdir === "1") {
          browseDirectory(row.dataset.epath);
        } else {
          openLocalFilePath(row.dataset.epath);
        }
      };
    });
  } catch (err) {
    showToast(err.message);
  }
}

async function openLocalFilePath(filePath) {
  try {
    const res = await app.callServerTool({
      name: "app_upsert_tab",
      arguments: { localPath: filePath },
    });
    if (res?.isError) {
      // Maybe the user typed a directory path in the path input bar!
      await browseDirectory(filePath);
      return;
    }
    const sc = res.structuredContent;
    if (sc?.tabs) {
      state.tabs = sc.tabs;
      state.activeTabId = sc.activeTabId;
      renderTabBar();
      await renderActiveTab();
    }
  } catch (err) {
    showToast(`打开失败: ${err.message}`);
  }
}

// Wire Explorer UI controls
$("btnToggleExplorer").addEventListener("click", () => {
  const pane = $("explorerPane");
  pane.classList.toggle("hidden");
  if (!pane.classList.contains("hidden") && !state.currentDir) {
    browseDirectory("");
  }
});

$("btnUpDir").addEventListener("click", () => {
  if (state.parentDir) browseDirectory(state.parentDir);
});

$("btnGoPath").addEventListener("click", () => {
  const val = $("pathBarInput").value.trim();
  if (val) openLocalFilePath(val);
});

$("pathBarInput").addEventListener("keydown", (e) => {
  if (e.key === "Enter") $("btnGoPath").click();
});

// Handle tool input & tool result notifications (registered BEFORE app.connect())
let handledHostFileUri = null;

async function handleIncomingPayload(sc, inputArgs) {
  if (!state.connected) return;

  // Only stream via host antigravity-file:// resource if server couldn't resolve it directly on local disk
  const hostFile = sc?.mode === "host_file" ? (sc.file || inputArgs?.file) : null;
  if (hostFile?.resourceUri && hostFile.resourceUri !== handledHostFileUri) {
    handledHostFileUri = hostFile.resourceUri;
    try {
      // Load existing tabs first so tab bar never flickers empty while uploading
      const existing = await app.callServerTool({ name: "app_get_tabs", arguments: {} });
      if (existing?.structuredContent?.tabs) {
        state.tabs = existing.structuredContent.tabs;
        renderTabBar();
      }
      await ingestHostFileResource(hostFile);
    } catch (err) {
      setLoadingState(`读取文件失败：${err.message}`);
    }
    return;
  }

  if (sc?.tabs) {
    state.tabs = sc.tabs;
    state.activeTabId = sc.activeTabId || (state.tabs[0]?.id ?? null);
    renderTabBar();
    if (sc.mode === "panel" && state.tabs.length === 0) {
      $("explorerPane").classList.remove("hidden");
      await browseDirectory(sc.initialDir || "");
    } else if (sc.initialDir && !$("explorerPane").classList.contains("hidden")) {
      browseDirectory(sc.initialDir);
    }
    await renderActiveTab();
  }
}

app.ontoolinput = ({ arguments: args }) => {
  state.pendingToolInput = args || {};
  if (args?.file?.name) {
    setLoadingState(`正在打开 ${args.file.name} ...`);
  }
};

app.ontoolresult = (result) => {
  const sc = result?.structuredContent || null;
  state.pendingToolResult = sc;
  if (state.connected) {
    handleIncomingPayload(sc, state.pendingToolInput);
  }
};

app.onhostcontextchanged = (ctx) => {
  syncThemeFromContext(ctx);
};

// Boot sequence
(async () => {
  await app.connect();
  state.connected = true;
  syncThemeFromContext(app.getHostContext());

  if (state.pendingToolResult || state.pendingToolInput?.file) {
    await handleIncomingPayload(state.pendingToolResult, state.pendingToolInput);
  } else {
    // Fallback: restore persisted tabs immediately
    const res = await app.callServerTool({ name: "app_get_tabs", arguments: {} });
    const sc = res?.structuredContent;
    if (sc) {
      state.tabs = sc.tabs || [];
      state.activeTabId = sc.activeTabId || (state.tabs[0]?.id ?? null);
      renderTabBar();
      if (!state.tabs.length) {
        $("explorerPane").classList.remove("hidden");
        browseDirectory(sc.lastDir || "");
      }
      await renderActiveTab();
    }
  }
})();

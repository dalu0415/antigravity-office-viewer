import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import * as XLSX from "xlsx";
import { z } from "zod/v4";
import { renderLargeFilePicker, type LocatedFile } from "./large-file-picker";
import { createLiveFileDrawer, type LiveFileDrawerController } from "./live-file-drawer";

const ToggleAuxPaneResultSchema = z
  .object({ isError: z.boolean().optional() })
  .passthrough();

interface FilePayload {
  name?: string;
  resourceUri?: string;
}

const ROWS_PER_PAGE = 500;
const MAX_COLS = 120;

const el = {
  fileName: document.getElementById("file-name") as HTMLSpanElement,
  fileMeta: document.getElementById("file-meta") as HTMLSpanElement,
  btnFiles: document.getElementById("btn-files") as HTMLButtonElement,
  btnRefresh: document.getElementById("btn-refresh") as HTMLButtonElement,
  searchInput: document.getElementById("search-input") as HTMLInputElement,
  btnFilterOnly: document.getElementById("btn-filter-only") as HTMLButtonElement,
  btnCopyTsv: document.getElementById("btn-copy-tsv") as HTMLButtonElement,
  cellAddr: document.getElementById("cell-addr") as HTMLSpanElement,
  cellFormula: document.getElementById("cell-formula") as HTMLInputElement,
  sheetTabs: document.getElementById("sheet-tabs") as HTMLDivElement,
  mainArea: (document.getElementById("main-area") ||
    document.querySelector(".main-area")) as HTMLDivElement,
  tableWrap: (document.getElementById("table-wrap") ||
    document.querySelector(".table-wrap")) as HTMLDivElement,
  tableHost: document.getElementById("table-host") as HTMLDivElement,
  pagerBar: document.getElementById("pager-bar") as HTMLDivElement,
  btnPrevPage: document.getElementById("btn-prev-page") as HTMLButtonElement,
  pageJump: document.getElementById("xlsx-page-jump") as HTMLInputElement,
  btnNextPage: document.getElementById("btn-next-page") as HTMLButtonElement,
  pageInfo: document.getElementById("page-info") as HTMLSpanElement,
  stateOverlay: document.getElementById("state-overlay") as HTMLDivElement,
  statusLeft: document.getElementById("status-left") as HTMLSpanElement,
  statusRight: document.getElementById("status-right") as HTMLSpanElement,
};

let connected = false;
let pendingFile: FilePayload | null = null;
let loadingUri: string | null = null;
let loadGeneration = 0;
let loadedUri: string | null = null;
let currentFileName = "";
let currentLocalPath: string | null = null;
let currentByteSize = 0;
let refreshBusy = false;
let workbook: XLSX.WorkBook | null = null;
let activeSheetName = "";
let currentPage = 0;
let totalPagesCount = 1;
let filterOnly = false;
let searchQuery = "";
let fileDrawer: LiveFileDrawerController | null = null;

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function decodeBase64ToUint8Array(base64: string): Uint8Array {
  const bin = atob(base64);
  const len = bin.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function decodeFileUriToLocalPath(uri: string): string | null {
  if (!/^file:\/\//i.test(uri)) return null;
  try {
    let decoded = decodeURIComponent(uri.replace(/^file:\/\//i, ""));
    if (/^\/[A-Za-z]:\//.test(decoded)) {
      decoded = decoded.slice(1).replace(/\//g, "\\");
    }
    return decoded;
  } catch {
    return null;
  }
}

function isLikelyArchivePath(p: string): boolean {
  return /(?:^|[\\/])(releases|_retired|backups?|archives?|_config_backups|superseded)(?:[\\/]|$)/i.test(p);
}

function showLoading(title: string, subtitle = "", progressPct?: number) {
  el.stateOverlay.classList.remove("hidden");
  const progressHtml =
    typeof progressPct === "number"
      ? `<div class="progress-track"><div class="progress-fill" style="width:${Math.max(0, Math.min(100, progressPct))}%"></div></div>`
      : "";
  el.stateOverlay.innerHTML = `
    <div class="state-card">
      <div class="spinner"></div>
      <div class="state-title">${escapeHtml(title)}</div>
      ${subtitle ? `<div class="state-sub">${escapeHtml(subtitle)}</div>` : ""}
      ${progressHtml}
    </div>
  `;
}

function hideOverlay() {
  el.stateOverlay.classList.add("hidden");
}

async function callToolJson<T>(name: string, args: Record<string, unknown>): Promise<T> {
  const res = await app.callServerTool({ name, arguments: args });
  if (res.isError) {
    const msg =
      (res.structuredContent as { error?: string } | undefined)?.error ||
      (res.content?.[0] && "text" in res.content[0] ? res.content[0].text : "Tool call failed");
    throw new Error(msg);
  }
  return (res.structuredContent ?? {}) as T;
}

function formatCellDisplay(cell: XLSX.CellObject | undefined): {
  text: string;
  uncalcFormula: boolean;
  isError: boolean;
  isNum: boolean;
} {
  if (!cell) return { text: "", uncalcFormula: false, isError: false, isNum: false };
  const isError = cell.t === "e";
  const isNum = cell.t === "n";
  let text = XLSX.utils.format_cell(cell);
  let uncalcFormula = false;
  if (!text && cell.f) {
    text = `=${cell.f}`;
    uncalcFormula = true;
  }
  return { text, uncalcFormula, isError, isNum };
}

function computeEffectiveRange(ws: XLSX.WorkSheet): XLSX.Range | null {
  if (!ws["!ref"]) return null;
  const declared = XLSX.utils.decode_range(ws["!ref"]);
  const declaredSpan = (declared.e.r - declared.s.r + 1) * (declared.e.c - declared.s.c + 1);
  // Only scan cell keys to trim phantom 1,048,576-row "!ref" ranges when range looks suspiciously large
  if (declared.e.r - declared.s.r < 5000 && declaredSpan < 250000) {
    return declared;
  }
  let minR = Infinity;
  let minC = Infinity;
  let maxR = -1;
  let maxC = -1;
  for (const key of Object.keys(ws)) {
    if (key.charCodeAt(0) === 33) continue; // skip "!" metadata keys
    const pos = XLSX.utils.decode_cell(key);
    if (pos.r < minR) minR = pos.r;
    if (pos.c < minC) minC = pos.c;
    if (pos.r > maxR) maxR = pos.r;
    if (pos.c > maxC) maxC = pos.c;
  }
  for (const m of ws["!merges"] || []) {
    if (m.s.r < minR) minR = m.s.r;
    if (m.s.c < minC) minC = m.s.c;
    if (m.e.r > maxR) maxR = m.e.r;
    if (m.e.c > maxC) maxC = m.e.c;
  }
  if (maxR < 0 || maxC < 0) return null;
  return {
    s: { r: Math.min(declared.s.r, minR), c: Math.min(declared.s.c, minC) },
    e: { r: maxR, c: maxC },
  };
}

function renderSheetTabs() {
  el.sheetTabs.innerHTML = "";
  if (!workbook) return;
  for (const name of workbook.SheetNames) {
    const btn = document.createElement("button");
    btn.className = "sheet-tab" + (name === activeSheetName ? " active" : "");
    btn.textContent = name;
    btn.title = name;
    btn.addEventListener("click", () => {
      activeSheetName = name;
      currentPage = 0;
      renderSheetTabs();
      renderActiveSheet();
    });
    el.sheetTabs.appendChild(btn);
  }
}

function renderActiveSheet() {
  if (!workbook || !activeSheetName) return;
  const ws = workbook.Sheets[activeSheetName];
  const range = ws ? computeEffectiveRange(ws) : null;
  if (!ws || !range) {
    el.tableHost.innerHTML = `<div class="empty-sheet">此工作表为空</div>`;
    el.pagerBar.classList.add("hidden");
    el.statusLeft.textContent = `${activeSheetName} · 0 行 × 0 列`;
    return;
  }

  const totalRows = range.e.r - range.s.r + 1;
  const totalCols = Math.min(MAX_COLS, range.e.c - range.s.c + 1);
  const colEnd = range.s.c + totalCols - 1;
  const colTruncated = range.e.c - range.s.c + 1 > MAX_COLS;

  const qLower = searchQuery.trim().toLowerCase();
  const rowIndices: number[] = [];
  if (qLower && filterOnly) {
    for (let r = range.s.r; r <= range.e.r; r++) {
      let matched = false;
      for (let c = range.s.c; c <= colEnd; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const { text } = formatCellDisplay(ws[addr]);
        if (text && text.toLowerCase().includes(qLower)) {
          matched = true;
          break;
        }
      }
      if (matched || r === range.s.r) rowIndices.push(r);
    }
  } else {
    for (let r = range.s.r; r <= range.e.r; r++) {
      rowIndices.push(r);
    }
  }

  totalPagesCount = Math.max(1, Math.ceil(rowIndices.length / ROWS_PER_PAGE));
  if (currentPage >= totalPagesCount) currentPage = totalPagesCount - 1;
  if (currentPage < 0) currentPage = 0;
  const start = currentPage * ROWS_PER_PAGE;
  const pageRows = rowIndices.slice(start, start + ROWS_PER_PAGE);

  if (totalPagesCount > 1) {
    el.pagerBar.classList.remove("hidden");
    if (el.pageJump) {
      el.pageJump.value = String(currentPage + 1);
      el.pageJump.max = String(totalPagesCount);
    }
    el.pageInfo.textContent = `/ ${totalPagesCount} 页（${start + 1}–${start + pageRows.length} / ${rowIndices.length.toLocaleString()} 行）`;
    el.btnPrevPage.disabled = currentPage <= 0;
    el.btnNextPage.disabled = currentPage >= totalPagesCount - 1;
  } else {
    el.pagerBar.classList.add("hidden");
  }

  // Clamp merges strictly to the visible page slice [pageFirstRow..pageLastRow] x [range.s.c..colEnd]
  // so cross-page vertical merges NEVER drop <td>s and shift columns on page 2+!
  const mergeSpan = new Map<
    string,
    { rs: number; cs: number; originAddr: string; continuation: boolean }
  >();
  const mergeCovered = new Set<string>();
  const merges = ws["!merges"] || [];
  if (!filterOnly && pageRows.length > 0) {
    const pageFirstRow = pageRows[0];
    const pageLastRow = pageRows[pageRows.length - 1];
    for (const m of merges) {
      const rs = Math.max(m.s.r, pageFirstRow);
      const re = Math.min(m.e.r, pageLastRow);
      const cs = Math.max(m.s.c, range.s.c);
      const ce = Math.min(m.e.c, colEnd);
      if (rs > re || cs > ce) continue;
      const originAddr = XLSX.utils.encode_cell({ r: m.s.r, c: m.s.c });
      mergeSpan.set(`${rs}:${cs}`, {
        rs: re - rs + 1,
        cs: ce - cs + 1,
        originAddr,
        continuation: rs > m.s.r,
      });
      for (let r = rs; r <= re; r++) {
        for (let c = cs; c <= ce; c++) {
          if (r === rs && c === cs) continue;
          mergeCovered.add(`${r}:${c}`);
        }
      }
    }
  }

  // Build <colgroup> honoring worksheet column widths (!cols) with responsive clamping
  // so bottom footnotes (e.g. A91 with 386 chars) never inflate Column A & B into 340px walls!
  const isNarrow = window.innerWidth <= 680;
  const maxColPx = isNarrow ? 185 : 260;
  const colsMeta = ws["!cols"] || [];
  const colGroupParts: string[] = ['<colgroup><col class="corner-col" />'];
  for (let c = range.s.c; c <= colEnd; c++) {
    const meta = colsMeta[c];
    let px = 0;
    if (meta) {
      if (typeof meta.wpx === "number" && meta.wpx > 0) {
        px = Math.round(meta.wpx);
      } else if (typeof meta.wch === "number" && meta.wch > 0) {
        px = Math.round(meta.wch * 7.8 + 16);
      }
    }
    if (px > 0) {
      const clamped = Math.max(58, Math.min(maxColPx, px));
      colGroupParts.push(`<col style="width:${clamped}px;max-width:${maxColPx}px" />`);
    } else {
      colGroupParts.push(`<col style="max-width:${maxColPx}px" />`);
    }
  }
  colGroupParts.push("</colgroup>");

  const parts: string[] = [
    '<table class="xlsx-grid">',
    colGroupParts.join(""),
    '<thead><tr><th class="corner-th"></th>',
  ];
  for (let c = range.s.c; c <= colEnd; c++) {
    parts.push(`<th>${XLSX.utils.encode_col(c)}</th>`);
  }
  parts.push("</tr></thead><tbody>");

  let matchCount = 0;
  for (const r of pageRows) {
    parts.push(`<tr><td class="row-num">${r + 1}</td>`);
    for (let c = range.s.c; c <= colEnd; c++) {
      const key = `${r}:${c}`;
      if (mergeCovered.has(key)) continue;

      const span = mergeSpan.get(key);
      const addr = span ? span.originAddr : XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      const { text, uncalcFormula, isError, isNum } = formatCellDisplay(cell);
      const isMatch = Boolean(qLower && text && text.toLowerCase().includes(qLower));
      if (isMatch) matchCount++;

      const classes: string[] = [];
      if (isNum) classes.push("num");
      if (isMatch) classes.push("match");
      if (uncalcFormula) classes.push("formula-uncalc");
      if (isError) classes.push("cell-err");
      if (span?.continuation) classes.push("merge-cont");

      const spanAttrs = span
        ? (span.rs > 1 ? ` rowspan="${span.rs}"` : "") +
          (span.cs > 1 ? ` colspan="${span.cs}"` : "")
        : "";
      const clsAttr = classes.length ? ` class="${classes.join(" ")}"` : "";
      const titleAttr = text.length > 48 ? ` title="${escapeHtml(text.slice(0, 400))}"` : "";
      const innerHtml =
        text.length > 60 || text.includes("\n")
          ? `<div class="cell-clip">${escapeHtml(text)}</div>`
          : escapeHtml(text);
      parts.push(`<td data-addr="${addr}"${clsAttr}${spanAttrs}${titleAttr}>${innerHtml}</td>`);
    }
    parts.push("</tr>");
  }
  parts.push("</tbody></table>");
  el.tableHost.innerHTML = parts.join("");

  const matchSuffix = qLower ? ` · 本页匹配 ${matchCount} 处` : "";
  const truncSuffix = colTruncated ? `（仅显示前 ${MAX_COLS} 列）` : "";
  el.statusLeft.textContent = `${activeSheetName} · ${totalRows.toLocaleString()} 行 × ${(range.e.c - range.s.c + 1).toLocaleString()} 列${truncSuffix}${matchSuffix}`;
}

function applyWorkbookBytes(bytes: Uint8Array, displayName: string, keepState = false) {
  const prevSheet = activeSheetName;
  const prevPage = currentPage;
  const scrollContainer = el.tableWrap || el.tableHost;
  const prevScrollTop = scrollContainer.scrollTop;
  const prevScrollLeft = scrollContainer.scrollLeft;

  currentByteSize = bytes.byteLength;
  currentFileName = displayName;
  el.fileName.textContent = displayName;
  el.fileMeta.textContent = formatBytes(bytes.byteLength);
  if (bytes.byteLength === 0) {
    workbook = null;
    activeSheetName = "";
    el.sheetTabs.innerHTML = "";
    el.tableHost.innerHTML = "";
    el.pagerBar.classList.add("hidden");
    el.statusLeft.textContent = "空白工作簿（0 B）";
    el.stateOverlay.classList.remove("hidden");
    el.stateOverlay.innerHTML = `
      <div class="state-card">
        <div class="state-badge">空白工作簿 · 0 B</div>
        <div class="state-title">${escapeHtml(displayName)}</div>
        <div class="state-sub">这是一个空白新建工作簿（0 字节，尚未写入任何内容）。在 Excel / WPS 中编辑并保存后，点击上方「刷新」（或按 F5）即可预览。</div>
      </div>
    `;
    return;
  }
  // Use cellNF: true without cellDates: true so SheetJS SSF formats dates accurately with zero local-timezone shift
  workbook = XLSX.read(bytes, { type: "array", cellFormula: true, cellNF: true });
  if (!workbook.SheetNames.length) {
    throw new Error("工作簿中不包含任何工作表。");
  }
  activeSheetName =
    keepState && prevSheet && workbook.SheetNames.includes(prevSheet)
      ? prevSheet
      : workbook.SheetNames[0];
  currentPage = keepState ? prevPage : 0;
  hideOverlay();
  renderSheetTabs();
  renderActiveSheet();
  if (keepState) {
    requestAnimationFrame(() => {
      scrollContainer.scrollTop = prevScrollTop;
      scrollContainer.scrollLeft = prevScrollLeft;
    });
  }
}

async function loadLocalFileChunked(filePath: string, keepState = false) {
  currentLocalPath = filePath;
  fileDrawer?.renderActiveHighlight();
  showLoading("正在分片读取大工作簿…", filePath, 0);
  try {
    const first = await callToolJson<{
      fileName: string;
      totalSize: number;
      done: boolean;
      base64: string;
    }>("ov_read_file_chunk", { filePath, offset: 0 });

    const totalSize = first.totalSize;
    currentFileName = first.fileName || currentFileName;
    el.fileName.textContent = currentFileName;
    el.fileName.title = filePath;
    el.fileMeta.textContent = formatBytes(totalSize);

    const assembled = new Uint8Array(totalSize);
    let offset = 0;
    const firstBytes = decodeBase64ToUint8Array(first.base64);
    assembled.set(firstBytes, offset);
    offset += firstBytes.byteLength;
    let done = first.done;

    while (!done && offset < totalSize) {
      const pct = Math.round((offset / totalSize) * 100);
      showLoading(
        "正在分片读取大工作簿…",
        `${formatBytes(offset)} / ${formatBytes(totalSize)} (${pct}%)`,
        pct
      );
      const chunk = await callToolJson<{ done: boolean; base64: string }>(
        "ov_read_file_chunk",
        { filePath, offset }
      );
      const b = decodeBase64ToUint8Array(chunk.base64);
      assembled.set(b, offset);
      offset += b.byteLength;
      done = chunk.done || b.byteLength === 0;
    }

    showLoading("正在解析工作表数据…", currentFileName);
    await new Promise((r) => setTimeout(r, 20));
    applyWorkbookBytes(assembled, currentFileName, keepState);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`分片读取失败：${msg}`);
  }
}

async function loadBrowserFile(file: File) {
  currentLocalPath = null;
  showLoading("正在解析本地工作簿…", `${file.name} (${formatBytes(file.size)})`);
  try {
    const ab = await file.arrayBuffer();
    applyWorkbookBytes(new Uint8Array(ab), file.name);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`解析失败：${msg}`);
  }
}

async function showLargeFilePanel(
  reasonText?: string,
  customSearchPath?: string,
  preferLargeOnly = false
) {
  renderLargeFilePicker({
    overlayEl: el.stateOverlay,
    badgeText: "大文件突破模式（突破 10 MiB 限制）",
    defaultTitle: "Excel 工作簿",
    fileName: currentFileName,
    reasonText:
      reasonText || "文件超出默认 10 MiB 通道上限，可通过分片直读或本地拖入预览。",
    customSearchPath,
    preferLargeOnly,
    extRegex: /\.(xlsx|xlsm|xls)$/i,
    acceptAttr: ".xlsx,.xlsm,.xls",
    dropLabel: "点击选择本地 .xlsx / .xlsm / .xls 工作簿，或直接拖拽到此处",
    pathPlaceholder: "例如 /path/to/Data.xlsx 或 D:\\Docs\\Project",
    callTool: callToolJson,
    actions: [
      {
        label: "分片直读渲染",
        variant: "primary",
        onClick: (m) => void loadLocalFileChunked(m.path),
      },
      {
        label: "本机 Excel 打开",
        variant: "ghost",
        onClick: (m) => void callToolJson("ov_open_external", { filePath: m.path }),
      },
    ],
    onBrowserFile: (f) => void loadBrowserFile(f),
  });
}

el.tableHost.addEventListener("click", (e) => {
  const td = (e.target as HTMLElement).closest("td[data-addr]") as HTMLTableCellElement | null;
  if (!td || !workbook || !activeSheetName) return;
  for (const s of el.tableHost.querySelectorAll("td.selected")) {
    s.classList.remove("selected");
  }
  td.classList.add("selected");
  const addr = td.dataset.addr || "";
  const ws = workbook.Sheets[activeSheetName];
  const cell = ws?.[addr];
  el.cellAddr.textContent = addr;
  if (!cell) {
    el.cellFormula.value = "";
  } else if (cell.f) {
    const formatted = XLSX.utils.format_cell(cell);
    el.cellFormula.value = formatted ? `=${cell.f}   ➜   ${formatted}` : `=${cell.f}   （未缓存计算值）`;
  } else {
    el.cellFormula.value = XLSX.utils.format_cell(cell);
  }
});

async function tryBindLocalWorkbookPath(fileName: string, exactSize?: number) {
  if (currentLocalPath || !fileName) return;
  try {
    const located = await callToolJson<{ matches: LocatedFile[] }>("ov_locate_file", {
      filename: fileName,
    });
    const activeMatches = located.matches.filter((m) => !isLikelyArchivePath(m.path));
    const pool = activeMatches.length > 0 ? activeMatches : located.matches;
    if (typeof exactSize === "number" && exactSize > 0) {
      const exact = pool.find((m) => m.sizeBytes === exactSize);
      if (exact) {
        currentLocalPath = exact.path;
        fileDrawer?.renderActiveHighlight();
        return;
      }
    }
    if (pool.length === 1) {
      currentLocalPath = pool[0].path;
      fileDrawer?.renderActiveHighlight();
    }
  } catch {
    // ignore locator errors
  }
}

async function loadFile(file: FilePayload | null | undefined) {
  if (!file?.resourceUri) return;
  if (loadingUri === file.resourceUri) return;
  if (loadedUri === file.resourceUri && workbook) return;

  loadingUri = file.resourceUri;
  const myGen = ++loadGeneration;
  loadedUri = file.resourceUri;
  currentLocalPath = decodeFileUriToLocalPath(file.resourceUri);
  currentFileName = file.name || "workbook.xlsx";
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentLocalPath || currentFileName;
  el.fileMeta.textContent = "读取中…";
  showLoading("正在解析 Excel 工作簿…", currentFileName);

  try {
    const result = await app.readServerResource({ uri: file.resourceUri });
    if (myGen !== loadGeneration) return;
    const first = result?.contents?.[0];
    if (!first) throw new Error("宿主未返回文件内容。");

    let bytes: Uint8Array;
    if ("blob" in first && typeof first.blob === "string") {
      bytes = decodeBase64ToUint8Array(first.blob);
    } else if ("text" in first && typeof first.text === "string") {
      bytes = new TextEncoder().encode(first.text);
    } else {
      throw new Error("宿主返回了不支持的资源内容格式。");
    }

    applyWorkbookBytes(bytes, currentFileName);
    if (!currentLocalPath && bytes.byteLength > 0) {
      void tryBindLocalWorkbookPath(currentFileName, bytes.byteLength);
    }
  } catch (err) {
    if (myGen !== loadGeneration) return;
    loadedUri = null;
    const msg = err instanceof Error ? err.message : String(err);
    const isTooLarge = /10\s*m|size|limit|large|exceed|too big|failed to read antigravity-file/i.test(msg);
    el.fileMeta.textContent = isTooLarge ? "> 10 MiB" : "直读受限";
    void showLargeFilePanel(
      isTooLarge
        ? `该工作簿疑似超过 Antigravity 默认 10 MiB 上限（${msg}），已自动优先筛选 > 10 MiB 的同名工作簿：`
        : `默认通道未能直接读取（${msg}）。你可以通过下方大文件通道继续预览：`,
      undefined,
      isTooLarge
    );
  } finally {
    if (loadingUri === file.resourceUri) {
      loadingUri = null;
    }
  }
}

function extractFileFromInput(args: unknown): FilePayload | null {
  if (!args || typeof args !== "object") return null;
  const rec = args as Record<string, unknown>;
  if (rec.file && typeof rec.file === "object") {
    const f = rec.file as Record<string, unknown>;
    if (typeof f.resourceUri === "string") {
      return {
        name: typeof f.name === "string" ? f.name : undefined,
        resourceUri: f.resourceUri,
      };
    }
  }
  return null;
}

function handleIncomingFile(file: FilePayload | null) {
  if (!file?.resourceUri) return;
  pendingFile = file;
  if (connected) {
    void loadFile(file);
  }
}

function applyTheme(ctx: ReturnType<App["getHostContext"]>) {
  if (!ctx) return;
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

let searchTimer: number | undefined;
el.searchInput.addEventListener("input", () => {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => {
    searchQuery = el.searchInput.value;
    currentPage = 0;
    renderActiveSheet();
  }, 180);
});

el.searchInput.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    el.searchInput.value = "";
    searchQuery = "";
    currentPage = 0;
    renderActiveSheet();
    el.searchInput.blur();
  }
});

el.btnFilterOnly.addEventListener("click", () => {
  filterOnly = !filterOnly;
  el.btnFilterOnly.classList.toggle("active", filterOnly);
  currentPage = 0;
  renderActiveSheet();
});

el.btnPrevPage.addEventListener("click", () => {
  if (currentPage > 0) {
    currentPage--;
    renderActiveSheet();
    (el.tableWrap || el.tableHost).scrollTop = 0;
  }
});

el.btnNextPage.addEventListener("click", () => {
  if (currentPage < totalPagesCount - 1) {
    currentPage++;
    renderActiveSheet();
    (el.tableWrap || el.tableHost).scrollTop = 0;
  }
});

el.pageJump?.addEventListener("focus", () => el.pageJump.select());
el.pageJump?.addEventListener("change", () => {
  const n = Math.floor(Number(el.pageJump.value));
  if (Number.isFinite(n) && n >= 1) {
    currentPage = Math.min(totalPagesCount - 1, Math.max(0, n - 1));
    renderActiveSheet();
    (el.tableWrap || el.tableHost).scrollTop = 0;
  } else {
    el.pageJump.value = String(currentPage + 1);
  }
});
el.pageJump?.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    el.pageJump.value = String(currentPage + 1);
    el.pageJump.blur();
  }
});

el.btnCopyTsv.addEventListener("click", async () => {
  if (!workbook || !activeSheetName) return;
  const ws = workbook.Sheets[activeSheetName];
  if (!ws) return;
  const tsv = XLSX.utils.sheet_to_csv(ws, { FS: "\t" });
  let ok = false;
  try {
    await navigator.clipboard.writeText(tsv);
    ok = true;
  } catch {
    try {
      const ta = document.createElement("textarea");
      ta.value = tsv;
      ta.style.position = "fixed";
      ta.style.opacity = "0";
      document.body.appendChild(ta);
      ta.select();
      ok = document.execCommand("copy");
      ta.remove();
    } catch {
      ok = false;
    }
  }
  const prev = el.btnCopyTsv.textContent;
  el.btnCopyTsv.textContent = ok ? "已复制" : "复制失败";
  setTimeout(() => {
    el.btnCopyTsv.textContent = prev || "复制表格";
  }, 1500);
});

async function refreshCurrentFile() {
  void fileDrawer?.refreshIfOpen();
  if (refreshBusy) return;
  if (!currentLocalPath && !loadedUri && !pendingFile?.resourceUri) return;
  refreshBusy = true;
  el.btnRefresh.disabled = true;
  const prevBtnText = el.btnRefresh.textContent || "刷新";
  el.btnRefresh.textContent = "刷新中…";

  try {
    if (!currentLocalPath && currentFileName) {
      await tryBindLocalWorkbookPath(currentFileName, currentByteSize || undefined);
    }

    if (currentLocalPath) {
      await loadLocalFileChunked(currentLocalPath, true);
    } else {
      const target = pendingFile || (loadedUri ? { name: currentFileName, resourceUri: loadedUri } : null);
      if (target?.resourceUri) {
        const result = await app.readServerResource({ uri: target.resourceUri });
        const first = result?.contents?.[0];
        if (!first) throw new Error("宿主未返回文件内容。");
        let bytes: Uint8Array;
        if ("blob" in first && typeof first.blob === "string") {
          bytes = decodeBase64ToUint8Array(first.blob);
        } else if ("text" in first && typeof first.text === "string") {
          bytes = new TextEncoder().encode(first.text);
        } else {
          throw new Error("宿主返回了不支持的资源内容格式。");
        }
        applyWorkbookBytes(bytes, currentFileName || target.name || "workbook.xlsx", true);
      }
    }

    const now = new Date();
    const pad = (n: number) => String(n).padStart(2, "0");
    el.statusRight.textContent = `已刷新 ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())} · Office Viewer v1.8.1`;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    el.statusRight.textContent = `刷新失败：${msg}`;
  } finally {
    refreshBusy = false;
    el.btnRefresh.disabled = false;
    el.btnRefresh.textContent = prevBtnText;
  }
}

el.btnRefresh.addEventListener("click", () => {
  void refreshCurrentFile();
});

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    el.searchInput.focus();
    el.searchInput.select();
  } else if (e.key === "F5" || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "r")) {
    e.preventDefault();
    void refreshCurrentFile();
  }
});

const app = new App(
  { name: "OfficeExcelViewer", version: "1.8.1" },
  {},
  { autoResize: false }
);

async function openUriInSidePane(fileUri: string): Promise<boolean> {
  try {
    const result = await app.request(
      {
        method: "com.google.antigravity/toggle-aux-pane",
        params: { tabType: "fileView", uri: fileUri },
      },
      ToggleAuxPaneResultSchema
    );
    return !result?.isError;
  } catch {
    return false;
  }
}

fileDrawer = createLiveFileDrawer({
  category: "xlsx",
  categoryLabel: "Excel",
  containerEl: el.mainArea,
  toggleBtnEl: el.btnFiles,
  getCurrentPath: () => currentLocalPath,
  callTool: callToolJson,
  onSelectSameCategory: async (entry) => {
    loadedUri = null;
    await loadLocalFileChunked(entry.path, false);
  },
  onOpenOtherInSidePane: openUriInSidePane,
  onNotify: (msg) => {
    el.statusLeft.textContent = msg;
  },
});

app.ontoolinput = (params) => {
  handleIncomingFile(extractFileFromInput(params?.arguments));
};

app.ontoolresult = (result) => {
  handleIncomingFile(extractFileFromInput(result?.structuredContent));
};

app.onhostcontextchanged = (ctx) => {
  applyTheme(ctx);
};

async function boot() {
  showLoading("正在连接 Antigravity…");
  try {
    await app.connect();
    connected = true;
    applyTheme(app.getHostContext());
    if (pendingFile) {
      await loadFile(pendingFile);
    } else {
      void showLargeFilePanel("点击文件树中的 .xlsx / .xlsm / .xls 自动预览，或直接在此选择/拖入大工作簿。");
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`宿主连接异常：${msg}`);
  }
}

void boot();

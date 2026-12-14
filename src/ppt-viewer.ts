import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import { z } from "zod/v4";
import { renderLargeFilePicker, type LocatedFile } from "./large-file-picker";
import { createLiveFileDrawer, type LiveFileDrawerController } from "./live-file-drawer";

interface FilePayload {
  name?: string;
  resourceUri?: string;
}

interface SlideMeta {
  index: number;
  file: string;
  title: string;
  text: string;
  notes: string;
}

interface PptManifest {
  cacheKey: string;
  fileName: string;
  slideCount: number;
  widthPx: number;
  heightPx: number;
  engine: string;
  cached?: boolean;
  sourcePath?: string | null;
  slides: SlideMeta[];
}

const ToggleAuxPaneResultSchema = z
  .object({ isError: z.boolean().optional() })
  .passthrough();

const el = {
  badgePpt: document.getElementById("badge-ppt") as HTMLSpanElement,
  fileName: document.getElementById("file-name") as HTMLSpanElement,
  fileMeta: document.getElementById("file-meta") as HTMLSpanElement,
  btnFiles: document.getElementById("btn-files") as HTMLButtonElement,
  btnThumbs: document.getElementById("btn-thumbs") as HTMLButtonElement,
  btnGrid: document.getElementById("btn-grid") as HTMLButtonElement,
  btnPrev: document.getElementById("btn-prev") as HTMLButtonElement,
  slideJump: document.getElementById("slide-jump") as HTMLInputElement,
  slideTotal: document.getElementById("slide-total") as HTMLSpanElement,
  btnNext: document.getElementById("btn-next") as HTMLButtonElement,
  btnZoomOut: document.getElementById("btn-zoom-out") as HTMLButtonElement,
  btnZoomFit: document.getElementById("btn-zoom-fit") as HTMLButtonElement,
  btnZoomIn: document.getElementById("btn-zoom-in") as HTMLButtonElement,
  btnRefresh: document.getElementById("btn-refresh") as HTMLButtonElement,
  btnNotes: document.getElementById("btn-notes") as HTMLButtonElement,
  btnCopySlide: document.getElementById("btn-copy-slide") as HTMLButtonElement,
  btnPptPdf: document.getElementById("btn-ppt-pdf") as HTMLButtonElement,
  btnSearchToggle: document.getElementById("btn-search-toggle") as HTMLButtonElement,
  searchBar: document.getElementById("search-bar") as HTMLDivElement,
  searchInput: document.getElementById("search-input") as HTMLInputElement,
  searchCount: document.getElementById("search-count") as HTMLSpanElement,
  btnSearchPrev: document.getElementById("btn-search-prev") as HTMLButtonElement,
  btnSearchNext: document.getElementById("btn-search-next") as HTMLButtonElement,
  btnSearchClose: document.getElementById("btn-search-close") as HTMLButtonElement,
  noticeBanner: document.getElementById("notice-banner") as HTMLDivElement,
  noticeText: document.getElementById("notice-text") as HTMLSpanElement,
  noticeActions: document.getElementById("notice-actions") as HTMLSpanElement,
  noticeClose: document.getElementById("notice-close") as HTMLButtonElement,
  workspace: (document.getElementById("workspace") ||
    document.querySelector(".workspace")) as HTMLDivElement,
  thumbBackdrop: document.getElementById("thumb-backdrop") as HTMLDivElement,
  thumbSidebar: document.getElementById("thumb-sidebar") as HTMLElement,
  thumbList: document.getElementById("thumb-list") as HTMLDivElement,
  stageWrap: document.getElementById("stage-wrap") as HTMLDivElement,
  slideStage: document.getElementById("slide-stage") as HTMLDivElement,
  gridView: document.getElementById("grid-view") as HTMLDivElement,
  notesPane: document.getElementById("notes-pane") as HTMLElement,
  notesTabNotes: document.getElementById("notes-tab-notes") as HTMLButtonElement,
  notesTabText: document.getElementById("notes-tab-text") as HTMLButtonElement,
  notesBody: document.getElementById("notes-body") as HTMLDivElement,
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
let currentBytes: Uint8Array | null = null;
let manifest: PptManifest | null = null;
let currentSlide = 1;
let thumbsVisible = window.innerWidth > 680;
let searchOpen = false;
let gridMode = false;
let notesVisible = false;
let notesTab: "notes" | "text" = "notes";
let zoomMode: "fit" | "manual" = "fit";
let zoomPct = 100;
let pdfBusy = false;
let refreshBusy = false;

let matchedSlideIndices: number[] = [];
let matchedPtr = -1;
let fileDrawer: LiveFileDrawerController | null = null;

// Concurrency-limited queue (max 2 in-flight) to stay well within Antigravity's 4 concurrent tools/call cap
const slideImgCache = new Map<string, string>(); // key `${cacheKey}:${index}` -> data URL
const slideInFlight = new Map<string, Promise<string>>();
const rpcQueue: Array<{
  priority: boolean;
  run: () => Promise<void>;
}> = [];
let activeRpcCount = 0;

function enqueueRpc<T>(fn: () => Promise<T>, priority = false): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const item = {
      priority,
      run: async () => {
        try {
          resolve(await fn());
        } catch (err) {
          reject(err);
        } finally {
          activeRpcCount--;
          drainRpcQueue();
        }
      },
    };
    if (priority) {
      rpcQueue.unshift(item);
    } else {
      rpcQueue.push(item);
    }
    drainRpcQueue();
  });
}

function drainRpcQueue() {
  while (activeRpcCount < 2 && rpcQueue.length > 0) {
    const next = rpcQueue.shift()!;
    activeRpcCount++;
    void next.run();
  }
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatTime(iso: string): string {
  try {
    const d = new Date(iso);
    const pad = (n: number) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch {
    return iso;
  }
}

function decodeBase64ToUint8Array(base64: string): Uint8Array {
  const bin = atob(base64);
  const len = bin.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) out[i] = bin.charCodeAt(i);
  return out;
}

function encodeUint8ArrayToBase64(bytes: Uint8Array): string {
  let bin = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    const slice = bytes.subarray(i, Math.min(i + step, bytes.length));
    bin += String.fromCharCode(...slice);
  }
  return btoa(bin);
}

function randomHex(len = 24): string {
  const arr = new Uint8Array(len / 2);
  crypto.getRandomValues(arr);
  return [...arr].map((b) => b.toString(16).padStart(2, "0")).join("");
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function getFileExt(name: string): string {
  const m = name.toLowerCase().match(/(\.[a-z0-9]+)$/);
  return m ? m[1] : ".pptx";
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

function showNotice(
  message: string,
  actions: { label: string; primary?: boolean; onClick: () => void }[] = [],
  tone: "warn" | "info" | "success" = "info"
) {
  el.noticeBanner.dataset.tone = tone;
  el.noticeText.textContent = message;
  el.noticeActions.innerHTML = "";
  for (const act of actions) {
    const btn = document.createElement("button");
    btn.className = act.primary ? "notice-btn primary" : "notice-btn";
    btn.textContent = act.label;
    btn.addEventListener("click", act.onClick);
    el.noticeActions.appendChild(btn);
  }
  el.noticeBanner.classList.remove("hidden");
}

function hideNotice() {
  el.noticeBanner.classList.add("hidden");
}

async function callToolJson<T>(
  name: string,
  args: Record<string, unknown>,
  priority = true
): Promise<T> {
  return enqueueRpc(async () => {
    const res = await app.callServerTool({ name, arguments: args });
    if (res.isError) {
      const msg =
        (res.structuredContent as { error?: string } | undefined)?.error ||
        (res.content?.[0] && "text" in res.content[0] ? res.content[0].text : "Tool call failed");
      throw new Error(msg);
    }
    return (res.structuredContent ?? {}) as T;
  }, priority);
}

async function fetchSlideUrl(cacheKey: string, index: number, priority = false): Promise<string> {
  const key = `${cacheKey}:${index}`;
  const cached = slideImgCache.get(key);
  if (cached) return cached;
  const inflight = slideInFlight.get(key);
  if (inflight) return inflight;

  const p = callToolJson<{ base64: string; mimeType: string }>(
    "ov_get_ppt_slide",
    { cacheKey, index },
    priority
  )
    .then((res) => {
      const url = `data:${res.mimeType || "image/png"};base64,${res.base64}`;
      slideImgCache.set(key, url);
      return url;
    })
    .finally(() => {
      slideInFlight.delete(key);
    });

  slideInFlight.set(key, p);
  return p;
}

async function stageBytesToServer(bytes: Uint8Array, ext: string): Promise<string> {
  const token = randomHex(24);
  const step = 480 * 1024;
  const total = bytes.byteLength;
  for (let off = 0; off < total; off += step) {
    const end = Math.min(off + step, total);
    const pct = Math.round((end / total) * 100);
    showLoading(
      "正在向本地 PowerPoint 引擎传输演示文稿…",
      `${formatBytes(end)} / ${formatBytes(total)} (${pct}%)`,
      pct
    );
    await callToolJson("ov_stage_temp_chunk", {
      token,
      ext,
      base64: encodeUint8ArrayToBase64(bytes.subarray(off, end)),
      reset: off === 0,
    });
  }
  return token;
}

function updateControls() {
  const total = manifest?.slideCount || 0;
  el.slideTotal.textContent = `/ ${total}`;
  el.slideJump.value = total ? String(currentSlide) : "0";
  el.slideJump.max = String(Math.max(1, total));
  el.btnPrev.disabled = !manifest || currentSlide <= 1;
  el.btnNext.disabled = !manifest || currentSlide >= total;
  el.btnPptPdf.disabled = pdfBusy || (!currentLocalPath && !currentBytes);
  el.btnPptPdf.textContent = pdfBusy ? "转换中…" : "高保真 PDF";
  el.btnThumbs.classList.toggle("active", thumbsVisible && !gridMode);
  el.btnGrid.classList.toggle("active", gridMode);
  el.btnNotes.classList.toggle("active", notesVisible);
  el.btnSearchToggle?.classList.toggle("active", searchOpen);
  el.searchBar?.classList.toggle("hidden", !searchOpen);
  const showThumbs = thumbsVisible && !gridMode && Boolean(manifest);
  el.thumbSidebar.classList.toggle("hidden", !showThumbs);
  el.thumbBackdrop?.classList.toggle("open", showThumbs && window.innerWidth <= 680);
  el.notesPane.classList.toggle("hidden", !notesVisible || !manifest);
  el.slideStage.classList.toggle("hidden", gridMode);
  el.gridView.classList.toggle("hidden", !gridMode);
  el.btnZoomFit.textContent = zoomMode === "fit" ? "适屏" : `${zoomPct}%`;
}

function updateNotesPane() {
  if (!manifest) return;
  const s = manifest.slides[currentSlide - 1];
  if (!s) return;
  el.notesTabNotes.classList.toggle("active", notesTab === "notes");
  el.notesTabText.classList.toggle("active", notesTab === "text");
  const content = notesTab === "notes" ? s.notes : s.text;
  if (content && content.trim()) {
    el.notesBody.textContent = content;
    el.notesBody.classList.remove("empty");
  } else {
    el.notesBody.textContent =
      notesTab === "notes" ? "本页无演讲者备注。" : "本页未提取到可复制文本（可能为纯图片页面）。";
    el.notesBody.classList.add("empty");
  }
}

function applyStageZoom() {
  const img = el.slideStage.querySelector("img.stage-img") as HTMLImageElement | null;
  if (!img || !manifest) return;
  if (zoomMode === "fit") {
    img.style.width = "";
    img.style.maxWidth = "100%";
    img.style.maxHeight = "100%";
  } else {
    const baseW = Math.min(manifest.widthPx || 1280, Math.max(640, el.stageWrap.clientWidth - 40));
    img.style.maxWidth = "none";
    img.style.maxHeight = "none";
    img.style.width = `${Math.round((baseW * zoomPct) / 100)}px`;
  }
  el.btnZoomFit.textContent = zoomMode === "fit" ? "适屏" : `${zoomPct}%`;
}

async function showSlide(index: number) {
  if (!manifest || manifest.slideCount === 0) return;
  const clamped = Math.max(1, Math.min(manifest.slideCount, index));
  currentSlide = clamped;
  updateControls();
  updateNotesPane();

  // Highlight active thumbnail
  for (const item of el.thumbList.querySelectorAll<HTMLElement>(".thumb-item")) {
    const idx = Number(item.dataset.index);
    const active = idx === currentSlide;
    item.classList.toggle("active", active);
    if (active) {
      item.scrollIntoView({ block: "nearest", behavior: "smooth" });
    }
  }

  const s = manifest.slides[currentSlide - 1];
  const ratio = `${manifest.widthPx}×${manifest.heightPx}`;
  el.statusLeft.textContent = `第 ${currentSlide} / ${manifest.slideCount} 页${s?.title ? ` · ${s.title}` : ""} (${ratio})`;

  const cachedUrl = slideImgCache.get(`${manifest.cacheKey}:${currentSlide}`);
  if (cachedUrl) {
    renderStageImage(cachedUrl, s?.title || `Slide ${currentSlide}`);
  } else {
    el.slideStage.innerHTML = `<div class="stage-loading"><div class="spinner"></div><div>加载第 ${currentSlide} 页…</div></div>`;
    try {
      const url = await fetchSlideUrl(manifest.cacheKey, currentSlide, true);
      if (currentSlide === clamped) {
        renderStageImage(url, s?.title || `Slide ${currentSlide}`);
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      el.slideStage.innerHTML = `<div class="stage-loading">加载第 ${currentSlide} 页失败：${escapeHtml(msg)}</div>`;
    }
  }

  // Gently preload next & previous slides
  if (currentSlide + 1 <= manifest.slideCount) {
    void fetchSlideUrl(manifest.cacheKey, currentSlide + 1, false).catch(() => {});
  }
  if (currentSlide - 1 >= 1) {
    void fetchSlideUrl(manifest.cacheKey, currentSlide - 1, false).catch(() => {});
  }
}

function renderStageImage(url: string, alt: string) {
  el.slideStage.innerHTML = "";
  const img = document.createElement("img");
  img.className = "stage-img";
  img.src = url;
  img.alt = alt;
  img.draggable = false;
  el.slideStage.appendChild(img);
  applyStageZoom();
}

let thumbObserver: IntersectionObserver | null = null;

function attachLazyThumb(imgEl: HTMLImageElement, cacheKey: string, index: number) {
  const key = `${cacheKey}:${index}`;
  const cached = slideImgCache.get(key);
  if (cached) {
    imgEl.src = cached;
    imgEl.classList.add("loaded");
    return;
  }
  imgEl.dataset.cacheKey = cacheKey;
  imgEl.dataset.slideIdx = String(index);
  thumbObserver?.observe(imgEl);
}

function buildSlideLists() {
  if (!manifest) return;
  thumbObserver?.disconnect();
  thumbObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const img = entry.target as HTMLImageElement;
        thumbObserver?.unobserve(img);
        const ck = img.dataset.cacheKey;
        const idx = Number(img.dataset.slideIdx);
        if (!ck || !idx) continue;
        void fetchSlideUrl(ck, idx, false)
          .then((url) => {
            img.src = url;
            img.classList.add("loaded");
          })
          .catch(() => {});
      }
    },
    { rootMargin: "200px" }
  );

  el.thumbList.innerHTML = "";
  el.gridView.innerHTML = "";
  const aspect = manifest.heightPx && manifest.widthPx ? manifest.heightPx / manifest.widthPx : 9 / 16;

  for (const s of manifest.slides) {
    // Filmstrip thumb
    const item = document.createElement("button");
    item.className = "thumb-item";
    item.dataset.index = String(s.index);
    item.title = s.title ? `${s.index}. ${s.title}` : `第 ${s.index} 页`;
    item.innerHTML = `
      <span class="thumb-num">${s.index}</span>
      <span class="thumb-frame" style="aspect-ratio:${(1 / aspect).toFixed(4)}">
        <img class="thumb-img" alt="Slide ${s.index}" />
      </span>
    `;
    const tImg = item.querySelector("img") as HTMLImageElement;
    attachLazyThumb(tImg, manifest.cacheKey, s.index);
    item.addEventListener("click", () => {
      gridMode = false;
      if (window.innerWidth <= 680) {
        thumbsVisible = false;
      }
      void showSlide(s.index);
    });
    el.thumbList.appendChild(item);

    // Grid overview card
    const card = document.createElement("button");
    card.className = "grid-card";
    card.dataset.index = String(s.index);
    card.innerHTML = `
      <div class="grid-frame" style="aspect-ratio:${(1 / aspect).toFixed(4)}">
        <img class="thumb-img" alt="Slide ${s.index}" />
      </div>
      <div class="grid-caption"><span class="grid-num">${s.index}</span><span class="grid-title">${escapeHtml(s.title || `第 ${s.index} 页`)}</span></div>
    `;
    const gImg = card.querySelector("img") as HTMLImageElement;
    attachLazyThumb(gImg, manifest.cacheKey, s.index);
    card.addEventListener("click", () => {
      gridMode = false;
      void showSlide(s.index);
    });
    el.gridView.appendChild(card);
  }
}

function runDeckSearch(raw: string) {
  matchedSlideIndices = [];
  matchedPtr = -1;
  for (const b of el.thumbList.querySelectorAll(".thumb-item.match")) b.classList.remove("match");
  for (const c of el.gridView.querySelectorAll(".grid-card.match")) c.classList.remove("match");

  const q = raw.trim().toLowerCase();
  if (!q || !manifest) {
    el.searchCount.textContent = "";
    return;
  }

  for (const s of manifest.slides) {
    const hay = `${s.title}\n${s.text}\n${s.notes}`.toLowerCase();
    if (hay.includes(q)) {
      matchedSlideIndices.push(s.index);
      el.thumbList.querySelector(`.thumb-item[data-index="${s.index}"]`)?.classList.add("match");
      el.gridView.querySelector(`.grid-card[data-index="${s.index}"]`)?.classList.add("match");
    }
  }

  if (matchedSlideIndices.length > 0) {
    jumpMatch(0);
  } else {
    el.searchCount.textContent = "0 页";
  }
}

function jumpMatch(nextPtr: number) {
  if (!matchedSlideIndices.length) return;
  matchedPtr = (nextPtr + matchedSlideIndices.length) % matchedSlideIndices.length;
  el.searchCount.textContent = `${matchedPtr + 1} / ${matchedSlideIndices.length}`;
  gridMode = false;
  void showSlide(matchedSlideIndices[matchedPtr]);
}

async function renderDeckFromServer(params: {
  filePath?: string;
  stagedToken?: string;
  fileName: string;
  forceRefresh?: boolean;
  initialSlide?: number;
}) {
  showLoading(
    "正在渲染高清幻灯片…",
    `${params.fileName}（首次渲染约需 3–12 秒，后续命中本地缓存秒开）`
  );
  try {
    if (params.forceRefresh) {
      slideImgCache.clear();
      slideInFlight.clear();
    }
    const res = await callToolJson<PptManifest>("ov_render_ppt_slides", {
      filePath: params.filePath || undefined,
      stagedToken: params.stagedToken || undefined,
      fileName: params.fileName,
      forceRefresh: Boolean(params.forceRefresh),
    });
    manifest = res;
    if (res.sourcePath) currentLocalPath = res.sourcePath;
    currentFileName = res.fileName || params.fileName;
    el.fileName.textContent = currentFileName;
    el.badgePpt.textContent = getFileExt(currentFileName).replace(".", "").toUpperCase();
    el.statusRight.textContent = `${res.cached ? "命中本地缓存" : res.engine} · Office Viewer v1.7.0`;

    hideOverlay();
    buildSlideLists();
    updateControls();
    const targetSlide = params.initialSlide
      ? Math.max(1, Math.min(res.slideCount, params.initialSlide))
      : 1;
    await showSlide(targetSlide);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (/LO_PDF_ONLY/i.test(msg)) {
      el.stateOverlay.classList.remove("hidden");
      el.stateOverlay.innerHTML = `
        <div class="state-card">
          <div class="state-badge">检测到 LibreOffice · 可直接导出 PDF 预览</div>
          <div class="state-title">${escapeHtml(params.fileName)}</div>
          <div class="state-sub">当前环境未安装 Microsoft PowerPoint 及 PDF 切图工具（pdftoppm / mutool / gs），但已检测到本机 LibreOffice。你可以一键导出高保真 PDF 在右侧栏原生打开，或安装 <code>poppler</code>（macOS: <code>brew install poppler</code>，Ubuntu: <code>sudo apt install poppler-utils</code>）开启逐页缩略图预览。</div>
          <div style="display:flex;gap:8px;justify-content:center;flex-wrap:wrap;margin-top:14px;">
            <button id="act-lo-pdf" class="btn-primary">用 LibreOffice 导出高保真 PDF 在侧栏打开</button>
            ${params.filePath ? `<button id="act-lo-open" class="btn-secondary">用系统默认程序打开</button>` : ""}
          </div>
        </div>
      `;
      document.getElementById("act-lo-pdf")?.addEventListener("click", () => {
        void triggerPptPdfPreview(params.filePath, false);
      });
      if (params.filePath) {
        document.getElementById("act-lo-open")?.addEventListener("click", () => {
          void callToolJson("ov_open_external", { filePath: params.filePath });
        });
      }
      return;
    }
    void showLargeFilePanel(`演示文稿渲染失败：${msg}`);
  }
}

async function openPdfInAntigravity(pdfUri: string): Promise<boolean> {
  try {
    const result = await app.request(
      {
        method: "com.google.antigravity/toggle-aux-pane",
        params: { tabType: "fileView", uri: pdfUri },
      },
      ToggleAuxPaneResultSchema
    );
    return !result?.isError;
  } catch {
    return false;
  }
}

async function triggerPptPdfPreview(explicitPath?: string, saveBesideOriginal = false) {
  if (pdfBusy) return;
  pdfBusy = true;
  updateControls();

  const overlayWasVisible = !el.stateOverlay.classList.contains("hidden");
  try {
    const targetPath = explicitPath || currentLocalPath || "";
    let stagedToken = "";
    if (!targetPath && currentBytes) {
      stagedToken = await stageBytesToServer(currentBytes, getFileExt(currentFileName));
    }
    if (!targetPath && !stagedToken) {
      throw new Error("未找到可转换的演示文稿来源。");
    }

    if (overlayWasVisible) {
      showLoading("正在调用本机 PowerPoint 导出高保真 PDF…", currentFileName);
    } else {
      el.statusRight.textContent = "PowerPoint 导出 PDF 中…";
    }

    const conv = await callToolJson<{
      pdfPath: string;
      pdfUri: string;
      sizeBytes: number;
      cached: boolean;
      engine: string;
    }>("ov_convert_ppt_to_pdf", {
      filePath: targetPath || undefined,
      stagedToken: stagedToken || undefined,
      fileName: currentFileName || "presentation.pptx",
      saveBesideOriginal,
      forceRefresh: refreshBusy,
    });

    const opened = await openPdfInAntigravity(conv.pdfUri);
    if (opened) {
      if (overlayWasVisible && !manifest) {
        void showLargeFilePanel(`高保真 PDF 已在右侧栏打开（${formatBytes(conv.sizeBytes)}）。你也可以点击下方直接在本页逐页预览。`);
      } else {
        showNotice(
          `已在右侧栏打开高保真 PDF（${formatBytes(conv.sizeBytes)}${conv.cached ? " · 命中缓存" : ` · ${conv.engine}`}）。`,
          [
            {
              label: "用系统阅读器打开",
              onClick: () => void callToolJson("ov_open_external", { filePath: conv.pdfPath }),
            },
          ],
          "success"
        );
      }
    } else {
      const actions: { label: string; primary?: boolean; onClick: () => void }[] = [];
      if (targetPath && !saveBesideOriginal) {
        actions.push({
          label: "在原目录生成同名 PDF 并侧栏打开",
          primary: true,
          onClick: () => void triggerPptPdfPreview(targetPath, true),
        });
      }
      actions.push({
        label: "用系统 PDF 阅读器打开",
        onClick: () => void callToolJson("ov_open_external", { filePath: conv.pdfPath }),
      });
      showNotice(
        `PDF 已生成（${formatBytes(conv.sizeBytes)}，路径：${conv.pdfPath}），Antigravity 限制侧栏直接打开工作区外缓存路径。`,
        actions,
        "info"
      );
      if (overlayWasVisible && !manifest) void showLargeFilePanel();
    }
    el.statusRight.textContent = "离线只读预览 · Office Viewer v1.8.0";
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    showNotice(`PowerPoint 导出 PDF 失败：${msg}`, [], "warn");
    if (overlayWasVisible && !manifest) void showLargeFilePanel(msg);
  } finally {
    pdfBusy = false;
    updateControls();
  }
}

async function loadBrowserFile(file: File) {
  currentFileName = file.name;
  currentLocalPath = null;
  el.fileName.textContent = file.name;
  el.fileMeta.textContent = formatBytes(file.size);
  el.badgePpt.textContent = getFileExt(file.name).replace(".", "").toUpperCase();
  hideNotice();

  try {
    if (file.size === 0) {
      manifest = null;
      el.statusLeft.textContent = "空白演示文稿（0 B）";
      el.stateOverlay.classList.remove("hidden");
      el.stateOverlay.innerHTML = `
        <div class="state-card">
          <div class="state-badge">空白演示文稿 · 0 B</div>
          <div class="state-title">${escapeHtml(file.name)}</div>
          <div class="state-sub">这是一个空白新建演示文稿（0 字节，尚未写入任何内容）。在 PowerPoint / WPS 中编辑并保存后重新打开或刷新即可预览。</div>
        </div>
      `;
      return;
    }
    showLoading("正在读取本地演示文稿…", `${file.name} (${formatBytes(file.size)})`);
    const ab = await file.arrayBuffer();
    currentBytes = new Uint8Array(ab);
    const token = await stageBytesToServer(currentBytes, getFileExt(file.name));
    await renderDeckFromServer({ stagedToken: token, fileName: file.name });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`处理本地文件失败：${msg}`);
  }
}

async function showLargeFilePanel(
  reasonText?: string,
  customSearchPath?: string,
  preferLargeOnly = false
) {
  renderLargeFilePicker({
    overlayEl: el.stateOverlay,
    badgeText: "PowerPoint 预览（支持 .pptx / .ppt 及 > 10 MiB 大文件）",
    defaultTitle: "PowerPoint 演示文稿",
    fileName: currentFileName,
    reasonText:
      reasonText ||
      "通过本机 PowerPoint 引擎 100% 原版画质逐页渲染，支持缩略图、备注、全文搜索与 PDF 导出。",
    customSearchPath,
    preferLargeOnly,
    extRegex: /\.(pptx|ppt)$/i,
    acceptAttr: ".pptx,.ppt",
    dropLabel: "点击选择本地 .pptx / .ppt，或直接拖拽到此处",
    pathPlaceholder: "例如 /path/to/Slides.pptx 或 D:\\Docs\\Project（自动去除首尾双引号）",
    callTool: (n, a) => callToolJson(n, a),
    actions: [
      {
        label: "高清逐页预览",
        variant: "primary",
        onClick: (m) => {
          currentLocalPath = m.path;
          currentFileName = m.name;
          el.fileMeta.textContent = formatBytes(m.sizeBytes);
          void renderDeckFromServer({ filePath: m.path, fileName: m.name });
        },
      },
      {
        label: "高保真 PDF",
        variant: "secondary",
        onClick: (m) => {
          currentLocalPath = m.path;
          currentFileName = m.name;
          void triggerPptPdfPreview(m.path, false);
        },
      },
      {
        label: "本机打开",
        variant: "ghost",
        onClick: (m) => void callToolJson("ov_open_external", { filePath: m.path }),
      },
    ],
    onBrowserFile: (f) => void loadBrowserFile(f),
  });
}

async function loadFile(file: FilePayload | null | undefined) {
  if (!file?.resourceUri) return;
  if (loadingUri === file.resourceUri) return;
  if (loadedUri === file.resourceUri && manifest) return;

  loadingUri = file.resourceUri;
  const myGen = ++loadGeneration;
  loadedUri = file.resourceUri;
  currentLocalPath = decodeFileUriToLocalPath(file.resourceUri);
  currentBytes = null;
  manifest = null;
  currentFileName = file.name || "presentation.pptx";
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentLocalPath || currentFileName;
  el.badgePpt.textContent = getFileExt(currentFileName).replace(".", "").toUpperCase();
  el.fileMeta.textContent = "读取中…";
  hideNotice();
  updateControls();
  showLoading("正在读取演示文稿…", currentFileName);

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

    currentBytes = bytes;
    el.fileMeta.textContent = formatBytes(bytes.byteLength);
    if (bytes.byteLength === 0) {
      manifest = null;
      updateControls();
      el.statusLeft.textContent = "空白演示文稿（0 B）";
      el.stateOverlay.classList.remove("hidden");
      el.stateOverlay.innerHTML = `
        <div class="state-card">
          <div class="state-badge">空白演示文稿 · 0 B</div>
          <div class="state-title">${escapeHtml(currentFileName)}</div>
          <div class="state-sub">这是一个空白新建演示文稿（0 字节，尚未写入任何内容）。在 PowerPoint / WPS / LibreOffice 中编辑并保存后，点击上方「刷新」（或按 F5）即可预览。</div>
        </div>
      `;
      return;
    }

    let exactPath = currentLocalPath || "";
    if (!exactPath) {
      try {
        const located = await callToolJson<{ matches: LocatedFile[] }>("ov_locate_file", {
          filename: currentFileName,
        });
        const nonArchive = located.matches.filter((m) => !isLikelyArchivePath(m.path));
        const pool = nonArchive.length > 0 ? nonArchive : located.matches;
        const exact = pool.find((m) => m.sizeBytes === bytes.byteLength);
        if (exact) {
          exactPath = exact.path;
          currentLocalPath = exact.path;
        } else if (pool.length === 1) {
          exactPath = pool[0].path;
          currentLocalPath = pool[0].path;
        }
      } catch {
        // fall back to staging
      }
    }

    if (exactPath) {
      fileDrawer?.renderActiveHighlight();
      await renderDeckFromServer({ filePath: exactPath, fileName: currentFileName });
    } else {
      const token = await stageBytesToServer(bytes, getFileExt(currentFileName));
      await renderDeckFromServer({ stagedToken: token, fileName: currentFileName });
    }
  } catch (err) {
    if (myGen !== loadGeneration) return;
    loadedUri = null;
    const msg = err instanceof Error ? err.message : String(err);
    const isTooLarge = /10\s*m|size|limit|large|exceed|too big|failed to read antigravity-file/i.test(msg);
    el.fileMeta.textContent = isTooLarge ? "> 10 MiB" : "大文件通道";
    void showLargeFilePanel(
      isTooLarge
        ? `该演示文稿疑似超过 Antigravity 默认 10 MiB 通道上限（${msg}），已自动优先筛选 > 10 MiB 的同名文件：`
        : `默认通道未能直接读取（${msg}）。可通过下方直接定位并高清预览：`,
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
  if (connected) void loadFile(file);
}

function applyTheme(ctx: ReturnType<App["getHostContext"]>) {
  if (!ctx) return;
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

// Wire controls
el.btnThumbs.addEventListener("click", () => {
  gridMode = false;
  thumbsVisible = !thumbsVisible;
  updateControls();
});
el.thumbBackdrop?.addEventListener("click", () => {
  thumbsVisible = false;
  updateControls();
});

function setSearchOpen(open: boolean) {
  searchOpen = open;
  updateControls();
  if (open) {
    requestAnimationFrame(() => {
      el.searchInput.focus();
      el.searchInput.select();
    });
  } else if (el.searchInput.value) {
    el.searchInput.value = "";
    runDeckSearch("");
  }
}

el.btnSearchToggle?.addEventListener("click", () => setSearchOpen(!searchOpen));
el.btnSearchClose?.addEventListener("click", () => setSearchOpen(false));
el.btnSearchPrev?.addEventListener("click", () => jumpMatch(matchedPtr - 1));
el.btnSearchNext?.addEventListener("click", () => jumpMatch(matchedPtr + 1));

el.btnGrid.addEventListener("click", () => {
  gridMode = !gridMode;
  updateControls();
});

el.btnPrev.addEventListener("click", () => void showSlide(currentSlide - 1));
el.btnNext.addEventListener("click", () => void showSlide(currentSlide + 1));

el.slideJump.addEventListener("focus", () => el.slideJump.select());
el.slideJump.addEventListener("change", () => {
  const n = Number(el.slideJump.value);
  if (Number.isFinite(n) && n >= 1) void showSlide(n);
  else el.slideJump.value = manifest?.slideCount ? String(currentSlide) : "0";
});
el.slideJump.addEventListener("keydown", (e) => {
  if (e.key === "Escape") {
    el.slideJump.value = manifest?.slideCount ? String(currentSlide) : "0";
    el.slideJump.blur();
  }
});

el.btnZoomOut.addEventListener("click", () => {
  zoomMode = "manual";
  zoomPct = Math.max(50, zoomPct - 15);
  applyStageZoom();
});
el.btnZoomIn.addEventListener("click", () => {
  zoomMode = "manual";
  zoomPct = Math.min(250, zoomPct + 15);
  applyStageZoom();
});
el.btnZoomFit.addEventListener("click", () => {
  if (zoomMode === "fit") {
    zoomMode = "manual";
    zoomPct = 100;
  } else {
    zoomMode = "fit";
    zoomPct = 100;
  }
  applyStageZoom();
});

el.btnNotes.addEventListener("click", () => {
  notesVisible = !notesVisible;
  updateControls();
  updateNotesPane();
});

el.notesTabNotes.addEventListener("click", () => {
  notesTab = "notes";
  updateNotesPane();
});
el.notesTabText.addEventListener("click", () => {
  notesTab = "text";
  updateNotesPane();
});

el.btnCopySlide.addEventListener("click", async () => {
  if (!manifest) return;
  const s = manifest.slides[currentSlide - 1];
  if (!s) return;
  const payload = [
    s.text ? s.text.trim() : "",
    s.notes ? `\n--- 演讲者备注 ---\n${s.notes.trim()}` : "",
  ]
    .filter(Boolean)
    .join("\n");
  if (!payload) return;
  let ok = false;
  try {
    await navigator.clipboard.writeText(payload);
    ok = true;
  } catch {
    try {
      const ta = document.createElement("textarea");
      ta.value = payload;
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
  const prev = el.btnCopySlide.textContent;
  el.btnCopySlide.textContent = ok ? "已复制" : "无文本";
  setTimeout(() => {
    el.btnCopySlide.textContent = prev || "复制";
  }, 1400);
});

async function refreshCurrentFile() {
  void fileDrawer?.refreshIfOpen();
  if (refreshBusy) return;
  if (!currentLocalPath && !loadedUri && !pendingFile?.resourceUri) return;
  refreshBusy = true;
  el.btnRefresh.disabled = true;
  const prevBtnText = el.btnRefresh.textContent || "刷新";
  el.btnRefresh.textContent = "刷新中…";
  const prevSlide = currentSlide || 1;

  try {
    if (!currentLocalPath && currentFileName) {
      try {
        const located = await callToolJson<{ matches: LocatedFile[] }>("ov_locate_file", {
          filename: currentFileName,
        });
        const nonArchive = located.matches.filter((m) => !isLikelyArchivePath(m.path));
        const pool = nonArchive.length > 0 ? nonArchive : located.matches;
        if (pool.length === 1) {
          currentLocalPath = pool[0].path;
        }
      } catch {
        // fall through
      }
    }

    if (currentLocalPath) {
      await renderDeckFromServer({
        filePath: currentLocalPath,
        fileName: currentFileName || "presentation.pptx",
        forceRefresh: true,
        initialSlide: prevSlide,
      });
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
        currentBytes = bytes;
        el.fileMeta.textContent = formatBytes(bytes.byteLength);
        const token = await stageBytesToServer(bytes, getFileExt(currentFileName || target.name || "presentation.pptx"));
        await renderDeckFromServer({
          stagedToken: token,
          fileName: currentFileName || target.name || "presentation.pptx",
          forceRefresh: true,
          initialSlide: prevSlide,
        });
      }
    }

    const now = new Date();
    const pad = (n: number) => String(n).padStart(2, "0");
    el.statusRight.textContent = `已刷新 ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())} · Office Viewer v1.8.0`;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    showNotice(`刷新失败：${msg}`, [], "warn");
  } finally {
    refreshBusy = false;
    el.btnRefresh.disabled = false;
    el.btnRefresh.textContent = prevBtnText;
  }
}

el.btnRefresh.addEventListener("click", () => void refreshCurrentFile());
el.btnPptPdf.addEventListener("click", () => void triggerPptPdfPreview());
el.noticeClose.addEventListener("click", hideNotice);

let searchTimer: number | undefined;
el.searchInput.addEventListener("input", () => {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => runDeckSearch(el.searchInput.value), 160);
});

el.searchInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    if (!matchedSlideIndices.length) runDeckSearch(el.searchInput.value);
    else jumpMatch(matchedPtr + (e.shiftKey ? -1 : 1));
  } else if (e.key === "Escape") {
    e.preventDefault();
    setSearchOpen(false);
    el.searchInput.blur();
  }
});

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    setSearchOpen(true);
    return;
  }
  if (e.key === "F5" || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "r")) {
    e.preventDefault();
    void refreshCurrentFile();
    return;
  }
  const tag = (document.activeElement?.tagName || "").toLowerCase();
  if (tag === "input" || tag === "textarea") return;
  if (!manifest || gridMode) return;

  if (e.key === "ArrowRight" || e.key === "ArrowDown" || e.key === "PageDown" || e.key === " ") {
    e.preventDefault();
    void showSlide(currentSlide + 1);
  } else if (e.key === "ArrowLeft" || e.key === "ArrowUp" || e.key === "PageUp") {
    e.preventDefault();
    void showSlide(currentSlide - 1);
  } else if (e.key === "Home") {
    e.preventDefault();
    void showSlide(1);
  } else if (e.key === "End") {
    e.preventDefault();
    void showSlide(manifest.slideCount);
  }
});

const app = new App(
  { name: "OfficePowerPointViewer", version: "1.8.0" },
  {},
  { autoResize: false }
);

fileDrawer = createLiveFileDrawer({
  category: "ppt",
  categoryLabel: "PPT",
  containerEl: el.workspace,
  toggleBtnEl: el.btnFiles,
  getCurrentPath: () => currentLocalPath,
  callTool: (n, a) => callToolJson(n, a),
  onSelectSameCategory: async (entry) => {
    loadedUri = null;
    currentLocalPath = entry.path;
    currentFileName = entry.name;
    el.fileName.textContent = entry.name;
    el.fileName.title = entry.path;
    el.fileMeta.textContent = formatBytes(entry.sizeBytes);
    el.badgePpt.textContent = entry.ext.replace(".", "").toUpperCase();
    hideNotice();
    if (entry.sizeBytes === 0) {
      manifest = null;
      updateControls();
      el.statusLeft.textContent = "空白演示文稿（0 B）";
      el.stateOverlay.classList.remove("hidden");
      el.stateOverlay.innerHTML = `
        <div class="state-card">
          <div class="state-badge">空白演示文稿 · 0 B</div>
          <div class="state-title">${escapeHtml(entry.name)}</div>
          <div class="state-sub">这是一个空白新建演示文稿（0 字节，尚未写入任何内容）。编辑保存后点上方「刷新」(F5) 即可预览。</div>
        </div>
      `;
      return;
    }
    await renderDeckFromServer({ filePath: entry.path, fileName: entry.name });
  },
  onOpenOtherInSidePane: openPdfInAntigravity,
  onNotify: (msg, tone) => showNotice(msg, [], tone || "info"),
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
  updateControls();
  showLoading("正在连接 Antigravity…");
  try {
    await app.connect();
    connected = true;
    applyTheme(app.getHostContext());
    if (pendingFile) {
      await loadFile(pendingFile);
    } else {
      void showLargeFilePanel();
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`宿主连接异常：${msg}`);
  }
}

void boot();

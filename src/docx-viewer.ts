import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import { renderAsync } from "docx-preview";
import JSZip from "jszip";
import { z } from "zod/v4";
import { renderLargeFilePicker, type LocatedFile } from "./large-file-picker";
import { createLiveFileDrawer, type LiveFileDrawerController } from "./live-file-drawer";

interface FilePayload {
  name?: string;
  resourceUri?: string;
}

interface OutlineItem {
  level: number;
  text: string;
  el: HTMLElement;
  btn?: HTMLButtonElement;
}

interface PageSlot {
  sectionEl: HTMLElement;
  sliceIndex: number;
  sliceCount: number;
}

interface StyleLayoutInfo {
  styleId: string;
  basedOn: string | null;
  name: string | null;
  outlineLvl: number | null; // 0..9 or null
  line: number | null;
  lineRule: string | null;
  latinFont: string | null;
  eaFont: string | null;
  snapToGrid: boolean | null;
  bdrSpace: [number | null, number | null, number | null, number | null];
}

interface SectionLayoutMeta {
  index: number;
  pgNumStart: number | null;
  pgNumFmt: string | null;
  gridActive: boolean;
  gridLinePitchPt: number;
}

interface DocLayoutMeta {
  useFELayout: boolean;
  evenAndOddHeaders: boolean;
  defaultParaStyleId: string | null;
  defaultParaCssName: string | null;
  docDefaultLine: number | null;
  docDefaultLineRule: string | null;
  docDefaultLatinFont: string | null;
  docDefaultEaFont: string | null;
  themeMinorLatin: string | null;
  themeMajorLatin: string | null;
  themeMinorEa: string | null;
  themeMajorEa: string | null;
  stylesById: Record<string, StyleLayoutInfo>;
  stylesByCss: Record<string, StyleLayoutInfo>;
  sections: SectionLayoutMeta[];
  hasDynamicFields: boolean;
  injectedOutlineCount: number;
  injectedGhostCount: number;
}

interface SavedDarkColors {
  color: string;
  bg: string;
  bt: string;
  br: string;
  bb: string;
  bl: string;
}

const ToggleAuxPaneResultSchema = z
  .object({ isError: z.boolean().optional() })
  .passthrough();

const el = {
  badgeDocx: document.getElementById("badge-docx") as HTMLSpanElement,
  fileName: document.getElementById("file-name") as HTMLSpanElement,
  fileMeta: document.getElementById("file-meta") as HTMLSpanElement,
  btnFiles: document.getElementById("btn-files") as HTMLButtonElement,
  btnOutline: document.getElementById("btn-outline") as HTMLButtonElement,
  btnMode: document.getElementById("btn-mode") as HTMLButtonElement,
  btnPagePrev: document.getElementById("btn-page-prev") as HTMLButtonElement,
  pageJump: document.getElementById("page-jump") as HTMLInputElement,
  pageTotal: document.getElementById("page-total") as HTMLSpanElement,
  btnPageNext: document.getElementById("btn-page-next") as HTMLButtonElement,
  btnZoomOut: document.getElementById("btn-zoom-out") as HTMLButtonElement,
  btnZoomReset: document.getElementById("btn-zoom-reset") as HTMLButtonElement,
  btnZoomIn: document.getElementById("btn-zoom-in") as HTMLButtonElement,
  btnZoomFit: document.getElementById("btn-zoom-fit") as HTMLButtonElement,
  btnRefresh: document.getElementById("btn-refresh") as HTMLButtonElement,
  btnDarkPaper: document.getElementById("btn-dark-paper") as HTMLButtonElement,
  btnCopyText: document.getElementById("btn-copy-text") as HTMLButtonElement,
  btnWordPdf: document.getElementById("btn-word-pdf") as HTMLButtonElement,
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
  mainArea: (document.getElementById("main-area") ||
    document.querySelector(".main-area")) as HTMLDivElement,
  outlineBackdrop: document.getElementById("outline-backdrop") as HTMLDivElement,
  outlineSidebar: document.getElementById("outline-sidebar") as HTMLElement,
  outlineCount: document.getElementById("outline-count") as HTMLSpanElement,
  btnOutlineClose: document.getElementById("btn-outline-close") as HTMLButtonElement,
  outlineList: document.getElementById("outline-list") as HTMLDivElement,
  viewport: document.getElementById("viewport") as HTMLDivElement,
  stateOverlay: document.getElementById("state-overlay") as HTMLDivElement,
  docStyleHost: document.getElementById("docx-style-host") as HTMLDivElement,
  docBodyHost: document.getElementById("docx-body-host") as HTMLDivElement,
  statusLeft: document.getElementById("status-left") as HTMLSpanElement,
  statusRight: document.getElementById("status-right") as HTMLSpanElement,
};

let connected = false;
let pendingFile: FilePayload | null = null;
let loadedUri: string | null = null;
let loadingUri: string | null = null;
let loadGeneration = 0;
let renderGeneration = 0;
let currentBytes: Uint8Array | null = null;
let preparedRenderBuffer: ArrayBuffer | null = null;
let currentLayoutMeta: DocLayoutMeta | null = null;
let convertedEqCount = 0;
let convertedEqSignatures = new Set<string>();
let currentFileName = "";
let currentLocalPath: string | null = null;
let layoutMode: "paginated" | "flow" = "paginated";
let zoomPct = 100;
let darkPaper = false;
let outlineOpen = false;
let searchOpen = false;
let pdfBusy = false;
let refreshBusy = false;
let preserveScrollOnRender: { scrollTop: number; zoom: number } | null = null;
let preservePageOnModeSwitch: { page: number; total: number } | null = null;
let currentHasRenderedPageBreaks = false;
let currentAppXmlPages = 0;
let pageSlots: PageSlot[] = [];
let currentPage = 0;
let isPageCountEstimated = false;
let lastPaginatedCount = 0;
let lastPaginatedEstimated = false;
let docStatsText = "";
let scrollRafId: number | null = null;
let resizeRafId: number | null = null;

let outlineItems: OutlineItem[] = [];
let darkPaperSaved = new Map<HTMLElement, SavedDarkColors>();
let searchMarks: HTMLElement[] = [];
let searchIdx = -1;
let fileDrawer: LiveFileDrawerController | null = null;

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
  for (let i = 0; i < len; i++) {
    out[i] = bin.charCodeAt(i);
  }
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
  tone: "warn" | "info" | "success" = "warn"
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

function updatePdfButtonState() {
  el.btnWordPdf.disabled = pdfBusy || (!currentBytes && !currentLocalPath);
  el.btnWordPdf.textContent = pdfBusy ? "转换中…" : "高保真 PDF";
}

function updateDocBadge(isLegacyDoc: boolean) {
  el.badgeDocx.textContent = isLegacyDoc ? "DOC" : "DOCX";
}

function resetPageState() {
  currentHasRenderedPageBreaks = false;
  currentAppXmlPages = 0;
  pageSlots = [];
  currentPage = 0;
  isPageCountEstimated = false;
  lastPaginatedCount = 0;
  lastPaginatedEstimated = false;
  docStatsText = "";
  renderPageUi();
}

function getRectToScrollScale(): number {
  const hostRect = el.docBodyHost.getBoundingClientRect();
  if (el.viewport.scrollHeight > el.viewport.clientHeight + 2 && hostRect.height > 10) {
    const ratio = el.viewport.scrollHeight / hostRect.height;
    if (Number.isFinite(ratio) && ratio > 0.2 && ratio < 4.0) return ratio;
  }
  return 1;
}

function getSlotScrollTop(slot: PageSlot): number {
  const scale = getRectToScrollScale();
  const vpRect = el.viewport.getBoundingClientRect();
  const secRect = slot.sectionEl.getBoundingClientRect();
  const secTop = el.viewport.scrollTop + (secRect.top - vpRect.top) * scale;
  const secH = secRect.height * scale;
  return secTop + (secH * slot.sliceIndex) / slot.sliceCount;
}

function scrollElementIntoViewport(targetEl: HTMLElement, align: "start" | "center" = "start") {
  const scale = getRectToScrollScale();
  const vpRect = el.viewport.getBoundingClientRect();
  const elRect = targetEl.getBoundingClientRect();
  const elTop = el.viewport.scrollTop + (elRect.top - vpRect.top) * scale;
  const elH = elRect.height * scale;
  let nextTop: number;
  if (align === "center") {
    nextTop = elTop - (el.viewport.clientHeight - elH) / 2;
  } else {
    nextTop = elTop - 14;
  }
  el.viewport.scrollTo({ top: Math.max(0, Math.round(nextTop)), behavior: "auto" });
}

function setOutlineOpen(open: boolean) {
  outlineOpen = open;
  el.outlineSidebar.classList.toggle("hidden", !outlineOpen);
  el.outlineBackdrop.classList.toggle("hidden", !outlineOpen);
  el.btnOutline.classList.toggle("active", outlineOpen);
}

function setSearchOpen(open: boolean, focusInput = false) {
  searchOpen = open;
  el.searchBar.classList.toggle("hidden", !searchOpen);
  el.btnSearchToggle.classList.toggle("active", searchOpen);
  if (searchOpen && focusInput) {
    el.searchInput.focus();
    el.searchInput.select();
  }
  if (!searchOpen) {
    el.searchInput.value = "";
    clearSearchHighlights();
    el.searchInput.blur();
  }
}

function revokeDomBlobUrls() {
  const urls = new Set<string>();
  for (const img of el.docBodyHost.querySelectorAll<HTMLImageElement>("img[src^='blob:']")) {
    const u = img.getAttribute("src");
    if (u) urls.add(u);
  }
  for (const svgImg of el.docBodyHost.querySelectorAll("image[href^='blob:']")) {
    const u = svgImg.getAttribute("href");
    if (u) urls.add(u);
  }
  for (const st of el.docStyleHost.querySelectorAll("style")) {
    const txt = st.textContent || "";
    const matches = txt.match(/blob:[^)"'\s]+/g);
    if (matches) {
      for (const m of matches) urls.add(m);
    }
  }
  for (const u of urls) {
    try {
      URL.revokeObjectURL(u);
    } catch {
      // ignore
    }
  }
}

function getBodyPlainText(): string {
  const parts: string[] = [];
  const sections = el.docBodyHost.querySelectorAll<HTMLElement>("section.docx");
  if (sections.length === 0) {
    return (el.docBodyHost.innerText || "").trim();
  }
  for (const sec of sections) {
    for (const child of Array.from(sec.children)) {
      const tag = child.tagName.toLowerCase();
      if (tag === "header" || tag === "footer") continue;
      const t = ((child as HTMLElement).innerText || "").trim();
      if (t) parts.push(t);
    }
  }
  return parts.join("\n\n").trim();
}

function renderPageUi() {
  const totalPages = pageSlots.length;
  if (totalPages === 0) {
    el.pageJump.value = "0";
    el.pageJump.max = "1";
    el.pageJump.disabled = true;
    el.pageTotal.textContent = "/ 0";
    el.pageTotal.title = "";
    el.btnPagePrev.disabled = true;
    el.btnPageNext.disabled = true;
    return;
  }

  const safePage = Math.max(1, Math.min(totalPages, currentPage || 1));
  currentPage = safePage;

  if (document.activeElement !== el.pageJump) {
    el.pageJump.value = String(safePage);
  }
  el.pageJump.max = String(totalPages);
  el.pageJump.disabled = false;
  el.pageTotal.textContent = isPageCountEstimated ? `/ ~${totalPages}` : `/ ${totalPages}`;
  el.pageTotal.title = isPageCountEstimated
    ? "未检测到 Word 排版分页标记（或处于连续视图），页数按纸张高度估算；点「高保真 PDF」可看 100% 精确分页"
    : `共 ${totalPages} 页`;
  el.btnPagePrev.disabled = safePage <= 1;
  el.btnPageNext.disabled = safePage >= totalPages;

  const statsSuffix = docStatsText ? ` · ${docStatsText}` : "";
  if (layoutMode === "paginated") {
    el.statusLeft.textContent = isPageCountEstimated
      ? `约 第 ${safePage} / ${totalPages} 页${statsSuffix}`
      : `第 ${safePage} / ${totalPages} 页${statsSuffix}`;
  } else {
    const flowLabel =
      totalPages > 1
        ? isPageCountEstimated
          ? `约 第 ${safePage} / ${totalPages} 页`
          : `第 ${safePage} / ${totalPages} 页`
        : "共 1 页";
    el.statusLeft.textContent = `连续视图（${flowLabel}）${statsSuffix}`;
  }
}

function rebuildPageModel() {
  const sections = Array.from(el.docBodyHost.querySelectorAll<HTMLElement>("section.docx"));
  if (!currentBytes || sections.length === 0) {
    pageSlots = [];
    currentPage = 0;
    isPageCountEstimated = false;
    renderPageUi();
    return;
  }

  const nextSlots: PageSlot[] = [];
  let estimated = false;

  if (layoutMode === "paginated") {
    for (const sec of sections) {
      delete sec.dataset.ovFlowPage;
      const minHPt = parseCssDimToPt(sec.style.minHeight) || 841.9;
      const wPt = parseCssDimToPt(sec.style.width) || 595.3;
      const secRect = sec.getBoundingClientRect();
      const nominalH =
        secRect.width > 40
          ? (minHPt / wPt) * secRect.width
          : ((minHPt * 96) / 72) * (zoomPct / 100);

      if (currentHasRenderedPageBreaks) {
        if (nominalH <= 40 || secRect.height <= nominalH * 1.85) {
          nextSlots.push({ sectionEl: sec, sliceIndex: 0, sliceCount: 1 });
        } else {
          const k = Math.max(2, Math.ceil((secRect.height - nominalH * 0.15) / nominalH));
          for (let i = 0; i < k; i++) {
            nextSlots.push({ sectionEl: sec, sliceIndex: i, sliceCount: k });
          }
          estimated = true;
        }
      } else {
        const k =
          nominalH > 40
            ? Math.max(1, Math.ceil((secRect.height - nominalH * 0.15) / nominalH))
            : 1;
        for (let i = 0; i < k; i++) {
          nextSlots.push({ sectionEl: sec, sliceIndex: i, sliceCount: k });
        }
        if (k > 1 || (sections.length === 1 && currentAppXmlPages > 1)) {
          estimated = true;
        }
      }
    }
    lastPaginatedCount = nextSlots.length;
    lastPaginatedEstimated = estimated;
  } else {
    // Flow paged-card mode: preserve exact 1..N sections whenever page breaks exist
    if (sections.length > 1 || currentHasRenderedPageBreaks) {
      for (let i = 0; i < sections.length; i++) {
        const sec = sections[i];
        if (sections.length > 1) {
          sec.dataset.ovFlowPage = `第 ${i + 1} / ${sections.length} 页`;
        } else {
          delete sec.dataset.ovFlowPage;
        }
        nextSlots.push({ sectionEl: sec, sliceIndex: 0, sliceCount: 1 });
      }
      estimated = false;
    } else {
      const flowEl = sections[0];
      delete flowEl.dataset.ovFlowPage;
      const secRect = flowEl.getBoundingClientRect();
      const nominalFlowH = 1122.5 * (zoomPct / 100);
      const k =
        lastPaginatedCount > 0
          ? lastPaginatedCount
          : Math.max(1, Math.ceil((secRect.height - nominalFlowH * 0.15) / nominalFlowH));
      for (let i = 0; i < k; i++) {
        nextSlots.push({ sectionEl: flowEl, sliceIndex: i, sliceCount: k });
      }
      if (k > 1 || currentAppXmlPages > 1) {
        estimated = true;
      }
    }
  }

  pageSlots = nextSlots;
  isPageCountEstimated = estimated;
  if (currentPage < 1) currentPage = 1;
  if (currentPage > pageSlots.length) currentPage = pageSlots.length;
}

function updateCurrentPageFromScroll() {
  if (pageSlots.length === 0) {
    renderPageUi();
    return;
  }

  const anchorY =
    el.viewport.scrollTop + Math.max(36, Math.min(160, el.viewport.clientHeight * 0.32));

  let idx = 0;
  for (let i = 0; i < pageSlots.length; i++) {
    if (getSlotScrollTop(pageSlots[i]) <= anchorY) {
      idx = i;
    } else {
      break;
    }
  }

  // Bottom-out correction when the final page fits near the viewport bottom
  if (
    el.viewport.scrollTop > 0 &&
    el.viewport.scrollTop + el.viewport.clientHeight >= el.viewport.scrollHeight - 3
  ) {
    const lastTop = getSlotScrollTop(pageSlots[pageSlots.length - 1]);
    if (lastTop <= el.viewport.scrollTop + el.viewport.clientHeight * 0.85) {
      idx = pageSlots.length - 1;
    }
  }

  currentPage = idx + 1;
  renderPageUi();
  syncActiveOutlineFromScroll();
}

function syncActiveOutlineFromScroll() {
  if (!outlineOpen || outlineItems.length === 0) return;
  const scale = getRectToScrollScale();
  const vpRect = el.viewport.getBoundingClientRect();
  const anchorY = el.viewport.scrollTop + 48;
  let activeIdx = 0;
  for (let i = 0; i < outlineItems.length; i++) {
    const r = outlineItems[i].el.getBoundingClientRect();
    const top = el.viewport.scrollTop + (r.top - vpRect.top) * scale;
    if (top <= anchorY) {
      activeIdx = i;
    } else {
      break;
    }
  }
  for (let i = 0; i < outlineItems.length; i++) {
    outlineItems[i].btn?.classList.toggle("active", i === activeIdx);
  }
}

function goToPage(targetPage: number) {
  if (pageSlots.length === 0) return;
  const p = Math.max(1, Math.min(pageSlots.length, Math.floor(targetPage)));
  const targetTop = Math.max(0, Math.round(getSlotScrollTop(pageSlots[p - 1]) - 12));
  el.viewport.scrollTo({ top: targetTop, behavior: "auto" });
  currentPage = p;
  renderPageUi();
}

function commitPageJump() {
  if (pageSlots.length === 0) {
    el.pageJump.value = "0";
    return;
  }
  const raw = el.pageJump.value.trim();
  const parsed = Number(raw);
  if (!raw || !Number.isFinite(parsed)) {
    el.pageJump.value = String(currentPage || 1);
    return;
  }
  goToPage(parsed);
  el.pageJump.value = String(currentPage);
}

function applyZoom(pct: number) {
  zoomPct = Math.max(40, Math.min(220, Math.round(pct)));
  el.btnZoomReset.textContent = `${zoomPct}%`;
  (el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }).zoom =
    `${zoomPct}%`;
  if (currentBytes && el.docBodyHost.querySelector("section.docx")) {
    rebuildPageModel();
    updateCurrentPageFromScroll();
  }
}

function fitToWidth() {
  if (layoutMode === "flow") {
    applyZoom(100);
    return;
  }
  const page = el.docBodyHost.querySelector(
    "section.docx, article.docx, .docx"
  ) as HTMLElement | null;
  if (!page) {
    applyZoom(100);
    return;
  }
  const prevZoom = (
    el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }
  ).zoom;
  (el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }).zoom =
    "100%";
  const pageWidth = page.getBoundingClientRect().width;
  (el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }).zoom =
    prevZoom || "100%";

  const avail = el.viewport.clientWidth - 24;
  if (pageWidth > 100 && avail > 100) {
    const fitted = Math.min(100, Math.max(45, Math.floor((avail / pageWidth) * 100)));
    applyZoom(fitted);
  } else {
    applyZoom(100);
  }
}

function buildOutline() {
  const items: OutlineItem[] = [];
  const articles = el.docBodyHost.querySelectorAll<HTMLElement>("section.docx > article");
  const roots: ParentNode[] = articles.length > 0 ? Array.from(articles) : [el.docBodyHost];
  const seenEls = new Set<HTMLElement>();

  for (const root of roots) {
    const candidates = root.querySelectorAll<HTMLElement>("h1, h2, h3, h4, h5, h6, p");
    for (const node of candidates) {
      if (seenEls.has(node)) continue;
      seenEls.add(node);
      const text = (node.textContent || "").replace(/\s+/g, " ").trim();
      if (!text) continue;

      if (node.querySelector('span[id^="__ov_ol_none_"]')) continue;

      let level = 0;
      const marker = node.querySelector<HTMLElement>('span[id^="__ov_ol_"]');
      if (marker) {
        const mm = marker.id.match(/^__ov_ol_(\d+)_/);
        if (mm) {
          level = Number(mm[1]) + 1;
        }
      } else {
        if (text.length > 220) continue;
        const tag = node.tagName.toLowerCase();
        if (tag.startsWith("h") && tag.length === 2) {
          level = Number(tag[1]);
        } else {
          const cls = (node.className || "").toLowerCase();
          const m = cls.match(/\bdocx[_-]heading[_-]?([1-6])\b/);
          if (m) {
            level = Number(m[1]);
          } else if (/\bdocx[_-]title\b/.test(cls)) {
            level = 1;
          } else if (/\bdocx[_-]subtitle\b/.test(cls)) {
            level = 2;
          }
        }
      }
      if (level > 0) {
        const display = text.length > 240 ? `${text.slice(0, 239)}…` : text;
        items.push({ level, text: display, el: node });
      }
    }
  }

  outlineItems = items;
  el.outlineList.innerHTML = "";
  el.outlineCount.textContent = items.length > 0 ? ` (${items.length})` : "";
  if (items.length === 0) {
    el.outlineList.innerHTML = `<div class="outline-empty">未检测到 Word 标题样式（Heading 1–9 / 大纲级别）</div>`;
    return;
  }

  for (const item of items) {
    const btn = document.createElement("button");
    btn.className = `outline-item lvl-${Math.min(6, item.level)}`;
    btn.textContent = item.text;
    btn.title = item.text;
    item.btn = btn;
    btn.addEventListener("click", () => {
      scrollElementIntoViewport(item.el, "start");
      for (const b of el.outlineList.querySelectorAll(".outline-item.active")) {
        b.classList.remove("active");
      }
      btn.classList.add("active");
      updateCurrentPageFromScroll();
      if (window.innerWidth <= 680) {
        setOutlineOpen(false);
      }
    });
    el.outlineList.appendChild(btn);
  }
}

function clearSearchHighlights() {
  for (const mark of searchMarks) {
    const parent = mark.parentNode;
    if (parent) {
      parent.replaceChild(document.createTextNode(mark.textContent || ""), mark);
      parent.normalize();
    }
  }
  searchMarks = [];
  searchIdx = -1;
  el.searchCount.textContent = "";
}

function runSearch(query: string, opts: { jumpToFirst?: boolean } = {}) {
  clearSearchHighlights();
  const q = query.trim();
  if (!q) return;

  const lowerQ = q.toLowerCase();
  const roots = Array.from(
    el.docBodyHost.querySelectorAll<HTMLElement>("section.docx > article, section.docx > ol")
  );
  const searchRoots: Node[] = roots.length > 0 ? roots : [el.docBodyHost];
  const textNodes: Text[] = [];

  for (const root of searchRoots) {
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let cur: Node | null;
    while ((cur = walker.nextNode())) {
      const t = cur as Text;
      if (!t.nodeValue || !t.nodeValue.toLowerCase().includes(lowerQ)) continue;
      const pEl = t.parentElement;
      const pTag = pEl?.tagName.toLowerCase();
      if (pTag === "style" || pTag === "script" || pTag === "mark") continue;
      if (pEl?.closest("header, footer")) continue;
      textNodes.push(t);
    }
  }

  for (const node of textNodes) {
    const text = node.nodeValue || "";
    const lower = text.toLowerCase();
    let idx = 0;
    let pos = lower.indexOf(lowerQ, idx);
    if (pos === -1) continue;

    const frag = document.createDocumentFragment();
    while (pos !== -1) {
      if (pos > idx) {
        frag.appendChild(document.createTextNode(text.slice(idx, pos)));
      }
      const mark = document.createElement("mark");
      mark.className = "ov-hl";
      mark.textContent = text.slice(pos, pos + q.length);
      frag.appendChild(mark);
      searchMarks.push(mark);
      idx = pos + q.length;
      pos = lower.indexOf(lowerQ, idx);
    }
    if (idx < text.length) {
      frag.appendChild(document.createTextNode(text.slice(idx)));
    }
    node.parentNode?.replaceChild(frag, node);
  }

  if (searchMarks.length > 0) {
    if (opts.jumpToFirst !== false) {
      jumpSearch(0);
    } else {
      el.searchCount.textContent = `0 / ${searchMarks.length}`;
    }
  } else {
    el.searchCount.textContent = "0 / 0";
  }
}

function jumpSearch(nextIndex: number) {
  if (searchMarks.length === 0) return;
  if (searchIdx >= 0 && searchMarks[searchIdx]) {
    searchMarks[searchIdx].classList.remove("active");
  }
  searchIdx = (nextIndex + searchMarks.length) % searchMarks.length;
  const target = searchMarks[searchIdx];
  target.classList.add("active");
  scrollElementIntoViewport(target, "center");
  el.searchCount.textContent = `${searchIdx + 1} / ${searchMarks.length}`;
}

function parseCssDimToPt(raw: string | null | undefined): number {
  if (!raw) return 0;
  const m = raw.trim().match(/^([0-9]+(?:\.[0-9]+)?)\s*(pt|in|cm|mm|px)?$/i);
  if (!m) return 0;
  const v = Number(m[1]);
  if (!Number.isFinite(v) || v <= 0) return 0;
  const unit = (m[2] || "pt").toLowerCase();
  if (unit === "pt") return v;
  if (unit === "in") return v * 72;
  if (unit === "cm") return (v * 72) / 2.54;
  if (unit === "mm") return (v * 72) / 25.4;
  if (unit === "px") return (v * 72) / 96;
  return v;
}

function parseVmlStyleDimsPt(styleText: string | null): { w: number; h: number } {
  if (!styleText) return { w: 0, h: 0 };
  let w = 0;
  let h = 0;
  for (const part of styleText.split(";")) {
    const idx = part.indexOf(":");
    if (idx === -1) continue;
    const k = part.slice(0, idx).trim().toLowerCase();
    const v = part.slice(idx + 1).trim();
    if (k === "width") w = parseCssDimToPt(v);
    else if (k === "height") h = parseCssDimToPt(v);
  }
  return { w, h };
}

function normalizeWordTarget(target: string): string {
  const clean = target.replace(/\\/g, "/").replace(/^\/+/, "");
  if (clean.startsWith("word/")) return clean;
  if (clean.startsWith("../")) return clean.replace(/^\.\.\//, "");
  return `word/${clean}`;
}

function findFirstDescendantByLocalName(root: Element, localName: string): Element | null {
  const stack: Element[] = [root];
  while (stack.length > 0) {
    const cur = stack.shift()!;
    for (let i = 0; i < cur.children.length; i++) {
      const ch = cur.children[i];
      if (ch.localName === localName) return ch;
      stack.push(ch);
    }
  }
  return null;
}

function getRelIdAttr(elem: Element): string | null {
  for (let i = 0; i < elem.attributes.length; i++) {
    const a = elem.attributes[i];
    if (a.localName === "id" && (a.prefix === "r" || a.namespaceURI?.includes("relationships"))) {
      return a.value;
    }
  }
  return elem.getAttribute("r:id") || elem.getAttribute("id");
}

function getDxaAttr(elem: Element, name: string): number {
  for (let i = 0; i < elem.attributes.length; i++) {
    const a = elem.attributes[i];
    if (a.localName === name) {
      const n = Number(a.value);
      return Number.isFinite(n) && n > 0 ? n / 20 : 0; // 20 dxa/twips = 1 pt
    }
  }
  return 0;
}

function createInlineDrawingElement(
  doc: Document,
  rId: string,
  widthPt: number,
  heightPt: number,
  seqId: number
): Element {
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

  const cx = String(Math.max(12700, Math.round(widthPt * 12700)));
  const cy = String(Math.max(12700, Math.round(heightPt * 12700)));

  const drawing = doc.createElementNS(W_NS, "w:drawing");
  const inline = doc.createElementNS(WP_NS, "wp:inline");
  inline.setAttribute("distT", "0");
  inline.setAttribute("distB", "0");
  inline.setAttribute("distL", "0");
  inline.setAttribute("distR", "0");

  const extent = doc.createElementNS(WP_NS, "wp:extent");
  extent.setAttribute("cx", cx);
  extent.setAttribute("cy", cy);
  inline.appendChild(extent);

  const docPr = doc.createElementNS(WP_NS, "wp:docPr");
  docPr.setAttribute("id", String(90000 + seqId));
  docPr.setAttribute("name", `ov-eq-${seqId}`);
  inline.appendChild(docPr);

  const graphic = doc.createElementNS(A_NS, "a:graphic");
  const graphicData = doc.createElementNS(A_NS, "a:graphicData");
  graphicData.setAttribute("uri", PIC_NS);

  const pic = doc.createElementNS(PIC_NS, "pic:pic");
  const nvPicPr = doc.createElementNS(PIC_NS, "pic:nvPicPr");
  const cNvPr = doc.createElementNS(PIC_NS, "pic:cNvPr");
  cNvPr.setAttribute("id", String(90000 + seqId));
  cNvPr.setAttribute("name", `ov-eq-${seqId}`);
  const cNvPicPr = doc.createElementNS(PIC_NS, "pic:cNvPicPr");
  nvPicPr.appendChild(cNvPr);
  nvPicPr.appendChild(cNvPicPr);
  pic.appendChild(nvPicPr);

  const blipFill = doc.createElementNS(PIC_NS, "pic:blipFill");
  const blip = doc.createElementNS(A_NS, "a:blip");
  blip.setAttributeNS(R_NS, "r:embed", rId);
  blipFill.appendChild(blip);
  pic.appendChild(blipFill);

  const spPr = doc.createElementNS(PIC_NS, "pic:spPr");
  const xfrm = doc.createElementNS(A_NS, "a:xfrm");
  const ext = doc.createElementNS(A_NS, "a:ext");
  ext.setAttribute("cx", cx);
  ext.setAttribute("cy", cy);
  xfrm.appendChild(ext);
  spPr.appendChild(xfrm);
  pic.appendChild(spPr);

  graphicData.appendChild(pic);
  graphic.appendChild(graphicData);
  inline.appendChild(graphic);
  drawing.appendChild(inline);
  return drawing;
}

function getXmlLocalAttr(elem: Element, localName: string): string | null {
  for (let i = 0; i < elem.attributes.length; i++) {
    const a = elem.attributes[i];
    if (a.localName === localName) return a.value;
  }
  return null;
}

function getDirectChildByLocalName(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.children.length; i++) {
    if (parent.children[i].localName === localName) return parent.children[i];
  }
  return null;
}

function paragraphHasPageBreak(p: Element): boolean {
  const stack: Element[] = [p];
  while (stack.length > 0) {
    const cur = stack.pop()!;
    for (let i = 0; i < cur.children.length; i++) {
      const ch = cur.children[i];
      if (ch.localName === "pPr") continue;
      if (ch.localName === "lastRenderedPageBreak") return true;
      if (ch.localName === "br" && getXmlLocalAttr(ch, "type") === "page") return true;
      stack.push(ch);
    }
  }
  return false;
}

function paragraphStartsWithPageBreak(p: Element): boolean {
  const pPr = getDirectChildByLocalName(p, "pPr");
  if (pPr) {
    const pbb = getDirectChildByLocalName(pPr, "pageBreakBefore");
    if (pbb) {
      const val = (getXmlLocalAttr(pbb, "val") || "").toLowerCase();
      if (val !== "0" && val !== "false" && val !== "off") return true;
    }
  }

  function walk(node: Element): "break" | "content" | "none" {
    for (let i = 0; i < node.children.length; i++) {
      const ch = node.children[i];
      const ln = ch.localName;
      if (
        ln === "pPr" ||
        ln === "rPr" ||
        ln === "bookmarkStart" ||
        ln === "bookmarkEnd" ||
        ln === "proofErr"
      ) {
        continue;
      }
      if (ln === "lastRenderedPageBreak") return "break";
      if (ln === "br" && getXmlLocalAttr(ch, "type") === "page") return "break";
      if (ln === "t") {
        if ((ch.textContent || "").trim().length > 0) return "content";
        continue;
      }
      if (ln === "drawing" || ln === "object" || ln === "pict") return "content";
      const sub = walk(ch);
      if (sub !== "none") return sub;
    }
    return "none";
  }

  return walk(p) === "break";
}

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OVF_START = "\uE001OVF:";
const OVF_END = "\uE002";
const CJK_CHAR_RE = /[\u2E80-\u9FFF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF]/;

function escapeDocxClassName(className: string): string {
  return className.replace(/[ .]+/g, "-").replace(/[&]+/g, "and").toLowerCase();
}

function escapeRegex(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function isXmlBoolTrue(elem: Element | null, defaultWhenPresent = true): boolean {
  if (!elem) return false;
  const raw = getXmlLocalAttr(elem, "val");
  if (raw === null) return defaultWhenPresent;
  const v = raw.trim().toLowerCase();
  if (v === "0" || v === "false" || v === "off") return false;
  if (v === "1" || v === "true" || v === "on") return true;
  return defaultWhenPresent;
}

function getDirectChildrenByLocalName(parent: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.children.length; i++) {
    if (parent.children[i].localName === localName) out.push(parent.children[i]);
  }
  return out;
}

function resolveThemeFontName(
  themeRef: string | null,
  theme: { minorLatin: string | null; majorLatin: string | null; minorEa: string | null; majorEa: string | null }
): string | null {
  if (!themeRef) return null;
  const k = themeRef.toLowerCase();
  if (k.includes("minor") && k.includes("eastasia")) return theme.minorEa;
  if (k.includes("major") && k.includes("eastasia")) return theme.majorEa;
  if (k.includes("minor")) return theme.minorLatin;
  if (k.includes("major")) return theme.majorLatin;
  return null;
}

function parseRFontsFromRPr(
  rPr: Element | null,
  theme: { minorLatin: string | null; majorLatin: string | null; minorEa: string | null; majorEa: string | null }
): { latinFont: string | null; eaFont: string | null } {
  if (!rPr) return { latinFont: null, eaFont: null };
  const rf = getDirectChildByLocalName(rPr, "rFonts");
  if (!rf) return { latinFont: null, eaFont: null };
  const ascii = getXmlLocalAttr(rf, "ascii");
  const hAnsi = getXmlLocalAttr(rf, "hAnsi");
  const asciiTheme = getXmlLocalAttr(rf, "asciiTheme") || getXmlLocalAttr(rf, "hAnsiTheme");
  const eastAsia = getXmlLocalAttr(rf, "eastAsia");
  const eaTheme = getXmlLocalAttr(rf, "eastAsiaTheme");
  const latinFont = ascii || hAnsi || resolveThemeFontName(asciiTheme, theme);
  const eaFont = eastAsia || resolveThemeFontName(eaTheme, theme);
  return { latinFont, eaFont };
}

function parseSpacingFromPPr(pPr: Element | null): { line: number | null; lineRule: string | null } {
  if (!pPr) return { line: null, lineRule: null };
  const sp = getDirectChildByLocalName(pPr, "spacing");
  if (!sp) return { line: null, lineRule: null };
  const lineRaw = getXmlLocalAttr(sp, "line");
  const lineNum = lineRaw !== null ? parseInt(lineRaw, 10) : NaN;
  const line = Number.isFinite(lineNum) && lineNum > 0 ? lineNum : null;
  const rawRule = getXmlLocalAttr(sp, "lineRule");
  // Per ECMA-376 §17.3.1.33, omitted lineRule with w:line defaults to "auto"
  const lineRule = rawRule || (line !== null ? "auto" : null);
  return { line, lineRule };
}

function parsePBdrSpaceFromPPr(
  pPr: Element | null
): [number | null, number | null, number | null, number | null] {
  const out: [number | null, number | null, number | null, number | null] = [null, null, null, null];
  if (!pPr) return out;
  const pBdr = getDirectChildByLocalName(pPr, "pBdr");
  if (!pBdr) return out;
  const readSide = (names: string[]): number | null => {
    for (const nm of names) {
      const elSide = getDirectChildByLocalName(pBdr, nm);
      if (!elSide) continue;
      const val = (getXmlLocalAttr(elSide, "val") || "").trim().toLowerCase();
      if (val === "none" || val === "nil") return 0;
      const spRaw = getXmlLocalAttr(elSide, "space");
      const sp = spRaw !== null ? parseFloat(spRaw) : NaN;
      return Number.isFinite(sp) && sp > 0 ? sp : 0;
    }
    return null;
  };
  out[0] = readSide(["top"]);
  out[1] = readSide(["right", "end"]);
  out[2] = readSide(["bottom"]);
  out[3] = readSide(["left", "start"]);
  return out;
}

function fallbackOutlineFromStyleName(name: string | null): number | null {
  if (!name) return null;
  const trimmed = name.trim();
  const m = trimmed.match(/^heading\s*([1-9])$/i);
  if (m) return Number(m[1]) - 1;
  if (/^title$/i.test(trimmed)) return 0;
  if (/^subtitle$/i.test(trimmed)) return 1;
  return null;
}

async function parseDocSettingsThemeAndStyles(
  zip: JSZip,
  paths: string[],
  parser: DOMParser
): Promise<DocLayoutMeta> {
  let useFELayout = false;
  let evenAndOddHeaders = false;
  let themeFontLangEa = "";

  const settingsPath = paths.find((p) => p.toLowerCase() === "word/settings.xml");
  if (settingsPath) {
    const f = zip.file(settingsPath);
    if (f) {
      const txt = await f.async("string");
      const sdoc = parser.parseFromString(txt, "application/xml");
      if (sdoc.getElementsByTagName("parsererror").length === 0 && sdoc.documentElement) {
        const root = sdoc.documentElement;
        const eo = getDirectChildByLocalName(root, "evenAndOddHeaders");
        evenAndOddHeaders = isXmlBoolTrue(eo, true);
        const tfl = getDirectChildByLocalName(root, "themeFontLang");
        if (tfl) {
          themeFontLangEa = getXmlLocalAttr(tfl, "eastAsia") || "";
        }
        const compat = getDirectChildByLocalName(root, "compat");
        if (compat) {
          const fe = getDirectChildByLocalName(compat, "useFELayout");
          useFELayout = isXmlBoolTrue(fe, true);
        }
      }
    }
  }

  let themeMinorLatin: string | null = null;
  let themeMajorLatin: string | null = null;
  let themeMinorEa: string | null = null;
  let themeMajorEa: string | null = null;

  const themePath = paths.find((p) => /^word\/theme\/theme\d*\.xml$/i.test(p));
  if (themePath) {
    const f = zip.file(themePath);
    if (f) {
      const txt = await f.async("string");
      const tdoc = parser.parseFromString(txt, "application/xml");
      if (tdoc.getElementsByTagName("parsererror").length === 0 && tdoc.documentElement) {
        const fontScheme = findFirstDescendantByLocalName(tdoc.documentElement, "fontScheme");
        if (fontScheme) {
          const prefScript = /^zh-(tw|hk|mo)/i.test(themeFontLangEa)
            ? "Hant"
            : /^ja/i.test(themeFontLangEa)
            ? "Jpan"
            : /^ko/i.test(themeFontLangEa)
            ? "Hang"
            : "Hans";
          const pickFont = (block: Element | null) => {
            if (!block) return { latin: null as string | null, ea: null as string | null };
            const latEl = getDirectChildByLocalName(block, "latin");
            const eaEl = getDirectChildByLocalName(block, "ea");
            const latin = (latEl && getXmlLocalAttr(latEl, "typeface")) || null;
            let ea = (eaEl && getXmlLocalAttr(eaEl, "typeface")) || null;
            if (!ea) {
              const scriptFonts = getDirectChildrenByLocalName(block, "font");
              let hansFont: string | null = null;
              let prefFont: string | null = null;
              for (const sf of scriptFonts) {
                const sc = getXmlLocalAttr(sf, "script");
                const tf = getXmlLocalAttr(sf, "typeface");
                if (!tf) continue;
                if (sc === "Hans") hansFont = tf;
                if (sc === prefScript) prefFont = tf;
              }
              ea = prefFont || hansFont;
            }
            return { latin, ea };
          };
          const maj = pickFont(getDirectChildByLocalName(fontScheme, "majorFont"));
          const min = pickFont(getDirectChildByLocalName(fontScheme, "minorFont"));
          themeMajorLatin = maj.latin;
          themeMajorEa = maj.ea;
          themeMinorLatin = min.latin;
          themeMinorEa = min.ea;
        }
      }
    }
  }

  const themeObj = {
    minorLatin: themeMinorLatin,
    majorLatin: themeMajorLatin,
    minorEa: themeMinorEa,
    majorEa: themeMajorEa,
  };

  let defaultParaStyleId: string | null = null;
  let defaultParaCssName: string | null = null;
  let docDefaultLine: number | null = null;
  let docDefaultLineRule: string | null = null;
  let docDefaultLatinFont: string | null = null;
  let docDefaultEaFont: string | null = null;

  const rawStyles = new Map<string, StyleLayoutInfo>();
  const stylesPath = paths.find((p) => p.toLowerCase() === "word/styles.xml");
  if (stylesPath) {
    const f = zip.file(stylesPath);
    if (f) {
      const txt = await f.async("string");
      const stdoc = parser.parseFromString(txt, "application/xml");
      if (stdoc.getElementsByTagName("parsererror").length === 0 && stdoc.documentElement) {
        const root = stdoc.documentElement;
        const dd = getDirectChildByLocalName(root, "docDefaults");
        if (dd) {
          const pDef = getDirectChildByLocalName(dd, "pPrDefault");
          const pPr = pDef ? getDirectChildByLocalName(pDef, "pPr") : null;
          const sp = parseSpacingFromPPr(pPr);
          docDefaultLine = sp.line;
          docDefaultLineRule = sp.lineRule;

          const rDef = getDirectChildByLocalName(dd, "rPrDefault");
          const rPr = rDef ? getDirectChildByLocalName(rDef, "rPr") : null;
          const rf = parseRFontsFromRPr(rPr, themeObj);
          docDefaultLatinFont = rf.latinFont;
          docDefaultEaFont = rf.eaFont;
        }

        for (const st of getDirectChildrenByLocalName(root, "style")) {
          const stType = (getXmlLocalAttr(st, "type") || "").toLowerCase();
          if (stType !== "paragraph") continue;
          const styleId = getXmlLocalAttr(st, "styleId");
          if (!styleId) continue;
          const isDef = isXmlBoolTrue(st, false) || getXmlLocalAttr(st, "default") === "1";
          if (isDef && !defaultParaStyleId) {
            defaultParaStyleId = styleId;
            defaultParaCssName = `docx_${escapeDocxClassName(styleId)}`;
          }
          const nameEl = getDirectChildByLocalName(st, "name");
          const name = nameEl ? getXmlLocalAttr(nameEl, "val") : null;
          const basedEl = getDirectChildByLocalName(st, "basedOn");
          const basedOn = basedEl ? getXmlLocalAttr(basedEl, "val") : null;
          const pPr = getDirectChildByLocalName(st, "pPr");
          const rPr = getDirectChildByLocalName(st, "rPr");

          let outlineLvl: number | null = null;
          let snapToGrid: boolean | null = null;
          if (pPr) {
            const olEl = getDirectChildByLocalName(pPr, "outlineLvl");
            if (olEl) {
              const v = parseInt(getXmlLocalAttr(olEl, "val") || "", 10);
              if (Number.isFinite(v) && v >= 0 && v <= 9) outlineLvl = v;
            }
            const sgEl = getDirectChildByLocalName(pPr, "snapToGrid");
            if (sgEl) {
              snapToGrid = isXmlBoolTrue(sgEl, true);
            }
          }
          const sp = parseSpacingFromPPr(pPr);
          const rf = parseRFontsFromRPr(rPr, themeObj);
          const bdrSpace = parsePBdrSpaceFromPPr(pPr);
          rawStyles.set(styleId, {
            styleId,
            basedOn,
            name,
            outlineLvl,
            line: sp.line,
            lineRule: sp.lineRule,
            latinFont: rf.latinFont,
            eaFont: rf.eaFont,
            snapToGrid,
            bdrSpace,
          });
        }
      }
    }
  }

  // Resolve basedOn chains with cycle protection
  const stylesById: Record<string, StyleLayoutInfo> = {};
  const stylesByCss: Record<string, StyleLayoutInfo> = {};

  const resolveStyle = (id: string, stack = new Set<string>()): StyleLayoutInfo | null => {
    if (stylesById[id]) return stylesById[id];
    const raw = rawStyles.get(id);
    if (!raw) return null;
    if (stack.has(id)) return raw;
    stack.add(id);
    const parent = raw.basedOn ? resolveStyle(raw.basedOn, stack) : null;
    const normal =
      defaultParaStyleId && defaultParaStyleId !== id && !stack.has(defaultParaStyleId)
        ? resolveStyle(defaultParaStyleId, stack)
        : null;
    stack.delete(id);

    const directOrParentOl =
      raw.outlineLvl !== null
        ? raw.outlineLvl
        : fallbackOutlineFromStyleName(raw.name) ?? (parent ? parent.outlineLvl : null);

    const resolved: StyleLayoutInfo = {
      styleId: raw.styleId,
      basedOn: raw.basedOn,
      name: raw.name,
      outlineLvl: directOrParentOl,
      line: raw.line ?? parent?.line ?? normal?.line ?? docDefaultLine,
      lineRule: raw.lineRule ?? parent?.lineRule ?? normal?.lineRule ?? docDefaultLineRule,
      latinFont: raw.latinFont ?? parent?.latinFont ?? normal?.latinFont ?? docDefaultLatinFont,
      eaFont: raw.eaFont ?? parent?.eaFont ?? normal?.eaFont ?? docDefaultEaFont,
      snapToGrid: raw.snapToGrid ?? parent?.snapToGrid ?? null,
      bdrSpace: [
        raw.bdrSpace[0] ?? parent?.bdrSpace[0] ?? null,
        raw.bdrSpace[1] ?? parent?.bdrSpace[1] ?? null,
        raw.bdrSpace[2] ?? parent?.bdrSpace[2] ?? null,
        raw.bdrSpace[3] ?? parent?.bdrSpace[3] ?? null,
      ],
    };
    stylesById[id] = resolved;
    stylesByCss[`docx_${escapeDocxClassName(id)}`] = resolved;
    return resolved;
  };

  for (const id of rawStyles.keys()) {
    resolveStyle(id);
  }

  return {
    useFELayout,
    evenAndOddHeaders,
    defaultParaStyleId,
    defaultParaCssName,
    docDefaultLine,
    docDefaultLineRule,
    docDefaultLatinFont,
    docDefaultEaFont,
    themeMinorLatin,
    themeMajorLatin,
    themeMinorEa,
    themeMajorEa,
    stylesById,
    stylesByCss,
    sections: [],
    hasDynamicFields: false,
    injectedOutlineCount: 0,
    injectedGhostCount: 0,
  };
}

function parsePageFieldInstr(raw: string): { type: "PAGE" | "NUMPAGES" | "SECTIONPAGES"; fmt: string } | null {
  const s = raw.trim();
  const m = s.match(/^(PAGE|NUMPAGES|SECTIONPAGES)(?:\s|$|\\)/i);
  if (!m) return null;
  const type = m[1].toUpperCase() as "PAGE" | "NUMPAGES" | "SECTIONPAGES";
  let fmt = "";
  const swRe = /\\\*\s*([A-Za-z]+)/g;
  let sm: RegExpExecArray | null;
  while ((sm = swRe.exec(s)) !== null) {
    const tok = sm[1];
    const lower = tok.toLowerCase();
    if (lower === "mergeformat" || lower === "charformat") continue;
    if (tok === "roman" || tok === "ROMAN" || tok === "alphabetic" || tok === "ALPHABETIC" || lower === "arabic") {
      fmt = lower === "arabic" ? "decimal" : tok;
      break;
    }
  }
  return { type, fmt };
}

function patchHeaderFooterFieldsXml(
  xmlText: string,
  parser: DOMParser,
  serializer: XMLSerializer
): { patched: boolean; hasFields: boolean; xml: string } {
  const doc = parser.parseFromString(xmlText, "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0 || !doc.documentElement) {
    return { patched: false, hasFields: false, xml: xmlText };
  }
  const root = doc.documentElement;
  const wNs = root.namespaceURI || W_NS;
  const wPrefix = root.prefix || "w";
  const mkW = (local: string) => doc.createElementNS(wNs, wPrefix ? `${wPrefix}:${local}` : local);

  let patched = false;
  let hasFields = false;

  // 1. Handle <w:fldSimple> (docx-preview drops <w:fldSimple> completely!)
  const fldSimples = Array.from(doc.getElementsByTagNameNS("*", "fldSimple"));
  for (const fs of fldSimples) {
    if (fs.localName !== "fldSimple") continue;
    const parent = fs.parentNode;
    if (!parent) continue;
    const instr = getXmlLocalAttr(fs, "instr") || "";
    const parsed = parsePageFieldInstr(instr);
    if (parsed) {
      const sentinel = `${OVF_START}${parsed.type}:${parsed.fmt}${OVF_END}`;
      const existingR = getDirectChildByLocalName(fs, "r");
      const newR = mkW("r");
      const existingRPr = existingR ? getDirectChildByLocalName(existingR, "rPr") : null;
      if (existingRPr) newR.appendChild(existingRPr.cloneNode(true));
      const newT = mkW("t");
      newT.textContent = sentinel;
      newR.appendChild(newT);
      parent.replaceChild(newR, fs);
      patched = true;
      hasFields = true;
    } else {
      // Unwrap non-page simple fields so cached text still renders
      const frag = doc.createDocumentFragment();
      while (fs.firstChild) frag.appendChild(fs.firstChild);
      parent.replaceChild(frag, fs);
      patched = true;
    }
  }

  // 2. Handle complex fields (<w:fldChar> begin -> instrText -> separate -> result -> end)
  const paragraphs = Array.from(doc.getElementsByTagNameNS("*", "p"));
  for (const p of paragraphs) {
    if (p.localName !== "p") continue;
    interface FieldFrame {
      instrParts: string[];
      hasSeparate: boolean;
      beginRun: Element;
      resultRuns: Element[];
      hasNestedField: boolean;
    }
    const stack: FieldFrame[] = [];
    const runs = getDirectChildrenByLocalName(p, "r");
    const runsToRemove: Element[] = [];

    for (const r of runs) {
      const children = Array.from(r.children);
      for (const ch of children) {
        const ln = ch.localName;
        if (ln === "fldChar") {
          const ft = (getXmlLocalAttr(ch, "fldCharType") || "").toLowerCase();
          if (ft === "begin") {
            if (stack.length > 0) stack[stack.length - 1].hasNestedField = true;
            stack.push({
              instrParts: [],
              hasSeparate: false,
              beginRun: r,
              resultRuns: [],
              hasNestedField: false,
            });
          } else if (ft === "separate") {
            if (stack.length > 0) stack[stack.length - 1].hasSeparate = true;
          } else if (ft === "end") {
            const frame = stack.pop();
            if (frame && !frame.hasNestedField) {
              const parsed = parsePageFieldInstr(frame.instrParts.join(""));
              if (parsed) {
                const sentinel = `${OVF_START}${parsed.type}:${parsed.fmt}${OVF_END}`;
                if (frame.resultRuns.length > 0) {
                  const firstRes = frame.resultRuns[0];
                  for (const oldT of getDirectChildrenByLocalName(firstRes, "t")) {
                    firstRes.removeChild(oldT);
                  }
                  const newT = mkW("t");
                  newT.textContent = sentinel;
                  firstRes.appendChild(newT);
                  for (let k = 1; k < frame.resultRuns.length; k++) {
                    const extra = frame.resultRuns[k];
                    const hasFieldCtrl = Array.from(extra.children).some(
                      (c) => c.localName === "fldChar" || c.localName === "instrText"
                    );
                    if (!hasFieldCtrl) {
                      runsToRemove.push(extra);
                    } else {
                      for (const oldT of getDirectChildrenByLocalName(extra, "t")) {
                        extra.removeChild(oldT);
                      }
                    }
                  }
                } else {
                  const newR = mkW("r");
                  const rPr = getDirectChildByLocalName(frame.beginRun, "rPr");
                  if (rPr) newR.appendChild(rPr.cloneNode(true));
                  const newT = mkW("t");
                  newT.textContent = sentinel;
                  newR.appendChild(newT);
                  p.insertBefore(newR, r);
                }
                patched = true;
                hasFields = true;
              }
            }
          }
        } else if (ln === "instrText") {
          if (stack.length > 0 && !stack[stack.length - 1].hasSeparate) {
            stack[stack.length - 1].instrParts.push(ch.textContent || "");
          }
        } else if (ln === "t") {
          if (stack.length > 0 && stack[stack.length - 1].hasSeparate) {
            const top = stack[stack.length - 1];
            if (top.resultRuns[top.resultRuns.length - 1] !== r) {
              top.resultRuns.push(r);
            }
          }
        }
      }
    }

    for (const rr of runsToRemove) {
      rr.parentNode?.removeChild(rr);
    }
  }

  return {
    patched,
    hasFields,
    xml: patched ? serializer.serializeToString(doc) : xmlText,
  };
}

function paragraphHasVisibleText(p: Element): boolean {
  const stack: Element[] = [p];
  while (stack.length > 0) {
    const cur = stack.pop()!;
    for (let i = 0; i < cur.children.length; i++) {
      const ch = cur.children[i];
      const ln = ch.localName;
      if (ln === "pPr" || ln === "rPr" || ln === "del" || ln === "delText") continue;
      if (ln === "t" && (ch.textContent || "").trim().length > 0) return true;
      stack.push(ch);
    }
  }
  return false;
}

function findLeadingLrpbSplitRun(p: Element): Element | null {
  // Detects whether docx-preview's splitBySection will clone an empty ghost <p> before a leading <w:lastRenderedPageBreak/>
  let foundBreakRun: Element | null = null;
  let seenContentBefore = false;
  let hasContentAfter = false;

  for (let i = 0; i < p.children.length; i++) {
    const ch = p.children[i];
    const ln = ch.localName;
    if (ln === "pPr" || ln === "bookmarkStart" || ln === "bookmarkEnd" || ln === "proofErr") {
      continue;
    }
    if (ln === "r") {
      for (let j = 0; j < ch.children.length; j++) {
        const rc = ch.children[j];
        const rln = rc.localName;
        if (rln === "rPr") continue;
        if (
          !foundBreakRun &&
          (rln === "lastRenderedPageBreak" ||
            (rln === "br" && (getXmlLocalAttr(rc, "type") || "").toLowerCase() === "page"))
        ) {
          if (seenContentBefore) return null;
          foundBreakRun = ch;
          continue;
        }
        if (
          (rln === "t" && (rc.textContent || "").length > 0) ||
          rln === "drawing" ||
          rln === "object" ||
          rln === "pict" ||
          rln === "sym" ||
          rln === "tab"
        ) {
          if (!foundBreakRun) {
            seenContentBefore = true;
            return null;
          } else {
            hasContentAfter = true;
          }
        }
      }
    } else if (ln === "hyperlink" || ln === "ins" || ln === "smartTag" || ln === "sdt") {
      if (!foundBreakRun) {
        if (paragraphHasVisibleText(ch)) return null;
      } else {
        hasContentAfter = true;
      }
    }
  }
  return foundBreakRun && hasContentAfter ? foundBreakRun : null;
}

function findFirstContentAnchorChild(p: Element): Element | null {
  for (let i = 0; i < p.children.length; i++) {
    const ch = p.children[i];
    const ln = ch.localName;
    if (ln === "pPr" || ln === "bookmarkStart" || ln === "bookmarkEnd" || ln === "proofErr") {
      continue;
    }
    if (ln === "r") {
      for (let j = 0; j < ch.children.length; j++) {
        const rc = ch.children[j];
        if (rc.localName === "t" && (rc.textContent || "").trim().length > 0) {
          return ch;
        }
      }
    } else if (ln === "hyperlink" || ln === "ins" || ln === "smartTag" || ln === "sdt") {
      if (paragraphHasVisibleText(ch)) return ch;
    }
  }
  return null;
}

async function patchDocumentXmlComprehensive(
  zip: JSZip,
  docXmlPath: string,
  docXmlText: string,
  hasRenderedPageBreaks: boolean,
  meta: DocLayoutMeta,
  parser: DOMParser,
  serializer: XMLSerializer
): Promise<{ patched: boolean; xml: string }> {
  const doc = parser.parseFromString(docXmlText, "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0 || !doc.documentElement) {
    return { patched: false, xml: docXmlText };
  }
  const root = doc.documentElement;
  const body = getDirectChildByLocalName(root, "body");
  if (!body) return { patched: false, xml: docXmlText };

  const wNs = root.namespaceURI || W_NS;
  const wPrefix = root.prefix;
  const mkW = (local: string) => doc.createElementNS(wNs, wPrefix ? `${wPrefix}:${local}` : local);
  let patched = false;

  // Ensure xmlns:r exists on root if we inject headerReference / footerReference
  const ensureRelNsOnRoot = () => {
    if (!root.getAttribute("xmlns:r")) {
      root.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:r", R_NS);
    }
  };

  // Find max existing bookmark id
  let nextBmId = 900000;
  const existingBms = doc.getElementsByTagNameNS("*", "bookmarkStart");
  for (let i = 0; i < existingBms.length; i++) {
    const idVal = parseInt(getXmlLocalAttr(existingBms[i], "id") || "", 10);
    if (Number.isFinite(idVal) && idVal >= nextBmId) {
      nextBmId = idVal + 1;
    }
  }
  const insertBookmark = (parentP: Element, name: string, beforeNode: Node | null) => {
    const idStr = String(nextBmId++);
    const bs = mkW("bookmarkStart");
    bs.setAttributeNS(wNs, wPrefix ? `${wPrefix}:id` : "w:id", idStr);
    bs.setAttributeNS(wNs, wPrefix ? `${wPrefix}:name` : "w:name", name);
    const be = mkW("bookmarkEnd");
    be.setAttributeNS(wNs, wPrefix ? `${wPrefix}:id` : "w:id", idStr);
    parentP.insertBefore(bs, beforeNode);
    parentP.insertBefore(be, beforeNode);
    patched = true;
  };

  // 1. Next-Page section break patch (for docs with lastRenderedPageBreak)
  const bodyChildren = Array.from(body.children);
  if (hasRenderedPageBreaks) {
    for (let i = 0; i < bodyChildren.length; i++) {
      const child = bodyChildren[i];
      if (child.localName !== "p") continue;
      const pPr = getDirectChildByLocalName(child, "pPr");
      if (!pPr) continue;
      const sectPr = getDirectChildByLocalName(pPr, "sectPr");
      if (!sectPr) continue;

      const typeEl = getDirectChildByLocalName(sectPr, "type");
      const secType = (typeEl ? getXmlLocalAttr(typeEl, "val") : null)?.toLowerCase() || "nextpage";
      if (secType === "continuous") continue;

      let nextContentIdx = -1;
      for (let j = i + 1; j < bodyChildren.length; j++) {
        const ln = bodyChildren[j].localName;
        if (ln === "sectPr" || ln === "bookmarkStart" || ln === "bookmarkEnd" || ln === "proofErr") {
          continue;
        }
        nextContentIdx = j;
        break;
      }
      if (nextContentIdx === -1) continue;
      if (paragraphHasPageBreak(child)) continue;
      const nextEl = bodyChildren[nextContentIdx];
      if (nextEl.localName === "p" && paragraphStartsWithPageBreak(nextEl)) continue;

      const runEl = mkW("r");
      const brEl = mkW("br");
      brEl.setAttributeNS(wNs, wPrefix ? `${wPrefix}:type` : "w:type", "page");
      runEl.appendChild(brEl);
      child.appendChild(runEl);
      patched = true;
    }
  }

  // 2. Collect all sectPr in document order & fix titlePg / evenAndOddHeaders / multi-section inheritance
  const sectPrList: Element[] = [];
  for (const ch of bodyChildren) {
    if (ch.localName === "p") {
      const pPr = getDirectChildByLocalName(ch, "pPr");
      const sp = pPr ? getDirectChildByLocalName(pPr, "sectPr") : null;
      if (sp) sectPrList.push(sp);
    }
  }
  const trailingSectPr = getDirectChildByLocalName(body, "sectPr");
  if (trailingSectPr) sectPrList.push(trailingSectPr);

  const docRelsPath =
    Object.keys(zip.files).find((p) => p.toLowerCase() === "word/_rels/document.xml.rels") ||
    "word/_rels/document.xml.rels";
  let docRelsDoc: Document | null = null;
  let docRelsChanged = false;
  let emptyHdrRelId: string | null = null;
  let emptyFtrRelId: string | null = null;

  const ensureEmptyHeaderFooterRel = async (kind: "header" | "footer"): Promise<string> => {
    if (kind === "header" && emptyHdrRelId) return emptyHdrRelId;
    if (kind === "footer" && emptyFtrRelId) return emptyFtrRelId;

    if (!docRelsDoc) {
      const rf = zip.file(docRelsPath);
      const rtxt = rf
        ? await rf.async("string")
        : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
      docRelsDoc = parser.parseFromString(rtxt, "application/xml");
    }
    const relRoot = docRelsDoc.documentElement;
    const usedIds = new Set<string>();
    const existingRels = docRelsDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < existingRels.length; i++) {
      const id = existingRels[i].getAttribute("Id");
      if (id) usedIds.add(id);
    }

    const baseId = kind === "header" ? "rIdOvEmptyHdr" : "rIdOvEmptyFtr";
    let newId = baseId;
    let suffix = 1;
    while (usedIds.has(newId)) newId = `${baseId}${suffix++}`;

    const targetName = kind === "header" ? "__ov_empty_hdr.xml" : "__ov_empty_ftr.xml";
    const relType =
      kind === "header"
        ? "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
        : "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
    const relEl = docRelsDoc.createElementNS(relRoot.namespaceURI, "Relationship");
    relEl.setAttribute("Id", newId);
    relEl.setAttribute("Type", relType);
    relEl.setAttribute("Target", targetName);
    relRoot.appendChild(relEl);
    docRelsChanged = true;

    const emptyXml =
      kind === "header"
        ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}"/>`
        : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W_NS}"/>`;
    zip.file(`word/${targetName}`, emptyXml);

    if (kind === "header") emptyHdrRelId = newId;
    else emptyFtrRelId = newId;
    return newId;
  };

  const inheritedHdr: Record<string, string | null> = { default: null, first: null, even: null };
  const inheritedFtr: Record<string, string | null> = { default: null, first: null, even: null };

  for (let sIdx = 0; sIdx < sectPrList.length; sIdx++) {
    const sp = sectPrList[sIdx];

    // Extract pgNumType
    const pgNumEl = getDirectChildByLocalName(sp, "pgNumType");
    const startRaw = pgNumEl ? parseInt(getXmlLocalAttr(pgNumEl, "start") || "", 10) : NaN;
    const pgNumStart = Number.isFinite(startRaw) ? startRaw : null;
    const pgNumFmt = pgNumEl ? getXmlLocalAttr(pgNumEl, "fmt") : null;

    // Extract docGrid — STRICTLY active ONLY when w:type is lines / linesAndChars / snapToChars
    const dgEl = getDirectChildByLocalName(sp, "docGrid");
    const dgType = (dgEl ? getXmlLocalAttr(dgEl, "type") : null)?.trim().toLowerCase() || "default";
    const dgPitchRaw = dgEl ? parseInt(getXmlLocalAttr(dgEl, "linePitch") || "", 10) : NaN;
    const dgPitchPt = Number.isFinite(dgPitchRaw) && dgPitchRaw > 0 ? dgPitchRaw / 20 : 0;
    const gridActive =
      (dgType === "lines" || dgType === "linesandchars" || dgType === "snaptochars") && dgPitchPt > 0;

    meta.sections.push({
      index: sIdx,
      pgNumStart,
      pgNumFmt,
      gridActive,
      gridLinePitchPt: dgPitchPt,
    });

    // Multi-section header/footer reference inheritance + titlePg / evenAndOddHeaders blank blockers
    const curHdr: Record<string, string | null> = { default: null, first: null, even: null };
    const curFtr: Record<string, string | null> = { default: null, first: null, even: null };
    for (const hr of getDirectChildrenByLocalName(sp, "headerReference")) {
      const t = (getXmlLocalAttr(hr, "type") || "default").toLowerCase();
      const id = getRelIdAttr(hr);
      if (id) curHdr[t] = id;
    }
    for (const fr of getDirectChildrenByLocalName(sp, "footerReference")) {
      const t = (getXmlLocalAttr(fr, "type") || "default").toLowerCase();
      const id = getRelIdAttr(fr);
      if (id) curFtr[t] = id;
    }

    const injectRef = (tag: "headerReference" | "footerReference", type: string, rId: string) => {
      ensureRelNsOnRoot();
      const elRef = mkW(tag);
      elRef.setAttributeNS(wNs, wPrefix ? `${wPrefix}:type` : "w:type", type);
      elRef.setAttributeNS(R_NS, "r:id", rId);
      sp.insertBefore(elRef, sp.firstChild);
      patched = true;
    };

    for (const t of ["default", "first", "even"] as const) {
      if (curHdr[t]) {
        inheritedHdr[t] = curHdr[t];
      } else if (sIdx > 0 && inheritedHdr[t]) {
        curHdr[t] = inheritedHdr[t];
        injectRef("headerReference", t, inheritedHdr[t]!);
      }
      if (curFtr[t]) {
        inheritedFtr[t] = curFtr[t];
      } else if (sIdx > 0 && inheritedFtr[t]) {
        curFtr[t] = inheritedFtr[t];
        injectRef("footerReference", t, inheritedFtr[t]!);
      }
    }

    const titlePg = isXmlBoolTrue(getDirectChildByLocalName(sp, "titlePg"), true);
    const hasAnyHdr = Boolean(curHdr.default || curHdr.first || curHdr.even);
    const hasAnyFtr = Boolean(curFtr.default || curFtr.first || curFtr.even);

    if (titlePg && hasAnyHdr && !curHdr.first) {
      const emptyId = await ensureEmptyHeaderFooterRel("header");
      injectRef("headerReference", "first", emptyId);
    }
    if (titlePg && hasAnyFtr && !curFtr.first) {
      const emptyId = await ensureEmptyHeaderFooterRel("footer");
      injectRef("footerReference", "first", emptyId);
    }
    if (meta.evenAndOddHeaders && hasAnyHdr && !curHdr.even) {
      const emptyId = await ensureEmptyHeaderFooterRel("header");
      injectRef("headerReference", "even", emptyId);
    }
    if (meta.evenAndOddHeaders && hasAnyFtr && !curFtr.even) {
      const emptyId = await ensureEmptyHeaderFooterRel("footer");
      injectRef("footerReference", "even", emptyId);
    }
  }

  if (docRelsChanged && docRelsDoc) {
    zip.file(docRelsPath, serializer.serializeToString(docRelsDoc));
  }

  // 3. Walk w:body to inject section anchors, ghost-split markers, outlineLvl bookmarks, nosnap markers, and normalize omitted lineRule
  let curSectIdx = 0;
  const anchoredSections = new Set<number>();
  let olSeq = 0;
  let ghostSeq = 0;
  let noSnapSeq = 0;
  let padSeq = 0;

  const processBodyParagraph = (p: Element, isTopLevelBody: boolean) => {
    const pPr = getDirectChildByLocalName(p, "pPr");

    // Normalize <w:spacing w:line="..."> lacking w:lineRule -> explicit "auto" per ECMA-376
    if (pPr) {
      const sp = getDirectChildByLocalName(pPr, "spacing");
      if (sp && getXmlLocalAttr(sp, "line") !== null && getXmlLocalAttr(sp, "lineRule") === null) {
        sp.setAttributeNS(wNs, wPrefix ? `${wPrefix}:lineRule` : "w:lineRule", "auto");
        patched = true;
      }
    }

    // Check leading lastRenderedPageBreak ghost split (only top-level paragraphs split by docx-preview)
    let leadingBreakRun: Element | null = null;
    if (isTopLevelBody && hasRenderedPageBreaks) {
      leadingBreakRun = findLeadingLrpbSplitRun(p);
      if (leadingBreakRun) {
        insertBookmark(p, `__ov_ghost_p_${ghostSeq++}`, leadingBreakRun);
        meta.injectedGhostCount++;
      }
    }

    const firstContentChild = findFirstContentAnchorChild(p);
    const afterFirstContentNode = firstContentChild ? firstContentChild.nextSibling : null;

    // Anchor first paragraph of each Word section
    if (!anchoredSections.has(curSectIdx)) {
      anchoredSections.add(curSectIdx);
      const anchorBefore = leadingBreakRun
        ? afterFirstContentNode
        : pPr
        ? pPr.nextSibling
        : p.firstChild;
      insertBookmark(p, `__ov_sect_${curSectIdx}`, anchorBefore);
    }

    // Resolve effective outlineLvl (direct pPr/outlineLvl > style basedOn chain; val === 9 strictly excluded)
    let effectiveOl: number | null = null;
    let pStyleId: string | null = null;
    if (pPr) {
      const psEl = getDirectChildByLocalName(pPr, "pStyle");
      pStyleId = psEl ? getXmlLocalAttr(psEl, "val") : null;
      const olEl = getDirectChildByLocalName(pPr, "outlineLvl");
      if (olEl) {
        const v = parseInt(getXmlLocalAttr(olEl, "val") || "", 10);
        if (Number.isFinite(v) && v >= 0 && v <= 9) {
          effectiveOl = v;
        }
      }
    }
    if (effectiveOl === null && pStyleId && meta.stylesById[pStyleId]) {
      effectiveOl = meta.stylesById[pStyleId].outlineLvl;
    }
    if (effectiveOl !== null && effectiveOl >= 0 && effectiveOl <= 8 && firstContentChild) {
      // Always place AFTER first non-empty content run so leading lastRenderedPageBreak never leaves it on the ghost clone!
      insertBookmark(p, `__ov_ol_${effectiveOl}_${olSeq++}`, afterFirstContentNode);
      meta.injectedOutlineCount++;
    } else if (effectiveOl === 9 && firstContentChild) {
      // Explicitly excluded from outline (body text level 9) — block fallback class heuristics
      insertBookmark(p, `__ov_ol_none_${olSeq++}`, afterFirstContentNode);
    }

    // Mark explicit snapToGrid="0" inside grid-active sections
    const curSecMeta = meta.sections[curSectIdx];
    if (curSecMeta?.gridActive) {
      let snapVal: boolean | null = null;
      if (pPr) {
        const sgEl = getDirectChildByLocalName(pPr, "snapToGrid");
        if (sgEl) snapVal = isXmlBoolTrue(sgEl, true);
      }
      if (snapVal === null && pStyleId && meta.stylesById[pStyleId]) {
        snapVal = meta.stylesById[pStyleId].snapToGrid;
      }
      if (snapVal === false) {
        const anchorBefore = leadingBreakRun ? afterFirstContentNode : pPr ? pPr.nextSibling : p.firstChild;
        insertBookmark(p, `__ov_nosnap_${noSnapSeq++}`, anchorBefore);
      }
    }

    // Inject <w:pBdr> w:space padding anchor (docx-preview ignores w:space on paragraph borders)
    const directBdrSpace = parsePBdrSpaceFromPPr(pPr);
    const styleBdrSpace =
      pStyleId && meta.stylesById[pStyleId]
        ? meta.stylesById[pStyleId].bdrSpace
        : [null, null, null, null];
    const effPadT = directBdrSpace[0] ?? styleBdrSpace[0] ?? 0;
    const effPadR = directBdrSpace[1] ?? styleBdrSpace[1] ?? 0;
    const effPadB = directBdrSpace[2] ?? styleBdrSpace[2] ?? 0;
    const effPadL = directBdrSpace[3] ?? styleBdrSpace[3] ?? 0;
    if (effPadT > 0 || effPadR > 0 || effPadB > 0 || effPadL > 0) {
      const padAnchor = leadingBreakRun
        ? afterFirstContentNode
        : pPr
        ? pPr.nextSibling
        : p.firstChild;
      insertBookmark(
        p,
        `__ov_pad_${effPadT}_${effPadR}_${effPadB}_${effPadL}_${padSeq++}`,
        padAnchor
      );
    }

    // Advance section index if this top-level paragraph ends a section
    if (isTopLevelBody && pPr && getDirectChildByLocalName(pPr, "sectPr")) {
      curSectIdx++;
    }
  };

  const walkContainer = (container: Element, isTopLevelBody: boolean) => {
    for (const ch of Array.from(container.children)) {
      const ln = ch.localName;
      if (ln === "p") {
        processBodyParagraph(ch, isTopLevelBody);
      } else if (ln === "sdt") {
        const sdtContent = getDirectChildByLocalName(ch, "sdtContent");
        if (sdtContent) walkContainer(sdtContent, isTopLevelBody);
      } else if (ln === "tbl") {
        for (const tr of getDirectChildrenByLocalName(ch, "tr")) {
          for (const tc of getDirectChildrenByLocalName(tr, "tc")) {
            walkContainer(tc, false);
          }
        }
      }
    }
  };

  walkContainer(body, true);

  return {
    patched,
    xml: patched ? serializer.serializeToString(doc) : docXmlText,
  };
}

// =========================================================================
// Post-render DOM enhancements (v1.6.1: CSS cascade, Word line metrics,
// ghost cleanup, dynamic fields, table flow, semantic dark paper)
// =========================================================================

function patchDocxStyleSheet(meta: DocLayoutMeta | null) {
  const styles = Array.from(el.docStyleHost.querySelectorAll("style"));
  if (styles.length === 0) return;

  const normalCss = meta?.defaultParaCssName || null;
  const minorEa = meta?.themeMinorEa || null;
  const majorEa = meta?.themeMajorEa || null;

  for (const st of styles) {
    let css = st.textContent || "";
    if (!css) continue;

    // 1. Inject theme East Asian font CSS variables into theme style block
    if (css.includes("--docx-minorHAnsi-font") || css.includes("--docx-majorHAnsi-font")) {
      if (minorEa && !css.includes("--docx-minorEastAsia-font")) {
        css = css.replace(/(--docx-minorHAnsi-font:[^;]+;)/, `$1\n  --docx-minorEastAsia-font: '${minorEa}';`);
      }
      if (majorEa && !css.includes("--docx-majorEastAsia-font")) {
        css = css.replace(/(--docx-majorHAnsi-font:[^;]+;)/, `$1\n  --docx-majorEastAsia-font: '${majorEa}';`);
      }
    }

    // 2. Downgrade predefined & docDefaults .docx p / .docx span to :where(...) (0,0,0)
    //    so Normal rPr (:where(.docx p span)) overrides docDefaults while named styles beat both!
    css = css.replace(/(^|\r?\n)\.docx p(\s*\{)/g, "$1:where(.docx p)$2");
    css = css.replace(/(^|\r?\n)\.docx span(\s*\{)/g, "$1:where(.docx span)$2");

    // 3. Rewrite Normal default paragraph style selectors (per main-agent Fix 1)
    if (normalCss) {
      const ncEsc = escapeRegex(normalCss);
      css = css.replace(
        new RegExp(`(^|\\r?\\n)\\.docx p,\\s*p\\.${ncEsc} span(\\s*\\{)`, "g"),
        `$1:where(.docx p), :where(.docx p span), p.${normalCss} span$2`
      );
      css = css.replace(
        new RegExp(`(^|\\r?\\n)\\.docx p,\\s*p\\.${ncEsc}(\\s*\\{)`, "g"),
        `$1:where(.docx p), p.${normalCss}$2`
      );
    }

    // 4. Preserve East Asian fallback when font-family references only minorHAnsi / majorHAnsi theme var
    if (minorEa) {
      css = css.replace(
        /font-family:\s*var\(--docx-minorHAnsi-font\)\s*;/g,
        `font-family: var(--docx-minorHAnsi-font), '${minorEa}';`
      );
    }
    if (majorEa) {
      css = css.replace(
        /font-family:\s*var\(--docx-majorHAnsi-font\)\s*;/g,
        `font-family: var(--docx-majorHAnsi-font), '${majorEa}';`
      );
    }

    st.textContent = css;
  }
}

function cleanupGhostSplitParagraphs() {
  const markers = Array.from(el.docBodyHost.querySelectorAll<HTMLElement>('span[id^="__ov_ghost_p_"]'));
  for (const mk of markers) {
    const p = mk.closest("p");
    if (!p) {
      mk.remove();
      continue;
    }
    const text = (p.textContent || "").trim();
    const hasMedia = p.querySelector("img, svg, math, table, canvas, object, br") !== null;
    if (!text && !hasMedia) {
      p.remove();
    } else {
      mk.remove();
    }
  }
}

function applyParagraphBorderAndShadingPadding() {
  const markers = Array.from(el.docBodyHost.querySelectorAll<HTMLElement>('span[id^="__ov_pad_"]'));
  for (const mk of markers) {
    const m = mk.id.match(/^__ov_pad_([0-9.]+)_([0-9.]+)_([0-9.]+)_([0-9.]+)_/);
    const p = mk.closest("p") as HTMLElement | null;
    if (m && p) {
      const [t, r, b, l] = [Number(m[1]), Number(m[2]), Number(m[3]), Number(m[4])];
      if (t > 0 && !p.style.paddingTop) p.style.paddingTop = `${t}pt`;
      if (r > 0 && !p.style.paddingRight) p.style.paddingRight = `${r}pt`;
      if (b > 0 && !p.style.paddingBottom) p.style.paddingBottom = `${b}pt`;
      if (l > 0 && !p.style.paddingLeft) p.style.paddingLeft = `${l}pt`;
    }
    mk.remove();
  }

  // In continuous flow cards, shaded banner paragraphs without pBdr wrap across multiple lines on narrow sidepanes;
  // add gentle horizontal breathing room so wrapped lines never hug the left edge of the background box.
  if (layoutMode === "flow") {
    const shadedParas = el.docBodyHost.querySelectorAll<HTMLElement>("section.docx > article p[style*='background']");
    for (const p of shadedParas) {
      if (p.style.backgroundColor && p.style.backgroundColor !== "transparent") {
        if (!p.style.paddingLeft) p.style.paddingLeft = "8px";
        if (!p.style.paddingRight) p.style.paddingRight = "8px";
      }
    }
  }
}

const LATIN_SINGLE_RATIO: Array<[RegExp, number]> = [
  [/\b(calibri|aptos|carlito)\b/i, 1.221],
  [/\b(cambria|georgia|caladea)\b/i, 1.172],
  [/\b(consolas|courier\s*new)\b/i, 1.17],
  [/\b(segoe\s*ui)\b/i, 1.33],
  [/\b(times\s*new\s*roman|arial|helvetica|tahoma|verdana)\b/i, 1.15],
];

const CJK_WIN_RATIO: Array<[RegExp, number]> = [
  [/微软雅黑|microsoft\s*yahei/i, 1.3198],
  [/等线|dengxian/i, 1.042],
  [/宋体|simsun|nsimsun|新宋体|黑体|simhei|楷体|kaiti|仿宋|fangsong|华文|stsong|stkaiti|stfangsong/i, 1.0],
  [/pingfang|hiragino|noto\s*sans\s*cjk|source\s*han|meiryo|yu\s*gothic|malgun/i, 1.15],
];

function resolveLatinSingleRatio(fontFamily: string, fallbackLatin: string | null): number {
  const parts = fontFamily.split(",").map((s) => s.replace(/^["'\s]+|["'\s]+$/g, ""));
  for (const part of parts) {
    for (const [re, ratio] of LATIN_SINGLE_RATIO) {
      if (re.test(part)) return ratio;
    }
  }
  if (fallbackLatin) {
    for (const [re, ratio] of LATIN_SINGLE_RATIO) {
      if (re.test(fallbackLatin)) return ratio;
    }
  }
  return 1.15;
}

function resolveCjkSingleRatio(
  fontFamily: string,
  fallbackEa: string | null,
  useFELayout: boolean
): number {
  const mult = useFELayout ? 1.3 : 1.0;
  const parts = fontFamily.split(",").map((s) => s.replace(/^["'\s]+|["'\s]+$/g, ""));
  for (const part of parts) {
    for (const [re, winRatio] of CJK_WIN_RATIO) {
      if (re.test(part)) return winRatio * mult;
    }
  }
  if (fallbackEa) {
    for (const [re, winRatio] of CJK_WIN_RATIO) {
      if (re.test(fallbackEa)) return winRatio * mult;
    }
  }
  return useFELayout ? 1.35 : 1.2;
}

function getParagraphStyleInfo(p: HTMLElement, meta: DocLayoutMeta): StyleLayoutInfo | null {
  for (const cls of Array.from(p.classList)) {
    if (cls.startsWith("docx_") && meta.stylesByCss[cls]) {
      return meta.stylesByCss[cls];
    }
  }
  if (meta.defaultParaStyleId && meta.stylesById[meta.defaultParaStyleId]) {
    return meta.stylesById[meta.defaultParaStyleId];
  }
  return null;
}

function applyWordLineMetrics(meta: DocLayoutMeta | null) {
  if (!meta) return;
  const sections = Array.from(el.docBodyHost.querySelectorAll<HTMLElement>("section.docx"));
  if (sections.length === 0) return;

  const defaultStyleInfo =
    (meta.defaultParaStyleId && meta.stylesById[meta.defaultParaStyleId]) || null;
  const docFallbackLatin =
    defaultStyleInfo?.latinFont || meta.docDefaultLatinFont || meta.themeMinorLatin;
  const docFallbackEa =
    defaultStyleInfo?.eaFont || meta.docDefaultEaFont || meta.themeMinorEa;

  // Batched read pass -> batched write pass (zero layout thrashing)
  const updates: Array<{ p: HTMLElement; lineHeight: string; minHeight?: string }> = [];
  let curSectIdx = 0;

  for (const sec of sections) {
    // Advance section index if this section carries a __ov_sect_N anchor
    const sectMarks = sec.querySelectorAll<HTMLElement>('span[id^="__ov_sect_"]');
    if (sectMarks.length > 0) {
      const m = sectMarks[0].id.match(/^__ov_sect_(\d+)$/);
      if (m) curSectIdx = Number(m[1]);
    }
    const secMeta = meta.sections[curSectIdx] || meta.sections[meta.sections.length - 1] || null;
    const paragraphs = sec.querySelectorAll<HTMLElement>("p");

    for (const p of paragraphs) {
      // Determine effective lineRule & line multiplier/pt
      let lineRule: "auto" | "atLeast" | "exact" = "auto";
      let lineMult = 1.0;
      let atLeastPt = 0;

      const inlineLH = (p.style.lineHeight || "").trim();
      if (inlineLH) {
        const mAtLeast =
          inlineLH.match(/^calc\(\s*100%\s*\+\s*([0-9.]+)(pt|px)\s*\)$/i) ||
          inlineLH.match(/^calc\(\s*([0-9.]+)(pt|px)\s*\+\s*100%\s*\)$/i);
        if (mAtLeast) {
          lineRule = "atLeast";
          const val = Number(mAtLeast[1]);
          atLeastPt = mAtLeast[2].toLowerCase() === "px" ? (val * 72) / 96 : val;
        } else if (/^[0-9]+(?:\.[0-9]+)?$/.test(inlineLH)) {
          lineRule = "auto";
          lineMult = Number(inlineLH);
        } else if (/^[0-9]+(?:\.[0-9]+)?(?:pt|px)$/i.test(inlineLH)) {
          lineRule = "exact";
        } else {
          continue;
        }
      } else {
        const stInfo = getParagraphStyleInfo(p, meta);
        const effRule = (stInfo?.lineRule || meta.docDefaultLineRule || "auto").toLowerCase();
        const effLine = stInfo?.line ?? meta.docDefaultLine;
        if (effRule === "exact") {
          lineRule = "exact";
        } else if (effRule === "atleast" && effLine && effLine > 0) {
          lineRule = "atLeast";
          atLeastPt = effLine / 20;
        } else if (effLine && effLine > 0) {
          lineRule = "auto";
          lineMult = effLine / 240;
        }
      }

      if (lineRule === "exact") continue;

      const stInfo = getParagraphStyleInfo(p, meta);
      const pFallbackLatin = stInfo?.latinFont || docFallbackLatin;
      const pFallbackEa = stInfo?.eaFont || docFallbackEa;

      const pCs = getComputedStyle(p);
      const pFontPt = ((parseFloat(pCs.fontSize) || 14.67) * 72) / 96;
      const pFF = pCs.fontFamily || "";

      const hasMedia = p.querySelector("img, svg, math, object, canvas") !== null;
      const spans = p.querySelectorAll<HTMLElement>("span");

      let maxLatinPt = 0;
      let latinFF = pFF;
      let maxCjkPt = 0;
      let cjkFF = pFF;
      let minNonSpacePt = Infinity;
      let maxRunPt = 0;
      let hasAnyVisibleText = false;

      let cachedPlainSpanPt: number | null = null;
      let cachedPlainSpanFF: string | null = null;

      for (const sp of spans) {
        if (sp.id && sp.id.startsWith("__ov_")) continue;
        if (sp.style.display === "none") continue;
        // Skip wrapper spans that contain nested spans to avoid double-counting
        if (sp.children.length > 0 && sp.querySelector("span")) continue;
        const txt = sp.textContent || "";
        if (!txt) continue;

        let pt = 0;
        let ff = "";
        const inlineSz = sp.style.fontSize;
        const inlineFf = sp.style.fontFamily;
        if (inlineSz && inlineFf) {
          pt = parseCssDimToPt(inlineSz);
          ff = inlineFf;
        } else if (!sp.className) {
          if (cachedPlainSpanPt === null) {
            const scs = getComputedStyle(sp);
            cachedPlainSpanPt = ((parseFloat(scs.fontSize) || 14.67) * 72) / 96;
            cachedPlainSpanFF = scs.fontFamily || pFF;
          }
          pt = inlineSz ? parseCssDimToPt(inlineSz) : cachedPlainSpanPt;
          ff = inlineFf || cachedPlainSpanFF || pFF;
        } else {
          const scs = getComputedStyle(sp);
          pt = ((parseFloat(scs.fontSize) || 14.67) * 72) / 96;
          ff = scs.fontFamily || pFF;
        }
        if (pt <= 0) pt = pFontPt;

        const trimmed = txt.trim();
        if (trimmed.length > 0) {
          hasAnyVisibleText = true;
          if (pt < minNonSpacePt) minNonSpacePt = pt;
          if (pt > maxRunPt) maxRunPt = pt;
        }

        const hasCjk = CJK_CHAR_RE.test(txt);
        const hasLatin = /[\x21-\x7E]/.test(txt);
        if (hasCjk && pt >= maxCjkPt) {
          maxCjkPt = pt;
          cjkFF = ff;
        }
        if (hasLatin && pt >= maxLatinPt) {
          maxLatinPt = pt;
          latinFF = ff;
        }
      }

      // Guard against locking a tiny fixed line-height over giant mixed inline runs or math/media
      if (hasMedia && maxRunPt > 0 && minNonSpacePt < Infinity && maxRunPt > minNonSpacePt * 1.25) {
        continue;
      }

      let baseSinglePt: number;
      if (!hasAnyVisibleText) {
        const latR = resolveLatinSingleRatio(pFF, pFallbackLatin);
        baseSinglePt = pFontPt * latR;
      } else {
        const latH =
          maxLatinPt > 0 ? maxLatinPt * resolveLatinSingleRatio(latinFF, pFallbackLatin) : 0;
        const cjkH =
          maxCjkPt > 0 ? maxCjkPt * resolveCjkSingleRatio(cjkFF, pFallbackEa, meta.useFELayout) : 0;
        baseSinglePt = Math.max(latH, cjkH);
        if (baseSinglePt <= 0) {
          baseSinglePt = pFontPt * resolveLatinSingleRatio(pFF, pFallbackLatin);
        }
      }

      let targetPt =
        lineRule === "atLeast" ? Math.max(baseSinglePt, atLeastPt) : baseSinglePt * lineMult;

      // Explicit docGrid snapping — strictly ONLY when w:type is lines/linesAndChars/snapToChars
      const inHeaderFooter = p.closest("header, footer") !== null;
      const noSnap = p.querySelector('span[id^="__ov_nosnap_"]') !== null;
      if (!inHeaderFooter && lineRule === "auto" && secMeta?.gridActive && !noSnap) {
        const pitch = secMeta.gridLinePitchPt;
        if (pitch > 0) {
          targetPt = Math.ceil((targetPt - 0.05) / pitch) * pitch;
        }
      }

      // Never lock line-height below max run font size * 1.05
      if (maxRunPt > 0 && targetPt < maxRunPt * 1.05) {
        targetPt = maxRunPt * 1.05;
      }

      const lhStr = `${targetPt.toFixed(2)}pt`;
      updates.push({
        p,
        lineHeight: lhStr,
        minHeight: !hasAnyVisibleText ? lhStr : undefined,
      });
    }
  }

  for (const u of updates) {
    u.p.style.lineHeight = u.lineHeight;
    if (u.minHeight) u.p.style.minHeight = u.minHeight;
  }
}

function normalizeTablesForLayout() {
  const sections = Array.from(el.docBodyHost.querySelectorAll<HTMLElement>("section.docx"));
  for (const sec of sections) {
    const tables = Array.from(sec.querySelectorAll<HTMLTableElement>("table"));
    for (const tbl of tables) {
      if (layoutMode === "flow") {
        // Fix docx-preview ignoreWidth fallthrough bug (tblW + <col width>)
        tbl.style.width = "100%";
        tbl.style.maxWidth = "100%";
        tbl.style.tableLayout = "auto";
        for (const col of tbl.querySelectorAll<HTMLElement>("col")) {
          col.style.width = "auto";
        }
        // Only strip fixed pixel/pt cell widths on narrow-friendly tables (<= 4 cols) so columns rebalance cleanly;
        // for wide data tables (>= 5 cols), wrap in horizontal scroll if still wider than card
        const firstRow = tbl.rows[0];
        const colCount = firstRow ? firstRow.cells.length : 0;
        if (colCount <= 4) {
          for (const cell of tbl.querySelectorAll<HTMLElement>("td, th")) {
            if (cell.style.width && !cell.style.width.endsWith("%")) {
              cell.style.width = "";
            }
          }
        }
        if (tbl.parentElement && !tbl.parentElement.classList.contains("ov-table-scroll") && !tbl.closest("td, th")) {
          const container = tbl.closest("article, section.docx") as HTMLElement | null;
          if (container && tbl.scrollWidth > container.clientWidth + 4) {
            const wrap = document.createElement("div");
            wrap.className = "ov-table-scroll";
            tbl.parentNode?.insertBefore(wrap, tbl);
            wrap.appendChild(tbl);
          }
        }
      } else {
        // Paginated mode: compare against the physical paper sheet (section.docx), NOT article!
        // Word form tables routinely extend into the page's right margin while fitting inside the paper.
        if (!tbl.closest("td, th")) {
          const secRect = sec.getBoundingClientRect();
          const tblRect = tbl.getBoundingClientRect();
          if (secRect.width > 0 && tblRect.width > 0) {
            const availPaperPx = Math.max(160, secRect.right - tblRect.left - 10);
            const actualRightOverflow = Math.max(tblRect.right - (secRect.right - 8), tbl.scrollWidth - availPaperPx);
            if (actualRightOverflow <= 2) {
              continue;
            }
            if (tbl.scrollWidth <= availPaperPx * 1.18) {
              tbl.style.width = `${Math.floor(availPaperPx)}px`;
              tbl.style.maxWidth = `${Math.floor(availPaperPx)}px`;
              tbl.style.tableLayout = "auto";
              for (const col of tbl.querySelectorAll<HTMLElement>("col")) {
                col.style.width = "auto";
              }
            } else if (tbl.parentElement && !tbl.parentElement.classList.contains("ov-table-scroll")) {
              const wrap = document.createElement("div");
              wrap.className = "ov-table-scroll";
              wrap.style.width = `${Math.floor(availPaperPx)}px`;
              wrap.style.maxWidth = `${Math.floor(availPaperPx)}px`;
              tbl.parentNode?.insertBefore(wrap, tbl);
              wrap.appendChild(tbl);
            }
          }
        }
      }
    }
  }
}

function formatPageNumber(num: number, fmt: string | null | undefined): string {
  const n = Math.max(1, Math.floor(num));
  const f = (fmt || "decimal").trim();
  if (f === "roman" || f === "lowerRoman" || f === "ROMAN" || f === "upperRoman") {
    const table: Array<[number, string]> = [
      [1000, "M"], [900, "CM"], [500, "D"], [400, "CD"],
      [100, "C"], [90, "XC"], [50, "L"], [40, "XL"],
      [10, "X"], [9, "IX"], [5, "V"], [4, "IV"], [1, "I"],
    ];
    let rem = n;
    let out = "";
    for (const [val, sym] of table) {
      while (rem >= val) {
        out += sym;
        rem -= val;
      }
    }
    return f === "roman" || f === "lowerRoman" ? out.toLowerCase() : out;
  }
  if (f === "alphabetic" || f === "lowerLetter" || f === "ALPHABETIC" || f === "upperLetter") {
    let rem = n;
    let out = "";
    while (rem > 0) {
      rem--;
      out = String.fromCharCode(65 + (rem % 26)) + out;
      rem = Math.floor(rem / 26);
    }
    return f === "alphabetic" || f === "lowerLetter" ? out.toLowerCase() : out;
  }
  return String(n);
}

function resolveDynamicHeaderFooterFields(meta: DocLayoutMeta | null) {
  const sections = Array.from(el.docBodyHost.querySelectorAll<HTMLElement>("section.docx"));
  if (sections.length === 0) return;

  // Map each rendered section.docx to its Word section index
  const pageSectionIdx: number[] = [];
  let curSect = 0;
  for (let i = 0; i < sections.length; i++) {
    const marks = sections[i].querySelectorAll<HTMLElement>('span[id^="__ov_sect_"]');
    if (marks.length > 0) {
      const m = marks[0].id.match(/^__ov_sect_(\d+)$/);
      if (m) curSect = Number(m[1]);
    }
    pageSectionIdx.push(curSect);
  }

  // Count pages per Word section
  const sectionPageCounts = new Map<number, number>();
  for (const sIdx of pageSectionIdx) {
    sectionPageCounts.set(sIdx, (sectionPageCounts.get(sIdx) || 0) + 1);
  }

  const totalPages = pageSlots.length > 0 ? pageSlots.length : sections.length;
  const fieldRe = /\uE001OVF:(PAGE|NUMPAGES|SECTIONPAGES):([A-Za-z]*)\uE002/g;

  let runningPageNum = 0;
  let prevSect = -1;

  for (let i = 0; i < sections.length; i++) {
    const sIdx = pageSectionIdx[i];
    const secMeta = meta?.sections[sIdx] || null;
    if (sIdx !== prevSect && secMeta && secMeta.pgNumStart !== null) {
      runningPageNum = secMeta.pgNumStart;
    } else {
      runningPageNum += 1;
    }
    prevSect = sIdx;

    const secPages = sectionPageCounts.get(sIdx) || sections.length;
    const hfRoots = sections[i].querySelectorAll<HTMLElement>("header, footer");
    for (const hf of hfRoots) {
      const walker = document.createTreeWalker(hf, NodeFilter.SHOW_TEXT);
      let node: Node | null;
      while ((node = walker.nextNode())) {
        const val = node.nodeValue;
        if (!val || !val.includes(OVF_START)) continue;
        node.nodeValue = val.replace(fieldRe, (_full, kind: string, switchFmt: string) => {
          const fmt = switchFmt || secMeta?.pgNumFmt || "decimal";
          if (kind === "PAGE") return formatPageNumber(runningPageNum, fmt);
          if (kind === "NUMPAGES") return formatPageNumber(totalPages, fmt);
          if (kind === "SECTIONPAGES") return formatPageNumber(secPages, fmt);
          return "";
        });
      }
    }
  }

  // Clean up internal section & nosnap anchor spans (keep __ov_ol_ until buildOutline finishes)
  for (const mk of el.docBodyHost.querySelectorAll('span[id^="__ov_sect_"], span[id^="__ov_nosnap_"]')) {
    mk.remove();
  }
}

// =========================================================================
// Semantic WCAG-luminance Dark Paper remapping (replaces blind filter:invert)
// =========================================================================

function parseCssRgba(raw: string): [number, number, number, number] | null {
  const m = raw.match(/rgba?\(\s*([0-9.]+)\s*[,\s]\s*([0-9.]+)\s*[,\s]\s*([0-9.]+)(?:\s*[,/]\s*([0-9.]+))?\s*\)/i);
  if (!m) return null;
  return [
    Math.max(0, Math.min(255, Number(m[1]))),
    Math.max(0, Math.min(255, Number(m[2]))),
    Math.max(0, Math.min(255, Number(m[3]))),
    m[4] !== undefined ? Math.max(0, Math.min(1, Number(m[4]))) : 1,
  ];
}

function relLuminance(r: number, g: number, b: number): number {
  const lin = (v: number) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  };
  return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b);
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h * 60, s, l];
}

function hslToCss(h: number, s: number, l: number): string {
  return `hsl(${Math.round(h)}, ${Math.round(s * 100)}%, ${Math.round(l * 100)}%)`;
}

function applySemanticDarkPaper(enable: boolean) {
  // Always restore previous inline overrides first for 100% lossless round-trip
  if (darkPaperSaved.size > 0) {
    for (const [node, orig] of darkPaperSaved.entries()) {
      node.style.color = orig.color;
      node.style.backgroundColor = orig.bg;
      node.style.borderTopColor = orig.bt;
      node.style.borderRightColor = orig.br;
      node.style.borderBottomColor = orig.bb;
      node.style.borderLeftColor = orig.bl;
    }
    darkPaperSaved.clear();
  }

  if (!enable) {
    el.docBodyHost.classList.remove("dark-paper");
    return;
  }

  // Temporarily remove dark-paper class while reading TRUE original light-mode computed colors
  el.docBodyHost.classList.remove("dark-paper");
  const sections = Array.from(el.docBodyHost.querySelectorAll<HTMLElement>("section.docx"));
  if (sections.length === 0) {
    el.docBodyHost.classList.add("dark-paper");
    return;
  }

  const bgKindMap = new WeakMap<HTMLElement, "keep" | "remapped">();
  const fgCache = new Map<string, string | null>();
  const bgCache = new Map<string, { css: string | null; kind: "keep" | "remapped" }>();
  const bdrCache = new Map<string, string | null>();

  const mapBackground = (raw: string): { css: string | null; kind: "keep" | "remapped" } => {
    const hit = bgCache.get(raw);
    if (hit) return hit;
    const rgba = parseCssRgba(raw);
    if (!rgba || rgba[3] < 0.05) {
      const res = { css: null, kind: "remapped" as const };
      bgCache.set(raw, res);
      return res;
    }
    const [r, g, b] = rgba;
    const lum = relLuminance(r, g, b);
    const [h, s, l] = rgbToHsl(r, g, b);
    let res: { css: string | null; kind: "keep" | "remapped" };
    if (lum < 0.25) {
      // Already dark banner/shading (e.g. #1B365D): keep dark (L < 0.25), gently lift if ultra-dark
      const nextL = l < 0.24 ? Math.min(0.28, l + 0.03) : l;
      res = { css: hslToCss(h, Math.min(0.75, s), nextL), kind: "keep" };
    } else if (lum > 0.72) {
      // Light tint (e.g. #FFFFFF, #F7FAFC, #EBF2F7): map to subtle dark surface keeping hue
      const nextS = s > 0.08 ? Math.min(0.32, Math.max(0.16, s * 0.55)) : 0.08;
      const nextL = Math.max(0.12, Math.min(0.21, 0.14 + (1 - lum) * 0.24));
      res = { css: hslToCss(h, nextS, nextL), kind: "remapped" };
    } else {
      // Mid-tone shading/highlight: darken moderately to preserve hue while letting light text read cleanly
      res = { css: hslToCss(h, Math.min(0.6, s), 0.27), kind: "remapped" };
    }
    bgCache.set(raw, res);
    return res;
  };

  const mapForeground = (raw: string, onKeptDarkBg: boolean): string | null => {
    const key = `${onKeptDarkBg ? "K" : "D"}|${raw}`;
    if (fgCache.has(key)) return fgCache.get(key)!;
    const rgba = parseCssRgba(raw);
    if (!rgba || rgba[3] < 0.05) {
      fgCache.set(key, null);
      return null;
    }
    const [r, g, b] = rgba;
    const lum = relLuminance(r, g, b);
    if (onKeptDarkBg) {
      // Light text on dark banner (#FFFFFF, #D9E6F2) stays completely intact!
      const out = lum >= 0.45 ? null : "#dce2ec";
      fgCache.set(key, out);
      return out;
    }
    if (lum >= 0.48) {
      fgCache.set(key, null);
      return null;
    }
    const [h, s, l] = rgbToHsl(r, g, b);
    let out: string;
    if (s < 0.16) {
      // Neutral dark ink (#1A202C, #4A5568, #000000) -> soft high-contrast light ink
      const nextL = Math.max(0.64, Math.min(0.9, 0.88 - l * 0.48));
      out = hslToCss(h || 215, Math.min(0.18, s), nextL);
    } else {
      // Chromatic accents (#2B6CB0 blue, #6B46C1 purple, #9B2C2C red, #164E63 teal) -> preserve hue, lift lightness
      const nextS = Math.min(0.85, Math.max(0.55, s));
      const nextL = Math.max(0.67, Math.min(0.78, 0.75 - (l - 0.3) * 0.12));
      out = hslToCss(h, nextS, nextL);
    }
    fgCache.set(key, out);
    return out;
  };

  const mapBorderColor = (raw: string): string | null => {
    if (bdrCache.has(raw)) return bdrCache.get(raw)!;
    const rgba = parseCssRgba(raw);
    if (!rgba || rgba[3] < 0.05) {
      bdrCache.set(raw, null);
      return null;
    }
    const [r, g, b] = rgba;
    const lum = relLuminance(r, g, b);
    const [h, s] = rgbToHsl(r, g, b);
    let out: string | null = null;
    if (lum > 0.62) {
      out = "#334155";
    } else if (lum < 0.25) {
      out = s >= 0.2 ? hslToCss(h, Math.min(0.75, s), 0.56) : "#64748b";
    }
    bdrCache.set(raw, out);
    return out;
  };

  interface PendingPatch {
    node: HTMLElement;
    color?: string;
    bg?: string;
    bt?: string;
    br?: string;
    bb?: string;
    bl?: string;
  }
  const patches: PendingPatch[] = [];

  for (const sec of sections) {
    const nodes = sec.querySelectorAll<HTMLElement>(
      "table, tr, td, th, p, span, a, li, div, header, footer, h1, h2, h3, h4, h5, h6"
    );
    for (const node of nodes) {
      if (node.tagName === "MARK" || node.classList.contains("ov-hl")) continue;
      if (node.id && node.id.startsWith("__ov_")) continue;

      const cs = getComputedStyle(node);
      const patch: PendingPatch = { node };
      let changed = false;

      // 1. Background
      const bgRaw = cs.backgroundColor;
      if (bgRaw && bgRaw !== "rgba(0, 0, 0, 0)" && bgRaw !== "transparent") {
        const mapped = mapBackground(bgRaw);
        if (mapped.css) {
          patch.bg = mapped.css;
          bgKindMap.set(node, mapped.kind);
          changed = true;
        }
      }

      // 2. Inherited dark-bg context
      let onKeptDarkBg = bgKindMap.get(node) === "keep";
      if (!bgKindMap.has(node)) {
        let anc = node.parentElement;
        while (anc && anc !== sec) {
          const k = bgKindMap.get(anc);
          if (k) {
            onKeptDarkBg = k === "keep";
            break;
          }
          anc = anc.parentElement;
        }
      }

      // 3. Foreground text color (only on elements that directly hold text or styled containers)
      const tag = node.tagName;
      if (tag === "SPAN" || tag === "P" || tag === "A" || tag === "LI" || tag === "TD" || tag === "TH") {
        const mappedFg = mapForeground(cs.color, onKeptDarkBg);
        if (mappedFg) {
          patch.color = mappedFg;
          changed = true;
        }
      }

      // 4. Visible borders
      if (cs.borderTopStyle !== "none" && parseFloat(cs.borderTopWidth) > 0) {
        const mb = mapBorderColor(cs.borderTopColor);
        if (mb) { patch.bt = mb; changed = true; }
      }
      if (cs.borderRightStyle !== "none" && parseFloat(cs.borderRightWidth) > 0) {
        const mb = mapBorderColor(cs.borderRightColor);
        if (mb) { patch.br = mb; changed = true; }
      }
      if (cs.borderBottomStyle !== "none" && parseFloat(cs.borderBottomWidth) > 0) {
        const mb = mapBorderColor(cs.borderBottomColor);
        if (mb) { patch.bb = mb; changed = true; }
      }
      if (cs.borderLeftStyle !== "none" && parseFloat(cs.borderLeftWidth) > 0) {
        const mb = mapBorderColor(cs.borderLeftColor);
        if (mb) { patch.bl = mb; changed = true; }
      }

      if (changed) patches.push(patch);
    }
  }

  // Batched write pass
  el.docBodyHost.classList.add("dark-paper");
  for (const p of patches) {
    darkPaperSaved.set(p.node, {
      color: p.node.style.color,
      bg: p.node.style.backgroundColor,
      bt: p.node.style.borderTopColor,
      br: p.node.style.borderRightColor,
      bb: p.node.style.borderBottomColor,
      bl: p.node.style.borderLeftColor,
    });
    if (p.bg) p.node.style.backgroundColor = p.bg;
    if (p.color) p.node.style.color = p.color;
    if (p.bt) p.node.style.borderTopColor = p.bt;
    if (p.br) p.node.style.borderRightColor = p.br;
    if (p.bb) p.node.style.borderBottomColor = p.bb;
    if (p.bl) p.node.style.borderLeftColor = p.bl;
  }
}

async function preprocessDocxMetafilesAndObjects(bytes: Uint8Array): Promise<{
  buffer: ArrayBuffer;
  convertedCount: number;
  failedCount: number;
  upgradedObjects: number;
  signatures: Set<string>;
  hasRenderedPageBreaks: boolean;
  appXmlPages: number;
  layoutMeta: DocLayoutMeta;
}> {
  const zip = await JSZip.loadAsync(bytes);
  const paths = Object.keys(zip.files);
  const docXmlPath = paths.find((p) => p.toLowerCase() === "word/document.xml");
  if (!docXmlPath) {
    throw new Error("该文件不是标准的 OpenXML .docx 文档（缺少 word/document.xml）。");
  }

  // Parse docProps/app.xml <Pages> hint if available
  let appXmlPages = 0;
  const appXmlPath = paths.find((p) => p.toLowerCase() === "docprops/app.xml");
  if (appXmlPath) {
    const appFile = zip.file(appXmlPath);
    if (appFile) {
      const appTxt = await appFile.async("string");
      const m = appTxt.match(/<(?:[A-Za-z0-9_]+:)?Pages>\s*(\d+)\s*<\/(?:[A-Za-z0-9_]+:)?Pages>/i);
      if (m) {
        const parsedPages = parseInt(m[1], 10);
        if (Number.isFinite(parsedPages) && parsedPages > 0) {
          appXmlPages = parsedPages;
        }
      }
    }
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  const layoutMeta = await parseDocSettingsThemeAndStyles(zip, paths, parser);

  const metafilePaths = paths.filter((p) => /^word\/media\/.+\.(wmf|emf)$/i.test(p));
  const xmlPartPaths = paths.filter((p) =>
    /^word\/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$/i.test(p)
  );

  const partTexts = new Map<string, string>();
  let anyObjectTag = false;
  let docXmlText = "";
  let anyZipMutated = false;

  for (const p of xmlPartPaths) {
    const f = zip.file(p);
    if (!f) continue;
    let txt = await f.async("string");
    const lowerP = p.toLowerCase();
    if (lowerP === "word/document.xml") {
      docXmlText = txt;
    } else if (/^word\/(header|footer)\d*\.xml$/i.test(lowerP)) {
      // Rewrite PAGE / NUMPAGES / SECTIONPAGES complex & simple fields in headers/footers
      if (txt.includes("fldChar") || txt.includes("fldSimple") || txt.includes("instrText")) {
        const hfRes = patchHeaderFooterFieldsXml(txt, parser, serializer);
        if (hfRes.hasFields) layoutMeta.hasDynamicFields = true;
        if (hfRes.patched) {
          txt = hfRes.xml;
          zip.file(p, txt);
          anyZipMutated = true;
        }
      }
    }
    if (txt.includes(":object") || txt.includes("<object")) {
      anyObjectTag = true;
      partTexts.set(p, txt);
    }
  }

  const hasRenderedPageBreaks = /<(?:[A-Za-z0-9_]+:)?lastRenderedPageBreak\b/.test(docXmlText);

  // Comprehensive document.xml preprocessing (next-page breaks, titlePg/evenAndOddHeaders,
  // multi-section inheritance, outlineLvl bookmarks, ghost-split markers, docGrid & nosnap metadata)
  const docRes = await patchDocumentXmlComprehensive(
    zip,
    docXmlPath,
    docXmlText,
    hasRenderedPageBreaks,
    layoutMeta,
    parser,
    serializer
  );
  if (docRes.patched) {
    anyZipMutated = true;
    docXmlText = docRes.xml;
    zip.file(docXmlPath, docXmlText);
    if (partTexts.has(docXmlPath)) {
      partTexts.set(docXmlPath, docXmlText);
    }
  }

  if (metafilePaths.length === 0 && !anyObjectTag && !anyZipMutated) {
    return {
      buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
      convertedCount: 0,
      failedCount: 0,
      upgradedObjects: 0,
      signatures: new Set<string>(),
      hasRenderedPageBreaks,
      appXmlPages,
      layoutMeta,
    };
  }

  const signatures = new Set<string>();
  let convertedCount = 0;
  let failedCount = 0;
  let upgradedObjects = 0;

  if (metafilePaths.length > 0 || anyObjectTag) {

  // Build rels map for each XML part: partPath -> Map<rId, normalizedMediaPath>
  const partRelsMap = new Map<string, Map<string, string>>();
  const relsPaths = paths.filter((p) => /^word\/_rels\/.+\.rels$/i.test(p));
  for (const rp of relsPaths) {
    const f = zip.file(rp);
    if (!f) continue;
    const rtxt = await f.async("string");
    const rdoc = parser.parseFromString(rtxt, "application/xml");
    const m = new Map<string, string>();
    const relEls = rdoc.getElementsByTagName("Relationship");
    for (let i = 0; i < relEls.length; i++) {
      const rId = relEls[i].getAttribute("Id");
      const target = relEls[i].getAttribute("Target");
      if (rId && target) {
        m.set(rId, normalizeWordTarget(target).toLowerCase());
      }
    }
    const xmlOwner = rp.replace(/^word\/_rels\//i, "word/").replace(/\.rels$/i, "");
    partRelsMap.set(xmlOwner.toLowerCase(), m);
  }

  // Harvest display dimension hints (in pt) for metafiles from <w:object><v:shape style="...">
  const dimHints = new Map<string, { w: number; h: number }>();
  for (const [partPath, txt] of partTexts.entries()) {
    const rels = partRelsMap.get(partPath.toLowerCase());
    if (!rels) continue;
    const doc = parser.parseFromString(txt, "application/xml");
    const objs = doc.getElementsByTagNameNS("*", "object");
    for (let i = 0; i < objs.length; i++) {
      const obj = objs[i];
      const imgData = findFirstDescendantByLocalName(obj, "imagedata");
      if (!imgData) continue;
      const rId = getRelIdAttr(imgData);
      if (!rId) continue;
      const mediaPath = rels.get(rId);
      if (!mediaPath) continue;
      const shape = findFirstDescendantByLocalName(obj, "shape");
      const styleDims = parseVmlStyleDimsPt(shape?.getAttribute("style") || null);
      const w = styleDims.w || getDxaAttr(obj, "dxaOrig");
      const h = styleDims.h || getDxaAttr(obj, "dyaOrig");
      if (w > 0 && h > 0 && !dimHints.has(mediaPath)) {
        dimHints.set(mediaPath, { w, h });
      }
    }
  }

  // Batch convert WMF/EMF metafiles to high-DPI transparent PNGs via local GDI+ tool
  const convertedMeta = new Map<string, { newRelName: string; widthPt: number; heightPt: number }>();

  if (metafilePaths.length > 0) {
    showLoading(
      `正在渲染 MathType / WMF 公式（共 ${metafilePaths.length} 个）…`,
      currentFileName,
      10
    );

    const pendingItems: Array<{
      path: string;
      ext: string;
      base64: string;
      widthPt?: number;
      heightPt?: number;
    }> = [];
    for (const mp of metafilePaths) {
      const f = zip.file(mp);
      if (!f) continue;
      const b64 = await f.async("base64");
      const ext = mp.toLowerCase().endsWith(".emf") ? ".emf" : ".wmf";
      const hint = dimHints.get(mp.toLowerCase());
      pendingItems.push({
        path: mp,
        ext,
        base64: b64,
        widthPt: hint?.w,
        heightPt: hint?.h,
      });
    }

    // Batch by max 20 items & max 280 KB base64 payload per IPC call
    const batches: (typeof pendingItems)[] = [];
    let curBatch: typeof pendingItems = [];
    let curBytes = 0;
    for (const it of pendingItems) {
      if (curBatch.length >= 20 || (curBatch.length > 0 && curBytes + it.base64.length > 280_000)) {
        batches.push(curBatch);
        curBatch = [];
        curBytes = 0;
      }
      curBatch.push(it);
      curBytes += it.base64.length;
    }
    if (curBatch.length > 0) batches.push(curBatch);

    let doneItems = 0;
    for (const batch of batches) {
      try {
        const res = await callToolJson<{
          results: Array<{
            id: string;
            ok: boolean;
            pngBase64?: string;
            widthPt?: number;
            heightPt?: number;
          }>;
        }>("ov_convert_metafiles", {
          items: batch.map((it) => ({
            id: it.path,
            ext: it.ext,
            base64: it.base64,
            widthPt: it.widthPt,
            heightPt: it.heightPt,
          })),
        });

        for (const r of res.results || []) {
          if (r.ok && r.pngBase64) {
            const newPath = r.id.replace(/\.(wmf|emf)$/i, ".png");
            zip.remove(r.id);
            zip.file(newPath, decodeBase64ToUint8Array(r.pngBase64));
            convertedMeta.set(r.id.toLowerCase(), {
              newRelName: newPath.replace(/^word\//i, ""),
              widthPt: r.widthPt || 60,
              heightPt: r.heightPt || 20,
            });
            signatures.add(r.pngBase64.slice(0, 64));
            convertedCount++;
          } else {
            failedCount++;
          }
        }
      } catch {
        failedCount += batch.length;
      }

      doneItems += batch.length;
      const pct = Math.min(95, Math.round(10 + (doneItems / pendingItems.length) * 85));
      showLoading(
        `正在渲染 MathType / WMF 公式（${doneItems} / ${pendingItems.length}）…`,
        currentFileName,
        pct
      );
    }
  }

  // Update .rels targets from .wmf/.emf to .png
  if (convertedMeta.size > 0) {
    for (const rp of relsPaths) {
      const f = zip.file(rp);
      if (!f) continue;
      const rtxt = await f.async("string");
      const rdoc = parser.parseFromString(rtxt, "application/xml");
      const relEls = rdoc.getElementsByTagName("Relationship");
      let changed = false;
      for (let i = 0; i < relEls.length; i++) {
        const target = relEls[i].getAttribute("Target");
        if (!target) continue;
        const norm = normalizeWordTarget(target).toLowerCase();
        const conv = convertedMeta.get(norm);
        if (conv) {
          const nextTarget = target.startsWith("/") ? `/word/${conv.newRelName}` : conv.newRelName;
          relEls[i].setAttribute("Target", nextTarget);
          changed = true;
        }
      }
      if (changed) {
        zip.file(rp, serializer.serializeToString(rdoc));
      }
    }

    // Ensure [Content_Types].xml declares png extension
    const ctFile = zip.file("[Content_Types].xml");
    if (ctFile) {
      const ctTxt = await ctFile.async("string");
      if (!/Extension\s*=\s*["']png["']/i.test(ctTxt)) {
        const ctDoc = parser.parseFromString(ctTxt, "application/xml");
        const typesRoot = ctDoc.documentElement;
        if (typesRoot) {
          const def = ctDoc.createElementNS(typesRoot.namespaceURI, "Default");
          def.setAttribute("Extension", "png");
          def.setAttribute("ContentType", "image/png");
          typesRoot.insertBefore(def, typesRoot.firstChild);
          zip.file("[Content_Types].xml", serializer.serializeToString(ctDoc));
        }
      }
    }
  }

  // Upgrade <w:object> (MathType / OLE equations) to <w:drawing><wp:inline> so docx-preview renders them natively
  let seqId = 1;
  for (const [partPath, txt] of partTexts.entries()) {
    const rels = partRelsMap.get(partPath.toLowerCase());
    const doc = parser.parseFromString(txt, "application/xml");
    const objs = Array.from(doc.getElementsByTagNameNS("*", "object"));
    let partChanged = false;

    for (const obj of objs) {
      if (obj.localName !== "object") continue;
      const imgData = findFirstDescendantByLocalName(obj, "imagedata");
      if (!imgData) continue;
      const rId = getRelIdAttr(imgData);
      if (!rId) continue;

      const mediaPath = rels?.get(rId);
      const conv = mediaPath ? convertedMeta.get(mediaPath) : undefined;
      // Skip if this object pointed to a WMF/EMF that failed conversion (avoid broken-image icon)
      if (mediaPath && /\.(wmf|emf)$/i.test(mediaPath) && !conv) continue;

      const shape = findFirstDescendantByLocalName(obj, "shape");
      const styleDims = parseVmlStyleDimsPt(shape?.getAttribute("style") || null);
      const wPt = styleDims.w || getDxaAttr(obj, "dxaOrig") || conv?.widthPt || 60;
      const hPt = styleDims.h || getDxaAttr(obj, "dyaOrig") || conv?.heightPt || 20;

      const drawingEl = createInlineDrawingElement(doc, rId, wPt, hPt, seqId++);
      obj.parentNode?.replaceChild(drawingEl, obj);
      partChanged = true;
      upgradedObjects++;
    }

    if (partChanged) {
      zip.file(partPath, serializer.serializeToString(doc));
    }
  }
  }

  // Fast uncompressed in-memory ZIP repack (~15 ms) for docx-preview
  const outBuf = await zip.generateAsync({
    type: "arraybuffer",
    compression: "STORE",
  });

  return {
    buffer: outBuf,
    convertedCount,
    failedCount,
    upgradedObjects,
    signatures,
    hasRenderedPageBreaks,
    appXmlPages,
    layoutMeta,
  };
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

async function triggerWordPdfPreview(
  explicitPath?: string,
  saveBesideOriginal = false
) {
  if (pdfBusy) return;
  pdfBusy = true;
  updatePdfButtonState();

  const overlayWasVisible = !el.stateOverlay.classList.contains("hidden");
  try {
    let targetPath = explicitPath || currentLocalPath || "";
    let stagedToken = "";

    // If no disk path yet, try exact-size match first; else stage in-memory bytes to local cache
    if (!targetPath && currentBytes) {
      if (currentFileName) {
        try {
          const located = await callToolJson<{ matches: LocatedFile[] }>("ov_locate_file", {
            filename: currentFileName,
          });
          const exact = located.matches.find(
            (m) => m.sizeBytes === currentBytes!.byteLength
          );
          if (exact) {
            targetPath = exact.path;
            currentLocalPath = exact.path;
          }
        } catch {
          // fall back to staging
        }
      }

      if (!targetPath) {
        stagedToken = randomHex(24);
        const step = 480 * 1024;
        const total = currentBytes.byteLength;
        for (let off = 0; off < total; off += step) {
          const end = Math.min(off + step, total);
          const pct = Math.round((end / total) * 100);
          if (overlayWasVisible) {
            showLoading("正在准备 Word 转换数据…", `${formatBytes(end)} / ${formatBytes(total)}`, pct);
          } else {
            el.statusRight.textContent = `准备转换 ${pct}%…`;
          }
          await callToolJson("ov_stage_temp_chunk", {
            token: stagedToken,
            base64: encodeUint8ArrayToBase64(currentBytes.subarray(off, end)),
            reset: off === 0,
          });
        }
      }
    }

    if (!targetPath && !stagedToken) {
      throw new Error("未找到可转换的文档来源。");
    }

    if (overlayWasVisible) {
      showLoading(
        "正在调用本机 Microsoft Word 生成高保真 PDF…",
        "首次转换大文档约需 3–15 秒，后续将命中本地缓存秒开"
      );
    } else {
      el.statusRight.textContent = "Word 转换 PDF 中…";
    }

    const conv = await callToolJson<{
      pdfPath: string;
      pdfUri: string;
      sizeBytes: number;
      cached: boolean;
      engine: string;
    }>("ov_convert_docx_to_pdf", {
      filePath: targetPath || undefined,
      stagedToken: stagedToken || undefined,
      fileName: currentFileName || "document.docx",
      saveBesideOriginal,
    });

    const openedInPane = await openPdfInAntigravity(conv.pdfUri);
    if (overlayWasVisible && !currentBytes) {
      // Keep large-file chooser available below, or show success card
      showPdfReadyCard(conv, openedInPane, targetPath);
    } else if (openedInPane) {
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
    } else {
      const actions: { label: string; primary?: boolean; onClick: () => void }[] = [];
      if (targetPath && !saveBesideOriginal) {
        actions.push({
          label: "在原目录生成同名 PDF 并在侧栏打开",
          primary: true,
          onClick: () => void triggerWordPdfPreview(targetPath, true),
        });
      }
      actions.push({
        label: "用系统 PDF 阅读器打开",
        onClick: () => void callToolJson("ov_open_external", { filePath: conv.pdfPath }),
      });
      showNotice(
        `PDF 已生成（${formatBytes(conv.sizeBytes)}，路径：${conv.pdfPath}），但 Antigravity 限制侧栏直接打开工作区外缓存路径。`,
        actions,
        "info"
      );
    }
    el.statusRight.textContent = "离线只读预览 · Office Viewer v1.8.1";
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (overlayWasVisible && !currentBytes) {
      showLargeFilePanel(msg);
    } else {
      showNotice(`Word 转 PDF 失败：${msg}`, [], "warn");
      el.statusRight.textContent = "离线只读预览 · Office Viewer v1.8.1";
    }
  } finally {
    pdfBusy = false;
    updatePdfButtonState();
  }
}

function showPdfReadyCard(
  conv: { pdfPath: string; pdfUri: string; sizeBytes: number; cached: boolean; engine: string },
  openedInPane: boolean,
  sourcePath: string
) {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card large-card">
      <div class="state-badge ok">${openedInPane ? "高保真 PDF 已在右侧栏打开" : "高保真 PDF 已生成"}</div>
      <div class="state-title">${escapeHtml(currentFileName)}</div>
      <div class="state-detail">
        大小：${escapeHtml(formatBytes(conv.sizeBytes))} · ${conv.cached ? "命中本地缓存" : `由 ${escapeHtml(conv.engine)} 生成`}<br/>
        缓存路径：<code>${escapeHtml(conv.pdfPath)}</code>
      </div>
      ${
        !openedInPane
          ? `<div class="state-sub" style="margin-top:8px;">当前缓存目录在工作区外，Antigravity 未允许直接弹出侧栏标签；你可以一键在原文件夹生成同名 PDF 并在侧栏打开，或直接调用系统阅读器查看。</div>`
          : ""
      }
      <div class="card-actions" style="margin-top:14px;">
        ${
          openedInPane
            ? `<button id="act-reopen-pdf" class="btn-primary">再次聚焦 PDF 标签</button>`
            : sourcePath
            ? `<button id="act-beside-pdf" class="btn-primary">在原目录生成同名 PDF 并侧栏打开</button>`
            : ""
        }
        <button id="act-open-pdf-ext" class="btn-secondary">用系统 PDF 阅读器打开</button>
        ${sourcePath ? `<button id="act-chunk-render" class="btn-secondary">仍在本页分片直读渲染</button>` : ""}
        <button id="act-back-panel" class="btn-ghost">返回大文件选项</button>
      </div>
    </div>
  `;

  document.getElementById("act-reopen-pdf")?.addEventListener("click", () => {
    void openPdfInAntigravity(conv.pdfUri);
  });
  document.getElementById("act-beside-pdf")?.addEventListener("click", () => {
    void triggerWordPdfPreview(sourcePath, true);
  });
  document.getElementById("act-open-pdf-ext")?.addEventListener("click", () => {
    void callToolJson("ov_open_external", { filePath: conv.pdfPath });
  });
  document.getElementById("act-chunk-render")?.addEventListener("click", () => {
    void loadLocalFileChunked(sourcePath);
  });
  document.getElementById("act-back-panel")?.addEventListener("click", () => {
    void showLargeFilePanel();
  });
}

async function loadLocalFileChunked(filePath: string) {
  currentLocalPath = filePath;
  fileDrawer?.renderActiveHighlight();
  updatePdfButtonState();
  hideNotice();
  showLoading("正在分片读取大文件…", filePath, 0);

  try {
    const first = await callToolJson<{
      filePath: string;
      fileName: string;
      totalSize: number;
      nextOffset: number;
      done: boolean;
      base64: string;
    }>("ov_read_file_chunk", { filePath, offset: 0 });

    const totalSize = first.totalSize;
    currentFileName = first.fileName || currentFileName;
    updateDocBadge(currentFileName.toLowerCase().endsWith(".doc"));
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
        "正在分片读取大文件…",
        `${formatBytes(offset)} / ${formatBytes(totalSize)} (${pct}%)`,
        pct
      );
      const chunk = await callToolJson<{
        nextOffset: number;
        done: boolean;
        base64: string;
      }>("ov_read_file_chunk", { filePath, offset });
      const b = decodeBase64ToUint8Array(chunk.base64);
      assembled.set(b, offset);
      offset += b.byteLength;
      done = chunk.done || b.byteLength === 0;
    }

    await applyLoadedBytes(assembled, currentFileName);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`分片读取失败：${msg}`);
  }
}

async function loadBrowserFile(file: File) {
  currentFileName = file.name;
  currentLocalPath = null;
  updateDocBadge(file.name.toLowerCase().endsWith(".doc"));
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentFileName;
  el.fileMeta.textContent = formatBytes(file.size);
  hideNotice();
  showLoading("正在解析本地拖入文档…", `${file.name} (${formatBytes(file.size)})`);

  try {
    const ab = await file.arrayBuffer();
    await applyLoadedBytes(new Uint8Array(ab), file.name);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`解析本地文件失败：${msg}`);
  }
}

function isLegacyDocBytes(bytes: Uint8Array, name: string): boolean {
  const isOleHeader =
    bytes.byteLength >= 4 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0;
  return isOleHeader || name.toLowerCase().endsWith(".doc");
}

async function applyLoadedBytes(bytes: Uint8Array, displayName: string, forceRefresh = false) {
  currentBytes = bytes;
  preparedRenderBuffer = null;
  currentLayoutMeta = null;
  darkPaperSaved.clear();
  convertedEqCount = 0;
  convertedEqSignatures = new Set<string>();
  resetPageState();
  currentFileName = displayName;
  const isLegacyDoc = isLegacyDocBytes(bytes, displayName);
  updateDocBadge(isLegacyDoc);
  el.fileName.textContent = displayName;
  el.fileMeta.textContent = formatBytes(bytes.byteLength);
  el.statusRight.textContent = "离线只读预览 · Office Viewer v1.8.1";
  updatePdfButtonState();

  if (bytes.byteLength === 0) {
    hideNotice();
    el.docStyleHost.innerHTML = "";
    el.docBodyHost.innerHTML = "";
    outlineItems = [];
    el.outlineList.innerHTML = `<div class="outline-empty">空白文档暂无大纲</div>`;
    el.outlineCount.textContent = "";
    el.statusLeft.textContent = "空白文档（0 B）";
    el.stateOverlay.classList.remove("hidden");
    el.stateOverlay.innerHTML = `
      <div class="state-card">
        <div class="state-badge">空白文档 · 0 B</div>
        <div class="state-title">${escapeHtml(displayName)}</div>
        <div class="state-sub">这是一个空白新建文档（0 字节，尚未写入任何内容）。在 Microsoft Word / WPS 中编辑并保存后，点击上方「刷新」（或按 F5）即可预览。</div>
      </div>
    `;
    return;
  }

  // Seamless legacy .doc support via local Microsoft Word COM (with LibreOffice fallback) -> cached .docx
  if (isLegacyDoc) {
    showLoading("检测到旧版 .doc 格式，正在通过本机引擎转换预览…", displayName);
    try {
      const targetPath = currentLocalPath || "";
      let stagedToken = "";
      if (!targetPath) {
        stagedToken = randomHex(24);
        const step = 480 * 1024;
        for (let off = 0; off < bytes.byteLength; off += step) {
          const end = Math.min(off + step, bytes.byteLength);
          await callToolJson("ov_stage_temp_chunk", {
            token: stagedToken,
            ext: ".doc",
            base64: encodeUint8ArrayToBase64(bytes.subarray(off, end)),
            reset: off === 0,
          });
        }
      }
      const conv = await callToolJson<{ docxPath: string; cached: boolean; engine: string }>(
        "ov_convert_doc_to_docx",
        {
          filePath: targetPath || undefined,
          stagedToken: stagedToken || undefined,
          fileName: displayName,
          forceRefresh,
        }
      );
      const assembled = await readChunkedBytesOnly(conv.docxPath);
      currentBytes = assembled;
      const prep = await preprocessDocxMetafilesAndObjects(assembled);
      preparedRenderBuffer = prep.buffer;
      currentLayoutMeta = prep.layoutMeta;
      convertedEqCount = prep.convertedCount;
      convertedEqSignatures = prep.signatures;
      currentHasRenderedPageBreaks = prep.hasRenderedPageBreaks;
      currentAppXmlPages = prep.appXmlPages;
      showNotice(
        `已通过 ${conv.cached ? "本地缓存" : conv.engine} 自动转换旧版 .doc 为可渲染视图${
          prep.convertedCount > 0 ? `，并自动渲染了 ${prep.convertedCount} 个公式对象` : ""
        }。`,
        [
          {
            label: "切换 Word 高保真 PDF",
            primary: true,
            onClick: () => void triggerWordPdfPreview(),
          },
        ],
        "info"
      );
      await renderCurrentDocx();
      return;
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      void showLargeFilePanel(`旧版 .doc 转换失败：${msg}`);
      return;
    }
  }

  const prep = await preprocessDocxMetafilesAndObjects(bytes);
  preparedRenderBuffer = prep.buffer;
  currentLayoutMeta = prep.layoutMeta;
  convertedEqCount = prep.convertedCount;
  convertedEqSignatures = prep.signatures;
  currentHasRenderedPageBreaks = prep.hasRenderedPageBreaks;
  currentAppXmlPages = prep.appXmlPages;

  if (prep.failedCount > 0) {
    showNotice(
      `有 ${prep.failedCount} 个 OLE / WMF 对象未能在浏览器端直接转换（已成功渲染 ${prep.convertedCount} 个）。`,
      [
        {
          label: "一键切换 Word 高保真 PDF 预览",
          primary: true,
          onClick: () => void triggerWordPdfPreview(),
        },
      ],
      "warn"
    );
  } else {
    hideNotice();
  }

  await renderCurrentDocx();
}

async function readChunkedBytesOnly(filePath: string): Promise<Uint8Array> {
  const first = await callToolJson<{ totalSize: number; done: boolean; base64: string }>(
    "ov_read_file_chunk",
    { filePath, offset: 0 }
  );
  const assembled = new Uint8Array(first.totalSize);
  let offset = 0;
  const b0 = decodeBase64ToUint8Array(first.base64);
  assembled.set(b0, offset);
  offset += b0.byteLength;
  let done = first.done;
  while (!done && offset < first.totalSize) {
    const chunk = await callToolJson<{ done: boolean; base64: string }>("ov_read_file_chunk", {
      filePath,
      offset,
    });
    const b = decodeBase64ToUint8Array(chunk.base64);
    assembled.set(b, offset);
    offset += b.byteLength;
    done = chunk.done || b.byteLength === 0;
  }
  return assembled;
}

async function renderCurrentDocx() {
  if (!currentBytes) return;
  const myRenderGen = ++renderGeneration;
  clearSearchHighlights();
  revokeDomBlobUrls();
  darkPaperSaved.clear();
  showLoading("正在渲染 Word 文档…", `${currentFileName} (${formatBytes(currentBytes.byteLength)})`);

  el.docStyleHost.innerHTML = "";
  el.docBodyHost.innerHTML = "";
  el.docBodyHost.classList.toggle("mode-flow", layoutMode === "flow");
  // Keep dark-paper off during render so applySemanticDarkPaper reads true original light-mode colors
  el.docBodyHost.classList.remove("dark-paper");

  try {
    const ab = preparedRenderBuffer
      ? preparedRenderBuffer.slice(0)
      : currentBytes.buffer.slice(
          currentBytes.byteOffset,
          currentBytes.byteOffset + currentBytes.byteLength
        );
    // Keep data: URLs when equations were converted so we can tag them cleanly for dark-paper mode;
    // for giant (> 12 MiB) image-heavy docs without equations, use blob: URLs to save DOM memory
    const useBase64 = currentBytes.byteLength <= 12 * 1024 * 1024;
    await renderAsync(ab, el.docBodyHost, el.docStyleHost, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: layoutMode === "flow",
      ignoreHeight: layoutMode === "flow",
      ignoreFonts: false,
      breakPages: true,
      ignoreLastRenderedPageBreak: !currentHasRenderedPageBreaks,
      experimental: false,
      trimXmlDeclaration: true,
      useBase64URL: useBase64,
      renderHeaders: layoutMode === "paginated",
      renderFooters: layoutMode === "paginated",
      renderFootnotes: true,
      renderEndnotes: true,
      renderChanges: true,
      renderComments: false,
      renderAltChunks: false,
      debug: false,
    });

    if (myRenderGen !== renderGeneration) return;

    // 1. Patch CSS cascade (Normal vs docDefaults :where() + East Asian theme fallback)
    patchDocxStyleSheet(currentLayoutMeta);

    // 2. Remove empty ghost paragraphs cloned before leading lastRenderedPageBreak
    cleanupGhostSplitParagraphs();

    // 2b. Restore <w:pBdr> w:space padding & flow-mode shaded banner breathing room
    applyParagraphBorderAndShadingPadding();

    // 3. Tag converted MathType / WMF equation images so dark-paper mode inverts them cleanly to white ink
    if (convertedEqSignatures.size > 0) {
      const imgs = el.docBodyHost.querySelectorAll<HTMLImageElement>("img");
      for (const img of imgs) {
        const src = img.getAttribute("src") || "";
        const marker = "base64,";
        const pos = src.indexOf(marker);
        if (pos !== -1) {
          const sig = src.slice(pos + marker.length, pos + marker.length + 64);
          if (convertedEqSignatures.has(sig)) {
            img.classList.add("ov-metafile-eq");
          }
        }
      }
    }

    // 4. Apply Word exact font single-spacing + useFELayout CJK 1.30x + atLeast + explicit docGrid
    applyWordLineMetrics(currentLayoutMeta);

    // 5. Prevent horizontal table clipping in flow mode and overflowing paginated tables
    normalizeTablesForLayout();

    // 6. Build page model & resolve dynamic PAGE / NUMPAGES / SECTIONPAGES header/footer fields
    rebuildPageModel();
    resolveDynamicHeaderFooterFields(currentLayoutMeta);

    // 7. Build outline from body articles only (uses __ov_ol_ bookmarks + outlineLvl)
    buildOutline();

    // 8. Document stats excluding repeated headers/footers
    const rawText = getBodyPlainText();
    const charCount = rawText.replace(/\s+/g, "").length;
    const wordCount = rawText ? rawText.split(/\s+/).filter(Boolean).length : 0;
    const eqBadge = convertedEqCount > 0 ? ` · 已渲染 ${convertedEqCount} 个公式` : "";
    docStatsText = `约 ${charCount.toLocaleString()} 字符（${wordCount.toLocaleString()} 词）${eqBadge}`;

    // 9. Apply semantic dark paper if active (after all light-mode styles are settled)
    if (darkPaper) {
      applySemanticDarkPaper(true);
    }

    hideOverlay();
    updateCurrentPageFromScroll();

    requestAnimationFrame(() => {
      if (myRenderGen !== renderGeneration) return;
      if (preserveScrollOnRender) {
        const saved = preserveScrollOnRender;
        preserveScrollOnRender = null;
        preservePageOnModeSwitch = null;
        applyZoom(saved.zoom);
        el.viewport.scrollTop = saved.scrollTop;
        rebuildPageModel();
        updateCurrentPageFromScroll();
      } else if (preservePageOnModeSwitch) {
        const savedPage = preservePageOnModeSwitch;
        preservePageOnModeSwitch = null;
        fitToWidth();
        rebuildPageModel();
        if (pageSlots.length > 0) {
          const target =
            savedPage.total === pageSlots.length
              ? savedPage.page
              : savedPage.total > 1
              ? Math.round(
                  ((savedPage.page - 1) / (savedPage.total - 1)) * (pageSlots.length - 1)
                ) + 1
              : 1;
          goToPage(target);
        } else {
          updateCurrentPageFromScroll();
        }
      } else {
        fitToWidth();
        el.viewport.scrollTop = 0;
        rebuildPageModel();
        updateCurrentPageFromScroll();
      }
      if (el.searchInput.value.trim()) {
        runSearch(el.searchInput.value, { jumpToFirst: false });
      }
    });
  } catch (err) {
    if (myRenderGen !== renderGeneration) return;
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`渲染 .docx 失败：${msg}`);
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
    defaultTitle: "Word 文档",
    fileName: currentFileName,
    reasonText:
      reasonText ||
      "该文件超出 Antigravity 默认 10 MiB 预览通道上限。可直接从下方一键调用本机 Word 高保真预览，或分片直读渲染。",
    customSearchPath,
    preferLargeOnly,
    extRegex: /\.(docx|doc)$/i,
    acceptAttr: ".docx,.doc",
    dropLabel: "点击选择本地 .docx / .doc 文件，或直接拖拽到此处",
    pathPlaceholder: "例如 /path/to/Paper.docx 或 D:\\Docs\\Project（自动去除首尾双引号）",
    callTool: callToolJson,
    actions: [
      {
        label: "Word 高保真 PDF",
        variant: "primary",
        title: "调用本机 Word 转缓存 PDF 并在 Antigravity 原生 PDF 预览器打开（100% 还原公式与分页）",
        onClick: (m) => {
          currentLocalPath = m.path;
          currentFileName = m.name;
          void triggerWordPdfPreview(m.path, false);
        },
      },
      {
        label: "分片直读",
        variant: "secondary",
        title: "不启动 Word，直接分片读入当前标签页渲染",
        onClick: (m) => void loadLocalFileChunked(m.path),
      },
      {
        label: "外部打开",
        variant: "ghost",
        title: "用本地 Microsoft Word 打开",
        onClick: (m) => void callToolJson("ov_open_external", { filePath: m.path }),
      },
    ],
    onBrowserFile: (f) => void loadBrowserFile(f),
  });
}

async function loadFile(file: FilePayload | null | undefined) {
  if (!file?.resourceUri) return;
  if (loadingUri === file.resourceUri) return;
  if (loadedUri === file.resourceUri && currentBytes) return;

  loadingUri = file.resourceUri;
  const myLoadGen = ++loadGeneration;
  loadedUri = file.resourceUri;
  currentLocalPath = null;
  if (/^file:\/\//i.test(file.resourceUri)) {
    try {
      let decoded = decodeURIComponent(file.resourceUri.replace(/^file:\/\//i, ""));
      if (/^\/[A-Za-z]:\//.test(decoded)) {
        decoded = decoded.slice(1).replace(/\//g, "\\");
      }
      currentLocalPath = decoded;
    } catch {
      currentLocalPath = null;
    }
  }
  currentFileName = file.name || "document.docx";
  updateDocBadge(currentFileName.toLowerCase().endsWith(".doc"));
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentFileName;
  el.fileMeta.textContent = "读取中…";
  hideNotice();
  updatePdfButtonState();
  showLoading("正在读取文档内容…", currentFileName);

  try {
    const result = await app.readServerResource({ uri: file.resourceUri });
    if (myLoadGen !== loadGeneration) return;
    const first = result?.contents?.[0];
    if (!first) {
      throw new Error("宿主未返回文件内容（contents 为空）。");
    }

    let bytes: Uint8Array;
    if ("blob" in first && typeof first.blob === "string") {
      bytes = decodeBase64ToUint8Array(first.blob);
    } else if ("text" in first && typeof first.text === "string") {
      bytes = new TextEncoder().encode(first.text);
    } else {
      throw new Error("宿主返回了不支持的资源内容格式。");
    }

    await applyLoadedBytes(bytes, currentFileName);
    if (!currentLocalPath && bytes.byteLength > 0) {
      void tryBindLocalWordPath(currentFileName, bytes.byteLength);
    }
  } catch (err) {
    if (myLoadGen !== loadGeneration) return;
    loadedUri = null;
    const msg = err instanceof Error ? err.message : String(err);
    const isTooLarge = /10\s*m|size|limit|large|exceed|too big|failed to read antigravity-file/i.test(msg);
    el.fileMeta.textContent = isTooLarge ? "> 10 MiB" : "直读受限";
    void showLargeFilePanel(
      isTooLarge
        ? `该文件疑似超过 Antigravity 默认 10 MiB 预览通道上限（${msg}），已自动优先筛选 > 10 MiB 的同名文件：`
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

// Toolbar wiring
el.btnOutline.addEventListener("click", () => {
  setOutlineOpen(!outlineOpen);
});
el.btnOutlineClose.addEventListener("click", () => {
  setOutlineOpen(false);
});
el.outlineBackdrop.addEventListener("click", () => {
  setOutlineOpen(false);
});

el.btnMode.addEventListener("click", () => {
  if (pageSlots.length > 0 && currentPage >= 1) {
    preservePageOnModeSwitch = { page: currentPage, total: pageSlots.length };
  } else {
    preservePageOnModeSwitch = null;
  }
  layoutMode = layoutMode === "paginated" ? "flow" : "paginated";
  el.btnMode.textContent = layoutMode === "paginated" ? "分页" : "连续";
  el.btnMode.title =
    layoutMode === "paginated"
      ? "当前为分页视图，点击切换连续流式视图"
      : "当前为连续流式视图，点击切换分页视图";
  void renderCurrentDocx();
});

el.btnPagePrev.addEventListener("click", () => goToPage(currentPage - 1));
el.btnPageNext.addEventListener("click", () => goToPage(currentPage + 1));

el.pageJump.addEventListener("focus", () => {
  el.pageJump.select();
});

el.pageJump.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    commitPageJump();
    el.pageJump.blur();
  } else if (e.key === "Escape") {
    e.preventDefault();
    el.pageJump.value = String(currentPage || 0);
    el.pageJump.blur();
  }
});

el.pageJump.addEventListener("change", () => {
  commitPageJump();
});

el.pageJump.addEventListener("blur", () => {
  el.pageJump.value = String(currentPage || 0);
});

el.viewport.addEventListener(
  "scroll",
  () => {
    if (scrollRafId !== null) return;
    scrollRafId = requestAnimationFrame(() => {
      scrollRafId = null;
      updateCurrentPageFromScroll();
    });
  },
  { passive: true }
);

if (typeof ResizeObserver !== "undefined") {
  const pageResizeObserver = new ResizeObserver(() => {
    if (!currentBytes || !el.stateOverlay.classList.contains("hidden")) return;
    if (resizeRafId !== null) return;
    resizeRafId = requestAnimationFrame(() => {
      resizeRafId = null;
      rebuildPageModel();
      updateCurrentPageFromScroll();
    });
  });
  pageResizeObserver.observe(el.viewport);
  pageResizeObserver.observe(el.docBodyHost);
}

el.btnZoomOut.addEventListener("click", () => applyZoom(zoomPct - 10));
el.btnZoomIn.addEventListener("click", () => applyZoom(zoomPct + 10));
el.btnZoomReset.addEventListener("click", () => applyZoom(100));
el.btnZoomFit.addEventListener("click", () => fitToWidth());

function isLikelyArchiveWordPath(p: string): boolean {
  return /(?:^|[\\/])(releases|_retired|backups?|archives?|_config_backups|superseded)(?:[\\/]|$)/i.test(p);
}

async function tryBindLocalWordPath(fileName: string, exactSize?: number) {
  if (currentLocalPath || !fileName) return;
  try {
    const located = await callToolJson<{ matches: LocatedFile[] }>("ov_locate_file", {
      filename: fileName,
    });
    const nonArchive = located.matches.filter((m) => !isLikelyArchiveWordPath(m.path));
    const pool = nonArchive.length > 0 ? nonArchive : located.matches;
    if (typeof exactSize === "number" && exactSize > 0) {
      const exact = pool.find((m) => m.sizeBytes === exactSize);
      if (exact) {
        currentLocalPath = exact.path;
        updatePdfButtonState();
        fileDrawer?.renderActiveHighlight();
        return;
      }
    }
    if (pool.length === 1) {
      currentLocalPath = pool[0].path;
      updatePdfButtonState();
      fileDrawer?.renderActiveHighlight();
    }
  } catch {
    // ignore locator failure
  }
}

async function refreshCurrentFile() {
  void fileDrawer?.refreshIfOpen();
  if (refreshBusy) return;
  if (!currentLocalPath && !loadedUri && !pendingFile?.resourceUri) return;
  refreshBusy = true;
  el.btnRefresh.disabled = true;
  const prevBtnText = el.btnRefresh.textContent || "刷新";
  el.btnRefresh.textContent = "刷新中…";
  preserveScrollOnRender = { scrollTop: el.viewport.scrollTop, zoom: zoomPct };

  try {
    // Prefer reading directly from local disk so AI edits on disk always bypass host resource caches
    if (!currentLocalPath && currentFileName) {
      await tryBindLocalWordPath(currentFileName, currentBytes?.byteLength);
    }

    if (currentLocalPath) {
      const assembled = await readChunkedBytesOnly(currentLocalPath);
      await applyLoadedBytes(assembled, currentFileName || "document.docx", true);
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
        await applyLoadedBytes(bytes, currentFileName || target.name || "document.docx", true);
      }
    }

    const now = new Date();
    const pad = (n: number) => String(n).padStart(2, "0");
    el.statusRight.textContent = `已刷新 ${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())} · Office Viewer v1.8.1`;
  } catch (err) {
    preserveScrollOnRender = null;
    const msg = err instanceof Error ? err.message : String(err);
    showNotice(`刷新失败：${msg}`, [], "warn");
  } finally {
    refreshBusy = false;
    el.btnRefresh.disabled = false;
    el.btnRefresh.textContent = prevBtnText;
  }
}

el.btnRefresh.addEventListener("click", () => {
  void refreshCurrentFile();
});

el.btnDarkPaper.addEventListener("click", () => {
  darkPaper = !darkPaper;
  el.btnDarkPaper.classList.toggle("active", darkPaper);
  applySemanticDarkPaper(darkPaper);
});

el.btnCopyText.addEventListener("click", async () => {
  const text = getBodyPlainText();
  if (!text) return;
  let ok = false;
  try {
    await navigator.clipboard.writeText(text);
    ok = true;
  } catch {
    try {
      const ta = document.createElement("textarea");
      ta.value = text;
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
  const prev = el.btnCopyText.textContent;
  el.btnCopyText.textContent = ok ? "已复制" : "复制失败";
  setTimeout(() => {
    el.btnCopyText.textContent = prev || "复制";
  }, 1500);
});

el.btnWordPdf.addEventListener("click", () => {
  void triggerWordPdfPreview();
});

el.noticeClose.addEventListener("click", hideNotice);

el.btnSearchToggle.addEventListener("click", () => {
  setSearchOpen(!searchOpen, !searchOpen);
});

el.btnSearchClose.addEventListener("click", () => {
  setSearchOpen(false);
});

let searchTimer: number | undefined;
el.searchInput.addEventListener("input", () => {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => runSearch(el.searchInput.value), 180);
});

el.searchInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    if (searchMarks.length === 0) {
      runSearch(el.searchInput.value);
    } else {
      jumpSearch(searchIdx + (e.shiftKey ? -1 : 1));
    }
  } else if (e.key === "Escape") {
    setSearchOpen(false);
  }
});

el.btnSearchPrev.addEventListener("click", () => jumpSearch(searchIdx - 1));
el.btnSearchNext.addEventListener("click", () => jumpSearch(searchIdx + 1));

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    setSearchOpen(true, true);
  } else if (e.key === "F5" || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "r")) {
    e.preventDefault();
    void refreshCurrentFile();
  } else if (
    e.altKey &&
    !e.ctrlKey &&
    !e.metaKey &&
    !e.shiftKey &&
    (e.key === "PageUp" || e.key === "PageDown")
  ) {
    const tag = (document.activeElement?.tagName || "").toLowerCase();
    const overlayHidden = el.stateOverlay.classList.contains("hidden");
    if (tag !== "input" && tag !== "textarea" && overlayHidden && pageSlots.length > 0) {
      e.preventDefault();
      goToPage(currentPage + (e.key === "PageDown" ? 1 : -1));
    }
  }
});

const app = new App(
  { name: "OfficeWordViewer", version: "1.8.1" },
  {},
  { autoResize: false }
);

fileDrawer = createLiveFileDrawer({
  category: "docx",
  categoryLabel: "Word",
  containerEl: el.mainArea,
  toggleBtnEl: el.btnFiles,
  getCurrentPath: () => currentLocalPath,
  callTool: callToolJson,
  onSelectSameCategory: async (entry) => {
    loadedUri = null;
    await loadLocalFileChunked(entry.path);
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
  updatePdfButtonState();
  renderPageUi();
  showLoading("正在连接 Antigravity…");
  try {
    await app.connect();
    connected = true;
    applyTheme(app.getHostContext());
    if (pendingFile) {
      await loadFile(pendingFile);
    } else {
      void showLargeFilePanel("点击文件树中的 .docx 自动预览，或直接在此选择/拖入任意大小的 .docx 文件。");
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`宿主连接异常：${msg}`);
  }
}

void boot();

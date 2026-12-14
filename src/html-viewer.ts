import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import { z } from "zod/v4";
import {
  createLiveFileDrawer,
  type LiveFileDrawerController,
  type WorkspaceFileEntry,
} from "./live-file-drawer";

interface FilePayload {
  name?: string;
  resourceUri?: string;
}

interface IncomingOpenPayload {
  file?: FilePayload | null;
  filePath?: string | null;
  isEmpty?: boolean;
}

interface HtmlBundleResult {
  filePath: string;
  fileName: string;
  content: string;
  eol: "crlf" | "lf";
  hasBom: boolean;
  sha256: string;
  mtimeMs: number;
  sizeBytes: number;
  inlinedStylesheets: Record<string, string>;
  inlinedAssets: Record<string, string>;
}

interface SanitizeStats {
  scripts: number;
  externalResources: number;
  inlinedCssCount: number;
  inlinedAssetCount: number;
}

interface OutlineHeading {
  level: number;
  text: string;
  targetEl: HTMLElement;
}

type ViewMode = "preview" | "split" | "source";

const ToggleAuxPaneResultSchema = z
  .object({ isError: z.boolean().optional() })
  .passthrough();

const TRANSPARENT_1PX_GIF =
  "data:image/gif;base64,R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7";

const el = {
  badgeHtml: document.getElementById("badge-html") as HTMLSpanElement,
  fileName: document.getElementById("file-name") as HTMLSpanElement,
  saveStatus: document.getElementById("save-status") as HTMLSpanElement,
  saveStatusText: document.getElementById("save-status-text") as HTMLSpanElement,
  btnFiles: document.getElementById("btn-files") as HTMLButtonElement,
  btnOutline: document.getElementById("btn-outline") as HTMLButtonElement,
  btnModePreview: document.getElementById("btn-mode-preview") as HTMLButtonElement,
  btnModeSplit: document.getElementById("btn-mode-split") as HTMLButtonElement,
  btnModeSource: document.getElementById("btn-mode-source") as HTMLButtonElement,
  btnZoomOut: document.getElementById("btn-zoom-out") as HTMLButtonElement,
  btnZoomReset: document.getElementById("btn-zoom-reset") as HTMLButtonElement,
  btnZoomIn: document.getElementById("btn-zoom-in") as HTMLButtonElement,
  btnDarkCanvas: document.getElementById("btn-dark-canvas") as HTMLButtonElement,
  btnRefresh: document.getElementById("btn-refresh") as HTMLButtonElement,
  btnCopy: document.getElementById("btn-copy") as HTMLButtonElement,
  btnOpenBrowser: document.getElementById("btn-open-browser") as HTMLButtonElement,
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
  mainArea: document.getElementById("main-area") as HTMLDivElement,
  outlineBackdrop: document.getElementById("outline-backdrop") as HTMLDivElement,
  outlineSidebar: document.getElementById("outline-sidebar") as HTMLElement,
  btnOutlineClose: document.getElementById("btn-outline-close") as HTMLButtonElement,
  outlineList: document.getElementById("outline-list") as HTMLDivElement,
  viewport: document.getElementById("viewport") as HTMLDivElement,
  stageCard: document.getElementById("html-stage-card") as HTMLDivElement,
  shadowHost: document.getElementById("html-shadow-host") as HTMLDivElement,
  sourceSplitWrap: document.getElementById("source-split-wrap") as HTMLDivElement,
  sourceEditor: document.getElementById("source-editor") as HTMLTextAreaElement,
  splitPreviewPane: document.getElementById("split-preview-pane") as HTMLDivElement,
  splitShadowHost: document.getElementById("split-shadow-host") as HTMLDivElement,
  stateOverlay: document.getElementById("state-overlay") as HTMLDivElement,
  statusLeft: document.getElementById("status-left") as HTMLSpanElement,
  statusRight: document.getElementById("status-right") as HTMLSpanElement,
};

let mainShadow: ShadowRoot | null = null;
let splitShadow: ShadowRoot | null = null;

let connected = false;
let receivedInitialInput = false;
let pendingIncoming: IncomingOpenPayload | null = null;
let loadedKey: string | null = null;
let lastHostResourceFile: FilePayload | null = null;
let lastUnboundBytes: Uint8Array | null = null;

let currentFileName = "HTML 页面";
let currentLocalPath: string | null = null;
let currentContent = "";
let currentEol: "crlf" | "lf" = "lf";
let currentHasBom = false;
let baseSha256 = "";
let hasLoadedDoc = false;

let inlinedStylesheets: Record<string, string> = {};
let inlinedAssets: Record<string, string> = {};
const pendingAssetRequests = new Set<string>();

let viewMode: ViewMode = "preview";
let zoomPct = 100;
let darkCanvas = false;
let outlineOpen = false;
let searchOpen = false;

let hasDirtyChanges = false;
let saveInFlight = false;
let saveQueued = false;
let conflictActive = false;
let pollInFlight = false;
let autoSaveTimer: number | null = null;
let splitRenderTimer: number | null = null;

let outlineHeadings: OutlineHeading[] = [];
let searchMarks: HTMLElement[] = [];
let searchIdx = -1;
let lastDocTitle = "";
let lastStats: SanitizeStats = {
  scripts: 0,
  externalResources: 0,
  inlinedCssCount: 0,
  inlinedAssetCount: 0,
};

let fileDrawer: LiveFileDrawerController | null = null;

// ============================================================================
// Utility Functions
// ============================================================================

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatClock(d: Date): string {
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function formatShortTime(iso: string): string {
  try {
    const d = new Date(iso);
    const pad = (n: number) => String(n).padStart(2, "0");
    return `${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch {
    return "";
  }
}

function decodeBase64ToUint8Array(base64: string): Uint8Array {
  const bin = atob(base64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
]);

function sha256PureJsHex(bytes: Uint8Array): string {
  const len = bytes.length;
  const bitLenHi = Math.floor((len * 8) / 0x100000000);
  const bitLenLo = (len * 8) >>> 0;
  const paddedLen = ((len + 9 + 63) >> 6) << 6;
  const buf = new Uint8Array(paddedLen);
  buf.set(bytes);
  buf[len] = 0x80;
  const view = new DataView(buf.buffer);
  view.setUint32(paddedLen - 8, bitLenHi, false);
  view.setUint32(paddedLen - 4, bitLenLo, false);

  let h0 = 0x6a09e667, h1 = 0xbb67ae85, h2 = 0x3c6ef372, h3 = 0xa54ff53a;
  let h4 = 0x510e527f, h5 = 0x9b05688c, h6 = 0x1f83d9ab, h7 = 0x5be0cd19;
  const w = new Uint32Array(64);

  for (let off = 0; off < paddedLen; off += 64) {
    for (let i = 0; i < 16; i++) w[i] = view.getUint32(off + i * 4, false);
    for (let i = 16; i < 64; i++) {
      const x = w[i - 15], y = w[i - 2];
      const s0 = ((x >>> 7) | (x << 25)) ^ ((x >>> 18) | (x << 14)) ^ (x >>> 3);
      const s1 = ((y >>> 17) | (y << 15)) ^ ((y >>> 19) | (y << 13)) ^ (y >>> 10);
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }
    let a = h0, b = h1, c = h2, d = h3, e = h4, f = h5, g = h6, h = h7;
    for (let i = 0; i < 64; i++) {
      const S1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
      const ch = (e & f) ^ (~e & g);
      const t1 = (h + S1 + ch + SHA256_K[i] + w[i]) >>> 0;
      const S0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
      const maj = (a & b) ^ (a & c) ^ (b & c);
      const t2 = (S0 + maj) >>> 0;
      h = g; g = f; f = e; e = (d + t1) >>> 0;
      d = c; c = b; b = a; a = (t1 + t2) >>> 0;
    }
    h0 = (h0 + a) >>> 0; h1 = (h1 + b) >>> 0; h2 = (h2 + c) >>> 0; h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0; h5 = (h5 + f) >>> 0; h6 = (h6 + g) >>> 0; h7 = (h7 + h) >>> 0;
  }
  return [h0, h1, h2, h3, h4, h5, h6, h7]
    .map((v) => v.toString(16).padStart(8, "0"))
    .join("");
}

async function sha256BytesHex(bytes: Uint8Array): Promise<string> {
  if (globalThis.crypto?.subtle?.digest) {
    try {
      const copy = new Uint8Array(bytes.byteLength);
      copy.set(bytes);
      const hashBuf = await globalThis.crypto.subtle.digest("SHA-256", copy.buffer);
      return Array.from(new Uint8Array(hashBuf))
        .map((b) => b.toString(16).padStart(2, "0"))
        .join("");
    } catch {
      // fall back to pure-JS SHA-256
    }
  }
  return sha256PureJsHex(bytes);
}

async function sha256TextHex(text: string): Promise<string> {
  return sha256BytesHex(new TextEncoder().encode(text));
}

function applyTheme(ctx: ReturnType<App["getHostContext"]> | undefined) {
  if (!ctx) return;
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

function setSaveStatus(
  state: "clean" | "dirty" | "saving" | "conflict" | "unbound",
  text: string
) {
  el.saveStatus.dataset.state = state;
  el.saveStatusText.textContent = text;
  if (state === "unbound") {
    el.saveStatus.title = "点击重新自动定位本地 HTML 路径（关联后可内联相对样式/图片并调用系统浏览器）";
  } else if (currentLocalPath) {
    el.saveStatus.title = `当前已关联：${currentLocalPath}（点击复制完整路径）`;
  } else {
    el.saveStatus.title = text;
  }
}

function showNotice(
  text: string,
  actions: Array<{ label: string; primary?: boolean; onClick: () => void }> = [],
  tone: "info" | "warn" | "success" | "error" = "info"
) {
  el.noticeBanner.dataset.tone = tone;
  el.noticeText.textContent = text;
  el.noticeActions.innerHTML = "";
  for (const act of actions) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `notice-btn${act.primary ? " primary" : ""}`;
    btn.textContent = act.label;
    btn.addEventListener("click", act.onClick);
    el.noticeActions.appendChild(btn);
  }
  el.noticeBanner.classList.remove("hidden");
}

function hideNotice() {
  el.noticeBanner.classList.add("hidden");
  el.noticeText.textContent = "";
  el.noticeActions.innerHTML = "";
}

function showLoading(title: string, subtitle = "") {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card center">
      <div class="spinner"></div>
      <div class="state-title">${escapeHtml(title)}</div>
      ${subtitle ? `<div class="state-sub">${escapeHtml(subtitle)}</div>` : ""}
    </div>
  `;
}

function hideOverlay() {
  el.stateOverlay.classList.add("hidden");
  el.stateOverlay.innerHTML = "";
}

function updateBrowserBtnState() {
  el.btnOpenBrowser.disabled = !currentLocalPath;
  el.btnOpenBrowser.title = currentLocalPath
    ? `在系统默认浏览器中打开：${currentLocalPath}`
    : "绑定本地磁盘路径后即可调用系统浏览器打开";
}

// ============================================================================
// Shadow DOM CSS Scoper & CSP-Safe HTML Sanitizer
// ============================================================================

function makePlaceholderSvgDataUrl(rawLabel: string): string {
  const shortName = rawLabel.split(/[\\/]/).pop()?.split(/[?#]/)[0] || "image";
  const label = shortName.slice(0, 36);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="260" height="58" viewBox="0 0 260 58"><rect width="258" height="56" x="1" y="1" rx="6" fill="#f3f4f6" stroke="#d1d5db"/><text x="14" y="25" font-family="Segoe UI,sans-serif" font-size="11" fill="#6b7280">离线沙箱已拦截外部/未找到图片</text><text x="14" y="43" font-family="Consolas,monospace" font-size="11" fill="#374151">${escapeHtml(label)}</text></svg>`;
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}

function isUnsafeScheme(raw: string): boolean {
  const norm = raw.replace(/[\u0000-\u0020]+/g, "").toLowerCase();
  return (
    norm.startsWith("javascript:") ||
    norm.startsWith("vbscript:") ||
    norm.startsWith("data:text/html") ||
    norm.startsWith("data:application/xhtml")
  );
}

function isLocalRelativePath(raw: string): boolean {
  const s = raw.trim();
  if (!s || s.startsWith("#")) return false;
  if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(s)) return false;
  if (s.startsWith("/") || /^[A-Za-z]:[\\/]/.test(s)) return false;
  return true;
}

function rewriteCssUrlsAndImports(cssText: string, stats: SanitizeStats): string {
  // 1. Strip @import (blocked under default-src 'none')
  let out = cssText.replace(/@import\s+(?:url\([^)]*\)|['"][^'"]*['"])[^;]*;?/gi, () => {
    stats.externalResources += 1;
    return "/* @import stripped in offline sandbox */";
  });

  // 2. Rewrite url(...) so external or missing local URLs never trigger CSP errors
  out = out.replace(/url\(\s*(['"]?)([^'")]+)\1\s*\)/gi, (_full, _q, rawUrl: string) => {
    const u = (rawUrl || "").trim();
    if (!u || u.startsWith("data:") || u.startsWith("blob:") || u.startsWith("#")) {
      return `url("${u.replace(/"/g, "%22")}")`;
    }
    if (u in inlinedAssets) {
      stats.inlinedAssetCount += 1;
      return `url("${inlinedAssets[u]}")`;
    }
    if (/^(?:https?:|\/\/)/i.test(u)) {
      stats.externalResources += 1;
    } else if (isLocalRelativePath(u) && currentLocalPath) {
      queueOnDemandAssetFetch(u);
    }
    return `url("${TRANSPARENT_1PX_GIF}")`;
  });

  return out;
}

function rewriteSelectorPreamble(selectorHeader: string): string {
  let s = selectorHeader.replace(/:root(?![-\w])/gi, ".ov-html-root");
  s = s.replace(/(?<![.#-\w:])html(?![-\w])/gi, ".ov-html-root");
  s = s.replace(/(?<![.#-\w:])body(?![-\w])/gi, ".ov-html-body");
  return s;
}

function scopeCssBlocksRecursive(css: string): string {
  let out = "";
  let i = 0;
  const n = css.length;
  let segStart = 0;

  while (i < n) {
    const ch = css[i];
    // Skip comments
    if (ch === "/" && css[i + 1] === "*") {
      const endComment = css.indexOf("*/", i + 2);
      i = endComment === -1 ? n : endComment + 2;
      continue;
    }
    // Skip strings
    if (ch === '"' || ch === "'") {
      const quote = ch;
      i += 1;
      while (i < n) {
        if (css[i] === "\\") {
          i += 2;
          continue;
        }
        if (css[i] === quote) {
          i += 1;
          break;
        }
        i += 1;
      }
      continue;
    }
    if (ch === ";") {
      // Top-level at-rule without block (e.g. @charset)
      out += css.slice(segStart, i + 1);
      i += 1;
      segStart = i;
      continue;
    }
    if (ch === "{") {
      const header = css.slice(segStart, i);
      // Find matching '}'
      let depth = 1;
      let j = i + 1;
      while (j < n && depth > 0) {
        const c = css[j];
        if (c === "/" && css[j + 1] === "*") {
          const ec = css.indexOf("*/", j + 2);
          j = ec === -1 ? n : ec + 2;
          continue;
        }
        if (c === '"' || c === "'") {
          const q = c;
          j += 1;
          while (j < n) {
            if (css[j] === "\\") {
              j += 2;
              continue;
            }
            if (css[j] === q) {
              j += 1;
              break;
            }
            j += 1;
          }
          continue;
        }
        if (c === "{") depth += 1;
        else if (c === "}") depth -= 1;
        j += 1;
      }
      const inner = css.slice(i + 1, depth === 0 ? j - 1 : n);
      const trimmedHeader = header.trim();
      if (/^@(?:-[a-z]+-)?(?:keyframes|font-face|property|page)\b/i.test(trimmedHeader)) {
        out += `${header}{${inner}}`;
      } else if (/^@(?:media|supports|container|layer|scope|document)\b/i.test(trimmedHeader)) {
        out += `${header}{${scopeCssBlocksRecursive(inner)}}`;
      } else {
        out += `${rewriteSelectorPreamble(header)}{${inner}}`;
      }
      i = j;
      segStart = i;
      continue;
    }
    i += 1;
  }

  if (segStart < n) {
    out += css.slice(segStart);
  }
  return out;
}

function scopeHtmlCssForShadowDom(cssText: string, stats: SanitizeStats): string {
  const urlSafe = rewriteCssUrlsAndImports(cssText, stats);
  return scopeCssBlocksRecursive(urlSafe);
}

const SHADOW_BASE_CSS = `
  :host {
    all: initial;
    display: block;
    font-family: "Segoe UI", "Microsoft YaHei", system-ui, -apple-system, sans-serif;
    color: #111827;
  }
  .ov-html-root {
    display: block;
    min-height: 100%;
    background-color: #ffffff;
    color: #111827;
    font-family: "Segoe UI", "Microsoft YaHei", system-ui, -apple-system, sans-serif;
    font-size: 16px;
    line-height: 1.55;
    box-sizing: border-box;
    word-break: break-word;
  }
  .ov-html-root.ov-dark-canvas {
    background-color: #13161c;
    color: #e6edf3;
    color-scheme: dark;
  }
  .ov-html-body {
    display: flow-root;
    margin: 0;
    padding: 20px 24px;
    min-height: 100%;
    box-sizing: border-box;
  }
  :where(.ov-html-body img, .ov-html-body svg, .ov-html-body video, .ov-html-body canvas) {
    max-width: 100%;
  }
  :where(.ov-html-body table) {
    border-collapse: collapse;
  }
  :where(.ov-html-body pre, .ov-html-body code) {
    font-family: ui-monospace, SFMono-Regular, "Cascadia Code", Consolas, monospace;
  }
  :where(.ov-html-body a) {
    color: #2563eb;
  }
  .ov-html-root.ov-dark-canvas :where(.ov-html-body a) {
    color: #60a5fa;
  }
  mark.ov-html-search-mark {
    background: rgba(250, 204, 21, 0.55);
    color: inherit;
    padding: 0 1px;
    border-radius: 2px;
  }
  mark.ov-html-search-mark.active {
    background: #f97316;
    color: #ffffff;
    outline: 2px solid rgba(249, 115, 22, 0.45);
  }
`;

const BLOCKED_ACTIVE_TAGS = new Set([
  "SCRIPT",
  "IFRAME",
  "FRAME",
  "FRAMESET",
  "OBJECT",
  "EMBED",
  "APPLET",
  "BASE",
  "META",
  "NOSCRIPT",
]);

function copySafeWrapperAttrs(src: Element | null, dst: HTMLElement, extraClass: string, stats: SanitizeStats) {
  if (!src) {
    dst.className = extraClass;
    return;
  }
  for (const attr of Array.from(src.attributes)) {
    const nameLower = attr.name.toLowerCase();
    if (nameLower.startsWith("on")) continue;
    if (nameLower === "style") {
      dst.setAttribute("style", rewriteCssUrlsAndImports(attr.value, stats));
      continue;
    }
    if (nameLower === "class") continue;
    if (
      nameLower === "id" ||
      nameLower === "lang" ||
      nameLower === "dir" ||
      nameLower.startsWith("data-") ||
      nameLower.startsWith("aria-")
    ) {
      dst.setAttribute(attr.name, attr.value);
    }
  }
  const origClass = src.getAttribute("class") || "";
  dst.className = origClass ? `${extraClass} ${origClass}` : extraClass;
}

function queueOnDemandAssetFetch(relSrc: string) {
  if (!currentLocalPath) return;
  const key = `${currentLocalPath}::${relSrc}`;
  if (pendingAssetRequests.has(key)) return;
  if (relSrc in inlinedAssets || relSrc in inlinedStylesheets) return;
  pendingAssetRequests.add(key);

  void callToolJson<{
    ok: boolean;
    kind?: "css" | "asset";
    cssText?: string;
    dataUrl?: string;
  }>("ov_read_html_asset", {
    htmlFilePath: currentLocalPath,
    relSrc,
  })
    .then((res) => {
      if (!res.ok) return;
      if (res.kind === "css" && typeof res.cssText === "string") {
        inlinedStylesheets[relSrc] = res.cssText;
        renderActiveHtmlViews(true);
      } else if (res.kind === "asset" && typeof res.dataUrl === "string") {
        inlinedAssets[relSrc] = res.dataUrl;
        renderActiveHtmlViews(true);
      }
    })
    .catch(() => {
      // ignore missing asset while user is typing
    })
    .finally(() => {
      pendingAssetRequests.delete(key);
    });
}

function renderHtmlIntoShadow(
  targetShadow: ShadowRoot,
  rawHtml: string,
  isMain: boolean
): { title: string; stats: SanitizeStats } {
  const stats: SanitizeStats = {
    scripts: 0,
    externalResources: 0,
    inlinedCssCount: 0,
    inlinedAssetCount: 0,
  };

  const parser = new DOMParser();
  const doc = parser.parseFromString(rawHtml, "text/html");
  const title = (doc.title || "").trim();

  // Count scripts anywhere in document before stripping
  const allScripts = Array.from(doc.querySelectorAll("script"));
  stats.scripts = allScripts.length;
  for (const s of allScripts) s.remove();

  // Collect stylesheets in document order (<style> & <link rel="stylesheet">)
  const scopedStyleBlocks: string[] = [];
  const styleAndLinkNodes = Array.from(doc.querySelectorAll("style, link"));
  for (const node of styleAndLinkNodes) {
    if (node.tagName.toUpperCase() === "STYLE") {
      const cssRaw = node.textContent || "";
      if (cssRaw.trim()) {
        scopedStyleBlocks.push(scopeHtmlCssForShadowDom(cssRaw, stats));
      }
      node.remove();
    } else if (node.tagName.toUpperCase() === "LINK") {
      const rel = (node.getAttribute("rel") || "").toLowerCase();
      const href = (node.getAttribute("href") || "").trim();
      const isCss = rel.split(/\s+/).includes("stylesheet") || /\.css(?:[?#].*)?$/i.test(href);
      if (isCss && href) {
        if (href in inlinedStylesheets) {
          stats.inlinedCssCount += 1;
          scopedStyleBlocks.push(scopeHtmlCssForShadowDom(inlinedStylesheets[href], stats));
        } else if (/^(?:https?:|\/\/)/i.test(href)) {
          stats.externalResources += 1;
        } else if (isLocalRelativePath(href) && currentLocalPath) {
          queueOnDemandAssetFetch(href);
        }
      }
      node.remove();
    }
  }

  // Sanitize remaining body tree
  const sanitizeTree = (root: Element) => {
    for (const child of Array.from(root.children)) {
      const tag = child.tagName.toUpperCase();
      if (BLOCKED_ACTIVE_TAGS.has(tag)) {
        if (tag === "IFRAME" || tag === "FRAME") stats.externalResources += 1;
        child.remove();
        continue;
      }

      for (const attr of Array.from(child.attributes)) {
        const lower = attr.name.toLowerCase();
        if (lower.startsWith("on") || lower === "srcdoc" || lower === "ping") {
          child.removeAttribute(attr.name);
          continue;
        }
        if (lower === "style") {
          child.setAttribute("style", rewriteCssUrlsAndImports(attr.value, stats));
          continue;
        }
        if (lower === "srcset") {
          // Remove raw srcset to prevent blocked external image requests under default-src 'none'
          child.removeAttribute(attr.name);
          continue;
        }
        if (
          lower === "href" ||
          lower === "xlink:href" ||
          lower === "src" ||
          lower === "poster" ||
          lower === "action" ||
          lower === "formaction"
        ) {
          const val = attr.value.trim();
          if (isUnsafeScheme(val)) {
            child.removeAttribute(attr.name);
            continue;
          }
          // Rewrite media/image/SVG asset attributes for default-src 'none' CSP compatibility
          const isAssetAttr =
            lower === "src" ||
            lower === "poster" ||
            ((tag === "IMAGE" || tag === "FEIMAGE") && (lower === "href" || lower === "xlink:href"));
          if (isAssetAttr) {
            if (val.startsWith("data:") || val.startsWith("blob:")) {
              continue;
            }
            if (val in inlinedAssets) {
              stats.inlinedAssetCount += 1;
              child.setAttribute(attr.name, inlinedAssets[val]);
              continue;
            }
            if (/^(?:https?:|\/\/)/i.test(val)) {
              stats.externalResources += 1;
            } else if (isLocalRelativePath(val) && currentLocalPath) {
              queueOnDemandAssetFetch(val);
            }
            if (tag === "IMG") {
              if (!child.getAttribute("title")) child.setAttribute("title", val);
              child.setAttribute("src", makePlaceholderSvgDataUrl(val));
            } else {
              child.removeAttribute(attr.name);
            }
          }
        }
      }
      sanitizeTree(child);
    }
  };

  if (doc.body) {
    sanitizeTree(doc.body);
  }

  targetShadow.innerHTML = "";

  const baseStyleEl = document.createElement("style");
  baseStyleEl.textContent = SHADOW_BASE_CSS;
  targetShadow.appendChild(baseStyleEl);

  for (const cssBlock of scopedStyleBlocks) {
    const st = document.createElement("style");
    st.textContent = cssBlock;
    targetShadow.appendChild(st);
  }

  const rootWrap = document.createElement("div");
  copySafeWrapperAttrs(
    doc.documentElement,
    rootWrap,
    darkCanvas ? "ov-html-root ov-dark-canvas" : "ov-html-root",
    stats
  );

  const bodyWrap = document.createElement("div");
  copySafeWrapperAttrs(doc.body, bodyWrap, "ov-html-body", stats);
  bodyWrap.innerHTML = doc.body ? doc.body.innerHTML : "";

  rootWrap.appendChild(bodyWrap);
  targetShadow.appendChild(rootWrap);

  // Intercept links and forms inside Shadow Root so sandbox iframe never navigates away
  rootWrap.addEventListener("click", (e) => {
    const pathNodes = e.composedPath();
    const anchor = pathNodes.find(
      (n): n is HTMLAnchorElement =>
        n instanceof HTMLElement && n.tagName.toUpperCase() === "A"
    );
    if (!anchor) return;
    const rawHref = (anchor.getAttribute("href") || "").trim();
    if (!rawHref) return;
    e.preventDefault();

    if (rawHref.startsWith("#")) {
      const targetId = decodeURIComponent(rawHref.slice(1));
      if (!targetId) {
        el.viewport.scrollTo({ top: 0, behavior: "smooth" });
        return;
      }
      const target =
        targetShadow.getElementById(targetId) ||
        rootWrap.querySelector(`[name="${CSS.escape(targetId)}"]`);
      if (target instanceof HTMLElement) {
        target.scrollIntoView({ behavior: "smooth", block: "start" });
      }
      return;
    }

    if (isLocalRelativePath(rawHref) && /\.html?(?:[?#].*)?$/i.test(rawHref) && currentLocalPath) {
      const cleanRel = rawHref.split(/[?#]/)[0];
      const sep = currentLocalPath.includes("\\") ? "\\" : "/";
      const baseDir = currentLocalPath.replace(/[\\/][^\\/]+$/, "");
      const joined = `${baseDir}${sep}${cleanRel.replace(/[\\/]/g, sep)}`;
      void openLocalHtmlFile(joined);
      return;
    }

    const actions: Array<{ label: string; primary?: boolean; onClick: () => void }> = [
      {
        label: "复制链接",
        primary: !currentLocalPath,
        onClick: () => {
          void copyTextSafe(rawHref);
          hideNotice();
        },
      },
    ];
    if (currentLocalPath) {
      actions.unshift({
        label: "在系统浏览器打开此 HTML",
        primary: true,
        onClick: () => {
          void openInExternalBrowser();
          hideNotice();
        },
      });
    }
    showNotice(`外部链接：${rawHref}`, actions, "info");
  });

  rootWrap.addEventListener("submit", (e) => {
    e.preventDefault();
    showNotice("离线预览沙箱已拦截表单提交；如需完整表单交互请点击「浏览器打开」。", [], "info");
  });

  if (isMain) {
    rebuildOutlineFromShadow(bodyWrap);
  }

  return { title, stats };
}

function ensureShadows() {
  if (!mainShadow) {
    mainShadow = el.shadowHost.attachShadow({ mode: "open" });
  }
  if (!splitShadow) {
    splitShadow = el.splitShadowHost.attachShadow({ mode: "open" });
  }
}

function renderActiveHtmlViews(preserveScroll = false) {
  ensureShadows();
  const prevTop = el.viewport.scrollTop;
  const prevSplitTop = el.splitPreviewPane.scrollTop;

  if (currentContent.length === 0 && !hasDirtyChanges && viewMode === "preview") {
    mainShadow!.innerHTML = "";
    outlineHeadings = [];
    renderOutlineList();
    el.statusLeft.textContent = "空白 HTML 页面（0 B）";
    el.stateOverlay.classList.remove("hidden");
    el.stateOverlay.innerHTML = `
      <div class="state-card center">
        <div class="state-badge">空白 HTML 页面 · 0 B</div>
        <div class="state-title">${escapeHtml(currentFileName)}</div>
        <div class="state-sub">这是一个空白新建 HTML 文件（0 字节）。你可以在外部生成后点「刷新」(F5)，或直接切到「分栏 / 源码」实时编写保存。</div>
        <div style="display:flex;gap:8px;justify-content:center;margin-top:8px;">
          <button id="empty-go-split-btn" type="button" class="btn-primary">切换到分栏编写</button>
        </div>
      </div>
    `;
    document.getElementById("empty-go-split-btn")?.addEventListener("click", () => {
      hideOverlay();
      setViewMode("split");
      el.sourceEditor.focus();
    });
    return;
  }

  hideOverlay();

  const res = renderHtmlIntoShadow(mainShadow!, currentContent, true);
  lastDocTitle = res.title;
  lastStats = res.stats;

  if (viewMode === "split") {
    renderHtmlIntoShadow(splitShadow!, currentContent, false);
  }

  applyZoomStyle();
  updateStatusFooter();

  if (searchOpen && el.searchInput.value.trim()) {
    runSearch(el.searchInput.value, false);
  }

  if (preserveScroll) {
    requestAnimationFrame(() => {
      el.viewport.scrollTop = prevTop;
      el.splitPreviewPane.scrollTop = prevSplitTop;
    });
  }
}

function updateStatusFooter() {
  const byteLen = new TextEncoder().encode(currentContent).byteLength;
  const parts: string[] = [formatBytes(byteLen)];
  if (lastDocTitle) parts.push(`标题：${lastDocTitle}`);
  if (lastStats.inlinedCssCount > 0 || lastStats.inlinedAssetCount > 0) {
    parts.push(
      `已内联 ${lastStats.inlinedCssCount} 样式 / ${lastStats.inlinedAssetCount} 本地资源`
    );
  }
  if (lastStats.scripts > 0 || lastStats.externalResources > 0) {
    parts.push(
      `已隔离 ${lastStats.scripts} 脚本 / ${lastStats.externalResources} 外网引用（复杂交互可点「浏览器打开」）`
    );
  }
  const summary = parts.join(" · ");
  el.statusLeft.textContent = summary;
  el.statusLeft.title = summary;
}

// ============================================================================
// Outline, Zoom, Dark Canvas, Copy & Search
// ============================================================================

function rebuildOutlineFromShadow(bodyWrap: HTMLElement) {
  outlineHeadings = [];
  const nodes = Array.from(bodyWrap.querySelectorAll("h1, h2, h3, h4, h5, h6"));
  for (const n of nodes) {
    if (!(n instanceof HTMLElement)) continue;
    const text = (n.textContent || "").replace(/\s+/g, " ").trim();
    if (!text) continue;
    const level = Math.min(6, Math.max(1, Number(n.tagName.slice(1)) || 1));
    outlineHeadings.push({ level, text, targetEl: n });
  }
  renderOutlineList();
}

function renderOutlineList() {
  el.outlineList.innerHTML = "";
  if (outlineHeadings.length === 0) {
    el.outlineList.innerHTML = `<div class="side-empty">当前 HTML 页面未包含 h1–h6 标题。</div>`;
    return;
  }
  for (const h of outlineHeadings) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `outline-item lvl-${h.level}`;
    btn.textContent = h.text;
    btn.title = h.text;
    btn.addEventListener("click", () => {
      if (viewMode === "source") setViewMode("preview");
      h.targetEl.scrollIntoView({ behavior: "smooth", block: "start" });
      if (window.innerWidth <= 680) setOutlineOpen(false);
    });
    el.outlineList.appendChild(btn);
  }
}

function setOutlineOpen(open: boolean) {
  outlineOpen = open;
  el.btnOutline.classList.toggle("active", outlineOpen);
  el.outlineSidebar.classList.toggle("hidden", !outlineOpen);
  el.outlineBackdrop.classList.toggle("open", outlineOpen && window.innerWidth <= 680);
}

function applyZoomStyle() {
  zoomPct = Math.max(50, Math.min(200, zoomPct));
  el.btnZoomReset.textContent = `${zoomPct}%`;
  const rootEl = mainShadow?.querySelector(".ov-html-root") as HTMLElement | null;
  if (rootEl) {
    (rootEl.style as unknown as { zoom?: string }).zoom = `${zoomPct}%`;
  }
}

function setViewMode(next: ViewMode) {
  viewMode = next;
  el.btnModePreview.classList.toggle("active", viewMode === "preview");
  el.btnModeSplit.classList.toggle("active", viewMode === "split");
  el.btnModeSource.classList.toggle("active", viewMode === "source");

  if (viewMode === "preview") {
    el.viewport.classList.remove("hidden");
    el.sourceSplitWrap.classList.add("hidden");
    renderActiveHtmlViews(true);
  } else if (viewMode === "split") {
    if (el.sourceEditor.value !== currentContent) {
      el.sourceEditor.value = currentContent;
    }
    el.viewport.classList.add("hidden");
    el.sourceSplitWrap.classList.remove("hidden");
    el.splitPreviewPane.classList.remove("hidden");
    ensureShadows();
    renderHtmlIntoShadow(splitShadow!, currentContent, false);
  } else {
    if (el.sourceEditor.value !== currentContent) {
      el.sourceEditor.value = currentContent;
    }
    el.viewport.classList.add("hidden");
    el.sourceSplitWrap.classList.remove("hidden");
    el.splitPreviewPane.classList.add("hidden");
  }
}

function clearSearchMarks() {
  for (const m of searchMarks) {
    const parent = m.parentNode;
    if (!parent) continue;
    parent.replaceChild(document.createTextNode(m.textContent || ""), m);
    parent.normalize();
  }
  searchMarks = [];
  searchIdx = -1;
  el.searchCount.textContent = "";
}

function runSearch(rawQuery: string, jumpFirst = true) {
  clearSearchMarks();
  const q = rawQuery.trim();
  if (!q || !mainShadow) return;
  const bodyWrap = mainShadow.querySelector(".ov-html-body");
  if (!bodyWrap) return;

  const qLower = q.toLowerCase();
  const walker = document.createTreeWalker(bodyWrap, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];
  let cur: Node | null;
  while ((cur = walker.nextNode())) {
    const parentTag = cur.parentElement?.tagName.toUpperCase() || "";
    if (parentTag === "STYLE" || parentTag === "SCRIPT") continue;
    if ((cur.nodeValue || "").toLowerCase().includes(qLower)) {
      textNodes.push(cur as Text);
    }
  }

  for (const tn of textNodes) {
    const val = tn.nodeValue || "";
    const lower = val.toLowerCase();
    let pos = 0;
    let hit = lower.indexOf(qLower, pos);
    if (hit === -1) continue;
    const frag = document.createDocumentFragment();
    while (hit !== -1) {
      if (hit > pos) {
        frag.appendChild(document.createTextNode(val.slice(pos, hit)));
      }
      const mark = document.createElement("mark");
      mark.className = "ov-html-search-mark";
      mark.textContent = val.slice(hit, hit + q.length);
      frag.appendChild(mark);
      searchMarks.push(mark);
      pos = hit + q.length;
      hit = lower.indexOf(qLower, pos);
    }
    if (pos < val.length) {
      frag.appendChild(document.createTextNode(val.slice(pos)));
    }
    tn.parentNode?.replaceChild(frag, tn);
  }

  if (searchMarks.length === 0) {
    el.searchCount.textContent = "0/0";
    return;
  }
  if (jumpFirst) {
    jumpSearch(0);
  } else {
    searchIdx = 0;
    searchMarks[0].classList.add("active");
    el.searchCount.textContent = `1/${searchMarks.length}`;
  }
}

function jumpSearch(nextIdx: number) {
  if (searchMarks.length === 0) return;
  if (searchIdx >= 0 && searchMarks[searchIdx]) {
    searchMarks[searchIdx].classList.remove("active");
  }
  searchIdx = ((nextIdx % searchMarks.length) + searchMarks.length) % searchMarks.length;
  const active = searchMarks[searchIdx];
  active.classList.add("active");
  el.searchCount.textContent = `${searchIdx + 1}/${searchMarks.length}`;
  if (viewMode === "source") setViewMode("preview");
  active.scrollIntoView({ behavior: "smooth", block: "center" });
}

async function copyTextSafe(text: string): Promise<boolean> {
  if (!text) return false;
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    try {
      const ta = document.createElement("textarea");
      ta.value = text;
      ta.style.position = "fixed";
      ta.style.opacity = "0";
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand("copy");
      ta.remove();
      return ok;
    } catch {
      return false;
    }
  }
}

async function openInExternalBrowser() {
  if (!currentLocalPath) {
    showNotice("请先绑定本地 HTML 路径后再调用系统浏览器打开。", [], "warn");
    return;
  }
  if (hasDirtyChanges && !conflictActive) {
    await saveCurrentHtml(false);
  }
  await callToolJson("ov_open_external", { filePath: currentLocalPath });
}

// ============================================================================
// File Loading, Path Resolution, Atomic Save & External Polling
// ============================================================================

function applyLoadedHtmlBundle(opts: {
  fileName: string;
  localPath: string | null;
  content: string;
  eol: "crlf" | "lf";
  hasBom: boolean;
  sha256: string;
  stylesheets?: Record<string, string>;
  assets?: Record<string, string>;
  preserveScroll?: boolean;
}) {
  if (autoSaveTimer) {
    window.clearTimeout(autoSaveTimer);
    autoSaveTimer = null;
  }
  currentFileName = opts.fileName;
  currentLocalPath = opts.localPath;
  currentContent = opts.content;
  currentEol = opts.eol;
  currentHasBom = opts.hasBom;
  baseSha256 = opts.sha256;
  inlinedStylesheets = opts.stylesheets || {};
  inlinedAssets = opts.assets || {};
  hasLoadedDoc = true;
  hasDirtyChanges = false;
  conflictActive = false;

  el.badgeHtml.textContent = currentFileName.toLowerCase().endsWith(".htm") ? "HTM" : "HTML";
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentLocalPath || currentFileName;
  el.sourceEditor.value = currentContent;
  updateBrowserBtnState();
  fileDrawer?.renderActiveHighlight();

  if (currentLocalPath) {
    lastUnboundBytes = null;
    setSaveStatus("clean", "已同步");
  } else {
    setSaveStatus("unbound", "定位中…");
  }

  renderActiveHtmlViews(Boolean(opts.preserveScroll));
}

async function openLocalHtmlFile(rawPath: string, preserveScroll = false) {
  if (!preserveScroll) {
    showLoading("正在读取 HTML 与本地样式/图片资源…", rawPath);
  }
  try {
    const bundle = await callToolJson<HtmlBundleResult>("ov_read_html_bundle", {
      filePath: rawPath,
    });
    lastHostResourceFile = null;
    loadedKey = `path:${bundle.filePath.toLowerCase()}`;
    hideNotice();
    applyLoadedHtmlBundle({
      fileName: bundle.fileName,
      localPath: bundle.filePath,
      content: bundle.content,
      eol: bundle.eol,
      hasBom: bundle.hasBom,
      sha256: bundle.sha256,
      stylesheets: bundle.inlinedStylesheets,
      assets: bundle.inlinedAssets,
      preserveScroll,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showWorkspacePicker(`读取 HTML 文件失败：${msg}`);
  }
}

async function resolveAndBindHtmlInBackground(opts: {
  expectedKey: string;
  displayName: string;
  rawBytes: Uint8Array;
  normalizedText: string;
  resourceUri?: string;
  contentUri?: string;
  openPickerOnFail?: boolean;
}): Promise<boolean> {
  try {
    const [contentSha256, normalizedSha256] = await Promise.all([
      sha256BytesHex(opts.rawBytes),
      sha256TextHex(opts.normalizedText),
    ]);
    const resolved = await callToolJson<{
      exactMatches: WorkspaceFileEntry[];
      nameOnlyMatches: WorkspaceFileEntry[];
    }>("ov_resolve_html_resource", {
      filename: opts.displayName,
      contentSha256,
      normalizedSha256,
      sizeBytes: opts.rawBytes.byteLength,
      resourceUri: opts.resourceUri,
      contentUri: opts.contentUri,
    });

    if (loadedKey !== opts.expectedKey) return false;

    if (resolved.exactMatches.length === 1) {
      const matchedPath = resolved.exactMatches[0].path;
      const bundle = await callToolJson<HtmlBundleResult>("ov_read_html_bundle", {
        filePath: matchedPath,
      });
      if (loadedKey !== opts.expectedKey) return false;
      if (!hasDirtyChanges) {
        applyLoadedHtmlBundle({
          fileName: bundle.fileName,
          localPath: bundle.filePath,
          content: bundle.content,
          eol: bundle.eol,
          hasBom: bundle.hasBom,
          sha256: bundle.sha256,
          stylesheets: bundle.inlinedStylesheets,
          assets: bundle.inlinedAssets,
          preserveScroll: true,
        });
      } else {
        currentLocalPath = bundle.filePath;
        baseSha256 = bundle.sha256;
        lastUnboundBytes = null;
        inlinedStylesheets = bundle.inlinedStylesheets;
        inlinedAssets = bundle.inlinedAssets;
        el.fileName.title = currentLocalPath;
        updateBrowserBtnState();
        renderActiveHtmlViews(true);
        void saveCurrentHtml(false);
      }
      return true;
    }

    if (resolved.exactMatches.length > 1) {
      setSaveStatus("unbound", "点击选择本地路径");
      showNotice(
        `发现 ${resolved.exactMatches.length} 份内容相同的「${opts.displayName}」，点击关联本地路径即可加载相对样式/图片并启用浏览器打开：`,
        resolved.exactMatches.slice(0, 3).map((m, idx) => ({
          label: `${m.isArchive ? "[归档] " : ""}${m.path}`,
          primary: idx === 0,
          onClick: () => void openLocalHtmlFile(m.path, true),
        })),
        "warn"
      );
      return false;
    }

    setSaveStatus("unbound", "只读预览（点击定位）");
    if (opts.openPickerOnFail) {
      void showWorkspacePicker("请选择或粘贴当前 HTML 对应的本地文件路径：");
    }
    return false;
  } catch {
    setSaveStatus("unbound", "只读预览（点击定位）");
    return false;
  }
}

async function retryAutoResolveCurrentHtml(openPickerOnFail = false): Promise<boolean> {
  if (currentLocalPath || !hasLoadedDoc) return Boolean(currentLocalPath);
  const rawBytes = lastUnboundBytes || new TextEncoder().encode(currentContent);
  const key = loadedKey || `mem:${currentFileName}`;
  loadedKey = key;
  setSaveStatus("unbound", "定位中…");
  return resolveAndBindHtmlInBackground({
    expectedKey: key,
    displayName: currentFileName,
    rawBytes,
    normalizedText: currentContent,
    resourceUri: lastHostResourceFile?.resourceUri,
    openPickerOnFail,
  });
}

async function openHostResourceHtml(file: FilePayload, preserveScroll = false) {
  const uri = (file.resourceUri || "").trim();
  const displayName = (file.name || "index.html").trim();

  if (/^file:\/\//i.test(uri)) {
    await openLocalHtmlFile(uri, preserveScroll);
    return;
  }
  if (!uri) {
    void showWorkspacePicker();
    return;
  }

  lastHostResourceFile = { name: displayName, resourceUri: uri };
  const expectedKey = `uri:${uri}`;
  loadedKey = expectedKey;
  if (!preserveScroll) {
    showLoading("正在读取 HTML 页面…", displayName);
  }

  try {
    const result = await app.readServerResource({ uri });
    const first = result?.contents?.[0];
    if (!first) throw new Error("宿主未返回文件内容。");

    let rawBytes: Uint8Array;
    if ("blob" in first && typeof first.blob === "string") {
      rawBytes = decodeBase64ToUint8Array(first.blob);
    } else if ("text" in first && typeof first.text === "string") {
      rawBytes = new TextEncoder().encode(first.text);
    } else {
      throw new Error("宿主返回了不支持的资源格式。");
    }

    const contentUri =
      "uri" in first && typeof (first as { uri?: unknown }).uri === "string"
        ? ((first as { uri: string }).uri || "").trim()
        : undefined;

    const hasBom =
      rawBytes.length >= 3 &&
      rawBytes[0] === 0xef &&
      rawBytes[1] === 0xbb &&
      rawBytes[2] === 0xbf;
    const rawText = new TextDecoder("utf-8").decode(hasBom ? rawBytes.subarray(3) : rawBytes);
    const eol: "crlf" | "lf" = rawText.includes("\r\n") ? "crlf" : "lf";
    const normalizedText = rawText.replace(/\r\n/g, "\n");
    const contentSha256 = await sha256BytesHex(rawBytes);

    lastUnboundBytes = rawBytes;
    // Render immediately first
    applyLoadedHtmlBundle({
      fileName: displayName,
      localPath: null,
      content: normalizedText,
      eol,
      hasBom,
      sha256: contentSha256,
      preserveScroll,
    });

    await resolveAndBindHtmlInBackground({
      expectedKey,
      displayName,
      rawBytes,
      normalizedText,
      resourceUri: uri,
      contentUri,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showWorkspacePicker(`读取宿主 HTML 资源失败：${msg}`);
  }
}

async function saveCurrentHtml(forceOverwrite = false) {
  if (!currentLocalPath) {
    showNotice("当前 HTML 尚未绑定本地磁盘路径，请先从「文件」抽屉选择对应本地文件。", [], "warn");
    return;
  }
  if (!hasDirtyChanges && !forceOverwrite) return;
  if (saveInFlight) {
    saveQueued = true;
    return;
  }

  saveInFlight = true;
  setSaveStatus("saving", "保存中…");
  const snapshot = currentContent;

  try {
    const res = await callToolJson<{
      ok: boolean;
      conflict?: boolean;
      sha256?: string;
    }>("ov_write_html_file", {
      filePath: currentLocalPath,
      content: snapshot,
      eol: currentEol,
      hasBom: currentHasBom,
      expectedSha256: baseSha256 || undefined,
      forceOverwrite,
    });

    if (res.conflict) {
      conflictActive = true;
      setSaveStatus("conflict", "外部已修改");
      showNotice(
        "磁盘上的 HTML 文件已被外部修改，请选择处理方式：",
        [
          {
            label: "加载磁盘最新版",
            primary: true,
            onClick: () => {
              hideNotice();
              void openLocalHtmlFile(currentLocalPath!, true);
            },
          },
          {
            label: "用当前编辑覆盖磁盘",
            onClick: () => {
              hideNotice();
              conflictActive = false;
              void saveCurrentHtml(true);
            },
          },
        ],
        "warn"
      );
      return;
    }

    if (res.ok && res.sha256) {
      baseSha256 = res.sha256;
      conflictActive = false;
      if (currentContent === snapshot) {
        hasDirtyChanges = false;
        setSaveStatus("clean", `已保存 ${formatClock(new Date())}`);
      } else {
        saveQueued = true;
      }
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setSaveStatus("dirty", "保存失败");
    showNotice(`保存 HTML 失败：${msg}`, [], "error");
  } finally {
    saveInFlight = false;
    if (saveQueued && !conflictActive) {
      saveQueued = false;
      void saveCurrentHtml(false);
    }
  }
}

function scheduleAutoSave() {
  if (!currentLocalPath || conflictActive) return;
  if (autoSaveTimer) window.clearTimeout(autoSaveTimer);
  autoSaveTimer = window.setTimeout(() => {
    autoSaveTimer = null;
    void saveCurrentHtml(false);
  }, 850);
}

// Poll bound local HTML file every 2.5s so AI agent regenerations hot-reload automatically!
window.setInterval(async () => {
  if (!connected || !currentLocalPath || pollInFlight || saveInFlight || conflictActive) return;
  pollInFlight = true;
  try {
    const st = await callToolJson<{ exists: boolean; sha256: string }>("ov_stat_html_file", {
      filePath: currentLocalPath,
    });
    if (!st.exists || !st.sha256 || st.sha256 === baseSha256) return;
    if (!hasDirtyChanges) {
      await openLocalHtmlFile(currentLocalPath, true);
      setSaveStatus("clean", `热同步 ${formatClock(new Date())}`);
    } else {
      conflictActive = true;
      setSaveStatus("conflict", "外部已更新");
      showNotice(
        "检测到磁盘上的 HTML 文件已被外部更新，而你当前有未保存的源码修改：",
        [
          {
            label: "放弃修改并加载磁盘新版",
            primary: true,
            onClick: () => {
              hideNotice();
              void openLocalHtmlFile(currentLocalPath!, true);
            },
          },
          {
            label: "保留当前源码并覆盖磁盘",
            onClick: () => {
              hideNotice();
              conflictActive = false;
              void saveCurrentHtml(true);
            },
          },
        ],
        "warn"
      );
    }
  } catch {
    // ignore transient stat errors
  } finally {
    pollInFlight = false;
  }
}, 2500);

async function showWorkspacePicker(subtitle = "实时扫描当前工作区与邻近目录中的 .html / .htm 页面，点击即可离线预览：") {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card">
      <div class="state-badge">HTML 页面预览 · v1.8.1</div>
      <div class="state-title">工作区 HTML 文件实时快选</div>
      <div class="state-sub">${escapeHtml(subtitle)}</div>
      <div class="picker-search-row">
        <input id="picker-filter-input" type="search" placeholder="筛选文件名或子目录…" />
        <button id="picker-reload-btn" type="button" class="btn-secondary">实时重扫</button>
      </div>
      <div id="picker-file-list" class="picker-list">
        <div class="side-empty">正在实时扫描磁盘中的 HTML 文件…</div>
      </div>
      <div class="picker-section">
        <div class="picker-label">或粘贴本地 .html 文件 / 目录路径</div>
        <div class="picker-search-row">
          <input id="picker-path-input" type="text" placeholder="例如 D:\\Docs\\report.html 或 /path/to/reports" />
          <button id="picker-open-path-btn" type="button" class="btn-primary">打开</button>
        </div>
      </div>
      <div class="picker-section">
        <div id="picker-dropzone" class="picker-dropzone">拖入本地 .html / .htm 文件到此直接预览（或点击选取）</div>
        <input id="picker-file-input" type="file" accept=".html,.htm,text/html" class="hidden" />
      </div>
    </div>
  `;

  const filterInput = document.getElementById("picker-filter-input") as HTMLInputElement;
  const reloadBtn = document.getElementById("picker-reload-btn") as HTMLButtonElement;
  const listEl = document.getElementById("picker-file-list") as HTMLDivElement;
  const pathInput = document.getElementById("picker-path-input") as HTMLInputElement;
  const openPathBtn = document.getElementById("picker-open-path-btn") as HTMLButtonElement;
  const dropzone = document.getElementById("picker-dropzone") as HTMLDivElement;
  const fileInput = document.getElementById("picker-file-input") as HTMLInputElement;

  let items: WorkspaceFileEntry[] = [];

  const paint = () => {
    const q = filterInput.value.trim().toLowerCase();
    const shown = items.filter((f) =>
      !q ? true : `${f.name}\n${f.relPath}\n${f.path}`.toLowerCase().includes(q)
    );
    listEl.innerHTML = "";
    if (shown.length === 0) {
      listEl.innerHTML = `<div class="side-empty">当前目录未找到 .html / .htm 文件，可在下方粘贴路径或拖入文件。</div>`;
      return;
    }
    for (const f of shown) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "picker-item";
      btn.innerHTML = `
        <div class="picker-item-head">
          <span class="picker-item-name">${escapeHtml(f.name)}</span>
          <span class="picker-item-tag">${escapeHtml(formatBytes(f.sizeBytes))}</span>
          ${f.isArchive ? `<span class="picker-item-tag">归档</span>` : ""}
          <span class="picker-item-time">${escapeHtml(formatShortTime(f.mtimeIso))}</span>
        </div>
        <div class="picker-item-rel">${escapeHtml(f.relPath)}</div>
      `;
      btn.addEventListener("click", () => void openLocalHtmlFile(f.path));
      listEl.appendChild(btn);
    }
  };

  const loadList = async (customDir = "") => {
    try {
      const res = await callToolJson<{ files: WorkspaceFileEntry[] }>("ov_list_workspace_files", {
        category: "html",
        customPath: customDir || undefined,
        limit: 120,
      });
      items = res.files || [];
    } catch {
      items = [];
    }
    paint();
  };

  filterInput.addEventListener("input", paint);
  reloadBtn.addEventListener("click", () => void loadList());

  const handleManualPath = async () => {
    const val = pathInput.value.trim();
    if (!val) return;
    if (/\.html?["']?$/i.test(val)) {
      await openLocalHtmlFile(val);
    } else {
      await loadList(val);
    }
  };
  openPathBtn.addEventListener("click", () => void handleManualPath());
  pathInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") void handleManualPath();
  });

  const handleBrowserFile = async (f: File) => {
    const buf = new Uint8Array(await f.arrayBuffer());
    const hasBom = buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf;
    const text = new TextDecoder("utf-8").decode(hasBom ? buf.subarray(3) : buf);
    const eol: "crlf" | "lf" = text.includes("\r\n") ? "crlf" : "lf";
    const normalizedText = text.replace(/\r\n/g, "\n");
    const sha = await sha256BytesHex(buf);
    const expectedKey = `browser:${f.name}:${sha}`;
    lastHostResourceFile = null;
    lastUnboundBytes = buf;
    loadedKey = expectedKey;
    applyLoadedHtmlBundle({
      fileName: f.name,
      localPath: null,
      content: normalizedText,
      eol,
      hasBom,
      sha256: sha,
    });
    await resolveAndBindHtmlInBackground({
      expectedKey,
      displayName: f.name,
      rawBytes: buf,
      normalizedText,
    });
  };

  dropzone.addEventListener("click", () => fileInput.click());
  fileInput.addEventListener("change", () => {
    if (fileInput.files?.[0]) void handleBrowserFile(fileInput.files[0]);
  });
  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("drag-over");
  });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("drag-over"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("drag-over");
    if (e.dataTransfer?.files?.[0]) void handleBrowserFile(e.dataTransfer.files[0]);
  });

  await loadList();
}

// ============================================================================
// UI Events & Shortcuts
// ============================================================================

el.btnOutline.addEventListener("click", () => setOutlineOpen(!outlineOpen));
el.btnOutlineClose.addEventListener("click", () => setOutlineOpen(false));
el.outlineBackdrop.addEventListener("click", () => setOutlineOpen(false));

el.btnModePreview.addEventListener("click", () => setViewMode("preview"));
el.btnModeSplit.addEventListener("click", () => setViewMode("split"));
el.btnModeSource.addEventListener("click", () => setViewMode("source"));

el.btnZoomOut.addEventListener("click", () => {
  zoomPct -= 10;
  applyZoomStyle();
});
el.btnZoomReset.addEventListener("click", () => {
  zoomPct = 100;
  applyZoomStyle();
});
el.btnZoomIn.addEventListener("click", () => {
  zoomPct += 10;
  applyZoomStyle();
});

el.btnDarkCanvas.addEventListener("click", () => {
  darkCanvas = !darkCanvas;
  el.btnDarkCanvas.classList.toggle("active", darkCanvas);
  el.stageCard.classList.toggle("dark-canvas", darkCanvas);
  el.splitPreviewPane.classList.toggle("dark-canvas", darkCanvas);
  for (const sr of [mainShadow, splitShadow]) {
    const r = sr?.querySelector(".ov-html-root");
    r?.classList.toggle("ov-dark-canvas", darkCanvas);
  }
});

el.sourceEditor.addEventListener("input", () => {
  currentContent = el.sourceEditor.value;
  hasDirtyChanges = true;
  if (currentLocalPath) {
    setSaveStatus("dirty", "未保存修改");
    scheduleAutoSave();
  } else {
    setSaveStatus("unbound", "内存修改（点击定位原文件）");
  }
  if (viewMode === "split") {
    if (splitRenderTimer) window.clearTimeout(splitRenderTimer);
    splitRenderTimer = window.setTimeout(() => {
      ensureShadows();
      renderHtmlIntoShadow(splitShadow!, currentContent, false);
    }, 120);
  }
});

el.saveStatus.addEventListener("click", () => {
  if (!currentLocalPath) {
    if (hasLoadedDoc) {
      void retryAutoResolveCurrentHtml(true);
    } else {
      void showWorkspacePicker();
    }
    return;
  }
  const prevText = el.saveStatusText.textContent || "已同步";
  void (async () => {
    await copyTextSafe(currentLocalPath!);
    el.saveStatusText.textContent = "已复制路径";
    window.setTimeout(() => {
      if (el.saveStatusText.textContent === "已复制路径") {
        el.saveStatusText.textContent = prevText;
      }
    }, 1200);
  })();
});

async function refreshFromDisk() {
  void fileDrawer?.refreshIfOpen();
  if (!currentLocalPath) {
    if (lastHostResourceFile?.resourceUri) {
      if (hasDirtyChanges) {
        showNotice(
          "当前源码有未保存的修改，是否放弃修改并重新读取最新内容？",
          [
            {
              label: "放弃并刷新",
              primary: true,
              onClick: () => {
                hideNotice();
                void openHostResourceHtml(lastHostResourceFile!, true);
              },
            },
          ],
          "warn"
        );
        return;
      }
      await openHostResourceHtml(lastHostResourceFile, true);
      if (currentLocalPath) {
        setSaveStatus("clean", `已刷新 ${formatClock(new Date())}`);
      }
      return;
    }
    if (hasLoadedDoc) {
      const bound = await retryAutoResolveCurrentHtml(false);
      if (bound && currentLocalPath && !hasDirtyChanges) {
        await openLocalHtmlFile(currentLocalPath, true);
        setSaveStatus("clean", `已刷新 ${formatClock(new Date())}`);
      }
      return;
    }
    void showWorkspacePicker();
    return;
  }
  if (hasDirtyChanges) {
    showNotice(
      "当前源码有未保存的修改，是否放弃修改并从磁盘重新读取？",
      [
        {
          label: "放弃并刷新",
          primary: true,
          onClick: () => {
            hideNotice();
            void openLocalHtmlFile(currentLocalPath!, true);
          },
        },
      ],
      "warn"
    );
    return;
  }
  await openLocalHtmlFile(currentLocalPath, true);
  setSaveStatus("clean", `已刷新 ${formatClock(new Date())}`);
}

el.btnRefresh.addEventListener("click", () => void refreshFromDisk());

el.btnCopy.addEventListener("click", async () => {
  let payload = "";
  if (viewMode === "source") {
    payload = currentContent;
  } else {
    const bodyEl = mainShadow?.querySelector(".ov-html-body") as HTMLElement | null;
    payload = bodyEl?.innerText || currentContent;
  }
  const ok = await copyTextSafe(payload);
  const prev = el.btnCopy.textContent;
  el.btnCopy.textContent = ok ? "已复制" : "无内容";
  window.setTimeout(() => {
    el.btnCopy.textContent = prev || "复制";
  }, 1400);
});

el.btnOpenBrowser.addEventListener("click", () => void openInExternalBrowser());
el.noticeClose.addEventListener("click", hideNotice);

function setSearchOpen(open: boolean, focus = false) {
  searchOpen = open;
  el.searchBar.classList.toggle("hidden", !searchOpen);
  el.btnSearchToggle.classList.toggle("active", searchOpen);
  if (searchOpen && focus) {
    el.searchInput.focus();
    el.searchInput.select();
  } else if (!searchOpen) {
    el.searchInput.value = "";
    clearSearchMarks();
  }
}

el.btnSearchToggle.addEventListener("click", () => setSearchOpen(!searchOpen, !searchOpen));
el.btnSearchClose.addEventListener("click", () => setSearchOpen(false));

let searchTimer: number | null = null;
el.searchInput.addEventListener("input", () => {
  if (searchTimer) window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => runSearch(el.searchInput.value, true), 150);
});
el.searchInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    if (searchMarks.length === 0) runSearch(el.searchInput.value, true);
    else jumpSearch(searchIdx + (e.shiftKey ? -1 : 1));
  } else if (e.key === "Escape") {
    setSearchOpen(false);
  }
});
el.btnSearchPrev.addEventListener("click", () => jumpSearch(searchIdx - 1));
el.btnSearchNext.addEventListener("click", () => jumpSearch(searchIdx + 1));

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
    e.preventDefault();
    void saveCurrentHtml(false);
    return;
  }
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    setSearchOpen(true, true);
    return;
  }
  if (e.key === "F5" || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "r")) {
    e.preventDefault();
    void refreshFromDisk();
  }
});

// ============================================================================
// MCP App Bridge & Boot
// ============================================================================

const app = new App(
  { name: "OfficeHtmlViewer", version: "1.8.1" },
  {},
  { autoResize: false }
);

async function callToolJson<T = Record<string, unknown>>(
  name: string,
  args: Record<string, unknown>
): Promise<T> {
  const result = await app.callServerTool({ name, arguments: args });
  if (result.isError) {
    const msg =
      (result.structuredContent as { error?: string } | undefined)?.error ||
      result.content?.find((c) => c.type === "text")?.text ||
      `Tool "${name}" failed.`;
    throw new Error(msg);
  }
  if (result.structuredContent && typeof result.structuredContent === "object") {
    return result.structuredContent as T;
  }
  const text = result.content?.find((c) => c.type === "text")?.text;
  if (text) {
    try {
      return JSON.parse(text) as T;
    } catch {
      return { text } as unknown as T;
    }
  }
  return {} as T;
}

async function openFileUriInSidePane(fileUri: string): Promise<boolean> {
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
  category: "html",
  categoryLabel: "HTML",
  containerEl: el.mainArea,
  toggleBtnEl: el.btnFiles,
  getCurrentPath: () => currentLocalPath,
  callTool: callToolJson,
  onSelectSameCategory: async (entry) => {
    if (hasDirtyChanges && currentLocalPath && !conflictActive) {
      await saveCurrentHtml(false);
    }
    await openLocalHtmlFile(entry.path);
  },
  onOpenOtherInSidePane: openFileUriInSidePane,
  onNotify: (msg, tone) => showNotice(msg, [], tone || "info"),
});

function extractIncoming(obj: unknown): IncomingOpenPayload | null {
  if (!obj || typeof obj !== "object") return null;
  const rec = obj as Record<string, unknown>;
  const filePath =
    typeof rec.filePath === "string" && rec.filePath.trim() ? rec.filePath.trim() : null;
  let file: FilePayload | null = null;
  if (rec.file && typeof rec.file === "object") {
    const f = rec.file as Record<string, unknown>;
    const name = typeof f.name === "string" ? f.name : undefined;
    const resourceUri = typeof f.resourceUri === "string" ? f.resourceUri : undefined;
    if (name || resourceUri) file = { name, resourceUri };
  } else if (typeof rec.resourceUri === "string") {
    file = {
      name: typeof rec.name === "string" ? rec.name : undefined,
      resourceUri: rec.resourceUri,
    };
  }
  if (!file && !filePath) {
    return { file: null, filePath: null, isEmpty: true };
  }
  return { file, filePath, isEmpty: false };
}

function handleIncomingPayload(payload: IncomingOpenPayload | null) {
  if (!payload) return;
  receivedInitialInput = true;
  if (!connected) {
    pendingIncoming = payload;
    return;
  }
  if (payload.filePath) {
    const key = `path:${payload.filePath.toLowerCase()}`;
    if (loadedKey === key) return;
    void openLocalHtmlFile(payload.filePath);
    return;
  }
  if (payload.file?.resourceUri) {
    const key = `uri:${payload.file.resourceUri}`;
    if (loadedKey === key) return;
    void openHostResourceHtml(payload.file);
    return;
  }
  if (!hasLoadedDoc && !currentLocalPath) {
    void showWorkspacePicker();
  }
}

app.ontoolinput = (params) => {
  handleIncomingPayload(extractIncoming(params?.arguments));
};

app.ontoolresult = (result) => {
  handleIncomingPayload(extractIncoming(result?.structuredContent));
};

app.onhostcontextchanged = (ctx) => {
  applyTheme(ctx);
};

async function boot() {
  updateBrowserBtnState();
  showLoading("正在连接 Antigravity…");
  try {
    await app.connect();
    connected = true;
    applyTheme(app.getHostContext());

    if (pendingIncoming) {
      const p = pendingIncoming;
      pendingIncoming = null;
      handleIncomingPayload(p);
    } else if (!receivedInitialInput) {
      window.setTimeout(() => {
        if (!receivedInitialInput && !hasLoadedDoc && !currentLocalPath) {
          void showWorkspacePicker();
        }
      }, 180);
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showWorkspacePicker(`宿主连接异常：${msg}`);
  }
}

void boot();

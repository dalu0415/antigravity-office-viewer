import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import katex from "katex";
import MarkdownIt from "markdown-it";
import TurndownService from "turndown";
import { z } from "zod/v4";
import { createLiveFileDrawer, type LiveFileDrawerController } from "./live-file-drawer";

const ToggleAuxPaneResultSchema = z
  .object({ isError: z.boolean().optional() })
  .passthrough();

// ============================================================================
// Types
// ============================================================================

interface FilePayload {
  name?: string;
  resourceUri?: string;
}

interface IncomingOpenPayload {
  file?: FilePayload | null;
  filePath?: string | null;
  isEmpty?: boolean;
}

interface MarkdownFileEntry {
  path: string;
  name: string;
  dir: string;
  shortDir: string;
  relPath: string;
  rootDir: string;
  isArchive: boolean;
  sizeBytes: number;
  mtimeMs: number;
  mtimeIso: string;
  sha256?: string;
}

type SegmentKind = "frontmatter" | "gap" | "block";
type BlockType =
  | "frontmatter"
  | "gap"
  | "heading"
  | "paragraph"
  | "blockquote"
  | "callout"
  | "list"
  | "table"
  | "code"
  | "math_block"
  | "hr"
  | "html_comment"
  | "html_block";

type ColAlign = "left" | "center" | "right" | "none";

interface SegmentMeta {
  headingLevel?: number;
  calloutType?: string;
  listOrdered?: boolean;
  listMarker?: string;
  listStart?: number;
  colAligns?: ColAlign[];
  fenceChar?: "`" | "~";
  fenceLen?: number;
  fenceLang?: string;
  mathDelim?: "$$" | "\\[";
  mathMultiline?: boolean;
}

interface DocSegment {
  id: string;
  kind: SegmentKind;
  blockType: BlockType;
  origRaw: string;
  currentRaw: string;
  dirty: boolean;
  ephemeral?: boolean;
  meta?: SegmentMeta;
}

type ViewMode = "wysiwyg" | "split" | "source";

// ============================================================================
// DOM References
// ============================================================================

const el = {
  fileName: document.getElementById("file-name") as HTMLSpanElement,
  saveStatus: document.getElementById("save-status") as HTMLSpanElement,
  saveStatusText: document.getElementById("save-status-text") as HTMLSpanElement,
  btnFiles: document.getElementById("btn-files") as HTMLButtonElement,
  btnOutline: document.getElementById("btn-outline") as HTMLButtonElement,
  fmtToolbar: document.getElementById("fmt-toolbar") as HTMLDivElement,
  btnH1: document.getElementById("btn-h1") as HTMLButtonElement,
  btnH2: document.getElementById("btn-h2") as HTMLButtonElement,
  btnH3: document.getElementById("btn-h3") as HTMLButtonElement,
  btnBold: document.getElementById("btn-bold") as HTMLButtonElement,
  btnItalic: document.getElementById("btn-italic") as HTMLButtonElement,
  btnCode: document.getElementById("btn-code") as HTMLButtonElement,
  btnList: document.getElementById("btn-list") as HTMLButtonElement,
  btnTask: document.getElementById("btn-task") as HTMLButtonElement,
  btnTable: document.getElementById("btn-table") as HTMLButtonElement,
  btnMath: document.getElementById("btn-math") as HTMLButtonElement,
  btnModeWysiwyg: document.getElementById("btn-mode-wysiwyg") as HTMLButtonElement,
  btnModeSplit: document.getElementById("btn-mode-split") as HTMLButtonElement,
  btnModeSource: document.getElementById("btn-mode-source") as HTMLButtonElement,
  btnRefresh: document.getElementById("btn-refresh") as HTMLButtonElement,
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
  filesDrawer: document.getElementById("files-drawer") as HTMLElement,
  btnFilesReload: document.getElementById("btn-files-reload") as HTMLButtonElement,
  filesFilterInput: document.getElementById("files-filter-input") as HTMLInputElement,
  filesList: document.getElementById("files-list") as HTMLDivElement,
  outlineSidebar: document.getElementById("outline-sidebar") as HTMLElement,
  outlineList: document.getElementById("outline-list") as HTMLDivElement,
  viewport: document.getElementById("viewport") as HTMLDivElement,
  editorHost: document.getElementById("md-editor-host") as HTMLDivElement,
  bottomSpacer: document.getElementById("md-bottom-spacer") as HTMLDivElement,
  sourceSplitWrap: document.getElementById("source-split-wrap") as HTMLDivElement,
  sourceEditor: document.getElementById("source-editor") as HTMLTextAreaElement,
  splitPreview: document.getElementById("split-preview") as HTMLDivElement,
  stateOverlay: document.getElementById("state-overlay") as HTMLDivElement,
  mathPopover: document.getElementById("math-popover") as HTMLDivElement,
  mathPopTitle: document.getElementById("math-pop-title") as HTMLSpanElement,
  mathPopDelim: document.getElementById("math-pop-delim") as HTMLSpanElement,
  mathPopInput: document.getElementById("math-pop-input") as HTMLTextAreaElement,
  mathPopPreview: document.getElementById("math-pop-preview") as HTMLDivElement,
  mathPopCancel: document.getElementById("math-pop-cancel") as HTMLButtonElement,
  mathPopOk: document.getElementById("math-pop-ok") as HTMLButtonElement,
  statusLeft: document.getElementById("status-left") as HTMLSpanElement,
  statusRight: document.getElementById("status-right") as HTMLSpanElement,
};

// ============================================================================
// Global State
// ============================================================================

let connected = false;
let receivedInitialInput = false;
let pendingIncoming: IncomingOpenPayload | null = null;
let loadedKey: string | null = null;
let lastHostResourceFile: FilePayload | null = null;
let lastUnboundBytes: Uint8Array | null = null;

let currentFileName = "Markdown 文档";
let currentLocalPath: string | null = null;
let currentEol: "crlf" | "lf" = "lf";
let currentHasBom = false;
let baseSha256 = "";

let segments: DocSegment[] = [];
let hasTrailingNewline = false;
let mdParseEnv: Record<string, unknown> = {};
let segIdCounter = 0;

let viewMode: ViewMode = "wysiwyg";
let sourceDraftText = "";
let hasDirtyChanges = false;
let saveInFlight = false;
let saveQueued = false;
let conflictActive = false;
let pollInFlight = false;
let autoSaveTimer: number | null = null;
let splitPreviewTimer: number | null = null;

let isComposing = false;
let activeSegId: string | null = null;
let activeTableCell: HTMLTableCellElement | null = null;
let activeMathEl: HTMLElement | null = null;
let activeMathSegId: string | null = null;

let filesDrawerOpen = false;
let outlineOpen = false;
let fileDrawer: LiveFileDrawerController | null = null;
let workspaceFilesCache: MarkdownFileEntry[] = [];
const imageDataUrlCache = new Map<string, string>();

let searchMatches: HTMLElement[] = [];
let searchIdx = -1;

// ============================================================================
// Utilities
// ============================================================================

function nextSegId(): string {
  segIdCounter += 1;
  return `seg-${segIdCounter}`;
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function escapeAttr(s: string): string {
  return escapeHtml(s).replace(/'/g, "&#39;");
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

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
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
      // fall back to pure-JS SHA-256 in restricted/opaque contexts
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

// ============================================================================
// Strict XSS Sanitizer (DOMParser inert document)
// ============================================================================

const FORBIDDEN_TAGS = new Set([
  "SCRIPT",
  "IFRAME",
  "OBJECT",
  "EMBED",
  "FORM",
  "META",
  "BASE",
  "LINK",
  "STYLE",
  "APPLET",
  "FOREIGNOBJECT",
  "NOSCRIPT",
]);

const URL_ATTRS = new Set(["href", "src", "xlink:href", "action", "formaction"]);
const ALLOWED_LOCAL_IMG_EXT_RE = /\.(?:png|jpe?g|gif|webp|svg|bmp)(?:[?#].*)?$/i;

function isUnsafeUrl(raw: string): boolean {
  const norm = raw.replace(/[\u0000-\u0020]+/g, "").toLowerCase();
  return (
    norm.startsWith("javascript:") ||
    norm.startsWith("vbscript:") ||
    norm.startsWith("data:text/html") ||
    norm.startsWith("data:application/xhtml")
  );
}

function sanitizeHtml(dirtyHtml: string): string {
  const parser = new DOMParser();
  const doc = parser.parseFromString(dirtyHtml, "text/html");

  const walk = (root: Element) => {
    const children = Array.from(root.children);
    for (const child of children) {
      const tag = child.tagName.toUpperCase();
      if (FORBIDDEN_TAGS.has(tag)) {
        child.remove();
        continue;
      }
      for (const attr of Array.from(child.attributes)) {
        const lowerName = attr.name.toLowerCase();
        if (lowerName.startsWith("on") || lowerName === "srcdoc") {
          child.removeAttribute(attr.name);
          continue;
        }
        if (URL_ATTRS.has(lowerName)) {
          if (isUnsafeUrl(attr.value)) {
            child.removeAttribute(attr.name);
            continue;
          }
          // Prevent raw HTML <img src=x> from firing broken network 404s in CSP iframe
          if (tag === "IMG" && lowerName === "src") {
            const val = attr.value.trim();
            if (!val.startsWith("data:image/")) {
              if (!/^(?:https?:|blob:|\/\/)/i.test(val) && ALLOWED_LOCAL_IMG_EXT_RE.test(val)) {
                if (!child.getAttribute("data-md-src")) {
                  child.setAttribute("data-md-src", val);
                  child.classList.add("md-local-img");
                }
              }
              child.removeAttribute("src");
            }
          }
        }
      }
      walk(child);
    }
  };

  walk(doc.body);
  return doc.body.innerHTML;
}

// ============================================================================
// Markdown-it Instance with Offline KaTeX Math, Wikilinks & Local Images
// ============================================================================

function renderKatexSafe(latex: string, displayMode: boolean): string {
  try {
    return katex.renderToString(latex, {
      displayMode,
      throwOnError: false,
      strict: false,
      trust: false,
    });
  } catch {
    return `<span class="katex-error">${escapeHtml(latex)}</span>`;
  }
}

function createMarkdownIt(): MarkdownIt {
  const md = new MarkdownIt({
    html: true,
    linkify: false,
    typographer: false,
    breaks: true,
  });

  // 1. Block Math rule: $$...$$ and \[...\]
  md.block.ruler.before("fence", "math_block", (state, startLine, endLine, silent) => {
    const pos = state.bMarks[startLine] + state.tShift[startLine];
    const max = state.eMarks[startLine];
    if (state.sCount[startLine] - state.blkIndent >= 4) return false;
    if (pos + 2 > max) return false;

    const head = state.src.slice(pos, pos + 2);
    let closeDelim = "";
    if (head === "$$") closeDelim = "$$";
    else if (head === "\\[") closeDelim = "\\]";
    else return false;

    const firstRest = state.src.slice(pos + 2, max);
    const trimmedRest = firstRest.trimEnd();

    // Single-line block math: $$...$$ or \[...\]
    if (trimmedRest.length > closeDelim.length && trimmedRest.endsWith(closeDelim)) {
      if (silent) return true;
      const latex = trimmedRest.slice(0, -closeDelim.length).trim();
      state.line = startLine + 1;
      const token = state.push("math_block", "div", 0);
      token.block = true;
      token.markup = head;
      token.content = latex;
      token.map = [startLine, startLine + 1];
      token.meta = { multiline: false };
      return true;
    }

    // Reject if closing delimiter appears mid-line followed by non-space text (let inline handle)
    if (firstRest.includes(closeDelim) && !trimmedRest.endsWith(closeDelim)) {
      return false;
    }

    // Multi-line block math
    let foundLine = -1;
    let lastLineContent = "";
    for (let nextLine = startLine + 1; nextLine < endLine; nextLine++) {
      const lPos = state.bMarks[nextLine] + state.tShift[nextLine];
      const lMax = state.eMarks[nextLine];
      const lineStr = state.src.slice(lPos, lMax);
      const tLine = lineStr.trimEnd();
      if (tLine.endsWith(closeDelim)) {
        foundLine = nextLine;
        lastLineContent = tLine.slice(0, -closeDelim.length);
        break;
      }
    }

    if (foundLine === -1) return false;
    if (silent) return true;

    const parts: string[] = [];
    if (firstRest.trim()) parts.push(firstRest.trim());
    for (let i = startLine + 1; i < foundLine; i++) {
      parts.push(state.src.slice(state.bMarks[i], state.eMarks[i]));
    }
    if (lastLineContent.trim()) parts.push(lastLineContent.trim());

    state.line = foundLine + 1;
    const token = state.push("math_block", "div", 0);
    token.block = true;
    token.markup = head;
    token.content = parts.join("\n").trim();
    token.map = [startLine, foundLine + 1];
    token.meta = { multiline: true };
    return true;
  });

  // 2. Inline Math rule: $...$, $$...$$, \(...\)
  // Placed after backticks & before escape so `code` is skipped and \(...\) works cleanly,
  // while \$ is NOT matched (starts with \ then $, falls through to escape rule).
  md.inline.ruler.after("backticks", "math_inline", (state, silent) => {
    const src = state.src;
    const pos = state.pos;
    const max = state.posMax;

    // \(...\)
    if (src.charCodeAt(pos) === 0x5c && pos + 1 < max && src.charCodeAt(pos + 1) === 0x28) {
      let i = pos + 2;
      while (i < max - 1) {
        if (src.charCodeAt(i) === 0x5c) {
          if (src.charCodeAt(i + 1) === 0x29) {
            const latex = src.slice(pos + 2, i);
            if (!latex.trim()) return false;
            if (!silent) {
              const token = state.push("math_inline", "span", 0);
              token.markup = "\\(";
              token.content = latex;
            }
            state.pos = i + 2;
            return true;
          }
          i += 2;
          continue;
        }
        i += 1;
      }
      return false;
    }

    if (src.charCodeAt(pos) !== 0x24) return false;

    // Inline $$...$$
    if (pos + 1 < max && src.charCodeAt(pos + 1) === 0x24) {
      let i = pos + 2;
      while (i < max - 1) {
        if (src.charCodeAt(i) === 0x5c) {
          i += 2;
          continue;
        }
        if (src.charCodeAt(i) === 0x24 && src.charCodeAt(i + 1) === 0x24) {
          const latex = src.slice(pos + 2, i);
          if (!latex.trim()) return false;
          if (!silent) {
            const token = state.push("math_inline", "span", 0);
            token.markup = "$$";
            token.content = latex;
          }
          state.pos = i + 2;
          return true;
        }
        i += 1;
      }
      return false;
    }

    // Standard single $...$ (Pandoc/KaTeX boundary rules to reject "$100 and $200")
    if (pos + 1 >= max || /\s/.test(src[pos + 1])) return false;

    let i = pos + 1;
    while (i < max) {
      if (src.charCodeAt(i) === 0x5c) {
        i += 2;
        continue;
      }
      if (src.charCodeAt(i) === 0x24) {
        if (i === pos + 1) return false;
        if (/\s/.test(src[i - 1])) return false;
        if (i + 1 < max && /[0-9]/.test(src[i + 1])) return false;
        if (i + 1 < max && src.charCodeAt(i + 1) === 0x24) return false;
        const latex = src.slice(pos + 1, i);
        if (!silent) {
          const token = state.push("math_inline", "span", 0);
          token.markup = "$";
          token.content = latex;
        }
        state.pos = i + 1;
        return true;
      }
      i += 1;
    }
    return false;
  });

  // 3. Wikilink rule: [[target]] or [[target|alias]]
  md.inline.ruler.after("math_inline", "wikilink", (state, silent) => {
    const src = state.src;
    const pos = state.pos;
    const max = state.posMax;
    if (pos + 4 >= max) return false;
    if (src.charCodeAt(pos) !== 0x5b || src.charCodeAt(pos + 1) !== 0x5b) return false;
    const close = src.indexOf("]]", pos + 2);
    if (close === -1 || close > max - 2 || close === pos + 2) return false;
    const inner = src.slice(pos + 2, close);
    if (inner.includes("[") || inner.includes("]") || inner.includes("\n")) return false;
    if (!silent) {
      const token = state.push("wikilink", "span", 0);
      token.content = inner;
    }
    state.pos = close + 2;
    return true;
  });

  // Renderers
  md.renderer.rules.math_block = (tokens, idx) => {
    const t = tokens[idx];
    const delim = t.markup || "$$";
    const latex = t.content || "";
    const html = renderKatexSafe(latex, true);
    return `<div class="md-math-block" contenteditable="false" data-delim="${escapeAttr(delim)}" data-latex="${escapeAttr(latex)}" title="点击编辑公式">${html}</div>\n`;
  };

  md.renderer.rules.math_inline = (tokens, idx) => {
    const t = tokens[idx];
    const delim = t.markup || "$";
    const latex = t.content || "";
    const html = renderKatexSafe(latex, false);
    return `<span class="md-math-inline" contenteditable="false" data-delim="${escapeAttr(delim)}" data-latex="${escapeAttr(latex)}" title="点击编辑公式">${html}</span>`;
  };

  md.renderer.rules.wikilink = (tokens, idx) => {
    const inner = tokens[idx].content || "";
    return `<span class="md-wikilink" data-wikilink="1">[[${escapeHtml(inner)}]]</span>`;
  };

  md.renderer.rules.image = (tokens, idx, options, env) => {
    const token = tokens[idx];
    const src = token.attrGet("src") || "";
    const title = token.attrGet("title") || "";
    const alt = md.renderer.renderInlineAsText(token.children || [], options, env);
    if (isUnsafeUrl(src)) {
      return `<span>${escapeHtml(alt)}</span>`;
    }
    const isRemoteOrData = /^(?:https?:|data:image\/|blob:|\/\/)/i.test(src);
    if (!isRemoteOrData && src) {
      return `<img class="md-local-img" data-md-src="${escapeAttr(src)}" alt="${escapeAttr(alt)}"${
        title ? ` title="${escapeAttr(title)}"` : ""
      } />`;
    }
    return `<img data-md-src="${escapeAttr(src)}" src="${escapeAttr(src)}" alt="${escapeAttr(alt)}"${
      title ? ` title="${escapeAttr(title)}"` : ""
    } />`;
  };

  return md;
}

const mdParser = createMarkdownIt();

// ============================================================================
// Lossless Line-Range Segmenter & Assembler
// ============================================================================

function parseTableColAligns(raw: string): ColAlign[] {
  const lines = raw.split("\n");
  if (lines.length < 2) return [];
  let delimLine = lines[1].trim();
  if (delimLine.startsWith("|")) delimLine = delimLine.slice(1);
  if (delimLine.endsWith("|")) delimLine = delimLine.slice(0, -1);
  return delimLine.split("|").map((cell) => {
    const t = cell.trim();
    const left = t.startsWith(":");
    const right = t.endsWith(":");
    if (left && right) return "center";
    if (left) return "left";
    if (right) return "right";
    return "none";
  });
}

function parseFenceMeta(raw: string): { fenceChar: "`" | "~"; fenceLen: number; fenceLang: string } {
  const firstLine = raw.split("\n")[0] || "";
  const m = firstLine.match(/^\s*(`{3,}|~{3,})(.*)$/);
  if (m) {
    return {
      fenceChar: m[1][0] === "~" ? "~" : "`",
      fenceLen: m[1].length,
      fenceLang: m[2].trim(),
    };
  }
  return { fenceChar: "`", fenceLen: 3, fenceLang: "" };
}

function isPureHtmlComment(raw: string): boolean {
  return /^(?:<!--[\s\S]*?-->\s*)+$/.test(raw.trim());
}

function detectCalloutType(raw: string): string | null {
  const firstLine = raw.split("\n")[0] || "";
  const m = firstLine.match(/^\s*>\s*\[!(NOTE|TIP|IMPORTANT|WARNING|CAUTION)\]\s*$/i);
  return m ? m[1].toUpperCase() : null;
}

function detectListMeta(raw: string, ordered: boolean): { listOrdered: boolean; listMarker: string; listStart: number } {
  const firstLine = raw.split("\n")[0] || "";
  if (ordered) {
    const m = firstLine.match(/^\s*(\d+)([.)])\s/);
    return {
      listOrdered: true,
      listMarker: m ? m[2] : ".",
      listStart: m ? Math.max(1, parseInt(m[1], 10)) : 1,
    };
  }
  const m = firstLine.match(/^\s*([-*+])\s/);
  return {
    listOrdered: false,
    listMarker: m ? m[1] : "-",
    listStart: 1,
  };
}

function assembleSegments(segs: DocSegment[], trailingNl: boolean): string {
  const active = segs.filter((s) => !(s.ephemeral && s.currentRaw === ""));
  if (active.length === 0) return trailingNl ? "\n" : "";
  return active.map((s) => s.currentRaw).join("\n") + (trailingNl ? "\n" : "");
}

function parseDocumentToSegments(fullNormalizedText: string): {
  segments: DocSegment[];
  hasTrailingNewline: boolean;
  env: Record<string, unknown>;
} {
  if (fullNormalizedText === "") {
    return { segments: [], hasTrailingNewline: false, env: {} };
  }

  const trailingNl = fullNormalizedText.endsWith("\n");
  const bodyNoTrail = trailingNl ? fullNormalizedText.slice(0, -1) : fullNormalizedText;
  const lines = bodyNoTrail.split("\n");

  const result: DocSegment[] = [];
  let cursorLine = 0;

  // 1. Detect YAML Frontmatter strictly at line 0
  if (lines.length >= 2 && /^---\s*$/.test(lines[0])) {
    let closeIdx = -1;
    for (let i = 1; i < Math.min(lines.length, 120); i++) {
      if (/^(?:---|\.\.\.)\s*$/.test(lines[i])) {
        closeIdx = i;
        break;
      }
    }
    if (closeIdx !== -1) {
      const inner = lines.slice(1, closeIdx);
      const looksLikeYaml =
        inner.length === 0 ||
        inner.some((l) => /^\s*[A-Za-z0-9_.-]+\s*:/.test(l));
      if (looksLikeYaml) {
        const rawFm = lines.slice(0, closeIdx + 1).join("\n");
        result.push({
          id: nextSegId(),
          kind: "frontmatter",
          blockType: "frontmatter",
          origRaw: rawFm,
          currentRaw: rawFm,
          dirty: false,
        });
        cursorLine = closeIdx + 1;
      }
    }
  }

  // 2. Parse remaining lines via markdown-it
  const bodyOffset = cursorLine;
  const bodyStr = lines.slice(bodyOffset).join("\n");
  const env: Record<string, unknown> = {};
  const tokens = bodyStr.length > 0 ? mdParser.parse(bodyStr, env) : [];

  for (const tok of tokens) {
    if (tok.level !== 0 || !tok.map) continue;
    let start = tok.map[0] + bodyOffset;
    let end = tok.map[1] + bodyOffset;

    if (start < cursorLine) continue;
    if (end > lines.length) end = lines.length;
    if (end <= start) continue;

    // Trim trailing blank lines off non-fence/non-math blocks so gaps own inter-block whitespace
    if (tok.type !== "fence" && tok.type !== "math_block") {
      while (end > start + 1 && lines[end - 1].trim() === "") {
        end -= 1;
      }
    }

    if (start > cursorLine) {
      const gapRaw = lines.slice(cursorLine, start).join("\n");
      result.push({
        id: nextSegId(),
        kind: "gap",
        blockType: "gap",
        origRaw: gapRaw,
        currentRaw: gapRaw,
        dirty: false,
      });
    }

    const blockRaw = lines.slice(start, end).join("\n");
    let blockType: BlockType = "paragraph";
    const meta: SegmentMeta = {};

    switch (tok.type) {
      case "heading_open":
        blockType = "heading";
        meta.headingLevel = Math.max(1, Math.min(6, parseInt(tok.tag.slice(1), 10) || 1));
        break;
      case "paragraph_open":
        blockType = "paragraph";
        break;
      case "blockquote_open": {
        const callout = detectCalloutType(blockRaw);
        if (callout) {
          blockType = "callout";
          meta.calloutType = callout;
        } else {
          blockType = "blockquote";
        }
        break;
      }
      case "bullet_list_open":
        blockType = "list";
        Object.assign(meta, detectListMeta(blockRaw, false));
        break;
      case "ordered_list_open":
        blockType = "list";
        Object.assign(meta, detectListMeta(blockRaw, true));
        break;
      case "table_open":
        blockType = "table";
        meta.colAligns = parseTableColAligns(blockRaw);
        break;
      case "fence":
        blockType = "code";
        Object.assign(meta, parseFenceMeta(blockRaw));
        break;
      case "code_block":
        blockType = "code";
        meta.fenceChar = "`";
        meta.fenceLen = 3;
        meta.fenceLang = "";
        break;
      case "math_block":
        blockType = "math_block";
        meta.mathDelim = tok.markup === "\\[" ? "\\[" : "$$";
        meta.mathMultiline = Boolean(tok.meta?.multiline);
        break;
      case "hr":
        blockType = "hr";
        break;
      case "html_block":
        blockType = isPureHtmlComment(blockRaw) ? "html_comment" : "html_block";
        break;
      default:
        blockType = "paragraph";
        break;
    }

    result.push({
      id: nextSegId(),
      kind: "block",
      blockType,
      origRaw: blockRaw,
      currentRaw: blockRaw,
      dirty: false,
      meta,
    });
    cursorLine = end;
  }

  // Trailing gap / unparsed lines (e.g., blank lines or link reference definitions at EOF)
  if (cursorLine < lines.length) {
    const tailRaw = lines.slice(cursorLine).join("\n");
    result.push({
      id: nextSegId(),
      kind: "gap",
      blockType: "gap",
      origRaw: tailRaw,
      currentRaw: tailRaw,
      dirty: false,
    });
  }

  // Runtime self-check theorem: zero-edit assembly MUST equal input character-for-character
  const reassembled = assembleSegments(result, trailingNl);
  if (reassembled !== fullNormalizedText) {
    throw new Error(
      `Segmenter lossless invariant violation (orig=${fullNormalizedText.length}, reassembled=${reassembled.length})`
    );
  }

  return { segments: result, hasTrailingNewline: trailingNl, env };
}

// ============================================================================
// Custom Turndown Serializer (Zero Wikilink/Math/Snake-Case Corruption)
// ============================================================================

function createTurndown(opts: { bulletMarker?: string; tableCell?: boolean } = {}): TurndownService {
  const td = new TurndownService({
    headingStyle: "atx",
    hr: "---",
    bulletListMarker: (opts.bulletMarker === "*" || opts.bulletMarker === "+" ? opts.bulletMarker : "-") as "-" | "*" | "+",
    codeBlockStyle: "fenced",
    emDelimiter: "*",
    strongDelimiter: "**",
  });

  // Override overly aggressive default escape (which destroys [[wikilinks]] & snake_case)
  td.escape = (str: string): string => {
    let s = str.replace(/\u00a0/g, " ").replace(/\u200b/g, "");
    // Only escape [text] when followed directly by ( or [ (and never touch [[...]])
    s = s.replace(/(?<!\[)\[([^[\]\n]+)\](?=\(|\[)/g, "\\[$1\\]");
    return s;
  };

  // Preserve [[wikilinks]] verbatim
  td.addRule("wikilink", {
    filter: (node) =>
      node.nodeName === "SPAN" && (node as HTMLElement).classList.contains("md-wikilink"),
    replacement: (_content, node) => {
      return ((node as HTMLElement).textContent || "")
        .replace(/\u00a0/g, " ")
        .replace(/\u200b/g, "");
    },
  });

  // Preserve inline KaTeX math verbatim from data-latex + data-delim
  td.addRule("mathInline", {
    filter: (node) =>
      node.nodeName === "SPAN" && (node as HTMLElement).classList.contains("md-math-inline"),
    replacement: (_content, node) => {
      const elem = node as HTMLElement;
      const latex = elem.dataset.latex ?? "";
      const delim = elem.dataset.delim || "$";
      if (delim === "\\(") return `\\(${latex}\\)`;
      if (delim === "$$") return `$$${latex}$$`;
      return `$${latex}$`;
    },
  });

  // Preserve block KaTeX math
  td.addRule("mathBlock", {
    filter: (node) =>
      node.nodeName === "DIV" && (node as HTMLElement).classList.contains("md-math-block"),
    replacement: (_content, node) => {
      const elem = node as HTMLElement;
      const latex = elem.dataset.latex ?? "";
      const delim = elem.dataset.delim || "$$";
      if (delim === "\\[") return `\n\n\\[\n${latex}\n\\]\n\n`;
      return `\n\n$$\n${latex}\n$$\n\n`;
    },
  });

  // Preserve original relative image src via data-md-src (NEVER write base64 data URLs to .md!)
  td.addRule("markdownImage", {
    filter: "img",
    replacement: (_content, node) => {
      const img = node as HTMLImageElement;
      const rawSrc = img.dataset.mdSrc || img.getAttribute("src") || "";
      if (!rawSrc || rawSrc.startsWith("data:")) return "";
      const alt = (img.getAttribute("alt") || "").replace(/\]/g, "\\]");
      const title = img.getAttribute("title") || "";
      return title
        ? `![${alt}](${rawSrc} "${title.replace(/"/g, '\\"')}")`
        : `![${alt}](${rawSrc})`;
    },
  });

  // Strikethrough
  td.addRule("strikethrough", {
    filter: ["del", "s", "strike"],
    replacement: (content) => `~~${content}~~`,
  });

  // Preserve <br> inside table cells as <br>, and inside paragraphs/quotes as soft newline \n
  if (opts.tableCell) {
    td.addRule("tableBr", {
      filter: "br",
      replacement: () => "<br>",
    });
  } else {
    td.addRule("softBr", {
      filter: "br",
      replacement: () => "\n",
    });
  }

  return td;
}

const defaultTurndown = createTurndown();
const tableCellTurndown = createTurndown({ tableCell: true });

function prepareCloneForTurndown(
  sourceEl: HTMLElement,
  origRaw: string,
  stripTrailingSentinelBr = true
): { clone: HTMLElement; restoreDollarEscapes: (md: string) => string } {
  const clone = sourceEl.cloneNode(true) as HTMLElement;

  // Remove Chrome contenteditable trailing sentinel <br>
  if (stripTrailingSentinelBr) {
    while (clone.lastChild && clone.lastChild.nodeName === "BR") {
      clone.lastChild.remove();
    }
  }

  // Count literal '$' in plain text nodes (excluding math widgets & code)
  const plainTextNodes: Text[] = [];
  let plainDollarCount = 0;
  const walker = document.createTreeWalker(clone, NodeFilter.SHOW_TEXT);
  let cur: Node | null;
  while ((cur = walker.nextNode())) {
    const parentEl = cur.parentElement;
    if (
      parentEl &&
      parentEl.closest(".md-math-inline, .md-math-block, code, pre")
    ) {
      continue;
    }
    const textNode = cur as Text;
    const val = textNode.nodeValue || "";
    const hits = val.match(/\$/g);
    if (hits) {
      plainDollarCount += hits.length;
      plainTextNodes.push(textNode);
    }
  }

  const DOLLAR_PLACEHOLDER = "\uE001OVDOLLAR\uE002";
  const shouldEscapeDollars = origRaw.includes("\\$") || plainDollarCount >= 2;
  if (shouldEscapeDollars && plainTextNodes.length > 0) {
    for (const tn of plainTextNodes) {
      tn.nodeValue = (tn.nodeValue || "").replace(/(?<!\\)\$/g, DOLLAR_PLACEHOLDER);
    }
  }

  return {
    clone,
    restoreDollarEscapes: (md: string) =>
      shouldEscapeDollars ? md.replaceAll(DOLLAR_PLACEHOLDER, "\\$") : md,
  };
}

function serializeInlineEl(sourceEl: HTMLElement, origRaw: string, isTableCell = false): string {
  const { clone, restoreDollarEscapes } = prepareCloneForTurndown(sourceEl, origRaw, true);
  // Wrap clone innerHTML in a clean container so outer <p>/<h1>/<td> doesn't add block syntax
  const wrapper = document.createElement("div");
  while (clone.firstChild) wrapper.appendChild(clone.firstChild);
  const service = isTableCell ? tableCellTurndown : defaultTurndown;
  let out = service.turndown(wrapper);
  out = restoreDollarEscapes(out).replace(/\u00a0/g, " ").replace(/\u200b/g, "");
  return out;
}

function serializeListElement(listEl: HTMLElement, meta: SegmentMeta, origRaw: string, depth = 0): string {
  const ordered = listEl.tagName === "OL";
  const marker = ordered ? meta.listMarker || "." : meta.listMarker || "-";
  const startNum = ordered ? parseInt(listEl.getAttribute("start") || String(meta.listStart || 1), 10) || 1 : 1;
  const indent = "  ".repeat(depth);
  const lines: string[] = [];

  const items = Array.from(listEl.children).filter((c) => c.tagName === "LI") as HTMLLIElement[];
  items.forEach((li, idx) => {
    const prefix = ordered ? `${startNum + idx}${marker} ` : `${marker} `;
    const cb = li.querySelector(":scope > input.md-task-cb") as HTMLInputElement | null;
    const taskTextSpan = li.querySelector(":scope > .md-task-text") as HTMLElement | null;
    const liTextSpan = li.querySelector(":scope > .md-li-text") as HTMLElement | null;

    let itemMd = "";
    if (cb && taskTextSpan) {
      itemMd = serializeInlineEl(taskTextSpan, origRaw, false).replace(/\n+/g, " ").trim();
      lines.push(`${indent}${prefix}[${cb.checked ? "x" : " "}] ${itemMd}`);
    } else if (liTextSpan) {
      itemMd = serializeInlineEl(liTextSpan, origRaw, false).replace(/\n+/g, " ").trim();
      lines.push(`${indent}${prefix}${itemMd}`);
    } else {
      // Clone li without nested ul/ol
      const temp = li.cloneNode(true) as HTMLElement;
      temp.querySelectorAll(":scope > ul, :scope > ol").forEach((n) => n.remove());
      itemMd = serializeInlineEl(temp, origRaw, false).replace(/\n+/g, " ").trim();
      lines.push(`${indent}${prefix}${itemMd}`);
    }

    // Nested sub-lists
    const subLists = Array.from(li.children).filter(
      (c) => c.tagName === "UL" || c.tagName === "OL"
    ) as HTMLElement[];
    for (const sub of subLists) {
      lines.push(serializeListElement(sub, meta, origRaw, depth + 1));
    }
  });

  return lines.join("\n");
}

function escapeTableCellPipes(md: string): string {
  // Escape literal | outside inline code spans and math spans
  let out = "";
  let inCode = false;
  let inMath = false;
  for (let i = 0; i < md.length; i++) {
    const ch = md[i];
    if (ch === "\\" && i + 1 < md.length) {
      out += ch + md[i + 1];
      i += 1;
      continue;
    }
    if (ch === "`" && !inMath) {
      inCode = !inCode;
      out += ch;
      continue;
    }
    if (ch === "$" && !inCode) {
      inMath = !inMath;
      out += ch;
      continue;
    }
    if (ch === "|" && !inCode && !inMath) {
      out += "\\|";
      continue;
    }
    out += ch;
  }
  return out;
}

function serializeTableBlock(tableEl: HTMLTableElement, meta: SegmentMeta, origRaw: string): string {
  const headerRow = tableEl.querySelector("thead tr");
  const bodyRows = Array.from(tableEl.querySelectorAll("tbody tr"));
  if (!headerRow) return origRaw;

  const headerCells = Array.from(headerRow.children) as HTMLElement[];
  const colCount = headerCells.length;
  const aligns: ColAlign[] = [];
  const rawAttr = (tableEl.dataset.colAligns || "").split(",").filter(Boolean) as ColAlign[];
  for (let c = 0; c < colCount; c++) {
    aligns.push(rawAttr[c] || meta.colAligns?.[c] || "none");
  }

  const formatCell = (cell: HTMLElement): string => {
    const raw = serializeInlineEl(cell, origRaw, true)
      .replace(/\r?\n/g, "<br>")
      .trim();
    return escapeTableCellPipes(raw);
  };

  const headTexts = headerCells.map(formatCell);
  const sepTexts = aligns.map((a) => {
    if (a === "center") return ":---:";
    if (a === "left") return ":---";
    if (a === "right") return "---:";
    return "---";
  });

  const rows: string[] = [
    `| ${headTexts.join(" | ")} |`,
    `| ${sepTexts.join(" | ")} |`,
  ];

  for (const tr of bodyRows) {
    const tds = Array.from(tr.children) as HTMLElement[];
    const vals: string[] = [];
    for (let c = 0; c < colCount; c++) {
      vals.push(tds[c] ? formatCell(tds[c]) : "");
    }
    rows.push(`| ${vals.join(" | ")} |`);
  }

  return rows.join("\n");
}

function serializeCodeBlock(blockEl: HTMLElement, meta: SegmentMeta): string {
  const langInput = blockEl.querySelector(".md-code-lang") as HTMLInputElement | null;
  const pre = blockEl.querySelector(".md-code-edit") as HTMLPreElement | null;
  const lang = (langInput?.value || "").trim();
  let code = (pre?.textContent || "").replace(/\r\n/g, "\n");
  // Remove single synthetic trailing newline if pre ends with \n only from contenteditable
  if (code.endsWith("\n") && pre?.dataset.hasTrailingSentinel === "1") {
    code = code.slice(0, -1);
  }
  const fenceChar = meta.fenceChar === "~" ? "~" : "`";
  const re = fenceChar === "`" ? /`+/g : /~+/g;
  let maxRun = 0;
  for (const m of code.matchAll(re)) {
    if (m[0].length > maxRun) maxRun = m[0].length;
  }
  const fenceLen = Math.max(meta.fenceLen || 3, maxRun + 1, 3);
  const fence = fenceChar.repeat(fenceLen);
  return code.length > 0 ? `${fence}${lang}\n${code}\n${fence}` : `${fence}${lang}\n${fence}`;
}

function serializeBlockFromDom(seg: DocSegment, blockEl: HTMLElement): string {
  switch (seg.blockType) {
    case "frontmatter": {
      const ta = blockEl.querySelector(".md-fm-textarea") as HTMLTextAreaElement | null;
      return ta ? ta.value.replace(/\r\n/g, "\n") : seg.currentRaw;
    }
    case "heading": {
      const h = blockEl.querySelector("h1,h2,h3,h4,h5,h6") as HTMLElement | null;
      const lvl = seg.meta?.headingLevel || (h ? parseInt(h.tagName.slice(1), 10) : 1);
      const inlineMd = h ? serializeInlineEl(h, seg.origRaw, false).replace(/\n+/g, " ").trim() : "";
      return `${"#".repeat(Math.max(1, Math.min(6, lvl)))} ${inlineMd}`;
    }
    case "paragraph": {
      const p = blockEl.querySelector("p.md-editable") as HTMLElement | null;
      if (!p) return seg.currentRaw;
      return serializeInlineEl(p, seg.origRaw, false);
    }
    case "blockquote": {
      const bq = blockEl.querySelector("blockquote.md-editable") as HTMLElement | null;
      if (!bq) return seg.currentRaw;
      const { clone, restoreDollarEscapes } = prepareCloneForTurndown(bq, seg.origRaw, true);
      const inner = restoreDollarEscapes(defaultTurndown.turndown(clone))
        .replace(/\u00a0/g, " ")
        .replace(/\u200b/g, "");
      return inner
        .split("\n")
        .map((line) => (line.trim() ? `> ${line}` : ">"))
        .join("\n");
    }
    case "callout": {
      const body = blockEl.querySelector(".md-callout-body") as HTMLElement | null;
      const cType = seg.meta?.calloutType || blockEl.dataset.callout || "NOTE";
      if (!body) return seg.currentRaw;
      const { clone, restoreDollarEscapes } = prepareCloneForTurndown(body, seg.origRaw, true);
      const inner = restoreDollarEscapes(defaultTurndown.turndown(clone))
        .replace(/\u00a0/g, " ")
        .replace(/\u200b/g, "");
      const bodyLines = inner
        .split("\n")
        .map((line) => (line.trim() ? `> ${line}` : ">"));
      return [`> [!${cType}]`, ...bodyLines].join("\n");
    }
    case "list": {
      const listEl = blockEl.querySelector("ul, ol") as HTMLElement | null;
      if (!listEl) return seg.currentRaw;
      return serializeListElement(listEl, seg.meta || {}, seg.origRaw, 0);
    }
    case "table": {
      const tableEl = blockEl.querySelector("table.md-table") as HTMLTableElement | null;
      if (!tableEl) return seg.currentRaw;
      return serializeTableBlock(tableEl, seg.meta || {}, seg.origRaw);
    }
    case "code":
      return serializeCodeBlock(blockEl, seg.meta || {});
    case "math_block": {
      const mEl = blockEl.querySelector(".md-math-block") as HTMLElement | null;
      const latex = (mEl?.dataset.latex ?? "").trim();
      const delim = seg.meta?.mathDelim || (mEl?.dataset.delim === "\\[" ? "\\[" : "$$");
      const multi = Boolean(seg.meta?.mathMultiline) || latex.includes("\n");
      if (delim === "\\[") {
        return multi ? `\\[\n${latex}\n\\]` : `\\[${latex}\\]`;
      }
      return multi ? `$$\n${latex}\n$$` : `$$${latex}$$`;
    }
    case "html_block": {
      const ta = blockEl.querySelector(".md-html-textarea") as HTMLTextAreaElement | null;
      return ta ? ta.value.replace(/\r\n/g, "\n") : seg.currentRaw;
    }
    case "hr":
    case "html_comment":
    case "gap":
    default:
      return seg.currentRaw;
  }
}

// ============================================================================
// Block DOM Rendering
// ============================================================================

const CALLOUT_LABELS: Record<string, { icon: string; label: string }> = {
  NOTE: { icon: "ℹ", label: "NOTE" },
  TIP: { icon: "💡", label: "TIP" },
  IMPORTANT: { icon: "✦", label: "IMPORTANT" },
  WARNING: { icon: "⚠", label: "WARNING" },
  CAUTION: { icon: "⛔", label: "CAUTION" },
};

function enhanceTaskListDom(listRoot: HTMLElement) {
  const allLis = Array.from(listRoot.querySelectorAll("li")) as HTMLLIElement[];
  let anyTask = false;

  for (const li of allLis) {
    // Locate leading text node (either direct child or inside leading <p>)
    const firstChild = li.firstElementChild;
    const container: Node = firstChild && firstChild.tagName === "P" ? firstChild : li;
    const firstNode = container.firstChild;
    if (firstNode && firstNode.nodeType === Node.TEXT_NODE) {
      const txt = firstNode.nodeValue || "";
      const m = txt.match(/^\[([ xX])\]\s/);
      if (m) {
        anyTask = true;
        const checked = m[1].toLowerCase() === "x";
        firstNode.nodeValue = txt.slice(m[0].length);

        const nestedLists = Array.from(li.children).filter(
          (c) => c.tagName === "UL" || c.tagName === "OL"
        );
        const textSpan = document.createElement("span");
        textSpan.className = "md-task-text md-editable";
        textSpan.contentEditable = "true";

        // Move inline nodes (unwrapping single <p>) into textSpan
        while (li.firstChild) {
          const child = li.firstChild;
          if (child.nodeType === Node.ELEMENT_NODE && nestedLists.includes(child as Element)) {
            break;
          }
          if (child === firstChild && firstChild.tagName === "P") {
            while (firstChild.firstChild) textSpan.appendChild(firstChild.firstChild);
            firstChild.remove();
          } else {
            textSpan.appendChild(child);
          }
        }

        const cb = document.createElement("input");
        cb.type = "checkbox";
        cb.className = "md-task-cb";
        cb.checked = checked;
        cb.defaultChecked = checked;
        cb.setAttribute("contenteditable", "false");

        li.classList.add("md-task-item");
        if (checked) li.classList.add("md-task-done");
        li.dataset.checked = checked ? "true" : "false";

        li.insertBefore(textSpan, li.firstChild);
        li.insertBefore(cb, textSpan);
      }
    }
  }

  if (anyTask) {
    listRoot.classList.add("has-tasks");
    // Wrap any non-task sibling <li> in editable spans so checkboxes stay outside contenteditable
    for (const li of allLis) {
      if (li.classList.contains("md-task-item")) continue;
      const nestedLists = Array.from(li.children).filter(
        (c) => c.tagName === "UL" || c.tagName === "OL"
      );
      const span = document.createElement("span");
      span.className = "md-li-text md-editable";
      span.contentEditable = "true";
      while (li.firstChild) {
        const ch = li.firstChild;
        if (ch.nodeType === Node.ELEMENT_NODE && nestedLists.includes(ch as Element)) break;
        span.appendChild(ch);
      }
      li.insertBefore(span, li.firstChild);
    }
  } else {
    listRoot.classList.add("md-editable");
    listRoot.contentEditable = "true";
  }
}

function renderSegmentElement(seg: DocSegment): HTMLElement {
  const wrap = document.createElement("div");
  wrap.className = `md-block md-block-${seg.blockType}`;
  wrap.dataset.segId = seg.id;
  wrap.dataset.blockType = seg.blockType;

  if (seg.blockType === "html_comment") {
    wrap.classList.add("md-block-comment");
    return wrap;
  }

  if (seg.blockType === "frontmatter") {
    const pill = document.createElement("button");
    pill.type = "button";
    pill.className = "md-fm-pill";
    pill.textContent = "YAML Frontmatter ▸";
    pill.setAttribute("aria-expanded", "false");

    const panel = document.createElement("div");
    panel.className = "md-fm-panel hidden";
    const ta = document.createElement("textarea");
    ta.className = "md-fm-textarea";
    ta.spellcheck = false;
    ta.value = seg.currentRaw;
    ta.addEventListener("input", () => {
      seg.currentRaw = ta.value.replace(/\r\n/g, "\n");
      seg.dirty = true;
      markDocumentDirty();
    });
    panel.appendChild(ta);

    pill.addEventListener("click", () => {
      const open = panel.classList.toggle("hidden") === false;
      pill.setAttribute("aria-expanded", String(open));
      pill.textContent = open ? "YAML Frontmatter ▾" : "YAML Frontmatter ▸";
    });

    wrap.append(pill, panel);
    return wrap;
  }

  if (seg.blockType === "heading") {
    const lvl = seg.meta?.headingLevel || 1;
    const rawHtml = mdParser.render(seg.currentRaw, mdParseEnv);
    const safeHtml = sanitizeHtml(rawHtml);
    const tmp = document.createElement("div");
    tmp.innerHTML = safeHtml;
    let h = tmp.querySelector("h1,h2,h3,h4,h5,h6") as HTMLElement | null;
    if (!h) {
      h = document.createElement(`h${lvl}`);
      h.textContent = seg.currentRaw.replace(/^#{1,6}\s*/, "");
    }
    h.classList.add("md-editable");
    h.contentEditable = "true";
    h.dataset.level = String(lvl);
    wrap.appendChild(h);
    return wrap;
  }

  if (seg.blockType === "paragraph") {
    const p = document.createElement("p");
    p.className = "md-editable";
    p.contentEditable = "true";
    p.dataset.placeholder = "输入正文，或输入 # / - / [] / > / ``` 快捷语法…";
    if (seg.currentRaw.trim() !== "") {
      const rawHtml = mdParser.renderInline(seg.currentRaw, mdParseEnv);
      p.innerHTML = sanitizeHtml(rawHtml);
    }
    wrap.appendChild(p);
    return wrap;
  }

  if (seg.blockType === "callout") {
    const cType = seg.meta?.calloutType || "NOTE";
    const cfg = CALLOUT_LABELS[cType] || CALLOUT_LABELS.NOTE;
    wrap.dataset.callout = cType;

    const card = document.createElement("div");
    card.className = `md-callout md-callout-${cType.toLowerCase()}`;

    const head = document.createElement("div");
    head.className = "md-callout-header";
    head.setAttribute("contenteditable", "false");
    head.textContent = `${cfg.icon} ${cfg.label}`;

    const bodyLines = seg.currentRaw
      .split("\n")
      .slice(1)
      .map((l) => l.replace(/^\s*>\s?/, ""));
    const bodyHtml = sanitizeHtml(mdParser.render(bodyLines.join("\n"), mdParseEnv));

    const body = document.createElement("div");
    body.className = "md-callout-body md-editable";
    body.contentEditable = "true";
    body.innerHTML = bodyHtml || "<p></p>";

    card.append(head, body);
    wrap.appendChild(card);
    return wrap;
  }

  if (seg.blockType === "blockquote") {
    const safeHtml = sanitizeHtml(mdParser.render(seg.currentRaw, mdParseEnv));
    const tmp = document.createElement("div");
    tmp.innerHTML = safeHtml;
    const bq = (tmp.querySelector("blockquote") as HTMLElement) || document.createElement("blockquote");
    bq.classList.add("md-editable");
    bq.contentEditable = "true";
    wrap.appendChild(bq);
    return wrap;
  }

  if (seg.blockType === "list") {
    const safeHtml = sanitizeHtml(mdParser.render(seg.currentRaw, mdParseEnv));
    const tmp = document.createElement("div");
    tmp.innerHTML = safeHtml;
    const listEl = (tmp.querySelector("ul, ol") as HTMLElement) || document.createElement("ul");
    if (seg.meta?.listMarker) listEl.dataset.listMarker = seg.meta.listMarker;
    enhanceTaskListDom(listEl);
    wrap.appendChild(listEl);
    return wrap;
  }

  if (seg.blockType === "table") {
    const safeHtml = sanitizeHtml(mdParser.render(seg.currentRaw, mdParseEnv));
    const tmp = document.createElement("div");
    tmp.innerHTML = safeHtml;
    const tableEl = tmp.querySelector("table") as HTMLTableElement | null;

    const tblBar = document.createElement("div");
    tblBar.className = "md-table-toolbar";
    const actions: Array<{ action: string; label: string }> = [
      { action: "add-row", label: "+ 下方加行" },
      { action: "add-col", label: "+ 右侧加列" },
      { action: "del-row", label: "删当前行" },
      { action: "del-col", label: "删当前列" },
    ];
    for (const a of actions) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "md-tbl-btn";
      btn.dataset.action = a.action;
      btn.textContent = a.label;
      // Preserve active table cell focus on mousedown!
      btn.addEventListener("mousedown", (e) => e.preventDefault());
      btn.addEventListener("click", () => handleTableAction(seg, wrap, a.action));
      tblBar.appendChild(btn);
    }

    const scroll = document.createElement("div");
    scroll.className = "md-table-scroll";

    if (tableEl) {
      tableEl.className = "md-table";
      const aligns = seg.meta?.colAligns || parseTableColAligns(seg.currentRaw);
      tableEl.dataset.colAligns = aligns.join(",");
      tableEl.querySelectorAll("tr").forEach((tr) => {
        Array.from(tr.children).forEach((cell, cIdx) => {
          const cellEl = cell as HTMLElement;
          cellEl.contentEditable = "true";
          const a = aligns[cIdx];
          if (a && a !== "none") cellEl.style.textAlign = a;
        });
      });
      scroll.appendChild(tableEl);
    }

    wrap.append(tblBar, scroll);
    return wrap;
  }

  if (seg.blockType === "code") {
    const fm = seg.meta || parseFenceMeta(seg.currentRaw);
    const lines = seg.currentRaw.split("\n");
    let codeBody = seg.currentRaw;
    if (/^\s*(`{3,}|~{3,})/.test(lines[0] || "")) {
      const endTrim = /^\s*(`{3,}|~{3,})\s*$/.test(lines[lines.length - 1] || "")
        ? lines.length - 1
        : lines.length;
      codeBody = lines.slice(1, endTrim).join("\n");
    }

    const card = document.createElement("div");
    card.className = "md-code-card";

    const header = document.createElement("div");
    header.className = "md-code-header";

    const langInput = document.createElement("input");
    langInput.type = "text";
    langInput.className = "md-code-lang";
    langInput.placeholder = "语言";
    langInput.spellcheck = false;
    langInput.value = fm.fenceLang || "";
    langInput.addEventListener("input", () => {
      syncSegmentFromDom(seg, wrap);
    });

    const copyBtn = document.createElement("button");
    copyBtn.type = "button";
    copyBtn.className = "md-code-copy";
    copyBtn.textContent = "复制";
    copyBtn.addEventListener("click", () => {
      void copyTextToClipboard(pre.textContent || "", copyBtn, "复制");
    });

    header.append(langInput, copyBtn);

    const pre = document.createElement("pre");
    pre.className = "md-code-edit";
    pre.contentEditable = "true";
    pre.spellcheck = false;
    pre.textContent = codeBody;

    pre.addEventListener("keydown", (e) => {
      if (e.key === "Tab") {
        e.preventDefault();
        insertTextAtCaret("  ");
        syncSegmentFromDom(seg, wrap);
      } else if (e.key === "Enter" && !isComposing) {
        e.preventDefault();
        insertTextAtCaret("\n");
        syncSegmentFromDom(seg, wrap);
      }
    });
    pre.addEventListener("paste", (e) => {
      e.preventDefault();
      const plain = e.clipboardData?.getData("text/plain") || "";
      insertTextAtCaret(plain.replace(/\r\n/g, "\n"));
      syncSegmentFromDom(seg, wrap);
    });

    card.append(header, pre);
    wrap.appendChild(card);
    return wrap;
  }

  if (seg.blockType === "math_block") {
    const safeHtml = sanitizeHtml(mdParser.render(seg.currentRaw, mdParseEnv));
    wrap.innerHTML = safeHtml;
    return wrap;
  }

  if (seg.blockType === "hr") {
    wrap.innerHTML = "<hr />";
    return wrap;
  }

  if (seg.blockType === "html_block") {
    wrap.classList.add("md-block-html");
    const preview = document.createElement("div");
    preview.className = "md-html-preview";
    preview.innerHTML = sanitizeHtml(seg.currentRaw);

    const editBtn = document.createElement("button");
    editBtn.type = "button";
    editBtn.className = "md-html-edit-btn";
    editBtn.textContent = "编辑 HTML 块";

    let ta: HTMLTextAreaElement | null = null;
    editBtn.addEventListener("click", () => {
      if (!ta) {
        ta = document.createElement("textarea");
        ta.className = "md-html-textarea";
        ta.spellcheck = false;
        ta.value = seg.currentRaw;
        ta.addEventListener("input", () => {
          seg.currentRaw = ta!.value.replace(/\r\n/g, "\n");
          seg.dirty = true;
          preview.innerHTML = sanitizeHtml(seg.currentRaw);
          void hydrateLocalImages(preview);
          markDocumentDirty();
        });
        wrap.appendChild(ta);
        wrap.classList.add("editing");
        editBtn.textContent = "收起 HTML";
        ta.focus();
      } else {
        const isHidden = ta.classList.toggle("hidden");
        wrap.classList.toggle("editing", !isHidden);
        editBtn.textContent = isHidden ? "编辑 HTML 块" : "收起 HTML";
      }
    });

    wrap.append(preview, editBtn);
    return wrap;
  }

  return wrap;
}

function renderAllBlocksToCanvas() {
  el.editorHost.innerHTML = "";
  const frag = document.createDocumentFragment();
  for (const seg of segments) {
    if (seg.kind === "gap") continue;
    frag.appendChild(renderSegmentElement(seg));
  }
  el.editorHost.appendChild(frag);
  rebuildOutline();
  void hydrateLocalImages(el.editorHost);
  if (el.searchInput.value.trim()) {
    runSearch(el.searchInput.value);
  }
}

async function hydrateLocalImages(root: HTMLElement) {
  if (!currentLocalPath) return;
  const mdPath = currentLocalPath;
  const imgs = Array.from(root.querySelectorAll("img[data-md-src]")) as HTMLImageElement[];
  for (const img of imgs) {
    if (img.dataset.mdLoaded === "1") continue;
    const relSrc = img.dataset.mdSrc || "";
    if (!relSrc || /^(?:https?:|data:|blob:|\/\/)/i.test(relSrc)) continue;
    const cacheKey = `${mdPath}|${relSrc}`;
    const cached = imageDataUrlCache.get(cacheKey);
    if (cached) {
      img.src = cached;
      img.dataset.mdLoaded = "1";
      continue;
    }
    try {
      const res = await callToolJson<{ ok: boolean; dataUrl?: string }>("ov_read_markdown_image", {
        mdFilePath: mdPath,
        relSrc,
      });
      if (res.ok && res.dataUrl) {
        imageDataUrlCache.set(cacheKey, res.dataUrl);
        img.src = res.dataUrl;
        img.dataset.mdLoaded = "1";
      }
    } catch {
      // ignore missing/unreadable image silently
    }
  }
}

// ============================================================================
// Caret, Selection, Table Actions & Block Manipulation
// ============================================================================

function insertTextAtCaret(text: string) {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0) return;
  const range = sel.getRangeAt(0);
  range.deleteContents();
  const node = document.createTextNode(text);
  range.insertNode(node);
  range.setStartAfter(node);
  range.setEndAfter(node);
  sel.removeAllRanges();
  sel.addRange(range);
}

function insertBrAtCaret(container: HTMLElement) {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0) return;
  const range = sel.getRangeAt(0);
  range.deleteContents();
  const br = document.createElement("br");
  range.insertNode(br);
  range.setStartAfter(br);
  range.setEndAfter(br);
  // If caret is now at the very end of the cell, add a zero-width placeholder or trailing br so cursor moves down visually
  if (!br.nextSibling) {
    const trailing = document.createTextNode("\u200b");
    range.insertNode(trailing);
    range.setStart(trailing, 1);
    range.setEnd(trailing, 1);
  }
  sel.removeAllRanges();
  sel.addRange(range);
  container.focus();
}

function focusElementAt(target: HTMLElement, atStart = false) {
  target.focus();
  const sel = window.getSelection();
  if (!sel) return;
  const range = document.createRange();
  range.selectNodeContents(target);
  range.collapse(atStart);
  sel.removeAllRanges();
  sel.addRange(range);
}

function getAllEditableTargets(): HTMLElement[] {
  return Array.from(
    el.editorHost.querySelectorAll(
      ".md-editable[contenteditable='true'], .md-code-edit[contenteditable='true']"
    )
  ) as HTMLElement[];
}

function findSegmentById(segId: string | null): DocSegment | undefined {
  if (!segId) return undefined;
  return segments.find((s) => s.id === segId);
}

function findBlockElBySegId(segId: string): HTMLElement | null {
  return el.editorHost.querySelector(`.md-block[data-seg-id="${segId}"]`);
}

function commitEphemeralSegment(seg: DocSegment) {
  if (!seg.ephemeral) return;
  seg.ephemeral = false;
  const idx = segments.findIndex((s) => s.id === seg.id);
  if (idx > 0 && segments[idx - 1].kind === "gap" && segments[idx - 1].ephemeral) {
    segments[idx - 1].ephemeral = false;
  }
}

function syncSegmentFromDom(seg: DocSegment, blockEl: HTMLElement) {
  const nextRaw = serializeBlockFromDom(seg, blockEl);
  if (seg.ephemeral && nextRaw !== "") {
    commitEphemeralSegment(seg);
  }
  if (nextRaw !== seg.currentRaw || seg.dirty) {
    seg.currentRaw = nextRaw;
    seg.dirty = true;
    markDocumentDirty();
    if (seg.blockType === "heading") rebuildOutline();
  }
}

function handleTableAction(seg: DocSegment, blockEl: HTMLElement, action: string) {
  const table = blockEl.querySelector("table.md-table") as HTMLTableElement | null;
  if (!table) return;
  const thead = table.querySelector("thead");
  const tbody = table.querySelector("tbody") || table.appendChild(document.createElement("tbody"));
  const headRow = thead?.querySelector("tr");
  if (!headRow) return;

  const colCount = headRow.children.length;
  const aligns: ColAlign[] = (table.dataset.colAligns || "")
    .split(",")
    .filter(Boolean) as ColAlign[];
  while (aligns.length < colCount) aligns.push("none");

  const cellInside = activeTableCell && table.contains(activeTableCell) ? activeTableCell : null;
  const activeRow = cellInside ? (cellInside.parentElement as HTMLTableRowElement) : null;
  const activeColIdx = cellInside ? cellInside.cellIndex : colCount - 1;

  if (action === "add-row") {
    const newTr = document.createElement("tr");
    for (let c = 0; c < colCount; c++) {
      const td = document.createElement("td");
      td.contentEditable = "true";
      if (aligns[c] && aligns[c] !== "none") td.style.textAlign = aligns[c];
      newTr.appendChild(td);
    }
    if (activeRow && activeRow.parentElement === tbody) {
      activeRow.after(newTr);
    } else if (activeRow && activeRow.parentElement === thead) {
      tbody.prepend(newTr);
    } else {
      tbody.appendChild(newTr);
    }
    const firstTd = newTr.cells[0];
    if (firstTd) {
      activeTableCell = firstTd;
      focusElementAt(firstTd, true);
    }
  } else if (action === "add-col") {
    const insertAt = Math.min(colCount, Math.max(0, activeColIdx + 1));
    aligns.splice(insertAt, 0, "none");
    table.dataset.colAligns = aligns.join(",");
    if (seg.meta) seg.meta.colAligns = [...aligns];

    const newTh = document.createElement("th");
    newTh.contentEditable = "true";
    newTh.textContent = `列${colCount + 1}`;
    const refTh = headRow.children[insertAt] || null;
    headRow.insertBefore(newTh, refTh);

    Array.from(tbody.rows).forEach((tr) => {
      const td = document.createElement("td");
      td.contentEditable = "true";
      const refTd = tr.children[insertAt] || null;
      tr.insertBefore(td, refTd);
    });
    activeTableCell = newTh;
    focusElementAt(newTh, false);
  } else if (action === "del-row") {
    if (activeRow && activeRow.parentElement === tbody) {
      if (tbody.rows.length > 1) {
        const nextFocus =
          (activeRow.nextElementSibling as HTMLTableRowElement | null)?.cells[0] ||
          (activeRow.previousElementSibling as HTMLTableRowElement | null)?.cells[0] ||
          headRow.cells[0];
        activeRow.remove();
        if (nextFocus) {
          activeTableCell = nextFocus;
          focusElementAt(nextFocus, false);
        }
      } else {
        Array.from(activeRow.cells).forEach((c) => (c.textContent = ""));
      }
    }
  } else if (action === "del-col") {
    if (colCount <= 1) return;
    const delIdx = Math.max(0, Math.min(colCount - 1, activeColIdx));
    aligns.splice(delIdx, 1);
    table.dataset.colAligns = aligns.join(",");
    if (seg.meta) seg.meta.colAligns = [...aligns];

    headRow.children[delIdx]?.remove();
    Array.from(tbody.rows).forEach((tr) => tr.children[delIdx]?.remove());
    const fallback = headRow.cells[Math.max(0, delIdx - 1)];
    if (fallback) {
      activeTableCell = fallback;
      focusElementAt(fallback, false);
    }
  }

  syncSegmentFromDom(seg, blockEl);
}

function insertBlockAfter(
  anchorSegId: string | null,
  newBlock: Omit<DocSegment, "id">,
  focusAtStart = false
): { seg: DocSegment; el: HTMLElement } {
  const seg: DocSegment = { id: nextSegId(), ...newBlock };
  const anchorIdx = anchorSegId ? segments.findIndex((s) => s.id === anchorSegId) : segments.length - 1;
  const insertAt = anchorIdx === -1 ? segments.length : anchorIdx + 1;

  // Insert blank-line gap separator if adjacent segment is a non-gap block
  const prevSeg = insertAt > 0 ? segments[insertAt - 1] : null;
  const nextSeg = insertAt < segments.length ? segments[insertAt] : null;

  const toInsert: DocSegment[] = [];
  if (prevSeg && prevSeg.kind !== "gap") {
    toInsert.push({
      id: nextSegId(),
      kind: "gap",
      blockType: "gap",
      origRaw: "",
      currentRaw: "",
      dirty: true,
      ephemeral: Boolean(newBlock.ephemeral),
    });
  }
  toInsert.push(seg);
  if (nextSeg && nextSeg.kind !== "gap") {
    toInsert.push({
      id: nextSegId(),
      kind: "gap",
      blockType: "gap",
      origRaw: "",
      currentRaw: "",
      dirty: true,
    });
  }

  segments.splice(insertAt, 0, ...toInsert);

  const newEl = renderSegmentElement(seg);
  const anchorEl = anchorSegId ? findBlockElBySegId(anchorSegId) : null;
  if (anchorEl) {
    anchorEl.after(newEl);
  } else {
    el.editorHost.appendChild(newEl);
  }

  const focusTarget = newEl.querySelector(
    ".md-editable[contenteditable='true'], td[contenteditable='true'], th[contenteditable='true'], .md-code-edit[contenteditable='true']"
  ) as HTMLElement | null;
  if (focusTarget) {
    focusElementAt(focusTarget, focusAtStart);
  }
  activeSegId = seg.id;

  if (!seg.ephemeral) {
    markDocumentDirty();
  }
  if (seg.blockType === "heading") rebuildOutline();
  return { seg, el: newEl };
}

function replaceBlockInPlace(seg: DocSegment, oldBlockEl: HTMLElement, focusAtStart = false): HTMLElement {
  const newEl = renderSegmentElement(seg);
  oldBlockEl.replaceWith(newEl);
  const focusTarget = newEl.querySelector(
    ".md-editable[contenteditable='true'], td[contenteditable='true'], th[contenteditable='true'], .md-code-edit[contenteditable='true']"
  ) as HTMLElement | null;
  if (focusTarget) {
    focusElementAt(focusTarget, focusAtStart);
  }
  activeSegId = seg.id;
  void hydrateLocalImages(newEl);
  rebuildOutline();
  return newEl;
}

function deleteSegmentBlock(segId: string) {
  const idx = segments.findIndex((s) => s.id === segId);
  if (idx === -1) return;
  const blockEl = findBlockElBySegId(segId);

  // Find previous editable block to focus
  let prevFocus: HTMLElement | null = null;
  if (blockEl) {
    let prev = blockEl.previousElementSibling as HTMLElement | null;
    while (prev) {
      const ed = prev.querySelector(".md-editable[contenteditable='true'], .md-code-edit") as HTMLElement | null;
      if (ed) {
        prevFocus = ed;
        break;
      }
      prev = prev.previousElementSibling as HTMLElement | null;
    }
  }

  // Remove the block plus one adjacent empty gap if present
  if (idx > 0 && segments[idx - 1].kind === "gap" && segments[idx - 1].currentRaw === "") {
    segments.splice(idx - 1, 2);
  } else if (idx + 1 < segments.length && segments[idx + 1].kind === "gap" && segments[idx + 1].currentRaw === "") {
    segments.splice(idx, 2);
  } else {
    segments.splice(idx, 1);
  }

  blockEl?.remove();
  markDocumentDirty();
  rebuildOutline();

  if (prevFocus) {
    focusElementAt(prevFocus, false);
  }
}

function tryTransformParagraphShortcut(seg: DocSegment, blockEl: HTMLElement, pEl: HTMLElement): boolean {
  if (pEl.querySelector(".md-math-inline, img, code")) return false;
  const rawText = (pEl.textContent || "").replace(/\u00a0/g, " ").replace(/\u200b/g, "");

  // Headings: # .. ###### + space
  const hMatch = rawText.match(/^(#{1,6}) (.*)$/);
  if (hMatch) {
    const level = hMatch[1].length;
    const rest = hMatch[2];
    commitEphemeralSegment(seg);
    seg.blockType = "heading";
    seg.meta = { headingLevel: level };
    seg.currentRaw = `${"#".repeat(level)} ${rest}`;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    markDocumentDirty();
    return true;
  }

  // Task list: []  or [ ]  or - [ ]
  const taskMatch = rawText.match(/^(?:[-*+] )?\[([ xX]?)\] (.*)$/);
  if (taskMatch) {
    const checked = taskMatch[1].toLowerCase() === "x";
    const rest = taskMatch[2];
    commitEphemeralSegment(seg);
    seg.blockType = "list";
    seg.meta = { listOrdered: false, listMarker: "-", listStart: 1 };
    seg.currentRaw = `- [${checked ? "x" : " "}] ${rest}`;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    markDocumentDirty();
    return true;
  }

  // Bullet list: - / * / + + space
  const ulMatch = rawText.match(/^([-*+]) (.*)$/);
  if (ulMatch) {
    commitEphemeralSegment(seg);
    seg.blockType = "list";
    seg.meta = { listOrdered: false, listMarker: ulMatch[1], listStart: 1 };
    seg.currentRaw = `${ulMatch[1]} ${ulMatch[2]}`;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    markDocumentDirty();
    return true;
  }

  // Ordered list: 1. + space
  const olMatch = rawText.match(/^(\d+)\. (.*)$/);
  if (olMatch) {
    commitEphemeralSegment(seg);
    seg.blockType = "list";
    seg.meta = { listOrdered: true, listMarker: ".", listStart: parseInt(olMatch[1], 10) || 1 };
    seg.currentRaw = `${olMatch[1]}. ${olMatch[2]}`;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    markDocumentDirty();
    return true;
  }

  // Blockquote: > + space
  const bqMatch = rawText.match(/^> (.*)$/);
  if (bqMatch) {
    commitEphemeralSegment(seg);
    seg.blockType = "blockquote";
    seg.meta = {};
    seg.currentRaw = `> ${bqMatch[1]}`;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    markDocumentDirty();
    return true;
  }

  // Fenced code block: ``` or ```lang + space
  const codeMatch = rawText.match(/^```([a-zA-Z0-9_+-]*) $/);
  if (codeMatch || rawText === "```") {
    const lang = codeMatch ? codeMatch[1] : "";
    commitEphemeralSegment(seg);
    seg.blockType = "code";
    seg.meta = { fenceChar: "`", fenceLen: 3, fenceLang: lang };
    seg.currentRaw = `\`\`\`${lang}\n\n\`\`\``;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, true);
    markDocumentDirty();
    return true;
  }

  // Horizontal rule: ---
  if (rawText === "---" || rawText === "--- ") {
    commitEphemeralSegment(seg);
    seg.blockType = "hr";
    seg.meta = {};
    seg.currentRaw = "---";
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    insertBlockAfter(seg.id, {
      kind: "block",
      blockType: "paragraph",
      origRaw: "",
      currentRaw: "",
      dirty: true,
    });
    markDocumentDirty();
    return true;
  }

  return false;
}

// ============================================================================
// Math Popover (Inline & Block LaTeX Live Editor)
// ============================================================================

function updateMathPopoverPreview() {
  if (!activeMathEl) return;
  const isBlock = activeMathEl.classList.contains("md-math-block");
  const latex = el.mathPopInput.value.trim();
  if (!latex) {
    el.mathPopPreview.innerHTML = `<span style="color:var(--text-secondary);font-size:12px;">输入 LaTeX 公式查看实时预览</span>`;
    return;
  }
  el.mathPopPreview.innerHTML = sanitizeHtml(renderKatexSafe(latex, isBlock));
}

function openMathPopover(mathEl: HTMLElement) {
  const blockEl = mathEl.closest(".md-block") as HTMLElement | null;
  if (!blockEl || !blockEl.dataset.segId) return;

  activeMathEl = mathEl;
  activeMathSegId = blockEl.dataset.segId;

  const isBlock = mathEl.classList.contains("md-math-block");
  const delim = mathEl.dataset.delim || (isBlock ? "$$" : "$");
  el.mathPopTitle.textContent = isBlock ? "编辑块级公式" : "编辑行内公式";
  el.mathPopDelim.textContent =
    delim === "\\[" ? "\\[...\\]" : delim === "\\(" ? "\\(...\\)" : delim === "$$" ? "$$...$$" : "$...$";
  el.mathPopInput.value = mathEl.dataset.latex || "";
  el.mathPopInput.rows = isBlock ? 3 : 2;
  updateMathPopoverPreview();

  el.mathPopover.classList.remove("hidden");

  // Anchor near target math element, clamped inside viewport
  const rect = mathEl.getBoundingClientRect();
  const popRect = el.mathPopover.getBoundingClientRect();
  const margin = 10;
  let top = rect.bottom + 8;
  if (top + popRect.height > window.innerHeight - margin) {
    top = Math.max(margin, rect.top - popRect.height - 8);
  }
  let left = rect.left;
  if (left + popRect.width > window.innerWidth - margin) {
    left = Math.max(margin, window.innerWidth - popRect.width - margin);
  }
  el.mathPopover.style.top = `${Math.round(top)}px`;
  el.mathPopover.style.left = `${Math.round(left)}px`;

  el.mathPopInput.focus();
  el.mathPopInput.select();
}

function closeMathPopover() {
  el.mathPopover.classList.add("hidden");
  activeMathEl = null;
  activeMathSegId = null;
}

function commitMathPopover() {
  if (!activeMathEl || !activeMathSegId) {
    closeMathPopover();
    return;
  }
  const seg = findSegmentById(activeMathSegId);
  const blockEl = findBlockElBySegId(activeMathSegId);
  const newLatex = el.mathPopInput.value.trim();
  const isBlock = activeMathEl.classList.contains("md-math-block");

  if (newLatex) {
    activeMathEl.dataset.latex = newLatex;
    activeMathEl.innerHTML = sanitizeHtml(renderKatexSafe(newLatex, isBlock));
    if (seg && blockEl) {
      syncSegmentFromDom(seg, blockEl);
    }
  }
  closeMathPopover();
}

// ============================================================================
// Delegated WYSIWYG Event Handling
// ============================================================================

el.editorHost.addEventListener("compositionstart", () => {
  isComposing = true;
});

el.editorHost.addEventListener("compositionend", (e) => {
  isComposing = false;
  const target = e.target as HTMLElement | null;
  const blockEl = target?.closest(".md-block") as HTMLElement | null;
  const seg = findSegmentById(blockEl?.dataset.segId || null);
  if (seg && blockEl) {
    if (seg.blockType === "paragraph") {
      const pEl = blockEl.querySelector("p.md-editable") as HTMLElement | null;
      if (pEl && tryTransformParagraphShortcut(seg, blockEl, pEl)) return;
    }
    syncSegmentFromDom(seg, blockEl);
  }
});

el.editorHost.addEventListener("focusin", (e) => {
  const target = e.target as HTMLElement | null;
  const blockEl = target?.closest(".md-block") as HTMLElement | null;
  if (blockEl?.dataset.segId) {
    activeSegId = blockEl.dataset.segId;
  }
  const cell = target?.closest("td, th") as HTMLTableCellElement | null;
  el.editorHost.querySelectorAll(".md-block-table.has-focus").forEach((n) => n.classList.remove("has-focus"));
  if (cell) {
    activeTableCell = cell;
    cell.closest(".md-block-table")?.classList.add("has-focus");
  }
});

el.editorHost.addEventListener("focusout", (e) => {
  const target = e.target as HTMLElement | null;
  const blockEl = target?.closest(".md-block") as HTMLElement | null;
  if (blockEl?.dataset.segId) {
    const seg = findSegmentById(blockEl.dataset.segId);
    if (seg && seg.ephemeral && seg.currentRaw.trim() === "") {
      // Remove unused ephemeral empty paragraph created by clicking bottom spacer
      const idx = segments.findIndex((s) => s.id === seg.id);
      if (idx !== -1) {
        if (idx > 0 && segments[idx - 1].kind === "gap" && segments[idx - 1].ephemeral) {
          segments.splice(idx - 1, 2);
        } else {
          segments.splice(idx, 1);
        }
      }
      blockEl.remove();
    }
  }
});

el.editorHost.addEventListener("click", (e) => {
  const target = e.target as HTMLElement | null;
  const mathEl = target?.closest(".md-math-inline, .md-math-block") as HTMLElement | null;
  if (mathEl) {
    e.preventDefault();
    e.stopPropagation();
    openMathPopover(mathEl);
  }
});

el.editorHost.addEventListener("change", (e) => {
  const target = e.target as HTMLElement | null;
  if (target instanceof HTMLInputElement && target.classList.contains("md-task-cb")) {
    const li = target.closest("li.md-task-item") as HTMLLIElement | null;
    const blockEl = target.closest(".md-block") as HTMLElement | null;
    const seg = findSegmentById(blockEl?.dataset.segId || null);
    if (li) {
      li.classList.toggle("md-task-done", target.checked);
      li.dataset.checked = target.checked ? "true" : "false";
    }
    if (seg && blockEl) {
      syncSegmentFromDom(seg, blockEl);
    }
  }
});

el.editorHost.addEventListener("input", (e) => {
  if (isComposing) return;
  const target = e.target as HTMLElement | null;
  if (!target) return;
  if (target.classList.contains("md-fm-textarea") || target.classList.contains("md-html-textarea")) {
    return;
  }
  const blockEl = target.closest(".md-block") as HTMLElement | null;
  const seg = findSegmentById(blockEl?.dataset.segId || null);
  if (!seg || !blockEl) return;

  if (seg.blockType === "paragraph") {
    const pEl = blockEl.querySelector("p.md-editable") as HTMLElement | null;
    if (pEl && tryTransformParagraphShortcut(seg, blockEl, pEl)) return;
  }

  syncSegmentFromDom(seg, blockEl);
});

el.editorHost.addEventListener("keydown", (e) => {
  if (isComposing) return;
  const target = e.target as HTMLElement | null;
  if (!target) return;

  const blockEl = target.closest(".md-block") as HTMLElement | null;
  const seg = findSegmentById(blockEl?.dataset.segId || null);
  if (!seg || !blockEl) return;

  // Table cell Tab / Shift+Tab / Enter
  const cell = target.closest("td, th") as HTMLTableCellElement | null;
  if (cell && seg.blockType === "table") {
    if (e.key === "Tab") {
      e.preventDefault();
      const table = cell.closest("table") as HTMLTableElement;
      const allCells = Array.from(table.querySelectorAll("th, td")) as HTMLTableCellElement[];
      const idx = allCells.indexOf(cell);
      const nextIdx = idx + (e.shiftKey ? -1 : 1);
      if (nextIdx >= 0 && nextIdx < allCells.length) {
        activeTableCell = allCells[nextIdx];
        focusElementAt(allCells[nextIdx], false);
      } else if (!e.shiftKey && nextIdx >= allCells.length) {
        handleTableAction(seg, blockEl, "add-row");
      }
      return;
    }
    if (e.key === "Enter") {
      e.preventDefault();
      insertBrAtCaret(cell);
      syncSegmentFromDom(seg, blockEl);
      return;
    }
    return;
  }

  // Task list item Enter / Backspace
  if (seg.blockType === "list" && target.classList.contains("md-task-text")) {
    const li = target.closest("li.md-task-item") as HTMLLIElement | null;
    if (e.key === "Enter" && !e.shiftKey && li) {
      e.preventDefault();
      const plain = (target.textContent || "").replace(/\u200b/g, "").trim();
      if (!plain && li.parentElement && li.parentElement.children.length > 1) {
        li.remove();
        syncSegmentFromDom(seg, blockEl);
        insertBlockAfter(seg.id, {
          kind: "block",
          blockType: "paragraph",
          origRaw: "",
          currentRaw: "",
          dirty: true,
        });
        return;
      }
      const newLi = document.createElement("li");
      newLi.className = "md-task-item";
      newLi.dataset.checked = "false";
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.className = "md-task-cb";
      cb.setAttribute("contenteditable", "false");
      const span = document.createElement("span");
      span.className = "md-task-text md-editable";
      span.contentEditable = "true";
      newLi.append(cb, span);
      li.after(newLi);
      focusElementAt(span, true);
      syncSegmentFromDom(seg, blockEl);
      return;
    }
    if (e.key === "Backspace" && li) {
      const sel = window.getSelection();
      const atStart = sel && sel.isCollapsed && sel.anchorOffset === 0;
      const plain = (target.textContent || "").replace(/\u200b/g, "");
      if (atStart && plain === "" && li.parentElement && li.parentElement.children.length > 1) {
        e.preventDefault();
        const prevLi = li.previousElementSibling as HTMLElement | null;
        li.remove();
        syncSegmentFromDom(seg, blockEl);
        const prevText = prevLi?.querySelector(".md-task-text, .md-li-text") as HTMLElement | null;
        if (prevText) focusElementAt(prevText, false);
        return;
      }
    }
  }

  // Heading Enter -> create new paragraph below
  if (seg.blockType === "heading" && e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    syncSegmentFromDom(seg, blockEl);
    insertBlockAfter(
      seg.id,
      {
        kind: "block",
        blockType: "paragraph",
        origRaw: "",
        currentRaw: "",
        dirty: true,
      },
      true
    );
    return;
  }

  // Paragraph Enter -> new paragraph below (or Shift+Enter -> <br>)
  if (seg.blockType === "paragraph" && e.key === "Enter") {
    const pEl = blockEl.querySelector("p.md-editable") as HTMLElement | null;
    if (!pEl) return;
    if (e.shiftKey) {
      e.preventDefault();
      insertBrAtCaret(pEl);
      syncSegmentFromDom(seg, blockEl);
      return;
    }
    e.preventDefault();
    // Split at caret if caret is mid-paragraph
    let tailRaw = "";
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0 && pEl.contains(sel.anchorNode)) {
      const tailRange = document.createRange();
      tailRange.setStart(sel.getRangeAt(0).endContainer, sel.getRangeAt(0).endOffset);
      tailRange.setEnd(pEl, pEl.childNodes.length);
      const frag = tailRange.extractContents();
      const tmpDiv = document.createElement("div");
      tmpDiv.appendChild(frag);
      tailRaw = serializeInlineEl(tmpDiv, "", false).trim();
    }
    syncSegmentFromDom(seg, blockEl);
    insertBlockAfter(
      seg.id,
      {
        kind: "block",
        blockType: "paragraph",
        origRaw: "",
        currentRaw: tailRaw,
        dirty: true,
      },
      true
    );
    return;
  }

  // Empty paragraph/heading Backspace -> remove empty block and focus previous
  if ((seg.blockType === "paragraph" || seg.blockType === "heading") && e.key === "Backspace") {
    const editable = blockEl.querySelector(".md-editable") as HTMLElement | null;
    const text = (editable?.textContent || "").replace(/\u200b/g, "");
    const hasMedia = Boolean(editable?.querySelector(".md-math-inline, img"));
    if (!text && !hasMedia) {
      e.preventDefault();
      if (seg.blockType === "heading") {
        seg.blockType = "paragraph";
        seg.meta = {};
        seg.currentRaw = "";
        seg.dirty = true;
        replaceBlockInPlace(seg, blockEl, true);
        markDocumentDirty();
      } else if (segments.filter((s) => s.kind === "block").length > 1) {
        deleteSegmentBlock(seg.id);
      }
      return;
    }
  }

  // Cross-block ArrowUp / ArrowDown navigation at block start/end
  if ((e.key === "ArrowUp" || e.key === "ArrowDown") && !e.shiftKey && !e.altKey) {
    const editable = target.closest(".md-editable, .md-code-edit") as HTMLElement | null;
    if (!editable) return;
    const sel = window.getSelection();
    if (!sel || !sel.isCollapsed || sel.rangeCount === 0) return;

    const range = sel.getRangeAt(0);
    const caretRect = range.getBoundingClientRect();
    const boxRect = editable.getBoundingClientRect();
    const targets = getAllEditableTargets();
    const idx = targets.indexOf(editable);
    if (idx === -1) return;

    const isEmpty = (editable.textContent || "").replace(/\u200b/g, "") === "";
    if (e.key === "ArrowUp" && (isEmpty || caretRect.top <= boxRect.top + 12)) {
      if (idx > 0) {
        e.preventDefault();
        focusElementAt(targets[idx - 1], false);
      }
    } else if (e.key === "ArrowDown" && (isEmpty || caretRect.bottom >= boxRect.bottom - 12)) {
      if (idx + 1 < targets.length) {
        e.preventDefault();
        focusElementAt(targets[idx + 1], true);
      }
    }
  }
});

// Bottom spacer click: focus last empty paragraph or append ephemeral empty paragraph
el.bottomSpacer.addEventListener("click", () => {
  const blockSegs = segments.filter((s) => s.kind === "block");
  const last = blockSegs[blockSegs.length - 1];
  if (last && last.blockType === "paragraph" && last.currentRaw.trim() === "") {
    const lastEl = findBlockElBySegId(last.id);
    const p = lastEl?.querySelector("p.md-editable") as HTMLElement | null;
    if (p) {
      focusElementAt(p, false);
      return;
    }
  }
  insertBlockAfter(
    last?.id || null,
    {
      kind: "block",
      blockType: "paragraph",
      origRaw: "",
      currentRaw: "",
      dirty: false,
      ephemeral: true,
    },
    true
  );
});

// ============================================================================
// Formatting Toolbar Actions
// ============================================================================

function getActiveBlock(): { seg: DocSegment; blockEl: HTMLElement } | null {
  const seg = findSegmentById(activeSegId);
  if (seg) {
    const bEl = findBlockElBySegId(seg.id);
    if (bEl) return { seg, blockEl: bEl };
  }
  const firstBlock = segments.find((s) => s.kind === "block" && s.blockType !== "html_comment");
  if (firstBlock) {
    const bEl = findBlockElBySegId(firstBlock.id);
    if (bEl) return { seg: firstBlock, blockEl: bEl };
  }
  return null;
}

function applyHeadingFormat(level: 1 | 2 | 3) {
  if (viewMode !== "wysiwyg") setViewMode("wysiwyg");
  const cur = getActiveBlock();
  if (!cur) {
    insertBlockAfter(null, {
      kind: "block",
      blockType: "heading",
      origRaw: "",
      currentRaw: `${"#".repeat(level)} `,
      dirty: true,
      meta: { headingLevel: level },
    });
    return;
  }
  const { seg, blockEl } = cur;
  if (seg.blockType === "heading" && seg.meta?.headingLevel === level) {
    const text = seg.currentRaw.replace(/^#{1,6}\s*/, "");
    seg.blockType = "paragraph";
    seg.meta = {};
    seg.currentRaw = text;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    markDocumentDirty();
  } else if (seg.blockType === "paragraph" || seg.blockType === "heading") {
    const text = seg.currentRaw.replace(/^#{1,6}\s*/, "");
    commitEphemeralSegment(seg);
    seg.blockType = "heading";
    seg.meta = { headingLevel: level };
    seg.currentRaw = `${"#".repeat(level)} ${text}`;
    seg.dirty = true;
    replaceBlockInPlace(seg, blockEl, false);
    markDocumentDirty();
  } else {
    insertBlockAfter(seg.id, {
      kind: "block",
      blockType: "heading",
      origRaw: "",
      currentRaw: `${"#".repeat(level)} 新标题`,
      dirty: true,
      meta: { headingLevel: level },
    });
  }
}

function applyInlineExecCommand(cmd: "bold" | "italic") {
  if (viewMode !== "wysiwyg") return;
  document.execCommand(cmd);
  const cur = getActiveBlock();
  if (cur) syncSegmentFromDom(cur.seg, cur.blockEl);
}

function applyCodeFormat() {
  if (viewMode !== "wysiwyg") setViewMode("wysiwyg");
  const sel = window.getSelection();
  if (sel && sel.rangeCount > 0 && !sel.isCollapsed && el.editorHost.contains(sel.anchorNode)) {
    const range = sel.getRangeAt(0);
    const selectedText = range.toString();
    const codeEl = document.createElement("code");
    codeEl.textContent = selectedText;
    range.deleteContents();
    range.insertNode(codeEl);
    range.setStartAfter(codeEl);
    range.setEndAfter(codeEl);
    sel.removeAllRanges();
    sel.addRange(range);
    const cur = getActiveBlock();
    if (cur) syncSegmentFromDom(cur.seg, cur.blockEl);
    return;
  }
  const cur = getActiveBlock();
  insertBlockAfter(
    cur?.seg.id || null,
    {
      kind: "block",
      blockType: "code",
      origRaw: "",
      currentRaw: "```\n\n```",
      dirty: true,
      meta: { fenceChar: "`", fenceLen: 3, fenceLang: "" },
    },
    true
  );
}

function applyListFormat(isTask: boolean) {
  if (viewMode !== "wysiwyg") setViewMode("wysiwyg");
  const cur = getActiveBlock();
  if (cur && cur.seg.blockType === "paragraph") {
    const text = cur.seg.currentRaw.trim();
    commitEphemeralSegment(cur.seg);
    cur.seg.blockType = "list";
    cur.seg.meta = { listOrdered: false, listMarker: "-", listStart: 1 };
    cur.seg.currentRaw = isTask ? `- [ ] ${text}` : `- ${text}`;
    cur.seg.dirty = true;
    replaceBlockInPlace(cur.seg, cur.blockEl, false);
    markDocumentDirty();
    return;
  }
  insertBlockAfter(
    cur?.seg.id || null,
    {
      kind: "block",
      blockType: "list",
      origRaw: "",
      currentRaw: isTask ? "- [ ] 待办事项" : "- 列表项",
      dirty: true,
      meta: { listOrdered: false, listMarker: "-", listStart: 1 },
    },
    false
  );
}

function insertTableBlock() {
  if (viewMode !== "wysiwyg") setViewMode("wysiwyg");
  const cur = getActiveBlock();
  insertBlockAfter(
    cur?.seg.id || null,
    {
      kind: "block",
      blockType: "table",
      origRaw: "",
      currentRaw: "| 列1 | 列2 | 列3 |\n| :--- | :---: | ---: |\n|  |  |  |",
      dirty: true,
      meta: { colAligns: ["left", "center", "right"] },
    },
    true
  );
}

function insertMathFormula() {
  if (viewMode !== "wysiwyg") setViewMode("wysiwyg");
  const sel = window.getSelection();
  if (sel && sel.rangeCount > 0 && el.editorHost.contains(sel.anchorNode)) {
    const range = sel.getRangeAt(0);
    const seed = range.toString().trim() || "x^2 + y^2 = z^2";
    const span = document.createElement("span");
    span.className = "md-math-inline";
    span.setAttribute("contenteditable", "false");
    span.dataset.delim = "$";
    span.dataset.latex = seed;
    span.title = "点击编辑公式";
    span.innerHTML = sanitizeHtml(renderKatexSafe(seed, false));
    range.deleteContents();
    range.insertNode(span);
    const cur = getActiveBlock();
    if (cur) syncSegmentFromDom(cur.seg, cur.blockEl);
    openMathPopover(span);
    return;
  }
  const cur = getActiveBlock();
  const { el: newEl } = insertBlockAfter(cur?.seg.id || null, {
    kind: "block",
    blockType: "math_block",
    origRaw: "",
    currentRaw: "$$\nE = mc^2\n$$",
    dirty: true,
    meta: { mathDelim: "$$", mathMultiline: true },
  });
  const mEl = newEl.querySelector(".md-math-block") as HTMLElement | null;
  if (mEl) openMathPopover(mEl);
}

// Keep editor focus intact when clicking formatting buttons
el.fmtToolbar.querySelectorAll("button").forEach((btn) => {
  btn.addEventListener("mousedown", (e) => e.preventDefault());
});
el.btnH1.addEventListener("click", () => applyHeadingFormat(1));
el.btnH2.addEventListener("click", () => applyHeadingFormat(2));
el.btnH3.addEventListener("click", () => applyHeadingFormat(3));
el.btnBold.addEventListener("click", () => applyInlineExecCommand("bold"));
el.btnItalic.addEventListener("click", () => applyInlineExecCommand("italic"));
el.btnCode.addEventListener("click", () => applyCodeFormat());
el.btnList.addEventListener("click", () => applyListFormat(false));
el.btnTask.addEventListener("click", () => applyListFormat(true));
el.btnTable.addEventListener("click", () => insertTableBlock());
el.btnMath.addEventListener("click", () => insertMathFormula());

// ============================================================================
// View Mode Switching (直编 | 分栏 | 源码)
// ============================================================================

function getCurrentDocumentText(): string {
  if (viewMode === "wysiwyg") {
    return assembleSegments(segments, hasTrailingNewline);
  }
  return sourceDraftText;
}

function renderSplitPreviewNow() {
  if (viewMode !== "split") return;
  const raw = sourceDraftText;
  const parsed = parseDocumentToSegments(raw);
  const parts: string[] = [];
  for (const s of parsed.segments) {
    if (s.kind === "gap" || s.blockType === "html_comment" || s.blockType === "frontmatter") continue;
    if (s.blockType === "callout") {
      const cType = s.meta?.calloutType || "NOTE";
      const cfg = CALLOUT_LABELS[cType] || CALLOUT_LABELS.NOTE;
      const bodyLines = s.currentRaw.split("\n").slice(1).map((l) => l.replace(/^\s*>\s?/, ""));
      parts.push(
        `<div class="md-callout md-callout-${cType.toLowerCase()}"><div class="md-callout-header">${cfg.icon} ${cfg.label}</div><div>${mdParser.render(bodyLines.join("\n"), parsed.env)}</div></div>`
      );
    } else {
      parts.push(mdParser.render(s.currentRaw, parsed.env));
    }
  }
  el.splitPreview.innerHTML = sanitizeHtml(parts.join("\n"));
  void hydrateLocalImages(el.splitPreview);
}

function setViewMode(nextMode: ViewMode) {
  if (nextMode === viewMode) return;
  closeMathPopover();

  if (viewMode === "wysiwyg") {
    sourceDraftText = assembleSegments(segments, hasTrailingNewline);
    el.sourceEditor.value = sourceDraftText;
  } else if (nextMode === "wysiwyg") {
    // Re-parse sourceDraftText back into lossless segments
    const parsed = parseDocumentToSegments(sourceDraftText);
    segments = parsed.segments;
    hasTrailingNewline = parsed.hasTrailingNewline;
    mdParseEnv = parsed.env;
    renderAllBlocksToCanvas();
  }

  viewMode = nextMode;
  el.btnModeWysiwyg.classList.toggle("active", viewMode === "wysiwyg");
  el.btnModeSplit.classList.toggle("active", viewMode === "split");
  el.btnModeSource.classList.toggle("active", viewMode === "source");

  el.viewport.classList.toggle("hidden", viewMode !== "wysiwyg");
  el.sourceSplitWrap.classList.toggle("hidden", viewMode === "wysiwyg");
  el.splitPreview.classList.toggle("hidden", viewMode !== "split");

  if (viewMode === "split") {
    renderSplitPreviewNow();
  }
}

el.btnModeWysiwyg.addEventListener("click", () => setViewMode("wysiwyg"));
el.btnModeSplit.addEventListener("click", () => setViewMode("split"));
el.btnModeSource.addEventListener("click", () => setViewMode("source"));

el.sourceEditor.addEventListener("input", () => {
  sourceDraftText = el.sourceEditor.value.replace(/\r\n/g, "\n");
  markDocumentDirty();
  if (viewMode === "split") {
    if (splitPreviewTimer) window.clearTimeout(splitPreviewTimer);
    splitPreviewTimer = window.setTimeout(renderSplitPreviewNow, 150);
  }
});

// ============================================================================
// Outline & Search
// ============================================================================

function rebuildOutline() {
  const headings = segments.filter((s) => s.blockType === "heading");
  el.outlineList.innerHTML = "";
  if (headings.length === 0) {
    el.outlineList.innerHTML = `<div class="side-empty">当前文档暂无标题。</div>`;
    return;
  }
  for (const h of headings) {
    const lvl = h.meta?.headingLevel || 1;
    const text = h.currentRaw.replace(/^#{1,6}\s*/, "").trim() || "(空标题)";
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `outline-item lvl-${Math.min(6, lvl)}`;
    btn.textContent = text;
    btn.title = text;
    btn.addEventListener("click", () => {
      if (viewMode !== "wysiwyg") setViewMode("wysiwyg");
      const target = findBlockElBySegId(h.id);
      target?.scrollIntoView({ behavior: "smooth", block: "center" });
    });
    el.outlineList.appendChild(btn);
  }
}

function clearSearch() {
  searchMatches.forEach((m) => m.classList.remove("md-search-hit", "md-search-active"));
  searchMatches = [];
  searchIdx = -1;
  el.searchCount.textContent = "";
}

function jumpSearch(nextIdx: number) {
  if (searchMatches.length === 0) return;
  if (searchIdx >= 0 && searchMatches[searchIdx]) {
    searchMatches[searchIdx].classList.remove("md-search-active");
  }
  searchIdx = ((nextIdx % searchMatches.length) + searchMatches.length) % searchMatches.length;
  const hit = searchMatches[searchIdx];
  hit.classList.add("md-search-active");
  hit.scrollIntoView({ behavior: "smooth", block: "center" });
  el.searchCount.textContent = `${searchIdx + 1}/${searchMatches.length}`;
}

function runSearch(query: string) {
  clearSearch();
  const q = query.trim().toLowerCase();
  if (!q) return;
  const blocks = Array.from(el.editorHost.querySelectorAll(".md-block:not(.md-block-comment)")) as HTMLElement[];
  for (const b of blocks) {
    const text = (b.textContent || "").toLowerCase();
    if (text.includes(q)) {
      b.classList.add("md-search-hit");
      searchMatches.push(b);
    }
  }
  if (searchMatches.length === 0) {
    el.searchCount.textContent = "0/0";
  } else {
    jumpSearch(0);
  }
}

// ============================================================================
// Status Bar, Notice Banner & Clipboard
// ============================================================================

function setSaveStatus(state: "clean" | "dirty" | "saving" | "conflict" | "unbound", text: string) {
  el.saveStatus.dataset.state = state;
  el.saveStatusText.textContent = text;
  if (state === "unbound") {
    el.saveStatus.title = "点击重新自动定位或手动指定本地文件保存路径";
  } else if (currentLocalPath) {
    el.saveStatus.title = `当前已关联：${currentLocalPath}（点击复制完整路径）`;
  } else {
    el.saveStatus.title = text;
  }
}

function updateBottomLeftStatus() {
  const blockCount = segments.filter((s) => s.kind === "block" && s.blockType !== "html_comment").length;
  const eolLabel = currentEol.toUpperCase() + (currentHasBom ? " + BOM" : "");
  const pathPart = currentLocalPath ? currentLocalPath : "正在定位本地文件或点击左上角指定路径";
  el.statusLeft.textContent = `${pathPart} · ${blockCount} 区块 · ${eolLabel}`;
  el.statusLeft.title = currentLocalPath || "";
}

function showNotice(
  message: string,
  actions: Array<{ label: string; primary?: boolean; actionId?: string; onClick: () => void }> = [],
  tone: "warn" | "info" | "success" | "error" = "warn",
  kind = "generic"
) {
  el.noticeBanner.dataset.tone = tone;
  el.noticeBanner.dataset.kind = kind;
  el.noticeText.textContent = message;
  el.noticeActions.innerHTML = "";
  for (const act of actions) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = act.primary ? "notice-btn primary" : "notice-btn";
    if (act.actionId) btn.dataset.action = act.actionId;
    btn.textContent = act.label;
    btn.addEventListener("click", act.onClick);
    el.noticeActions.appendChild(btn);
  }
  el.noticeBanner.classList.remove("hidden");
}

function hideNotice() {
  el.noticeBanner.classList.add("hidden");
  delete el.noticeBanner.dataset.kind;
}

async function copyTextToClipboard(text: string, btn: HTMLButtonElement, restoreLabel: string) {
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
  btn.textContent = ok ? "已复制" : "失败";
  setTimeout(() => {
    btn.textContent = restoreLabel;
  }, 1400);
}

// ============================================================================
// Auto-Save, Optimistic Lock Conflict & External Sync Polling
// ============================================================================

function markDocumentDirty() {
  hasDirtyChanges = true;
  if (conflictActive) {
    setSaveStatus("conflict", "保存冲突（未落盘）");
    return;
  }
  if (!currentLocalPath) {
    setSaveStatus("unbound", "未保存修改 ●（点击定位原文件）");
    return;
  }
  setSaveStatus("dirty", "未保存修改 ●");
  if (autoSaveTimer) window.clearTimeout(autoSaveTimer);
  autoSaveTimer = window.setTimeout(() => {
    autoSaveTimer = null;
    void saveCurrentDocument(false);
  }, 600);
}

async function saveCurrentDocument(forceOverwrite = false) {
  if (autoSaveTimer) {
    window.clearTimeout(autoSaveTimer);
    autoSaveTimer = null;
  }
  if (!currentLocalPath) {
    setSaveStatus("unbound", "未保存修改 ●（点击定位原文件）");
    void retryAutoResolveCurrentMarkdown(true);
    return;
  }
  if (saveInFlight) {
    saveQueued = true;
    return;
  }

  const contentToSave = getCurrentDocumentText();
  const dirtySnapshots = new Map<string, string>();
  if (viewMode === "wysiwyg") {
    for (const s of segments) {
      if (s.dirty) dirtySnapshots.set(s.id, s.currentRaw);
    }
  }

  saveInFlight = true;
  setSaveStatus("saving", "保存中…");

  try {
    const res = await callToolJson<{
      ok: boolean;
      conflict?: boolean;
      sha256?: string;
      mtimeMs?: number;
      sizeBytes?: number;
      diskSha256?: string;
    }>("ov_write_markdown_file", {
      filePath: currentLocalPath,
      content: contentToSave,
      eol: currentEol,
      hasBom: currentHasBom,
      expectedSha256: forceOverwrite ? undefined : baseSha256 || undefined,
      forceOverwrite,
    });

    if (res.conflict || !res.ok) {
      conflictActive = true;
      setSaveStatus("conflict", "保存冲突（已拦截）");
      showConflictBanner();
      return;
    }

    if (res.sha256) baseSha256 = res.sha256;
    conflictActive = false;

    if (viewMode === "wysiwyg") {
      for (const s of segments) {
        const snap = dirtySnapshots.get(s.id);
        if (snap !== undefined && s.currentRaw === snap) {
          s.origRaw = snap;
          s.dirty = false;
        }
      }
    }

    if (getCurrentDocumentText() === contentToSave) {
      hasDirtyChanges = false;
      if (el.noticeBanner.dataset.kind === "conflict") hideNotice();
      setSaveStatus("clean", `已自动保存 ${formatClock(new Date())}`);
    } else {
      hasDirtyChanges = true;
      setSaveStatus("dirty", "未保存修改 ●");
      saveQueued = true;
    }
    updateBottomLeftStatus();
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setSaveStatus("conflict", "保存失败");
    showNotice(`保存失败：${msg}`, [], "error", "save-error");
  } finally {
    saveInFlight = false;
    if (saveQueued && !conflictActive) {
      saveQueued = false;
      void saveCurrentDocument(false);
    }
  }
}

function showConflictBanner() {
  const pathToUse = currentLocalPath;
  showNotice(
    `检测到外部或 AI 已修改磁盘上的「${currentFileName}」，为避免丢失外部改动已拦截写入，请选择处理方式：`,
    [
      {
        label: "加载磁盘最新版",
        actionId: "reload-disk",
        onClick: () => {
          if (pathToUse) {
            conflictActive = false;
            hasDirtyChanges = false;
            hideNotice();
            void openLocalMarkdownFile(pathToUse, { preserveScroll: true });
          }
        },
      },
      {
        label: "用我的当前内容覆盖保存",
        primary: true,
        actionId: "force-overwrite",
        onClick: () => {
          conflictActive = false;
          hideNotice();
          void saveCurrentDocument(true);
        },
      },
    ],
    "warn",
    "conflict"
  );
}

async function pollExternalChanges() {
  if (document.hidden || !connected || !currentLocalPath || saveInFlight || pollInFlight || isComposing) {
    return;
  }
  const targetPath = currentLocalPath;
  pollInFlight = true;
  try {
    const st = await callToolJson<{
      exists: boolean;
      mtimeMs: number;
      sizeBytes: number;
      sha256: string;
    }>("ov_stat_markdown_file", { filePath: targetPath });

    if (!st.exists || !st.sha256 || targetPath !== currentLocalPath) return;
    if (baseSha256 && st.sha256 !== baseSha256) {
      if (!hasDirtyChanges && !saveInFlight && !conflictActive) {
        // Hot-sync cleanly from disk while preserving scrollTop
        const prevScroll = el.viewport.scrollTop;
        const fresh = await callToolJson<{
          filePath: string;
          fileName: string;
          content: string;
          eol: "crlf" | "lf";
          hasBom: boolean;
          sha256: string;
        }>("ov_read_markdown_file", { filePath: targetPath });

        // Re-check dirty flag in case user started typing while reading
        if (hasDirtyChanges || saveInFlight || targetPath !== currentLocalPath) return;

        applyLoadedDocument({
          fileName: fresh.fileName,
          localPath: fresh.filePath,
          content: fresh.content,
          eol: fresh.eol,
          hasBom: fresh.hasBom,
          sha256: fresh.sha256,
        });
        el.viewport.scrollTop = prevScroll;
        setSaveStatus("clean", `已同步外部修改 ${formatClock(new Date())}`);
      } else if (hasDirtyChanges && !conflictActive) {
        conflictActive = true;
        setSaveStatus("conflict", "外部已修改（存在冲突）");
        showConflictBanner();
      }
    }
  } catch {
    // ignore transient poll failures
  } finally {
    pollInFlight = false;
  }
}

window.setInterval(() => {
  void pollExternalChanges();
}, 2500);

// ============================================================================
// Loading, Opening, Disambiguation & Workspace Quick-Picker
// ============================================================================

function showLoading(title: string, subtitle = "") {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card compact">
      <div class="spinner"></div>
      <div class="state-title">${escapeHtml(title)}</div>
      ${subtitle ? `<div class="state-sub">${escapeHtml(subtitle)}</div>` : ""}
    </div>
  `;
}

function hideOverlay() {
  el.stateOverlay.classList.add("hidden");
}

function applyLoadedDocument(doc: {
  fileName: string;
  localPath: string | null;
  content: string;
  eol: "crlf" | "lf";
  hasBom: boolean;
  sha256: string;
}) {
  if (autoSaveTimer) {
    window.clearTimeout(autoSaveTimer);
    autoSaveTimer = null;
  }
  closeMathPopover();
  currentFileName = doc.fileName;
  currentLocalPath = doc.localPath;
  currentEol = doc.eol;
  currentHasBom = doc.hasBom;
  baseSha256 = doc.sha256;
  hasDirtyChanges = false;
  conflictActive = false;

  const normalized = doc.content.replace(/\r\n/g, "\n");
  const parsed = parseDocumentToSegments(normalized);
  segments = parsed.segments;
  hasTrailingNewline = parsed.hasTrailingNewline;
  mdParseEnv = parsed.env;
  sourceDraftText = normalized;
  el.sourceEditor.value = normalized;

  el.fileName.textContent = currentFileName;
  el.fileName.title = currentLocalPath || currentFileName;
  hideOverlay();

  if (viewMode === "wysiwyg") {
    renderAllBlocksToCanvas();
  } else {
    renderAllBlocksToCanvas();
    if (viewMode === "split") renderSplitPreviewNow();
  }

  if (currentLocalPath) {
    lastUnboundBytes = null;
  }
  setSaveStatus(currentLocalPath ? "clean" : "unbound", currentLocalPath ? "已就绪" : "定位中…");
  updateBottomLeftStatus();
  fileDrawer?.renderActiveHighlight();
}

async function openLocalMarkdownFile(filePath: string, opts: { preserveScroll?: boolean } = {}) {
  const prevScroll = opts.preserveScroll ? el.viewport.scrollTop : 0;
  try {
    if (!opts.preserveScroll) showLoading("正在打开 Markdown 文档…", filePath);
    const res = await callToolJson<{
      filePath: string;
      fileName: string;
      content: string;
      eol: "crlf" | "lf";
      hasBom: boolean;
      sha256: string;
    }>("ov_read_markdown_file", { filePath });

    lastHostResourceFile = null;
    loadedKey = `path:${res.filePath.toLowerCase()}`;
    hideNotice();
    applyLoadedDocument({
      fileName: res.fileName,
      localPath: res.filePath,
      content: res.content,
      eol: res.eol,
      hasBom: res.hasBom,
      sha256: res.sha256,
    });
    if (opts.preserveScroll) el.viewport.scrollTop = prevScroll;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    showNotice(`打开失败：${msg}`, [], "error", "open-error");
    if (!currentLocalPath && segments.length === 0) {
      void showWorkspacePicker(`打开失败：${msg}`);
    }
  }
}

async function bindDisambiguatedPath(chosenPath: string) {
  try {
    const res = await callToolJson<{
      filePath: string;
      fileName: string;
      content: string;
      eol: "crlf" | "lf";
      hasBom: boolean;
      sha256: string;
    }>("ov_read_markdown_file", { filePath: chosenPath });

    currentLocalPath = res.filePath;
    currentFileName = res.fileName;
    currentEol = res.eol;
    currentHasBom = res.hasBom;
    baseSha256 = res.sha256;
    lastUnboundBytes = null;
    el.fileName.textContent = currentFileName;
    el.fileName.title = currentLocalPath;
    hideNotice();
    updateBottomLeftStatus();
    fileDrawer?.renderActiveHighlight();
    void hydrateLocalImages(el.editorHost);

    if (hasDirtyChanges) {
      void saveCurrentDocument(false);
    } else {
      setSaveStatus("clean", "已就绪");
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    showNotice(`关联本地路径失败：${msg}`, [], "error");
  }
}

async function resolveAndBindMarkdownInBackground(opts: {
  expectedKey: string;
  displayName: string;
  rawBytes: Uint8Array;
  normalizedText: string;
  resourceUri?: string;
  contentUri?: string;
  showPickerIfUnmatched?: boolean;
}): Promise<boolean> {
  try {
    const [contentSha256, normalizedSha256] = await Promise.all([
      sha256BytesHex(opts.rawBytes),
      sha256TextHex(opts.normalizedText),
    ]);

    const resolved = await callToolJson<{
      exactMatches: MarkdownFileEntry[];
      nameOnlyMatches: MarkdownFileEntry[];
    }>("ov_resolve_markdown_resource", {
      filename: opts.displayName,
      contentSha256,
      normalizedSha256,
      sizeBytes: opts.rawBytes.byteLength,
      resourceUri: opts.resourceUri,
      contentUri: opts.contentUri,
    });

    if (loadedKey !== opts.expectedKey) return false;

    if (resolved.exactMatches.length === 1) {
      await bindDisambiguatedPath(resolved.exactMatches[0].path);
      return true;
    }

    if (resolved.exactMatches.length > 1) {
      setSaveStatus("unbound", "点击选择保存目标");
      showNotice(
        `发现 ${resolved.exactMatches.length} 份内容完全相同的「${opts.displayName}」，为防误写归档副本，请点击确认本次保存目标：`,
        resolved.exactMatches.map((m, idx) => ({
          label: `${m.isArchive ? "[归档] " : ""}${m.path}`,
          primary: idx === 0,
          actionId: `pick-match-${idx}`,
          onClick: () => void bindDisambiguatedPath(m.path),
        })),
        "warn",
        "disambiguate"
      );
      return false;
    }

    setSaveStatus(
      "unbound",
      hasDirtyChanges ? "未保存修改 ●（点击指定路径）" : "未关联本地文件（点击定位）"
    );
    const actions: Array<{ label: string; primary?: boolean; actionId?: string; onClick: () => void }> =
      resolved.nameOnlyMatches.slice(0, 3).map((m, idx) => ({
        label: `关联：${m.path}`,
        actionId: `bind-name-${idx}`,
        onClick: () => void bindDisambiguatedPath(m.path),
      }));
    actions.push({
      label: "选择/粘贴本地文件路径",
      primary: true,
      actionId: "open-picker-bind",
      onClick: () => void showWorkspacePicker("请选择或粘贴当前 Markdown 对应的本地路径："),
    });
    showNotice("未能自动定位到磁盘源文件，点击右侧按钮即可指定路径。", actions, "info", "unbound");
    if (opts.showPickerIfUnmatched && resolved.nameOnlyMatches.length === 0) {
      void showWorkspacePicker("未自动找到对应磁盘文件，请在下方选取或粘贴本地 .md 路径：");
    }
    return false;
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setSaveStatus("unbound", "点击指定保存路径");
    showNotice(
      `自动定位本地路径异常（${msg}），可手动选择或粘贴路径：`,
      [
        {
          label: "选择/粘贴路径",
          primary: true,
          onClick: () => void showWorkspacePicker("请选择或粘贴要编辑的本地 .md 文件路径："),
        },
      ],
      "warn",
      "unbound"
    );
    return false;
  }
}

async function retryAutoResolveCurrentMarkdown(openPickerOnFail = false): Promise<boolean> {
  if (currentLocalPath || segments.length === 0) return Boolean(currentLocalPath);
  const normText = getCurrentDocumentText();
  const rawBytes = lastUnboundBytes || new TextEncoder().encode(normText);
  const key = loadedKey || `mem:${currentFileName}`;
  loadedKey = key;
  setSaveStatus("unbound", "定位中…");
  const ok = await resolveAndBindMarkdownInBackground({
    expectedKey: key,
    displayName: currentFileName,
    rawBytes,
    normalizedText: normText,
    resourceUri: lastHostResourceFile?.resourceUri,
    showPickerIfUnmatched: openPickerOnFail,
  });
  return ok;
}

async function openHostResourceFile(file: FilePayload, opts: { preserveScroll?: boolean } = {}) {
  const uri = (file.resourceUri || "").trim();
  const displayName = (file.name || "document.md").trim();
  const prevScroll = opts.preserveScroll ? el.viewport.scrollTop : 0;

  // Direct file:// URI fast path
  if (/^file:\/\//i.test(uri)) {
    await openLocalMarkdownFile(uri, opts);
    return;
  }

  if (!uri) {
    void showWorkspacePicker();
    return;
  }

  lastHostResourceFile = { name: displayName, resourceUri: uri };
  const expectedKey = `uri:${uri}`;
  loadedKey = expectedKey;
  if (!opts.preserveScroll) {
    showLoading("正在读取 Markdown 文档…", displayName);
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

    const hasBom = rawBytes.length >= 3 && rawBytes[0] === 0xef && rawBytes[1] === 0xbb && rawBytes[2] === 0xbf;
    const rawText = new TextDecoder("utf-8").decode(hasBom ? rawBytes.subarray(3) : rawBytes);
    const eol: "crlf" | "lf" = rawText.includes("\r\n") ? "crlf" : "lf";
    const normalizedText = rawText.replace(/\r\n/g, "\n");
    const contentSha256 = await sha256BytesHex(rawBytes);

    lastUnboundBytes = rawBytes;
    // Render immediately (zero wait!)
    applyLoadedDocument({
      fileName: displayName,
      localPath: null,
      content: normalizedText,
      eol,
      hasBom,
      sha256: contentSha256,
    });
    if (opts.preserveScroll) el.viewport.scrollTop = prevScroll;

    await resolveAndBindMarkdownInBackground({
      expectedKey,
      displayName,
      rawBytes,
      normalizedText,
      resourceUri: uri,
      contentUri,
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showWorkspacePicker(`读取宿主资源失败：${msg}`);
  }
}

async function fetchWorkspaceMarkdownList(query = "", customPath = ""): Promise<MarkdownFileEntry[]> {
  try {
    const res = await callToolJson<{ files: MarkdownFileEntry[] }>("ov_list_markdown_files", {
      query: query || undefined,
      customPath: customPath || undefined,
      limit: 120,
    });
    workspaceFilesCache = res.files || [];
    return workspaceFilesCache;
  } catch {
    return [];
  }
}

function renderFilesDrawerList(filterQuery = "") {
  const q = filterQuery.trim().toLowerCase();
  const filtered = workspaceFilesCache.filter((f) => {
    if (!q) return true;
    return `${f.name}\n${f.relPath}\n${f.path}`.toLowerCase().includes(q);
  });
  el.filesList.innerHTML = "";
  if (filtered.length === 0) {
    el.filesList.innerHTML = `<div class="side-empty">未找到匹配的 Markdown 文件。</div>`;
    return;
  }
  for (const f of filtered) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "file-row-btn";
    if (currentLocalPath && currentLocalPath.toLowerCase() === f.path.toLowerCase()) {
      btn.classList.add("active");
    }
    btn.innerHTML = `
      <div class="file-row-top">
        <span class="file-row-name">${escapeHtml(f.name)}</span>
        <span class="file-row-time">${escapeHtml(formatShortTime(f.mtimeIso))}</span>
      </div>
      <div class="file-row-rel" title="${escapeAttr(f.path)}">${escapeHtml(f.relPath)}</div>
    `;
    btn.addEventListener("click", () => {
      void openLocalMarkdownFile(f.path);
    });
    el.filesList.appendChild(btn);
  }
}

async function showWorkspacePicker(subtitle = "选择当前工作区中的 Markdown 文件，点击即开所见即所得实时直编：") {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card">
      <div class="state-badge">Markdown 实时编辑 · v1.8.1</div>
      <div class="state-title">工作区 Markdown 文件快选</div>
      <div class="state-sub">${escapeHtml(subtitle)}</div>
      <div class="picker-search-row">
        <input id="picker-filter-input" type="search" placeholder="搜索文件名或相对路径…" />
        <button id="picker-reload-btn" type="button" class="btn-secondary">刷新列表</button>
      </div>
      <div id="picker-file-list" class="picker-list">
        <div class="side-empty">正在扫描工作区 Markdown 文件…</div>
      </div>
      <div class="picker-section">
        <div class="picker-label">或粘贴本地 .md 文件 / 目录路径</div>
        <div class="picker-search-row">
          <input id="picker-path-input" type="text" placeholder="例如 D:\\Docs\\README.md 或 /path/to/notes" />
          <button id="picker-open-path-btn" type="button" class="btn-primary">打开</button>
        </div>
      </div>
      <div class="picker-section">
        <div id="picker-dropzone" class="picker-dropzone">拖入本地 .md / .markdown 文件到此预览（或点击选取）</div>
        <input id="picker-file-input" type="file" accept=".md,.markdown,text/markdown" class="hidden" />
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

  const paintList = (files: MarkdownFileEntry[], q = "") => {
    const query = q.trim().toLowerCase();
    const shown = files.filter((f) =>
      !query ? true : `${f.name}\n${f.relPath}\n${f.path}`.toLowerCase().includes(query)
    );
    listEl.innerHTML = "";
    if (shown.length === 0) {
      listEl.innerHTML = `<div class="side-empty">未找到匹配的 .md / .markdown 文件，可在下方粘贴路径或拖入文件。</div>`;
      return;
    }
    for (const f of shown) {
      const item = document.createElement("button");
      item.type = "button";
      item.className = "picker-item";
      item.dataset.filePath = f.path;
      item.innerHTML = `
        <div class="picker-item-head">
          <span class="picker-item-name">${escapeHtml(f.name)}</span>
          <span class="picker-item-tag">${escapeHtml(formatBytes(f.sizeBytes))}</span>
          ${f.isArchive ? `<span class="picker-item-tag">归档</span>` : ""}
          <span class="picker-item-time">${escapeHtml(formatShortTime(f.mtimeIso))}</span>
        </div>
        <div class="picker-item-rel">${escapeHtml(f.relPath)}</div>
        <div class="picker-item-full">${escapeHtml(f.path)}</div>
      `;
      item.addEventListener("click", () => {
        void openLocalMarkdownFile(f.path);
      });
      listEl.appendChild(item);
    }
  };

  const loadList = async (customDir = "") => {
    const files = await fetchWorkspaceMarkdownList("", customDir);
    paintList(files, filterInput.value);
  };

  filterInput.addEventListener("input", () => paintList(workspaceFilesCache, filterInput.value));
  reloadBtn.addEventListener("click", () => void loadList());

  const handleManualPath = async () => {
    const val = pathInput.value.trim();
    if (!val) return;
    if (/\.(md|markdown)["']?$/i.test(val)) {
      await openLocalMarkdownFile(val);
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
    applyLoadedDocument({
      fileName: f.name,
      localPath: null,
      content: normalizedText,
      eol,
      hasBom,
      sha256: sha,
    });
    await resolveAndBindMarkdownInBackground({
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
// UI Controls & Global Keyboard Shortcuts
// ============================================================================

// Files drawer is mounted cleanly via createLiveFileDrawer below

el.btnOutline.addEventListener("click", () => {
  outlineOpen = !outlineOpen;
  el.btnOutline.classList.toggle("active", outlineOpen);
  el.outlineSidebar.classList.toggle("hidden", !outlineOpen);
  if (outlineOpen) rebuildOutline();
});

el.saveStatus.addEventListener("click", () => {
  if (!currentLocalPath) {
    if (segments.length > 0) {
      void retryAutoResolveCurrentMarkdown(true);
    } else {
      void showWorkspacePicker();
    }
    return;
  }
  const prevText = el.saveStatusText.textContent || "已就绪";
  void (async () => {
    try {
      await navigator.clipboard.writeText(currentLocalPath!);
    } catch {
      const ta = document.createElement("textarea");
      ta.value = currentLocalPath!;
      ta.style.position = "fixed";
      ta.style.opacity = "0";
      document.body.appendChild(ta);
      ta.select();
      try {
        document.execCommand("copy");
      } catch {
        // ignore
      }
      ta.remove();
    }
    el.saveStatusText.textContent = "已复制路径";
    window.setTimeout(() => {
      if (el.saveStatusText.textContent === "已复制路径") {
        el.saveStatusText.textContent = prevText;
      }
    }, 1200);
  })();
});

el.btnRefresh.addEventListener("click", () => {
  void refreshFromDisk();
});

async function refreshFromDisk() {
  void fileDrawer?.refreshIfOpen();
  if (!currentLocalPath) {
    if (lastHostResourceFile?.resourceUri) {
      if (hasDirtyChanges) {
        showNotice(
          "当前有未保存的编辑，是否放弃未保存修改并重新读取最新内容？",
          [
            {
              label: "放弃并刷新",
              primary: true,
              onClick: () => {
                hideNotice();
                void openHostResourceFile(lastHostResourceFile!, { preserveScroll: true });
              },
            },
          ],
          "warn",
          "confirm-refresh"
        );
        return;
      }
      await openHostResourceFile(lastHostResourceFile, { preserveScroll: true });
      if (currentLocalPath) {
        setSaveStatus("clean", `已刷新 ${formatClock(new Date())}`);
      }
      return;
    }
    if (segments.length > 0) {
      const bound = await retryAutoResolveCurrentMarkdown(false);
      if (bound && currentLocalPath && !hasDirtyChanges) {
        await openLocalMarkdownFile(currentLocalPath, { preserveScroll: true });
        setSaveStatus("clean", `已刷新 ${formatClock(new Date())}`);
      }
      return;
    }
    void showWorkspacePicker();
    return;
  }
  if (hasDirtyChanges) {
    showNotice(
      "当前有未保存的本地编辑，是否放弃未保存修改并重新读取磁盘最新版？",
      [
        {
          label: "放弃并刷新",
          primary: true,
          onClick: () => {
            hideNotice();
            void openLocalMarkdownFile(currentLocalPath!, { preserveScroll: true });
          },
        },
      ],
      "warn",
      "confirm-refresh"
    );
    return;
  }
  await openLocalMarkdownFile(currentLocalPath, { preserveScroll: true });
  setSaveStatus("clean", `已刷新 ${formatClock(new Date())}`);
}

el.noticeClose.addEventListener("click", hideNotice);

// Search events
let searchOpen = false;
let searchTimer: number | null = null;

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
    clearSearch();
    el.searchInput.blur();
  }
}

el.btnSearchToggle.addEventListener("click", () => {
  setSearchOpen(!searchOpen, !searchOpen);
});
el.btnSearchClose.addEventListener("click", () => {
  setSearchOpen(false);
});
el.searchInput.addEventListener("input", () => {
  if (searchTimer) window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => runSearch(el.searchInput.value), 160);
});
el.searchInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    if (searchMatches.length === 0) runSearch(el.searchInput.value);
    else jumpSearch(searchIdx + (e.shiftKey ? -1 : 1));
  } else if (e.key === "Escape") {
    setSearchOpen(false);
  }
});
el.btnSearchPrev.addEventListener("click", () => jumpSearch(searchIdx - 1));
el.btnSearchNext.addEventListener("click", () => jumpSearch(searchIdx + 1));

// Math popover events
el.mathPopInput.addEventListener("input", updateMathPopoverPreview);
el.mathPopInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    commitMathPopover();
  } else if (e.key === "Escape") {
    e.preventDefault();
    closeMathPopover();
  }
});
el.mathPopOk.addEventListener("click", commitMathPopover);
el.mathPopCancel.addEventListener("click", closeMathPopover);

document.addEventListener("mousedown", (e) => {
  if (el.mathPopover.classList.contains("hidden")) return;
  const target = e.target as Node | null;
  if (!target) return;
  if (el.mathPopover.contains(target)) return;
  if (activeMathEl && activeMathEl.contains(target)) return;
  closeMathPopover();
});

// Global shortcuts: Ctrl+S, Ctrl+F, F5/Ctrl+R
window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "s") {
    e.preventDefault();
    void saveCurrentDocument(false);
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
  { name: "OfficeMarkdownEditor", version: "1.8.1" },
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
  category: "md",
  categoryLabel: "MD",
  containerEl: el.mainArea,
  toggleBtnEl: el.btnFiles,
  getCurrentPath: () => currentLocalPath,
  callTool: callToolJson,
  onSelectSameCategory: async (entry) => {
    if (hasDirtyChanges && currentLocalPath && !conflictActive) {
      await saveCurrentDocument(false);
    }
    await openLocalMarkdownFile(entry.path);
  },
  onOpenOtherInSidePane: openUriInSidePane,
  onNotify: (msg, tone) => showNotice(msg, [], tone || "info"),
});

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

function extractIncoming(obj: unknown): IncomingOpenPayload | null {
  if (!obj || typeof obj !== "object") return null;
  const rec = obj as Record<string, unknown>;
  const filePath = typeof rec.filePath === "string" && rec.filePath.trim() ? rec.filePath.trim() : null;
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
    void openLocalMarkdownFile(payload.filePath);
    return;
  }
  if (payload.file?.resourceUri) {
    const key = `uri:${payload.file.resourceUri}`;
    if (loadedKey === key) return;
    void openHostResourceFile(payload.file);
    return;
  }
  // Empty {} payload (e.g. aux_pane '+' entrypoint)
  if (segments.length === 0 && !currentLocalPath) {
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
      // Wait briefly in case host sends tool-input right after connect, else open picker
      window.setTimeout(() => {
        if (!receivedInitialInput && segments.length === 0 && !currentLocalPath) {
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

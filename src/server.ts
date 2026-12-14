import crypto from "node:crypto";
import { execFile, spawn } from "node:child_process";
import fs from "node:fs";
import { createRequire } from "node:module";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";

const nodeDynamicRequire = createRequire(import.meta.url);
import JSZip from "jszip";
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListResourcesRequestSchema,
  ListToolsRequestSchema,
  ReadResourceRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";

const execFileAsync = promisify(execFile);

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const UI_DIR = path.resolve(__dirname, "..", "ui");

function getArgValue(flag: string): string | undefined {
  const idx = process.argv.indexOf(flag);
  if (idx !== -1 && idx + 1 < process.argv.length) return process.argv[idx + 1];
  const prefix = `${flag}=`;
  const hit = process.argv.find((a) => a.startsWith(prefix));
  return hit ? hit.slice(prefix.length) : undefined;
}

// Resolve cache dir portably across platforms:
// 1. OFFICE_VIEWER_CACHE_DIR env var -> 2. --data-dir (${PLUGIN_DATA}/cache) -> 3. OS temp dir
const PLUGIN_DATA_ARG = getArgValue("--data-dir");
const ENV_CACHE_DIR = process.env.OFFICE_VIEWER_CACHE_DIR?.trim();
const DEFAULT_CACHE_DIR = ENV_CACHE_DIR
  ? cleanUserPath(ENV_CACHE_DIR)
  : PLUGIN_DATA_ARG
  ? path.join(PLUGIN_DATA_ARG, "cache")
  : path.join(os.tmpdir(), "antigravity-office-viewer-cache");

const TMP_DIR = path.join(DEFAULT_CACHE_DIR, "_tmp");

const MIME_MCP_APP = "text/html;profile=mcp-app";
const DOCX_UI_URI = "ui://office-viewer/docx-viewer.html";
const XLSX_UI_URI = "ui://office-viewer/xlsx-viewer.html";
const PPT_UI_URI = "ui://office-viewer/ppt-viewer.html";
const MD_UI_URI = "ui://office-viewer/md-viewer.html";
const HTML_UI_URI = "ui://office-viewer/html-viewer.html";

const ALLOWED_OFFICE_EXTS = new Set([".docx", ".doc", ".xlsx", ".xlsm", ".xls", ".pptx", ".ppt"]);
const ALLOWED_MD_EXTS = new Set([".md", ".markdown"]);
const ALLOWED_HTML_EXTS = new Set([".html", ".htm"]);
const ALLOWED_MD_IMG_EXTS = new Set([".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg", ".bmp"]);
const ALLOWED_HTML_ASSET_EXTS = new Set([
  ".png",
  ".jpg",
  ".jpeg",
  ".gif",
  ".webp",
  ".svg",
  ".bmp",
  ".ico",
  ".avif",
  ".woff",
  ".woff2",
  ".ttf",
  ".otf",
]);
const ALLOWED_OPEN_EXTS = new Set([
  ".docx",
  ".doc",
  ".xlsx",
  ".xlsm",
  ".xls",
  ".pptx",
  ".ppt",
  ".pdf",
  ".md",
  ".markdown",
  ".html",
  ".htm",
]);
const MAX_CHUNK_BYTES = 512 * 1024; // 512 KiB raw (~683 KiB base64), safely under 1 MiB RPC cap
const MAX_MD_IMG_BYTES = 8 * 1024 * 1024; // 8 MiB max local image embed
const MAX_HTML_CSS_BYTES = 2 * 1024 * 1024; // 2 MiB max local stylesheet inline
const MAX_HTML_ASSET_BYTES = 6 * 1024 * 1024; // 6 MiB max per local HTML asset
const MAX_HTML_BUNDLE_BYTES = 18 * 1024 * 1024; // 18 MiB total inline asset budget per HTML load

const MD_ALLOW_DOT_DIRS = new Set([".claude", ".agents", ".github"]);

const SKIP_DIR_NAMES = new Set([
  "node_modules",
  ".git",
  ".svn",
  ".hg",
  "$recycle.bin",
  "system volume information",
  "windows",
  "program files",
  "program files (x86)",
  "programdata",
  "perflogs",
  "recovery",
  "msocache",
  "config.msi",
  "npm-cache",
  "office-viewer-build",
  "office-viewer-cache",
  "__pycache__",
  ".venv",
  "venv",
  "dist",
  ".next",
  "anaconda3",
  "miniconda3",
  "appdata",
  "ms-playwright",
  "ms-playwright-mcp",
  "library",
  "applications",
  "system",
  "proc",
  "sys",
  "dev",
  "run",
  "snap",
]);

const PLUGIN_SELF_ROOT = path.resolve(__dirname, "..");

function isPluginOrInternalCwd(dirPath: string): boolean {
  const norm = path.resolve(dirPath).replace(/\\/g, "/").toLowerCase();
  const selfNorm = PLUGIN_SELF_ROOT.replace(/\\/g, "/").toLowerCase();
  if (norm === selfNorm || norm.startsWith(selfNorm + "/")) return true;
  if (norm.includes("/.gemini/config/plugins/")) return true;
  if (norm.includes("/appdata/local/programs/antigravity")) return true;
  return false;
}

function ensureCacheDirs() {
  fs.mkdirSync(DEFAULT_CACHE_DIR, { recursive: true });
  fs.mkdirSync(TMP_DIR, { recursive: true });
}

function normalizeDriveLetterCase(p: string): string {
  if (process.platform === "win32" && /^[a-z]:[\\/]/.test(p)) {
    return p[0].toUpperCase() + p.slice(1);
  }
  return p;
}

function decodeUriPathCandidate(rawUri: string): string | null {
  const trimmed = rawUri.trim();
  if (!trimmed) return null;
  if (/^file:\/\//i.test(trimmed)) {
    try {
      return normalizeDriveLetterCase(fileURLToPath(trimmed));
    } catch {
      try {
        let rest = decodeURIComponent(trimmed.replace(/^file:\/\/(?:localhost)?/i, ""));
        if (/^\/[A-Za-z]:[\\/]/.test(rest)) rest = rest.slice(1);
        return normalizeDriveLetterCase(path.normalize(rest));
      } catch {
        return null;
      }
    }
  }
  if (/^[a-z][a-z0-9+.-]*:\/\//i.test(trimmed)) {
    try {
      const u = new URL(trimmed);
      for (const key of ["path", "file", "filePath", "uri"]) {
        const qv = u.searchParams.get(key);
        if (qv) {
          const nested = decodeUriPathCandidate(qv);
          if (nested) return nested;
          if (/^[A-Za-z]:[\\/]/.test(qv) || qv.startsWith("/")) {
            return path.normalize(qv);
          }
        }
      }
      let p = decodeURIComponent(u.pathname || "");
      if (/^\/[A-Za-z]:[\\/]/.test(p)) {
        return path.normalize(p.slice(1));
      }
      if (process.platform !== "win32" && p.startsWith("/") && p.length > 1) {
        return path.normalize(p);
      }
    } catch {
      return null;
    }
  }
  return null;
}

function tryExtractLocalPathFromUri(rawUri: string | undefined, allowed: Set<string>): string | null {
  if (!rawUri || !rawUri.trim()) return null;
  const candidate = decodeUriPathCandidate(rawUri);
  if (!candidate) return null;
  try {
    const ext = path.extname(candidate).toLowerCase();
    if (!allowed.has(ext)) return null;
    if (fs.existsSync(candidate) && fs.statSync(candidate).isFile()) {
      return path.resolve(candidate);
    }
  } catch {
    return null;
  }
  return null;
}

function cleanUserPath(raw: string): string {
  let s = raw.trim();
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
    s = s.slice(1, -1).trim();
  }
  if (/^file:\/\//i.test(s)) {
    const decoded = decodeUriPathCandidate(s);
    if (decoded) return decoded;
  }
  return path.normalize(s);
}

function assertAllowedExt(filePath: string, allowed: Set<string>) {
  const ext = path.extname(filePath).toLowerCase();
  if (!allowed.has(ext)) {
    throw new Error(`Unsupported file extension "${ext}". Allowed: ${[...allowed].join(", ")}`);
  }
}

function asciiSlug(name: string): string {
  const stem = path.basename(name, path.extname(name));
  const cleaned = stem.replace(/[^A-Za-z0-9_-]+/g, "_").replace(/^_+|_+$/g, "");
  return (cleaned || "document").slice(0, 48);
}

function runPowerShell(psScript: string, extraEnv: Record<string, string>, timeoutMs = 150_000): Promise<string> {
  const encoded = Buffer.from(psScript, "utf16le").toString("base64");
  return execFileAsync(
    "powershell.exe",
    ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-OutputFormat", "Text", "-EncodedCommand", encoded],
    {
      env: { ...process.env, ...extraEnv },
      timeout: timeoutMs,
      windowsHide: true,
      maxBuffer: 8 * 1024 * 1024,
    }
  )
    .then((res) => res.stdout || "")
    .catch((execErr: unknown) => {
      const e = execErr as { stdout?: string; stderr?: string; message?: string };
      const out = (e.stdout || "").trim();
      const errLine = out.split(/\r?\n/).find((l) => l.startsWith("ERR:"));
      throw new Error(errLine ? errLine.slice(4).trim() : e.message || "Office COM execution failed");
    });
}

interface LocatedFile {
  path: string;
  name: string;
  dir: string;
  shortDir: string;
  sizeBytes: number;
  mtimeMs: number;
  mtimeIso: string;
}

interface LocateOptions {
  filename: string;
  customPath?: string;
  scope?: "auto" | "all";
  minSizeBytes?: number;
}

interface LocateResult {
  matches: LocatedFile[];
  hiddenSmallCount: number;
  scopeUsed: "custom" | "workspace" | "pinned" | "all";
  pinnedDir: string | null;
  activeWorkspaceRoots: string[];
  searchedRoots: string[];
}

function getPrefsPath(): string {
  ensureCacheDirs();
  return path.join(DEFAULT_CACHE_DIR, "_prefs.json");
}

function loadPinnedDir(): string | null {
  try {
    const p = getPrefsPath();
    if (!fs.existsSync(p)) return null;
    const raw = JSON.parse(fs.readFileSync(p, "utf8")) as { pinnedDir?: string };
    if (raw.pinnedDir && typeof raw.pinnedDir === "string") {
      const cleaned = cleanUserPath(raw.pinnedDir);
      if (fs.existsSync(cleaned) && fs.statSync(cleaned).isDirectory()) {
        return cleaned;
      }
    }
  } catch {
    // ignore corrupt prefs
  }
  return null;
}

function savePinnedDir(rawDir: string | null): string | null {
  const p = getPrefsPath();
  if (!rawDir || !rawDir.trim()) {
    try {
      fs.writeFileSync(p, JSON.stringify({ pinnedDir: null }, null, 2), "utf8");
    } catch {
      // ignore
    }
    return null;
  }
  const cleaned = cleanUserPath(rawDir);
  if (!fs.existsSync(cleaned)) {
    throw new Error(`Directory does not exist: ${cleaned}`);
  }
  const st = fs.statSync(cleaned);
  const resolved = st.isFile() ? path.dirname(cleaned) : cleaned;
  fs.writeFileSync(p, JSON.stringify({ pinnedDir: resolved }, null, 2), "utf8");
  return resolved;
}

function makeShortDir(dirPath: string): string {
  const parts = dirPath.split(/[\\/]+/).filter(Boolean);
  if (parts.length <= 3) return dirPath;
  return `…${path.sep}${parts.slice(-3).join(path.sep)}`;
}

let cachedHostDbRoots: { ts: number; dirs: string[] } = { ts: 0, dirs: [] };

function findAntigravitySummariesDb(): string | null {
  if (process.env.OFFICE_VIEWER_DISABLE_HOST_DB === "1") return null;
  const candidates: string[] = [];
  if (PLUGIN_DATA_ARG && PLUGIN_DATA_ARG.trim()) {
    candidates.push(path.resolve(PLUGIN_DATA_ARG, "..", "..", "conversation_summaries.db"));
  }
  candidates.push(path.join(os.homedir(), ".gemini", "antigravity", "conversation_summaries.db"));
  for (const c of candidates) {
    try {
      if (fs.existsSync(c) && fs.statSync(c).isFile()) return c;
    } catch {
      // ignore
    }
  }
  return null;
}

function discoverAntigravityWorkspaceRoots(): string[] {
  const now = Date.now();
  if (now - cachedHostDbRoots.ts < 1500) {
    return cachedHostDbRoots.dirs;
  }
  const dbPath = findAntigravitySummariesDb();
  if (!dbPath) {
    cachedHostDbRoots = { ts: now, dirs: [] };
    return [];
  }

  const dirs: string[] = [];
  const seen = new Set<string>();
  const addFileUri = (uri: string) => {
    const local = decodeUriPathCandidate(uri);
    if (!local) return;
    const resolved = path.resolve(local);
    const key = resolved.toLowerCase();
    if (seen.has(key)) return;
    try {
      if (fs.existsSync(resolved) && fs.statSync(resolved).isDirectory()) {
        seen.add(key);
        dirs.push(resolved);
      }
    } catch {
      // ignore inaccessible workspace root
    }
  };

  let sqliteSucceeded = false;
  if (process.env.OFFICE_VIEWER_FORCE_DB_FALLBACK !== "1") {
    try {
      const sqliteMod = nodeDynamicRequire("node:" + "sqlite") as {
        DatabaseSync?: new (
          location: string,
          options?: { open?: boolean; readOnly?: boolean }
        ) => {
          prepare: (sql: string) => { all: () => Array<{ workspace_uris?: string }> };
          close: () => void;
        };
      };
      if (sqliteMod?.DatabaseSync) {
        const db = new sqliteMod.DatabaseSync(dbPath, { open: true, readOnly: true });
        try {
          const rows = db
            .prepare(
              "SELECT workspace_uris FROM conversation_summaries WHERE length(workspace_uris) > 2 ORDER BY last_modified_time DESC LIMIT 45"
            )
            .all();
          for (const row of rows) {
            if (!row?.workspace_uris) continue;
            try {
              const parsed = JSON.parse(row.workspace_uris);
              if (Array.isArray(parsed)) {
                for (const u of parsed) {
                  if (typeof u === "string") addFileUri(u);
                }
              }
            } catch {
              // ignore malformed row
            }
            if (dirs.length >= 18) break;
          }
          sqliteSucceeded = true;
        } finally {
          try {
            db.close();
          } catch {
            // ignore
          }
        }
      }
    } catch {
      // Node 20 without node:sqlite or transient busy DB: fall through to zero-dep buffer scan
    }
  }

  if (!sqliteSucceeded) {
    for (const fileToScan of [`${dbPath}-wal`, dbPath]) {
      try {
        if (!fs.existsSync(fileToScan)) continue;
        const st = fs.statSync(fileToScan);
        if (!st.isFile() || st.size <= 0 || st.size > 128 * 1024 * 1024) continue;
        const rawText = fs.readFileSync(fileToScan).toString("latin1");
        const wsRe = /\["(file:\/\/\/[^"\],\s]+)"/g;
        const hits: string[] = [];
        let m: RegExpExecArray | null;
        while ((m = wsRe.exec(rawText)) !== null) {
          hits.push(m[1]);
        }
        for (let i = hits.length - 1; i >= 0 && dirs.length < 24; i--) {
          addFileUri(hits[i]);
        }
      } catch {
        // ignore fallback read error
      }
    }
  }

  cachedHostDbRoots = { ts: now, dirs };
  return dirs;
}

function isCompactProjectParentDir(parentDir: string, maxChildDirs = 40): boolean {
  try {
    const entries = fs.readdirSync(parentDir, { withFileTypes: true });
    let dirCount = 0;
    for (const e of entries) {
      if (!e.isSymbolicLink() && e.isDirectory()) {
        dirCount++;
        if (dirCount > maxChildDirs) return false;
      }
    }
    return dirCount > 0;
  } catch {
    return false;
  }
}

function expandWorkspaceWithSiblingParents(
  wsRoots: string[],
  wsDepth = 7,
  parentDepth = 4
): { dir: string; maxDepth: number }[] {
  const out: { dir: string; maxDepth: number }[] = [];
  const homeLower = path.resolve(os.homedir()).toLowerCase();
  for (const r of wsRoots) {
    out.push({ dir: r, maxDepth: wsDepth });
  }
  for (const r of wsRoots.slice(0, 6)) {
    const parent = path.dirname(r);
    if (!parent || parent === r || path.dirname(parent) === parent) continue;
    const parentLower = path.resolve(parent).toLowerCase();
    const baseNameLower = path.basename(parent).toLowerCase();
    if (parentLower === homeLower || baseNameLower === "users" || baseNameLower === "home") continue;
    if (!isCompactProjectParentDir(parent, 40)) continue;
    out.push({ dir: parent, maxDepth: parentDepth });
  }
  return out;
}

async function getActiveWorkspaceRoots(): Promise<string[]> {
  const merged: string[] = [];
  const seen = new Set<string>();
  const pushDir = (d: string) => {
    const resolved = path.resolve(d);
    const key = resolved.toLowerCase();
    if (seen.has(key)) return;
    seen.add(key);
    merged.push(resolved);
  };

  try {
    const caps = server.getClientCapabilities();
    if (caps?.roots) {
      const res = await Promise.race([
        server.listRoots(),
        new Promise<null>((resolve) => setTimeout(() => resolve(null), 600)),
      ]);
      if (res && Array.isArray(res.roots)) {
        for (const r of res.roots) {
          if (!r?.uri || !r.uri.startsWith("file://")) continue;
          const local = decodeUriPathCandidate(r.uri);
          if (local && fs.existsSync(local) && fs.statSync(local).isDirectory()) {
            pushDir(local);
          }
        }
      }
    }
  } catch {
    // ignore MCP listRoots error
  }

  for (const d of discoverAntigravityWorkspaceRoots()) {
    pushDir(d);
  }
  return merged;
}

function scanRootsForFilename(
  roots: { dir: string; maxDepth: number }[],
  targetName: string,
  maxMatches = 40,
  budgetMs = 2500
): { matches: LocatedFile[]; searchedRoots: string[] } {
  const matches: LocatedFile[] = [];
  const seen = new Set<string>();
  const searchedRoots: string[] = [];

  const pushIfValid = (fullPath: string) => {
    const key = fullPath.toLowerCase();
    if (seen.has(key)) return;
    try {
      const base = path.basename(fullPath);
      if (base.startsWith("~$")) return;
      const st = fs.statSync(fullPath);
      if (!st.isFile()) return;
      const ext = path.extname(fullPath).toLowerCase();
      if (!ALLOWED_OFFICE_EXTS.has(ext)) return;
      seen.add(key);
      const dir = path.dirname(fullPath);
      matches.push({
        path: fullPath,
        name: base,
        dir,
        shortDir: makeShortDir(dir),
        sizeBytes: st.size,
        mtimeMs: st.mtimeMs,
        mtimeIso: new Date(st.mtimeMs).toISOString(),
      });
    } catch {
      // ignore inaccessible
    }
  };

  const deadline = Date.now() + budgetMs;
  const queue: { dir: string; depth: number; maxDepth: number }[] = [];
  for (const root of roots) {
    if (!fs.existsSync(root.dir)) continue;
    searchedRoots.push(root.dir);
    queue.push({ dir: root.dir, depth: 0, maxDepth: root.maxDepth });
  }

  let qIdx = 0;
  while (qIdx < queue.length && Date.now() <= deadline && matches.length < maxMatches) {
    const cur = queue[qIdx++];
    let entries: fs.Dirent[];
    try {
      entries = fs.readdirSync(cur.dir, { withFileTypes: true });
    } catch {
      continue;
    }
    for (const entry of entries) {
      if (Date.now() > deadline || matches.length >= maxMatches) break;
      if (entry.isSymbolicLink()) continue;
      const lower = entry.name.toLowerCase();
      if (entry.isFile()) {
        if (entry.name.startsWith("~$")) continue;
        if (!targetName || lower === targetName) {
          pushIfValid(path.join(cur.dir, entry.name));
        }
      } else if (entry.isDirectory() && cur.depth < cur.maxDepth) {
        if (SKIP_DIR_NAMES.has(lower) || lower.startsWith(".")) continue;
        queue.push({ dir: path.join(cur.dir, entry.name), depth: cur.depth + 1, maxDepth: cur.maxDepth });
      }
    }
  }

  matches.sort((a, b) => {
    const aArch = isArchiveOrBackupPath(a.path);
    const bArch = isArchiveOrBackupPath(b.path);
    if (aArch !== bArch) return aArch ? 1 : -1;
    return b.mtimeMs - a.mtimeMs;
  });
  return { matches, searchedRoots };
}

const recentOpenedDirs = new Set<string>();

function rememberRecentDir(fileOrDir: string) {
  try {
    const cleaned = cleanUserPath(fileOrDir);
    if (!fs.existsSync(cleaned)) return;
    const st = fs.statSync(cleaned);
    const dir = st.isFile() ? path.dirname(cleaned) : cleaned;
    // Also remember parent directory ( up to 1 level above drive root ) so sibling folders (Folder A -> Folder B) are discovered live!
    recentOpenedDirs.add(path.resolve(dir));
    const parent = path.dirname(dir);
    if (parent && parent !== dir && path.dirname(parent) !== parent) {
      recentOpenedDirs.add(path.resolve(parent));
    }
    while (recentOpenedDirs.size > 24) {
      const first = recentOpenedDirs.values().next().value;
      if (!first) break;
      recentOpenedDirs.delete(first);
    }
  } catch {
    // ignore
  }
}

function getBroadSearchRoots(): { dir: string; maxDepth: number }[] {
  const home = os.homedir();
  const candidates: { dir: string; maxDepth: number }[] = [];
  for (const d of recentOpenedDirs) {
    candidates.push({ dir: d, maxDepth: 4 });
  }
  const envRoots = process.env.OFFICE_VIEWER_SEARCH_ROOTS;
  if (envRoots && envRoots.trim()) {
    for (const rawRoot of envRoots.split(path.delimiter)) {
      const cleaned = cleanUserPath(rawRoot);
      if (cleaned) candidates.push({ dir: cleaned, maxDepth: 6 });
    }
  }
  candidates.push(
    { dir: path.join(home, "Desktop"), maxDepth: 4 },
    { dir: path.join(home, "Documents"), maxDepth: 4 },
    { dir: path.join(home, "Downloads"), maxDepth: 3 },
    { dir: path.join(home, "OneDrive"), maxDepth: 3 }
  );
  const roots: { dir: string; maxDepth: number }[] = [];
  const seenRoots = new Set<string>();
  for (const c of candidates) {
    const resolved = path.resolve(c.dir);
    const key = resolved.toLowerCase();
    if (seenRoots.has(key)) continue;
    if (fs.existsSync(resolved)) {
      seenRoots.add(key);
      roots.push({ dir: resolved, maxDepth: c.maxDepth });
    }
  }
  return roots;
}

function getSafeLocalDriveShallowRoots(): { dir: string; maxDepth: number }[] {
  const topDirs: { dir: string; mtimeMs: number; childCount: number }[] = [];
  const pushNonSymlinkSubdirs = (baseRoot: string, extraSkip: Set<string>) => {
    let entries: fs.Dirent[];
    try {
      entries = fs.readdirSync(baseRoot, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      if (entry.isSymbolicLink() || !entry.isDirectory()) continue;
      const lower = entry.name.toLowerCase();
      if (lower.startsWith(".") || SKIP_DIR_NAMES.has(lower) || extraSkip.has(lower)) continue;
      const full = path.join(baseRoot, entry.name);
      try {
        const st = fs.statSync(full);
        let childCount = 0;
        try {
          childCount = fs.readdirSync(full).length;
        } catch {
          childCount = 9999;
        }
        topDirs.push({ dir: full, mtimeMs: st.mtimeMs, childCount });
      } catch {
        // ignore inaccessible top-level directory
      }
    }
  };

  if (process.platform === "win32") {
    const winRootSkip = new Set(["users", "inetpub", "intel", "amd", "nvidia", "temp", "tmp"]);
    for (let code = 67; code <= 90; code++) {
      const driveRoot = `${String.fromCharCode(code)}:\\`;
      try {
        if (!fs.existsSync(driveRoot)) continue;
      } catch {
        continue;
      }
      pushNonSymlinkSubdirs(driveRoot, winRootSkip);
    }
  } else {
    pushNonSymlinkSubdirs(os.homedir(), new Set(["onedrive"]));
  }

  // Prioritize normal project folders (<= 250 top entries) ordered by mtime, deferring massive dump directories to the tail
  topDirs.sort((a, b) => {
    const aHuge = a.childCount > 250 ? 1 : 0;
    const bHuge = b.childCount > 250 ? 1 : 0;
    if (aHuge !== bHuge) return aHuge - bHuge;
    return b.mtimeMs - a.mtimeMs;
  });
  return topDirs.slice(0, 250).map((d) => ({ dir: d.dir, maxDepth: 6 }));
}

function applySizeFilter(
  rawMatches: LocatedFile[],
  minSizeBytes?: number
): { matches: LocatedFile[]; hiddenSmallCount: number } {
  if (!minSizeBytes || minSizeBytes <= 0) {
    return { matches: rawMatches.slice(0, 24), hiddenSmallCount: 0 };
  }
  const large = rawMatches.filter((m) => m.sizeBytes >= minSizeBytes);
  const smallCount = rawMatches.length - large.length;
  if (large.length > 0) {
    return { matches: large.slice(0, 24), hiddenSmallCount: smallCount };
  }
  // If no file meets minSizeBytes, return all rather than hiding everything
  return { matches: rawMatches.slice(0, 24), hiddenSmallCount: 0 };
}

async function locateFilesAsync(opts: LocateOptions): Promise<LocateResult> {
  const targetName = path.basename((opts.filename || "").trim()).toLowerCase();
  const pinnedDir = loadPinnedDir();
  const activeWorkspaceRoots = await getActiveWorkspaceRoots();

  // Case 1: explicit customPath provided by user
  if (opts.customPath && opts.customPath.trim()) {
    const cleaned = cleanUserPath(opts.customPath);
    if (fs.existsSync(cleaned)) {
      const st = fs.statSync(cleaned);
      if (st.isFile()) {
        const ext = path.extname(cleaned).toLowerCase();
        const matches: LocatedFile[] = [];
        if (ALLOWED_OFFICE_EXTS.has(ext) && !path.basename(cleaned).startsWith("~$")) {
          const dir = path.dirname(cleaned);
          matches.push({
            path: cleaned,
            name: path.basename(cleaned),
            dir,
            shortDir: makeShortDir(dir),
            sizeBytes: st.size,
            mtimeMs: st.mtimeMs,
            mtimeIso: new Date(st.mtimeMs).toISOString(),
          });
        }
        return {
          matches,
          hiddenSmallCount: 0,
          scopeUsed: "custom",
          pinnedDir,
          activeWorkspaceRoots,
          searchedRoots: [cleaned],
        };
      }
      if (st.isDirectory()) {
        const scan = scanRootsForFilename([{ dir: cleaned, maxDepth: 6 }], targetName);
        const filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
        return {
          ...filtered,
          scopeUsed: "custom",
          pinnedDir,
          activeWorkspaceRoots,
          searchedRoots: scan.searchedRoots,
        };
      }
    }
    return {
      matches: [],
      hiddenSmallCount: 0,
      scopeUsed: "custom",
      pinnedDir,
      activeWorkspaceRoots,
      searchedRoots: [cleaned],
    };
  }

  // Case 2: Tier 1 — Active MCP/Antigravity workspace roots (+ sibling parents) + recently opened directories
  if (opts.scope !== "all" && (activeWorkspaceRoots.length > 0 || recentOpenedDirs.size > 0)) {
    const tier1 = dedupeRootList([
      ...expandWorkspaceWithSiblingParents(activeWorkspaceRoots, 6, 4),
      ...[...recentOpenedDirs].map((dir) => ({ dir, maxDepth: 5 })),
    ]);
    const scan = scanRootsForFilename(tier1, targetName);
    const filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
    if (filtered.matches.length > 0) {
      rememberRecentDir(filtered.matches[0].path);
      return {
        ...filtered,
        scopeUsed: "workspace",
        pinnedDir,
        activeWorkspaceRoots,
        searchedRoots: scan.searchedRoots,
      };
    }
  }

  // Case 3: Tier 2 — User's pinned project directory
  if (opts.scope !== "all" && pinnedDir) {
    const scan = scanRootsForFilename([{ dir: pinnedDir, maxDepth: 6 }], targetName);
    const filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
    if (filtered.matches.length > 0) {
      return {
        ...filtered,
        scopeUsed: "pinned",
        pinnedDir,
        activeWorkspaceRoots,
        searchedRoots: scan.searchedRoots,
      };
    }
  }

  // Case 4: Tier 3 — Broad fallback search (+ local drive shallow fallback if still empty)
  const broadRoots = getBroadSearchRoots();
  let scan = scanRootsForFilename(broadRoots, targetName);
  let filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
  if (filtered.matches.length === 0 && targetName) {
    const driveScan = scanRootsForFilename(dedupeRootList(getSafeLocalDriveShallowRoots()), targetName, 24, 1600);
    if (driveScan.matches.length > 0) {
      scan = {
        matches: driveScan.matches,
        searchedRoots: [...scan.searchedRoots, ...driveScan.searchedRoots],
      };
      filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
    }
  }
  if (filtered.matches.length === 1) {
    rememberRecentDir(filtered.matches[0].path);
  }
  return {
    ...filtered,
    scopeUsed: "all",
    pinnedDir,
    activeWorkspaceRoots,
    searchedRoots: scan.searchedRoots,
  };
}

function pruneOldCache() {
  try {
    ensureCacheDirs();
    const now = Date.now();
    const maxAgeMs = 7 * 24 * 3600 * 1000;

    // Prune cached PDFs & converted DOCX files
    const cachedFiles = fs
      .readdirSync(DEFAULT_CACHE_DIR, { withFileTypes: true })
      .filter((e) => e.isFile() && /\.(pdf|docx)$/i.test(e.name))
      .map((e) => {
        const full = path.join(DEFAULT_CACHE_DIR, e.name);
        const st = fs.statSync(full);
        return { full, mtimeMs: st.mtimeMs };
      })
      .sort((a, b) => b.mtimeMs - a.mtimeMs);

    cachedFiles.forEach((f, idx) => {
      if (idx >= 60 || now - f.mtimeMs > maxAgeMs) {
        try {
          fs.unlinkSync(f.full);
        } catch {
          // ignore
        }
      }
    });

    // Prune cached PPT slide folders (keep latest 25 or < 7 days)
    const pptDirs = fs
      .readdirSync(DEFAULT_CACHE_DIR, { withFileTypes: true })
      .filter((e) => e.isDirectory() && e.name.startsWith("ppt_"))
      .map((e) => {
        const full = path.join(DEFAULT_CACHE_DIR, e.name);
        const st = fs.statSync(full);
        return { full, mtimeMs: st.mtimeMs };
      })
      .sort((a, b) => b.mtimeMs - a.mtimeMs);

    pptDirs.forEach((d, idx) => {
      if (idx >= 25 || now - d.mtimeMs > maxAgeMs) {
        try {
          fs.rmSync(d.full, { recursive: true, force: true });
        } catch {
          // ignore
        }
      }
    });

    // Clean old temp staging files (> 2 hours)
    for (const e of fs.readdirSync(TMP_DIR, { withFileTypes: true })) {
      if (!e.isFile()) continue;
      const full = path.join(TMP_DIR, e.name);
      try {
        const st = fs.statSync(full);
        if (now - st.mtimeMs > 2 * 3600 * 1000) fs.unlinkSync(full);
      } catch {
        // ignore
      }
    }
  } catch {
    // ignore pruning errors
  }
}

// Serial queues for headless LibreOffice, Windows Word COM, and PowerPoint COM conversions
let libreOfficeQueue: Promise<unknown> = Promise.resolve();
let wordComQueue: Promise<unknown> = Promise.resolve();
const wordComInFlight = new Map<string, Promise<string>>();
let pptComQueue: Promise<unknown> = Promise.resolve();
const pptSlidesInFlight = new Map<string, Promise<PptManifest>>();
const pptPdfInFlight = new Map<string, Promise<string>>();

function findExecutableInPath(cmdName: string): string | null {
  const pathEnv = process.env.PATH || "";
  if (!pathEnv) return null;
  for (const dir of pathEnv.split(path.delimiter)) {
    if (!dir) continue;
    const full = path.join(dir, cmdName);
    try {
      const st = fs.statSync(full);
      if (!st.isFile()) continue;
      if (process.platform !== "win32") {
        fs.accessSync(full, fs.constants.X_OK);
      }
      return full;
    } catch {
      // keep searching
    }
  }
  return null;
}

function findLibreOfficeBin(): string | null {
  const envBin = process.env.LIBREOFFICE_BIN?.trim();
  const candidates: string[] = [];
  if (envBin) candidates.push(cleanUserPath(envBin));
  if (process.platform === "win32") {
    candidates.push(
      "C:\\Program Files\\LibreOffice\\program\\soffice.com",
      "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
      "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.com",
      "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe",
      "soffice.com",
      "soffice.exe",
      "soffice"
    );
  } else if (process.platform === "darwin") {
    candidates.push(
      "/Applications/LibreOffice.app/Contents/MacOS/soffice",
      "/opt/homebrew/bin/soffice",
      "/opt/homebrew/bin/libreoffice",
      "/usr/local/bin/soffice",
      "/usr/local/bin/libreoffice",
      "soffice",
      "libreoffice"
    );
  } else {
    candidates.push(
      "/usr/bin/soffice",
      "/usr/local/bin/soffice",
      "/usr/bin/libreoffice",
      "/snap/bin/libreoffice",
      "soffice",
      "libreoffice"
    );
  }
  for (const c of candidates) {
    if (!c.includes("/") && !c.includes("\\")) {
      const found = findExecutableInPath(c);
      if (found) return found;
      continue;
    }
    try {
      if (fs.existsSync(c) && fs.statSync(c).isFile()) return c;
    } catch {
      // ignore
    }
  }
  return null;
}

function atomicCommitTempFile(tmpFile: string, dstFile: string) {
  fs.mkdirSync(path.dirname(dstFile), { recursive: true });
  try {
    fs.renameSync(tmpFile, dstFile);
  } catch (renameErr) {
    try {
      fs.copyFileSync(tmpFile, dstFile);
    } catch {
      throw renameErr;
    } finally {
      try {
        if (fs.existsSync(tmpFile)) fs.unlinkSync(tmpFile);
      } catch {
        // ignore
      }
    }
  }
}

function convertViaLibreOffice(srcFile: string, dstFile: string, targetExt: "pdf" | "docx"): Promise<string> {
  const run = async (): Promise<string> => {
    const bin = findLibreOfficeBin();
    if (!bin) {
      throw new Error("LibreOffice (soffice) not found for fallback conversion.");
    }
    ensureCacheDirs();
    const token = crypto.randomBytes(6).toString("hex");
    const profDir = path.join(TMP_DIR, `lo_prof_${token}`);
    const outDir = path.join(TMP_DIR, `lo_out_${token}`);
    const srcExt = path.extname(srcFile).toLowerCase() || ".docx";
    const tmpCopy = path.join(outDir, `input_${token}${srcExt}`);
    fs.mkdirSync(profDir, { recursive: true });
    fs.mkdirSync(outDir, { recursive: true });
    fs.copyFileSync(srcFile, tmpCopy);

    try {
      const userInstallUri = pathToFileURL(path.resolve(profDir)).href;
      await execFileAsync(
        bin,
        [
          `-env:UserInstallation=${userInstallUri}`,
          "--headless",
          "--norestore",
          "--nolockcheck",
          "--nodefault",
          "--convert-to",
          targetExt,
          "--outdir",
          outDir,
          tmpCopy,
        ],
        { timeout: 120_000, windowsHide: true, maxBuffer: 4 * 1024 * 1024 }
      );
      const produced = path.join(outDir, `input_${token}.${targetExt}`);
      if (!fs.existsSync(produced) || fs.statSync(produced).size === 0) {
        throw new Error(`LibreOffice did not produce a valid .${targetExt} output.`);
      }
      fs.mkdirSync(path.dirname(dstFile), { recursive: true });
      const dstTmp = path.join(
        path.dirname(dstFile),
        `.${path.basename(dstFile)}.ovtmp_${crypto.randomBytes(4).toString("hex")}.${targetExt}`
      );
      fs.copyFileSync(produced, dstTmp);
      atomicCommitTempFile(dstTmp, dstFile);
      return "LibreOffice";
    } finally {
      try { fs.rmSync(profDir, { recursive: true, force: true }); } catch {}
      try { fs.rmSync(outDir, { recursive: true, force: true }); } catch {}
    }
  };
  const next = libreOfficeQueue.then(run, run);
  libreOfficeQueue = next.catch(() => {});
  return next;
}

function convertWordViaCom(srcDoc: string, dstOut: string, mode: "pdf" | "docx"): Promise<string> {
  if (process.platform !== "win32") {
    return convertViaLibreOffice(srcDoc, dstOut, mode);
  }
  const inflightKey = `${mode}|${path.resolve(dstOut).toLowerCase()}`;
  const existing = wordComInFlight.get(inflightKey);
  if (existing) return existing;

  const run = async (): Promise<string> => {
    ensureCacheDirs();
    fs.mkdirSync(path.dirname(dstOut), { recursive: true });
    const ext = path.extname(srcDoc).toLowerCase() || ".docx";
    const outExt = path.extname(dstOut).toLowerCase() || `.${mode}`;
    const rand = crypto.randomBytes(6).toString("hex");
    const tmpCopy = path.join(TMP_DIR, `work_${rand}${ext}`);
    const tmpDst = path.join(path.dirname(dstOut), `.${path.basename(dstOut)}.ovtmp_${rand}${outExt}`);
    fs.copyFileSync(srcDoc, tmpCopy);

    const exportCmd =
      mode === "pdf"
        ? "$doc.ExportAsFixedFormat($dst, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false)"
        : [
            "try { $doc.Repaginate() } catch {}",
            "  try { [void]$doc.ComputeStatistics(2) } catch {}",
            "  $doc.SaveAs2($dst, 16)", // 16 = wdFormatXMLDocument (.docx)
          ].join("\n");

    const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$src = $env:OV_SRC_DOC
$dst = $env:OV_DST_OUT
$word = $null
$doc = $null
$engine = 'Microsoft Word'
try {
  try {
    $word = New-Object -ComObject Word.Application
  } catch {
    $word = New-Object -ComObject Kwps.Application
    $engine = 'WPS Writer'
  }
  $word.Visible = $false
  try { $word.DisplayAlerts = 0 } catch {}
  try { $word.AutomationSecurity = 3 } catch {}
  try { $word.Options.ConfirmConversions = $false } catch {}
  $doc = $word.Documents.Open($src, $false, $true, $false)
  ${exportCmd}
  Write-Output "OK:$engine"
} catch {
  Write-Output ("ERR:" + $_.Exception.Message)
  exit 2
} finally {
  $noSave = [ref]0
  if ($doc -ne $null) {
    try { $doc.Close($noSave) } catch { try { $doc.Close() } catch {} }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
  }
  if ($word -ne $null) {
    try { $word.Quit($noSave) } catch { try { $word.Quit() } catch {} }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

    try {
      const stdout = await runPowerShell(psScript, { OV_SRC_DOC: tmpCopy, OV_DST_OUT: tmpDst }, 120_000);
      if (!fs.existsSync(tmpDst) || fs.statSync(tmpDst).size === 0) {
        throw new Error(`Word COM finished without producing a valid ${mode.toUpperCase()} file.`);
      }
      atomicCommitTempFile(tmpDst, dstOut);
      const line = stdout.trim().split(/\r?\n/).pop() || "OK:Microsoft Word";
      return line.startsWith("OK:") ? line.slice(3) : "Microsoft Word";
    } catch (comErr) {
      // Seamless fallback to local LibreOffice (soffice.com) if Office COM fails
      try {
        return await convertViaLibreOffice(srcDoc, dstOut, mode);
      } catch (loErr) {
        const m1 = comErr instanceof Error ? comErr.message : String(comErr);
        const m2 = loErr instanceof Error ? loErr.message : String(loErr);
        throw new Error(`Word COM failed (${m1}); LibreOffice fallback also failed (${m2}).`);
      }
    } finally {
      try {
        if (fs.existsSync(tmpCopy)) fs.unlinkSync(tmpCopy);
      } catch {
        // ignore
      }
      try {
        if (fs.existsSync(tmpDst)) fs.unlinkSync(tmpDst);
      } catch {
        // ignore
      }
    }
  };

  const next = wordComQueue.then(run, run);
  wordComQueue = next.catch(() => {});
  wordComInFlight.set(inflightKey, next);
  next.finally(() => {
    if (wordComInFlight.get(inflightKey) === next) {
      wordComInFlight.delete(inflightKey);
    }
  });
  return next;
}

interface PptSlideMeta {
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
  slides: PptSlideMeta[];
}

interface PdfRasterizer {
  kind: "pdftoppm" | "mutool" | "gs";
  bin: string;
  label: string;
}

function findPdfRasterizer(): PdfRasterizer | null {
  const specs: Array<{ kind: PdfRasterizer["kind"]; label: string; names: string[] }> =
    process.platform === "win32"
      ? [
          { kind: "pdftoppm", label: "pdftoppm", names: ["pdftoppm.exe", "pdftoppm"] },
          { kind: "mutool", label: "MuPDF", names: ["mutool.exe", "mutool"] },
          { kind: "gs", label: "Ghostscript", names: ["gswin64c.exe", "gswin32c.exe", "gs.exe"] },
        ]
      : [
          {
            kind: "pdftoppm",
            label: "pdftoppm",
            names: ["/opt/homebrew/bin/pdftoppm", "/usr/local/bin/pdftoppm", "/usr/bin/pdftoppm", "pdftoppm"],
          },
          {
            kind: "mutool",
            label: "MuPDF",
            names: ["/opt/homebrew/bin/mutool", "/usr/local/bin/mutool", "/usr/bin/mutool", "mutool"],
          },
          {
            kind: "gs",
            label: "Ghostscript",
            names: ["/opt/homebrew/bin/gs", "/usr/local/bin/gs", "/usr/bin/gs", "gs"],
          },
        ];

  for (const spec of specs) {
    for (const c of spec.names) {
      if (!c.includes("/") && !c.includes("\\")) {
        const found = findExecutableInPath(c);
        if (found) return { kind: spec.kind, bin: found, label: spec.label };
      } else {
        try {
          if (fs.existsSync(c) && fs.statSync(c).isFile()) {
            fs.accessSync(c, fs.constants.X_OK);
            return { kind: spec.kind, bin: c, label: spec.label };
          }
        } catch {
          // ignore
        }
      }
    }
  }
  return null;
}

function decodeXmlEntitiesSimple(xmlText: string): string {
  return xmlText
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&amp;/g, "&");
}

function extractDrawingMlParagraphs(xmlFragment: string): string[] {
  const out: string[] = [];
  const pRe = /<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g;
  let pm: RegExpExecArray | null;
  while ((pm = pRe.exec(xmlFragment)) !== null) {
    const tParts: string[] = [];
    const tRe = /<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g;
    let tm: RegExpExecArray | null;
    while ((tm = tRe.exec(pm[1])) !== null) {
      tParts.push(decodeXmlEntitiesSimple(tm[1]));
    }
    const line = tParts.join("").trim();
    if (line) out.push(line);
  }
  return out;
}

async function extractPptxTextAndNotes(
  srcPpt: string,
  expectedCount: number
): Promise<Array<{ title: string; text: string; notes: string }>> {
  const empty = Array.from({ length: expectedCount }, () => ({ title: "", text: "", notes: "" }));
  if (!srcPpt.toLowerCase().endsWith(".pptx")) return empty;
  try {
    const zip = await JSZip.loadAsync(fs.readFileSync(srcPpt));
    const presXml = await zip.file("ppt/presentation.xml")?.async("string");
    const presRelsXml = await zip.file("ppt/_rels/presentation.xml.rels")?.async("string");

    const slidePaths: string[] = [];
    if (presXml && presRelsXml) {
      const relMap = new Map<string, string>();
      const relRe = /<Relationship\b[^>]*>/g;
      let rm: RegExpExecArray | null;
      while ((rm = relRe.exec(presRelsXml)) !== null) {
        const tag = rm[0];
        const idM = tag.match(/\bId="([^"]+)"/);
        const targetM = tag.match(/\bTarget="([^"]+)"/);
        if (idM && targetM) {
          const clean = targetM[1].replace(/^\/+/, "");
          relMap.set(idM[1], clean.startsWith("ppt/") ? clean : `ppt/${clean}`);
        }
      }
      const sldRe = /<p:sldId\b[^>]*\br:id="([^"]+)"/g;
      let sm: RegExpExecArray | null;
      while ((sm = sldRe.exec(presXml)) !== null) {
        const p = relMap.get(sm[1]);
        if (p) slidePaths.push(p);
      }
    }
    if (slidePaths.length === 0) {
      const fallback = Object.keys(zip.files)
        .filter((k) => /^ppt\/slides\/slide\d+\.xml$/i.test(k))
        .sort((a, b) => {
          const na = Number(a.match(/slide(\d+)\.xml$/i)?.[1] || 0);
          const nb = Number(b.match(/slide(\d+)\.xml$/i)?.[1] || 0);
          return na - nb;
        });
      slidePaths.push(...fallback);
    }

    const result: Array<{ title: string; text: string; notes: string }> = [];
    const total = Math.max(expectedCount, slidePaths.length);
    for (let i = 0; i < total; i++) {
      const sPath = slidePaths[i];
      if (!sPath) {
        result.push({ title: "", text: "", notes: "" });
        continue;
      }
      const sXml = (await zip.file(sPath)?.async("string")) || "";
      let title = "";
      const spRe = /<p:sp\b[^>]*>([\s\S]*?)<\/p:sp>/g;
      let spm: RegExpExecArray | null;
      while ((spm = spRe.exec(sXml)) !== null) {
        if (/<p:ph\b[^>]*\btype="(?:title|ctrTitle)"/i.test(spm[1])) {
          const lines = extractDrawingMlParagraphs(spm[1]);
          if (lines.length > 0) {
            title = lines[0];
            break;
          }
        }
      }
      const allLines = extractDrawingMlParagraphs(sXml);
      if (!title && allLines.length > 0) title = allLines[0].slice(0, 80);

      let notes = "";
      const sBase = path.posix.basename(sPath);
      const relsPath = `ppt/slides/_rels/${sBase}.rels`;
      const sRels = await zip.file(relsPath)?.async("string");
      if (sRels) {
        const nTagM = sRels.match(/<Relationship\b[^>]*notesSlide[^>]*>/i);
        const nTargetM = nTagM?.[0].match(/\bTarget="([^"]+)"/);
        if (nTargetM) {
          const resolved = path.posix.normalize(path.posix.join("ppt/slides", nTargetM[1]));
          const nXml = (await zip.file(resolved)?.async("string")) || "";
          if (nXml) {
            const stripped = nXml.replace(/<p:sp\b[^>]*>[\s\S]*?<p:ph\b[^>]*\btype="(?:sldNum|hdr|ftr|dt)"[\s\S]*?<\/p:sp>/gi, "");
            notes = extractDrawingMlParagraphs(stripped).join("\n");
          }
        }
      }

      result.push({ title, text: allLines.join("\n"), notes });
    }
    return result;
  } catch {
    return empty;
  }
}

async function convertPptToSlidesViaLibreOffice(
  srcPpt: string,
  outDir: string,
  cacheKey: string,
  fileName: string
): Promise<PptManifest> {
  ensureCacheDirs();
  fs.mkdirSync(outDir, { recursive: true });
  const token = crypto.randomBytes(6).toString("hex");
  const tmpPdf = path.join(TMP_DIR, `lo_deck_${token}.pdf`);
  const stageDir = path.join(TMP_DIR, `lo_slides_${token}`);
  fs.mkdirSync(stageDir, { recursive: true });

  try {
    await convertViaLibreOffice(srcPpt, tmpPdf, "pdf");
    const rasterizer = findPdfRasterizer();
    if (!rasterizer) {
      throw new Error(
        "LO_PDF_ONLY: LibreOffice is installed and ready for 1-click PDF preview, while pdftoppm / mutool / gs was not found for slide PNG rasterization."
      );
    }

    if (rasterizer.kind === "pdftoppm") {
      await execFileAsync(rasterizer.bin, ["-png", "-r", "150", tmpPdf, path.join(stageDir, "raw")], {
        timeout: 150_000,
        windowsHide: true,
        maxBuffer: 4 * 1024 * 1024,
      });
    } else if (rasterizer.kind === "mutool") {
      await execFileAsync(rasterizer.bin, ["draw", "-r", "150", "-o", path.join(stageDir, "raw-%d.png"), tmpPdf], {
        timeout: 150_000,
        windowsHide: true,
        maxBuffer: 4 * 1024 * 1024,
      });
    } else {
      await execFileAsync(
        rasterizer.bin,
        [
          "-dSAFER",
          "-dBATCH",
          "-dNOPAUSE",
          "-sDEVICE=png16m",
          "-r150",
          `-sOutputFile=${path.join(stageDir, "raw-%d.png")}`,
          tmpPdf,
        ],
        { timeout: 150_000, windowsHide: true, maxBuffer: 4 * 1024 * 1024 }
      );
    }

    const rawPngs = fs
      .readdirSync(stageDir)
      .filter((f) => /^raw-\d+\.png$/i.test(f))
      .sort((a, b) => {
        const na = Number(a.match(/-(\d+)\.png$/i)?.[1] || 0);
        const nb = Number(b.match(/-(\d+)\.png$/i)?.[1] || 0);
        return na - nb;
      });

    if (rawPngs.length === 0) {
      throw new Error(`${rasterizer.label} produced 0 slide PNGs from LibreOffice PDF.`);
    }

    let widthPx = 1440;
    let heightPx = 810;
    const firstBuf = fs.readFileSync(path.join(stageDir, rawPngs[0]));
    if (
      firstBuf.length >= 24 &&
      firstBuf[0] === 0x89 &&
      firstBuf[1] === 0x50 &&
      firstBuf[2] === 0x4e &&
      firstBuf[3] === 0x47
    ) {
      const w = firstBuf.readUInt32BE(16);
      const h = firstBuf.readUInt32BE(20);
      if (w > 0 && h > 0) {
        widthPx = w;
        heightPx = h;
      }
    }

    const extracted = await extractPptxTextAndNotes(srcPpt, rawPngs.length);
    const slides: PptSlideMeta[] = [];
    for (let i = 0; i < rawPngs.length; i++) {
      const idx = i + 1;
      const fname = `slide_${String(idx).padStart(3, "0")}.png`;
      const dstPng = path.join(outDir, fname);
      const dstTmpPng = path.join(outDir, `.${fname}.ovtmp_${token}`);
      fs.copyFileSync(path.join(stageDir, rawPngs[i]), dstTmpPng);
      atomicCommitTempFile(dstTmpPng, dstPng);
      const meta = extracted[i] || { title: "", text: "", notes: "" };
      slides.push({
        index: idx,
        file: fname,
        title: meta.title,
        text: meta.text,
        notes: meta.notes,
      });
    }

    const manifest: PptManifest = {
      cacheKey,
      fileName,
      slideCount: slides.length,
      widthPx,
      heightPx,
      engine: `LibreOffice + ${rasterizer.label}`,
      slides,
    };
    const manifestPath = path.join(outDir, "manifest.json");
    const manifestTmp = path.join(outDir, `.manifest.json.ovtmp_${token}`);
    fs.writeFileSync(manifestTmp, JSON.stringify(manifest, null, 2), "utf8");
    atomicCommitTempFile(manifestTmp, manifestPath);
    return manifest;
  } finally {
    try {
      if (fs.existsSync(tmpPdf)) fs.unlinkSync(tmpPdf);
    } catch {}
    try {
      fs.rmSync(stageDir, { recursive: true, force: true });
    } catch {}
  }
}

function convertPptToSlidesViaCom(srcPpt: string, outDir: string, cacheKey: string, fileName: string): Promise<PptManifest> {
  if (process.platform !== "win32" || process.env.OV_FORCE_LIBREOFFICE === "1") {
    return convertPptToSlidesViaLibreOffice(srcPpt, outDir, cacheKey, fileName);
  }
  const existing = pptSlidesInFlight.get(outDir);
  if (existing) return existing;

  const run = async (): Promise<PptManifest> => {
    ensureCacheDirs();
    fs.mkdirSync(outDir, { recursive: true });
    const ext = path.extname(srcPpt).toLowerCase() || ".pptx";
    const tok = crypto.randomBytes(6).toString("hex");
    const tmpCopy = path.join(TMP_DIR, `work_${tok}${ext}`);
    fs.copyFileSync(srcPpt, tmpCopy);

    const manifestPath = path.join(outDir, "manifest.json");
    const manifestTmp = path.join(outDir, `.manifest.json.ovtmp_${tok}`);

    // Note: PowerPoint COM does NOT allow $ppt.Visible = $false; instead open with WithWindow = 0 (msoFalse).
    // Also check if POWERPNT was already running so we NEVER quit the user's own open PowerPoint window!
    const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$src = $env:OV_SRC_PPT
$outDir = $env:OV_OUT_DIR
$manifestPath = $env:OV_MANIFEST
$cacheKey = $env:OV_CACHE_KEY
$fileName = $env:OV_FILE_NAME

$hadPpt = (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0)
$hadWps = (@(Get-Process -Name wpp -ErrorAction SilentlyContinue).Count -gt 0)
$ppt = $null
$pres = $null
$engine = 'Microsoft PowerPoint'

try {
  try {
    $ppt = New-Object -ComObject PowerPoint.Application
  } catch {
    $ppt = New-Object -ComObject Kwpp.Application
    $engine = 'WPS Presentation'
  }
  try { $ppt.DisplayAlerts = 1 } catch {}
  try { $ppt.AutomationSecurity = 3 } catch {}

  # Open(FileName, ReadOnly=-1, Untitled=0, WithWindow=0)
  $pres = $ppt.Presentations.Open($src, -1, 0, 0)

  $slideW = [double]$pres.PageSetup.SlideWidth
  $slideH = [double]$pres.PageSetup.SlideHeight
  if ($slideW -le 0) { $slideW = 960 }
  if ($slideH -le 0) { $slideH = 540 }

  $pxW = 1440
  $pxH = [int][Math]::Max(360, [Math]::Round($pxW * $slideH / $slideW))
  $count = [int]$pres.Slides.Count
  $slides = New-Object System.Collections.ArrayList

  for ($i = 1; $i -le $count; $i++) {
    $slide = $pres.Slides.Item($i)
    $fname = ('slide_{0:D3}.png' -f $i)
    $pngPath = Join-Path $outDir $fname
    $slide.Export($pngPath, 'PNG', $pxW, $pxH)

    $title = ''
    $texts = New-Object System.Collections.ArrayList
    try {
      foreach ($sh in $slide.Shapes) {
        try {
          if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
            $t = ($sh.TextFrame.TextRange.Text -replace "\`r", "\`n").Trim()
            if ($t) {
              if (-not $title) {
                try {
                  if ($sh.Type -eq 14 -and ($sh.PlaceholderFormat.Type -eq 1 -or $sh.PlaceholderFormat.Type -eq 3)) {
                    $title = ($t -split "\`n")[0].Trim()
                  }
                } catch {}
              }
              [void]$texts.Add($t)
            }
          } elseif ($sh.HasTable -eq -1) {
            $tbl = $sh.Table
            $rows = New-Object System.Collections.ArrayList
            for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
              $cols = New-Object System.Collections.ArrayList
              for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
                try {
                  $ct = ($tbl.Cell($r, $c).Shape.TextFrame.TextRange.Text -replace "\`r|\`n", ' ').Trim()
                  [void]$cols.Add($ct)
                } catch { [void]$cols.Add('') }
              }
              [void]$rows.Add(($cols -join " | "))
            }
            if ($rows.Count -gt 0) { [void]$texts.Add(($rows -join "\`n")) }
          }
        } catch {}
      }
    } catch {}

    if (-not $title -and $texts.Count -gt 0) {
      $firstLine = ($texts[0] -split "\`n")[0].Trim()
      if ($firstLine.Length -gt 80) { $title = $firstLine.Substring(0, 80) + '…' } else { $title = $firstLine }
    }

    $notesText = ''
    try {
      if ($slide.HasNotesPage -eq -1) {
        $nParts = New-Object System.Collections.ArrayList
        foreach ($nsh in $slide.NotesPage.Shapes) {
          try {
            if ($nsh.Type -eq 14 -and $nsh.PlaceholderFormat.Type -eq 2 -and $nsh.HasTextFrame -eq -1 -and $nsh.TextFrame.HasText -eq -1) {
              $nt = ($nsh.TextFrame.TextRange.Text -replace "\`r", "\`n").Trim()
              if ($nt) { [void]$nParts.Add($nt) }
            }
          } catch {}
        }
        $notesText = ($nParts -join "\`n")
      }
    } catch {}

    [void]$slides.Add([ordered]@{
      index = $i
      file = $fname
      title = $title
      text = ($texts -join "\`n")
      notes = $notesText
    })
  }

  $manifest = [ordered]@{
    cacheKey = $cacheKey
    fileName = $fileName
    slideCount = $count
    widthPx = $pxW
    heightPx = $pxH
    engine = $engine
    slides = $slides
  }
  $json = $manifest | ConvertTo-Json -Depth 6
  [System.IO.File]::WriteAllText($manifestPath, $json, [System.Text.UTF8Encoding]::new($false))
  Write-Output "OK:$engine"
} catch {
  Write-Output ("ERR:" + $_.Exception.Message)
  exit 2
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
  }
  if ($ppt -ne $null) {
    $shouldQuit = $false
    try {
      $wasRunning = if ($engine -eq 'Microsoft PowerPoint') { $hadPpt } else { $hadWps }
      if (-not $wasRunning -and $ppt.Presentations.Count -eq 0) {
        $shouldQuit = $true
      }
    } catch {}
    if ($shouldQuit) {
      try { $ppt.Quit() } catch {}
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

  try {
    await runPowerShell(
      psScript,
      {
        OV_SRC_PPT: tmpCopy,
        OV_OUT_DIR: outDir,
        OV_MANIFEST: manifestTmp,
        OV_CACHE_KEY: cacheKey,
        OV_FILE_NAME: fileName,
      },
      180_000
    );
    if (!fs.existsSync(manifestTmp)) {
      throw new Error("PowerPoint COM finished without writing manifest.json.");
    }
    atomicCommitTempFile(manifestTmp, manifestPath);
    return JSON.parse(fs.readFileSync(manifestPath, "utf8")) as PptManifest;
  } catch (comErr) {
    try {
      if (fs.existsSync(manifestTmp)) fs.unlinkSync(manifestTmp);
    } catch {}
    try {
      return await convertPptToSlidesViaLibreOffice(srcPpt, outDir, cacheKey, fileName);
    } catch (loErr) {
      const m2 = loErr instanceof Error ? loErr.message : String(loErr);
      if (/LO_PDF_ONLY/i.test(m2)) {
        throw loErr;
      }
      const m1 = comErr instanceof Error ? comErr.message : String(comErr);
      throw new Error(`PowerPoint COM failed (${m1}); LibreOffice fallback also failed (${m2}).`);
    }
  } finally {
    try {
      fs.unlinkSync(tmpCopy);
    } catch {
      // ignore
    }
  }
  };

  const next = pptComQueue.then(run, run);
  pptComQueue = next.catch(() => {});
  pptSlidesInFlight.set(outDir, next);
  return next.finally(() => {
    if (pptSlidesInFlight.get(outDir) === next) {
      pptSlidesInFlight.delete(outDir);
    }
  });
}

function convertPptToPdfViaCom(srcPpt: string, dstPdf: string): Promise<string> {
  if (process.platform !== "win32" || process.env.OV_FORCE_LIBREOFFICE === "1") {
    return convertViaLibreOffice(srcPpt, dstPdf, "pdf");
  }
  const existing = pptPdfInFlight.get(dstPdf);
  if (existing) return existing;

  const run = async (): Promise<string> => {
    ensureCacheDirs();
    fs.mkdirSync(path.dirname(dstPdf), { recursive: true });
    const ext = path.extname(srcPpt).toLowerCase() || ".pptx";
    const tok = crypto.randomBytes(6).toString("hex");
    const tmpCopy = path.join(TMP_DIR, `work_${tok}${ext}`);
    const dstTmp = path.join(path.dirname(dstPdf), `.${path.basename(dstPdf)}.ovtmp_${tok}.pdf`);
    fs.copyFileSync(srcPpt, tmpCopy);

    const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$src = $env:OV_SRC_PPT
$dst = $env:OV_DST_PDF
$hadPpt = (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0)
$hadWps = (@(Get-Process -Name wpp -ErrorAction SilentlyContinue).Count -gt 0)
$ppt = $null
$pres = $null
$engine = 'Microsoft PowerPoint'

try {
  try {
    $ppt = New-Object -ComObject PowerPoint.Application
  } catch {
    $ppt = New-Object -ComObject Kwpp.Application
    $engine = 'WPS Presentation'
  }
  try { $ppt.DisplayAlerts = 1 } catch {}
  try { $ppt.AutomationSecurity = 3 } catch {}
  $pres = $ppt.Presentations.Open($src, -1, 0, 0)
  # 32 = ppSaveAsPDF
  $pres.SaveAs($dst, 32)
  Write-Output "OK:$engine"
} catch {
  Write-Output ("ERR:" + $_.Exception.Message)
  exit 2
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
  }
  if ($ppt -ne $null) {
    $shouldQuit = $false
    try {
      $wasRunning = if ($engine -eq 'Microsoft PowerPoint') { $hadPpt } else { $hadWps }
      if (-not $wasRunning -and $ppt.Presentations.Count -eq 0) {
        $shouldQuit = $true
      }
    } catch {}
    if ($shouldQuit) {
      try { $ppt.Quit() } catch {}
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

  try {
    const stdout = await runPowerShell(psScript, { OV_SRC_PPT: tmpCopy, OV_DST_PDF: dstTmp }, 150_000);
    if (!fs.existsSync(dstTmp) || fs.statSync(dstTmp).size === 0) {
      throw new Error("PowerPoint COM finished without producing a valid PDF file.");
    }
    atomicCommitTempFile(dstTmp, dstPdf);
    const line = stdout.trim().split(/\r?\n/).pop() || "OK:Microsoft PowerPoint";
    return line.startsWith("OK:") ? line.slice(3) : "Microsoft PowerPoint";
  } catch (comErr) {
    try {
      if (fs.existsSync(dstTmp)) fs.unlinkSync(dstTmp);
    } catch {}
    try {
      return await convertViaLibreOffice(srcPpt, dstPdf, "pdf");
    } catch (loErr) {
      const m1 = comErr instanceof Error ? comErr.message : String(comErr);
      const m2 = loErr instanceof Error ? loErr.message : String(loErr);
      throw new Error(`PowerPoint COM failed (${m1}); LibreOffice fallback also failed (${m2}).`);
    }
  } finally {
    try {
      fs.unlinkSync(tmpCopy);
    } catch {
      // ignore
    }
  }
  };

  const next = pptComQueue.then(run, run);
  pptComQueue = next.catch(() => {});
  pptPdfInFlight.set(dstPdf, next);
  return next.finally(() => {
    if (pptPdfInFlight.get(dstPdf) === next) {
      pptPdfInFlight.delete(dstPdf);
    }
  });
}

const METAFILE_CACHE = new Map<string, { pngBase64: string; widthPt: number; heightPt: number }>();

interface MetafileInput {
  id: string;
  ext: string;
  base64: string;
  widthPt?: number;
  heightPt?: number;
}

interface MetafileOutput {
  id: string;
  ok: boolean;
  pngBase64?: string;
  widthPt?: number;
  heightPt?: number;
  error?: string;
}

async function convertMetafilesBatchViaGdi(items: MetafileInput[]): Promise<MetafileOutput[]> {
  if (process.platform !== "win32") {
    return items.map((it) => ({
      id: it.id,
      ok: false,
      error: "GDI+ metafile rendering requires Windows.",
    }));
  }

  const results = new Map<string, MetafileOutput>();
  const toConvert: Array<MetafileInput & { hash: string }> = [];

  for (const it of items) {
    const hash = crypto
      .createHash("sha256")
      .update(`${it.ext}|${it.widthPt ?? ""}|${it.heightPt ?? ""}|${it.base64}`)
      .digest("hex")
      .slice(0, 24);
    const hit = METAFILE_CACHE.get(hash);
    if (hit) {
      results.set(it.id, { id: it.id, ok: true, ...hit });
    } else {
      toConvert.push({ ...it, hash });
    }
  }

  if (toConvert.length > 0) {
    ensureCacheDirs();
    const token = crypto.randomBytes(6).toString("hex");
    const inJson = path.join(TMP_DIR, `mf_in_${token}.json`);
    const outJson = path.join(TMP_DIR, `mf_out_${token}.json`);

    fs.writeFileSync(
      inJson,
      JSON.stringify(
        toConvert.map(({ id, ext, base64, widthPt, heightPt }) => ({
          id,
          ext,
          base64,
          widthPt: widthPt ?? 0,
          heightPt: heightPt ?? 0,
        }))
      ),
      "utf8"
    );

    const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Drawing
$inPath = $env:OV_MF_IN
$outPath = $env:OV_MF_OUT
$items = [System.IO.File]::ReadAllText($inPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
if ($items -isnot [System.Array]) { $items = @($items) }
$outList = New-Object System.Collections.ArrayList

foreach ($it in $items) {
  $ms = $null
  $mf = $null
  $bmp = $null
  $g = $null
  $outMs = $null
  try {
    $raw = [Convert]::FromBase64String([string]$it.base64)
    $ms = New-Object System.IO.MemoryStream(,$raw)
    $mf = New-Object System.Drawing.Imaging.Metafile($ms)
    $hRes = [double]$mf.HorizontalResolution
    $vRes = [double]$mf.VerticalResolution
    if ($hRes -le 0) { $hRes = 96.0 }
    if ($vRes -le 0) { $vRes = 96.0 }
    $natWpt = ([double]$mf.Width / $hRes) * 72.0
    $natHpt = ([double]$mf.Height / $vRes) * 72.0
    if ($natWpt -le 0) { $natWpt = 60.0 }
    if ($natHpt -le 0) { $natHpt = 20.0 }

    $useWpt = if ([double]$it.widthPt -gt 0.5) { [double]$it.widthPt } else { $natWpt }
    $useHpt = if ([double]$it.heightPt -gt 0.5) { [double]$it.heightPt } else { $natHpt }

    # 360 DPI (5x supersampled) for razor-sharp equation strokes and subscripts
    $scale = 5.0
    $maxDim = 2200.0
    if (($useWpt * $scale) -gt $maxDim) { $scale = $maxDim / $useWpt }
    if (($useHpt * $scale) -gt $maxDim) { $scale = [Math]::Min($scale, $maxDim / $useHpt) }
    $pxW = [Math]::Max(8, [int][Math]::Ceiling($useWpt * $scale))
    $pxH = [Math]::Max(8, [int][Math]::Ceiling($useHpt * $scale))

    $bmp = New-Object System.Drawing.Bitmap($pxW, $pxH, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)
    $g.DrawImage($mf, 0, 0, $pxW, $pxH)

    $outMs = New-Object System.IO.MemoryStream
    $bmp.Save($outMs, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngB64 = [Convert]::ToBase64String($outMs.ToArray())
    [void]$outList.Add([ordered]@{
      id = [string]$it.id
      ok = $true
      pngBase64 = $pngB64
      widthPt = [Math]::Round($useWpt, 2)
      heightPt = [Math]::Round($useHpt, 2)
    })
  } catch {
    [void]$outList.Add([ordered]@{
      id = [string]$it.id
      ok = $false
      error = $_.Exception.Message
    })
  } finally {
    if ($outMs -ne $null) { $outMs.Dispose() }
    if ($g -ne $null) { $g.Dispose() }
    if ($bmp -ne $null) { $bmp.Dispose() }
    if ($mf -ne $null) { $mf.Dispose() }
    if ($ms -ne $null) { $ms.Dispose() }
  }
}

$json = ConvertTo-Json -InputObject @($outList) -Depth 4 -Compress
[System.IO.File]::WriteAllText($outPath, $json, [System.Text.UTF8Encoding]::new($false))
Write-Output "OK"
`;

    try {
      await runPowerShell(psScript, { OV_MF_IN: inJson, OV_MF_OUT: outJson }, 60_000);
      if (fs.existsSync(outJson)) {
        const parsed = JSON.parse(fs.readFileSync(outJson, "utf8")) as MetafileOutput[];
        const byId = new Map(toConvert.map((x) => [x.id, x]));
        for (const r of parsed) {
          results.set(r.id, r);
          const orig = byId.get(r.id);
          if (r.ok && r.pngBase64 && orig) {
            if (METAFILE_CACHE.size >= 800) {
              const firstKey = METAFILE_CACHE.keys().next().value;
              if (firstKey) METAFILE_CACHE.delete(firstKey);
            }
            METAFILE_CACHE.set(orig.hash, {
              pngBase64: r.pngBase64,
              widthPt: r.widthPt || 60,
              heightPt: r.heightPt || 20,
            });
          }
        }
      }
    } finally {
      try {
        fs.unlinkSync(inJson);
      } catch {}
      try {
        fs.unlinkSync(outJson);
      } catch {}
    }
  }

  return items.map(
    (it) =>
      results.get(it.id) || {
        id: it.id,
        ok: false,
        error: "Metafile conversion returned no result.",
      }
  );
}

function resolveStagedFile(token: string): string {
  if (!/^[a-f0-9]{12,40}$/i.test(token)) {
    throw new Error("Invalid stagedToken.");
  }
  const entries = fs.readdirSync(TMP_DIR);
  const match = entries.find((e) => e.startsWith(`stage_${token}.`));
  if (!match) throw new Error("Staged temporary file not found.");
  return path.join(TMP_DIR, match);
}

interface MarkdownFileEntry extends LocatedFile {
  relPath: string;
  rootDir: string;
  isArchive: boolean;
  sha256?: string;
}

function isArchiveOrBackupPath(filePath: string): boolean {
  return /(?:^|[\\/])(releases|_retired|backups?|archives?|_config_backups|superseded)(?:[\\/]|$)/i.test(filePath);
}

function isDeferredScanDirName(lowerName: string): boolean {
  return /^(releases|_retired|backups?|archives?|_config_backups|superseded|repos|mirrors|vendor|third_party)$/i.test(
    lowerName
  );
}

function sha256Buffer(buf: Buffer): string {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

function sha256NormalizedText(buf: Buffer): string {
  const hasBom = buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf;
  const text = (hasBom ? buf.subarray(3) : buf).toString("utf8").replace(/\r\n/g, "\n");
  return crypto.createHash("sha256").update(text, "utf8").digest("hex");
}

function scanRootsForMarkdown(
  roots: { dir: string; maxDepth: number }[],
  opts: {
    exactFilename?: string;
    query?: string;
    maxCollect?: number;
    budgetMs?: number;
    maxDirsPerRoot?: number;
  } = {}
): { files: MarkdownFileEntry[]; searchedRoots: string[] } {
  const exactName = (opts.exactFilename || "").trim().toLowerCase();
  const query = (opts.query || "").trim().toLowerCase();
  const maxCollect = opts.maxCollect ?? 1500;
  const budgetMs = opts.budgetMs ?? 2500;
  const maxDirsPerRoot = opts.maxDirsPerRoot ?? 20000;

  const files: MarkdownFileEntry[] = [];
  const seen = new Set<string>();
  const searchedRoots: string[] = [];

  const pushIfValid = (fullPath: string, rootDir: string) => {
    const key = fullPath.toLowerCase();
    if (seen.has(key)) return;
    try {
      const base = path.basename(fullPath);
      if (base.startsWith("~$") || /\.ovtmp_[a-f0-9]+$/i.test(base)) return;
      const ext = path.extname(base).toLowerCase();
      if (!ALLOWED_MD_EXTS.has(ext)) return;
      if (exactName && base.toLowerCase() !== exactName) return;
      const st = fs.statSync(fullPath);
      if (!st.isFile()) return;
      const rel = path.relative(rootDir, fullPath) || base;
      if (query) {
        const hay = `${base}\n${rel}\n${fullPath}`.toLowerCase();
        if (!hay.includes(query)) return;
      }
      seen.add(key);
      const dir = path.dirname(fullPath);
      files.push({
        path: fullPath,
        name: base,
        dir,
        shortDir: makeShortDir(dir),
        relPath: rel,
        rootDir,
        isArchive: isArchiveOrBackupPath(fullPath),
        sizeBytes: st.size,
        mtimeMs: st.mtimeMs,
        mtimeIso: new Date(st.mtimeMs).toISOString(),
      });
    } catch {
      // ignore inaccessible
    }
  };

  const deadline = Date.now() + budgetMs;
  const dirCountByRoot = new Map<string, number>();
  const queue: { dir: string; depth: number; maxDepth: number; rootDir: string }[] = [];
  for (const root of roots) {
    const resolvedRoot = path.resolve(root.dir);
    if (!fs.existsSync(resolvedRoot)) continue;
    searchedRoots.push(resolvedRoot);
    dirCountByRoot.set(resolvedRoot, 1);
    queue.push({ dir: resolvedRoot, depth: 0, maxDepth: root.maxDepth, rootDir: resolvedRoot });
  }

  let qIdx = 0;
  while (qIdx < queue.length && Date.now() <= deadline && files.length < maxCollect) {
    const cur = queue[qIdx++];
    let entries: fs.Dirent[];
    try {
      entries = fs.readdirSync(cur.dir, { withFileTypes: true });
    } catch {
      continue;
    }
    const deferredDirs: string[] = [];
    for (const entry of entries) {
      if (Date.now() > deadline || files.length >= maxCollect) break;
      if (entry.isSymbolicLink()) continue;
      const lower = entry.name.toLowerCase();
      if (entry.isFile()) {
        if (entry.name.startsWith("~$") || /\.ovtmp_[a-f0-9]+$/i.test(entry.name)) continue;
        const ext = path.extname(lower);
        if (!ALLOWED_MD_EXTS.has(ext)) continue;
        if (exactName && lower !== exactName) continue;
        pushIfValid(path.join(cur.dir, entry.name), cur.rootDir);
      } else if (entry.isDirectory() && cur.depth < cur.maxDepth) {
        if (SKIP_DIR_NAMES.has(lower)) continue;
        if (lower.startsWith(".") && !MD_ALLOW_DOT_DIRS.has(lower)) continue;
        if (isDeferredScanDirName(lower)) {
          deferredDirs.push(path.join(cur.dir, entry.name));
          continue;
        }
        const used = dirCountByRoot.get(cur.rootDir) || 0;
        if (used >= maxDirsPerRoot) continue;
        dirCountByRoot.set(cur.rootDir, used + 1);
        queue.push({
          dir: path.join(cur.dir, entry.name),
          depth: cur.depth + 1,
          maxDepth: cur.maxDepth,
          rootDir: cur.rootDir,
        });
      }
    }
    for (const d of deferredDirs) {
      const used = dirCountByRoot.get(cur.rootDir) || 0;
      if (used >= maxDirsPerRoot) break;
      dirCountByRoot.set(cur.rootDir, used + 1);
      queue.push({
        dir: d,
        depth: cur.depth + 1,
        maxDepth: cur.maxDepth,
        rootDir: cur.rootDir,
      });
    }
  }

  files.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return { files, searchedRoots };
}

function dedupeRootList(candidates: { dir: string; maxDepth: number }[]): { dir: string; maxDepth: number }[] {
  const out: { dir: string; maxDepth: number }[] = [];
  const seen = new Set<string>();
  for (const c of candidates) {
    if (!c.dir) continue;
    const resolved = path.resolve(c.dir);
    const key = resolved.toLowerCase();
    if (seen.has(key)) continue;
    try {
      if (fs.existsSync(resolved) && fs.statSync(resolved).isDirectory()) {
        seen.add(key);
        out.push({ dir: resolved, maxDepth: c.maxDepth });
      }
    } catch {
      // ignore
    }
  }
  return out;
}

async function listMarkdownFilesAsync(opts: { customPath?: string; query?: string; limit?: number }) {
  const limit = Math.max(1, Math.min(200, Math.floor(Number(opts.limit) || 120)));
  const query = typeof opts.query === "string" ? opts.query.trim() : "";
  const activeWorkspaceRoots = await getActiveWorkspaceRoots();
  const pinnedDir = loadPinnedDir();

  if (opts.customPath && opts.customPath.trim()) {
    const cleaned = cleanUserPath(opts.customPath);
    if (fs.existsSync(cleaned)) {
      const st = fs.statSync(cleaned);
      if (st.isFile()) {
        const ext = path.extname(cleaned).toLowerCase();
        const files: MarkdownFileEntry[] = [];
        if (ALLOWED_MD_EXTS.has(ext)) {
          const dir = path.dirname(cleaned);
          files.push({
            path: cleaned,
            name: path.basename(cleaned),
            dir,
            shortDir: makeShortDir(dir),
            relPath: path.basename(cleaned),
            rootDir: dir,
            isArchive: isArchiveOrBackupPath(cleaned),
            sizeBytes: st.size,
            mtimeMs: st.mtimeMs,
            mtimeIso: new Date(st.mtimeMs).toISOString(),
          });
        }
        return {
          files,
          totalFound: files.length,
          rootsUsed: [cleaned],
          activeWorkspaceRoots,
          pinnedDir,
        };
      }
      if (st.isDirectory()) {
        const scan = scanRootsForMarkdown([{ dir: cleaned, maxDepth: 7 }], { query });
        return {
          files: scan.files.slice(0, limit),
          totalFound: scan.files.length,
          rootsUsed: scan.searchedRoots,
          activeWorkspaceRoots,
          pinnedDir,
        };
      }
    }
    return {
      files: [],
      totalFound: 0,
      rootsUsed: [cleaned],
      activeWorkspaceRoots,
      pinnedDir,
    };
  }

  const rootCandidates: { dir: string; maxDepth: number }[] = [];
  if (activeWorkspaceRoots.length > 0) {
    rootCandidates.push(...expandWorkspaceWithSiblingParents(activeWorkspaceRoots.slice(0, 6), 7, 4));
  } else if (!isPluginOrInternalCwd(process.cwd())) {
    rootCandidates.push({ dir: process.cwd(), maxDepth: 6 });
  }
  if (pinnedDir) {
    rootCandidates.push({ dir: pinnedDir, maxDepth: 7 });
  }
  for (const d of recentOpenedDirs) {
    rootCandidates.push({ dir: d, maxDepth: 5 });
  }
  if (rootCandidates.length === 0) {
    rootCandidates.push(...getBroadSearchRoots());
  }
  const roots = dedupeRootList(rootCandidates);
  const scan = scanRootsForMarkdown(roots, { query });
  return {
    files: scan.files.slice(0, limit),
    totalFound: scan.files.length,
    rootsUsed: scan.searchedRoots,
    activeWorkspaceRoots,
    pinnedDir,
  };
}

function isSizePlausibleForTextHash(fileSize: number, expectedBytes?: number): boolean {
  if (fileSize > 25 * 1024 * 1024) return false;
  if (typeof expectedBytes !== "number" || !Number.isFinite(expectedBytes) || expectedBytes < 0) {
    return true;
  }
  if (fileSize === expectedBytes) return true;
  const minPlausible = Math.max(0, Math.floor(expectedBytes * 0.48) - 16);
  const maxPlausible = expectedBytes * 2 + 16;
  return fileSize >= minPlausible && fileSize <= maxPlausible;
}

async function resolveMarkdownResourceAsync(opts: {
  filename: string;
  contentSha256: string;
  normalizedSha256?: string;
  sizeBytes?: number;
  resourceUri?: string;
  contentUri?: string;
}) {
  const targetName = path.basename((opts.filename || "").trim());
  const rawHash = (opts.contentSha256 || "").trim().toLowerCase();
  const normHash = (opts.normalizedSha256 || "").trim().toLowerCase();

  // Tier 0: Direct URI extraction fast path (file://, antigravity-file:// with embedded path, or contentUri)
  for (const rawU of [opts.resourceUri, opts.contentUri]) {
    const extracted = tryExtractLocalPathFromUri(rawU, ALLOWED_MD_EXTS);
    if (!extracted) continue;
    try {
      const st = fs.statSync(extracted);
      const buf = fs.readFileSync(extracted);
      const fileSha = sha256Buffer(buf);
      const fileNormSha = sha256NormalizedText(buf);
      const hashOk =
        (!rawHash && !normHash) ||
        fileSha === rawHash ||
        fileNormSha === normHash ||
        fileNormSha === rawHash;
      if (hashOk) {
        rememberRecentDir(extracted);
        const dir = path.dirname(extracted);
        const entry: MarkdownFileEntry = {
          path: extracted,
          name: path.basename(extracted),
          dir,
          shortDir: makeShortDir(dir),
          relPath: path.basename(extracted),
          rootDir: dir,
          isArchive: isArchiveOrBackupPath(extracted),
          sizeBytes: st.size,
          mtimeMs: st.mtimeMs,
          mtimeIso: new Date(st.mtimeMs).toISOString(),
          sha256: fileSha,
        };
        return { exactMatches: [entry], nameOnlyMatches: [], resolvedBy: "fileUri" };
      }
    } catch {
      // fall through to hash scan
    }
  }

  const activeWorkspaceRoots = await getActiveWorkspaceRoots();
  const pinnedDir = loadPinnedDir();
  const wsRootsLower = activeWorkspaceRoots.map((r) => path.resolve(r).toLowerCase());

  const hotWorkspaces = activeWorkspaceRoots.slice(0, 5);
  const olderWorkspaces = activeWorkspaceRoots.slice(5);

  const tier1HotRoots = dedupeRootList([
    ...[...recentOpenedDirs].map((dir) => ({ dir, maxDepth: 6 })),
    ...(pinnedDir ? [{ dir: pinnedDir, maxDepth: 7 }] : []),
    ...expandWorkspaceWithSiblingParents(hotWorkspaces, 7, 4),
    ...(!isPluginOrInternalCwd(process.cwd()) ? [{ dir: process.cwd(), maxDepth: 6 }] : []),
  ]);

  const seenPaths = new Set<string>();
  const exactMatches: MarkdownFileEntry[] = [];
  const nameOnlyMatches: MarkdownFileEntry[] = [];

  const classify = (list: MarkdownFileEntry[]) => {
    const ordered = [...list].sort((a, b) => {
      const aExact = typeof opts.sizeBytes === "number" && a.sizeBytes === opts.sizeBytes ? 0 : 1;
      const bExact = typeof opts.sizeBytes === "number" && b.sizeBytes === opts.sizeBytes ? 0 : 1;
      return aExact - bExact;
    });
    for (const item of ordered) {
      const key = item.path.toLowerCase();
      if (seenPaths.has(key)) continue;
      seenPaths.add(key);
      if (!isSizePlausibleForTextHash(item.sizeBytes, opts.sizeBytes)) {
        nameOnlyMatches.push(item);
        continue;
      }
      try {
        const buf = fs.readFileSync(item.path);
        const fileRawSha = sha256Buffer(buf);
        const enriched: MarkdownFileEntry = { ...item, sha256: fileRawSha };
        let matched = rawHash !== "" && fileRawSha === rawHash;
        if (!matched && (normHash || rawHash)) {
          const fileNormSha = sha256NormalizedText(buf);
          if ((normHash && fileNormSha === normHash) || (rawHash && fileNormSha === rawHash)) {
            matched = true;
          }
        }
        if (matched) {
          exactMatches.push(enriched);
        } else {
          nameOnlyMatches.push(enriched);
        }
      } catch {
        // ignore unreadable
      }
    }
  };

  if (tier1HotRoots.length > 0) {
    const hotScan = scanRootsForMarkdown(tier1HotRoots, {
      exactFilename: targetName,
      maxCollect: 200,
      budgetMs: 2000,
    });
    classify(hotScan.files);
  }

  if (exactMatches.length === 0 && olderWorkspaces.length > 0) {
    const olderRoots = dedupeRootList(olderWorkspaces.map((dir) => ({ dir, maxDepth: 6 })));
    const olderScan = scanRootsForMarkdown(olderRoots, {
      exactFilename: targetName,
      maxCollect: 120,
      budgetMs: 1400,
    });
    classify(olderScan.files);
  }

  // Fallback Tier 2: Desktop/Documents/Downloads/OneDrive if still 0 exact matches
  if (exactMatches.length === 0) {
    const broadRoots = dedupeRootList(getBroadSearchRoots());
    const broadScan = scanRootsForMarkdown(broadRoots, {
      exactFilename: targetName,
      maxCollect: 100,
      budgetMs: 1500,
    });
    classify(broadScan.files);
  }

  // Fallback Tier 3: Safe shallow scan across local drive top-level folders (ordered by mtime, skipping junctions/mounts)
  if (exactMatches.length === 0 && targetName) {
    const driveRoots = dedupeRootList(getSafeLocalDriveShallowRoots());
    const driveScan = scanRootsForMarkdown(driveRoots, {
      exactFilename: targetName,
      maxCollect: 80,
      budgetMs: 2800,
      maxDirsPerRoot: 800,
    });
    classify(driveScan.files);
  }

  const sortMatches = (list: MarkdownFileEntry[]) => {
    list.sort((a, b) => {
      // Active working copies ALWAYS ahead of releases / _retired / backups / _config_backups
      if (a.isArchive !== b.isArchive) return a.isArchive ? 1 : -1;
      // Prefer inside active workspace roots
      const aInWs = wsRootsLower.some((r) => a.path.toLowerCase().startsWith(r));
      const bInWs = wsRootsLower.some((r) => b.path.toLowerCase().startsWith(r));
      if (aInWs !== bInWs) return aInWs ? -1 : 1;
      // Shorter depth first, then newest mtime
      const depthDiff = a.path.split(/[\\/]+/).length - b.path.split(/[\\/]+/).length;
      if (depthDiff !== 0) return depthDiff;
      return b.mtimeMs - a.mtimeMs;
    });
  };

  sortMatches(exactMatches);
  sortMatches(nameOnlyMatches);
  if (exactMatches.length === 1) {
    rememberRecentDir(exactMatches[0].path);
  }

  return {
    exactMatches,
    nameOnlyMatches: nameOnlyMatches.slice(0, 20),
    resolvedBy: "hash",
  };
}

function readMarkdownFileSync(rawPath: string) {
  const filePath = cleanUserPath(rawPath);
  assertAllowedExt(filePath, ALLOWED_MD_EXTS);
  const st = fs.statSync(filePath);
  if (!st.isFile()) throw new Error("Target path is not a file.");
  const buf = fs.readFileSync(filePath);
  const sha256 = sha256Buffer(buf);
  const hasBom = buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf;
  const rawText = (hasBom ? buf.subarray(3) : buf).toString("utf8");
  const eol: "crlf" | "lf" = rawText.includes("\r\n") ? "crlf" : "lf";
  const content = rawText.replace(/\r\n/g, "\n");
  return {
    filePath,
    fileName: path.basename(filePath),
    content,
    eol,
    hasBom,
    sha256,
    mtimeMs: st.mtimeMs,
    sizeBytes: st.size,
  };
}

function statMarkdownFileSync(rawPath: string) {
  const filePath = cleanUserPath(rawPath);
  assertAllowedExt(filePath, ALLOWED_MD_EXTS);
  if (!fs.existsSync(filePath)) {
    return { exists: false, mtimeMs: 0, sizeBytes: 0, sha256: "" };
  }
  const st = fs.statSync(filePath);
  if (!st.isFile()) {
    return { exists: false, mtimeMs: 0, sizeBytes: 0, sha256: "" };
  }
  const buf = fs.readFileSync(filePath);
  return {
    exists: true,
    mtimeMs: st.mtimeMs,
    sizeBytes: st.size,
    sha256: sha256Buffer(buf),
  };
}

function writeMarkdownFileSync(opts: {
  filePath: string;
  content: string;
  eol?: "crlf" | "lf";
  hasBom?: boolean;
  expectedSha256?: string;
  forceOverwrite?: boolean;
}) {
  const requestedPath = cleanUserPath(opts.filePath);
  assertAllowedExt(requestedPath, ALLOWED_MD_EXTS);
  if (!fs.existsSync(requestedPath)) {
    throw new Error(`Refusing to write: target Markdown file does not exist (${requestedPath}).`);
  }
  // Resolve symlinks (e.g. ~/.gemini/config/GEMINI.md -> ~/.claude/CLAUDE.md) so atomic rename
  // updates the real target file WITHOUT unlinking the symlink, and re-verify target extension!
  const filePath = fs.realpathSync(requestedPath);
  assertAllowedExt(filePath, ALLOWED_MD_EXTS);
  const existingStat = fs.statSync(filePath);
  if (!existingStat.isFile()) {
    throw new Error(`Target path is not a file: ${filePath}`);
  }

  // Optimistic locking check against external modifications
  if (opts.expectedSha256 && !opts.forceOverwrite) {
    const diskBuf = fs.readFileSync(filePath);
    const diskSha256 = sha256Buffer(diskBuf);
    if (diskSha256 !== opts.expectedSha256.toLowerCase()) {
      return {
        ok: false,
        conflict: true,
        diskSha256,
        diskMtimeMs: existingStat.mtimeMs,
      };
    }
  }

  const normalized = opts.content.replace(/\r\n/g, "\n");
  const finalText = opts.eol === "crlf" ? normalized.replace(/\n/g, "\r\n") : normalized;
  const bodyBuf = Buffer.from(finalText, "utf8");
  const outBuf = opts.hasBom ? Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), bodyBuf]) : bodyBuf;

  const dir = path.dirname(filePath);
  const base = path.basename(filePath);
  const tmpPath = path.join(dir, `.${base}.ovtmp_${crypto.randomBytes(6).toString("hex")}`);
  fs.writeFileSync(tmpPath, outBuf);
  try {
    fs.renameSync(tmpPath, filePath);
  } catch (renameErr) {
    // Fallback on Windows if AV/indexer momentarily locks rename target
    try {
      fs.writeFileSync(filePath, outBuf);
    } catch {
      throw renameErr;
    } finally {
      try {
        if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
      } catch {
        // ignore
      }
    }
  }

  const afterStat = fs.statSync(filePath);
  const sha256 = sha256Buffer(outBuf);
  return {
    ok: true,
    conflict: false,
    sha256,
    mtimeMs: afterStat.mtimeMs,
    sizeBytes: afterStat.size,
  };
}

function readMarkdownImageSync(mdFilePath: string, relSrc: string) {
  const cleanMd = cleanUserPath(mdFilePath);
  assertAllowedExt(cleanMd, ALLOWED_MD_EXTS);
  const rawSrc = (relSrc || "").trim();
  if (!rawSrc) return { ok: false, error: "Empty image path." };
  if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(rawSrc)) {
    return { ok: false, error: "Only local relative image paths are supported." };
  }
  const stripped = rawSrc.split(/[?#]/)[0];
  let decoded = stripped;
  try {
    decoded = decodeURIComponent(stripped);
  } catch {
    decoded = stripped;
  }
  if (!decoded || path.isAbsolute(decoded) || /^[A-Za-z]:[\\/]/.test(decoded)) {
    return { ok: false, error: "Absolute image paths are not allowed." };
  }
  const resolved = path.resolve(path.dirname(cleanMd), decoded);
  const ext = path.extname(resolved).toLowerCase();
  if (!ALLOWED_MD_IMG_EXTS.has(ext)) {
    return { ok: false, error: `Unsupported image extension: ${ext}` };
  }
  if (!fs.existsSync(resolved)) {
    return { ok: false, error: `Image not found: ${decoded}` };
  }
  const st = fs.statSync(resolved);
  if (!st.isFile()) {
    return { ok: false, error: "Image path is not a file." };
  }
  if (st.size > MAX_MD_IMG_BYTES) {
    return { ok: false, error: `Image exceeds 8 MiB limit (${st.size} bytes).` };
  }
  const mimeMap: Record<string, string> = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".svg": "image/svg+xml",
    ".bmp": "image/bmp",
  };
  const mime = mimeMap[ext] || "application/octet-stream";
  const buf = fs.readFileSync(resolved);
  return {
    ok: true,
    dataUrl: `data:${mime};base64,${buf.toString("base64")}`,
    sizeBytes: st.size,
  };
}

// ============================================================================
// Universal Live Workspace File Scanner & HTML Bundle Helpers (v1.8.0)
// ============================================================================

type WorkspaceFileCategory = "docx" | "xlsx" | "ppt" | "md" | "html" | "pdf";

interface WorkspaceFileEntry extends LocatedFile {
  fileUri: string;
  ext: string;
  category: WorkspaceFileCategory;
  relPath: string;
  rootDir: string;
  isArchive: boolean;
  sha256?: string;
}

function classifyWorkspaceExt(extLower: string): WorkspaceFileCategory | null {
  if (extLower === ".docx" || extLower === ".doc") return "docx";
  if (extLower === ".xlsx" || extLower === ".xlsm" || extLower === ".xls") return "xlsx";
  if (extLower === ".pptx" || extLower === ".ppt") return "ppt";
  if (extLower === ".md" || extLower === ".markdown") return "md";
  if (extLower === ".html" || extLower === ".htm") return "html";
  if (extLower === ".pdf") return "pdf";
  return null;
}

function computeDisplayRelPath(fullPath: string, allRootDirs: string[], fallbackRoot: string): { relPath: string; rootDir: string } {
  const fullNorm = path.resolve(fullPath);
  const fullLower = fullNorm.toLowerCase();
  let bestRoot = fallbackRoot;
  let bestRootLen = Number.MAX_SAFE_INTEGER;
  for (const r of allRootDirs) {
    const rNorm = path.resolve(r);
    const rLower = rNorm.toLowerCase();
    const prefix = rLower.endsWith(path.sep) ? rLower : rLower + path.sep;
    if (fullLower.startsWith(prefix) && rNorm.length < bestRootLen) {
      bestRoot = rNorm;
      bestRootLen = rNorm.length;
    }
  }
  const rel = path.relative(bestRoot, fullNorm) || path.basename(fullNorm);
  return { relPath: rel, rootDir: bestRoot };
}

function scanRootsForWorkspaceFiles(
  roots: { dir: string; maxDepth: number }[],
  opts: {
    category?: WorkspaceFileCategory | "all";
    exactFilename?: string;
    query?: string;
    maxCollect?: number;
    budgetMs?: number;
    maxDirsPerRoot?: number;
  } = {}
): { files: WorkspaceFileEntry[]; searchedRoots: string[] } {
  const wantedCat = opts.category && opts.category !== "all" ? opts.category : null;
  const exactName = (opts.exactFilename || "").trim().toLowerCase();
  const query = (opts.query || "").trim().toLowerCase();
  const maxCollect = opts.maxCollect ?? 1600;
  const budgetMs = opts.budgetMs ?? 2600;
  const maxDirsPerRoot = opts.maxDirsPerRoot ?? 20000;

  const files: WorkspaceFileEntry[] = [];
  const seen = new Set<string>();
  const searchedRoots: string[] = [];
  const validRootDirs = roots
    .map((r) => path.resolve(r.dir))
    .filter((d) => {
      try {
        return fs.existsSync(d) && fs.statSync(d).isDirectory();
      } catch {
        return false;
      }
    });

  const pushIfValid = (fullPath: string, scannedRoot: string) => {
    const key = fullPath.toLowerCase();
    if (seen.has(key)) return;
    try {
      const base = path.basename(fullPath);
      if (base.startsWith("~$") || /\.ovtmp_[a-f0-9]+$/i.test(base)) return;
      const ext = path.extname(base).toLowerCase();
      const cat = classifyWorkspaceExt(ext);
      if (!cat) return;
      if (wantedCat && cat !== wantedCat) return;
      if (exactName && base.toLowerCase() !== exactName) return;
      const st = fs.statSync(fullPath);
      if (!st.isFile()) return;
      const { relPath, rootDir } = computeDisplayRelPath(fullPath, validRootDirs, scannedRoot);
      if (query) {
        const hay = `${base}\n${relPath}\n${fullPath}`.toLowerCase();
        if (!hay.includes(query)) return;
      }
      seen.add(key);
      const dir = path.dirname(fullPath);
      files.push({
        path: fullPath,
        fileUri: pathToFileURL(fullPath).href,
        name: base,
        ext,
        category: cat,
        dir,
        shortDir: makeShortDir(dir),
        relPath,
        rootDir,
        isArchive: isArchiveOrBackupPath(fullPath),
        sizeBytes: st.size,
        mtimeMs: st.mtimeMs,
        mtimeIso: new Date(st.mtimeMs).toISOString(),
      });
    } catch {
      // ignore inaccessible
    }
  };

  const deadline = Date.now() + budgetMs;
  const dirCountByRoot = new Map<string, number>();
  const queue: { dir: string; depth: number; maxDepth: number; rootDir: string }[] = [];
  for (const root of roots) {
    const resolvedRoot = path.resolve(root.dir);
    if (!fs.existsSync(resolvedRoot)) continue;
    searchedRoots.push(resolvedRoot);
    dirCountByRoot.set(resolvedRoot, 1);
    queue.push({ dir: resolvedRoot, depth: 0, maxDepth: root.maxDepth, rootDir: resolvedRoot });
  }

  let qIdx = 0;
  while (qIdx < queue.length && Date.now() <= deadline && files.length < maxCollect) {
    const cur = queue[qIdx++];
    let entries: fs.Dirent[];
    try {
      entries = fs.readdirSync(cur.dir, { withFileTypes: true });
    } catch {
      continue;
    }
    const deferredDirs: string[] = [];
    for (const entry of entries) {
      if (Date.now() > deadline || files.length >= maxCollect) break;
      if (entry.isSymbolicLink()) continue;
      const lower = entry.name.toLowerCase();
      if (entry.isFile()) {
        if (entry.name.startsWith("~$") || /\.ovtmp_[a-f0-9]+$/i.test(entry.name)) continue;
        const ext = path.extname(lower);
        const cat = classifyWorkspaceExt(ext);
        if (!cat) continue;
        if (wantedCat && cat !== wantedCat) continue;
        if (exactName && lower !== exactName) continue;
        pushIfValid(path.join(cur.dir, entry.name), cur.rootDir);
      } else if (entry.isDirectory() && cur.depth < cur.maxDepth) {
        if (SKIP_DIR_NAMES.has(lower)) continue;
        if (lower.startsWith(".") && !MD_ALLOW_DOT_DIRS.has(lower)) continue;
        if (isDeferredScanDirName(lower)) {
          deferredDirs.push(path.join(cur.dir, entry.name));
          continue;
        }
        const used = dirCountByRoot.get(cur.rootDir) || 0;
        if (used >= maxDirsPerRoot) continue;
        dirCountByRoot.set(cur.rootDir, used + 1);
        queue.push({
          dir: path.join(cur.dir, entry.name),
          depth: cur.depth + 1,
          maxDepth: cur.maxDepth,
          rootDir: cur.rootDir,
        });
      }
    }
    for (const d of deferredDirs) {
      const used = dirCountByRoot.get(cur.rootDir) || 0;
      if (used >= maxDirsPerRoot) break;
      dirCountByRoot.set(cur.rootDir, used + 1);
      queue.push({
        dir: d,
        depth: cur.depth + 1,
        maxDepth: cur.maxDepth,
        rootDir: cur.rootDir,
      });
    }
  }

  files.sort((a, b) => {
    if (a.isArchive !== b.isArchive) return a.isArchive ? 1 : -1;
    return b.mtimeMs - a.mtimeMs;
  });
  return { files, searchedRoots };
}

async function listWorkspaceFilesAsync(opts: {
  category?: WorkspaceFileCategory | "all";
  customPath?: string;
  hintPath?: string;
  query?: string;
  limit?: number;
}) {
  const limit = Math.max(1, Math.min(300, Math.floor(Number(opts.limit) || 160)));
  const query = typeof opts.query === "string" ? opts.query.trim() : "";
  const category = opts.category || "all";
  const activeWorkspaceRoots = await getActiveWorkspaceRoots();
  const pinnedDir = loadPinnedDir();

  if (opts.hintPath && opts.hintPath.trim()) {
    rememberRecentDir(opts.hintPath);
  }

  if (opts.customPath && opts.customPath.trim()) {
    const cleaned = cleanUserPath(opts.customPath);
    if (fs.existsSync(cleaned)) {
      rememberRecentDir(cleaned);
      const st = fs.statSync(cleaned);
      if (st.isFile()) {
        const ext = path.extname(cleaned).toLowerCase();
        const cat = classifyWorkspaceExt(ext);
        const files: WorkspaceFileEntry[] = [];
        if (cat && (category === "all" || cat === category)) {
          const dir = path.dirname(cleaned);
          files.push({
            path: cleaned,
            fileUri: pathToFileURL(cleaned).href,
            name: path.basename(cleaned),
            ext,
            category: cat,
            dir,
            shortDir: makeShortDir(dir),
            relPath: path.basename(cleaned),
            rootDir: dir,
            isArchive: isArchiveOrBackupPath(cleaned),
            sizeBytes: st.size,
            mtimeMs: st.mtimeMs,
            mtimeIso: new Date(st.mtimeMs).toISOString(),
          });
        }
        return {
          files,
          totalFound: files.length,
          rootsUsed: [cleaned],
          activeWorkspaceRoots,
          pinnedDir,
        };
      }
      if (st.isDirectory()) {
        const scan = scanRootsForWorkspaceFiles([{ dir: cleaned, maxDepth: 7 }], {
          category,
          query,
        });
        return {
          files: scan.files.slice(0, limit),
          totalFound: scan.files.length,
          rootsUsed: scan.searchedRoots,
          activeWorkspaceRoots,
          pinnedDir,
        };
      }
    }
    return {
      files: [],
      totalFound: 0,
      rootsUsed: [cleaned],
      activeWorkspaceRoots,
      pinnedDir,
    };
  }

  const rootCandidates: { dir: string; maxDepth: number }[] = [];
  if (opts.hintPath && opts.hintPath.trim()) {
    try {
      const cleanHint = cleanUserPath(opts.hintPath);
      if (fs.existsSync(cleanHint)) {
        const st = fs.statSync(cleanHint);
        const hintDir = st.isFile() ? path.dirname(cleanHint) : cleanHint;
        const parentDir = path.dirname(hintDir);
        // Put parent directory first (maxDepth 4) so sibling subfolders (Folder A & Folder B) show crisp relative paths
        if (parentDir && parentDir !== hintDir && path.dirname(parentDir) !== parentDir) {
          rootCandidates.push({ dir: parentDir, maxDepth: 4 });
        }
        rootCandidates.push({ dir: hintDir, maxDepth: 5 });
      }
    } catch {
      // ignore invalid hint
    }
  }
  if (activeWorkspaceRoots.length > 0) {
    rootCandidates.push(...expandWorkspaceWithSiblingParents(activeWorkspaceRoots.slice(0, 6), 7, 4));
  } else if (!isPluginOrInternalCwd(process.cwd())) {
    rootCandidates.push({ dir: process.cwd(), maxDepth: 6 });
  }
  if (pinnedDir) {
    rootCandidates.push({ dir: pinnedDir, maxDepth: 7 });
  }
  for (const d of recentOpenedDirs) {
    rootCandidates.push({ dir: d, maxDepth: 5 });
  }
  if (rootCandidates.length === 0) {
    rootCandidates.push(...getBroadSearchRoots());
  }

  const roots = dedupeRootList(rootCandidates);
  const scan = scanRootsForWorkspaceFiles(roots, { category, query });
  return {
    files: scan.files.slice(0, limit),
    totalFound: scan.files.length,
    rootsUsed: scan.searchedRoots,
    activeWorkspaceRoots,
    pinnedDir,
  };
}

function getHtmlAssetMime(ext: string): string {
  const mimeMap: Record<string, string> = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".svg": "image/svg+xml",
    ".bmp": "image/bmp",
    ".ico": "image/x-icon",
    ".avif": "image/avif",
    ".woff2": "font/woff2",
    ".woff": "font/woff",
    ".ttf": "font/ttf",
    ".otf": "font/otf",
  };
  return mimeMap[ext.toLowerCase()] || "application/octet-stream";
}

function resolveSafeRelativeLocalFile(baseDir: string, rawRef: string): string | null {
  const trimmed = (rawRef || "").trim();
  if (!trimmed || trimmed.startsWith("#")) return null;
  if (/^(?:[a-z][a-z0-9+.-]*:|\/\/)/i.test(trimmed)) return null;
  const stripped = trimmed.split(/[?#]/)[0];
  let decoded = stripped;
  try {
    decoded = decodeURIComponent(stripped);
  } catch {
    decoded = stripped;
  }
  if (!decoded || path.isAbsolute(decoded) || /^[A-Za-z]:[\\/]/.test(decoded)) return null;
  const resolved = path.resolve(baseDir, decoded);
  try {
    if (fs.existsSync(resolved) && fs.statSync(resolved).isFile()) {
      return resolved;
    }
  } catch {
    return null;
  }
  return null;
}

function inlineCssLocalUrls(cssText: string, cssDir: string, budgetState: { usedBytes: number }): string {
  return cssText.replace(/url\(\s*(['"]?)([^'")]+)\1\s*\)/gi, (full, _quote, rawUrl: string) => {
    const resolved = resolveSafeRelativeLocalFile(cssDir, rawUrl);
    if (!resolved) return full;
    const ext = path.extname(resolved).toLowerCase();
    if (!ALLOWED_HTML_ASSET_EXTS.has(ext)) return full;
    try {
      const st = fs.statSync(resolved);
      if (st.size > MAX_HTML_ASSET_BYTES || budgetState.usedBytes + st.size > MAX_HTML_BUNDLE_BYTES) {
        return full;
      }
      const buf = fs.readFileSync(resolved);
      budgetState.usedBytes += buf.byteLength;
      const mime = getHtmlAssetMime(ext);
      return `url("data:${mime};base64,${buf.toString("base64")}")`;
    } catch {
      return full;
    }
  });
}

function readHtmlBundleSync(rawPath: string) {
  const filePath = cleanUserPath(rawPath);
  assertAllowedExt(filePath, ALLOWED_HTML_EXTS);
  const st = fs.statSync(filePath);
  if (!st.isFile()) throw new Error("Target path is not a file.");
  const buf = fs.readFileSync(filePath);
  const sha256 = sha256Buffer(buf);
  const hasBom = buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf;
  const rawText = (hasBom ? buf.subarray(3) : buf).toString("utf8");
  const eol: "crlf" | "lf" = rawText.includes("\r\n") ? "crlf" : "lf";
  const content = rawText.replace(/\r\n/g, "\n");

  const baseDir = path.dirname(filePath);
  const inlinedStylesheets: Record<string, string> = {};
  const inlinedAssets: Record<string, string> = {};
  const budgetState = { usedBytes: 0 };

  // 1. Inline local relative <link rel="stylesheet" href="...">
  const linkTagRe = /<link\b[^>]*>/gi;
  let linkMatch: RegExpExecArray | null;
  while ((linkMatch = linkTagRe.exec(content)) !== null) {
    const tag = linkMatch[0];
    const relMatch = /\brel\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i.exec(tag);
    const relVal = (relMatch?.[1] || relMatch?.[2] || relMatch?.[3] || "").toLowerCase();
    const hrefMatch = /\bhref\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s>]+))/i.exec(tag);
    const rawHref = (hrefMatch?.[1] || hrefMatch?.[2] || hrefMatch?.[3] || "").trim();
    if (!rawHref) continue;
    const isStylesheet =
      relVal.split(/\s+/).includes("stylesheet") || /\.css(?:[?#].*)?$/i.test(rawHref);
    if (!isStylesheet || rawHref in inlinedStylesheets) continue;
    const resolvedCss = resolveSafeRelativeLocalFile(baseDir, rawHref);
    if (!resolvedCss || path.extname(resolvedCss).toLowerCase() !== ".css") continue;
    try {
      const cssStat = fs.statSync(resolvedCss);
      if (cssStat.size <= MAX_HTML_CSS_BYTES && budgetState.usedBytes + cssStat.size <= MAX_HTML_BUNDLE_BYTES) {
        const cssRaw = fs.readFileSync(resolvedCss, "utf8");
        budgetState.usedBytes += cssStat.size;
        inlinedStylesheets[rawHref] = inlineCssLocalUrls(cssRaw, path.dirname(resolvedCss), budgetState);
      }
    } catch {
      // skip unreadable css
    }
  }

  // 2. Inline local relative images / fonts referenced in src / href / poster / url(...)
  const candidateRefs = new Set<string>();
  const attrRe = /\b(?:src|href|poster)\s*=\s*(?:"([^"]+)"|'([^']+)'|([^\s>"']+))/gi;
  let attrMatch: RegExpExecArray | null;
  while ((attrMatch = attrRe.exec(content)) !== null) {
    const ref = (attrMatch[1] || attrMatch[2] || attrMatch[3] || "").trim();
    if (ref) candidateRefs.add(ref);
  }
  const cssUrlRe = /url\(\s*(['"]?)([^'")]+)\1\s*\)/gi;
  let urlMatch: RegExpExecArray | null;
  while ((urlMatch = cssUrlRe.exec(content)) !== null) {
    const ref = (urlMatch[2] || "").trim();
    if (ref) candidateRefs.add(ref);
  }

  for (const rawRef of candidateRefs) {
    if (rawRef in inlinedAssets || rawRef in inlinedStylesheets) continue;
    const resolvedAsset = resolveSafeRelativeLocalFile(baseDir, rawRef);
    if (!resolvedAsset) continue;
    const ext = path.extname(resolvedAsset).toLowerCase();
    if (!ALLOWED_HTML_ASSET_EXTS.has(ext)) continue;
    try {
      const ast = fs.statSync(resolvedAsset);
      if (ast.size > MAX_HTML_ASSET_BYTES || budgetState.usedBytes + ast.size > MAX_HTML_BUNDLE_BYTES) {
        continue;
      }
      const abuf = fs.readFileSync(resolvedAsset);
      budgetState.usedBytes += abuf.byteLength;
      const mime = getHtmlAssetMime(ext);
      inlinedAssets[rawRef] = `data:${mime};base64,${abuf.toString("base64")}`;
    } catch {
      // skip unreadable asset
    }
  }

  return {
    filePath,
    fileName: path.basename(filePath),
    content,
    eol,
    hasBom,
    sha256,
    mtimeMs: st.mtimeMs,
    sizeBytes: st.size,
    inlinedStylesheets,
    inlinedAssets,
  };
}

function readSingleHtmlAssetSync(htmlFilePath: string, relSrc: string) {
  const cleanHtml = cleanUserPath(htmlFilePath);
  assertAllowedExt(cleanHtml, ALLOWED_HTML_EXTS);
  const baseDir = path.dirname(cleanHtml);
  const resolved = resolveSafeRelativeLocalFile(baseDir, relSrc);
  if (!resolved) {
    return { ok: false, error: `Asset not found or external: ${relSrc}` };
  }
  const ext = path.extname(resolved).toLowerCase();
  if (ext === ".css") {
    const st = fs.statSync(resolved);
    if (st.size > MAX_HTML_CSS_BYTES) {
      return { ok: false, error: "Stylesheet exceeds 2 MiB inline limit." };
    }
    const rawCss = fs.readFileSync(resolved, "utf8");
    const cssText = inlineCssLocalUrls(rawCss, path.dirname(resolved), { usedBytes: 0 });
    return { ok: true, kind: "css", cssText, sizeBytes: st.size };
  }
  if (!ALLOWED_HTML_ASSET_EXTS.has(ext)) {
    return { ok: false, error: `Unsupported HTML asset extension: ${ext}` };
  }
  const st = fs.statSync(resolved);
  if (st.size > MAX_HTML_ASSET_BYTES) {
    return { ok: false, error: `Asset exceeds 6 MiB limit (${st.size} bytes).` };
  }
  const buf = fs.readFileSync(resolved);
  return {
    ok: true,
    kind: "asset",
    dataUrl: `data:${getHtmlAssetMime(ext)};base64,${buf.toString("base64")}`,
    sizeBytes: st.size,
  };
}

async function resolveHtmlResourceAsync(opts: {
  filename: string;
  contentSha256: string;
  normalizedSha256?: string;
  sizeBytes?: number;
  resourceUri?: string;
  contentUri?: string;
}) {
  const targetName = path.basename((opts.filename || "").trim());
  const rawHash = (opts.contentSha256 || "").trim().toLowerCase();
  const normHash = (opts.normalizedSha256 || "").trim().toLowerCase();

  for (const rawU of [opts.resourceUri, opts.contentUri]) {
    const local = tryExtractLocalPathFromUri(rawU, ALLOWED_HTML_EXTS);
    if (!local) continue;
    try {
      const st = fs.statSync(local);
      const buf = fs.readFileSync(local);
      const fileSha = sha256Buffer(buf);
      const fileNormSha = sha256NormalizedText(buf);
      const hashOk =
        (!rawHash && !normHash) ||
        fileSha === rawHash ||
        fileNormSha === normHash ||
        fileNormSha === rawHash;
      if (hashOk) {
        rememberRecentDir(local);
        const dir = path.dirname(local);
        const entry: WorkspaceFileEntry = {
          path: local,
          fileUri: pathToFileURL(local).href,
          name: path.basename(local),
          ext: path.extname(local).toLowerCase(),
          category: "html",
          dir,
          shortDir: makeShortDir(dir),
          relPath: path.basename(local),
          rootDir: dir,
          isArchive: isArchiveOrBackupPath(local),
          sizeBytes: st.size,
          mtimeMs: st.mtimeMs,
          mtimeIso: new Date(st.mtimeMs).toISOString(),
          sha256: fileSha,
        };
        return { exactMatches: [entry], nameOnlyMatches: [], resolvedBy: "fileUri" };
      }
    } catch {
      // fall through
    }
  }

  const activeWorkspaceRoots = await getActiveWorkspaceRoots();
  const pinnedDir = loadPinnedDir();
  const wsRootsLower = activeWorkspaceRoots.map((r) => path.resolve(r).toLowerCase());

  const hotWorkspaces = activeWorkspaceRoots.slice(0, 5);
  const olderWorkspaces = activeWorkspaceRoots.slice(5);

  const tier1Hot = dedupeRootList([
    ...[...recentOpenedDirs].map((dir) => ({ dir, maxDepth: 6 })),
    ...(pinnedDir ? [{ dir: pinnedDir, maxDepth: 7 }] : []),
    ...expandWorkspaceWithSiblingParents(hotWorkspaces, 7, 4),
    ...(!isPluginOrInternalCwd(process.cwd()) ? [{ dir: process.cwd(), maxDepth: 6 }] : []),
  ]);

  const seenPaths = new Set<string>();
  const exactMatches: WorkspaceFileEntry[] = [];
  const nameOnlyMatches: WorkspaceFileEntry[] = [];

  const classify = (list: WorkspaceFileEntry[]) => {
    const ordered = [...list].sort((a, b) => {
      const aExact = typeof opts.sizeBytes === "number" && a.sizeBytes === opts.sizeBytes ? 0 : 1;
      const bExact = typeof opts.sizeBytes === "number" && b.sizeBytes === opts.sizeBytes ? 0 : 1;
      return aExact - bExact;
    });
    for (const item of ordered) {
      const key = item.path.toLowerCase();
      if (seenPaths.has(key)) continue;
      seenPaths.add(key);
      if (!isSizePlausibleForTextHash(item.sizeBytes, opts.sizeBytes)) {
        nameOnlyMatches.push(item);
        continue;
      }
      try {
        const buf = fs.readFileSync(item.path);
        const fileRawSha = sha256Buffer(buf);
        const enriched: WorkspaceFileEntry = { ...item, sha256: fileRawSha };
        let matched = rawHash !== "" && fileRawSha === rawHash;
        if (!matched && (normHash || rawHash)) {
          const fileNormSha = sha256NormalizedText(buf);
          if ((normHash && fileNormSha === normHash) || (rawHash && fileNormSha === rawHash)) {
            matched = true;
          }
        }
        if (matched) exactMatches.push(enriched);
        else nameOnlyMatches.push(enriched);
      } catch {
        // ignore unreadable
      }
    }
  };

  if (tier1Hot.length > 0) {
    classify(
      scanRootsForWorkspaceFiles(tier1Hot, {
        category: "html",
        exactFilename: targetName,
        maxCollect: 200,
        budgetMs: 2000,
      }).files
    );
  }

  if (exactMatches.length === 0 && olderWorkspaces.length > 0) {
    const olderRoots = dedupeRootList(olderWorkspaces.map((dir) => ({ dir, maxDepth: 6 })));
    classify(
      scanRootsForWorkspaceFiles(olderRoots, {
        category: "html",
        exactFilename: targetName,
        maxCollect: 120,
        budgetMs: 1400,
      }).files
    );
  }

  if (exactMatches.length === 0) {
    const broadRoots = dedupeRootList(getBroadSearchRoots());
    classify(
      scanRootsForWorkspaceFiles(broadRoots, {
        category: "html",
        exactFilename: targetName,
        maxCollect: 100,
        budgetMs: 1500,
      }).files
    );
  }

  if (exactMatches.length === 0 && targetName) {
    const driveRoots = dedupeRootList(getSafeLocalDriveShallowRoots());
    classify(
      scanRootsForWorkspaceFiles(driveRoots, {
        category: "html",
        exactFilename: targetName,
        maxCollect: 80,
        budgetMs: 2800,
        maxDirsPerRoot: 800,
      }).files
    );
  }

  const sortMatches = (list: WorkspaceFileEntry[]) => {
    list.sort((a, b) => {
      if (a.isArchive !== b.isArchive) return a.isArchive ? 1 : -1;
      const aInWs = wsRootsLower.some((r) => a.path.toLowerCase().startsWith(r));
      const bInWs = wsRootsLower.some((r) => b.path.toLowerCase().startsWith(r));
      if (aInWs !== bInWs) return aInWs ? -1 : 1;
      return b.mtimeMs - a.mtimeMs;
    });
  };

  sortMatches(exactMatches);
  sortMatches(nameOnlyMatches);
  if (exactMatches.length === 1) {
    rememberRecentDir(exactMatches[0].path);
  }

  return {
    exactMatches,
    nameOnlyMatches: nameOnlyMatches.slice(0, 20),
    resolvedBy: "hash",
  };
}

function statHtmlFileSync(rawPath: string) {
  const filePath = cleanUserPath(rawPath);
  assertAllowedExt(filePath, ALLOWED_HTML_EXTS);
  if (!fs.existsSync(filePath)) {
    return { exists: false, mtimeMs: 0, sizeBytes: 0, sha256: "" };
  }
  const st = fs.statSync(filePath);
  if (!st.isFile()) {
    return { exists: false, mtimeMs: 0, sizeBytes: 0, sha256: "" };
  }
  const buf = fs.readFileSync(filePath);
  return {
    exists: true,
    mtimeMs: st.mtimeMs,
    sizeBytes: st.size,
    sha256: sha256Buffer(buf),
  };
}

function writeHtmlFileSync(opts: {
  filePath: string;
  content: string;
  eol?: "crlf" | "lf";
  hasBom?: boolean;
  expectedSha256?: string;
  forceOverwrite?: boolean;
}) {
  const requestedPath = cleanUserPath(opts.filePath);
  assertAllowedExt(requestedPath, ALLOWED_HTML_EXTS);
  if (!fs.existsSync(requestedPath)) {
    throw new Error(`Refusing to write: target HTML file does not exist (${requestedPath}).`);
  }
  const filePath = fs.realpathSync(requestedPath);
  assertAllowedExt(filePath, ALLOWED_HTML_EXTS);
  const existingStat = fs.statSync(filePath);
  if (!existingStat.isFile()) {
    throw new Error(`Target path is not a file: ${filePath}`);
  }

  if (opts.expectedSha256 && !opts.forceOverwrite) {
    const diskBuf = fs.readFileSync(filePath);
    const diskSha256 = sha256Buffer(diskBuf);
    if (diskSha256 !== opts.expectedSha256.toLowerCase()) {
      return {
        ok: false,
        conflict: true,
        diskSha256,
        diskMtimeMs: existingStat.mtimeMs,
      };
    }
  }

  const normalized = opts.content.replace(/\r\n/g, "\n");
  const finalText = opts.eol === "crlf" ? normalized.replace(/\n/g, "\r\n") : normalized;
  const bodyBuf = Buffer.from(finalText, "utf8");
  const outBuf = opts.hasBom ? Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), bodyBuf]) : bodyBuf;

  const dir = path.dirname(filePath);
  const base = path.basename(filePath);
  const tmpPath = path.join(dir, `.${base}.ovtmp_${crypto.randomBytes(6).toString("hex")}`);
  fs.writeFileSync(tmpPath, outBuf);
  try {
    fs.renameSync(tmpPath, filePath);
  } catch (renameErr) {
    try {
      fs.writeFileSync(filePath, outBuf);
    } catch {
      throw renameErr;
    } finally {
      try {
        if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
      } catch {
        // ignore
      }
    }
  }

  const afterStat = fs.statSync(filePath);
  const sha256 = sha256Buffer(outBuf);
  return {
    ok: true,
    conflict: false,
    sha256,
    mtimeMs: afterStat.mtimeMs,
    sizeBytes: afterStat.size,
  };
}

const RESOURCES = [
  {
    uri: DOCX_UI_URI,
    name: "Word Document Viewer",
    description: "Offline self-contained Microsoft Word (.docx/.doc) viewer for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "docx-viewer.html"),
  },
  {
    uri: XLSX_UI_URI,
    name: "Excel Spreadsheet Viewer",
    description: "Offline self-contained Microsoft Excel (.xlsx/.xlsm/.xls) viewer for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "xlsx-viewer.html"),
  },
  {
    uri: PPT_UI_URI,
    name: "PowerPoint Presentation Viewer",
    description: "Offline Microsoft PowerPoint (.pptx/.ppt) high-fidelity slide viewer for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "ppt-viewer.html"),
  },
  {
    uri: MD_UI_URI,
    name: "Markdown Live Editor",
    description: "Offline WYSIWYG Markdown (.md/.markdown) live editor with offline KaTeX and byte-lossless save for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "md-viewer.html"),
  },
  {
    uri: HTML_UI_URI,
    name: "HTML Page Viewer",
    description: "Offline Shadow-DOM isolated HTML (.html/.htm) viewer & live split source editor with local CSS/image inlining for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "html-viewer.html"),
  },
];

const APP_ONLY_META = {
  ui: { visibility: ["app"] },
};

const FILE_INPUT_SCHEMA = {
  type: "object",
  properties: {
    file: {
      type: "object",
      properties: {
        name: { type: "string" },
        resourceUri: { type: "string" },
      },
    },
  },
};

const TOOLS = [
  {
    name: "view_docx",
    title: "Word Document Viewer",
    description: "Preview Microsoft Word (.docx, .doc) documents inside Antigravity's side panel.",
    inputSchema: FILE_INPUT_SCHEMA,
    _meta: {
      ui: { resourceUri: DOCX_UI_URI },
      "ui/resourceUri": DOCX_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Word Document Viewer",
            extensions: [".docx", ".doc"],
          },
        ],
      },
    },
  },
  {
    name: "view_xlsx",
    title: "Excel Spreadsheet Viewer",
    description: "Preview Microsoft Excel (.xlsx, .xlsm, .xls) workbooks inside Antigravity's side panel.",
    inputSchema: FILE_INPUT_SCHEMA,
    _meta: {
      ui: { resourceUri: XLSX_UI_URI },
      "ui/resourceUri": XLSX_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Excel Spreadsheet Viewer",
            extensions: [".xlsx", ".xlsm", ".xls"],
          },
        ],
      },
    },
  },
  {
    name: "view_ppt",
    title: "PowerPoint Presentation Viewer",
    description: "Preview Microsoft PowerPoint (.pptx, .ppt) presentations inside Antigravity's side panel.",
    inputSchema: FILE_INPUT_SCHEMA,
    _meta: {
      ui: { resourceUri: PPT_UI_URI },
      "ui/resourceUri": PPT_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "PowerPoint Viewer",
            extensions: [".pptx", ".ppt"],
          },
        ],
      },
    },
  },
  {
    name: "view_md",
    title: "Markdown Live Editor",
    description: "Render and directly WYSIWYG-edit Markdown (.md, .markdown) files inside Antigravity's side panel with offline KaTeX math and byte-lossless auto-save.",
    inputSchema: {
      type: "object",
      properties: {
        file: {
          type: "object",
          properties: {
            name: { type: "string" },
            resourceUri: { type: "string" },
          },
        },
        filePath: {
          type: "string",
          description: "Optional local path to a .md or .markdown file to open in the side pane.",
        },
      },
    },
    _meta: {
      ui: { resourceUri: MD_UI_URI },
      "ui/resourceUri": MD_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Markdown 实时编辑",
            extensions: [".md", ".markdown"],
          },
          {
            type: "aux_pane",
            title: "Markdown 实时编辑",
          },
        ],
      },
    },
  },
  {
    name: "view_html",
    title: "HTML Page Viewer",
    description: "Render and inspect local HTML (.html, .htm) pages inside Antigravity's side panel with offline local CSS/image inlining, live split source editing, and 1-click system browser launch.",
    inputSchema: {
      type: "object",
      properties: {
        file: {
          type: "object",
          properties: {
            name: { type: "string" },
            resourceUri: { type: "string" },
          },
        },
        filePath: {
          type: "string",
          description: "Optional local path to an .html or .htm file to open in the side pane.",
        },
      },
    },
    _meta: {
      ui: { resourceUri: HTML_UI_URI },
      "ui/resourceUri": HTML_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "HTML 页面预览",
            extensions: [".html", ".htm"],
          },
          {
            type: "aux_pane",
            title: "HTML 页面预览",
          },
        ],
      },
    },
  },
  {
    name: "ov_locate_file",
    title: "Locate local Office file",
    description: "App-only helper to locate matching local Office files with workspace/pinned-folder scoping and size filtering.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        customPath: { type: "string" },
        scope: { type: "string", enum: ["auto", "all"] },
        minSizeBytes: { type: "number" },
      },
      required: ["filename"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_set_pinned_dir",
    title: "Pin or clear preferred project directory",
    description: "App-only helper to pin a local project folder so large-file lookups search only that project first.",
    inputSchema: {
      type: "object",
      properties: {
        dir: { type: ["string", "null"] },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_read_file_chunk",
    title: "Read Office file chunk",
    description: "App-only chunked reader for large (>10 MiB) Office files.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        offset: { type: "number" },
        chunkSize: { type: "number" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_stage_temp_chunk",
    title: "Stage temporary Office chunk",
    description: "App-only helper to stage in-memory Office bytes into local cache for local Office COM rendering.",
    inputSchema: {
      type: "object",
      properties: {
        token: { type: "string" },
        ext: { type: "string" },
        base64: { type: "string" },
        reset: { type: "boolean" },
      },
      required: ["token", "base64"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_docx_to_pdf",
    title: "Convert Word (.docx/.doc) to high-fidelity PDF via Microsoft Word or LibreOffice",
    description: "App-only helper to convert a Word document via local Word COM (with LibreOffice fallback) to cached PDF.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
        saveBesideOriginal: { type: "boolean" },
        forceRefresh: { type: "boolean" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_doc_to_docx",
    title: "Convert legacy .doc to cached .docx via Microsoft Word or LibreOffice",
    description: "App-only helper to convert legacy .doc to cached .docx for inline preview.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
        forceRefresh: { type: "boolean" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_render_ppt_slides",
    title: "Render PowerPoint slides to cached high-res PNGs via PowerPoint COM",
    description: "App-only helper to render .pptx/.ppt slides to cached PNGs plus text and speaker notes.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
        forceRefresh: { type: "boolean" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_get_ppt_slide",
    title: "Fetch one rendered PowerPoint slide image",
    description: "App-only helper returning a cached slide PNG as base64.",
    inputSchema: {
      type: "object",
      properties: {
        cacheKey: { type: "string" },
        index: { type: "number" },
      },
      required: ["cacheKey", "index"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_ppt_to_pdf",
    title: "Convert PowerPoint (.pptx/.ppt) to high-fidelity PDF via PowerPoint COM",
    description: "App-only helper to convert a PowerPoint deck to cached PDF for native side-pane preview.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
        saveBesideOriginal: { type: "boolean" },
        forceRefresh: { type: "boolean" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_metafiles",
    title: "Convert WMF/EMF metafiles (MathType equations) to high-DPI PNGs",
    description: "App-only batch converter turning Windows WMF/EMF vector previews inside .docx into crisp transparent PNGs.",
    inputSchema: {
      type: "object",
      properties: {
        items: {
          type: "array",
          items: {
            type: "object",
            properties: {
              id: { type: "string" },
              ext: { type: "string" },
              base64: { type: "string" },
              widthPt: { type: "number" },
              heightPt: { type: "number" },
            },
            required: ["id", "ext", "base64"],
          },
        },
      },
      required: ["items"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_open_external",
    title: "Open Office, PDF, or Markdown file externally",
    description: "App-only helper to open a local Office, PDF, or Markdown file in the user's default system application.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_list_markdown_files",
    title: "List local Markdown files in workspace",
    description: "App-only helper to list .md/.markdown files in active workspace roots, pinned directory, or a custom folder.",
    inputSchema: {
      type: "object",
      properties: {
        customPath: { type: "string" },
        query: { type: "string" },
        limit: { type: "number" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_resolve_markdown_resource",
    title: "Resolve host Markdown resource to local disk path",
    description: "App-only helper to match an antigravity-file:// Markdown payload to local disk path(s) by filename and SHA-256.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        contentSha256: { type: "string" },
        normalizedSha256: { type: "string" },
        sizeBytes: { type: "number" },
        resourceUri: { type: "string" },
        contentUri: { type: "string" },
      },
      required: ["filename", "contentSha256"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_read_markdown_file",
    title: "Read local Markdown file with encoding metadata",
    description: "App-only helper to read a local .md/.markdown file along with BOM, EOL style, and raw SHA-256.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_stat_markdown_file",
    title: "Stat local Markdown file for external change polling",
    description: "App-only lightweight stat and SHA-256 check for external Markdown file updates.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_write_markdown_file",
    title: "Write local Markdown file atomically with optimistic lock",
    description: "App-only atomic Markdown writer preserving EOL/BOM with SHA-256 conflict detection.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        content: { type: "string" },
        eol: { type: "string", enum: ["crlf", "lf"] },
        hasBom: { type: "boolean" },
        expectedSha256: { type: "string" },
        forceOverwrite: { type: "boolean" },
      },
      required: ["filePath", "content"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_read_markdown_image",
    title: "Read relative local image referenced by Markdown file",
    description: "App-only helper returning a data URL for a local relative image beside a Markdown document.",
    inputSchema: {
      type: "object",
      properties: {
        mdFilePath: { type: "string" },
        relSrc: { type: "string" },
      },
      required: ["mdFilePath", "relSrc"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_list_workspace_files",
    title: "Live scan workspace and sibling directories for supported files",
    description: "App-only zero-cache live disk scanner listing Word, Excel, PowerPoint, Markdown, HTML, and PDF files.",
    inputSchema: {
      type: "object",
      properties: {
        category: {
          type: "string",
          enum: ["docx", "xlsx", "ppt", "md", "html", "pdf", "all"],
        },
        customPath: { type: "string" },
        hintPath: { type: "string" },
        query: { type: "string" },
        limit: { type: "number" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_resolve_html_resource",
    title: "Resolve host HTML resource to local disk path",
    description: "App-only helper matching an antigravity-file:// HTML payload to local disk path(s) by filename and SHA-256.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        contentSha256: { type: "string" },
        normalizedSha256: { type: "string" },
        sizeBytes: { type: "number" },
        resourceUri: { type: "string" },
        contentUri: { type: "string" },
      },
      required: ["filename", "contentSha256"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_read_html_bundle",
    title: "Read local HTML file with inlined relative stylesheets and assets",
    description: "App-only helper reading a local .html/.htm file along with relative local CSS and image data URIs.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_read_html_asset",
    title: "Read a single relative local CSS or image asset for an HTML file",
    description: "App-only on-demand asset loader for live split HTML editing.",
    inputSchema: {
      type: "object",
      properties: {
        htmlFilePath: { type: "string" },
        relSrc: { type: "string" },
      },
      required: ["htmlFilePath", "relSrc"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_stat_html_file",
    title: "Stat local HTML file for external change polling",
    description: "App-only lightweight stat and SHA-256 check for external HTML file updates.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_write_html_file",
    title: "Write local HTML file atomically with optimistic lock",
    description: "App-only atomic HTML writer preserving EOL/BOM with SHA-256 conflict detection.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        content: { type: "string" },
        eol: { type: "string", enum: ["crlf", "lf"] },
        hasBom: { type: "boolean" },
        expectedSha256: { type: "string" },
        forceOverwrite: { type: "boolean" },
      },
      required: ["filePath", "content"],
    },
    _meta: APP_ONLY_META,
  },
];

const server = new Server(
  {
    name: "office-viewer",
    version: "1.8.1",
  },
  {
    capabilities: {
      tools: {},
      resources: {},
    },
  }
);

server.setRequestHandler(ListToolsRequestSchema, async () => {
  return { tools: TOOLS };
});

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: rawArgs } = request.params;
  const args = (rawArgs && typeof rawArgs === "object" ? rawArgs : {}) as Record<string, unknown>;

  try {
    if (name === "view_docx" || name === "view_xlsx" || name === "view_ppt") {
      const fileArg =
        args.file && typeof args.file === "object"
          ? (args.file as { name?: string; resourceUri?: string })
          : null;
      const fallbackLabel =
        name === "view_docx" ? "document.docx" : name === "view_xlsx" ? "workbook.xlsx" : "presentation.pptx";
      const viewerTitle =
        name === "view_docx"
          ? "Word Document Viewer"
          : name === "view_xlsx"
          ? "Excel Spreadsheet Viewer"
          : "PowerPoint Viewer";
      return {
        content: [{ type: "text", text: `Opened ${fileArg?.name || fallbackLabel} in ${viewerTitle}.` }],
        structuredContent: { file: fileArg },
      };
    }

    if (name === "view_md") {
      const fileArg =
        args.file && typeof args.file === "object"
          ? (args.file as { name?: string; resourceUri?: string })
          : null;
      const filePath = typeof args.filePath === "string" && args.filePath.trim() ? args.filePath.trim() : null;
      const label = fileArg?.name || (filePath ? path.basename(filePath) : "Markdown workspace picker");
      return {
        content: [{ type: "text", text: `Opened ${label} in Markdown Live Editor.` }],
        structuredContent: { file: fileArg, filePath },
      };
    }

    if (name === "view_html") {
      const fileArg =
        args.file && typeof args.file === "object"
          ? (args.file as { name?: string; resourceUri?: string })
          : null;
      const filePath = typeof args.filePath === "string" && args.filePath.trim() ? args.filePath.trim() : null;
      const label = fileArg?.name || (filePath ? path.basename(filePath) : "HTML workspace picker");
      return {
        content: [{ type: "text", text: `Opened ${label} in HTML Page Viewer.` }],
        structuredContent: { file: fileArg, filePath },
      };
    }

    if (name === "ov_list_workspace_files") {
      const rawCat = typeof args.category === "string" ? args.category : "all";
      const validCats = new Set(["docx", "xlsx", "ppt", "md", "html", "pdf", "all"]);
      const category = (validCats.has(rawCat) ? rawCat : "all") as WorkspaceFileCategory | "all";
      const customPath = typeof args.customPath === "string" ? args.customPath : undefined;
      const hintPath = typeof args.hintPath === "string" ? args.hintPath : undefined;
      const query = typeof args.query === "string" ? args.query : undefined;
      const limit = typeof args.limit === "number" ? args.limit : undefined;
      const res = await listWorkspaceFilesAsync({ category, customPath, hintPath, query, limit });
      return {
        content: [{ type: "text", text: `Listed ${res.files.length} workspace file(s) (category=${category}).` }],
        structuredContent: res,
      };
    }

    if (name === "ov_resolve_html_resource") {
      const filename = typeof args.filename === "string" ? args.filename : "";
      const contentSha256 = typeof args.contentSha256 === "string" ? args.contentSha256 : "";
      const normalizedSha256 = typeof args.normalizedSha256 === "string" ? args.normalizedSha256 : undefined;
      const sizeBytes = typeof args.sizeBytes === "number" ? args.sizeBytes : undefined;
      const resourceUri = typeof args.resourceUri === "string" ? args.resourceUri : undefined;
      const contentUri = typeof args.contentUri === "string" ? args.contentUri : undefined;
      const res = await resolveHtmlResourceAsync({
        filename,
        contentSha256,
        normalizedSha256,
        sizeBytes,
        resourceUri,
        contentUri,
      });
      return {
        content: [{ type: "text", text: `Resolved ${res.exactMatches.length} HTML match(es) for ${filename}.` }],
        structuredContent: res,
      };
    }

    if (name === "ov_read_html_bundle") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const res = readHtmlBundleSync(rawPath);
      rememberRecentDir(res.filePath);
      return {
        content: [{ type: "text", text: `Read HTML bundle ${res.fileName} (${res.sizeBytes} bytes).` }],
        structuredContent: res,
      };
    }

    if (name === "ov_read_html_asset") {
      const htmlFilePath = typeof args.htmlFilePath === "string" ? args.htmlFilePath : "";
      const relSrc = typeof args.relSrc === "string" ? args.relSrc : "";
      const res = readSingleHtmlAssetSync(htmlFilePath, relSrc);
      return {
        content: [{ type: "text", text: res.ok ? `Loaded HTML asset ${relSrc}` : res.error || "Asset load failed" }],
        structuredContent: res,
      };
    }

    if (name === "ov_stat_html_file") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const res = statHtmlFileSync(rawPath);
      return {
        content: [{ type: "text", text: res.exists ? `Exists (${res.sizeBytes} bytes)` : "Not found" }],
        structuredContent: res,
      };
    }

    if (name === "ov_write_html_file") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      const content = typeof args.content === "string" ? args.content : null;
      if (!rawPath) throw new Error("filePath is required.");
      if (content === null) throw new Error("content is required.");
      const eol = args.eol === "crlf" ? "crlf" : "lf";
      const hasBom = Boolean(args.hasBom);
      const expectedSha256 = typeof args.expectedSha256 === "string" ? args.expectedSha256 : undefined;
      const forceOverwrite = Boolean(args.forceOverwrite);
      const res = writeHtmlFileSync({
        filePath: rawPath,
        content,
        eol,
        hasBom,
        expectedSha256,
        forceOverwrite,
      });
      return {
        content: [
          {
            type: "text",
            text: res.ok
              ? `Saved ${path.basename(rawPath)} (${res.sizeBytes} bytes).`
              : `Write conflict detected for ${path.basename(rawPath)}.`,
          },
        ],
        structuredContent: res,
      };
    }

    if (name === "ov_list_markdown_files") {
      const customPath = typeof args.customPath === "string" ? args.customPath : undefined;
      const query = typeof args.query === "string" ? args.query : undefined;
      const limit = typeof args.limit === "number" ? args.limit : undefined;
      const res = await listMarkdownFilesAsync({ customPath, query, limit });
      return {
        content: [{ type: "text", text: `Listed ${res.files.length} Markdown file(s).` }],
        structuredContent: res,
      };
    }

    if (name === "ov_resolve_markdown_resource") {
      const filename = typeof args.filename === "string" ? args.filename : "";
      const contentSha256 = typeof args.contentSha256 === "string" ? args.contentSha256 : "";
      const normalizedSha256 = typeof args.normalizedSha256 === "string" ? args.normalizedSha256 : undefined;
      const sizeBytes = typeof args.sizeBytes === "number" ? args.sizeBytes : undefined;
      const resourceUri = typeof args.resourceUri === "string" ? args.resourceUri : undefined;
      const contentUri = typeof args.contentUri === "string" ? args.contentUri : undefined;
      const res = await resolveMarkdownResourceAsync({
        filename,
        contentSha256,
        normalizedSha256,
        sizeBytes,
        resourceUri,
        contentUri,
      });
      return {
        content: [{ type: "text", text: `Resolved ${res.exactMatches.length} exact match(es) for ${filename}.` }],
        structuredContent: res,
      };
    }

    if (name === "ov_read_markdown_file") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const res = readMarkdownFileSync(rawPath);
      rememberRecentDir(res.filePath);
      return {
        content: [{ type: "text", text: `Read ${res.fileName} (${res.sizeBytes} bytes, ${res.eol}).` }],
        structuredContent: res,
      };
    }

    if (name === "ov_stat_markdown_file") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const res = statMarkdownFileSync(rawPath);
      return {
        content: [{ type: "text", text: res.exists ? `Exists (${res.sizeBytes} bytes)` : "Not found" }],
        structuredContent: res,
      };
    }

    if (name === "ov_write_markdown_file") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      const content = typeof args.content === "string" ? args.content : null;
      if (!rawPath) throw new Error("filePath is required.");
      if (content === null) throw new Error("content is required.");
      const eol = args.eol === "crlf" ? "crlf" : "lf";
      const hasBom = Boolean(args.hasBom);
      const expectedSha256 = typeof args.expectedSha256 === "string" ? args.expectedSha256 : undefined;
      const forceOverwrite = Boolean(args.forceOverwrite);
      const res = writeMarkdownFileSync({
        filePath: rawPath,
        content,
        eol,
        hasBom,
        expectedSha256,
        forceOverwrite,
      });
      return {
        content: [
          {
            type: "text",
            text: res.ok
              ? `Saved ${path.basename(rawPath)} (${res.sizeBytes} bytes).`
              : `Write conflict detected for ${path.basename(rawPath)}.`,
          },
        ],
        structuredContent: res,
      };
    }

    if (name === "ov_read_markdown_image") {
      const mdFilePath = typeof args.mdFilePath === "string" ? args.mdFilePath : "";
      const relSrc = typeof args.relSrc === "string" ? args.relSrc : "";
      const res = readMarkdownImageSync(mdFilePath, relSrc);
      return {
        content: [{ type: "text", text: res.ok ? `Loaded image ${relSrc}` : res.error || "Image load failed" }],
        structuredContent: res,
      };
    }

    if (name === "ov_locate_file") {
      const filename = typeof args.filename === "string" ? args.filename : "";
      const customPath = typeof args.customPath === "string" ? args.customPath : undefined;
      const scope = args.scope === "all" ? "all" : "auto";
      const minSizeBytes =
        typeof args.minSizeBytes === "number" && Number.isFinite(args.minSizeBytes)
          ? args.minSizeBytes
          : undefined;
      const result = await locateFilesAsync({ filename, customPath, scope, minSizeBytes });
      return {
        content: [{ type: "text", text: `Found ${result.matches.length} matching file(s) (scope=${result.scopeUsed}).` }],
        structuredContent: result,
      };
    }

    if (name === "ov_set_pinned_dir") {
      const rawDir = typeof args.dir === "string" ? args.dir : null;
      const pinnedDir = savePinnedDir(rawDir);
      return {
        content: [{ type: "text", text: pinnedDir ? `Pinned directory: ${pinnedDir}` : "Cleared pinned directory." }],
        structuredContent: { pinnedDir },
      };
    }

    if (name === "ov_read_file_chunk") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const filePath = cleanUserPath(rawPath);
      assertAllowedExt(filePath, ALLOWED_OFFICE_EXTS);
      const st = fs.statSync(filePath);
      if (!st.isFile()) throw new Error("Target path is not a file.");
      rememberRecentDir(filePath);

      const offset = Math.max(0, Math.floor(Number(args.offset) || 0));
      const reqSize = Math.floor(Number(args.chunkSize) || MAX_CHUNK_BYTES);
      const chunkSize = Math.max(4096, Math.min(MAX_CHUNK_BYTES, reqSize));
      const remaining = Math.max(0, st.size - offset);
      const toRead = Math.min(chunkSize, remaining);

      const buf = Buffer.alloc(toRead);
      if (toRead > 0) {
        const fd = fs.openSync(filePath, "r");
        try {
          fs.readSync(fd, buf, 0, toRead, offset);
        } finally {
          fs.closeSync(fd);
        }
      }
      const nextOffset = offset + toRead;
      return {
        content: [{ type: "text", text: `Read ${toRead} bytes from offset ${offset}.` }],
        structuredContent: {
          filePath,
          fileName: path.basename(filePath),
          totalSize: st.size,
          offset,
          bytesRead: toRead,
          nextOffset,
          done: nextOffset >= st.size,
          base64: buf.toString("base64"),
        },
      };
    }

    if (name === "ov_stage_temp_chunk") {
      const token = typeof args.token === "string" ? args.token : "";
      const base64 = typeof args.base64 === "string" ? args.base64 : "";
      const reset = Boolean(args.reset);
      const rawExt = typeof args.ext === "string" ? args.ext.toLowerCase().trim() : ".docx";
      const ext = ALLOWED_OFFICE_EXTS.has(rawExt) ? rawExt : ".docx";
      if (!/^[a-f0-9]{12,40}$/i.test(token)) {
        throw new Error("Invalid staging token.");
      }
      ensureCacheDirs();
      const tmpPath = path.join(TMP_DIR, `stage_${token}${ext}`);
      const buf = Buffer.from(base64, "base64");
      if (reset) {
        fs.writeFileSync(tmpPath, buf);
      } else {
        fs.appendFileSync(tmpPath, buf);
      }
      const st = fs.statSync(tmpPath);
      return {
        content: [{ type: "text", text: `Staged ${st.size} bytes.` }],
        structuredContent: { token, sizeBytes: st.size },
      };
    }

    if (name === "ov_convert_docx_to_pdf") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "document.docx";
      const saveBesideOriginal = Boolean(args.saveBesideOriginal);

      let srcPath = "";
      let cacheKey = "";
      let displayStemName = fileName;

      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".docx", ".doc"]));
        const st = fs.statSync(srcPath);
        if (!st.isFile()) throw new Error("Source Word file does not exist.");
        displayStemName = path.basename(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto.createHash("sha256").update(fileBuf).digest("hex").slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const dstPdf =
        saveBesideOriginal && rawPath
          ? path.join(path.dirname(srcPath), `${path.basename(srcPath, path.extname(srcPath))}.pdf`)
          : path.join(DEFAULT_CACHE_DIR, `${cacheKey}_${asciiSlug(displayStemName)}.pdf`);

      const forceRefresh = Boolean(args.forceRefresh);
      let cached = false;
      let engine = "cache";
      if (!forceRefresh && fs.existsSync(dstPdf) && fs.statSync(dstPdf).size > 0) {
        const srcMtime = fs.statSync(srcPath).mtimeMs;
        const dstMtime = fs.statSync(dstPdf).mtimeMs;
        if (!saveBesideOriginal || dstMtime >= srcMtime) {
          cached = true;
        }
      }

      try {
        if (!cached) {
          engine = await convertWordViaCom(srcPath, dstPdf, "pdf");
        }
      } finally {
        if (stagedToken && srcPath) {
          try {
            fs.unlinkSync(srcPath);
          } catch {
            // ignore
          }
        }
      }

      const pdfStat = fs.statSync(dstPdf);
      return {
        content: [{ type: "text", text: `PDF ready: ${dstPdf}` }],
        structuredContent: {
          pdfPath: dstPdf,
          pdfUri: pathToFileURL(dstPdf).href,
          sizeBytes: pdfStat.size,
          cached,
          engine,
        },
      };
    }

    if (name === "ov_convert_doc_to_docx") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "document.doc";

      let srcPath = "";
      let cacheKey = "";
      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".doc", ".docx"]));
        const st = fs.statSync(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`doc2docx_v2|${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update("doc2docx_v2|")
          .update(fileBuf)
          .digest("hex")
          .slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const dstDocx = path.join(DEFAULT_CACHE_DIR, `conv_${cacheKey}_${asciiSlug(fileName)}.docx`);
      const forceRefresh = Boolean(args.forceRefresh);
      let cached = false;
      let engine = "cache";
      try {
        if (!forceRefresh && fs.existsSync(dstDocx) && fs.statSync(dstDocx).size > 0) {
          cached = true;
        } else {
          engine = await convertWordViaCom(srcPath, dstDocx, "docx");
        }
      } finally {
        if (stagedToken && srcPath) {
          try {
            fs.unlinkSync(srcPath);
          } catch {
            // ignore
          }
        }
      }

      const st = fs.statSync(dstDocx);
      return {
        content: [{ type: "text", text: `Converted .doc to cached .docx: ${dstDocx}` }],
        structuredContent: {
          docxPath: dstDocx,
          sizeBytes: st.size,
          cached,
          engine,
        },
      };
    }

    if (name === "ov_render_ppt_slides") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "presentation.pptx";

      let srcPath = "";
      let cacheKey = "";
      let displayName = fileName;

      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".pptx", ".ppt"]));
        const st = fs.statSync(srcPath);
        if (!st.isFile()) throw new Error("Source PowerPoint file does not exist.");
        displayName = path.basename(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`ppt|${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto.createHash("sha256").update(fileBuf).digest("hex").slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const outDir = path.join(DEFAULT_CACHE_DIR, `ppt_${cacheKey}`);
      const manifestPath = path.join(outDir, "manifest.json");
      const forceRefresh = Boolean(args.forceRefresh);
      let cached = false;
      let manifest: PptManifest;

      try {
        if (!forceRefresh && fs.existsSync(manifestPath)) {
          manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8")) as PptManifest;
          cached = true;
        } else {
          manifest = await convertPptToSlidesViaCom(srcPath, outDir, cacheKey, displayName);
        }
      } finally {
        if (stagedToken && srcPath) {
          try {
            fs.unlinkSync(srcPath);
          } catch {
            // ignore
          }
        }
      }

      return {
        content: [{ type: "text", text: `Rendered ${manifest.slideCount} slides for ${displayName}.` }],
        structuredContent: {
          ...manifest,
          cached,
          sourcePath: rawPath ? srcPath : null,
        },
      };
    }

    if (name === "ov_get_ppt_slide") {
      const cacheKey = typeof args.cacheKey === "string" ? args.cacheKey : "";
      const index = Math.floor(Number(args.index) || 0);
      if (!/^[a-f0-9]{16}$/i.test(cacheKey)) {
        throw new Error("Invalid cacheKey.");
      }
      if (index < 1 || index > 2000) {
        throw new Error("Invalid slide index.");
      }
      const fname = `slide_${String(index).padStart(3, "0")}.png`;
      const pngPath = path.join(DEFAULT_CACHE_DIR, `ppt_${cacheKey}`, fname);
      if (!fs.existsSync(pngPath)) {
        throw new Error(`Slide image not found: ${fname}`);
      }
      const buf = fs.readFileSync(pngPath);
      return {
        content: [{ type: "text", text: `Slide ${index} (${buf.byteLength} bytes)` }],
        structuredContent: {
          index,
          mimeType: "image/png",
          sizeBytes: buf.byteLength,
          base64: buf.toString("base64"),
        },
      };
    }

    if (name === "ov_convert_ppt_to_pdf") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "presentation.pptx";
      const saveBesideOriginal = Boolean(args.saveBesideOriginal);

      let srcPath = "";
      let cacheKey = "";
      let displayStemName = fileName;

      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".pptx", ".ppt"]));
        const st = fs.statSync(srcPath);
        if (!st.isFile()) throw new Error("Source PowerPoint file does not exist.");
        displayStemName = path.basename(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`pptpdf|${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto.createHash("sha256").update(fileBuf).digest("hex").slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const dstPdf =
        saveBesideOriginal && rawPath
          ? path.join(path.dirname(srcPath), `${path.basename(srcPath, path.extname(srcPath))}.pdf`)
          : path.join(DEFAULT_CACHE_DIR, `${cacheKey}_${asciiSlug(displayStemName)}.pdf`);

      const forceRefresh = Boolean(args.forceRefresh);
      let cached = false;
      let engine = "cache";
      if (!forceRefresh && fs.existsSync(dstPdf) && fs.statSync(dstPdf).size > 0) {
        const srcMtime = fs.statSync(srcPath).mtimeMs;
        const dstMtime = fs.statSync(dstPdf).mtimeMs;
        if (!saveBesideOriginal || dstMtime >= srcMtime) {
          cached = true;
        }
      }

      try {
        if (!cached) {
          engine = await convertPptToPdfViaCom(srcPath, dstPdf);
        }
      } finally {
        if (stagedToken && srcPath) {
          try {
            fs.unlinkSync(srcPath);
          } catch {
            // ignore
          }
        }
      }

      const pdfStat = fs.statSync(dstPdf);
      return {
        content: [{ type: "text", text: `PPT PDF ready: ${dstPdf}` }],
        structuredContent: {
          pdfPath: dstPdf,
          pdfUri: pathToFileURL(dstPdf).href,
          sizeBytes: pdfStat.size,
          cached,
          engine,
        },
      };
    }

    if (name === "ov_convert_metafiles") {
      const rawItems = Array.isArray(args.items) ? (args.items as MetafileInput[]) : [];
      if (rawItems.length === 0) {
        return {
          content: [{ type: "text", text: "No metafiles provided." }],
          structuredContent: { results: [] },
        };
      }
      const results = await convertMetafilesBatchViaGdi(rawItems.slice(0, 60));
      const okCount = results.filter((r) => r.ok).length;
      return {
        content: [{ type: "text", text: `Converted ${okCount}/${results.length} metafiles to PNG.` }],
        structuredContent: { results },
      };
    }

    if (name === "ov_open_external") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const filePath = cleanUserPath(rawPath);
      assertAllowedExt(filePath, ALLOWED_OPEN_EXTS);
      if (!fs.existsSync(filePath)) throw new Error(`File not found: ${filePath}`);

      const cmd =
        process.platform === "win32"
          ? "explorer.exe"
          : process.platform === "darwin"
          ? "open"
          : "xdg-open";
      const child = spawn(cmd, [filePath], {
        detached: true,
        stdio: "ignore",
        windowsHide: true,
      });
      child.unref();

      return {
        content: [{ type: "text", text: `Launched externally: ${filePath}` }],
        structuredContent: { opened: true, filePath },
      };
    }

    return {
      isError: true,
      content: [{ type: "text", text: `Unknown tool: ${name}` }],
    };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return {
      isError: true,
      content: [{ type: "text", text: msg }],
      structuredContent: { error: msg },
    };
  }
});

server.setRequestHandler(ListResourcesRequestSchema, async () => {
  return {
    resources: RESOURCES.map(({ uri, name, description, mimeType }) => ({
      uri,
      name,
      description,
      mimeType,
      _meta: { ui: { prefersBorder: false } },
    })),
  };
});

server.setRequestHandler(ReadResourceRequestSchema, async (request) => {
  const { uri } = request.params;
  const match = RESOURCES.find((r) => r.uri === uri);
  if (!match) {
    throw new Error(`Resource not found: ${uri}`);
  }
  const html = fs.readFileSync(match.filePath, "utf8");
  return {
    contents: [
      {
        uri: match.uri,
        mimeType: match.mimeType,
        text: html,
        _meta: { ui: { prefersBorder: false } },
      },
    ],
  };
});

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error("[office-viewer] Fatal error:", err);
  process.exit(1);
});

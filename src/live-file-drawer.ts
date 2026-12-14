export type FileCategory = "docx" | "xlsx" | "ppt" | "md" | "html" | "pdf";

export interface WorkspaceFileEntry {
  path: string;
  fileUri: string;
  name: string;
  ext: string;
  category: FileCategory;
  dir: string;
  shortDir: string;
  relPath: string;
  rootDir: string;
  isArchive: boolean;
  sizeBytes: number;
  mtimeMs: number;
  mtimeIso: string;
}

export interface LiveFileDrawerOptions {
  category: Exclude<FileCategory, "pdf">;
  categoryLabel: string;
  containerEl: HTMLElement;
  toggleBtnEl: HTMLButtonElement;
  getCurrentPath: () => string | null;
  callTool: <T = Record<string, unknown>>(name: string, args: Record<string, unknown>) => Promise<T>;
  onSelectSameCategory: (entry: WorkspaceFileEntry) => void | Promise<void>;
  onOpenOtherInSidePane: (fileUri: string) => Promise<boolean>;
  onNotify?: (message: string, tone?: "info" | "warn" | "success") => void;
}

export interface LiveFileDrawerController {
  isOpen: () => boolean;
  setOpen: (open: boolean) => Promise<void>;
  refresh: () => Promise<WorkspaceFileEntry[]>;
  refreshIfOpen: () => Promise<void>;
  renderActiveHighlight: () => void;
}

const STYLE_ID = "ov-live-file-drawer-style";

function injectDrawerStyles() {
  if (document.getElementById(STYLE_ID)) return;
  const style = document.createElement("style");
  style.id = STYLE_ID;
  style.textContent = `
    .ov-files-backdrop {
      display: none;
    }
    .ov-files-drawer {
      width: 262px;
      flex-shrink: 0;
      background: var(--bg-secondary);
      border-right: 1px solid var(--border);
      display: flex;
      flex-direction: column;
      min-height: 0;
      z-index: 17;
      color: var(--text-primary);
    }
    @media (max-width: 680px) {
      .ov-files-drawer {
        position: absolute;
        left: 0;
        top: 0;
        bottom: 0;
        z-index: 19;
        box-shadow: 6px 0 24px rgba(0, 0, 0, 0.3);
      }
      .ov-files-backdrop.open {
        display: block;
        position: absolute;
        inset: 0;
        z-index: 18;
        background: rgba(0, 0, 0, 0.32);
      }
    }
    .ov-fd-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 4px;
      padding: 6px 8px;
      font-weight: 600;
      font-size: 12px;
      color: var(--text-secondary);
      border-bottom: 1px solid var(--border);
      background: var(--bg-primary);
      flex-shrink: 0;
    }
    .ov-fd-title {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      min-width: 0;
      white-space: nowrap;
    }
    .ov-fd-count {
      font-weight: 500;
      font-size: 11px;
      color: var(--text-secondary);
      font-variant-numeric: tabular-nums;
    }
    .ov-fd-actions {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      flex-shrink: 0;
    }
    .ov-fd-seg-wrap {
      display: inline-flex;
      border: 1px solid var(--border);
      border-radius: 5px;
      overflow: hidden;
      background: var(--bg-secondary);
    }
    .ov-fd-seg {
      appearance: none;
      border: none;
      background: transparent;
      color: var(--text-secondary);
      font-family: inherit;
      font-size: 11px;
      padding: 2px 6px;
      height: 21px;
      cursor: pointer;
      white-space: nowrap;
    }
    .ov-fd-seg + .ov-fd-seg {
      border-left: 1px solid var(--border);
    }
    .ov-fd-seg.active {
      background: var(--accent);
      color: #ffffff;
      font-weight: 600;
    }
    .ov-fd-icon-btn {
      appearance: none;
      border: 1px solid var(--border);
      background: var(--bg-primary);
      color: var(--text-primary);
      border-radius: 4px;
      width: 22px;
      height: 22px;
      padding: 0;
      font-size: 12px;
      line-height: 1;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
    }
    .ov-fd-icon-btn:hover {
      background: var(--bg-tertiary);
    }
    .ov-fd-row {
      padding: 5px 7px;
      border-bottom: 1px solid var(--border);
      display: flex;
      align-items: center;
      gap: 4px;
      flex-shrink: 0;
      background: var(--bg-secondary);
    }
    .ov-fd-row input {
      flex: 1;
      min-width: 0;
      height: 25px;
      padding: 2px 7px;
      border: 1px solid var(--border);
      border-radius: 5px;
      background: var(--bg-primary);
      color: var(--text-primary);
      font-size: 11.5px;
      font-family: inherit;
      outline: none;
    }
    .ov-fd-row input:focus {
      border-color: var(--accent);
    }
    .ov-fd-mini-btn {
      appearance: none;
      border: 1px solid var(--border);
      background: var(--bg-primary);
      color: var(--text-primary);
      border-radius: 5px;
      height: 25px;
      padding: 0 7px;
      font-size: 11px;
      font-family: inherit;
      cursor: pointer;
      white-space: nowrap;
      flex-shrink: 0;
    }
    .ov-fd-mini-btn:hover {
      background: var(--bg-tertiary);
    }
    .ov-fd-list {
      flex: 1;
      overflow-y: auto;
      padding: 5px;
      display: flex;
      flex-direction: column;
      gap: 3px;
      min-height: 0;
    }
    .ov-fd-empty {
      padding: 14px 8px;
      font-size: 12px;
      color: var(--text-secondary);
      line-height: 1.5;
      text-align: center;
    }
    .ov-fd-list .file-row-btn {
      display: flex;
      flex-direction: column;
      gap: 2px;
      width: 100%;
      text-align: left;
      border: 1px solid transparent;
      background: transparent;
      color: var(--text-primary);
      padding: 6px 7px;
      border-radius: 6px;
      cursor: pointer;
      font-family: inherit;
    }
    .ov-fd-list .file-row-btn:hover {
      background: var(--bg-tertiary);
    }
    .ov-fd-list .file-row-btn.active {
      background: var(--accent-soft);
      border-color: var(--accent);
    }
    .ov-fd-top {
      display: flex;
      align-items: center;
      gap: 5px;
      min-width: 0;
    }
    .ov-fd-ext {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      padding: 0 4px;
      height: 15px;
      border-radius: 3px;
      font-size: 9.5px;
      font-weight: 700;
      letter-spacing: 0.3px;
      color: #ffffff;
      flex-shrink: 0;
    }
    .ov-fd-ext[data-cat="docx"] { background: #1e56a0; }
    .ov-fd-ext[data-cat="xlsx"] { background: #15803d; }
    .ov-fd-ext[data-cat="ppt"]  { background: #d24726; }
    .ov-fd-ext[data-cat="md"]   { background: #0f766e; }
    .ov-fd-ext[data-cat="html"] { background: #7c3aed; }
    .ov-fd-ext[data-cat="pdf"]  { background: #b91c1c; }
    .ov-fd-name {
      font-weight: 600;
      font-size: 12px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      flex: 1;
      min-width: 0;
    }
    .ov-fd-fresh {
      padding: 0 4px;
      border-radius: 3px;
      background: rgba(22, 163, 74, 0.16);
      color: #16a34a;
      font-size: 10px;
      font-weight: 600;
      flex-shrink: 0;
    }
    html[data-theme="dark"] .ov-fd-fresh {
      color: #4ade80;
      background: rgba(74, 222, 128, 0.16);
    }
    .ov-fd-time {
      font-size: 10.5px;
      color: var(--text-secondary);
      flex-shrink: 0;
      font-variant-numeric: tabular-nums;
    }
    .ov-fd-sub {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 6px;
      font-size: 10.5px;
      color: var(--text-secondary);
    }
    .ov-fd-rel {
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      flex: 1;
      min-width: 0;
    }
    .ov-fd-size {
      flex-shrink: 0;
      font-variant-numeric: tabular-nums;
    }
    .ov-fd-hint {
      padding: 4px 8px;
      font-size: 10.5px;
      color: var(--text-secondary);
      border-top: 1px solid var(--border);
      background: var(--bg-primary);
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      flex-shrink: 0;
    }
  `;
  document.head.appendChild(style);
}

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

function formatShortTime(iso: string): string {
  try {
    const d = new Date(iso);
    const pad = (n: number) => String(n).padStart(2, "0");
    return `${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch {
    return "";
  }
}

export function createLiveFileDrawer(opts: LiveFileDrawerOptions): LiveFileDrawerController {
  injectDrawerStyles();

  // Remove any legacy static drawer element with same id to mount unified structure cleanly
  const existingStatic = document.getElementById("files-drawer");
  if (existingStatic) existingStatic.remove();
  const existingBackdrop = document.getElementById("files-backdrop");
  if (existingBackdrop) existingBackdrop.remove();

  const backdrop = document.createElement("div");
  backdrop.id = "files-backdrop";
  backdrop.className = "ov-files-backdrop";

  const drawer = document.createElement("aside");
  drawer.id = "files-drawer";
  drawer.className = "side-drawer ov-files-drawer hidden";
  drawer.innerHTML = `
    <div class="ov-fd-header">
      <span class="ov-fd-title">实时文件<span id="files-count" class="ov-fd-count"></span></span>
      <div class="ov-fd-actions">
        <div class="ov-fd-seg-wrap" role="group" aria-label="文件格式筛选">
          <button id="btn-files-scope-cur" type="button" class="ov-fd-seg active" title="仅显示当前查看器支持的格式">${escapeHtml(opts.categoryLabel)}</button>
          <button id="btn-files-scope-all" type="button" class="ov-fd-seg" title="显示工作区全部支持格式 (Word / Excel / PPT / MD / HTML / PDF)">全部</button>
        </div>
        <button id="btn-files-reload" type="button" class="ov-fd-icon-btn" title="立即重新扫描磁盘（零缓存）">↻</button>
        <button id="btn-files-close" type="button" class="ov-fd-icon-btn" title="收起文件列表">×</button>
      </div>
    </div>
    <div class="ov-fd-row">
      <input id="files-filter-input" type="search" placeholder="筛选文件名或子文件夹…" />
    </div>
    <div class="ov-fd-row">
      <input id="files-dir-input" type="text" placeholder="切换目录实时扫盘 (如 D:\\Docs)…" />
      <button id="btn-files-dir-go" type="button" class="ov-fd-mini-btn" title="扫描指定目录">扫盘</button>
      <button id="btn-files-dir-clear" type="button" class="ov-fd-mini-btn hidden" title="恢复默认工作区+邻近目录">重置</button>
    </div>
    <div id="files-list" class="side-list ov-fd-list"></div>
    <div id="files-roots-hint" class="ov-fd-hint">实时直扫磁盘 · 新建子目录文件点 ↻ 即见</div>
  `;

  opts.containerEl.insertBefore(drawer, opts.containerEl.firstChild);
  opts.containerEl.insertBefore(backdrop, drawer);

  const countEl = drawer.querySelector("#files-count") as HTMLSpanElement;
  const scopeCurBtn = drawer.querySelector("#btn-files-scope-cur") as HTMLButtonElement;
  const scopeAllBtn = drawer.querySelector("#btn-files-scope-all") as HTMLButtonElement;
  const reloadBtn = drawer.querySelector("#btn-files-reload") as HTMLButtonElement;
  const closeBtn = drawer.querySelector("#btn-files-close") as HTMLButtonElement;
  const filterInput = drawer.querySelector("#files-filter-input") as HTMLInputElement;
  const dirInput = drawer.querySelector("#files-dir-input") as HTMLInputElement;
  const dirGoBtn = drawer.querySelector("#btn-files-dir-go") as HTMLButtonElement;
  const dirClearBtn = drawer.querySelector("#btn-files-dir-clear") as HTMLButtonElement;
  const listEl = drawer.querySelector("#files-list") as HTMLDivElement;
  const hintEl = drawer.querySelector("#files-roots-hint") as HTMLDivElement;

  let open = false;
  let scope: "current" | "all" = "current";
  let customDir = "";
  let cachedItems: WorkspaceFileEntry[] = [];
  let loading = false;

  function syncBackdrop() {
    backdrop.classList.toggle("open", open && window.innerWidth <= 680);
  }

  function renderList() {
    const q = filterInput.value.trim().toLowerCase();
    const filtered = cachedItems.filter((f) => {
      if (!q) return true;
      return `${f.name}\n${f.relPath}\n${f.path}`.toLowerCase().includes(q);
    });
    countEl.textContent = filtered.length > 0 ? `(${filtered.length})` : "(0)";
    listEl.innerHTML = "";

    if (loading && cachedItems.length === 0) {
      listEl.innerHTML = `<div class="ov-fd-empty">正在实时扫描磁盘目录…</div>`;
      return;
    }

    if (filtered.length === 0) {
      const label = scope === "all" ? "支持的文档" : `${opts.categoryLabel} 文件`;
      listEl.innerHTML = `<div class="ov-fd-empty">未找到匹配的 ${escapeHtml(label)}。<br/>可在上方粘贴任意目录点「扫盘」，或切换至「全部」。</div>`;
      return;
    }

    const curPathLower = (opts.getCurrentPath() || "").toLowerCase();
    const nowMs = Date.now();

    for (const f of filtered) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "file-row-btn";
      btn.dataset.filePath = f.path;
      btn.dataset.category = f.category;
      if (curPathLower && curPathLower === f.path.toLowerCase()) {
        btn.classList.add("active");
      }
      const extLabel = f.ext.replace(/^\./, "").toUpperCase();
      const isFresh = nowMs - f.mtimeMs >= -5000 && nowMs - f.mtimeMs <= 120_000;
      btn.innerHTML = `
        <div class="ov-fd-top">
          <span class="ov-fd-ext" data-cat="${escapeHtml(f.category)}">${escapeHtml(extLabel)}</span>
          <span class="ov-fd-name" title="${escapeHtml(f.name)}">${escapeHtml(f.name)}</span>
          ${isFresh ? `<span class="ov-fd-fresh" title="最近 2 分钟内新建或更新">刚刚</span>` : ""}
          <span class="ov-fd-time">${escapeHtml(formatShortTime(f.mtimeIso))}</span>
        </div>
        <div class="ov-fd-sub">
          <span class="ov-fd-rel" title="${escapeHtml(f.path)}">${f.isArchive ? "[归档] " : ""}${escapeHtml(f.relPath)}</span>
          <span class="ov-fd-size">${escapeHtml(formatBytes(f.sizeBytes))}</span>
        </div>
      `;
      btn.addEventListener("click", async () => {
        if (window.innerWidth <= 680) {
          void setOpen(false);
        }
        if (f.category === opts.category) {
          await opts.onSelectSameCategory(f);
          renderList();
        } else {
          const ok = await opts.onOpenOtherInSidePane(f.fileUri);
          if (ok) {
            opts.onNotify?.(`已在侧边栏打开「${f.name}」`, "info");
          } else {
            await opts.callTool("ov_open_external", { filePath: f.path });
            opts.onNotify?.(`已调用系统默认程序打开「${f.name}」`, "info");
          }
        }
      });
      listEl.appendChild(btn);
    }
  }

  async function refresh(): Promise<WorkspaceFileEntry[]> {
    loading = true;
    if (cachedItems.length === 0) renderList();
    try {
      const res = await opts.callTool<{
        files: WorkspaceFileEntry[];
        rootsUsed?: string[];
      }>("ov_list_workspace_files", {
        category: scope === "all" ? "all" : opts.category,
        hintPath: opts.getCurrentPath() || undefined,
        customPath: customDir || undefined,
        limit: 180,
      });
      cachedItems = res.files || [];
      const roots = res.rootsUsed || [];
      if (customDir) {
        hintEl.textContent = `扫描目录：${customDir}`;
        hintEl.title = customDir;
      } else if (roots.length > 0) {
        hintEl.textContent = `已实时直扫 ${roots.length} 个根目录（零缓存）`;
        hintEl.title = roots.join("\n");
      } else {
        hintEl.textContent = "实时直扫磁盘 · 新建子目录文件点 ↻ 即见";
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      hintEl.textContent = `扫描异常：${msg}`;
    } finally {
      loading = false;
      renderList();
    }
    return cachedItems;
  }

  async function setOpen(next: boolean) {
    open = next;
    opts.toggleBtnEl.classList.toggle("active", open);
    drawer.classList.toggle("hidden", !open);
    syncBackdrop();
    if (open) {
      await refresh();
    }
  }

  opts.toggleBtnEl.addEventListener("click", () => {
    void setOpen(!open);
  });

  closeBtn.addEventListener("click", () => {
    void setOpen(false);
  });

  backdrop.addEventListener("click", () => {
    void setOpen(false);
  });

  reloadBtn.addEventListener("click", () => {
    void refresh();
  });

  scopeCurBtn.addEventListener("click", () => {
    if (scope === "current") return;
    scope = "current";
    scopeCurBtn.classList.add("active");
    scopeAllBtn.classList.remove("active");
    void refresh();
  });

  scopeAllBtn.addEventListener("click", () => {
    if (scope === "all") return;
    scope = "all";
    scopeAllBtn.classList.add("active");
    scopeCurBtn.classList.remove("active");
    void refresh();
  });

  filterInput.addEventListener("input", () => {
    renderList();
  });

  const commitCustomDir = async () => {
    customDir = dirInput.value.trim();
    dirClearBtn.classList.toggle("hidden", !customDir);
    await refresh();
  };

  dirGoBtn.addEventListener("click", () => {
    void commitCustomDir();
  });

  dirInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      void commitCustomDir();
    }
  });

  dirClearBtn.addEventListener("click", () => {
    dirInput.value = "";
    customDir = "";
    dirClearBtn.classList.add("hidden");
    void refresh();
  });

  window.addEventListener("resize", syncBackdrop);

  return {
    isOpen: () => open,
    setOpen,
    refresh,
    refreshIfOpen: async () => {
      if (open) await refresh();
    },
    renderActiveHighlight: () => {
      if (open) renderList();
    },
  };
}

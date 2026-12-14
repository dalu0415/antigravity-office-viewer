export interface LocatedFile {
  path: string;
  name: string;
  dir: string;
  shortDir?: string;
  sizeBytes: number;
  mtimeMs: number;
  mtimeIso: string;
}

export interface LocateResponse {
  matches: LocatedFile[];
  hiddenSmallCount?: number;
  scopeUsed?: "custom" | "workspace" | "pinned" | "all";
  pinnedDir?: string | null;
  activeWorkspaceRoots?: string[];
  searchedRoots?: string[];
}

export interface MatchAction {
  label: string;
  variant: "primary" | "secondary" | "ghost";
  title?: string;
  onClick: (file: LocatedFile) => void;
}

export interface LargeFilePickerOptions {
  overlayEl: HTMLElement;
  badgeText: string;
  defaultTitle: string;
  fileName: string;
  reasonText?: string;
  customSearchPath?: string;
  preferLargeOnly?: boolean;
  extRegex: RegExp;
  acceptAttr: string;
  dropLabel: string;
  pathPlaceholder: string;
  callTool: <T>(name: string, args: Record<string, unknown>) => Promise<T>;
  actions: MatchAction[];
  onBrowserFile: (file: File) => void;
}

const TEN_MIB = 10 * 1024 * 1024;

function esc(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function fmtBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function fmtTime(iso: string): string {
  try {
    const d = new Date(iso);
    const pad = (n: number) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch {
    return iso;
  }
}

function tailDirLabel(dir: string, shortDir?: string): string {
  if (shortDir) return shortDir;
  const sep = dir.includes("\\") ? "\\" : "/";
  const parts = dir.split(/[\\/]+/).filter(Boolean);
  if (parts.length <= 3) return dir;
  return `…${sep}${parts.slice(-3).join(sep)}`;
}

export function renderLargeFilePicker(opts: LargeFilePickerOptions): void {
  opts.overlayEl.classList.remove("hidden");
  opts.overlayEl.innerHTML = `
    <div class="state-card large-card">
      <div class="state-badge">${esc(opts.badgeText)}</div>
      <div class="state-title">${esc(opts.fileName || opts.defaultTitle)}</div>
      <div class="state-detail">${esc(
        opts.reasonText ||
          "该文件超出 Antigravity 默认 10 MiB 预览通道上限。可直接从下方定位本地文件并预览。"
      )}</div>
      <div class="lf-hint">提示：Antigravity 安全沙箱仅传递文件名而不传递真实目录；同名文件较多时，可输入路径关键词筛选或点「锁定此目录」，后续打开同项目大文件将仅搜该项目。</div>

      <div class="lf-section">
        <div class="lf-header-row">
          <div class="lf-label" style="margin:0;">1. 本机匹配结果</div>
          <div id="lf-scope-bar" class="lf-scope-bar"></div>
        </div>
        <div id="lf-filter-row" class="lf-filter-row hidden">
          <input id="lf-filter-input" type="search" placeholder="按目录/路径关键词快速筛选（例如：ProjectA / 英文版 / Final）…" />
          <span id="lf-filter-count" class="lf-muted"></span>
        </div>
        <div id="lf-matches" class="lf-matches">
          <div class="lf-muted">正在搜索同名文件…</div>
        </div>
      </div>

      <div class="lf-section">
        <div class="lf-label">2. 手动粘贴文件路径或锁定项目文件夹</div>
        <div class="lf-path-row">
          <input id="lf-path-input" type="text" placeholder="${esc(opts.pathPlaceholder)}" value="${esc(opts.customSearchPath || "")}" />
          <button id="lf-path-go" class="btn-secondary">定位</button>
          <button id="lf-path-pin" class="btn-ghost" title="将此文件夹设为默认优先搜索目录">锁定目录</button>
        </div>
      </div>

      <div class="lf-section">
        <div class="lf-label">3. 或直接拖入 / 选择本地文件（无 10 MiB 上限）</div>
        <label id="lf-dropzone" class="lf-dropzone">
          <input id="lf-file-input" type="file" accept="${esc(opts.acceptAttr)}" style="display:none" />
          <span>${esc(opts.dropLabel)}</span>
        </label>
      </div>
    </div>
  `;

  const scopeBar = document.getElementById("lf-scope-bar") as HTMLDivElement;
  const filterRow = document.getElementById("lf-filter-row") as HTMLDivElement;
  const filterInput = document.getElementById("lf-filter-input") as HTMLInputElement;
  const filterCount = document.getElementById("lf-filter-count") as HTMLSpanElement;
  const matchesHost = document.getElementById("lf-matches") as HTMLDivElement;
  const pathInput = document.getElementById("lf-path-input") as HTMLInputElement;
  const pathGo = document.getElementById("lf-path-go") as HTMLButtonElement;
  const pathPin = document.getElementById("lf-path-pin") as HTMLButtonElement;
  const dropzone = document.getElementById("lf-dropzone") as HTMLLabelElement;
  const fileInput = document.getElementById("lf-file-input") as HTMLInputElement;

  let currentScope: "auto" | "all" = "auto";
  let includeSmall = !opts.preferLargeOnly;
  let lastCustomPath = opts.customSearchPath || "";
  let loadedMatches: LocatedFile[] = [];

  const renderCards = () => {
    const q = filterInput.value.trim().toLowerCase();
    const visible = q
      ? loadedMatches.filter(
          (m) =>
            m.path.toLowerCase().includes(q) ||
            m.name.toLowerCase().includes(q)
        )
      : loadedMatches;

    if (loadedMatches.length > 1) {
      filterRow.classList.remove("hidden");
      filterCount.textContent = q
        ? `${visible.length} / ${loadedMatches.length} 条`
        : `共 ${loadedMatches.length} 条`;
    } else {
      filterRow.classList.add("hidden");
    }

    matchesHost.innerHTML = "";
    if (!visible.length) {
      matchesHost.innerHTML = `<div class="lf-muted">${
        q
          ? "没有符合该路径关键词的条目，请清空筛选或扩大搜索范围。"
          : "未找到匹配文件，请粘贴完整路径、点击「搜全部目录」或直接拖入文件。"
      }</div>`;
      return;
    }

    for (const m of visible) {
      const card = document.createElement("div");
      card.className = "lf-match-item lf-match-card";
      const isLarge = m.sizeBytes >= TEN_MIB;
      const tail = tailDirLabel(m.dir, m.shortDir);

      card.innerHTML = `
        <div class="lf-match-head">
          <span class="lf-match-name">${esc(m.name)}</span>
          <span class="lf-size ${isLarge ? "large" : ""}">${esc(fmtBytes(m.sizeBytes))}</span>
          <span class="lf-time">${esc(fmtTime(m.mtimeIso))}</span>
        </div>
        <div class="lf-match-tail" title="${esc(m.dir)}">${esc(tail)}</div>
        <div class="lf-match-fullpath">${esc(m.dir)}</div>
        <div class="lf-match-btns"></div>
      `;

      const btnsHost = card.querySelector(".lf-match-btns") as HTMLDivElement;
      for (const act of opts.actions) {
        const b = document.createElement("button");
        b.className =
          act.variant === "primary"
            ? "btn-primary"
            : act.variant === "secondary"
            ? "btn-secondary"
            : "btn-ghost";
        b.textContent = act.label;
        if (act.title) b.title = act.title;
        b.addEventListener("click", () => act.onClick(m));
        btnsHost.appendChild(b);
      }

      const pinBtn = document.createElement("button");
      pinBtn.className = "btn-ghost lf-pin-btn";
      pinBtn.textContent = "锁定此目录";
      pinBtn.title = `设为优先搜索目录（下次打开大文件将优先只搜 ${m.dir}）`;
      pinBtn.addEventListener("click", async () => {
        try {
          await opts.callTool("ov_set_pinned_dir", { dir: m.dir });
          lastCustomPath = "";
          pathInput.value = "";
          currentScope = "auto";
          await runLocate();
        } catch {
          // ignore
        }
      });
      btnsHost.appendChild(pinBtn);

      matchesHost.appendChild(card);
    }
  };

  const renderScopeBar = (res: LocateResponse) => {
    scopeBar.innerHTML = "";
    const addPill = (text: string, cls = "lf-scope-tag") => {
      const s = document.createElement("span");
      s.className = cls;
      s.textContent = text;
      scopeBar.appendChild(s);
    };
    const addMiniBtn = (label: string, onClick: () => void) => {
      const b = document.createElement("button");
      b.className = "lf-mini-btn";
      b.textContent = label;
      b.addEventListener("click", onClick);
      scopeBar.appendChild(b);
    };

    if (res.scopeUsed === "workspace") {
      addPill("范围：当前工作区");
      addMiniBtn("搜全部目录", () => {
        currentScope = "all";
        void runLocate();
      });
    } else if (res.scopeUsed === "pinned" && res.pinnedDir) {
      addPill(`锁定：${tailDirLabel(res.pinnedDir)}`);
      addMiniBtn("搜全部", () => {
        currentScope = "all";
        void runLocate();
      });
      addMiniBtn("解除锁定", async () => {
        await opts.callTool("ov_set_pinned_dir", { dir: null });
        currentScope = "auto";
        void runLocate();
      });
    } else if (res.scopeUsed === "custom") {
      addPill("范围：指定路径");
      addMiniBtn("恢复自动搜索", () => {
        lastCustomPath = "";
        pathInput.value = "";
        currentScope = "auto";
        void runLocate();
      });
    } else {
      addPill("范围：全部常用目录");
      if (res.pinnedDir) {
        addMiniBtn("仅搜锁定目录", () => {
          currentScope = "auto";
          void runLocate();
        });
        addMiniBtn("解除锁定", async () => {
          await opts.callTool("ov_set_pinned_dir", { dir: null });
          void runLocate();
        });
      }
    }

    if ((res.hiddenSmallCount || 0) > 0 && !includeSmall) {
      addMiniBtn(`+显示 ${res.hiddenSmallCount} 个 ≤10 MiB 文件`, () => {
        includeSmall = true;
        void runLocate();
      });
    }
  };

  const runLocate = async () => {
    matchesHost.innerHTML = `<div class="lf-muted">正在搜索…</div>`;
    try {
      const res = await opts.callTool<LocateResponse>("ov_locate_file", {
        filename: opts.fileName || "",
        customPath: lastCustomPath || undefined,
        scope: currentScope,
        minSizeBytes: includeSmall ? 0 : TEN_MIB,
      });
      loadedMatches = (res.matches || []).filter((m) => opts.extRegex.test(m.name));
      renderScopeBar(res);
      renderCards();
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      matchesHost.innerHTML = `<div class="lf-muted">自动搜索未就绪（${esc(msg)}），可直接使用下方本地拖入读取。</div>`;
    }
  };

  filterInput.addEventListener("input", renderCards);

  pathGo.addEventListener("click", () => {
    lastCustomPath = pathInput.value.trim();
    void runLocate();
  });
  pathInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      lastCustomPath = pathInput.value.trim();
      void runLocate();
    }
  });
  pathPin.addEventListener("click", async () => {
    const raw = pathInput.value.trim();
    if (!raw) return;
    try {
      await opts.callTool("ov_set_pinned_dir", { dir: raw });
      lastCustomPath = "";
      pathInput.value = "";
      currentScope = "auto";
      await runLocate();
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      matchesHost.innerHTML = `<div class="lf-muted">锁定目录失败：${esc(msg)}</div>`;
    }
  });

  fileInput.addEventListener("change", () => {
    const f = fileInput.files?.[0];
    if (f) opts.onBrowserFile(f);
  });
  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("drag-over");
  });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("drag-over"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("drag-over");
    const f = e.dataTransfer?.files?.[0];
    if (f) opts.onBrowserFile(f);
  });

  void runLocate();
}

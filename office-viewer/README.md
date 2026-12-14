<div align="center">

<img src="office-viewer/assets/logo.svg" alt="Office Viewer Logo" width="84" height="84" />

<h1>Antigravity Office, HTML Viewer &amp; Markdown Live Editor</h1>

<p><strong>Zero-Context-Pollution Office &amp; HTML Previewer + WYSIWYG Markdown Live Editor (MCP App) for Google Antigravity</strong></p>

<p><sub>Word (<code>.docx</code> / <code>.doc</code>) &bull; Excel (<code>.xlsx</code> / <code>.xlsm</code> / <code>.xls</code>) &bull; PowerPoint (<code>.pptx</code> / <code>.ppt</code>) &bull; HTML (<code>.html</code> / <code>.htm</code>) &bull; Live Markdown Editor (<code>.md</code> / <code>.markdown</code>) &bull; Live Disk File Switcher</sub></p>

<p>
  <img src="https://img.shields.io/badge/version-v1.8.1-2563eb?style=flat-square" alt="Version v1.8.1" />
  <img src="https://img.shields.io/badge/Antigravity_Desktop-v2.34.0+-4285F4?style=flat-square" alt="Antigravity Desktop v2.34.0+" />
  <img src="https://img.shields.io/badge/Context_Overhead-0_Skills_%C2%B7_0_Rules-0f766e?style=flat-square" alt="0 Skills · 0 Rules" />
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-f59e0b?style=flat-square" alt="MIT License" /></a>
</p>

<p><strong>English</strong> &middot; <a href="./README_ZH.md">简体中文</a></p>

</div>

---

**Antigravity Office, HTML Viewer & Markdown Live Editor** brings native, 100% offline **Microsoft Word, Excel, PowerPoint, and HTML previews** plus **in-place WYSIWYG Markdown editing** and a **zero-cache live-disk-scanning File Switcher (`文件`)** directly to **Google Antigravity's side panel**.

Built on the official [MCP Apps](https://github.com/modelcontextprotocol/ext-apps) (`type: "file"` & `type: "aux_pane"`) architecture, it ships **0 skills, 0 always-on rules, and 0 native binary patches** — keeping your LLM context window completely clean while handling complex academic manuscripts, multi-sheet datasets, slide decks, HTML dashboards, and live Markdown notes offline.

## Quick Install (One Command, Zero `npm install` Required)

The repository includes prebuilt, self-contained single-file runtime bundles (`office-viewer/server/server.mjs` and `office-viewer/ui/*.html`), so **you do not need `git`, `npm install`, or build tools**.

### Windows (PowerShell 5.1+ or PowerShell 7+)

```powershell
irm https://raw.githubusercontent.com/dalu0415/antigravity-office-viewer/main/scripts/install.ps1 | iex
```

### macOS / Linux

```bash
curl -fsSL https://raw.githubusercontent.com/dalu0415/antigravity-office-viewer/main/scripts/install.sh | bash
```

> [!TIP]
> Re-running the exact same one-line command updates an existing installation in place and runs `agy plugin validate --strict` automatically if `agy` is in your `PATH`.
> After installing, open **Antigravity Desktop** (or restart **Office Viewer** under **Customizations → Installed** if Antigravity was already running).

<details>
<summary><strong>Alternative Install Methods (<code>git clone</code> / <code>agy plugin install</code> / Offline Scripts)</strong></summary>

1. **Clone & install via `agy` CLI (`agy v1.4+` takes a local plugin directory)**:
   ```bash
   git clone --depth 1 https://github.com/dalu0415/antigravity-office-viewer.git
   agy plugin install ./antigravity-office-viewer/office-viewer
   ```
2. **Offline local scripts** (after downloading/extracting the repository ZIP):
   - Windows: double-click `scripts\install_windows.bat`
   - macOS / Linux: `bash scripts/install_mac_linux.sh`

</details>

---

## Supported Formats: Preview vs. Direct Editing

| Category | Extensions | Side-Panel Rendering Capabilities | Direct Editing in Side Panel? |
| :--- | :--- | :--- | :--- |
| **Markdown** | `.md`<br/>`.markdown` | Headings, lists, interactive task checkboxes, tables, fenced code blocks, GitHub Callouts (`NOTE`/`TIP`/`IMPORTANT`/`WARNING`/`CAUTION`), `[[wikilinks]]`, **100% offline KaTeX math** (all 20 `.woff2` fonts inlined for strict CSP), YAML frontmatter viewer, outline drawer, dark &amp; light themes. Available on file click and from the side-panel `+` (**Markdown 实时编辑**) menu. | **Yes — Live WYSIWYG + Lossless Auto-Save**: Click rendered text, headings, table cells (`Tab` to next cell), checkboxes, or math formulas to edit directly in place (or switch to **Split** / **Source**). Auto-saves after `0.6s` (`Ctrl+S`), **rewriting only modified blocks** so untouched paragraphs, HTML comments, soft line breaks, BOM/CRLF, and symlinks remain 100% byte-identical. Hot-syncs external AI edits every `2.5s` with SHA-256 conflict protection. |
| **HTML** | `.html`<br/>`.htm` | **Shadow-DOM isolated offline preview** (100% immune to strict `default-src 'none'` CSP), automatic server-side inlining of relative local `<link rel="stylesheet">` CSS and relative local images/SVGs/fonts, **Preview / Split / Source** modes, standard white browser canvas + dark-canvas toggle, heading outline drawer, `Ctrl+F` search, and **1-click System Browser launch** for pages needing external CDN scripts. Available on file click and from the side-panel `+` (**HTML 页面预览**) menu. | **Yes — Live Split / Source Editing + Lossless Save**: Default **Preview** mode is clean read-only; switch to **Split** or **Source** to live-edit HTML with real-time Shadow DOM preview, atomic `Ctrl+S` / auto-save (preserving relative asset paths, BOM &amp; CRLF), and `2.5s` hot-reload when an AI agent regenerates the HTML on disk. |
| **Word** | `.docx`<br/>`.doc` | True multi-page pagination &amp; continuous-flow views, accurate CJK/Latin `useFELayout` line-height &amp; `Normal` style cascade, dynamic `PAGE`/`NUMPAGES` headers &amp; footers, `Heading` + `<w:outlineLvl>` outline navigation, **360 DPI MathType / WMF / EMF equations**, semantic dark-paper reading mode, legacy `.doc` auto-conversion, `&gt;10 MiB` chunked reader, and **1-click High-Fidelity PDF preview**. | **Read-Only Preview + `F5` Refresh**: Edit in Microsoft Word / WPS / LibreOffice, save, and press **Refresh (`F5`)** to reload directly from disk while preserving your current page. |
| **Excel** | `.xlsx`<br/>`.xlsm`<br/>`.xls` | Pure-JS offline SheetJS (`0.20.3`) engine, multi-sheet tabs, sticky row/column headers, worksheet column-width (`!cols`) scaling, cross-page merged-cell (`rowspan`/`colspan`) preservation, interactive formula bar (`=FORMULA ➜ value`), matching-rows filter, 500-row pagination with direct page jump, `&gt;10 MiB` chunked reader, and 1-click TSV copy. | **Read-Only Preview + `F5` Refresh**: Edit in Excel / LibreOffice Calc, save, and press **Refresh (`F5`)** while keeping your active sheet and scroll position. |
| **PowerPoint** | `.pptx`<br/>`.ppt` | High-resolution slide rendering (via local PowerPoint/WPS COM on Windows or **LibreOffice + `pdftoppm`/`mutool`/`gs`** across Windows/macOS/Linux), floating thumbnail filmstrip, responsive 2-column grid overview, speaker notes &amp; extracted slide/table text drawer, full-deck search, and **1-click High-Fidelity PDF preview**. | **Read-Only Preview + `F5` Refresh**: Edit in PowerPoint / Keynote / LibreOffice Impress, save, and press **Refresh (`F5`)** to re-render the current slide. |

### Zero-Cache Live File Switcher (`文件` Drawer Across All 5 Viewers)

Every viewer includes a **`文件` (Live Files)** drawer backed by direct `fs.readdirSync` disk scanning (zero directory cache). When an AI agent creates a new subfolder or file while you are reading another document (for example, creating `folder_B/report_b` while `folder_A/note_a` is open), clicking **`文件`** or **`↻`** immediately discovers the newly created files across sibling and workspace directories (highlighted with a `刚刚` badge), supporting both same-format switching and **`全部` (All Formats)** side-pane tab launching.

> [!NOTE]
> **What about existing `.pdf` files?** Antigravity Desktop already includes a built-in native PDF side-panel viewer, so this plugin intentionally does not hijack `.pdf` files — instead, its **High-Fidelity PDF** button and **`文件` → `全部`** switcher open PDFs directly inside Antigravity's native PDF pane.

---

## Preview Gallery

| Markdown WYSIWYG Live Editor (Dark + KaTeX) | HTML Isolated Preview &amp; Live Split Editor |
| :---: | :---: |
| <img src="docs/screenshots/preview-md-editor.png" alt="Markdown Live Editor" width="420" /> | <img src="docs/screenshots/preview-html-viewer.png" alt="HTML Page Viewer" width="420" /> |
| **Word Multi-Page &amp; Academic Layout** | **Excel Multi-Sheet &amp; Formula Inspector** |
| <img src="docs/screenshots/preview-docx-viewer.png" alt="Word Document Viewer" width="420" /> | <img src="docs/screenshots/preview-xlsx-viewer.png" alt="Excel Spreadsheet Viewer" width="420" /> |
| **PowerPoint Filmstrip &amp; Full-Deck Search** | |
| <img src="docs/screenshots/preview-ppt-viewer.png" alt="PowerPoint Viewer" width="420" /> | |

---

## Platform Compatibility

| Capability | Windows (No Office/LO) | Windows + MS Office / WPS | Windows / macOS / Linux + LibreOffice |
| :--- | :---: | :---: | :---: |
| **Markdown `.md` / `.markdown` WYSIWYG Live Editor + Offline KaTeX** | ✅ Full | ✅ Full | ✅ Full |
| **HTML `.html` / `.htm` Shadow-DOM Preview + Local CSS/Asset Inlining** | ✅ Full | ✅ Full | ✅ Full |
| **Word `.docx` inline preview** (pagination, outline, search, dark paper, `&gt;10 MiB`) | ✅ Full | ✅ Full | ✅ Full |
| **Excel `.xlsx` / `.xlsm` / `.xls`** (sheets, merges, formula bar, filter, TSV) | ✅ Full | ✅ Full | ✅ Full |
| **360 DPI MathType / WMF / EMF inline equations** (Windows built-in `.NET` GDI+) | ✅ Full | ✅ Full | ⚠️ Use 1-Click PDF |
| **Legacy `.doc` auto-conversion &amp; Word/PPT 1-Click PDF** | ❌ | ✅ Full | ✅ Full (`soffice`) |
| **PowerPoint `.pptx` / `.ppt` slide-by-slide filmstrip &amp; search** | ❌ | ✅ Full | ✅ Full (`soffice` + `pdftoppm` / `mutool` / `gs`)* |

*\*On macOS / Linux (or Windows without Microsoft PowerPoint), install LibreOffice plus `poppler` (`brew install --cask libreoffice && brew install poppler` on macOS, or `sudo apt install libreoffice poppler-utils` on Ubuntu/Debian) for full slide-by-slide PNG preview, or use LibreOffice alone for 1-click native PDF preview.*

---

## Building from Source (For Contributors)

```bash
npm install
npm run build
# Outputs clean runtime bundle to ./office-viewer and validates version consistency
agy plugin validate ./office-viewer --strict
```

---

## Privacy &amp; Security

- **100% Local &amp; Offline**: Zero cloud uploads, zero external CDN requests (all 20 KaTeX fonts and JS engines are bundled inline to pass strict `default-src 'none'` CSP; untrusted HTML scripts are safely isolated before Shadow DOM rendering), zero telemetry.
- **Zero Context Bloat**: `0` skills, `0` rules, `0` hooks. Out of 28 MCP tools, 23 helper tools declare `ui.visibility: ["app"]` (invisible to the LLM), exposing only 5 lazy entrypoint tools (`view_docx`, `view_xlsx`, `view_ppt`, `view_md`, `view_html`).
- **Process-Safe Office Automation**: PowerShell COM calls pass explicit `[ref]0` references and check pre-existing Office PIDs so your open Word/PowerPoint windows are never closed and background `WINWORD.EXE` / `POWERPNT.EXE` processes never leak.

## Credits &amp; License

Released under the [MIT License](./LICENSE).

Originally forked and evolved from [`jyzhu-lab/antigravity-office-viewer`](https://github.com/jyzhu-lab/antigravity-office-viewer) (`v1.4.0`, MIT License by JY Zhu), with major upgrades across `v1.5.0–v1.8.1` including:
- **Markdown WYSIWYG Live Editor &amp; HTML Shadow-DOM Viewer** (`view_md` &amp; `view_html` file + `aux_pane` entrypoints, block-mapped byte-lossless Markdown dirty writeback, Shadow-DOM isolated HTML preview with automatic relative local CSS/SVG/image inlining &amp; live split editor, 20 inlined KaTeX `.woff2` fonts, `2.5s` external hot-sync &amp; optimistic locking);
- **Universal Zero-Cache Live File Switcher (`文件`)** across all 5 viewers (`fs.readdirSync` real-time sibling/workspace discovery with same-format &amp; cross-format tab opening);
- **Word Layout &amp; Pagination Overhaul** (true multi-page &amp; section-break restoration, CJK/Latin `useFELayout` `1.30×` font metrics, `:where()` `Normal` style cascade fix, dynamic `PAGE`/`NUMPAGES`/`fldSimple` header/footer resolution, `<w:outlineLvl>` outline bookmarks, wide form-table paper-edge protection, WCAG luminance-aware dark paper);
- **Cross-Platform &amp; Narrow Side-Panel Polish** (`LibreOffice + pdftoppm/mutool/gs + JSZip` cross-platform PPT slide fallback, leak-free `[ref]0` Word COM &amp; serialized PowerPoint COM queues, SheetJS `0.20.3` upgrade with `!cols` scaling &amp; cross-page merge clamping, 0-byte empty-document cards, `F5` in-place disk refresh across all viewers, and 2-row narrow toolbars).

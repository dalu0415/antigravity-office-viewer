<div align="center">

<img src="office-viewer/assets/logo.svg" alt="Office Viewer Logo" width="84" height="84" />

<h1>Antigravity Office / HTML 预览 &amp; Markdown 实时直编插件</h1>

<p><strong>专为 Google Antigravity 右侧边栏打造的零上下文污染 Office / HTML 离线预览 &amp; Markdown 所见即所得实时直编插件（MCP App）</strong></p>

<p><sub>Word (<code>.docx</code> / <code>.doc</code>) &bull; Excel (<code>.xlsx</code> / <code>.xlsm</code> / <code>.xls</code>) &bull; PowerPoint (<code>.pptx</code> / <code>.ppt</code>) &bull; HTML (<code>.html</code> / <code>.htm</code>) &bull; Markdown 渲染页直编 (<code>.md</code> / <code>.markdown</code>) &bull; 五端实时扫盘切换</sub></p>

<p>
  <img src="https://img.shields.io/badge/version-v1.8.0-2563eb?style=flat-square" alt="Version v1.8.0" />
  <img src="https://img.shields.io/badge/Antigravity_Desktop-v2.34.0+-4285F4?style=flat-square" alt="Antigravity Desktop v2.34.0+" />
  <img src="https://img.shields.io/badge/上下文开销-0_Skills_%C2%B7_0_Rules-0f766e?style=flat-square" alt="0 Skills · 0 Rules" />
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-f59e0b?style=flat-square" alt="MIT License" /></a>
</p>

<p><a href="./README.md">English</a> &middot; <strong>简体中文</strong></p>

</div>

---

在 **Google Antigravity 桌面端**右侧边栏直接提供 **100% 本地离线**的 **Word / Excel / PowerPoint / HTML 高保真预览**、**直接在渲染页面改字存盘的 Markdown 所见即所得编辑器**，以及**绕过宿主目录缓存的五端通用实时磁盘扫盘「文件」抽屉**。

基于官方标准 [MCP Apps](https://github.com/modelcontextprotocol/ext-apps)（`type: "file"` 文件接管 + `type: "aux_pane"` 侧栏常驻入口）构建：**0 `skills`、0 `rules`、0 二进制补丁注入**，平时不吃大模型上下文，点击文件即开。

## 一行命令直接安装（免 `git`、免 `npm install` 编译）

仓库已内置预编译好的单文件运行包（`office-viewer/server/server.mjs` 与 `office-viewer/ui/*.html`），直接调用 Antigravity 自带 Node.js 运行。

### Windows（PowerShell 5.1+ / PowerShell 7+）

```powershell
irm https://raw.githubusercontent.com/dalu0415/antigravity-office-viewer/main/scripts/install.ps1 | iex
```

### macOS / Linux

```bash
curl -fsSL https://raw.githubusercontent.com/dalu0415/antigravity-office-viewer/main/scripts/install.sh | bash
```

> [!TIP]
> 后续升级只需重新运行同一行命令即可原子覆盖更新（若本机 `PATH` 中有 `agy`，脚本会自动执行 `agy plugin validate --strict` 严格校验）。
> 装完后打开 **Antigravity 桌面端**（若原先已打开，在 **Customizations → Installed → Office Viewer** 点一次重启服务即可生效）。

<details>
<summary><strong>其他安装方式（<code>git clone</code> / <code>agy plugin install</code> / 离线双击脚本）</strong></summary>

1. **`git clone` + `agy` CLI 本地目录安装**：
   ```bash
   git clone --depth 1 https://github.com/dalu0415/antigravity-office-viewer.git
   agy plugin install ./antigravity-office-viewer/office-viewer
   ```
2. **离线脚本安装**（下载解压仓库 ZIP 后）：
   - Windows：双击 `scripts\install_windows.bat`
   - macOS / Linux：运行 `bash scripts/install_mac_linux.sh`

</details>

---

## 支持格式总表：右侧能渲染什么 vs 能不能直接改

| 类别 | 接管后缀 | 右侧边栏渲染能力 | 能否直接在右侧边栏修改？ |
| :--- | :--- | :--- | :--- |
| **Markdown** | `.md`<br/>`.markdown` | 各级标题、列表、可点击待办复选框、表格、代码块、5 类 GitHub Callout、双链 `[[wikilink]]`、**全离线内联 KaTeX 数学公式**（20 个 `.woff2` 字体全内联）、YAML Frontmatter 折叠卡、大纲抽屉、深浅双主题（支持点击文件打开，也支持点右侧栏顶部 `+` 号选「Markdown 实时编辑」打开） | **能（渲染页实时直编 + 字节无损存盘）**：直接在渲染页面点击正文、标题、表格单元格（`Tab` 跳下一格）、复选框或公式弹窗原地编辑，也可一键切「分栏 / 源码」；停笔 `0.6s` 或 `Ctrl+S` 自动保存，**只序列化修改过的脏区块**（未动段落、`<!-- -->` 注释、同段软换行、CRLF/BOM 与软链接 100% 字节级无损）；AI 后台改盘 `2.5s` 自动热同步并带冲突保护 |
| **HTML** | `.html`<br/>`.htm` | **Shadow DOM 样式隔离离线渲染**（完美兼容 Antigravity `default-src 'none'` 严格沙箱），服务端自动递归内联本地相对路径 `<link rel="stylesheet">` 样式表与本地相对路径图片/SVG/字体，支持**预览 / 分栏 / 源码**三视图、标准白底画布与暗底切换、标题大纲跳转、`Ctrl+F` 搜索，以及**一键调用系统浏览器打开**（用于依赖外网 CDN 脚本的复杂交互页）；同时挂载侧栏顶部 `+` 号「HTML 页面预览」入口 | **能（分栏 / 源码实时编辑 + 无损存盘）**：默认「预览」模式只读防误触；切到「分栏」或「源码」可边改 HTML 边看右侧实时渲染，`Ctrl+S` / 停笔自动原子落盘（保持磁盘上的相对路径引用、BOM 与 CRLF 不被污染），AI 重新生成 HTML 时 `2.5s` 自动热刷新 |
| **Word** | `.docx`<br/>`.doc` | 原版多页分页 / 连续流式双视图、精确中西文 `useFELayout` 行高与 `Normal` 样式级联、动态 `PAGE`/`NUMPAGES` 页眉页脚、大纲目录跳转、**360 DPI MathType / WMF / EMF 公式**、亮度感知语义暗底、老 `.doc` 自动转换、`&gt;10 MiB` 大文件分片突破、0 字节新建空文档引导、**一键转高保真 PDF** | **只读预览 + `F5` 一键刷新**：在本机 Word / WPS / LibreOffice 编辑保存后，回侧边栏点 **「刷新」（`F5`）** 直接重读磁盘并保留当前页码（绝不冒风险写坏复杂 OpenXML 排版与公式对象） |
| **Excel** | `.xlsx`<br/>`.xlsm`<br/>`.xls` | 纯前端离线 SheetJS（`0.20.3`）引擎、多工作表标签切换、`!cols` 自适应列宽、跨分页合并单元格（`rowspan`/`colspan`）无损还原、公式栏同时显示 `=公式` 与结果、仅看匹配行过滤、500 行分页与页码直跳、`&gt;10 MiB` 分片读取、一键复制 TSV | **只读预览 + `F5` 一键刷新**：本机 Excel 改完保存后按 **「刷新」（`F5`）** 原地同步并保留当前工作表与滚动位置 |
| **PowerPoint** | `.pptx`<br/>`.ppt` | 本机 PowerPoint/WPS COM（或跨平台 **LibreOffice + `pdftoppm`/`mutool`/`gs`**）100% 原版画质逐页渲染、窄栏浮层缩略图抽屉、双列网格总览、**演讲者备注 + 本页提取文本**面板、全套幻灯片搜索、**一键转高保真 PDF** | **只读预览 + `F5` 一键刷新**：本机 PPT 改完保存后按 **「刷新」（`F5`）** 重新渲染当前页 |

### 五端通用零缓存实时「文件」抽屉（解决宿主目录缓存不刷新）

全部 5 个查看器顶栏均内置 **`文件`** 抽屉，每次点开或点 **`↻` / `刷新`** 均直接调用 `fs.readdirSync` 实时扫盘（零目录缓存）。当你在看 `文件夹 A/小 a` 的同时 Agent 在 `文件夹 B` 下新建了 `小 b`，无需依赖宿主自带的静态目录缓存，点开 **`文件`** 即可立刻看到带 `刚刚` 标记的新文件（支持 **本格式原地秒切** 与 **「全部」跨格式新开侧栏标签**，也可粘贴任意路径一键切根扫盘）。

> [!NOTE]
> **关于现成 `.pdf` 文件**：Antigravity 桌面端右侧边栏已原生内置 PDF 阅读器，因此本插件不重复接管 `.pdf` 后缀，而是提供把 Word / PPT **一键导出高保真 PDF 并自动在原生 PDF 侧栏打开**的能力（在「文件 → 全部」中点击 `.pdf` 也会直接调起原生 PDF 侧栏）。

---

## 界面预览

| Markdown 渲染页实时直编（深色 + 离线 KaTeX） | HTML 隔离渲染与分栏实时编辑 |
| :---: | :---: |
| <img src="docs/screenshots/preview-md-editor.png" alt="Markdown 实时直编" width="420" /> | <img src="docs/screenshots/preview-html-viewer.png" alt="HTML 页面预览" width="420" /> |
| **Word 多页排版与页眉页脚还原** | **Excel 多表与公式查看器** |
| <img src="docs/screenshots/preview-docx-viewer.png" alt="Word 多页预览" width="420" /> | <img src="docs/screenshots/preview-xlsx-viewer.png" alt="Excel 预览" width="420" /> |
| **PowerPoint 浮层缩略图与全文搜索** | |
| <img src="docs/screenshots/preview-ppt-viewer.png" alt="PowerPoint 预览" width="420" /> | |

---

## 跨平台兼容性

| 能力模块 | Windows（未装 Office/LO） | Windows + MS Office / WPS | Windows / macOS / Linux + LibreOffice |
| :--- | :---: | :---: | :---: |
| **Markdown `.md` / `.markdown` 渲染直编 + 离线 KaTeX** | ✅ 完整支持 | ✅ 完整支持 | ✅ 完整支持 |
| **HTML `.html` / `.htm` 隔离预览 + 本地样式/图片内联** | ✅ 完整支持 | ✅ 完整支持 | ✅ 完整支持 |
| **Word `.docx` 离线预览**（分页/连续、大纲、搜索、暗底、`&gt;10 MiB`） | ✅ 完整支持 | ✅ 完整支持 | ✅ 完整支持 |
| **Excel `.xlsx` / `.xlsm` / `.xls` 预览**（多表、合并格、公式栏） | ✅ 完整支持 | ✅ 完整支持 | ✅ 完整支持 |
| **360 DPI MathType / WMF / EMF 公式内联矢量化**（Windows 内置 GDI+） | ✅ 完整支持 | ✅ 完整支持 | ⚠️ 一键切高保真 PDF 查看 |
| **老版 `.doc` 自动转码 &amp; Word/PPT 一键导出高保真 PDF** | ❌ | ✅ 完整支持 | ✅ 完整支持（`soffice`） |
| **PowerPoint `.pptx` / `.ppt` 逐页高清缩略图与全文搜索** | ❌ | ✅ 完整支持 | ✅ 完整支持（`soffice` + `pdftoppm` / `mutool` / `gs`）* |

*\*在 macOS / Linux（或未装 PowerPoint 的 Windows）上，安装 LibreOffice 与 `poppler`（macOS：`brew install --cask libreoffice && brew install poppler`；Ubuntu/Debian：`sudo apt install libreoffice poppler-utils`）即可启用完整逐页缩略图预览；仅装 LibreOffice 亦可直接一键导出高保真 PDF 在侧栏预览。*

---

## 源码构建（开发者）

```bash
npm install
npm run build
agy plugin validate ./office-viewer --strict
```

## 致谢与开源协议

本项目基于 [MIT License](./LICENSE) 开源。

底座源自 [`jyzhu-lab/antigravity-office-viewer`](https://github.com/jyzhu-lab/antigravity-office-viewer)（`v1.4.0`，MIT，作者 JY Zhu），在此基础上完成了 `v1.5.0–v1.8.0` 的系统性重构与扩展（新增 Markdown 所见即所得无损直编与全内联离线 KaTeX、HTML Shadow-DOM 隔离离线预览与本地资源内联及分栏直改、五端通用零缓存实时扫盘「文件」抽屉、Word 多页与精确中西文行高/动态页眉页脚/`outlineLvl` 大纲/宽表单保护、修根 Word COM `[ref]0` 僵尸进程泄漏、SheetJS `0.20.3` 升级与跨页合并修复、跨平台 LibreOffice + `pdftoppm` PPT 逐页切图回退、五端 `F5` 一键刷新与窄侧栏两行顶栏优化）。

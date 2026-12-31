# Antigravity Local Preview

一款专为 **Google Antigravity** 打造的**全离线、只读、侧边栏文件预览 MCP App 插件**，无需安装 Microsoft Office 或联网，即可在 Antigravity 侧边栏直接高保真预览 `.docx`、`.pptx`、`.xlsx`、`.xls`、`.csv`、`.html` / `.htm` 文件。

仓库同时包含**完整源码**与**可直接安装的构建产物**（`server/index.mjs` 与单文件自包含的 `dist/viewer.html`），克隆即用，也支持随时修改源码重新构建。

---

## 核心特性

### Word（`.docx`）高保真排版引擎
- **高保真 / 简洁双视图**：默认以接近 Word 原生页面效果的「高保真」模式呈现，可一键切换至轻量「简洁」阅读模式。
- **ECMA-376 分节与分页**：精准处理分节符、分页符、`pageBreakBefore` 与 `lastRenderedPageBreak` 去重，避免空白页；支持跨页表格拆分并自动重复 `<w:tblHeader/>` 表头行；对未内嵌分页标记的程序生成文档（如 `python-docx`）自动溢出分页。
- **目录（TOC）与动态域**：自动计算右对齐点线/虚线前导符，支持目录点击平滑跳转书签；支持分节动态页码域（`PAGE` / `NUMPAGES` / `SECTIONPAGES`、罗马数字、破折号页码、中文数字等）与首页不同（`titlePg`）页眉页脚。
- **原生数学公式与图形**：直接将 OOXML OMML 数学公式转换为浏览器原生 W3C MathML（支持上下标、根号、分式、矩阵、求和/积分、公式对齐等）；支持 WPS 文本框、居中锚定图、VML 图像及纯 JS `.wmf` 矢量图转 SVG 渲染。
- **中英文排版细节**：支持东亚主题字体回退、双脚本字体栈、`*Chars` 字符缩进、分散对齐（`distribute`）与外框/内框独立表格边框。

### PowerPoint（`.pptx`）幻灯片预览
- 自适应 4:3、16:9 及自定义宽高比缩放与页码标签对齐。
- 支持原生 OMML 数学公式（`<a14:m>` / `<mc:AlternateContent>`）、动态域、自定义项目符号、花括号/方括号等预设矢量图形、`<a:tile>` 纹理平铺以及固定列宽表格。

### Excel / 表格（`.xlsx` / `.xls` / `.csv`）
- 多工作表标签切换，显示 Excel 风格列标（`A, B, C...`）与行号。
- 完整支持合并单元格（`colspan` / `rowspan`）、列宽与隐藏行列、格式化文本与多行换行显示。

### HTML（`.html` / `.htm`）与通用交互
- **预览 / 源码**双模式切换。
- **零重排全文搜索**：实时统计命中数，支持 `Enter` / `Shift+Enter` 快速上下定位。
- **缩放与快捷操作**：支持工具栏按钮与 `Ctrl + 滚轮` 缩放、一键复制纯文本、自动适配 Antigravity 明暗主题。
- **全离线安全隔离**：遵循 MCP App 默认 CSP，不发起任何外部网络请求。

---

## 目录结构

```text
antigravity-local-preview/
├── plugin.json          # Antigravity 插件清单
├── mcp_config.json      # MCP stdio 服务配置
├── assets/logo.svg      # 插件图标
├── server/index.mjs     # 编译后的独立 MCP Server（零运行时依赖）
├── dist/viewer.html     # 编译后的全离线单文件预览页面
├── src/
│   ├── build.mjs        # esbuild 构建与编译期补丁脚本
│   ├── server.mjs       # MCP Server 源码
│   ├── viewer.js        # 前端渲染与交互源码
│   ├── viewer.css       # 预览器样式
│   └── viewer.template.html
├── package.json
├── LICENSE
└── README.md
```

---

## 快速安装（开箱即用，无需编译）

前置要求：本地已安装 **Node.js >= 20**。

将本仓库直接克隆到 Antigravity 的插件目录即可：

### Windows (PowerShell)
```powershell
git clone https://github.com/Huo-E/antigravity-local-preview.git "$env:USERPROFILE\.gemini\config\plugins\local-preview"
```

### macOS / Linux
```bash
git clone https://github.com/Huo-E/antigravity-local-preview.git ~/.gemini/config/plugins/local-preview
```

克隆完成后，Antigravity 会自动发现 **Local Preview** 插件（如未立即显示，刷新插件列表或重启 Antigravity 即可）。此后直接点击 `.docx` / `.pptx` / `.xlsx` / `.xls` / `.csv` / `.html` 文件即可在侧边栏打开预览。

---

## 从源码构建与开发

如果你修改了 `src/` 中的代码，只需重新安装开发依赖并构建：

```bash
npm install

# 仅构建到当前仓库的 server/ 与 dist/
npm run build

# 构建并自动部署到本机 ~/.gemini/config/plugins/local-preview
npm run build:install
```

你也可以通过环境变量 `LOCAL_PREVIEW_PLUGIN_DIR` 指定自定义的插件部署目录：

```powershell
$env:LOCAL_PREVIEW_PLUGIN_DIR="D:\custom\plugins\local-preview"
npm run build
```

> 提示：MCP Server 每次打开预览时都会动态读取 `dist/viewer.html`，修改前端后重新构建即可生效，无需重启服务；修改 `src/server.mjs` 后在 Antigravity 的 MCP Servers 设置中重启 `local-preview_viewer` 即可。

---

## 版本记录

### v1.4.0
- 重构 DOCX 分节/分页、目录点线前导符、动态页码域与跨页表格表头重复机制。
- 新增 DOCX OMML → 原生 MathML 转换、纯 JS `.wmf` → SVG 渲染与中英文字体回退修复。
- 升级 XLSX/XLS/CSV 渲染器（合并单元格、Excel 列标、列宽与隐藏行列）。
- 优化 PPTX 动态比例缩放、全文搜索快捷键与快速切文件竞态防护。

---

## 开源协议

本项目基于 [MIT License](./LICENSE) 开源。

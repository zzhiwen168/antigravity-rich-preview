# Rich File Preview (Antigravity Plugin)

> 高保真 **Google Antigravity 桌面版** 侧边栏富文件渲染插件（**零 `npm install` 开箱即用**）—— 点击文件即自动渲染 **HTML / 网页 PPT、PowerPoint、Word、Excel / CSV**，并附带独立 Sidecar 文件预览面板与 Agent MCP 联动能力。
>
> A **zero-install, self-contained** rich file viewer plugin for **Google Antigravity Desktop** combining an **MCP App custom file viewer** (click-to-render right in file tabs) and a **Sidecar auxiliary pane** for HTML, web slide decks, PowerPoint, Word, Excel, PDF, Markdown, and images.

---

## 核心特性 / Features

### 1. 点击即自动渲染（MCP App Custom File Viewer）
通过 Antigravity 官方 `com.google.antigravity/ui` 的 `type: "file"` 扩展名认领机制，点击以下文件自动以富媒体渲染视图打开，替代原本的纯源码预览（保留原生 PDF / Markdown / 图片查看器不覆盖），直接复用 Antigravity 顶部原生标签栏，视图内无冗余重复标签条：

- **HTML / 网页 PPT（`.html`, `.htm`）**
  - **默认完整交互渲染（异源沙箱隔离）**：点击 `.html`/`.htm` 直接在无 `allow-same-origin` 的独立沙箱 `<iframe>` 中完整运行页面脚本、翻页按钮、键盘快捷键（`←`/`→`/`F` 全屏）、Canvas/SVG 动画与导出 PDF，内置安全内存态 `localStorage`/`sessionStorage`/`history`/`BroadcastChannel` 兼容垫片；右上角极简折叠胶囊可随时展开切换 `自动 / 原生 / 1440 / 1600 / 1920 / 移动 / 源码 / 安全静态`。
  - **一键切换安全静态 / 隔离沙箱**：悬浮控制条内置 **`安全静态`** 切换（无脚本 `sandbox=""` + CSP + DOMPurify 零脚本净化预览），静态视图亦支持一键 **「隔离沙箱打开」**（推送至 Sidecar 预览）。
  - 内置 **`源码`** 视图，支持在具备写权限时直接编辑并保存写回本地文件（严格绑定当前文件会话 URI）。
- **PowerPoint（`.pptx`, `.ppt`）**
  - **双引擎自动选择**：Windows 本机检测到 Microsoft PowerPoint 时，经跨进程锁与 `AutomationSecurity=3`（强制禁用宏）静默调用 COM 导出高清 PNG 幻灯片 + 提取演讲备注（原子发布缓存）；跨平台支持 LibreOffice 无头转换；无 Office 环境或失败时自动回退内置零依赖纯 JS **OOXML 解析渲染器**（内置 ZIP 炸弹体积上限保护）。
  - 支持键盘 `←`/`→` 翻页、缩略图栏、缩放适应、演讲备注面板，工具栏一键切换 `Office 高保真` ↔ `极速 OOXML`。
- **Word（`.docx`, `.doc`, `.rtf`）**
  - `.docx` 默认使用本地离线 **`docx-preview`** 毫秒级渲染，并自动按侧边栏宽度等比缩放 A4 页面。
  - 支持一键切换 **Office COM / LibreOffice 高保真 PDF 视图**（`.doc` 与 `.rtf` 自动走高保真 PDF + 离线 PDF.js 懒加载分页渲染）。
- **Excel / CSV（`.xlsx`, `.xlsm`, `.csv`, `.tsv`）**
  - **极速零往返 CSV/TSV 引擎**：MCP App 点击 `.csv`/`.tsv` 直接在浏览器端以切片式 RFC-4180 解析器本地毫秒级渲染（5 万行仅 ~35ms，零底座往返、零写盘），自动识别 UTF-8 / UTF-16 / GB18030 中文编码与 `,` / `\t` / `;` / `|` 分隔符（支持工具栏一键切换）。
  - **ExcelJS 懒提取引擎**：`.xlsx` / `.xlsm` 采用无高危漏洞的 **ExcelJS** 按工作表与可见页懒加载，自动裁切尾部幽灵空白行列。
  - **专业表格交互与平滑排版**：默认每页 **50 行**（可切 `50 / 100 / 200 行/页`）、**首行表头冻结**（翻页/滚动列名始终置顶）、**点击列标题数值感知排序**（`▲/▼`）、**全表跨页实时搜索**、**拖拽列边界自由调宽**、**单行紧凑省略**（可选切换受限自动换行）与顶部可展开单元格详情/公式栏，四周留足舒适滑动留白空间。

### 2. 独立 Sidecar 多窗口面板（标签页 / 并排分屏 + 内存上限可控）
在 Antigravity 右侧栏 **`+`** 菜单或左侧栏 **Plugins** 打开 **File Preview** 面板，补足 `antigravity-file://` 的 10 MiB 单文件边界：
- **多文件同时预览与分屏对比**：支持一次打开多个文件（含一次拖入/多选多个文件），顶部标签栏可一键切换 **`标签`**（0ms 秒切且保留滚动/页码状态）或 **`分屏`**（同时并排显示 2–3 个窗口对比查看）；点击右上角 **`⚙️`** 可自定义 **最大同时预览窗口数（1–8，默认 3 个）**，支持固定关键窗口（`📌`），超出上限自动关闭最早未固定窗口并彻底销毁 PDF/iframe 释放内存。
- **文件右键菜单与快捷定位**：在文件列表（支持切换「全部文件」显示代码/配置等全部工作区文件）及标签栏上右键任意文件，提供 **复制绝对路径（Copy Path）**、**复制相对路径**、**复制文件名**、**在资源管理器中显示（Show in Explorer）** 与 **并排分屏打开**；列表项悬停亦带一键复制路径与打开资源管理器快捷图标。
- **远程 SSH 服务器文件本地渲染**：自动发现 `~/.ssh/config` 主机别名（如 `myserver-sz`），支持在顶部路径栏直接输入 `myserver-sz:/path/file.html` / `ssh://host/path/file.pdf` 或在左侧「远程 SSH 服务器」抽屉浏览远端目录，通过无交互 `BatchMode=yes` 安全拉取至本地有界缓存并调用全部本地引擎高保真渲染（支持 Office/PDF/Excel/CSV/HTML/Markdown/图片，右键支持重新拉取与复制远程路径）。
- **严格隔离安全**：HTML 预览采用无 `allow-same-origin` 的异源 `<iframe sandbox="allow-scripts allow-forms allow-popups allow-modals allow-downloads">`（可选关闭 JS），Markdown 经 DOMPurify 净化，本地资源内联严格限制在当前 HTML 所在目录内（远程缓存 HTML 禁用同目录内联防跨文件泄漏），敏感凭证文件与可执行程序一律拒绝读取或启动（文件操作仅在系统文件管理器中定位选中）。
- 自动扫描当前工作区可预览文件、支持拖拽/本地文件选择器、历史记录与路径直达，并支持保存时自动热刷新。
- 附带 **PDF（懒加载）、Markdown、SVG 与图片** 离线预览。

### 3. Agent MCP 联动与自动更新（`preview_file` / `list_previewable_files` / `configure_preview` / `update_plugin`）
- 内置 MCP 工具、Skill 与 Rule：当 Agent 生成或修改 HTML / PPT / Word / Excel 文件时，可自动推送到侧边栏预览面板，也可通过 `configure_preview` 随时调整最大同时预览窗口数（默认 3）、默认布局模式与自动更新开关。
- **自动更新（Auto-Update）**：支持 Git Fast-Forward 与 GitHub Release ZIP 双通道安全自更新（默认每 6 小时后台静默检测安装目录，自动跳过开发仓库防误覆盖，内置 SemVer 防降级门禁、JS 语法预检、备份回滚与 MCP/Sidecar 自动热重载）；也可在侧边栏右上角 **`⚙️`** 设置面板点击「检查更新 / 立即更新」、在对话中调用 `update_plugin` 工具，或在终端执行 `npm run update`。

---

## 环境要求 / Requirements

- **Google Antigravity Desktop**（支持 MCP Apps `v2.34.0+` 与 Sidecar UI）
- **零运行时依赖**：所有 MCP / Sidecar 运行时与离线渲染库已预打包内置，无需执行 `npm install`（Antigravity 内置 Node.js 运行时即可直接运行）。
- **可选（用于 `.pptx`/`.ppt`/`.doc` 高保真 Office 渲染）**：
  - Windows：已安装 Microsoft Office（PowerPoint / Word）或 LibreOffice
  - macOS / Linux：已安装 LibreOffice（未安装时 `.pptx` / `.docx` / `.xlsx` / `.html` 仍可直接通过内置纯 JS 引擎渲染）

---

## 安装方式 / Install

### 方式一：通过 Antigravity CLI 一键安装（推荐）

```bash
agy plugin install zzhiwen168/antigravity-rich-preview
```

### 方式二：克隆后秒装（零 `npm install`）

```bash
git clone https://github.com/zzhiwen168/antigravity-rich-preview.git
cd antigravity-rich-preview
node scripts/install.mjs
```

安装完成后，在 **Antigravity Desktop** 中：
1. 打开 **Customizations → Installed → Rich File Preview**。
2. 确认插件与 **Rich File Preview** Sidecar 已开启（如为升级覆盖，可在 **MCP** 下点击 **Restart** 重载）。
3. 直接在文件树或对话中点击任意 `.html` / `.pptx` / `.docx` / `.xlsx` / `.csv` 文件即可自动渲染。

---

## 项目结构 / Repository Layout

```text
antigravity-rich-preview/
├── plugin.json                        # Antigravity 插件清单（符合官方 v1 Schema）
├── mcp_config.json                    # MCP 服务配置（指向预打包 mcp/dist/server.mjs）
├── assets/logo.svg                    # 1:1 矢量图标
├── rules/AGENTS.md                    # Agent 自动联动规则
├── skills/rich-preview/SKILL.md       # Agent 技能说明
├── scripts/
│   ├── build.mjs                      # 自包含零依赖打包脚本
│   ├── install.mjs                    # 跨平台一键安装脚本
│   └── update.mjs                     # 命令行检查与一键更新脚本
├── mcp/
│   ├── dist/                          # 预打包零依赖 MCP 服务端 + 单文件 MCP App 查看器
│   ├── server.mjs                     # MCP 服务端源码
│   └── app/                           # MCP App 查看器源码（HTML / PPT / Word / Excel）
└── sidecars/file_preview/
    ├── sidecar.json                   # Sidecar AUX_PANE / SIDEBAR 配置
    ├── dist/                          # 预打包零依赖 Sidecar 服务端
    ├── main.mjs                       # Sidecar 服务端源码
    ├── lib/                           # HTML / Office COM / OOXML / Excel / 扫描与状态模块
    └── ui/                            # 独立侧边栏面板前端与离线 vendor 依赖
```

---

## 本地开发与重新打包 / Development

```bash
# 安装构建依赖（仅修改源码时需要）
npm run setup

# 重新打包所有零依赖运行时与前端产物
npm run build

# 运行自动化安全与功能回归测试
npm test

# 独立启动 Sidecar 面板用于浏览器调试（自动生成每次启动随机 Token）
node sidecars/file_preview/dist/main.mjs --standalone-port=0
```

---

## License

[MIT](./LICENSE)

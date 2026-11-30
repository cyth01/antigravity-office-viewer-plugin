<div align="center">
  <img src="assets/logo.svg" alt="Antigravity Office Viewer Logo" width="84" height="84" />
  <h1>Antigravity Office Viewer Plugin</h1>
  <p><strong>Google Antigravity 官方协议 MCP App 插件 —— 在右侧边栏与文件标签页原生预览 Word / Excel / CSV / PowerPoint</strong></p>
  <p>
    <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-16a34a" alt="MIT License" /></a>
    <img src="https://img.shields.io/badge/Antigravity-MCP%20App%20Plugin-2563eb" alt="Antigravity MCP App" />
    <img src="https://img.shields.io/badge/Node.js-%3E%3D22-339933" alt="Node.js >= 22" />
    <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS%20%7C%20Linux-475569" alt="Cross Platform" />
    <img src="https://img.shields.io/badge/零注入%20%7C%20纯本地离线-100%25%20官方插件规范-0f766e" alt="Official Protocol" />
  </p>
  <p>
    <a href="./README.md">English</a> · <strong>简体中文</strong>
  </p>
  <p>
    <a href="#核心特性">核心特性</a> ·
    <a href="#支持格式">支持格式</a> ·
    <a href="#快速安装与卸载">快速安装</a> ·
    <a href="#快捷键与交互">快捷键</a> ·
    <a href="#内置-mcp-工具">MCP 工具</a>
  </p>
</div>

---

> **100% 遵循 Google Antigravity 官方插件与 MCP App（SEP-1865）规范**：无需 `winmm.dll` 注入、无需开启 CDP 调试端口、不修改任何客户端安装文件、零外部网络请求，全部渲染在本地沙箱内完成，完全保护你的文档隐私。

## 核心特性

- **点击链接原生直开（`type: "file"` 入口）**  
  在聊天框或项目文件树中**直接左键点击**任意 `.docx` / `.doc` / `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv` / `.ods` / `.pptx` / `.ppt` 链接，即可像 `.md` / `.png` / `.pdf` 一样在右侧边栏原生打开预览。
- **专为 AI 文档高频迭代工作流打造**
  - **全局自动弹窗规则（`rules/AGENTS.md`）**：AI 每次生成或修改完 Word / Excel / PPT，自动推送最新版到右侧边栏预览，免手动翻文件夹。
  - **同目录多版本标签快切**：顶部横排展示同目录全部文档，支持单标签关闭（`×`）、**关其他**、**全关**与**恢复**，方便反复对比多个版本。
  - **实时自动跟随（Live Reload）**：文档被覆盖保存或同目录生成新版本时自动刷新/切换。
  - **对话级文档归集与防串台**：抽屉顶部按时间倒序汇总本对话全部 Office 文档，下拉框按 `[项目] 项目名 - 子对话名` / `[对话] 对话名` 清晰展示；「最近查看」默认折叠；后台其他对话完成任务时不会强行覆盖当前阅读界面。
- **顺手的阅读与效率工具**
  - **`Ctrl + 滚轮` 平滑缩放**（40%–250%）、`Ctrl + +` / `Ctrl + -` 及 `Ctrl + 0` 一键自适应宽度。
  - **一键外部打开（↗）与文件定位（🔍）**：直接调用系统默认 WPS / Microsoft Office 编辑，或在 Windows 资源管理器 / macOS Finder 中精准高亮定位该文件。
  - **内置 `read_office_text` MCP 工具**：Agent 可直接读取 Word 正文、Excel 多表内容与 PPT 幻灯片文本及演讲者备注，无需临时写解析脚本。

## 支持格式

| 类型 | 支持后缀 | 渲染与交互能力 |
| :--- | :--- | :--- |
| **Word 文档** | `.docx`、`.doc` | **原版排版**（`docx-preview` 还原分页/表格/图片）与 **清爽阅读**（`mammoth` 适配浅深主题）双模式切换，`Ctrl + 滚轮` 缩放与自动适应宽度 |
| **Excel / 表格** | `.xlsx`、`.xls`、`.xlsm`、`.csv`、`.tsv`、`.ods` | 多工作表底部标签、固定行列号、合并单元格、点击单元格显示**公式与内容查看栏**（支持一键复制）、行内容实时筛选、大表分段加载、自动识别 UTF-8 / GB18030 中文 CSV |
| **PowerPoint** | `.pptx`、`.ppt` | **连续滚动**（类 PDF 快速上下浏览）与 **单页翻页**（`←` / `→` 方向键）双模式、缩放控制、自动提取并展示**演讲者备注** |
| **旧版二进制格式** | `.doc`、`.ppt` | Windows 自动调用本机 WPS Office / Microsoft Office COM（其他平台回退 LibreOffice）后台静默转换并本地缓存 |

## 环境要求

- **Google Antigravity**（桌面端 2.0+，建议 `v2.34+` 以完整支持 `type: "file"` 文件标签页直开）
- **Node.js 22+**
- *（可选）* 仅需预览旧版 `.doc` / `.ppt` 时，需要本机已安装 WPS Office、Microsoft Office 或 LibreOffice。

## 快速安装与卸载

### Windows（PowerShell）

```powershell
git clone https://github.com/cyth01/antigravity-office-viewer-plugin.git
cd antigravity-office-viewer-plugin
.\install.ps1
```

卸载：
```powershell
.\uninstall.ps1
```

### macOS / Linux

```bash
git clone https://github.com/cyth01/antigravity-office-viewer-plugin.git
cd antigravity-office-viewer-plugin
chmod +x ./install.sh ./uninstall.sh
./install.sh
```

卸载：
```bash
./uninstall.sh
```

### 手动安装

1. 将本仓库复制到 `~/.gemini/config/plugins/office-viewer/`。
2. 安装依赖并打包单文件离线前端（`dist/app.html`）：
   ```bash
   cd ~/.gemini/config/plugins/office-viewer
   npm install --no-audit --no-fund
   npm run build
   ```
3. Antigravity 会自动发现 `~/.gemini/config/plugins/` 下的插件，可在左侧 **Customizations → Office Viewer** 随时开关或管理。

## 快捷键与交互

| 快捷键 / 操作 | 功能说明 |
| :--- | :--- |
| **左键点击 Office 链接** | 直接在 Antigravity 右侧原生文件标签页中预览 |
| **`Ctrl + 鼠标滚轮`** | Word / PowerPoint 平滑缩放（40%–250%） |
| **`Ctrl + +` / `Ctrl + -`** | 放大 / 缩小视图 |
| **`Ctrl + 0`** | 一键自适应侧边栏宽度 |
| **`←` / `→` / `PgUp` / `PgDn`** | PPT 单页模式下翻页 |
| **`Ctrl + V`** | 在预览面板空白处粘贴本地路径直接打开 |
| **文件拖拽** | 从 Windows 资源管理器 / Finder 直接拖入 Office 文件预览 |

## 内置 MCP 工具

| 工具名 | 作用域 | 说明 |
| :--- | :--- | :--- |
| `view_office_file` | 宿主原生 `file` 入口 | 点击聊天或工作区中的 Office 文件链接时由客户端自动调用 |
| `open_office_file` | AI + 应用（`aux_pane` / `global`） | 在侧边栏打开或刷新指定文档、同目录版本与对话文档抽屉 |
| `read_office_text` | AI 模型可调用 | 直接提取本地 Word / Excel / CSV / PPT 的可读文本与演讲者备注 |

## 开源协议

[MIT](./LICENSE) © [cyth01](https://github.com/cyth01)

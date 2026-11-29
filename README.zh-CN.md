# Antigravity Office Viewer Plugin

简体中文 | [English](./README.md)

一款严格遵循 **Google Antigravity 官方插件与 MCP App（SEP-1865）规范** 的本地侧边栏插件，支持在 Antigravity 2.0 桌面端右侧边栏中直接快速预览 **Word（`.docx` / `.doc`）**、**Excel（`.xlsx` / `.xls` / `.csv`）** 和 **PowerPoint（`.pptx` / `.ppt`）** 文件。

零客户端注入、零修改安装目录、完全本地离线渲染、保护文档隐私。

## 核心特性

- **Word 预览（`.docx` / `.doc`）**
  - 支持一键切换 **原版排版**（基于 `docx-preview`，保留分页、表格、图片与缩放自适应）和 **清爽阅读**（基于 `mammoth`，自动适配 Antigravity 浅色/深色主题）。
- **Excel / CSV 预览（`.xlsx` / `.xls` / `.csv`）**
  - 多工作表底部标签切换、固定列号与行号、合并单元格支持、行内容实时筛选、大表格分段加载；CSV 自动兼容 UTF-8 与 GB18030/GBK 中文编码。
- **PowerPoint 预览（`.pptx` / `.ppt`）**
  - 支持 **连续滚动**（类似 PDF 快速上下浏览）和 **单页翻页**（支持键盘 `←` / `→` 切换）两种模式，随侧边栏宽度自适应缩放。
- **旧版 `.doc` / `.ppt` 兼容**
  - Windows 下自动调用本机已安装的 WPS Office 或 Microsoft Office COM（其他平台回退 LibreOffice）静默转换并本地缓存。
- **专为 AI 文档迭代工作流打造**
  - **全局自动弹窗规则（`rules/AGENTS.md`）**：AI 每次生成或修改完 Word / Excel / PPT 后，自动推送到右侧边栏预览，免手动找文件夹。
  - **同目录多版本标签快切**：顶部横排展示同目录文档，支持单标签关闭（`×`）、**关其他**、**全关**与**恢复**。
  - **实时自动跟随**：文档被覆写或同目录生成新版本时自动刷新/切换。
  - **按对话归集文档**：抽屉顶部展示当前对话出现过的全部 Office 文档（越新越靠上），下拉框按 `[项目] 项目名 - 子对话名` / `[对话] 对话名` 区分展示；「最近查看」默认折叠；文件夹默认定位到当前对话目录。
  - **跨对话防串台保护**：后台其他对话完成任务时，不会强行覆盖你当前正在阅读的文档，仅以顶部轻提示条通知。

## 环境要求

- **Google Antigravity**（桌面端 2.0+）
- **Node.js 22+**（使用内置 `node:sqlite` 只读获取对话标题与项目路径）
- 可选：仅当需要预览旧版 `.doc` / `.ppt` 时，需要本机已安装 WPS Office、Microsoft Office 或 LibreOffice。

## 快速安装

### Windows（PowerShell）

下载或克隆本仓库后，在仓库目录中执行：

```powershell
.\install.ps1
```

### macOS / Linux

```bash
chmod +x ./install.sh
./install.sh
```

### 手动安装

1. 将本仓库内容复制到 `~/.gemini/config/plugins/office-viewer/`。
2. 安装依赖并打包单文件前端 UI：
   ```bash
   cd ~/.gemini/config/plugins/office-viewer
   npm install --no-audit --no-fund
   npm run build
   ```
3. Antigravity 会自动发现并加载 `~/.gemini/config/plugins/` 下的插件，无需重启应用，可在左侧 **Customizations** 页面随时启用、禁用或卸载。

## 日常使用

- **自动弹出预览**：在任意项目或普通对话里让 AI 生成/修改 Word、Excel、PPT，右侧会自动弹出并更新到最新版本。
- **手动浏览**：点击右侧栏顶部 `+` 菜单（或左侧导航栏的 **Office Viewer**），即可查看本对话文档、浏览本地文件夹、从系统资源管理器拖入文件，或按 `Ctrl+V` 粘贴路径直开。

## 已知平台边界说明

以下属于 Antigravity 客户端当前 MCP App 沙箱机制本身的限制：
- 无法劫持聊天消息中点击蓝色 `file:///...docx` 链接的默认行为（由客户端内置 `fileView` 接管）。
- 无法将聊天消息中的文件芯片直接拖入右侧隔离 `iframe`（从 Windows 资源管理器 / Finder 拖入文件可正常生效）。
- 通过 `+` 手动打开时，宿主机暂未在 `hostContext` 中传入当前前台对话 ID；可使用抽屉内下拉框一键切换对话，或由 AI 调用 `open_office_file` 精确绑定。

## 开源协议

[MIT](./LICENSE)

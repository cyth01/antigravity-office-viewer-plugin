# Antigravity Office Viewer Plugin

简体中文 | [English](./README.md)

一款严格遵循 **Google Antigravity 官方插件与 MCP App（SEP-1865）规范** 的本地侧边栏与文件标签页插件，支持在 Antigravity 2.0 桌面端原生预览与读取 **Word（`.docx` / `.doc`）**、**Excel / 表格（`.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv` / `.ods`）** 和 **PowerPoint（`.pptx` / `.ppt`）** 文件。

零 DLL 注入、零 CDP 魔改、零修改客户端安装目录、100% 本地离线安全运行。

## v2.0.0 重磅升级

- **点击链接原生直开（`type: "file"` 入口）**：在聊天消息或工作区文件树中，**直接左键点击**任意 `.docx` / `.doc` / `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv` / `.ods` / `.pptx` / `.ppt` 链接，即可像 `.md` / `.png` / `.pdf` 一样直接在右侧边栏打开预览！
- **`Ctrl + 滚轮` 平滑缩放 & 快捷键**：Word 和 PPT 均支持 `Ctrl + 滚轮`（40%–250%）、`Ctrl + +` / `Ctrl + -` 与 `Ctrl + 0` 一键自适应宽度。
- **Excel 公式与单元格查看栏**：点击任意单元格高亮显示坐标、原始公式（`=SUM(...)`）或内容，支持一键复制；新增 `.xlsm`、`.tsv`、`.ods` 格式支持。
- **PowerPoint 演讲者备注**：自动解析 `.pptx` 演讲者备注，提供可折叠备注面板并随翻页实时同步。
- **一键外部打开 & 资源管理器定位**：工具栏新增「在文件管理器定位（🔍）」与「用系统默认软件 WPS/Office 打开（↗）」，方便直接编辑或拖出发送。
- **内置 `read_office_text` MCP 工具**：Agent 可直接提取 Word 正文、Excel 多表数据、PPT 幻灯片文本与备注，无需临时写解析脚本。

## 完整特性

- **Word 预览（`.docx` / `.doc`）**：一键切换 **原版排版**（`docx-preview`）与 **清爽阅读**（`mammoth`，自动适配浅色/深色主题），支持 `Ctrl + 滚轮` 缩放与宽度自适应。
- **Excel / 表格预览（`.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv` / `.ods`）**：多工作表标签、固定行列号、合并单元格、公式查看复制栏、行内容实时筛选、大表分段加载，以及 UTF-8 / GB18030 中文 CSV 自动识别。
- **PowerPoint 预览（`.pptx` / `.ppt`）**：支持 **连续滚动** 与 **单页翻页**（`←` / `→` 方向键）、缩放自适应与演讲者备注。
- **旧版 `.doc` / `.ppt` 兼容**：Windows 下自动调用本机 WPS Office / Microsoft Office COM（其他平台回退 LibreOffice）静默转换并本地缓存。
- **专为 AI 文档迭代工作流打造**：
  - **全局自动弹窗规则（`rules/AGENTS.md`）**：AI 生成或修改 Office 文件后自动推送到右侧栏预览。
  - **同目录多版本快切条**：支持单标签关闭（`×`）、**关其他**、**全关**与**恢复**。
  - **实时自动跟随**：文档覆写或同目录生成新版本时自动刷新/切换。
  - **对话级文档归集**：抽屉顶部按时间倒序汇总本对话全部 Office 文档，下拉框按 `[项目] 项目名 - 子对话名` / `[对话] 对话名` 区分展示，「最近查看」默认折叠，并带跨对话防串台保护。

## 环境要求

- **Google Antigravity**（桌面端 2.0+，建议 2.34+ 以支持原生 `file` 文件标签页直开）
- **Node.js 22+**
- 可选：仅预览旧版 `.doc` / `.ppt` 时需要本机已安装 WPS Office、Microsoft Office 或 LibreOffice。

## 快速安装与卸载

### Windows（PowerShell）

```powershell
.\install.ps1
# 卸载：
.\uninstall.ps1
```

### macOS / Linux

```bash
chmod +x ./install.sh ./uninstall.sh
./install.sh
# 卸载：
./uninstall.sh
```

### 手动安装

1. 将本仓库复制到 `~/.gemini/config/plugins/office-viewer/`。
2. 安装依赖并打包单文件 UI：
   ```bash
   cd ~/.gemini/config/plugins/office-viewer
   npm install --no-audit --no-fund
   npm run build
   ```
3. Antigravity 会自动加载插件，无需重启，可在 **Customizations** 页面随时管理。

## 开源协议

[MIT](./LICENSE)

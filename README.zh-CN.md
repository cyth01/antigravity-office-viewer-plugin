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

- **点击链接原生直开（`type: "file"` 入口 + 大文件兜底）**  
  在聊天框或项目文件树中**直接左键点击**任意 `.docx` / `.doc` / `.xlsx` / `.xls` / `.xlsm` / `.csv` / `.tsv` / `.ods` / `.pptx` / `.ppt` 链接，即可直接在右侧边栏原生打开预览；超过宿主 `10 MiB` 代理上限时自动定位本地文件直读。
- **Word 学术与长文档增强**
  - **原生 OMML → MathML 数学公式引擎（`src/omml.js`）**：纯离线将 Word 公式（分式、根式、积分、矩阵、上下标、花体/双线体字母等）转为 Chromium 原生 MathML 清晰渲染。
  - **双阅读模式 + 流畅滚动**：支持 **原版排版**（`docx-preview`，带 CSP 安全图片加载与长文档 `content-visibility: auto` 分块优化）与 **清爽阅读**（`mammoth`，自动适配浅深主题）。
  - **标题大纲、字数统计、`Ctrl+F` 查找与打印导出**：支持 `H1–H4` 及中文标题（`第X章` / `一、`）跳转、页数/字数/公式数统计、页内高亮查找与一键打印/导出 PDF（`@media print`）。
- **Excel 原版 OOXML 样式还原（`src/xlsx-styles.js`）与数据工具**
  - 支持 **「原版样式 / 素表模式」** 一键切换，完整还原单元格底色、主题色、富文本、边框、合并外框、对齐、列宽行高与隐藏行列。
  - 支持**点击列头排序**、**公式与单元格查看栏（可复制）**、实时行筛选、**一键复制制表符表格**与 **导出 CSV**。
- **PowerPoint 真实比例与演讲者备注**
  - 自动读取 `presentation.xml` 真实幻灯片宽高比（`16:9`、`4:3`、`A4` 等），支持 **连续滚动** 与 **单页翻页**、`Ctrl + 滚轮` 缩放与可折叠**演讲者备注**面板。
- **专为 AI 文档高频迭代工作流打造**
  - **全局自动弹窗规则（`rules/AGENTS.md`）**、**同目录多版本标签快切**（支持单关/关其他/全关/恢复）、**实时自动跟随**、**对话级文档归集与防串台保护**、**划词引用到对话**（选中文本片段一键附带路径提问）、**一键外部 WPS/Office 打开（↗）**、**资源管理器定位（🔍）** 与 **`read_office_text`** 工具。

## 支持格式

| 类型 | 支持后缀 | 渲染与交互能力 |
| :--- | :--- | :--- |
| **Word 文档** | `.docx`、`.doc` | 原版排版 + 清爽阅读、OMML→MathML 公式、标题大纲跳转、`Ctrl+F` 查找高亮、页数/字数统计、打印导出 PDF、`Ctrl+滚轮` 缩放 |
| **Excel / 表格** | `.xlsx`、`.xls`、`.xlsm`、`.csv`、`.tsv`、`.ods` | 原版样式 / 素表模式切换、多工作表标签、点击列头排序、公式查看复制栏、行内容筛选、复制表 / 导出 CSV、UTF-8 / GB18030 中文编码自动识别 |
| **PowerPoint** | `.pptx`、`.ppt` | 读取真实宽高比、连续滚动 & 单页翻页（`←` / `→`）、缩放控制、自动提取并展示演讲者备注 |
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

## 快捷键与交互

| 快捷键 / 操作 | 功能说明 |
| :--- | :--- |
| **左键点击 Office 链接** | 直接在 Antigravity 右侧原生文件标签页中预览 |
| **`Ctrl + F`** | 在 Word 文档中打开查找高亮栏（`Enter` / `Shift+Enter` 跳转） |
| **`Ctrl + 鼠标滚轮`** | Word / Excel / PowerPoint 平滑缩放（40%–250%） |
| **`Ctrl + +` / `Ctrl + -` / `Ctrl + 0`** | 放大 / 缩小 / 自适应或重置缩放 |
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

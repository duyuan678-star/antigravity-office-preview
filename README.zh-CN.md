# Office Preview（Antigravity 本地 Office 预览与框选协作插件）

[English README](./README.md)

让 **Antigravity 2.0 桌面端** 原生预览本地 **PowerPoint（`.pptx` / `.ppt`）、Word（`.docx` / `.doc`）和 PDF（`.pdf`）** 文档，并支持**框选局部区域直接附带指令发给 AI**，实现像图片批注一样流畅的人机协作。

---

## 核心特性

1. **点击超链接自动打开预览**：注册 Antigravity 原生 `file` 查看器入口，接管 `.pptx` / `.ppt` / `.docx` / `.doc` 链接（同时兼容 ≤ 10 MiB 资源读取与 > 10 MiB 大文件本地定位）。
2. **默认连读模式**：打开 PPT / Word / PDF 默认进入**连续滚动（连读模式）+ 适应宽度**，每页右上角显示页码角标，支持 `Ctrl + 滚轮` 缩放，也可随时切换 **`单页`** 演示模式。
3. **两阶段极速首页出图 + 智能缓存**：
   * **Windows**：优先调用本机 Microsoft Office COM（后台常驻暖启动 Word 进程），PPT 首页约 0.5 秒出图、大 Word 文档先出前 3 页再后台补全全文；二次打开命中缓存仅需约十余毫秒。
   * **macOS / Linux / 回退**：自动调用无头 LibreOffice（`soffice`）完成转档。
4. **框选区域人机协作**：
   * 点击顶部 **`✂ 框选提问`**（或按快捷键 **`S`**），在任意页面拖拽框选局部区域。
   * 输入修改或分析指令，点击 **`发送给 AI`**（`Ctrl+Enter`）或 **`附带到输入框`**（支持多页连续框选积累）。
   * 一次自动传给 AI：**局部高清裁剪图 + 带红框高亮的整页全景图 + 框内提取原文 + 页码/坐标/文件路径**，让 AI 既看清局部细节又掌握整页全局位置。
5. **完整阅读工具链**：侧栏缩略图、全文关键词搜索、文档目录大纲、HD 高清切换、一键强制重渲染（`↻`）、系统默认程序打开。

---

## 环境要求

* **Antigravity 2.0 桌面端**
* **Python 3.10+**（普通用户**无需安装 Node.js**，前端已预编译为单文件包 `ui/dist/index.html`）
* **渲染后端**：
  * **Windows**：已安装 Microsoft Office（PowerPoint & Word）或 LibreOffice
  * **macOS / Linux**：已安装 LibreOffice（`soffice`）

---

## 安装方式

### Windows 一键安装（推荐）
1. 下载或克隆本仓库到本地。
2. 双击运行 **`install.bat`**（或在 PowerShell 中运行 `.\install.ps1`）。
3. 脚本会自动检测本机 Python 3.10+、安装依赖（`mcp`、`PyMuPDF`、`pywin32`）、复制插件到 `%USERPROFILE%\.gemini\config\plugins\office-preview\`，并自动写入你的 Python 路径到 `mcp_config.json`。
4. 若 Antigravity 已在运行，前往 **Customizations > Installed > Office Preview** 点击 MCP 服务右侧的 **Restart** 即可立即生效。

### macOS / Linux 安装
```bash
chmod +x install.sh
./install.sh
```

---

## 快捷键说明

| 快捷键 | 功能 |
| :--- | :--- |
| `S` | 开启 / 关闭框选模式 |
| `Esc` | 取消当前选框或退出框选模式 |
| `Ctrl / Cmd + Enter` | 将框选区域和指令直接发送给 AI |
| `Ctrl / Cmd + 滚轮` | 平滑缩放（50% – 250%） |
| `←` / `→` / `空格` | 上一页 / 下一页（单页模式下） |

---

## 许可证

[MIT](./LICENSE)

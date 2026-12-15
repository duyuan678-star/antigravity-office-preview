# Office Preview for Antigravity

[中文文档 (README.zh-CN.md)](./README.zh-CN.md)

An **Antigravity 2.0 MCP App plugin** for previewing local **PowerPoint (`.pptx`, `.ppt`), Word (`.docx`, `.doc`), and PDF (`.pdf`)** files directly inside Antigravity, with **interactive region box-selection** to collaborate with AI on specific areas of your slides or documents.

---

## Features

- **Auto-Open on File Links**: Registers Antigravity's native `file` viewer entrypoint for `.pptx`, `.ppt`, `.docx`, and `.doc` so clicking file hyperlinks opens the preview tab instead of a binary error. (Hybrid loader supports both <= 10 MiB opaque resources and > 10 MiB workspace files.)
- **Continuous Scroll by Default**: Opens documents in continuous scroll (`fit-width`) mode with per-page indicators, `Ctrl/Cmd + Wheel` zoom, and one-click toggle to single-page slide presentation mode (`←` / `→`).
- **Two-Stage Fast First Paint**:
  - **Windows**: Uses native Microsoft PowerPoint / Word COM (keeping a warm hidden Word instance) to render Slide 1 in ~0.5s or Word pages 1–3 in ~3.6s while finishing full PDF conversion in the background.
  - **macOS / Linux / Fallback**: Automatically uses headless LibreOffice (`soffice`) when Microsoft Office COM is unavailable.
  - **Smart Disk Cache**: Subsequent opens hit local cache in ~15 ms, with automatic pruning of old caches.
- **Box-Select Region + AI Collaboration**:
  - Click **`✂ 框选提问`** (or press **`S`**) and drag a rectangle over any part of a page.
  - Type an instruction and click **`发送给 AI`** (`Ctrl+Enter`) or **`附带到输入框`** (multi-region accumulation supported).
  - Sends **both** a high-res cropped PNG (`office-crop://<id>`) and a **red-boxed full-page overview PNG** (`office-crop://<id>_page`), along with extracted text inside the box, exact page number, normalized coordinates, and file path.
- **Full Reader Toolkit**: Thumbnail strip, full-text search, document outline (TOC), HD quality toggle, force re-render (`↻`), and open in system default app.

---

## Requirements

- **Antigravity 2.0 App** (with MCP Apps support)
- **Python 3.10+** (Node.js is **not** required—`ui/dist/index.html` is pre-built)
- **Document Engine**:
  - **Windows**: Microsoft Office (PowerPoint & Word) or LibreOffice
  - **macOS / Linux**: LibreOffice (`soffice`)

---

## Quick Installation

### Windows (One-Click)
1. Download or clone this repository.
2. Double-click **`install.bat`** (or run `powershell -ExecutionPolicy Bypass -File .\install.ps1`).
3. The installer detects Python 3.10+, installs `mcp`, `PyMuPDF`, and `pywin32`, copies the plugin to `%USERPROFILE%\.gemini\config\plugins\office-preview\`, and configures `mcp_config.json` with your exact Python path.
4. In Antigravity, go to **Customizations > Installed > Office Preview** (click **Restart** on its MCP server if Antigravity was already open).

### macOS / Linux
```bash
chmod +x install.sh
./install.sh
```
Or install via the Antigravity CLI (after installing `pip install -r requirements.txt`):
```bash
agy plugin install .
```

---

## Keyboard Shortcuts

| Shortcut | Action |
| :--- | :--- |
| `S` | Toggle region box-selection mode |
| `Esc` | Cancel active selection box / exit box-selection mode |
| `Ctrl/Cmd + Enter` | Send selected region & instruction directly to AI |
| `Ctrl/Cmd + Mouse Wheel` | Zoom in / out smoothly (50% – 250%) |
| `←` / `→` / `Space` | Previous / Next slide (in Single-page mode) |

---

## Project Structure

```text
antigravity-office-preview/
├── plugin.json                 # Antigravity plugin manifest
├── mcp_config.json             # MCP server launch config
├── requirements.txt            # Python dependencies
├── install.bat / install.ps1   # Windows one-click installer
├── install.sh                  # macOS / Linux installer
├── assets/logo.svg             # Plugin icon
├── server/
│   ├── main.py                 # FastMCP server, entrypoints & resources
│   └── renderer.py             # COM / LibreOffice converter, cache & cropper
├── skills/office-preview/
│   └── SKILL.md                # Agent instructions for preview & crop inspection
└── ui/
    ├── dist/index.html         # Pre-built single-file MCP App bundle
    └── src/                    # TypeScript + Vite frontend source
```

---

## License

[MIT](./LICENSE)

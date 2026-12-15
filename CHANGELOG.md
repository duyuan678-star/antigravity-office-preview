# Changelog

## v1.0.0

### Added
- Antigravity MCP App plugin with `aux_pane`, `global`, and `file` entrypoints for `.pptx`, `.ppt`, `.docx`, `.doc`, and `.pdf`.
- Two-stage progressive rendering on Windows via native PowerPoint / Word COM with warm Word instance preloading, plus cross-platform LibreOffice (`soffice`) fallback.
- Continuous scroll mode as default with per-page badge, `Ctrl/Cmd + Wheel` zoom, thumbnail strip, full-text search, outline navigation, HD toggle, and force refresh.
- Interactive box-selection AI collaboration: crops both a high-resolution PNG region and an annotated red-boxed full-page PNG overview (`office-crop://` resources), bundled with extracted text, page number, normalized bbox, and file path.
- Cross-platform installers (`install.bat`, `install.ps1`, `install.sh`) and automatic cache/crop pruning.

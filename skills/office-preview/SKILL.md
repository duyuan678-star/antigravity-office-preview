---
name: office-preview
description: Preview local PowerPoint (.pptx, .ppt), Word (.docx, .doc), and PDF (.pdf) documents inside Antigravity's side pane using the Office Preview MCP App. Use whenever the user asks to preview, view, or inspect local PPT or Word files.
---

# Office Preview

When the user asks to preview, view, or open a local PowerPoint (`.pptx`, `.ppt`), Word (`.docx`, `.doc`), or PDF (`.pdf`) file—or wants to browse Office files in a folder—call the `open_office_preview` tool from the `office-preview_office_preview` MCP server.

## Usage

- Pass `path` with the absolute path to the target file if the user named a specific file, or pass `directory` with the workspace folder path.
- Optionally pass `page` (1-based) if the user asked to jump to a specific slide or page.
- After calling `open_office_preview`, the preview panel will open or update automatically in the side pane. Keep your reply brief and let the user know the file is ready in the Office Preview panel.

## Inspecting User Box-Selected Regions

When a user sends a message with an Office Preview cropped region (attached via `office-crop://<id>` for the local high-res crop and `office-crop://<id>_page` for the red-boxed full-page overview, along with local `.png` paths):

- Inspect **both** images before answering or editing the PPT/Word document: call `read_resource` on the `office-preview_office_preview` server for the `office-crop://...` URIs (or `read_file` on the provided local `.png` paths) so you see both the crisp local detail and its exact global position within the slide/page.
- Combine the visual layout you see in the images with the accompanying page number, bounding box, and extracted text to carry out the user's instruction accurately.

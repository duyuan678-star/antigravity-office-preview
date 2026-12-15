"""MCP server for Antigravity Office Preview MCP App."""

from __future__ import annotations

import argparse
import asyncio
import os
import subprocess
import sys
from pathlib import Path
from typing import Any

from mcp.server.fastmcp import FastMCP
from mcp.types import CallToolResult, TextContent

SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from renderer import OfficeRenderer, clean_path_arg, validate_supported_file  # noqa: E402

APP_URI = "ui://office-preview/app.html"

MAIN_TOOL_META = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {
                "type": "aux_pane",
                "title": "Office Preview",
                "hideFloatingComposer": True,
            },
            {
                "type": "global",
                "title": "Office Preview",
            },
        ]
    },
}

APP_ONLY_META = {"ui": {"visibility": ["app"]}}

FILE_VIEWER_META = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {
                "type": "file",
                "title": "Office Preview",
                "extensions": [".pptx", ".ppt", ".docx", ".doc"],
            }
        ]
    },
}


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Office Preview MCP Server")
    parser.add_argument(
        "--data-dir",
        default=str(PLUGIN_ROOT / ".data"),
        help="Persistent cache and state directory",
    )
    args, _ = parser.parse_known_args()
    return args


_ARGS = _parse_args()
_RENDERER = OfficeRenderer(_ARGS.data_dir)
mcp = FastMCP("office-preview")


def _ok_result(summary: str, payload: dict[str, Any]) -> CallToolResult:
    return CallToolResult(
        content=[TextContent(type="text", text=summary)],
        structuredContent=payload,
        isError=False,
    )


def _err_result(message: str) -> CallToolResult:
    return CallToolResult(
        content=[TextContent(type="text", text=message)],
        structuredContent={"error": message},
        isError=True,
    )


@mcp.resource(
    APP_URI,
    name="Office Preview App",
    description="Interactive viewer for local PPT, Word, and PDF files.",
    mime_type="text/html;profile=mcp-app",
    meta={"ui": {"prefersBorder": False}},
)
def app_html() -> str:
    override = os.environ.get("OFFICE_PREVIEW_HTML")
    html_path = Path(override) if override else (PLUGIN_ROOT / "ui" / "dist" / "index.html")
    if html_path.is_file():
        return html_path.read_text(encoding="utf-8")
    return (
        "<!doctype html><html><body style='font-family:sans-serif;padding:24px'>"
        "<h2>Office Preview UI not built</h2>"
        f"<p>Expected single-file bundle at: <code>{html_path}</code></p>"
        "</body></html>"
    )


@mcp.resource(
    "office-crop://{crop_id}",
    name="Cropped Office Region",
    description="High-resolution PNG crop of a user-selected region in a PPT/Word/PDF page.",
    mime_type="image/png",
)
def crop_image_resource(crop_id: str) -> bytes:
    return _RENDERER.read_crop_bytes(crop_id)


@mcp.tool(
    name="open_office_preview",
    title="Open Office Preview",
    description=(
        "Open the Office Preview panel for a local PowerPoint (.pptx/.ppt), "
        "Word (.docx/.doc), or PDF (.pdf) file or directory."
    ),
    meta=MAIN_TOOL_META,
)
async def open_office_preview(
    path: str | None = None,
    directory: str | None = None,
    page: int = 1,
) -> CallToolResult:
    """Open Office Preview in the side pane for a target file or folder."""
    try:
        cleaned_path = clean_path_arg(path)
        cleaned_dir = clean_path_arg(directory)

        active_path: str | None = None
        target_dir: str | None = cleaned_dir

        if cleaned_path:
            p = Path(cleaned_path)
            if p.is_file():
                validate_supported_file(str(p))
                active_path = str(p.resolve())
                target_dir = str(p.resolve().parent)
            elif p.is_dir():
                target_dir = str(p.resolve())
            else:
                return _err_result(f"Path not found: {cleaned_path}")

        listing = await asyncio.to_thread(_RENDERER.list_directory, target_dir)
        initial_page = max(1, int(page or 1))
        if active_path:
            _RENDERER.prestart_document(active_path)
        payload = {
            **listing,
            "activePath": active_path,
            "initialPage": initial_page,
        }

        if active_path:
            summary = f"Opened Office Preview for {Path(active_path).name} (page {initial_page})."
        else:
            count = len(listing.get("files", []))
            summary = f"Opened Office Preview in {listing['directory']} ({count} supported file(s))."
        return _ok_result(summary, payload)
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="view_office_file",
    title="Office Preview",
    description="Custom file viewer entrypoint for local PowerPoint and Word files.",
    meta=FILE_VIEWER_META,
)
async def view_office_file(file: dict[str, Any] | None = None) -> CallToolResult:
    """Handle Antigravity custom file viewer invocation."""
    file_info = file or {}
    name = str(file_info.get("name") or "")
    resource_uri = str(file_info.get("resourceUri") or "")
    candidates: list[dict[str, Any]] = []
    if name:
        candidates = await asyncio.to_thread(_RENDERER.resolve_file_by_name, name)
        if len(candidates) == 1:
            _RENDERER.prestart_document(candidates[0]["path"])
    return _ok_result(
        f"Opening {name or 'Office file'}",
        {
            "mode": "fileViewer",
            "file": {"name": name, "resourceUri": resource_uri},
            "candidates": candidates,
        },
    )


@mcp.tool(
    name="app_list_files",
    title="List Office Files",
    description="List supported Office/PDF files and subdirectories for a folder.",
    meta=APP_ONLY_META,
)
async def app_list_files(directory: str | None = None) -> CallToolResult:
    try:
        listing = await asyncio.to_thread(_RENDERER.list_directory, directory)
        return _ok_result(f"Listed {listing['directory']}", listing)
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_prepare_document",
    title="Prepare Document",
    description="Convert (if needed) and extract metadata for an Office/PDF file.",
    meta=APP_ONLY_META,
)
async def app_prepare_document(
    path: str,
    force_refresh: bool = False,
    initial_page: int = 1,
) -> CallToolResult:
    try:
        meta = await asyncio.to_thread(
            _RENDERER.prepare_document, path, force_refresh, initial_page
        )
        return _ok_result(
            f"Prepared {meta['name']} ({meta['pageCount']} pages)", meta
        )
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_prepare_status",
    title="Check Prepare Status",
    description="Check background Stage 2 full-document PDF conversion status.",
    meta=APP_ONLY_META,
)
async def app_prepare_status(path: str) -> CallToolResult:
    try:
        status = await asyncio.to_thread(_RENDERER.get_prepare_status, path)
        return _ok_result("Checked prepare status", status)
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_get_page",
    title="Get Rendered Page",
    description="Render and return a single page image plus extracted text.",
    meta=APP_ONLY_META,
)
async def app_get_page(
    path: str,
    page: int = 1,
    quality: str = "view",
) -> CallToolResult:
    try:
        result = await asyncio.to_thread(_RENDERER.render_page, path, page, quality)
        return _ok_result(f"Rendered page {result['page']}/{result['pageCount']}", result)
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_get_thumbnails",
    title="Get Page Thumbnails",
    description="Render a batch of page thumbnails for the sidebar strip.",
    meta=APP_ONLY_META,
)
async def app_get_thumbnails(
    path: str,
    start: int = 1,
    count: int = 10,
) -> CallToolResult:
    try:
        result = await asyncio.to_thread(_RENDERER.render_thumbnails, path, start, count)
        return _ok_result(
            f"Rendered {len(result['thumbnails'])} thumbnails from page {result['start']}",
            result,
        )
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_search_document",
    title="Search Document",
    description="Search case-insensitive text across all pages of a prepared document.",
    meta=APP_ONLY_META,
)
async def app_search_document(path: str, query: str) -> CallToolResult:
    try:
        result = await asyncio.to_thread(_RENDERER.search_document, path, query)
        return _ok_result(
            f"Found {len(result['matches'])} matching page(s)", result
        )
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_resolve_file_by_name",
    title="Resolve Local File by Name",
    description="Search workspace and recent folders for a matching Office file name.",
    meta=APP_ONLY_META,
)
async def app_resolve_file_by_name(name: str) -> CallToolResult:
    try:
        candidates = await asyncio.to_thread(_RENDERER.resolve_file_by_name, name)
        return _ok_result(
            f"Found {len(candidates)} candidate(s) for {name}",
            {"name": name, "candidates": candidates},
        )
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_upload_file_chunk",
    title="Upload File Chunk",
    description="Receive a base64 chunk of an opaque file resource for local rendering.",
    meta=APP_ONLY_META,
)
async def app_upload_file_chunk(
    upload_id: str,
    file_name: str,
    chunk_index: int,
    total_chunks: int,
    data: str,
) -> CallToolResult:
    try:
        res = await asyncio.to_thread(
            _RENDERER.save_upload_chunk,
            upload_id,
            file_name,
            chunk_index,
            total_chunks,
            data,
        )
        return _ok_result("Saved upload chunk", res)
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_crop_region",
    title="Crop Document Region",
    description="Render a high-resolution PNG crop and extract text for a selected region on a page.",
    meta=APP_ONLY_META,
)
async def app_crop_region(
    path: str,
    page: int,
    x: float,
    y: float,
    w: float,
    h: float,
) -> CallToolResult:
    try:
        res = await asyncio.to_thread(_RENDERER.crop_region, path, page, x, y, w, h)
        return _ok_result(
            f"Cropped region on page {res['page']}/{res['pageCount']} ({res['width']}x{res['height']})",
            res,
        )
    except Exception as exc:
        return _err_result(str(exc))


@mcp.tool(
    name="app_open_external",
    title="Open in Default System App",
    description="Open a validated local Office/PDF file in the OS default application.",
    meta=APP_ONLY_META,
)
async def app_open_external(path: str) -> CallToolResult:
    try:
        file_path = validate_supported_file(path)
        if sys.platform == "win32":
            os.startfile(str(file_path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(file_path)])
        else:
            subprocess.Popen(["xdg-open", str(file_path)])
        return _ok_result(
            f"Opened {file_path.name} in default application.",
            {"opened": True, "path": str(file_path)},
        )
    except Exception as exc:
        return _err_result(str(exc))


if __name__ == "__main__":
    mcp.run(transport="stdio")

"""Backend document conversion, caching, and progressive page rendering for Office Preview."""

from __future__ import annotations

import atexit
import base64
import hashlib
import json
import os
import queue
import re
import shutil
import subprocess
import sys
import threading
import time
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import fitz  # PyMuPDF

PPT_EXTS = {".pptx", ".ppt"}
WORD_EXTS = {".docx", ".doc"}
PDF_EXTS = {".pdf"}
SUPPORTED_EXTS = PPT_EXTS | WORD_EXTS | PDF_EXTS

QUALITY_CONFIG = {
    "thumb": {"target_width": 240, "max_zoom": 1.0, "jpeg_quality": 75},
    "view": {"target_width": 1440, "max_zoom": 2.2, "jpeg_quality": 88},
    "hd": {"target_width": 2160, "max_zoom": 3.0, "jpeg_quality": 90},
}

MAX_PAGE_BYTES = 650 * 1024
MAX_THUMB_BATCH = 12
MAX_TEXT_CHARS = 8000
MAX_RECENT_FILES = 15
WORD_IDLE_TIMEOUT_SEC = 600.0

_STATE_LOCK = threading.Lock()
_STOP_SENTINEL = object()


def get_file_kind(ext: str) -> str:
    ext = ext.lower()
    if ext in PPT_EXTS:
        return "slides"
    if ext in WORD_EXTS:
        return "document"
    return "pdf"


def clean_path_arg(raw: str | None) -> str | None:
    if raw is None:
        return None
    cleaned = raw.strip().strip('"').strip("'").strip()
    if not cleaned:
        return None
    return os.path.abspath(os.path.expanduser(cleaned))


def validate_supported_file(path: str) -> Path:
    cleaned = clean_path_arg(path)
    if not cleaned:
        raise ValueError("File path is empty.")
    p = Path(cleaned)
    if not p.is_file():
        raise FileNotFoundError(f"File not found: {p}")
    ext = p.suffix.lower()
    if ext not in SUPPORTED_EXTS:
        raise ValueError(f"Unsupported file format: {ext}")
    return p


@dataclass
class _ConvertJob:
    digest: str
    file_path: Path
    cache_dir: Path
    ext: str
    force_refresh: bool = False
    status: str = "pending"  # pending | partial | ready | error
    stage1_event: threading.Event = field(default_factory=threading.Event)
    done_event: threading.Event = field(default_factory=threading.Event)
    partial_meta: dict[str, Any] | None = None
    full_meta: dict[str, Any] | None = None
    error: str | None = None
    started_at: float = field(default_factory=time.perf_counter)
    convert_ms: int = 0


class _OfficeComWorker:
    """Single-threaded STA COM worker keeping a warm hidden Word instance."""

    def __init__(self, renderer: "OfficeRenderer") -> None:
        self._renderer = renderer
        self._queue: queue.Queue[Any] = queue.Queue()
        self._word_app: Any = None
        self._last_word_use = 0.0
        self._stopped = False
        self._thread = threading.Thread(
            target=self._run_loop, name="office-com-sta", daemon=True
        )
        self._thread.start()

    def enqueue(self, item: Any) -> None:
        if not self._stopped:
            self._queue.put(item)

    def warmup_word(self) -> None:
        if not self._stopped:
            self._queue.put(("warmup_word", None))

    def shutdown(self) -> None:
        if self._stopped:
            return
        self._stopped = True
        self._queue.put(_STOP_SENTINEL)
        self._thread.join(timeout=12.0)

    def _ensure_word_app(self) -> Any:
        import win32com.client  # type: ignore

        if self._word_app is not None:
            try:
                _ = self._word_app.Version
                self._last_word_use = time.monotonic()
                return self._word_app
            except Exception:
                self._discard_word_app()

        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        self._word_app = app
        self._last_word_use = time.monotonic()
        return app

    def _discard_word_app(self) -> None:
        if self._word_app is not None:
            try:
                self._word_app.Quit(SaveChanges=False)
            except Exception:
                pass
            self._word_app = None

    def _run_loop(self) -> None:
        pythoncom = None
        if sys.platform == "win32":
            import pythoncom as _pythoncom  # type: ignore

            pythoncom = _pythoncom
            pythoncom.CoInitialize()
        try:
            while True:
                try:
                    item = self._queue.get(timeout=30.0)
                except queue.Empty:
                    if (
                        self._word_app is not None
                        and (time.monotonic() - self._last_word_use) > WORD_IDLE_TIMEOUT_SEC
                    ):
                        self._discard_word_app()
                    continue

                if item is _STOP_SENTINEL:
                    break

                if isinstance(item, tuple) and len(item) == 2 and item[0] == "warmup_word":
                    if sys.platform == "win32" and not self._stopped:
                        try:
                            self._ensure_word_app()
                        except Exception:
                            pass
                    continue

                if isinstance(item, _ConvertJob):
                    self._renderer._execute_job(item, self)
        finally:
            self._discard_word_app()
            if pythoncom is not None:
                pythoncom.CoUninitialize()


class OfficeRenderer:
    """Converts Office documents via local COM and renders pages with PyMuPDF."""

    def __init__(self, data_dir: str | Path, prewarm_word: bool = True) -> None:
        self.data_dir = Path(data_dir).resolve()
        self.cache_root = self.data_dir / "cache"
        self.uploads_root = self.data_dir / "uploads"
        self.crops_root = self.data_dir / "crops"
        self.state_path = self.data_dir / "state.json"
        self.cache_root.mkdir(parents=True, exist_ok=True)
        self.uploads_root.mkdir(parents=True, exist_ok=True)
        self.crops_root.mkdir(parents=True, exist_ok=True)

        self._jobs_lock = threading.Lock()
        self._jobs: dict[str, _ConvertJob] = {}
        self._worker = _OfficeComWorker(self)
        atexit.register(self.shutdown)

        self._warmup_timer: threading.Timer | None = None
        if prewarm_word and sys.platform == "win32":
            self._warmup_timer = threading.Timer(1.5, self._worker.warmup_word)
            self._warmup_timer.daemon = True
            self._warmup_timer.start()

    def shutdown(self) -> None:
        if self._warmup_timer is not None:
            self._warmup_timer.cancel()
        self._worker.shutdown()

    # ------------------------------------------------------------------
    # State persistence
    # ------------------------------------------------------------------
    def _load_state(self) -> dict[str, Any]:
        with _STATE_LOCK:
            if not self.state_path.is_file():
                return {"lastDirectory": None, "recentFiles": []}
            try:
                data = json.loads(self.state_path.read_text(encoding="utf-8"))
                if not isinstance(data, dict):
                    return {"lastDirectory": None, "recentFiles": []}
                recent = [
                    p
                    for p in data.get("recentFiles", [])
                    if isinstance(p, str) and os.path.isfile(p)
                ][:MAX_RECENT_FILES]
                last_dir = data.get("lastDirectory")
                if not (isinstance(last_dir, str) and os.path.isdir(last_dir)):
                    last_dir = None
                return {"lastDirectory": last_dir, "recentFiles": recent}
            except Exception:
                return {"lastDirectory": None, "recentFiles": []}

    def _save_state(self, state: dict[str, Any]) -> None:
        with _STATE_LOCK:
            self.data_dir.mkdir(parents=True, exist_ok=True)
            tmp = self.state_path.with_suffix(".tmp")
            tmp.write_text(
                json.dumps(state, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            os.replace(tmp, self.state_path)

    def get_default_directory(self) -> str:
        state = self._load_state()
        if state.get("lastDirectory") and os.path.isdir(state["lastDirectory"]):
            return state["lastDirectory"]
        cwd = os.getcwd()
        if os.path.isdir(cwd):
            return cwd
        desktop = Path.home() / "Desktop"
        if desktop.is_dir():
            return str(desktop)
        return str(Path.home())

    def set_last_directory(self, directory: str) -> None:
        if os.path.isdir(directory):
            state = self._load_state()
            state["lastDirectory"] = os.path.abspath(directory)
            self._save_state(state)

    def record_recent_file(self, file_path: str) -> None:
        abs_path = os.path.abspath(file_path)
        state = self._load_state()
        recent = [
            p
            for p in state.get("recentFiles", [])
            if os.path.normcase(p) != os.path.normcase(abs_path)
        ]
        recent.insert(0, abs_path)
        state["recentFiles"] = recent[:MAX_RECENT_FILES]
        parent = os.path.dirname(abs_path)
        if os.path.isdir(parent):
            state["lastDirectory"] = parent
        self._save_state(state)

    def get_recent_files(self) -> list[dict[str, Any]]:
        state = self._load_state()
        items: list[dict[str, Any]] = []
        for raw_path in state.get("recentFiles", []):
            p = Path(raw_path)
            if not p.is_file():
                continue
            ext = p.suffix.lower()
            if ext not in SUPPORTED_EXTS:
                continue
            try:
                stat = p.stat()
            except OSError:
                continue
            items.append(
                {
                    "path": str(p),
                    "name": p.name,
                    "ext": ext.lstrip("."),
                    "kind": get_file_kind(ext),
                    "size": stat.st_size,
                    "mtime": int(stat.st_mtime),
                }
            )
        return items

    def list_directory(self, directory: str | None = None) -> dict[str, Any]:
        target_raw = clean_path_arg(directory) or self.get_default_directory()
        target = Path(target_raw)
        if not target.is_dir():
            target = Path(self.get_default_directory())

        abs_dir = str(target.resolve())
        self.set_last_directory(abs_dir)

        parent = str(target.resolve().parent)
        parent_dir = parent if parent != abs_dir else None

        subdirs: list[dict[str, str]] = []
        files: list[dict[str, Any]] = []

        try:
            entries = sorted(
                target.iterdir(), key=lambda e: (not e.is_dir(), e.name.lower())
            )
        except PermissionError:
            entries = []

        for entry in entries:
            name = entry.name
            if name.startswith("~$") or name.startswith("."):
                continue
            try:
                if entry.is_dir():
                    subdirs.append({"name": name, "path": str(entry.resolve())})
                elif entry.is_file():
                    ext = entry.suffix.lower()
                    if ext in SUPPORTED_EXTS:
                        stat = entry.stat()
                        files.append(
                            {
                                "path": str(entry.resolve()),
                                "name": name,
                                "ext": ext.lstrip("."),
                                "kind": get_file_kind(ext),
                                "size": stat.st_size,
                                "mtime": int(stat.st_mtime),
                            }
                        )
            except OSError:
                continue

        return {
            "directory": abs_dir,
            "parentDir": parent_dir,
            "subdirs": subdirs,
            "files": files,
            "recentFiles": self.get_recent_files(),
        }

    # ------------------------------------------------------------------
    # Cache key & Two-stage COM Conversion
    # ------------------------------------------------------------------
    def _digest_for(self, file_path: Path) -> str:
        stat = file_path.stat()
        key_src = f"{str(file_path.resolve())}|{stat.st_mtime_ns}|{stat.st_size}"
        return hashlib.sha256(key_src.encode("utf-8")).hexdigest()[:24]

    def _cache_dir_for(self, file_path: Path) -> Path:
        return self.cache_root / self._digest_for(file_path)

    def _extract_pdf_meta(self, pdf_path: Path) -> dict[str, Any]:
        with fitz.open(str(pdf_path)) as doc:
            pages: list[dict[str, Any]] = []
            for idx in range(doc.page_count):
                rect = doc.load_page(idx).rect
                pages.append(
                    {
                        "index": idx + 1,
                        "width": round(float(rect.width), 2),
                        "height": round(float(rect.height), 2),
                    }
                )
            raw_toc = doc.get_toc(simple=True)
            outline = [
                {"level": int(lvl), "title": str(title), "page": int(pg)}
                for lvl, title, pg in raw_toc
                if pg >= 1
            ]
        return {
            "pageCount": len(pages),
            "pages": pages,
            "outline": outline,
        }

    def _write_meta(self, cache_dir: Path, meta: dict[str, Any]) -> None:
        cache_dir.mkdir(parents=True, exist_ok=True)
        tmp_meta = cache_dir / "meta.json.tmp"
        tmp_meta.write_text(json.dumps(meta, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp_meta, cache_dir / "meta.json")

    def _clamp_jpeg_file(self, raw_jpg: Path, dest_jpg: Path) -> None:
        data = raw_jpg.read_bytes()
        if len(data) <= MAX_PAGE_BYTES:
            os.replace(raw_jpg, dest_jpg)
            return
        with fitz.open(str(raw_jpg)) as img_doc:
            page = img_doc.load_page(0)
            pix = page.get_pixmap(alpha=False)
            for q in (82, 74, 65):
                encoded = pix.tobytes("jpeg", jpg_quality=q)
                if len(encoded) <= MAX_PAGE_BYTES or q == 65:
                    tmp = dest_jpg.with_suffix(".tmp")
                    tmp.write_bytes(encoded)
                    os.replace(tmp, dest_jpg)
                    break
        try:
            raw_jpg.unlink()
        except OSError:
            pass

    def _extract_slide_text(self, slide: Any) -> str:
        chunks: list[str] = []
        try:
            for shape in slide.Shapes:
                try:
                    if shape.HasTextFrame and shape.TextFrame.HasText:
                        txt = str(shape.TextFrame.TextRange.Text or "").strip()
                        if txt:
                            chunks.append(txt)
                except Exception:
                    continue
        except Exception:
            pass
        return "\n".join(chunks)[:MAX_TEXT_CHARS]

    def _convert_ppt_job(self, job: _ConvertJob) -> None:
        import win32com.client  # type: ignore

        cache_dir = job.cache_dir
        pages_dir = cache_dir / "pages"
        pages_dir.mkdir(parents=True, exist_ok=True)
        src_copy = cache_dir / f"_src{job.ext}"
        tmp_pdf = cache_dir / "_tmp_document.pdf"
        pdf_path = cache_dir / "document.pdf"
        raw_s1 = pages_dir / "_raw_view_1.jpg"
        dest_s1 = pages_dir / "view_1.jpg"

        app = None
        pres = None
        created_new = False
        try:
            shutil.copy2(job.file_path, src_copy)
            try:
                app = win32com.client.GetActiveObject("PowerPoint.Application")
            except Exception:
                app = win32com.client.Dispatch("PowerPoint.Application")
                created_new = True

            try:
                pres = app.Presentations.Open(str(src_copy), True, False, False)
            except Exception:
                pres = app.Presentations.Open(str(src_copy), True, False, True)

            slide_count = max(1, int(pres.Slides.Count))
            slide_w = float(pres.PageSetup.SlideWidth)
            slide_h = float(pres.PageSetup.SlideHeight)

            # Stage 1: instant Slide 1 JPEG export
            target_w = 1440
            target_h = max(1, round(target_w * slide_h / max(1.0, slide_w)))
            if raw_s1.exists():
                raw_s1.unlink()
            pres.Slides(1).Export(str(raw_s1), "JPG", target_w, target_h)
            if raw_s1.is_file() and raw_s1.stat().st_size > 0:
                self._clamp_jpeg_file(raw_s1, dest_s1)

            txt_1 = self._extract_slide_text(pres.Slides(1))
            (pages_dir / "text_1.txt").write_text(txt_1, encoding="utf-8")

            partial_pages = [
                {
                    "index": i,
                    "width": round(slide_w, 2),
                    "height": round(slide_h, 2),
                }
                for i in range(1, slide_count + 1)
            ]
            job.partial_meta = {
                "pageCount": slide_count,
                "pages": partial_pages,
                "outline": [],
                "partial": True,
            }
            job.convert_ms = int((time.perf_counter() - job.started_at) * 1000)
            job.status = "partial"
            job.stage1_event.set()

            # Stage 2: full screen-intent PDF export in background
            if tmp_pdf.exists():
                tmp_pdf.unlink()
            try:
                pres.ExportAsFixedFormat(
                    str(tmp_pdf),
                    2,  # ppFixedFormatTypePDF
                    1,  # ppFixedFormatIntentScreen
                    0,  # FrameSlides=False
                    1,  # HandoutOrder
                    1,  # OutputType=Slides
                    0,  # PrintHiddenSlides=False
                    None,
                    1,  # RangeType=All
                    "",
                    False,  # IncludeDocProperties
                    True,
                    False,  # DocStructureTags
                    True,   # BitmapMissingFonts
                    False,  # UseISO19005_1
                )
            except Exception:
                pres.SaveAs(str(tmp_pdf), 32)

            if not tmp_pdf.is_file() or tmp_pdf.stat().st_size == 0:
                raise RuntimeError("PowerPoint conversion produced an empty PDF.")
            os.replace(tmp_pdf, pdf_path)

            full_meta = self._extract_pdf_meta(pdf_path)
            self._write_meta(cache_dir, full_meta)
            job.full_meta = {**full_meta, "partial": False}
            job.convert_ms = int((time.perf_counter() - job.started_at) * 1000)
            job.status = "ready"
            job.stage1_event.set()
            job.done_event.set()
        finally:
            if pres is not None:
                try:
                    pres.Close()
                except Exception:
                    pass
            if app is not None and created_new:
                try:
                    if app.Presentations.Count == 0:
                        app.Quit()
                except Exception:
                    pass
            for p in (src_copy, tmp_pdf, raw_s1):
                if p.exists():
                    try:
                        p.unlink()
                    except OSError:
                        pass

    def _convert_word_job(self, job: _ConvertJob, worker: _OfficeComWorker) -> None:
        cache_dir = job.cache_dir
        pages_dir = cache_dir / "pages"
        pages_dir.mkdir(parents=True, exist_ok=True)
        src_copy = cache_dir / f"_src{job.ext}"
        tmp_preview_pdf = cache_dir / "_tmp_preview.pdf"
        preview_pdf = cache_dir / "preview.pdf"
        tmp_pdf = cache_dir / "_tmp_document.pdf"
        pdf_path = cache_dir / "document.pdf"

        shutil.copy2(job.file_path, src_copy)
        doc = None
        try:
            for attempt in range(2):
                app = worker._ensure_word_app()
                try:
                    doc = app.Documents.Open(
                        str(src_copy),
                        ConfirmConversions=False,
                        ReadOnly=True,
                        AddToRecentFiles=False,
                        Visible=False,
                    )
                    break
                except Exception:
                    if attempt == 0:
                        worker._discard_word_app()
                        continue
                    raise

            assert doc is not None
            try:
                est_pages = max(1, int(doc.ComputeStatistics(2)))
            except Exception:
                est_pages = 10

            if est_pages <= 4:
                if tmp_pdf.exists():
                    tmp_pdf.unlink()
                doc.ExportAsFixedFormat(
                    str(tmp_pdf),
                    17,     # wdExportFormatPDF
                    False,  # OpenAfterExport
                    1,      # wdExportOptimizeForOnScreen
                    0,      # wdExportAllDocument
                    1,
                    1,
                    0,      # wdExportDocumentContent
                    False,  # IncludeDocProps
                    False,  # KeepIRM
                    1,      # wdExportCreateHeadingBookmarks
                    False,  # DocStructureTags
                    True,   # BitmapMissingFonts
                    False,  # UseISO19005_1
                )
                if not tmp_pdf.is_file() or tmp_pdf.stat().st_size == 0:
                    raise RuntimeError("Word conversion produced an empty PDF.")
                os.replace(tmp_pdf, pdf_path)

                full_meta = self._extract_pdf_meta(pdf_path)
                self._write_meta(cache_dir, full_meta)
                self._prerender_page_from_pdf(pdf_path, pages_dir, 1, "view")
                job.full_meta = {**full_meta, "partial": False}
                job.convert_ms = int((time.perf_counter() - job.started_at) * 1000)
                job.status = "ready"
                job.stage1_event.set()
                job.done_event.set()
                return

            # Stage 1 (> 4 pages): fast export of pages 1..3
            if tmp_preview_pdf.exists():
                tmp_preview_pdf.unlink()
            try:
                doc.ExportAsFixedFormat(
                    str(tmp_preview_pdf),
                    17,     # wdExportFormatPDF
                    False,
                    1,      # wdExportOptimizeForOnScreen
                    3,      # wdExportFromTo
                    1,
                    3,
                    0,
                    False,
                    False,
                    0,
                    False,
                    True,
                    False,
                )
                if tmp_preview_pdf.is_file() and tmp_preview_pdf.stat().st_size > 0:
                    os.replace(tmp_preview_pdf, preview_pdf)
                    preview_meta = self._extract_pdf_meta(preview_pdf)
                    self._prerender_page_from_pdf(preview_pdf, pages_dir, 1, "view")
                    job.partial_meta = {
                        **preview_meta,
                        "estimatedTotalPages": max(est_pages, preview_meta["pageCount"]),
                        "partial": True,
                    }
                    job.convert_ms = int((time.perf_counter() - job.started_at) * 1000)
                    job.status = "partial"
                    job.stage1_event.set()
            except Exception:
                # If partial export fails on a quirky doc, fall through to full export.
                pass

            # Stage 2: full screen-optimized PDF
            if tmp_pdf.exists():
                tmp_pdf.unlink()
            doc.ExportAsFixedFormat(
                str(tmp_pdf),
                17,
                False,
                1,      # wdExportOptimizeForOnScreen
                0,      # wdExportAllDocument
                1,
                1,
                0,
                False,
                False,
                1,      # wdExportCreateHeadingBookmarks
                False,
                True,
                False,
            )
            if not tmp_pdf.is_file() or tmp_pdf.stat().st_size == 0:
                raise RuntimeError("Word conversion produced an empty PDF.")
            os.replace(tmp_pdf, pdf_path)

            full_meta = self._extract_pdf_meta(pdf_path)
            self._write_meta(cache_dir, full_meta)
            self._prerender_page_from_pdf(pdf_path, pages_dir, 1, "view")
            if preview_pdf.exists():
                try:
                    preview_pdf.unlink()
                except OSError:
                    pass

            job.full_meta = {**full_meta, "partial": False}
            job.convert_ms = int((time.perf_counter() - job.started_at) * 1000)
            job.status = "ready"
            job.stage1_event.set()
            job.done_event.set()
            worker._last_word_use = time.monotonic()
        finally:
            if doc is not None:
                try:
                    doc.Close(SaveChanges=False)
                except Exception:
                    pass
            for p in (src_copy, tmp_preview_pdf, tmp_pdf):
                if p.exists():
                    try:
                        p.unlink()
                    except OSError:
                        pass

    def _find_soffice(self) -> str | None:
        for name in ("soffice", "libreoffice"):
            found = shutil.which(name)
            if found:
                return found
        candidates = [
            "/Applications/LibreOffice.app/Contents/MacOS/soffice",
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]
        for c in candidates:
            if os.path.isfile(c):
                return c
        return None

    def _convert_via_libreoffice(self, job: _ConvertJob) -> None:
        soffice = self._find_soffice()
        if not soffice:
            raise RuntimeError(
                "Neither Microsoft Office COM nor LibreOffice (soffice) is available to render Office files."
            )
        cache_dir = job.cache_dir
        pages_dir = cache_dir / "pages"
        pages_dir.mkdir(parents=True, exist_ok=True)
        src_copy = cache_dir / f"_src{job.ext}"
        lo_out = cache_dir / "_lo_out"
        pdf_path = cache_dir / "document.pdf"
        try:
            shutil.copy2(job.file_path, src_copy)
            lo_out.mkdir(parents=True, exist_ok=True)
            proc = subprocess.run(
                [
                    soffice,
                    "--headless",
                    "--norestore",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(lo_out),
                    str(src_copy),
                ],
                capture_output=True,
                text=True,
                timeout=120,
            )
            generated = lo_out / "_src.pdf"
            if proc.returncode != 0 or not generated.is_file() or generated.stat().st_size == 0:
                raise RuntimeError(
                    f"LibreOffice conversion failed: {proc.stderr or proc.stdout or proc.returncode}"
                )
            os.replace(generated, pdf_path)
            full_meta = self._extract_pdf_meta(pdf_path)
            self._write_meta(cache_dir, full_meta)
            self._prerender_page_from_pdf(pdf_path, pages_dir, 1, "view")
            job.full_meta = {**full_meta, "partial": False}
            job.convert_ms = int((time.perf_counter() - job.started_at) * 1000)
            job.status = "ready"
            job.stage1_event.set()
            job.done_event.set()
        finally:
            if src_copy.exists():
                try:
                    src_copy.unlink()
                except OSError:
                    pass
            shutil.rmtree(lo_out, ignore_errors=True)

    def _prune_old_caches(self, active_dir: Path, max_entries: int = 30) -> None:
        try:
            with self._jobs_lock:
                busy_digests = {
                    d for d, j in self._jobs.items() if not j.done_event.is_set()
                }
            dirs = [
                d
                for d in self.cache_root.iterdir()
                if d.is_dir() and d != active_dir and d.name not in busy_digests
            ]
            dirs.sort(key=lambda d: d.stat().st_mtime, reverse=True)
            for old_dir in dirs[max(0, max_entries - 1) :]:
                shutil.rmtree(old_dir, ignore_errors=True)
        except OSError:
            pass

    def _execute_job(self, job: _ConvertJob, worker: _OfficeComWorker) -> None:
        pdf_path = job.cache_dir / "document.pdf"
        meta_path = job.cache_dir / "meta.json"
        try:
            if (
                not job.force_refresh
                and pdf_path.is_file()
                and pdf_path.stat().st_size > 0
                and meta_path.is_file()
            ):
                meta = json.loads(meta_path.read_text(encoding="utf-8"))
                job.full_meta = {**meta, "partial": False}
                job.status = "ready"
                job.stage1_event.set()
                job.done_event.set()
                return

            if job.force_refresh and job.cache_dir.exists():
                shutil.rmtree(job.cache_dir, ignore_errors=True)
            job.cache_dir.mkdir(parents=True, exist_ok=True)

            if job.ext not in (PPT_EXTS | WORD_EXTS):
                raise ValueError(f"Unsupported extension for conversion: {job.ext}")

            if sys.platform == "win32":
                try:
                    if job.ext in PPT_EXTS:
                        self._convert_ppt_job(job)
                    else:
                        self._convert_word_job(job, worker)
                except Exception:
                    if job.status != "partial" and self._find_soffice():
                        self._convert_via_libreoffice(job)
                    else:
                        raise
            else:
                self._convert_via_libreoffice(job)

            self._prune_old_caches(job.cache_dir)
        except Exception as exc:
            job.error = str(exc)
            job.status = "error"
            job.stage1_event.set()
            job.done_event.set()

    def _get_or_start_job(
        self, file_path: Path, force_refresh: bool = False
    ) -> _ConvertJob:
        digest = self._digest_for(file_path)
        cache_dir = self.cache_root / digest

        existing_to_wait: _ConvertJob | None = None
        with self._jobs_lock:
            existing = self._jobs.get(digest)
            if existing is not None and not existing.done_event.is_set():
                if not force_refresh:
                    return existing
                existing_to_wait = existing

        if existing_to_wait is not None:
            existing_to_wait.done_event.wait(timeout=60.0)

        with self._jobs_lock:
            existing = self._jobs.get(digest)
            if existing is not None and not existing.done_event.is_set() and not force_refresh:
                return existing

            job = _ConvertJob(
                digest=digest,
                file_path=file_path,
                cache_dir=cache_dir,
                ext=file_path.suffix.lower(),
                force_refresh=force_refresh,
            )
            self._jobs[digest] = job
            self._worker.enqueue(job)
            return job

    def _get_active_job(self, digest: str) -> _ConvertJob | None:
        with self._jobs_lock:
            return self._jobs.get(digest)

    def prestart_document(self, path: str) -> None:
        """Fire-and-forget conversion kickoff so rendering starts before iframe mounts."""
        try:
            file_path = validate_supported_file(path)
        except Exception:
            return
        ext = file_path.suffix.lower()
        if ext in PDF_EXTS:
            return
        cache_dir = self._cache_dir_for(file_path)
        pdf_path = cache_dir / "document.pdf"
        meta_path = cache_dir / "meta.json"
        if pdf_path.is_file() and pdf_path.stat().st_size > 0 and meta_path.is_file():
            return
        self._get_or_start_job(file_path, force_refresh=False)

    # ------------------------------------------------------------------
    # Document preparation, rendering, search
    # ------------------------------------------------------------------
    def _file_info_fields(self, file_path: Path) -> dict[str, Any]:
        return {
            "path": str(file_path.resolve()),
            "name": file_path.name,
            "ext": file_path.suffix.lower().lstrip("."),
            "kind": get_file_kind(file_path.suffix.lower()),
        }

    def prepare_document(
        self,
        path: str,
        force_refresh: bool = False,
        initial_page: int = 1,
    ) -> dict[str, Any]:
        file_path = validate_supported_file(path)
        ext = file_path.suffix.lower()
        cache_dir = self._cache_dir_for(file_path)
        info = self._file_info_fields(file_path)
        is_upload = file_path.resolve().is_relative_to(self.uploads_root)

        if ext in PDF_EXTS:
            meta_path = cache_dir / "meta.json"
            if meta_path.is_file() and not force_refresh:
                meta = json.loads(meta_path.read_text(encoding="utf-8"))
                cached = True
            else:
                meta = self._extract_pdf_meta(file_path)
                self._write_meta(cache_dir, meta)
                cached = False
            if not is_upload:
                self.record_recent_file(str(file_path))
            first_page = self.render_page(str(file_path), initial_page, "view")
            return {
                **meta,
                **info,
                "partial": False,
                "cached": cached,
                "convertMs": 0,
                "firstPage": first_page,
            }

        pdf_path = cache_dir / "document.pdf"
        meta_path = cache_dir / "meta.json"
        if (
            not force_refresh
            and pdf_path.is_file()
            and pdf_path.stat().st_size > 0
            and meta_path.is_file()
        ):
            try:
                meta = json.loads(meta_path.read_text(encoding="utf-8"))
                if not is_upload:
                    self.record_recent_file(str(file_path))
                first_page = self.render_page(str(file_path), initial_page, "view")
                return {
                    **meta,
                    **info,
                    "partial": False,
                    "cached": True,
                    "convertMs": 0,
                    "firstPage": first_page,
                }
            except Exception:
                pass

        job = self._get_or_start_job(file_path, force_refresh=force_refresh)
        if not job.stage1_event.wait(timeout=90.0):
            raise TimeoutError("Timed out waiting for Office document preview.")
        if job.status == "error":
            raise RuntimeError(job.error or "Office conversion failed.")

        base_meta = job.full_meta if job.status == "ready" else job.partial_meta
        if base_meta is None:
            raise RuntimeError("Document metadata unavailable after conversion.")

        if not is_upload:
            self.record_recent_file(str(file_path))

        first_page = self.render_page(str(file_path), initial_page, "view")
        return {
            **base_meta,
            **info,
            "cached": False,
            "convertMs": job.convert_ms,
            "firstPage": first_page,
        }

    def get_prepare_status(self, path: str) -> dict[str, Any]:
        file_path = validate_supported_file(path)
        digest = self._digest_for(file_path)
        cache_dir = self.cache_root / digest
        info = self._file_info_fields(file_path)

        pdf_path = cache_dir / "document.pdf"
        meta_path = cache_dir / "meta.json"
        if (
            pdf_path.is_file()
            and pdf_path.stat().st_size > 0
            and meta_path.is_file()
        ):
            meta = json.loads(meta_path.read_text(encoding="utf-8"))
            return {
                **meta,
                **info,
                "ready": True,
                "partial": False,
            }

        job = self._get_active_job(digest)
        if job is None:
            return {**info, "ready": False, "partial": True}
        if job.status == "error":
            return {
                **info,
                "ready": False,
                "partial": False,
                "error": job.error or "Conversion failed.",
            }
        if job.status == "ready" and job.full_meta is not None:
            return {**job.full_meta, **info, "ready": True, "partial": False}

        est = (
            job.partial_meta.get("estimatedTotalPages")
            if job.partial_meta
            else None
        )
        return {
            **info,
            "ready": False,
            "partial": True,
            "estimatedTotalPages": est,
        }

    def _encode_pixmap_jpeg(self, page: fitz.Page, quality_name: str) -> bytes:
        cfg = QUALITY_CONFIG[quality_name]
        rect = page.rect
        page_w = max(float(rect.width), 1.0)
        zoom = min(cfg["target_width"] / page_w, cfg["max_zoom"])
        zoom = max(zoom, 0.25)

        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        jpeg_q = cfg["jpeg_quality"]
        data = pix.tobytes("jpeg", jpg_quality=jpeg_q)

        while len(data) > MAX_PAGE_BYTES and jpeg_q > 65:
            jpeg_q = max(65, jpeg_q - 8)
            data = pix.tobytes("jpeg", jpg_quality=jpeg_q)

        while len(data) > MAX_PAGE_BYTES and zoom > 0.6:
            zoom *= 0.8
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            data = pix.tobytes("jpeg", jpg_quality=65)

        return data

    def _prerender_page_from_pdf(
        self, pdf_path: Path, pages_dir: Path, page_num: int, q_name: str
    ) -> None:
        pages_dir.mkdir(parents=True, exist_ok=True)
        img_path = pages_dir / f"{q_name}_{page_num}.jpg"
        txt_path = pages_dir / f"text_{page_num}.txt"
        if img_path.is_file() and img_path.stat().st_size > 0 and txt_path.is_file():
            return
        with fitz.open(str(pdf_path)) as doc:
            if page_num < 1 or page_num > doc.page_count:
                return
            pdf_page = doc.load_page(page_num - 1)
            if not (img_path.is_file() and img_path.stat().st_size > 0):
                img_bytes = self._encode_pixmap_jpeg(pdf_page, q_name)
                tmp_img = pages_dir / f"{q_name}_{page_num}.tmp"
                tmp_img.write_bytes(img_bytes)
                os.replace(tmp_img, img_path)
            if not txt_path.is_file():
                text = pdf_page.get_text("text")[:MAX_TEXT_CHARS]
                tmp_txt = pages_dir / f"text_{page_num}.tmp"
                tmp_txt.write_text(text, encoding="utf-8")
                os.replace(tmp_txt, txt_path)

    def _resolve_pdf_for_page(
        self, file_path: Path, cache_dir: Path, page: int
    ) -> Path:
        ext = file_path.suffix.lower()
        if ext in PDF_EXTS:
            return file_path

        pdf_path = cache_dir / "document.pdf"
        if pdf_path.is_file() and pdf_path.stat().st_size > 0:
            return pdf_path

        preview_pdf = cache_dir / "preview.pdf"
        if preview_pdf.is_file() and preview_pdf.stat().st_size > 0:
            try:
                with fitz.open(str(preview_pdf)) as pdoc:
                    if 1 <= page <= pdoc.page_count:
                        return preview_pdf
            except Exception:
                pass

        job = self._get_or_start_job(file_path, force_refresh=False)
        if not job.done_event.wait(timeout=60.0):
            raise TimeoutError("Timed out waiting for full document conversion.")
        if job.status == "error":
            raise RuntimeError(job.error or "Office conversion failed.")
        if not pdf_path.is_file():
            raise FileNotFoundError("Converted PDF not found.")
        return pdf_path

    def render_page(
        self, path: str, page: int = 1, quality: str = "view"
    ) -> dict[str, Any]:
        file_path = validate_supported_file(path)
        q_name = quality if quality in QUALITY_CONFIG else "view"
        digest = self._digest_for(file_path)
        cache_dir = self.cache_root / digest
        pages_dir = cache_dir / "pages"
        pages_dir.mkdir(parents=True, exist_ok=True)
        req_page = max(1, int(page))

        img_path = pages_dir / f"{q_name}_{req_page}.jpg"
        txt_path = pages_dir / f"text_{req_page}.txt"

        # Fast-path: already on disk (e.g. PPT Stage 1 view_1.jpg before PDF finishes)
        pdf_path = cache_dir / "document.pdf"
        if (
            img_path.is_file()
            and img_path.stat().st_size > 0
            and not (pdf_path.is_file() and pdf_path.stat().st_size > 0)
            and file_path.suffix.lower() not in PDF_EXTS
        ):
            img_bytes = img_path.read_bytes()
            text = (
                txt_path.read_text(encoding="utf-8", errors="replace")
                if txt_path.is_file()
                else ""
            )
            job = self._get_active_job(digest)
            meta_src = (
                (job.full_meta or job.partial_meta) if job else None
            )
            total = int(meta_src["pageCount"]) if meta_src else req_page
            width = 960.0
            height = 540.0
            if meta_src and req_page <= len(meta_src.get("pages", [])):
                pinfo = meta_src["pages"][req_page - 1]
                width = float(pinfo["width"])
                height = float(pinfo["height"])
            else:
                with fitz.open(str(img_path)) as idoc:
                    r = idoc.load_page(0).rect
                    width, height = float(r.width), float(r.height)

            b64 = base64.b64encode(img_bytes).decode("ascii")
            return {
                "path": str(file_path.resolve()),
                "page": req_page,
                "pageCount": total,
                "quality": q_name,
                "width": round(width, 2),
                "height": round(height, 2),
                "bytes": len(img_bytes),
                "dataUrl": f"data:image/jpeg;base64,{b64}",
                "text": text,
            }

        target_pdf = self._resolve_pdf_for_page(file_path, cache_dir, req_page)
        with fitz.open(str(target_pdf)) as doc:
            total = doc.page_count
            if total == 0:
                raise ValueError("Document has 0 pages.")
            page_num = max(1, min(req_page, total))
            pdf_page = doc.load_page(page_num - 1)
            rect = pdf_page.rect

            img_path = pages_dir / f"{q_name}_{page_num}.jpg"
            if img_path.is_file() and img_path.stat().st_size > 0:
                img_bytes = img_path.read_bytes()
            else:
                img_bytes = self._encode_pixmap_jpeg(pdf_page, q_name)
                tmp_img = pages_dir / f"{q_name}_{page_num}.tmp"
                tmp_img.write_bytes(img_bytes)
                os.replace(tmp_img, img_path)

            txt_path = pages_dir / f"text_{page_num}.txt"
            if txt_path.is_file():
                text = txt_path.read_text(encoding="utf-8", errors="replace")
            else:
                text = pdf_page.get_text("text")[:MAX_TEXT_CHARS]
                tmp_txt = pages_dir / f"text_{page_num}.tmp"
                tmp_txt.write_text(text, encoding="utf-8")
                os.replace(tmp_txt, txt_path)

        b64 = base64.b64encode(img_bytes).decode("ascii")
        return {
            "path": str(file_path.resolve()),
            "page": page_num,
            "pageCount": total,
            "quality": q_name,
            "width": round(float(rect.width), 2),
            "height": round(float(rect.height), 2),
            "bytes": len(img_bytes),
            "dataUrl": f"data:image/jpeg;base64,{b64}",
            "text": text,
        }

    def _wait_full_pdf(self, file_path: Path) -> Path:
        if file_path.suffix.lower() in PDF_EXTS:
            return file_path
        cache_dir = self._cache_dir_for(file_path)
        pdf_path = cache_dir / "document.pdf"
        if pdf_path.is_file() and pdf_path.stat().st_size > 0:
            return pdf_path
        job = self._get_or_start_job(file_path, force_refresh=False)
        if not job.done_event.wait(timeout=60.0):
            raise TimeoutError("Timed out waiting for full document conversion.")
        if job.status == "error":
            raise RuntimeError(job.error or "Office conversion failed.")
        return pdf_path

    def render_thumbnails(
        self, path: str, start: int = 1, count: int = 10
    ) -> dict[str, Any]:
        file_path = validate_supported_file(path)
        cache_dir = self._cache_dir_for(file_path)
        pdf_path = self._wait_full_pdf(file_path)

        pages_dir = cache_dir / "pages"
        pages_dir.mkdir(parents=True, exist_ok=True)
        batch_count = max(1, min(int(count), MAX_THUMB_BATCH))

        items: list[dict[str, Any]] = []
        total_b64_bytes = 0
        with fitz.open(str(pdf_path)) as doc:
            total = doc.page_count
            start_num = max(1, min(int(start), max(1, total)))
            end_num = min(total, start_num + batch_count - 1)
            for page_num in range(start_num, end_num + 1):
                img_path = pages_dir / f"thumb_{page_num}.jpg"
                if img_path.is_file() and img_path.stat().st_size > 0:
                    img_bytes = img_path.read_bytes()
                else:
                    pdf_page = doc.load_page(page_num - 1)
                    img_bytes = self._encode_pixmap_jpeg(pdf_page, "thumb")
                    tmp_img = pages_dir / f"thumb_{page_num}.tmp"
                    tmp_img.write_bytes(img_bytes)
                    os.replace(tmp_img, img_path)

                b64 = base64.b64encode(img_bytes).decode("ascii")
                total_b64_bytes += len(b64)
                items.append(
                    {
                        "page": page_num,
                        "dataUrl": f"data:image/jpeg;base64,{b64}",
                    }
                )
                if total_b64_bytes > 550 * 1024:
                    break

        return {
            "path": str(file_path.resolve()),
            "pageCount": total,
            "start": start_num,
            "thumbnails": items,
        }

    def search_document(self, path: str, query: str) -> dict[str, Any]:
        file_path = validate_supported_file(path)
        q = (query or "").strip()
        if not q:
            return {"path": str(file_path.resolve()), "query": "", "matches": []}

        pdf_path = self._wait_full_pdf(file_path)

        q_lower = q.lower()
        matches: list[dict[str, Any]] = []
        with fitz.open(str(pdf_path)) as doc:
            for idx in range(doc.page_count):
                text = doc.load_page(idx).get_text("text")
                text_lower = text.lower()
                pos = text_lower.find(q_lower)
                if pos != -1:
                    start = max(0, pos - 40)
                    end = min(len(text), pos + len(q) + 60)
                    snippet = " ".join(text[start:end].split())
                    if start > 0:
                        snippet = "…" + snippet
                    if end < len(text):
                        snippet = snippet + "…"
                    matches.append({"page": idx + 1, "snippet": snippet})
                    if len(matches) >= 50:
                        break

        return {
            "path": str(file_path.resolve()),
            "query": q,
            "matches": matches,
        }

    # ------------------------------------------------------------------
    # File viewer helpers (upload chunks & fallback local name lookup)
    # ------------------------------------------------------------------
    def _file_entry_dict(self, p: Path) -> dict[str, Any] | None:
        try:
            if not p.is_file():
                return None
            ext = p.suffix.lower()
            if ext not in SUPPORTED_EXTS or p.name.startswith("~$"):
                return None
            stat = p.stat()
            return {
                "path": str(p.resolve()),
                "name": p.name,
                "ext": ext.lstrip("."),
                "kind": get_file_kind(ext),
                "size": stat.st_size,
                "mtime": int(stat.st_mtime),
            }
        except OSError:
            return None

    def resolve_file_by_name(self, name: str) -> list[dict[str, Any]]:
        target_name = Path((name or "").strip()).name.lower()
        if not target_name:
            return []

        results: list[dict[str, Any]] = []
        seen: set[str] = set()

        def add_candidate(p: Path) -> None:
            if len(results) >= 10:
                return
            entry = self._file_entry_dict(p)
            if not entry:
                return
            norm = os.path.normcase(entry["path"])
            if norm not in seen:
                seen.add(norm)
                results.append(entry)

        def scan_dir(root: Path, max_depth: int) -> None:
            if len(results) >= 10 or not root.is_dir():
                return
            queue_dirs: list[tuple[Path, int]] = [(root, 0)]
            skip_dirs = {"node_modules", ".git", "__pycache__", ".venv", "venv"}
            while queue_dirs and len(results) < 10:
                cur_dir, depth = queue_dirs.pop(0)
                try:
                    entries = list(cur_dir.iterdir())
                except OSError:
                    continue
                for entry in entries:
                    if entry.name.startswith(".") or entry.name.startswith("~$"):
                        continue
                    try:
                        if entry.is_file():
                            if entry.name.lower() == target_name:
                                add_candidate(entry)
                        elif entry.is_dir() and depth < max_depth:
                            if entry.name.lower() not in skip_dirs:
                                queue_dirs.append((entry, depth + 1))
                    except OSError:
                        continue

        state = self._load_state()
        for raw in state.get("recentFiles", []):
            p = Path(raw)
            if p.name.lower() == target_name:
                add_candidate(p)

        last_dir = state.get("lastDirectory")
        if last_dir:
            scan_dir(Path(last_dir), max_depth=2)

        cwd = Path(os.getcwd())
        scan_dir(cwd, max_depth=3)

        home = Path.home()
        for folder in (home / "Desktop", home / "Documents"):
            scan_dir(folder, max_depth=2)

        return results

    def save_upload_chunk(
        self,
        upload_id: str,
        file_name: str,
        chunk_index: int,
        total_chunks: int,
        data: str,
    ) -> dict[str, Any]:
        if not re.fullmatch(r"[A-Za-z0-9_-]{4,64}", upload_id or ""):
            raise ValueError("Invalid upload_id.")
        if not (1 <= int(total_chunks) <= 64):
            raise ValueError("total_chunks must be between 1 and 64.")
        if not (0 <= int(chunk_index) < int(total_chunks)):
            raise ValueError("chunk_index out of range.")

        ext = Path((file_name or "").strip()).suffix.lower()
        if ext not in SUPPORTED_EXTS:
            raise ValueError(f"Unsupported file format: {ext}")

        staging_dir = self.uploads_root / "_staging" / upload_id
        staging_dir.mkdir(parents=True, exist_ok=True)
        part_path = staging_dir / f"{int(chunk_index):04d}.part"
        part_path.write_text(data or "", encoding="ascii")

        if int(chunk_index) < int(total_chunks) - 1:
            return {
                "complete": False,
                "received": int(chunk_index) + 1,
                "total": int(total_chunks),
            }

        parts: list[str] = []
        for idx in range(int(total_chunks)):
            p = staging_dir / f"{idx:04d}.part"
            if not p.is_file():
                raise ValueError(f"Missing upload chunk {idx}.")
            parts.append(p.read_text(encoding="ascii"))

        raw_bytes = base64.b64decode("".join(parts))
        digest = hashlib.sha256(raw_bytes).hexdigest()[:24]
        target_dir = self.uploads_root / digest
        target_dir.mkdir(parents=True, exist_ok=True)
        final_path = target_dir / f"document{ext}"
        if not final_path.is_file() or final_path.stat().st_size != len(raw_bytes):
            tmp_path = target_dir / f"document{ext}.tmp"
            tmp_path.write_bytes(raw_bytes)
            os.replace(tmp_path, final_path)

        shutil.rmtree(staging_dir, ignore_errors=True)
        return {
            "complete": True,
            "path": str(final_path.resolve()),
            "bytes": len(raw_bytes),
        }

    # ------------------------------------------------------------------
    # Region cropping & binary image resource serving
    # ------------------------------------------------------------------
    def _prune_old_crops(self, max_files: int = 120) -> None:
        try:
            pngs = sorted(
                self.crops_root.glob("*.png"),
                key=lambda p: p.stat().st_mtime,
                reverse=True,
            )
            for old in pngs[max_files:]:
                try:
                    old.unlink()
                except OSError:
                    pass
        except OSError:
            pass

    def _render_annotated_full_page(
        self,
        source_page: fitz.Page,
        zoom: float,
        nx: float,
        ny: float,
        nw: float,
        nh: float,
    ) -> bytes:
        cur_zoom = zoom
        while True:
            full_pix = source_page.get_pixmap(
                matrix=fitz.Matrix(cur_zoom, cur_zoom), alpha=False
            )
            fw, fh = full_pix.width, full_pix.height
            with fitz.open() as canvas:
                cpage = canvas.new_page(width=fw, height=fh)
                cpage.insert_image(cpage.rect, pixmap=full_pix)
                red_rect = fitz.Rect(
                    nx * fw,
                    ny * fh,
                    (nx + nw) * fw,
                    (ny + nh) * fh,
                )
                shape = cpage.new_shape()
                shape.draw_rect(red_rect)
                shape.finish(
                    color=(0.93, 0.14, 0.14),
                    fill=(0.93, 0.14, 0.14),
                    fill_opacity=0.10,
                    width=max(3, round(fw / 320)),
                )
                shape.commit()
                annotated_pix = cpage.get_pixmap(alpha=False)
                png_bytes = annotated_pix.tobytes("png")
            if len(png_bytes) <= 1500 * 1024 or cur_zoom <= 0.5:
                return png_bytes
            cur_zoom *= 0.75

    def crop_region(
        self,
        path: str,
        page: int,
        x: float,
        y: float,
        w: float,
        h: float,
    ) -> dict[str, Any]:
        file_path = validate_supported_file(path)
        nx = max(0.0, min(0.99, float(x)))
        ny = max(0.0, min(0.99, float(y)))
        nw = max(0.01, min(1.0 - nx, float(w)))
        nh = max(0.01, min(1.0 - ny, float(h)))

        req_page = max(1, int(page))
        digest = self._digest_for(file_path)
        cache_dir = self.cache_root / digest
        pages_dir = cache_dir / "pages"
        ext = file_path.suffix.lower()

        target_pdf: Path | None = None
        if ext in PDF_EXTS:
            target_pdf = file_path
        else:
            doc_pdf = cache_dir / "document.pdf"
            preview_pdf = cache_dir / "preview.pdf"
            if doc_pdf.is_file() and doc_pdf.stat().st_size > 0:
                target_pdf = doc_pdf
            elif preview_pdf.is_file() and preview_pdf.stat().st_size > 0:
                try:
                    with fitz.open(str(preview_pdf)) as pdoc:
                        if 1 <= req_page <= pdoc.page_count:
                            target_pdf = preview_pdf
                except Exception:
                    target_pdf = None

        stage1_jpg = pages_dir / f"view_{req_page}.jpg"
        if target_pdf is None and not (stage1_jpg.is_file() and stage1_jpg.stat().st_size > 0):
            target_pdf = self._resolve_pdf_for_page(file_path, cache_dir, req_page)

        cropped_text = ""
        if target_pdf is not None:
            with fitz.open(str(target_pdf)) as doc:
                total = doc.page_count
                if total == 0:
                    raise ValueError("Document has 0 pages.")
                page_num = max(1, min(req_page, total))
                pdf_page = doc.load_page(page_num - 1)
                r = pdf_page.rect
                crop_rect = fitz.Rect(
                    r.x0 + nx * r.width,
                    r.y0 + ny * r.height,
                    r.x0 + (nx + nw) * r.width,
                    r.y0 + (ny + nh) * r.height,
                )
                zoom = min(3.2, max(2.0, 1400.0 / max(float(crop_rect.width), 1.0)))
                zoom = min(zoom, 1800.0 / max(float(crop_rect.width), 1.0))
                pix = pdf_page.get_pixmap(
                    matrix=fitz.Matrix(zoom, zoom), clip=crop_rect, alpha=False
                )
                png_bytes = pix.tobytes("png")
                if len(png_bytes) > 1500 * 1024:
                    zoom2 = zoom * 0.7
                    pix = pdf_page.get_pixmap(
                        matrix=fitz.Matrix(zoom2, zoom2), clip=crop_rect, alpha=False
                    )
                    png_bytes = pix.tobytes("png")
                cropped_text = pdf_page.get_text("text", clip=crop_rect).strip()[:4000]
                out_w, out_h = pix.width, pix.height
                full_zoom = min(2.0, max(0.8, 1280.0 / max(float(r.width), 1.0)))
                full_png_bytes = self._render_annotated_full_page(
                    pdf_page, full_zoom, nx, ny, nw, nh
                )
        else:
            # Stage 1 JPG fallback before Stage 2 PDF completes
            with fitz.open(str(stage1_jpg)) as idoc:
                ipage = idoc.load_page(0)
                r = ipage.rect
                crop_rect = fitz.Rect(
                    r.x0 + nx * r.width,
                    r.y0 + ny * r.height,
                    r.x0 + (nx + nw) * r.width,
                    r.y0 + (nh + ny) * r.height,
                )
                pix = ipage.get_pixmap(clip=crop_rect, alpha=False)
                png_bytes = pix.tobytes("png")
                out_w, out_h = pix.width, pix.height
                full_zoom = min(1.0, 1280.0 / max(float(r.width), 1.0))
                full_png_bytes = self._render_annotated_full_page(
                    ipage, full_zoom, nx, ny, nw, nh
                )
            job = self._get_active_job(digest)
            meta_src = (job.full_meta or job.partial_meta) if job else None
            total = int(meta_src["pageCount"]) if meta_src else req_page
            page_num = req_page
            txt_file = pages_dir / f"text_{req_page}.txt"
            if txt_file.is_file():
                cropped_text = txt_file.read_text(encoding="utf-8", errors="replace").strip()[:4000]

        crop_id = f"c_{int(time.time() * 1000):x}_{hashlib.sha256(png_bytes).hexdigest()[:8]}"
        full_crop_id = f"{crop_id}_page"
        self.crops_root.mkdir(parents=True, exist_ok=True)
        crop_path = self.crops_root / f"{crop_id}.png"
        tmp_path = self.crops_root / f"{crop_id}.tmp"
        tmp_path.write_bytes(png_bytes)
        os.replace(tmp_path, crop_path)

        full_path = self.crops_root / f"{full_crop_id}.png"
        tmp_full_path = self.crops_root / f"{full_crop_id}.tmp"
        tmp_full_path.write_bytes(full_png_bytes)
        os.replace(tmp_full_path, full_path)
        self._prune_old_crops()

        return {
            "cropId": crop_id,
            "resourceUri": f"office-crop://{crop_id}",
            "imagePath": str(crop_path.resolve()),
            "fullPageCropId": full_crop_id,
            "fullPageResourceUri": f"office-crop://{full_crop_id}",
            "fullPageImagePath": str(full_path.resolve()),
            "fullPageBytes": len(full_png_bytes),
            "path": str(file_path.resolve()),
            "name": file_path.name,
            "page": page_num,
            "pageCount": total,
            "bbox": {"x": round(nx, 4), "y": round(ny, 4), "w": round(nw, 4), "h": round(nh, 4)},
            "width": out_w,
            "height": out_h,
            "bytes": len(png_bytes),
            "croppedText": cropped_text,
        }

    def read_crop_bytes(self, crop_id: str) -> bytes:
        if not re.fullmatch(r"[A-Za-z0-9_-]{4,64}", crop_id or ""):
            raise ValueError("Invalid crop_id.")
        crop_path = self.crops_root / f"{crop_id}.png"
        if not crop_path.is_file():
            raise FileNotFoundError(f"Crop image not found: {crop_id}")
        return crop_path.read_bytes()

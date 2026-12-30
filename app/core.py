"""Conversion core for PDF2Word.

Kept UI-independent so it can be exercised by tests and the hidden CLI mode.
"""
from __future__ import annotations

import hashlib
import logging
import os
import re
import shutil
import tempfile
import time
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Callable, Optional

LOGGER = logging.getLogger("pdf2word")
# Stages are announced as (stage, *details); OCR adds (current_page, total_pages).
ProgressCallback = Optional[Callable[..., None]]


class PdfError(Exception):
    """A user-facing conversion error."""


class PdfPasswordError(PdfError):
    """The PDF is encrypted and the supplied password is missing or wrong."""


@dataclass
class PdfInfo:
    path: Path
    pages: int
    encrypted: bool
    authenticated: bool
    scan_likely: bool
    text_chars: int = 0


@dataclass
class ConvertResult:
    source: Path
    output: Path
    pages: int
    scan_likely: bool
    elapsed: float
    ocr_pages: int = 0
    ocr_no_text: int = 0
    ocr_failed: int = 0


def _short(message: str, limit: int = 180) -> str:
    cleaned = re.sub(r"\s+", " ", str(message)).strip()
    if len(cleaned) > limit:
        cleaned = cleaned[: limit - 1].rstrip() + "…"
    return cleaned


def friendly_exception(exc: BaseException) -> str:
    """Turn an exception into a concise message suitable for the UI."""
    if isinstance(exc, PdfError):
        return str(exc)
    if isinstance(exc, PermissionError):
        return "无法写入输出文件：目标文件夹没有写入权限，或文件正被 Word 占用。"
    if isinstance(exc, MemoryError):
        return "内存不足，请关闭其他程序或分批转换。"
    detail = _short(str(exc)) or type(exc).__name__
    return f"转换失败：{detail}"


def _report(progress: ProgressCallback, stage: str, *details: Any) -> None:
    if progress is not None:
        try:
            progress(stage, *details)
        except Exception:  # a progress callback must never break conversion
            LOGGER.exception("progress callback failed")


def inspect_pdf(path: str | os.PathLike, password: str | None = None) -> PdfInfo:
    """Read basic metadata and decide whether a PDF is likely a scan."""
    src = Path(path)
    if not src.exists():
        raise PdfError("文件不存在，可能已被移动或删除。")
    if not src.is_file():
        raise PdfError("所选路径不是文件。")

    import fitz

    try:
        doc = fitz.open(str(src))
    except Exception as exc:
        LOGGER.info("Cannot open PDF %s: %s", src, exc)
        raise PdfError("无法打开 PDF：文件可能已损坏，或不是有效的 PDF 文件。") from exc

    try:
        encrypted = bool(doc.needs_pass)
        if encrypted and password:
            if not doc.authenticate(password):
                raise PdfPasswordError("PDF 密码不正确。")
        if encrypted and not password:
            return PdfInfo(
                path=src,
                pages=int(doc.page_count or 0),
                encrypted=True,
                authenticated=False,
                scan_likely=False,
            )

        pages = int(doc.page_count or 0)
        if pages <= 0:
            raise PdfError("PDF 没有任何页面，无法转换。")

        sample_pages = min(pages, 5)
        text_chars = 0
        scan_hint = 0
        try:
            from ocr import page_needs_ocr
        except Exception:
            page_needs_ocr = None  # type: ignore[assignment]
        for index in range(sample_pages):
            try:
                page = doc.load_page(index)
                text_chars += len(page.get_text("text").strip())
                if page_needs_ocr is not None and page_needs_ocr(page):
                    scan_hint += 1
            except Exception:
                LOGGER.debug("Unable to inspect page %s of %s", index + 1, src, exc_info=True)

        if page_needs_ocr is not None:
            scan_likely = scan_hint > 0
        else:
            scan_likely = text_chars < 15 * sample_pages

        return PdfInfo(
            path=src,
            pages=pages,
            encrypted=encrypted,
            authenticated=True,
            scan_likely=scan_likely,
            text_chars=text_chars,
        )
    finally:
        try:
            doc.close()
        except Exception:
            pass


def unique_output_path(source: str | os.PathLike, output_dir: str | os.PathLike) -> Path:
    """Return a non-existing .docx path; existing files are never overwritten."""
    src = Path(source)
    out_dir = Path(output_dir)
    base = (src.stem or "converted").strip() or "converted"

    # Stay comfortably under the legacy Windows path limit, even for deep folders.
    suffix = ".docx"
    max_total = 238
    room = max_total - len(str(out_dir)) - 1 - len(suffix)
    if room < 24:
        # Extremely deep output folder: use a short deterministic name.
        safe_base = "converted_" + hashlib.sha1(os.fsencode(str(src))).hexdigest()[:8]
    elif len(base) > room:
        digest = hashlib.sha1(os.fsencode(str(src))).hexdigest()[:6]
        safe_base = base[: max(12, room - len(digest) - 2)].rstrip(" .") + "_" + digest
    else:
        safe_base = base

    candidate = out_dir / f"{safe_base}{suffix}"
    if not candidate.exists():
        return candidate

    for number in range(1, 10000):
        candidate = out_dir / f"{safe_base} ({number}){suffix}"
        if not candidate.exists():
            return candidate
    raise PdfError("输出文件夹中同名文件过多，请清理后再试。")


def convert_pdf(
    source: str | os.PathLike,
    output_dir: str | os.PathLike,
    password: str | None = None,
    progress: ProgressCallback = None,
) -> ConvertResult:
    """Convert one PDF to a .docx in *output_dir* and return the result.

    Conversion is written to a temporary file first and atomically renamed,
    so a failed run never leaves a half-written Word document under the final
    name. Existing Word files are never overwritten.
    """
    src = Path(source)
    out_dir = Path(output_dir)

    _report(progress, "analyzing")
    info = inspect_pdf(src, password=password)
    if info.encrypted and not info.authenticated:
        raise PdfPasswordError("PDF 已加密，需要输入打开密码。")

    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except PermissionError as exc:
        raise PdfError("无法创建输出文件夹：没有写入权限。") from exc
    except OSError as exc:
        raise PdfError(f"无法创建输出文件夹：{_short(str(exc))}") from exc
    if not out_dir.is_dir():
        raise PdfError("输出位置不是文件夹，请重新选择。")

    final_path = unique_output_path(src, out_dir)
    temp_path = out_dir / f"~{final_path.stem}.{uuid.uuid4().hex[:10]}.tmp.docx"

    started = time.perf_counter()
    converter = None
    work_dir: Path | None = None
    pdf_for_conversion = src
    ocr_pages = ocr_no_text = ocr_failed = 0
    try:
        # Scanned pages are replaced by OCR text pages in a temporary PDF.
        # Digital pages are copied unchanged, so pdf2docx still preserves
        # their original layout. The OCR engine is imported only when needed.
        _report(progress, "inspecting")
        try:
            work_dir = Path(tempfile.mkdtemp(prefix="pdf2word_ocr_"))
            from ocr import prepare_ocr_pdf

            ocr_progress = (
                (lambda current, total: _report(progress, "ocr", current, total)) if progress is not None else None
            )
            prepared = prepare_ocr_pdf(src, work_dir, password=password, progress=ocr_progress)
            ocr_pages = prepared.ocr_pages
            ocr_no_text = prepared.ocr_no_text
            ocr_failed = prepared.ocr_failed
            if prepared.path is not None:
                pdf_for_conversion = prepared.path
                LOGGER.info("Using OCR-prepared PDF for %s (%s OCR page(s))", src, ocr_pages)
        except Exception:
            LOGGER.exception("OCR preparation failed for %s; using original PDF", src)
            if info.scan_likely:
                ocr_failed = max(ocr_failed, 1)

        _report(progress, "converting")

        # Imported lazily: main() configures logging before this import so that
        # pdf2docx's logging.basicConfig() call is a harmless no-op.
        from pdf2docx import Converter

        converter_password = (password or "") if pdf_for_conversion == src else ""
        converter = Converter(str(pdf_for_conversion), password=converter_password)
        converter.convert(str(temp_path), multi_processing=False)

        if not temp_path.exists() or temp_path.stat().st_size < 1024:
            raise PdfError("转换结果为空，PDF 可能不受支持或内容异常。")
        if not zipfile.is_zipfile(temp_path):
            raise PdfError("生成的文件无效，请重试或换一个 PDF。")
        with zipfile.ZipFile(temp_path) as archive:
            names = set(archive.namelist())
            if "word/document.xml" not in names:
                raise PdfError("生成的 Word 文件结构不完整，请重试。")
            if archive.testzip() is not None:
                raise PdfError("生成的 Word 文件校验失败，请重试。")

        os.replace(temp_path, final_path)
    except PdfError:
        raise
    except PermissionError as exc:
        raise PdfError("无法写入输出文件：目标文件夹没有写入权限，或文件正被 Word 占用。") from exc
    except MemoryError as exc:
        raise PdfError("内存不足，请关闭其他程序或分批转换。") from exc
    except Exception as exc:
        low = str(exc).lower()
        LOGGER.exception("Conversion failed for %s", src)
        if "password" in low:
            raise PdfPasswordError("PDF 密码不正确，或文件已加密。") from exc
        raise PdfError(f"转换失败：{_short(str(exc)) or type(exc).__name__}") from exc
    finally:
        if converter is not None:
            try:
                converter.close()
            except Exception:
                LOGGER.debug("Converter.close failed", exc_info=True)
        try:
            if temp_path.exists():
                temp_path.unlink()
        except OSError:
            LOGGER.debug("Could not remove temporary file %s", temp_path, exc_info=True)
        if work_dir is not None:
            shutil.rmtree(work_dir, ignore_errors=True)

    elapsed = time.perf_counter() - started
    LOGGER.info(
        "Converted %s -> %s (%s pages, %s OCR page(s), %s failed OCR, %.2fs%s)",
        src,
        final_path,
        info.pages,
        ocr_pages,
        ocr_failed,
        elapsed,
        ", likely scan" if info.scan_likely else "",
    )
    return ConvertResult(
        source=src,
        output=final_path,
        pages=info.pages,
        scan_likely=info.scan_likely,
        elapsed=elapsed,
        ocr_pages=ocr_pages,
        ocr_no_text=ocr_no_text,
        ocr_failed=ocr_failed,
    )

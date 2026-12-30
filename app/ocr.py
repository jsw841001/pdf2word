"""OCR support: turn image/scanned PDF pages into editable text pages.

The heavy OCR engine is imported lazily. For a scanned page we render it,
recognise text lines with RapidOCR, rebuild paragraphs, and write a clean
text-only PDF page at the original page size. That temporary PDF is then fed
to pdf2docx, so ordinary pages keep their original layout while scanned
pages yield real, editable Word text instead of page images.
"""
from __future__ import annotations

import logging
import os
import re
import statistics
import threading
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional, Sequence

import fitz

LOGGER = logging.getLogger("pdf2word.ocr")

ProgressCallback = Optional[Callable[[int, int], None]]

# A page with less extractable text than this (whitespace ignored) and a
# large raster image is treated as a scanned page.
MIN_TEXT_CHARS = 15
MIN_IMAGE_COVERAGE = 0.35
# A higher render resolution plus a larger detector input preserves small
# print (footnotes, contract clauses, tables) that the default 2000 px cap
# tends to lose on A4 pages.
OCR_DPI = 220
MAX_RENDER_SIDE = 4400
OCR_TEXT_SCORE = 0.35
OCR_BOX_THRESH = 0.35
OCR_UNCLIP_RATIO = 1.8
OCR_MAX_SIDE = 3200

MARGIN_X = 52.0
MARGIN_TOP = 54.0
MARGIN_BOTTOM = 48.0
TITLE_SIZE = 17.0
HEADING_SIZE = 13.0
BODY_SIZE = 10.5
TITLE_LINE = 1.28
HEADING_LINE = 1.32
BODY_LINE = 1.46

_SENTENCE_END = "。.!！?？;；:：…"
_CLOSERS = "”’\"'」』）)】]》〉"
_BULLET_RE = re.compile(
    r"^\s*(?:[•·▪◦●○■□◆◇※★☆]|[-–—*](?=\s)|\d{1,2}[.、)）](?!\d)|[（(]\d{1,2}[)）]|[①-⑳]|"
    r"[一二三四五六七八九十百]+[、.．])\s*"
)
_CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")


class OcrUnavailable(RuntimeError):
    """The OCR engine or its bundled models could not be initialised."""


@dataclass
class OcrLine:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    score: float = 0.0

    @property
    def height(self) -> float:
        return max(1.0, self.y1 - self.y0)

    @property
    def width(self) -> float:
        return max(1.0, self.x1 - self.x0)


@dataclass
class OcrBlock:
    text: str
    style: str = "body"  # title | heading | body


@dataclass
class OcrPreparation:
    path: Path | None = None
    ocr_pages: int = 0
    ocr_no_text: int = 0
    ocr_failed: int = 0
    scan_pages: int = 0


@dataclass
class _FontSet:
    body_res: str
    body_file: str | None
    body_measure: "fitz.Font"
    head_res: str
    head_file: str | None
    head_measure: "fitz.Font"


_ENGINE = None
_ENGINE_LOCK = threading.Lock()
_FONTS: _FontSet | None = None


def _first_existing(paths: Sequence[str]) -> str | None:
    for candidate in paths:
        if os.path.exists(candidate):
            return candidate
    return None


def _cjk_font_candidates() -> list[str]:
    windir = os.environ.get("WINDIR", r"C:\Windows")
    fonts = os.path.join(windir, "Fonts")
    return [
        os.path.join(fonts, "msyh.ttc"),
        os.path.join(fonts, "msyh.ttf"),
        os.path.join(fonts, "simsun.ttc"),
        os.path.join(fonts, "simhei.ttf"),
        os.path.join(fonts, "Deng.ttf"),
    ]


def _bold_font_candidates() -> list[str]:
    windir = os.environ.get("WINDIR", r"C:\Windows")
    fonts = os.path.join(windir, "Fonts")
    return [
        os.path.join(fonts, "msyhbd.ttc"),
        os.path.join(fonts, "msyhbd.ttf"),
        os.path.join(fonts, "simhei.ttf"),
    ]


def _load_fonts() -> _FontSet:
    global _FONTS
    if _FONTS is not None:
        return _FONTS

    body_file = _first_existing(_cjk_font_candidates())
    head_file = _first_existing(_bold_font_candidates()) or body_file

    try:
        if body_file:
            body_measure = fitz.Font(fontfile=body_file)
            body_res, body_for_page = "ocrbody", body_file
        else:
            body_measure = fitz.Font(fontname="china-s")
            body_res, body_for_page = "china-s", None
        if head_file:
            head_measure = fitz.Font(fontfile=head_file)
            head_res, head_for_page = "ocrhead", head_file
        else:
            head_measure = fitz.Font(fontname="china-s")
            head_res, head_for_page = "china-s", None
        _FONTS = _FontSet(body_res, body_for_page, body_measure, head_res, head_for_page, head_measure)
    except Exception as exc:
        LOGGER.warning("CJK font setup failed (%s); using built-in fallback", exc)
        fallback = fitz.Font(fontname="china-s")
        _FONTS = _FontSet("china-s", None, fallback, "china-s", None, fallback)
    return _FONTS


def _get_engine():
    global _ENGINE
    if _ENGINE is not None:
        return _ENGINE
    with _ENGINE_LOCK:
        if _ENGINE is None:
            try:
                from rapidocr import RapidOCR

                # A warning level keeps RapidOCR's start-up chatter out of the
                # console/log; errors are still reported by our own logger.
                # Higher detector input + lower score/box thresholds favor
                # recall on faded scans and dense small print.
                _ENGINE = RapidOCR(
                    params={
                        "Global.log_level": "warning",
                        "Global.max_side_len": OCR_MAX_SIDE,
                        "Global.text_score": OCR_TEXT_SCORE,
                        "Det.box_thresh": OCR_BOX_THRESH,
                        "Det.unclip_ratio": OCR_UNCLIP_RATIO,
                    }
                )
            except Exception as exc:
                raise OcrUnavailable(f"OCR 引擎初始化失败：{exc}") from exc
    return _ENGINE


def page_needs_ocr(page: "fitz.Page") -> bool:
    """True for a page whose content is essentially one large raster image."""
    try:
        text = page.get_text("text") or ""
        compact = re.sub(r"\s+", "", text)
        if len(compact) >= MIN_TEXT_CHARS:
            return False
    except Exception:
        return False

    try:
        infos = page.get_image_info()
    except Exception:
        return False
    if not infos:
        return False

    page_rect = page.rect
    page_area = abs(page_rect.width * page_rect.height)
    if page_area <= 0:
        return False
    covered = 0.0
    for info in infos:
        try:
            bbox = fitz.Rect(info.get("bbox"))
            inter = bbox & page_rect
            if not inter.is_empty:
                covered += abs(inter.width * inter.height)
        except Exception:
            continue
    return (covered / page_area) >= MIN_IMAGE_COVERAGE


def _remove_red_seals(bgr):
    """Whiten round/square red stamps before OCR.

    Official Chinese scans often have a red seal stamped over the date and
    the last body lines. OCR then reads the curved seal text as garbled words
    (often with a low score) and can lose the underlying date. A red seal is
    a roughly square, dense red component; a red letterhead is wide and flat
    and is deliberately left untouched. Only red-dominant pixels inside the
    detected seal boxes are removed, so black body text and the date survive.
    """
    import cv2
    import numpy as np

    height, width = bgr.shape[:2]
    blue, green, red = cv2.split(bgr)
    r = red.astype(np.int16)
    g = green.astype(np.int16)
    b = blue.astype(np.int16)
    red_mask = ((r - np.maximum(g, b)) > 25) & (r > 80)
    if float(red_mask.mean()) < 0.0015:
        return bgr, 0

    kernel_size = max(17, int(round(min(width, height) * 0.014)))
    if kernel_size % 2 == 0:
        kernel_size += 1
    kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (kernel_size, kernel_size))
    closed = cv2.morphologyEx((red_mask * 255).astype(np.uint8), cv2.MORPH_CLOSE, kernel, iterations=2)
    count, _labels, stats, _centroids = cv2.connectedComponentsWithStats(closed, 8)

    page_area = float(width * height)
    seals: list[tuple[int, int, int, int]] = []
    for index in range(1, count):
        x, y, w, h, area = (int(value) for value in stats[index])
        aspect = w / max(1, h)
        if (
            w >= 0.055 * width
            and h >= 0.055 * height
            and 0.5 <= aspect <= 2.2
            and w <= 0.72 * width
            and area >= 0.0025 * page_area
        ):
            seals.append((x, y, w, h))
    if not seals:
        return bgr, 0

    # A looser red-dominance mask removes anti-aliased pink edges as well.
    loose = ((r - np.maximum(g, b)) > 8) & (r > 65)
    margin = max(12, int(round(min(width, height) * 0.01)))
    for x, y, w, h in seals:
        x0 = max(0, x - margin)
        y0 = max(0, y - margin)
        x1 = min(width, x + w + margin)
        y1 = min(height, y + h + margin)
        region = bgr[y0:y1, x0:x1]
        region_mask = loose[y0:y1, x0:x1]
        region[region_mask] = (255, 255, 255)
    return bgr, len(seals)


def _recognize_page(engine, page: "fitz.Page") -> list[OcrLine]:
    import numpy as np

    # Render at OCR_DPI, but cap giant pages to a sane pixel size.
    max_side_pt = max(page.rect.width, page.rect.height, 1.0)
    scale = min(OCR_DPI / 72.0, MAX_RENDER_SIDE / max_side_pt)
    pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), colorspace=fitz.csRGB, alpha=False)
    rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
    bgr = rgb[:, :, ::-1].copy()  # RapidOCR expects OpenCV-style BGR arrays
    bgr, seals = _remove_red_seals(bgr)
    if seals:
        LOGGER.info("Removed %s red seal region(s) before OCR on page %s", seals, page.number + 1)

    result = engine(bgr, text_score=OCR_TEXT_SCORE, box_thresh=OCR_BOX_THRESH, unclip_ratio=OCR_UNCLIP_RATIO)
    txts = getattr(result, "txts", None)
    if not txts:
        return []
    boxes = getattr(result, "boxes", None)
    scores = getattr(result, "scores", None)
    if boxes is None:
        return []

    lines: list[OcrLine] = []
    for index, raw_text in enumerate(txts):
        if index >= len(boxes):
            break
        text = re.sub(r"[\r\n\t]+", " ", str(raw_text)).strip()
        if not text:
            continue
        box = boxes[index]
        try:
            xs = [float(point[0]) for point in box]
            ys = [float(point[1]) for point in box]
            score = float(scores[index]) if scores is not None and index < len(scores) else 0.0
        except Exception:
            continue
        if not xs or not ys:
            continue
        lines.append(OcrLine(text=text, x0=min(xs), y0=min(ys), x1=max(xs), y1=max(ys), score=score))
    return lines


def _is_cjk(ch: str) -> bool:
    return bool(_CJK_RE.match(ch))


def _ends_sentence(text: str) -> bool:
    value = text.rstrip()
    while value and value[-1] in _CLOSERS:
        value = value[:-1].rstrip()
    return bool(value) and value[-1] in _SENTENCE_END


def _join_wrapped(left: str, right: str) -> str:
    left = left.rstrip()
    right = right.lstrip()
    if not left:
        return right
    if not right:
        return left
    if left.endswith("-") and len(left) >= 2 and left[-2].isalpha() and right[0].islower():
        return left[:-1] + right
    if _is_cjk(left[-1]) or _is_cjk(right[0]):
        return left + right
    if left[-1] in "，、；：,;:" or right[0] in "，。、；：,.!?！？":
        return left + right
    return left + " " + right


def _median_height(lines: Sequence[OcrLine]) -> float:
    heights = [line.height for line in lines if line.height > 1]
    if not heights:
        return 12.0
    return float(statistics.median(heights))


def _largest_gap(intervals: Sequence[tuple[float, float]]) -> tuple[float, float] | None:
    ordered = sorted(intervals)
    if len(ordered) < 2:
        return None
    best: tuple[float, float] | None = None
    current_end = ordered[0][1]
    for start, end in ordered[1:]:
        if start > current_end:
            gap = (current_end, start)
            if best is None or (gap[1] - gap[0]) > (best[1] - best[0]):
                best = gap
        if end > current_end:
            current_end = end
    return best


def _xy_cut_order(lines: Sequence[OcrLine], depth: int = 0) -> list[OcrLine]:
    """Order OCR lines column-aware instead of interleaving two columns row by row.

    A recursive XY-cut looks for a clean vertical gutter first (two or more
    columns), then for a large horizontal gap (header/body/footer). Centred or
    full-width lines temporarily block a vertical cut, so the horizontal cut
    peels them off before the columns are separated.
    """
    group = list(lines)
    if len(group) <= 2 or depth >= 60:
        return sorted(group, key=lambda line: (line.y0, line.x0))

    median_h = _median_height(group)
    span = max(line.x1 for line in group) - min(line.x0 for line in group)
    x_threshold = max(1.25 * median_h, 0.03 * span, 12.0)
    x_gap = _largest_gap([(line.x0, line.x1) for line in group])
    if x_gap is not None and (x_gap[1] - x_gap[0]) >= x_threshold:
        middle = (x_gap[0] + x_gap[1]) / 2.0
        left = [line for line in group if (line.x0 + line.x1) / 2.0 < middle]
        right = [line for line in group if (line.x0 + line.x1) / 2.0 >= middle]
        if left and right:
            return _xy_cut_order(left, depth + 1) + _xy_cut_order(right, depth + 1)

    y_gap = _largest_gap([(line.y0, line.y1) for line in group])
    y_threshold = max(0.9 * median_h, 8.0)
    if y_gap is not None and (y_gap[1] - y_gap[0]) >= y_threshold:
        middle = (y_gap[0] + y_gap[1]) / 2.0
        top = [line for line in group if (line.y0 + line.y1) / 2.0 < middle]
        bottom = [line for line in group if (line.y0 + line.y1) / 2.0 >= middle]
        if top and bottom:
            return _xy_cut_order(top, depth + 1) + _xy_cut_order(bottom, depth + 1)

    return sorted(group, key=lambda line: (line.y0, line.x0))


def build_blocks(lines: Sequence[OcrLine]) -> list[OcrBlock]:
    """Group OCR lines into editable paragraphs with a coarse heading style."""
    cleaned = [line for line in lines if line.text.strip()]
    if not cleaned:
        return []
    cleaned = _xy_cut_order(cleaned)
    median_h = _median_height(cleaned)

    def classify(line: OcrLine) -> str:
        text = line.text.strip()
        ratio = line.height / median_h
        if ratio >= 1.5 and len(text) <= 80:
            return "title"
        if ratio >= 1.16 and len(text) <= 80:
            return "heading"
        return "body"

    blocks: list[OcrBlock] = []
    current: OcrBlock | None = None
    prev: OcrLine | None = None

    for line in cleaned:
        style = classify(line)
        text = re.sub(r"\s+", " ", line.text).strip()
        if not text:
            continue

        if current is not None and prev is not None and style == "body" and current.style == "body":
            gap = line.y0 - prev.y1
            similar_font = abs(line.height - prev.height) <= max(4.0, 0.22 * median_h)
            similar_indent = abs(line.x0 - prev.x0) <= max(24.0, 2.0 * median_h)
            continues = (
                not _ends_sentence(prev.text)
                and not _BULLET_RE.match(text)
                and 0 <= gap <= max(8.0, 0.95 * median_h)
                and similar_font
                and similar_indent
            )
            if continues:
                current.text = _join_wrapped(current.text, text)
                prev = line
                continue

        current = OcrBlock(text=text, style=style)
        blocks.append(current)
        prev = line

    return blocks


def _wrap_text(text: str, font: "fitz.Font", size: float, max_width: float) -> list[str]:
    """Wrap text by measured glyph widths (CJK breaks anywhere, Latin at spaces)."""
    text = text.rstrip()
    if not text:
        return []
    if font.text_length(text, fontsize=size) <= max_width:
        return [text]

    result: list[str] = []
    current = ""
    for ch in text:
        if not current and ch == " ":
            continue
        if font.text_length(current + ch, fontsize=size) <= max_width:
            current += ch
            continue
        if not current:
            result.append(ch)
            current = ""
            continue
        cut = current.rfind(" ")
        if cut > max(1, len(current) // 3) and ch != " ":
            result.append(current[:cut].rstrip())
            current = current[cut + 1 :].lstrip() + ch
            while current and font.text_length(current, fontsize=size) > max_width:
                # A very long token after the last space: fall back to hard breaks.
                hard = len(current) - 1
                while hard > 1 and font.text_length(current[:hard], fontsize=size) > max_width:
                    hard -= 1
                result.append(current[:hard].rstrip())
                current = current[hard:].lstrip()
        else:
            result.append(current.rstrip())
            current = "" if ch == " " else ch
    if current.strip():
        result.append(current.rstrip())
    return result


def append_text_pages(
    out_doc: "fitz.Document",
    width: float,
    height: float,
    blocks: Sequence[OcrBlock],
    fonts: _FontSet,
) -> int:
    """Append one or more text-only pages for OCR blocks; returns page count."""
    usable_width = max(80.0, width - 2 * MARGIN_X)
    top = MARGIN_TOP
    bottom = max(top + 60.0, height - MARGIN_BOTTOM)
    created = 0
    page = None
    y = top
    page_has_content = False

    def new_page() -> "fitz.Page":
        nonlocal page, y, page_has_content, created
        page = out_doc.new_page(width=width, height=height)
        if fonts.body_file:
            page.insert_font(fontname=fonts.body_res, fontfile=fonts.body_file)
        if fonts.head_file:
            page.insert_font(fontname=fonts.head_res, fontfile=fonts.head_file)
        y = top
        page_has_content = False
        created += 1
        return page

    new_page()
    for block in blocks:
        if block.style == "title":
            size, line_factor, before, after = TITLE_SIZE, TITLE_LINE, 0.0, 8.0
            font, res, measure = fonts.head_measure, fonts.head_res, fonts.head_measure
        elif block.style == "heading":
            size, line_factor, before, after = HEADING_SIZE, HEADING_LINE, 8.0, 3.0
            font, res, measure = fonts.head_measure, fonts.head_res, fonts.head_measure
        else:
            size, line_factor, before, after = BODY_SIZE, BODY_LINE, 0.0, 4.0
            font, res, measure = fonts.body_measure, fonts.body_res, fonts.body_measure

        line_height = size * line_factor
        wrapped = _wrap_text(block.text, measure, size, usable_width * 0.995)
        if not wrapped:
            continue
        needed = before + len(wrapped) * line_height + after

        if page_has_content and y + needed > bottom:
            # Keep headings with a following body line when possible.
            if block.style == "body" or y + needed + 2 * BODY_SIZE * BODY_LINE > bottom:
                new_page()

        if block.style in ("title", "heading") and page_has_content:
            if y + before + line_height + 2 * BODY_SIZE * BODY_LINE > bottom:
                new_page()
            else:
                y += before
        elif page_has_content:
            y += before

        for line in wrapped:
            if y + line_height > bottom:
                new_page()
            page.insert_text(
                (MARGIN_X, y + size),
                line,
                fontname=res,
                fontsize=size,
                color=(0, 0, 0),
                overlay=True,
            )
            y += line_height
            page_has_content = True

        y += after

    return created


def _report(progress: ProgressCallback, current: int, total: int) -> None:
    if progress is None:
        return
    try:
        progress(current, total)
    except Exception:
        LOGGER.debug("OCR progress callback failed", exc_info=True)


def prepare_ocr_pdf(
    source: str | os.PathLike,
    work_dir: str | os.PathLike,
    password: str | None = None,
    progress: ProgressCallback = None,
) -> OcrPreparation:
    """Create a temporary PDF whose scanned pages are replaced by text pages."""
    src = Path(source)
    work = Path(work_dir)
    work.mkdir(parents=True, exist_ok=True)

    doc = fitz.open(str(src))
    try:
        if doc.needs_pass:
            if not password or not doc.authenticate(password):
                raise OcrUnavailable("PDF 已加密，无法进行 OCR。")

        scan_indices: list[int] = []
        for index in range(doc.page_count):
            if page_needs_ocr(doc.load_page(index)):
                scan_indices.append(index)

        if not scan_indices:
            return OcrPreparation()

        scan_set = set(scan_indices)
        try:
            engine = _get_engine()
        except Exception as exc:
            LOGGER.exception("OCR engine unavailable")
            return OcrPreparation(ocr_failed=len(scan_indices), scan_pages=len(scan_indices))

        fonts = _load_fonts()
        out = fitz.open()
        ocr_pages = 0
        no_text = 0
        failed = 0
        try:
            total = len(scan_indices)
            done = 0
            for index in range(doc.page_count):
                if index not in scan_set:
                    out.insert_pdf(doc, from_page=index, to_page=index)
                    continue

                page = doc.load_page(index)
                done += 1
                _report(progress, done, total)
                try:
                    lines = _recognize_page(engine, page)
                except Exception:
                    failed += 1
                    LOGGER.exception("OCR failed on page %s of %s", index + 1, src)
                    out.insert_pdf(doc, from_page=index, to_page=index)
                    continue

                blocks = build_blocks(lines)
                text_amount = sum(len(re.sub(r"\s+", "", block.text)) for block in blocks)
                # Ignore a stray page number or watermark on an otherwise
                # image-only page: replacing it with one short token would
                # throw away the picture while adding almost no editable text.
                if not blocks or text_amount < 8:
                    no_text += 1
                    LOGGER.info(
                        "OCR found too little text (%s chars) on page %s of %s; keeping original page",
                        text_amount,
                        index + 1,
                        src,
                    )
                    out.insert_pdf(doc, from_page=index, to_page=index)
                    continue

                LOGGER.info(
                    "OCR page %s/%s of %s: %s lines, %s chars, %s blocks",
                    done,
                    total,
                    src.name,
                    len(lines),
                    text_amount,
                    len(blocks),
                )
                try:
                    append_text_pages(out, page.rect.width, page.rect.height, blocks, fonts)
                except Exception:
                    failed += 1
                    LOGGER.exception("Could not build OCR text page %s of %s", index + 1, src)
                    out.insert_pdf(doc, from_page=index, to_page=index)
                    continue
                ocr_pages += 1

            if ocr_pages == 0:
                return OcrPreparation(ocr_no_text=no_text, ocr_failed=failed, scan_pages=total)

            prepared_path = work / "ocr_prepared.pdf"
            out.save(str(prepared_path), deflate=True, garbage=3)
            LOGGER.info(
                "OCR prepared %s of %s scanned pages (%s no text, %s failed)",
                ocr_pages,
                total,
                no_text,
                failed,
            )
            return OcrPreparation(
                path=prepared_path,
                ocr_pages=ocr_pages,
                ocr_no_text=no_text,
                ocr_failed=failed,
                scan_pages=total,
            )
        finally:
            try:
                out.close()
            except Exception:
                pass
    finally:
        try:
            doc.close()
        except Exception:
            pass

"""Benchmark OCR recall on a dense two-column page (development aid)."""
from __future__ import annotations

import re
import sys
import time
from pathlib import Path

import fitz
import numpy as np

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "app"))

from rapidocr import RapidOCR

FONT = r"C:\Windows\Fonts\msyh.ttc"


def build_dense_page(path: Path) -> list[str]:
    lines: list[str] = []
    src = fitz.open()
    page = src.new_page(width=595, height=842)
    page.insert_font(fontname="cjk", fontfile=FONT)
    page.insert_text((46, 58), "年度经营分析报告（密集小字测试）", fontsize=15, fontname="cjk")
    page.insert_text((46, 82), "说明：本页包含大量小字号正文与数字，用于测试 OCR 是否完整识别。", fontsize=9, fontname="cjk")
    # Each line must fit in a ~243pt column at 7.6pt (<= 30 glyphs incl. numbering).
    body = [
        "本季度公司收入保持稳定增长，重点区域表现良好。",
        "华东区域同比增长百分之十八，华南增长百分之十二。",
        "客户续约率达到百分之九十一，新增企业客户三百家。",
        "产品研发完成十二个版本迭代，修复问题四百余项。",
        "供应链优化采购流程，库存周转天数降至三十三天。",
        "客服中心上线智能工单系统，首次响应缩短至八分钟。",
        "财务部门加强预算管理，销售费用率同比下降一点二。",
        "下季度重点推进渠道下沉、产品升级与组织效能提升。",
    ]
    # Left column
    y = 108
    for i in range(23):
        text = f"{i + 1}. {body[i % len(body)]}"
        page.insert_text((42, y), text, fontsize=7.6, fontname="cjk")
        lines.append(text)
        y += 15.5
    # Right column
    y = 108
    for i in range(23):
        text = f"{i + 1}. {body[(i + 3) % len(body)]}"
        page.insert_text((310, y), text, fontsize=7.6, fontname="cjk")
        lines.append(text)
        y += 15.5
    # Bottom table-like small text
    y = 510
    for i in range(15):
        text = f"区域 {i + 1:02d}  收入 {1000 + i * 137} 万元  同比 {5 + i % 9}.{i % 10}%  完成率 {90 + i % 10}%"
        page.insert_text((46, y), text, fontsize=7.2, fontname="cjk")
        lines.append(text)
        y += 13.5
    page.insert_text((46, 760), "备注：以上数据为内部测算，最终以审计结果为准。", fontsize=7.2, fontname="cjk")
    lines.append("备注：以上数据为内部测算，最终以审计结果为准。")
    pdf_bytes = src.tobytes()
    src.close()
    img_doc = fitz.open("pdf", pdf_bytes)
    pix = img_doc.load_page(0).get_pixmap(dpi=160, colorspace=fitz.csRGB, alpha=False)
    img_doc.close()
    out = fitz.open()
    p = out.new_page(width=595, height=842)
    p.insert_image(p.rect, stream=pix.tobytes("png"))
    out.save(path, deflate=True)
    out.close()
    return lines


def norm(text: str) -> str:
    return re.sub(r"[\s，。、；：,.!?！？%（）()\-—]", "", text)


def recall(truth: list[str], ocr_text: str, mode: str) -> None:
    t = "".join(norm(x) for x in truth)
    o = norm(ocr_text)
    import difflib

    sm = difflib.SequenceMatcher(None, t, o, autojunk=False)
    matched = sum(block.size for block in sm.get_matching_blocks())
    print(f"{mode}: order-aware char recall {matched}/{len(t)} = {matched / len(t):.3%}, ocr_chars={len(o)}")
    missing_lines = []
    for line in truth:
        ln = norm(line)
        # Compare a 20-char prefix against the joined OCR (order-independent).
        if ln and ln[:20] not in o:
            missing_lines.append(line)
    present = len(truth) - len(missing_lines)
    print(f"  line coverage (order-independent): {present}/{len(truth)} = {present / len(truth):.1%}")
    for line in missing_lines[:6]:
        print("   -", line[:60])


def run_mode(src: Path, label: str, params: dict, dpi: int, tile: bool = False, score: float = 0.3, box: float = 0.35):
    engine = RapidOCR(params={"Global.log_level": "warning", **params})
    doc = fitz.open(src)
    page = doc.load_page(0)
    text_parts = []
    t0 = time.perf_counter()
    if not tile:
        pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
        rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
        bgr = rgb[:, :, ::-1].copy()
        res = engine(bgr, text_score=score, box_thresh=box, unclip_ratio=1.8)
        text_parts.extend(res.txts or ())
    else:
        # 2 columns x 3 rows overlapping tiles
        W, H = page.rect.width, page.rect.height
        cols, rows = 2, 3
        for r in range(rows):
            for c in range(cols):
                x0 = max(0, W * (c / cols) - 26)
                x1 = min(W, W * ((c + 1) / cols) + 26)
                y0 = max(0, H * (r / rows) - 34)
                y1 = min(H, H * ((r + 1) / rows) + 34)
                clip = fitz.Rect(x0, y0, x1, y1)
                pix = page.get_pixmap(clip=clip, dpi=dpi, colorspace=fitz.csRGB, alpha=False)
                rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, 3)
                bgr = rgb[:, :, ::-1].copy()
                res = engine(bgr, text_score=score, box_thresh=box, unclip_ratio=1.8)
                text_parts.extend(res.txts or ())
    dt = time.perf_counter() - t0
    doc.close()
    recall(TRUTH, "\n".join(text_parts), f"{label} ({dt:.1f}s)")


ROOT = Path(__file__).resolve().parent
SRC = ROOT / "dense_test.pdf"
TRUTH = build_dense_page(SRC)


def run_pipeline_mode(src: Path) -> None:
    from ocr import _get_engine, _recognize_page, build_blocks

    engine = _get_engine()
    doc = fitz.open(src)
    page = doc.load_page(0)
    t0 = time.perf_counter()
    lines = _recognize_page(engine, page)
    blocks = build_blocks(lines)
    doc.close()
    dt = time.perf_counter() - t0
    text = "\n".join(block.text for block in blocks)
    recall(TRUTH, text, f"final engine + XY-cut order ({dt:.1f}s)")


if __name__ == "__main__":
    print("truth lines", len(TRUTH), "chars", len(norm("".join(TRUTH))))
    # Only the final pipeline is timed now; uncomment the others for A/B tests.
    run_pipeline_mode(SRC)

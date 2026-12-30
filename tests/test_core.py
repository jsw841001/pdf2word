"""Core conversion regression tests (run with the build virtualenv)."""
from __future__ import annotations

import logging
import os
import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "app"))

from core import (  # noqa: E402
    PdfError,
    PdfPasswordError,
    convert_pdf,
    inspect_pdf,
    unique_output_path,
)
from ocr import OcrLine, _xy_cut_order  # noqa: E402

SAMPLES = ROOT / "tests" / "samples"
OUT = ROOT / "tests" / "out"


def reset_out() -> Path:
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir(parents=True)
    return OUT


def main() -> int:
    logging.basicConfig(level=logging.INFO, format="[%(levelname)s] %(name)s: %(message)s")
    out = reset_out()
    temp_dir = out / "tmp"
    temp_dir.mkdir()
    os.environ["TEMP"] = str(temp_dir)
    os.environ["TMP"] = str(temp_dir)

    report = SAMPLES / "sample_report.pdf"
    scrambled = SAMPLES / "sample_scanned.pdf"
    scanned_cn = SAMPLES / "sample_scanned_cn.pdf"
    mixed = SAMPLES / "sample_mixed.pdf"
    seal = SAMPLES / "sample_seal.pdf"
    sparse = SAMPLES / "sample_scan_sparse.pdf"
    encrypted = SAMPLES / "sample_encrypted.pdf"
    corrupt = SAMPLES / "sample_corrupt.pdf"
    for path in (report, scrambled, scanned_cn, mixed, seal, sparse, encrypted, corrupt):
        assert path.exists(), f"missing fixture: {path}"

    # 0. Reading-order unit check: header, left column, right column, footer.
    ordered = _xy_cut_order(
        [
            OcrLine("右1", 320, 100, 520, 130),
            OcrLine("左2", 50, 150, 250, 180),
            OcrLine("页脚", 50, 300, 500, 330),
            OcrLine("左1", 50, 100, 250, 130),
            OcrLine("标题", 50, 10, 500, 40),
            OcrLine("右2", 320, 150, 520, 180),
        ]
    )
    assert [line.text for line in ordered] == ["标题", "左1", "左2", "右1", "右2", "页脚"], [l.text for l in ordered]
    print("OK XY-cut column reading order")

    # 1. Inspect a normal mixed Chinese/English PDF
    info = inspect_pdf(report)
    assert info.pages == 3, info
    assert not info.encrypted and info.authenticated
    assert not info.scan_likely, info

    # 2. Convert and verify the generated DOCX opens and contains expected text
    started = time.perf_counter()
    result = convert_pdf(report, out)
    elapsed = time.perf_counter() - started
    assert result.output.exists() and result.output.suffix == ".docx"
    assert result.output.parent == out
    assert result.pages == 3 and not result.scan_likely
    from docx import Document

    doc = Document(result.output)
    all_text = "\n".join(p.text for p in doc.paragraphs)
    assert "2026 年度产品运营总结报告" in all_text
    assert "Quarterly Highlights" in all_text
    assert "三、附件与说明" in all_text
    assert len(doc.tables) >= 1
    table_text = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
    assert "用户增长" in table_text and "108%" in table_text
    print(f"OK report -> {result.output.name} ({result.output.stat().st_size} bytes, {elapsed:.2f}s)")

    # 3. Existing outputs are never overwritten
    second = convert_pdf(report, out)
    assert second.output.name == "sample_report (1).docx", second.output
    third = convert_pdf(report, out)
    assert third.output.name == "sample_report (2).docx", third.output
    assert result.output.exists() and second.output.exists()
    print("OK unique output naming")

    # 4. Encrypted PDF: missing and wrong password fail cleanly, correct works
    enc_info = inspect_pdf(encrypted)
    assert enc_info.encrypted and not enc_info.authenticated
    for bad in (None, "wrong-password"):
        try:
            convert_pdf(encrypted, out, password=bad)
        except PdfPasswordError as exc:
            print(f"OK encrypted rejected ({bad!r}): {exc}")
        else:
            raise AssertionError("encrypted PDF converted with a missing/wrong password")
    enc_result = convert_pdf(encrypted, out, password="test1234")
    enc_doc = Document(enc_result.output)
    assert "加密 PDF 测试文档" in "\n".join(p.text for p in enc_doc.paragraphs)
    print(f"OK encrypted -> {enc_result.output.name}")

    # 5. Corrupt PDF reports a user-facing error
    try:
        inspect_pdf(corrupt)
    except PdfError as exc:
        print(f"OK corrupt rejected: {exc}")
    else:
        raise AssertionError("corrupt PDF was accepted")

    # 6. English scanned PDF: OCR turns the page image into editable text
    scan_info = inspect_pdf(scrambled)
    assert scan_info.scan_likely, scan_info
    scan_result = convert_pdf(scrambled, out)
    assert scan_result.scan_likely
    assert scan_result.ocr_pages == 1 and scan_result.ocr_failed == 0, scan_result
    scan_doc = Document(scan_result.output)
    scan_text = "\n".join(p.text for p in scan_doc.paragraphs)
    assert "image-only scan fixture" in scan_text
    assert "no text layer" in scan_text
    assert len(scan_doc.inline_shapes) == 0, "OCR page should not remain a page image"
    print(f"OK scanned EN -> {scan_result.output.name}, OCR={scan_result.ocr_pages}, images={len(scan_doc.inline_shapes)}")

    # 7. Chinese scanned PDF: two OCR pages, progress callbacks, and real editing
    cn_info = inspect_pdf(scanned_cn)
    assert cn_info.scan_likely, cn_info
    events: list[tuple] = []
    cn_result = convert_pdf(scanned_cn, out, progress=lambda stage, *details: events.append((stage, details)))
    assert cn_result.ocr_pages == 2 and cn_result.ocr_no_text == 0 and cn_result.ocr_failed == 0, cn_result
    ocr_events = [event for event in events if event[0] == "ocr"]
    assert ocr_events == [("ocr", (1, 2)), ("ocr", (2, 2))], ocr_events
    cn_doc = Document(cn_result.output)
    cn_text = "\n".join(p.text for p in cn_doc.paragraphs)
    for expected in ("扫描版合作协议", "星海科技有限公司", "明远设计工作室", "第一条", "第二条", "86,000", "补充条款与签署页"):
        assert expected in cn_text, f"missing OCR text: {expected}"
    assert len(cn_doc.inline_shapes) == 0, "Chinese OCR page should be text, not an image"

    # Edit an OCR-derived paragraph the same way Word would, save and reopen.
    editable = next(p for p in cn_doc.paragraphs if "扫描版合作协议" in p.text)
    editable_text = editable.text + "【编辑测试】"
    editable.clear()
    editable.add_run(editable_text)
    edited_path = out / "edited_ocr.docx"
    cn_doc.save(edited_path)
    reopened = Document(edited_path)
    assert "【编辑测试】" in "\n".join(p.text for p in reopened.paragraphs)
    print(f"OK scanned CN -> {cn_result.output.name}, OCR=2 pages, text is editable")

    # 8. Mixed PDF: digital page layout/table is kept, scanned page becomes text
    mixed_info = inspect_pdf(mixed)
    assert mixed_info.scan_likely, mixed_info
    mixed_result = convert_pdf(mixed, out)
    assert mixed_result.ocr_pages == 1 and mixed_result.ocr_failed == 0, mixed_result
    mixed_doc = Document(mixed_result.output)
    mixed_text = "\n".join(p.text for p in mixed_doc.paragraphs)
    assert "混合文档" in mixed_text and "电子文字" in mixed_text
    assert "星海科技有限公司" in mixed_text
    assert len(mixed_doc.tables) >= 1
    mixed_table = "\n".join(cell.text for table in mixed_doc.tables for row in table.rows for cell in row.cells)
    assert "电子文字提取" in mixed_table and "扫描文字 OCR" in mixed_table
    print(f"OK mixed -> {mixed_result.output.name}, OCR={mixed_result.ocr_pages}, table kept")

    # 9. Red seal over body/date must be removed before OCR: keep date, drop stamp text.
    seal_result = convert_pdf(seal, out)
    assert seal_result.ocr_pages == 1 and seal_result.ocr_failed == 0, seal_result
    seal_doc = Document(seal_result.output)
    seal_text = "\n".join(p.text for p in seal_doc.paragraphs)
    assert "由车辆所有人承担全部责任" in seal_text
    assert "2025年6月27日" in seal_text, seal_text
    assert "印章测试" not in seal_text and "998877" not in seal_text, seal_text
    print(f"OK red seal removed -> {seal_result.output.name}, date kept")

    # 10. An image-only page with just a page number must keep its image.
    sparse_info = inspect_pdf(sparse)
    assert sparse_info.scan_likely, sparse_info
    sparse_result = convert_pdf(sparse, out)
    assert sparse_result.ocr_pages == 0 and sparse_result.ocr_no_text == 1, sparse_result
    sparse_doc = Document(sparse_result.output)
    assert len(sparse_doc.inline_shapes) >= 1, "sparse scan page was lost"
    print(f"OK sparse scan -> {sparse_result.output.name}, image kept, no_text={sparse_result.ocr_no_text}")

    # 11. Missing output dir is created automatically
    nested = out / "new" / "nested"
    nested_result = convert_pdf(report, nested)
    assert nested_result.output.exists()
    print("OK output directory auto-creation")

    # 12. No temporary files remain
    leftovers = list(out.rglob("*.tmp.docx"))
    assert not leftovers, leftovers
    assert unique_output_path(report, out).name == "sample_report (3).docx"
    assert not list(temp_dir.glob("pdf2word_ocr_*")), list(temp_dir.iterdir())
    print("OK no temporary leftovers")

    print("ALL CORE TESTS PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

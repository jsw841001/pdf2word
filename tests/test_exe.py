"""End-to-end tests of the frozen single-file executable (run with venv Python)."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EXE = ROOT / "dist" / "PDF2Word.exe"
SAMPLES = ROOT / "tests" / "samples"
OUT = ROOT / "tests" / "exe_out"
TEMP = ROOT / "tests" / "tmp_exe"


def reset() -> None:
    for path in (OUT, TEMP):
        if path.exists():
            shutil.rmtree(path)
        path.mkdir(parents=True)


def run(args: list[str], timeout: int = 120):
    env = os.environ.copy()
    env["TEMP"] = str(TEMP)
    env["TMP"] = str(TEMP)
    env["PYTHONIOENCODING"] = "utf-8"
    # Prove OCR uses the bundled models: any accidental download would fail.
    env["HTTP_PROXY"] = "http://127.0.0.1:9"
    env["HTTPS_PROXY"] = "http://127.0.0.1:9"
    env["ALL_PROXY"] = "http://127.0.0.1:9"
    started = time.perf_counter()
    proc = subprocess.run(
        [str(EXE), *args],
        cwd=str(ROOT),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )
    return proc, time.perf_counter() - started


def main() -> int:
    assert EXE.exists(), EXE
    reset()
    report = SAMPLES / "sample_report.pdf"
    scanned = SAMPLES / "sample_scanned.pdf"
    scanned_cn = SAMPLES / "sample_scanned_cn.pdf"
    mixed = SAMPLES / "sample_mixed.pdf"
    seal = SAMPLES / "sample_seal.pdf"
    sparse = SAMPLES / "sample_scan_sparse.pdf"
    encrypted = SAMPLES / "sample_encrypted.pdf"
    corrupt = SAMPLES / "sample_corrupt.pdf"

    proc, elapsed = run(["--version"])
    assert proc.returncode == 0, (proc.returncode, proc.stdout, proc.stderr)
    assert "PDF2Word 1.2.0" in proc.stdout, proc.stdout
    print(f"OK --version (exit 0, {elapsed:.2f}s)")

    # Normal batch + scanned PDF (OCR inside the frozen EXE)
    proc, elapsed = run(["--convert", str(report), str(scanned), "--outdir", str(OUT)], timeout=240)
    assert proc.returncode == 0, (proc.returncode, proc.stdout, proc.stderr)
    assert (OUT / "sample_report.docx").exists(), list(OUT.iterdir())
    assert (OUT / "sample_scanned.docx").exists(), list(OUT.iterdir())
    from docx import Document

    doc = Document(OUT / "sample_report.docx")
    text = "\n".join(p.text for p in doc.paragraphs)
    assert "2026 年度产品运营总结报告" in text
    assert "Quarterly Highlights" in text
    assert len(doc.tables) >= 1
    scan_doc = Document(OUT / "sample_scanned.docx")
    scan_text = "\n".join(p.text for p in scan_doc.paragraphs)
    assert "image-only scan fixture" in scan_text
    assert "no text layer" in scan_text
    assert len(scan_doc.inline_shapes) == 0, "scanned page should be editable text"
    print(f"OK batch + scanned OCR in frozen EXE ({elapsed:.2f}s)")
    print("   stdout:", proc.stdout.strip().replace("\n", " | "))

    # Chinese scans and a mixed digital+scan PDF must yield editable Word text.
    proc, elapsed = run(
        ["--convert", str(scanned_cn), str(mixed), str(seal), str(sparse), "--outdir", str(OUT)],
        timeout=240,
    )
    assert proc.returncode == 0, (proc.returncode, proc.stdout, proc.stderr)
    cn_doc = Document(OUT / "sample_scanned_cn.docx")
    cn_text = "\n".join(p.text for p in cn_doc.paragraphs)
    for expected in ("扫描版合作协议", "星海科技有限公司", "第一条", "86,000", "补充条款与签署页"):
        assert expected in cn_text, f"missing OCR text in frozen EXE output: {expected}"
    assert len(cn_doc.inline_shapes) == 0
    mixed_doc = Document(OUT / "sample_mixed.docx")
    mixed_text = "\n".join(p.text for p in mixed_doc.paragraphs)
    assert "混合文档" in mixed_text and "星海科技有限公司" in mixed_text
    assert len(mixed_doc.tables) >= 1
    seal_doc = Document(OUT / "sample_seal.docx")
    seal_text = "\n".join(p.text for p in seal_doc.paragraphs)
    assert "由车辆所有人承担全部责任" in seal_text
    assert "2025年6月27日" in seal_text, seal_text
    assert "印章测试" not in seal_text and "998877" not in seal_text, seal_text
    sparse_doc = Document(OUT / "sample_scan_sparse.docx")
    assert len(sparse_doc.inline_shapes) >= 1, "sparse scan page image was lost in frozen EXE"
    editable = next(p for p in cn_doc.paragraphs if "扫描版合作协议" in p.text)
    editable.clear()
    editable.add_run("扫描版合作协议【EXE 编辑验证】")
    edited_path = OUT / "edited_in_exe.docx"
    cn_doc.save(edited_path)
    assert "【EXE 编辑验证】" in "\n".join(p.text for p in Document(edited_path).paragraphs)
    print(f"OK Chinese scan OCR + mixed document + editing in frozen EXE ({elapsed:.2f}s)")

    # Never overwrite
    proc, elapsed = run(["--convert", str(report), "--outdir", str(OUT)])
    assert proc.returncode == 0, (proc.returncode, proc.stderr)
    assert (OUT / "sample_report (1).docx").exists()
    print("OK no-overwrite naming in frozen EXE")

    # Corrupt PDF: clean failure and no half-written output
    proc, elapsed = run(["--convert", str(corrupt), "--outdir", str(OUT)])
    assert proc.returncode == 1, (proc.returncode, proc.stdout, proc.stderr)
    assert not (OUT / "sample_corrupt.docx").exists()
    assert not list(OUT.glob("*.tmp.docx"))
    print("OK corrupt PDF rejected in frozen EXE")

    # Encrypted PDF with wrong and correct password
    proc, _ = run(["--convert", str(encrypted), "--outdir", str(OUT), "--password", "wrong"])
    assert proc.returncode == 1, (proc.returncode, proc.stdout, proc.stderr)
    proc, _ = run(["--convert", str(encrypted), "--outdir", str(OUT), "--password", "test1234"])
    assert proc.returncode == 0, (proc.returncode, proc.stdout, proc.stderr)
    enc_doc = Document(OUT / "sample_encrypted.docx")
    assert "加密 PDF 测试文档" in "\n".join(p.text for p in enc_doc.paragraphs)
    print("OK encrypted PDF handling in frozen EXE")

    log = TEMP / "PDF2Word" / "logs" / "app.log"
    assert log.exists() and log.stat().st_size > 0, log
    log_text = log.read_text(encoding="utf-8", errors="replace")
    assert "CLI finished" in log_text
    print(f"OK log written ({log}, {log.stat().st_size} bytes)")

    leftovers = list(TEMP.glob("_MEI*"))
    assert not leftovers, f"onefile temp dirs not cleaned: {leftovers}"
    assert not list(TEMP.glob("pdf2word_ocr_*")), "OCR work directories not cleaned"
    print("OK onefile and OCR temp cleanup")
    print("ALL EXE TESTS PASSED")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except subprocess.TimeoutExpired as exc:
        print(f"TIMEOUT running EXE: {exc}", file=sys.stderr)
        raise SystemExit(3)

"""Headless-ish GUI workflow test: add files, inspect, convert, handle failures."""
from __future__ import annotations

import logging
import os
import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "app"))

from tkinterdnd2 import TkinterDnD  # noqa: E402

from gui import Pdf2WordApp  # noqa: E402

SAMPLES = ROOT / "tests" / "samples"
OUT = ROOT / "tests" / "gui_out"


def pump(root, condition, timeout: float = 30.0, interval: float = 0.03) -> None:
    deadline = time.perf_counter() + timeout
    while time.perf_counter() < deadline:
        root.update()
        if condition():
            return
        time.sleep(interval)
    root.update()
    raise AssertionError("timed out waiting for GUI condition")


def reset_out() -> None:
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir(parents=True)


def main() -> int:
    logging.basicConfig(level=logging.INFO, format="[%(levelname)s] %(name)s: %(message)s")
    reset_out()
    temp_dir = OUT / "tmp"
    temp_dir.mkdir()
    os.environ["TEMP"] = str(temp_dir)
    os.environ["TMP"] = str(temp_dir)
    root = TkinterDnD.Tk()
    root.withdraw()
    app = Pdf2WordApp(root, dnd_enabled=True)

    # Invalid file must be flagged, not silently converted.
    app.add_paths([
        str(SAMPLES / "sample_report.pdf"),
        str(SAMPLES / "sample_scanned.pdf"),
        str(SAMPLES / "sample_corrupt.pdf"),
    ])
    pump(root, lambda: app.checking == 0 and len(app.items) == 3, timeout=15)
    states = {item.name: item.state for item in app.items.values()}
    print("states after inspect:", states)
    assert states["sample_report.pdf"] == "ready"
    assert states["sample_scanned.pdf"] == "ready"
    assert states["sample_corrupt.pdf"] == "invalid"
    assert app.tree.item(
        next(i.iid for i in app.items.values() if i.name == "sample_scanned.pdf"), "values"
    )[2].endswith("扫描件 OCR")

    # Convert valid files to a custom folder; scanned page must be OCRed.
    app.custom_dir = OUT
    app.output_mode.set("custom")
    app.start_conversion()
    pump(root, lambda: not app.running and app._run_success + app._run_failed >= 2, timeout=60)
    done = {item.name: item for item in app.items.values()}
    assert done["sample_report.pdf"].state == "done", done["sample_report.pdf"]
    assert done["sample_scanned.pdf"].state == "done", done["sample_scanned.pdf"]
    assert done["sample_corrupt.pdf"].state == "invalid"
    assert done["sample_report.pdf"].output and done["sample_report.pdf"].output.exists()
    assert done["sample_scanned.pdf"].output and done["sample_scanned.pdf"].output.exists()
    assert done["sample_report.pdf"].output.parent == OUT
    assert done["sample_report.pdf"].output.name == "sample_report.docx"
    assert done["sample_scanned.pdf"].output.name == "sample_scanned.docx"
    assert str(app.open_btn["state"]) == "normal"
    assert "1 页已 OCR" in app.status_var.get(), app.status_var.get()
    assert app.progress_var.get() == 100.0
    assert app._run_ocr_pages == 1 and app._run_ocr_missed == 0
    assert app.tree.item(done["sample_scanned.pdf"].iid, "values")[2] == "完成 · OCR可编辑"
    from docx import Document

    scan_doc = Document(done["sample_scanned.pdf"].output)
    scan_text = "\n".join(p.text for p in scan_doc.paragraphs)
    assert "image-only scan fixture" in scan_text and len(scan_doc.inline_shapes) == 0
    print("OK batch conversion with OCR:", app.status_var.get())

    # Encrypted file: correct password unlocks and converts.
    app.add_paths([str(SAMPLES / "sample_encrypted.pdf")])
    pump(root, lambda: app.checking == 0 and len(app.items) == 4, timeout=15)
    enc_item = next(i for i in app.items.values() if i.name == "sample_encrypted.pdf")
    assert enc_item.state == "encrypted"
    app._prompt_password = lambda item: "test1234"  # type: ignore[method-assign]
    app.start_conversion()
    pump(root, lambda: not app.running and enc_item.state == "done", timeout=30)
    assert enc_item.output and enc_item.output.exists()
    assert "成功 1 个" in app.status_var.get(), app.status_var.get()
    print("OK encrypted GUI conversion:", app.status_var.get())

    # Second conversion must not overwrite previous output.
    app.clear_all()
    assert len(app.items) == 0 and app.last_output_dir is None
    assert str(app.start_btn["state"]) == "disabled"
    app.add_paths([str(SAMPLES / "sample_report.pdf")])
    pump(root, lambda: app.checking == 0 and len(app.items) == 1, timeout=15)
    fresh = list(app.items.values())[0]
    app.start_conversion()
    pump(root, lambda: not app.running and fresh.state == "done", timeout=30)
    assert fresh.output and fresh.output.name == "sample_report (1).docx", fresh.output
    print("OK duplicate output protected:", fresh.output.name)

    # Clear and close.
    app.clear_all()
    assert len(app.items) == 0 and app.last_output_dir is None
    root.destroy()
    print("ALL GUI TESTS PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

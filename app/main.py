"""Entry point for PDF2Word (GUI and hidden batch CLI)."""
from __future__ import annotations

import argparse
import ctypes
import logging
import logging.handlers
import os
import sys
import traceback
from multiprocessing import freeze_support
from pathlib import Path

APP_NAME = "PDF 转 Word"
APP_VERSION = "1.2.0"

LOGGER = logging.getLogger("pdf2word")


def _data_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA")
    if base:
        return Path(base) / "PDF2Word"
    return Path.home() / ".pdf2word"


def setup_logging() -> Path | None:
    """Configure file logging before importing pdf2docx.

    pdf2docx calls logging.basicConfig() at import time. Installing our root
    handler first makes that call a no-op, which is important in a windowed
    executable where sys.stderr is not a real console.
    """
    log_path: Path | None = None
    formatter = logging.Formatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")

    root_logger = logging.getLogger()
    root_logger.setLevel(logging.INFO)
    for handler in list(root_logger.handlers):
        root_logger.removeHandler(handler)

    candidates = [
        _data_dir() / "logs",
        Path(os.environ.get("TEMP", str(Path.home()))) / "PDF2Word" / "logs",
        Path.cwd() / "PDF2Word-logs",
    ]
    for candidate in candidates:
        try:
            candidate.mkdir(parents=True, exist_ok=True)
            probe = candidate / "app.log"
            handler = logging.handlers.RotatingFileHandler(
                probe, maxBytes=1_000_000, backupCount=2, encoding="utf-8"
            )
            log_path = probe
            break
        except Exception:
            continue
    else:
        handler = logging.NullHandler()

    handler.setFormatter(formatter)
    root_logger.addHandler(handler)
    logging.getLogger("pdf2docx").setLevel(logging.INFO)
    logging.getLogger("fitz").setLevel(logging.WARNING)
    return log_path


def _enable_windows_dpi() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def _set_app_user_model_id() -> None:
    if sys.platform != "win32":
        return
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("PDF2Word.Local.1")
    except Exception:
        pass


def _native_message(text: str, title: str, error: bool = True) -> None:
    if sys.platform == "win32":
        try:
            flags = 0x10 if error else 0x40
            ctypes.windll.user32.MessageBoxW(0, str(text), str(title), flags)
            return
        except Exception:
            pass
    stream = sys.stderr or sys.stdout
    if stream is not None:
        try:
            print(f"{title}: {text}", file=stream)
        except Exception:
            pass


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="PDF2Word", add_help=False)
    parser.add_argument("paths", nargs="*", help="PDF files (or folders) to preload in the GUI")
    parser.add_argument("--convert", nargs="+", default=None, help="Hidden batch mode: PDF files to convert")
    parser.add_argument("--outdir", default=None, help="Output folder for --convert (default: each PDF's folder)")
    parser.add_argument("--password", default=None, help="Password for an encrypted PDF in --convert mode")
    parser.add_argument("--version", action="store_true")
    return parser


def _run_cli(args: argparse.Namespace) -> int:
    from core import convert_pdf, friendly_exception

    out_dir_arg = Path(args.outdir).expanduser().resolve() if args.outdir else None
    succeeded = 0
    failed = 0

    for raw in args.convert:
        source = Path(raw).expanduser()
        target_dir = out_dir_arg if out_dir_arg is not None else source.resolve().parent
        try:
            result = convert_pdf(source, target_dir, password=args.password)
        except Exception as exc:
            failed += 1
            LOGGER.error("CLI conversion failed for %s: %s", source, exc, exc_info=True)
            stream = sys.stderr
            if stream is not None:
                try:
                    print(f"FAILED: {raw}: {friendly_exception(exc)}", file=stream)
                except Exception:
                    pass
        else:
            succeeded += 1
            LOGGER.info("CLI converted %s -> %s", source, result.output)
            stream = sys.stdout
            if stream is not None:
                try:
                    print(f"OK: {raw} -> {result.output}")
                except Exception:
                    pass

    LOGGER.info("CLI finished: success=%s failed=%s", succeeded, failed)
    return 0 if failed == 0 else 1


def main(argv: list[str] | None = None) -> int:
    freeze_support()
    argv = list(sys.argv[1:] if argv is None else argv)
    log_path = setup_logging()
    LOGGER.info("PDF2Word %s starting (frozen=%s, argv=%s)", APP_VERSION, getattr(sys, "frozen", False), argv)

    try:
        args = _build_parser().parse_args(argv)
    except SystemExit:
        # argparse writes to stderr which may be absent in a windowed exe.
        return 2

    if args.version:
        LOGGER.info("Version %s", APP_VERSION)
        stream = sys.stdout
        if stream is not None:
            try:
                print(f"PDF2Word {APP_VERSION}")
            except Exception:
                pass
        return 0

    if args.convert:
        return _run_cli(args)

    # GUI mode
    _set_app_user_model_id()
    _enable_windows_dpi()
    preload = [path for path in args.paths if path and not path.startswith("--")]
    try:
        from gui import run_gui

        return run_gui(preload)
    except Exception as exc:
        LOGGER.exception("Fatal GUI error")
        _native_message(
            f"程序启动失败：\n{exc}\n\n日志位置：{log_path or '不可用'}",
            APP_NAME,
        )
        return 1


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except SystemExit:
        raise
    except Exception:
        traceback.print_exc()
        _native_message(f"程序发生未处理的错误。\n\n{traceback.format_exc(limit=3)}", APP_NAME)
        raise SystemExit(1)

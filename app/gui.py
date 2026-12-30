"""Tkinter desktop UI for PDF2Word."""
from __future__ import annotations

import logging
import os
import queue
import subprocess
import sys
import threading
from dataclasses import dataclass, field
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, font as tkfont, messagebox, simpledialog, ttk

from core import (
    ConvertResult,
    PdfError,
    PdfInfo,
    PdfPasswordError,
    convert_pdf,
    friendly_exception,
    inspect_pdf,
)

LOGGER = logging.getLogger("pdf2word")

# Palette
BG = "#F3F6FB"
CARD = "#FFFFFF"
BORDER = "#E2E8F0"
PRIMARY = "#2563EB"
PRIMARY_DARK = "#1D4ED8"
PRIMARY_SOFT = "#EFF6FF"
PRIMARY_DISABLED = "#93C5FD"
TEXT = "#0F172A"
MUTED = "#64748B"
SUCCESS = "#15803D"
DANGER = "#DC2626"
WARN = "#B45309"

APP_TITLE = "PDF 转 Word"
APP_VERSION = "1.2.0"


def resource_path(relative: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative


def ellipsize_middle(text: str, limit: int = 40) -> str:
    if len(text) <= limit:
        return text
    head = max(8, (limit - 3) // 2)
    tail = max(8, limit - 3 - head)
    return f"{text[:head]}…{text[-tail:]}"


@dataclass
class Item:
    iid: str
    path: Path
    name: str
    state: str = "checking"  # checking | ready | encrypted | invalid | converting | done | failed
    info: PdfInfo | None = None
    output: Path | None = None
    error: str = ""


class Pdf2WordApp:
    def __init__(self, root: tk.Tk, dnd_enabled: bool = False, initial_paths: list[str] | None = None):
        self.root = root
        self.dnd_enabled = dnd_enabled
        self.items: dict[str, Item] = {}
        self.path_to_iid: dict[str, str] = {}
        self.queue: "queue.Queue[tuple]" = queue.Queue()
        self.checking = 0
        self.running = False
        self.cancel_event = threading.Event()
        self._next_iid = 0
        self._active_pos = 0
        self._active_total = 0
        self._run_success = 0
        self._run_failed = 0
        self._run_ocr_pages = 0
        self._run_ocr_missed = 0
        self.last_output_dir: Path | None = None
        self.custom_dir: Path | None = None

        families = set(tkfont.families(root))
        self.font_family = next(
            (name for name in ("Microsoft YaHei UI", "Microsoft YaHei", "Segoe UI", "Arial") if name in families),
            "TkDefaultFont",
        )

        self.status_var = tk.StringVar(value="准备就绪，点击上方区域添加 PDF。")
        self.progress_var = tk.DoubleVar(value=0.0)
        self.count_var = tk.StringVar(value="文件列表")
        self.output_mode = tk.StringVar(value="same")
        self.custom_path_var = tk.StringVar(value="未选择")

        self._icon_header: tk.PhotoImage | None = None
        self._icon_window: tk.PhotoImage | None = None

        self._setup_window()
        self._configure_style()
        self._build_header()
        self._build_drop_card()
        self._build_list_card()
        self._build_options()
        self._build_footer()
        self._bind_shortcuts()

        if dnd_enabled:
            self._register_dnd()

        self.root.report_callback_exception = self._report_callback_exception
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._update_count()
        self._update_controls()

        if initial_paths:
            self.root.after(180, lambda: self.add_paths(initial_paths))
        self.root.after(80, self._poll_queue)

    # ------------------------------------------------------------------ window
    def _setup_window(self) -> None:
        self.root.title(APP_TITLE)
        self.root.configure(bg=BG)
        width, height = 780, 660
        try:
            screen_w = self.root.winfo_screenwidth()
            screen_h = self.root.winfo_screenheight()
            width = min(width, max(680, screen_w - 80))
            height = min(height, max(540, screen_h - 80))
            x = max(0, (screen_w - width) // 2)
            y = max(0, (screen_h - height) // 2 - 20)
            self.root.geometry(f"{width}x{height}+{x}+{y}")
        except Exception:
            self.root.geometry(f"{width}x{height}")
        self.root.minsize(680, 540)

        try:
            ico = resource_path("assets/icon.ico")
            if ico.exists():
                self.root.iconbitmap(default=str(ico))
        except Exception:
            LOGGER.debug("iconbitmap failed", exc_info=True)
        try:
            png = resource_path("assets/icon_64.png")
            if png.exists():
                self._icon_window = tk.PhotoImage(file=str(png))
                self.root.iconphoto(True, self._icon_window)
        except Exception:
            LOGGER.debug("iconphoto failed", exc_info=True)

    def _configure_style(self) -> None:
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(
            "Treeview",
            background=CARD,
            fieldbackground=CARD,
            foreground=TEXT,
            rowheight=34,
            font=(self.font_family, 10),
            borderwidth=0,
            relief="flat",
        )
        style.map(
            "Treeview",
            background=[("selected", "#DBEAFE")],
            foreground=[("selected", TEXT)],
        )
        try:
            style.layout("Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        except tk.TclError:
            pass
        style.configure(
            "Treeview.Heading",
            background="#F8FAFC",
            foreground=MUTED,
            font=(self.font_family, 9, "bold"),
            relief="flat",
            borderwidth=0,
            padding=(8, 8),
        )
        style.map("Treeview.Heading", background=[("active", "#F1F5F9")])

        style.configure(
            "Pdf.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=PRIMARY,
            bordercolor="#E2E8F0",
            lightcolor=PRIMARY,
            darkcolor=PRIMARY,
            thickness=8,
        )
        style.configure(
            "Pdf.TRadiobutton",
            background=BG,
            foreground=TEXT,
            font=(self.font_family, 9),
            focuscolor=BG,
        )
        style.map("Pdf.TRadiobutton", background=[("active", BG)])
        style.configure(
            "Vertical.TScrollbar",
            background="#CBD5E1",
            troughcolor=CARD,
            bordercolor=CARD,
            arrowcolor=MUTED,
            relief="flat",
        )

    # ------------------------------------------------------------------ layout
    def _build_header(self) -> None:
        header = tk.Frame(self.root, bg=BG)
        header.pack(fill="x", padx=26, pady=(16, 10))

        try:
            icon = resource_path("assets/icon_64.png")
            if icon.exists():
                self._icon_header = tk.PhotoImage(file=str(icon))
                tk.Label(header, image=self._icon_header, bg=BG).pack(side="left", padx=(0, 12))
        except Exception:
            LOGGER.debug("Header icon failed", exc_info=True)

        titles = tk.Frame(header, bg=BG)
        titles.pack(side="left", fill="x", expand=True)
        tk.Label(
            titles,
            text=APP_TITLE,
            bg=BG,
            fg=TEXT,
            font=(self.font_family, 20, "bold"),
            anchor="w",
        ).pack(anchor="w")
        tk.Label(
            titles,
            text="本地转换 · 保留排版 · 扫描件 OCR · 输出可编辑",
            bg=BG,
            fg=MUTED,
            font=(self.font_family, 9),
            anchor="w",
        ).pack(anchor="w", pady=(2, 0))

        tk.Label(
            header,
            text="离线可用",
            bg="#DBEAFE",
            fg=PRIMARY_DARK,
            font=(self.font_family, 9, "bold"),
            padx=11,
            pady=5,
        ).pack(side="right", anchor="n", pady=(4, 0))

    def _build_drop_card(self) -> None:
        self.drop_card = tk.Frame(
            self.root,
            bg=CARD,
            highlightbackground=BORDER,
            highlightthickness=1,
            cursor="hand2",
        )
        self.drop_card.pack(fill="x", padx=26, pady=(0, 10))

        inner = tk.Frame(self.drop_card, bg=CARD, cursor="hand2")
        inner.pack(fill="x", padx=16, pady=10)

        plus = tk.Label(
            inner,
            text="＋",
            bg=CARD,
            fg=PRIMARY,
            font=(self.font_family, 22, "bold"),
            cursor="hand2",
        )
        plus.pack(side="left", padx=(2, 12))

        texts = tk.Frame(inner, bg=CARD, cursor="hand2")
        texts.pack(side="left", fill="x", expand=True)
        title = tk.Label(
            texts,
            text="添加 PDF 文件",
            bg=CARD,
            fg=TEXT,
            font=(self.font_family, 11, "bold"),
            cursor="hand2",
            anchor="w",
        )
        title.pack(anchor="w")
        subtitle = tk.Label(
            texts,
            text="点击选择，或把 PDF 拖到这里（支持批量与文件夹）",
            bg=CARD,
            fg=MUTED,
            font=(self.font_family, 9),
            cursor="hand2",
            anchor="w",
        )
        subtitle.pack(anchor="w", pady=(2, 0))

        self.add_btn = tk.Button(
            inner,
            text="选择文件",
            command=self.choose_files,
            bg=PRIMARY_SOFT,
            fg=PRIMARY,
            activebackground="#DBEAFE",
            activeforeground=PRIMARY_DARK,
            disabledforeground="#94A3B8",
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(self.font_family, 9, "bold"),
            padx=16,
            pady=8,
            cursor="hand2",
        )
        self.add_btn.pack(side="right", padx=(12, 0))

        for widget in (self.drop_card, inner, plus, texts, title, subtitle):
            widget.bind("<Button-1>", lambda _event: self.choose_files())

    def _build_list_card(self) -> None:
        card = tk.Frame(self.root, bg=CARD, highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="both", expand=True, padx=26, pady=(0, 10))
        self.list_card = card

        topbar = tk.Frame(card, bg=CARD)
        topbar.pack(fill="x", padx=16, pady=(9, 3))
        tk.Label(
            topbar,
            textvariable=self.count_var,
            bg=CARD,
            fg=TEXT,
            font=(self.font_family, 10, "bold"),
        ).pack(side="left")

        self.clear_btn = tk.Button(
            topbar,
            text="清空列表",
            command=self.clear_all,
            bg=CARD,
            fg=MUTED,
            activebackground=CARD,
            activeforeground=PRIMARY,
            disabledforeground="#CBD5E1",
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(self.font_family, 9),
            cursor="hand2",
            padx=4,
            pady=2,
        )
        self.clear_btn.pack(side="right")
        self.remove_btn = tk.Button(
            topbar,
            text="移除选中",
            command=self.remove_selected,
            bg=CARD,
            fg=MUTED,
            activebackground=CARD,
            activeforeground=PRIMARY,
            disabledforeground="#CBD5E1",
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(self.font_family, 9),
            cursor="hand2",
            padx=4,
            pady=2,
        )
        self.remove_btn.pack(side="right", padx=(0, 8))

        body = tk.Frame(card, bg=CARD)
        body.pack(fill="both", expand=True, padx=(12, 6), pady=(0, 8))
        self.list_body = body

        self.tree = ttk.Treeview(
            body,
            columns=("name", "pages", "status"),
            show="headings",
            selectmode="extended",
            style="Treeview",
            height=6,
        )
        self.tree.heading("name", text="文件名", anchor="w")
        self.tree.heading("pages", text="页数", anchor="center")
        self.tree.heading("status", text="状态", anchor="w")
        self.tree.column("name", width=390, minwidth=220, stretch=True, anchor="w")
        self.tree.column("pages", width=70, minwidth=56, stretch=False, anchor="center")
        self.tree.column("status", width=190, minwidth=150, stretch=False, anchor="w")

        self.scroll = ttk.Scrollbar(body, orient="vertical", command=self.tree.yview, style="Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=self.scroll.set)
        self.scroll.pack(side="right", fill="y")
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Configure>", lambda _event: self.root.after_idle(self._sync_scrollbar))

        self.tree.tag_configure("done", foreground=SUCCESS)
        self.tree.tag_configure("failed", foreground=DANGER)
        self.tree.tag_configure("converting", foreground=PRIMARY)
        self.tree.tag_configure("muted", foreground=MUTED)
        self.tree.tag_configure("warning", foreground=WARN)

        self.empty_label = tk.Label(
            body,
            text="文件列表为空\n拖入 PDF，或点击上方区域开始",
            bg=CARD,
            fg=MUTED,
            font=(self.font_family, 10),
            justify="center",
            cursor="hand2",
        )
        self.empty_label.bind("<Button-1>", lambda _event: self.choose_files())

        self.tree.bind("<<TreeviewSelect>>", lambda _event: self._update_controls())
        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Delete>", lambda _event: self.remove_selected())
        self.tree.bind("<Return>", self._on_tree_double_click)

    def _build_options(self) -> None:
        options = tk.Frame(self.root, bg=BG)
        options.pack(fill="x", padx=28, pady=(0, 8))
        self.options_row = options

        tk.Label(
            options,
            text="输出位置",
            bg=BG,
            fg=MUTED,
            font=(self.font_family, 9),
        ).pack(side="left", padx=(0, 8))

        self.radio_same = ttk.Radiobutton(
            options,
            text="PDF 所在文件夹",
            variable=self.output_mode,
            value="same",
            command=self._on_output_mode,
            style="Pdf.TRadiobutton",
        )
        self.radio_same.pack(side="left")

        self.radio_custom = ttk.Radiobutton(
            options,
            text="指定文件夹",
            variable=self.output_mode,
            value="custom",
            command=self._on_output_mode,
            style="Pdf.TRadiobutton",
        )
        self.radio_custom.pack(side="left", padx=(10, 4))

        self.choose_dir_btn = tk.Button(
            options,
            text="更改…",
            command=self.choose_custom_dir,
            bg=BG,
            fg=PRIMARY,
            activebackground=BG,
            activeforeground=PRIMARY_DARK,
            disabledforeground="#94A3B8",
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(self.font_family, 9),
            cursor="hand2",
            padx=4,
            pady=2,
        )
        self.choose_dir_btn.pack(side="left")

        tk.Label(
            options,
            textvariable=self.custom_path_var,
            bg=BG,
            fg=MUTED,
            font=(self.font_family, 8),
            anchor="w",
        ).pack(side="left", padx=(4, 0), fill="x", expand=True)

    def _build_footer(self) -> None:
        footer = tk.Frame(self.root, bg=BG)
        footer.pack(fill="x", padx=26, pady=(0, 14))

        self.progress = ttk.Progressbar(
            footer,
            variable=self.progress_var,
            maximum=100.0,
            mode="determinate",
            style="Pdf.Horizontal.TProgressbar",
        )
        self.progress.pack(fill="x", pady=(0, 8))

        row = tk.Frame(footer, bg=BG)
        row.pack(fill="x")
        row.grid_columnconfigure(0, weight=1)

        self.status_label = tk.Label(
            row,
            textvariable=self.status_var,
            bg=BG,
            fg=MUTED,
            font=(self.font_family, 9),
            anchor="w",
            justify="left",
        )
        self.status_label.grid(row=0, column=0, sticky="w", padx=(0, 10))

        buttons = tk.Frame(row, bg=BG)
        buttons.grid(row=0, column=1, sticky="e")

        self.open_btn = tk.Button(
            buttons,
            text="打开输出文件夹",
            command=self.open_output_folder,
            bg=CARD,
            fg=TEXT,
            activebackground="#F8FAFC",
            activeforeground=TEXT,
            disabledforeground="#94A3B8",
            relief="flat",
            bd=0,
            highlightthickness=1,
            highlightbackground="#CBD5E1",
            highlightcolor="#CBD5E1",
            font=(self.font_family, 9, "bold"),
            padx=14,
            pady=9,
            cursor="hand2",
        )
        self.open_btn.pack(side="left", padx=(0, 8))

        self.start_btn = tk.Button(
            buttons,
            text="开始转换",
            command=self.start_conversion,
            bg=PRIMARY,
            fg="#FFFFFF",
            activebackground=PRIMARY_DARK,
            activeforeground="#FFFFFF",
            disabledforeground="#FFFFFF",
            relief="flat",
            bd=0,
            highlightthickness=0,
            font=(self.font_family, 10, "bold"),
            padx=24,
            pady=9,
            cursor="hand2",
        )
        self.start_btn.pack(side="left")

    def _bind_shortcuts(self) -> None:
        self.root.bind("<Control-o>", lambda _event: self.choose_files())
        self.root.bind("<Control-O>", lambda _event: self.choose_files())
        self.root.bind("<Control-Return>", lambda _event: self.start_conversion())

    # ------------------------------------------------------------------ DnD
    def _register_dnd(self) -> None:
        try:
            from tkinterdnd2 import DND_FILES
        except Exception:
            LOGGER.debug("tkinterdnd2 not available", exc_info=True)
            return

        def walk(widget: tk.Misc):
            yield widget
            try:
                children = widget.winfo_children()
            except Exception:
                children = []
            for child in children:
                yield from walk(child)

        # tkdnd invokes the <<Drop>> binding of the exact widget under the
        # pointer (it does not rely on Tk's bindtag propagation), so every
        # registered widget needs its own binding.
        registered = 0
        for widget in walk(self.root):
            try:
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)
                registered += 1
            except Exception:
                LOGGER.debug("DnD registration skipped for %s", widget, exc_info=True)
        LOGGER.info("DnD registered on %s widgets", registered)

    def _on_drop(self, event):
        if self.running:
            self._set_status("正在转换中，完成后再添加文件。")
            return getattr(event, "action", None)
        try:
            paths = list(self.root.tk.splitlist(event.data))
        except Exception:
            paths = str(event.data).split()
        self.add_paths(paths, from_drop=True)
        return getattr(event, "action", None)

    # ------------------------------------------------------------------ files
    def _new_iid(self) -> str:
        self._next_iid += 1
        return f"item{self._next_iid}"

    def add_paths(self, raw_paths, from_drop: bool = False) -> None:
        if self.running:
            self._set_status("正在转换中，完成后再添加文件。")
            return

        candidates: list[Path] = []
        saw_non_pdf = False
        for raw in raw_paths:
            try:
                text = str(raw).strip().strip('"')
                if not text:
                    continue
                path = Path(text)
                if path.is_dir():
                    try:
                        found = sorted(
                            (child for child in path.iterdir() if child.is_file() and child.suffix.lower() == ".pdf"),
                            key=lambda child: child.name.lower(),
                        )
                    except OSError:
                        found = []
                    candidates.extend(found)
                elif path.is_file():
                    if path.suffix.lower() == ".pdf":
                        candidates.append(path)
                    else:
                        saw_non_pdf = True
            except OSError:
                continue

        new_items: list[Item] = []
        for path in candidates:
            try:
                resolved = path.resolve()
            except OSError:
                resolved = path.absolute()
            key = os.path.normcase(str(resolved))
            if key in self.path_to_iid:
                continue
            iid = self._new_iid()
            item = Item(iid=iid, path=resolved, name=resolved.name)
            self.items[iid] = item
            self.path_to_iid[key] = iid
            self.tree.insert("", "end", iid=iid, values=(item.name, "—", "检查中…"), tags=("muted",))
            new_items.append(item)

        if not new_items:
            if from_drop or saw_non_pdf:
                self._set_status("没有可添加的新 PDF 文件（仅支持 .pdf）。")
            elif not candidates:
                self._set_status("没有找到 PDF 文件。")
            return

        self.checking += len(new_items)
        self._update_count()
        self._update_controls()
        self._set_status(f"正在检查 {len(new_items)} 个文件…")
        threading.Thread(target=self._inspect_batch, args=(new_items,), daemon=True, name="inspect").start()

    def _inspect_batch(self, batch: list[Item]) -> None:
        for item in batch:
            try:
                info = inspect_pdf(item.path)
            except Exception as exc:
                if not isinstance(exc, PdfError):
                    LOGGER.exception("Unexpected inspect failure for %s", item.path)
                self.queue.put(("inspected", item.iid, None, friendly_exception(exc)))
            else:
                self.queue.put(("inspected", item.iid, info, ""))

    def _handle_inspected(self, iid: str, info: PdfInfo | None, error: str) -> None:
        self.checking = max(0, self.checking - 1)
        item = self.items.get(iid)
        if item is not None:
            if info is None:
                item.state = "invalid"
                item.error = error or "无法读取该 PDF。"
                self._set_row(item, "无法读取", "failed")
            else:
                item.info = info
                if info.encrypted and not info.authenticated:
                    item.state = "encrypted"
                    self._set_row(item, "需要密码", "warning")
                else:
                    item.state = "ready"
                    if info.scan_likely:
                        self._set_row(item, "等待 · 扫描件 OCR", "warning")
                    else:
                        self._set_row(item, "等待转换", "")

        self._update_count()
        self._update_controls()
        if self.checking == 0:
            self._after_inspection_status()

    def _after_inspection_status(self) -> None:
        if not self.items:
            self._set_status("准备就绪，点击上方区域添加 PDF。")
            return
        invalid = sum(1 for item in self.items.values() if item.state == "invalid")
        pages = sum(item.info.pages for item in self.items.values() if item.info and item.info.pages)
        if invalid:
            self._set_status(f"有 {invalid} 个文件无法读取（双击可查看原因）。")
        else:
            scan_count = sum(1 for item in self.items.values() if item.info and item.info.scan_likely)
            if scan_count:
                self._set_status(f"已添加 {len(self.items)} 个文件，共 {pages} 页；扫描页将自动 OCR。")
            else:
                self._set_status(f"已添加 {len(self.items)} 个文件，共 {pages} 页。点击“开始转换”。")

    def choose_files(self) -> None:
        if self.running:
            return
        try:
            paths = filedialog.askopenfilenames(
                parent=self.root,
                title="选择 PDF 文件",
                filetypes=[("PDF 文件", "*.pdf"), ("所有文件", "*.*")],
            )
        except Exception as exc:
            LOGGER.exception("File dialog failed")
            messagebox.showerror("无法选择文件", friendly_exception(exc), parent=self.root)
            return
        if paths:
            self.add_paths(paths)

    def _set_row(self, item: Item, status: str, tag: str = "") -> None:
        if item.iid not in self.items:
            return
        pages = "—"
        if item.info is not None and item.info.pages:
            pages = f"{item.info.pages} 页"
        try:
            self.tree.item(item.iid, values=(item.name, pages, status), tags=(tag,) if tag else ())
        except tk.TclError:
            pass

    def _update_count(self) -> None:
        count = len(self.items)
        self.count_var.set(f"文件列表（{count}）" if count else "文件列表")
        if count:
            self.empty_label.place_forget()
        else:
            self.empty_label.place(relx=0.5, rely=0.55, anchor="center")
            try:
                self.empty_label.lift()
            except tk.TclError:
                pass
        self.root.after_idle(self._sync_scrollbar)

    def _sync_scrollbar(self) -> None:
        try:
            first, last = self.tree.yview()
            if first <= 0.0 and last >= 1.0:
                self.scroll.pack_forget()
            elif not self.scroll.winfo_ismapped():
                self.scroll.pack(side="right", fill="y", before=self.tree)
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ controls
    def _update_controls(self) -> None:
        running = self.running
        checking = self.checking > 0
        pending = any(item.state in ("ready", "encrypted", "failed") for item in self.items.values())

        if running:
            self.start_btn.configure(text="正在转换…", state="disabled", bg=PRIMARY_DISABLED, cursor="arrow")
        elif checking:
            self.start_btn.configure(text="正在检查…", state="disabled", bg=PRIMARY_DISABLED, cursor="arrow")
        elif pending:
            self.start_btn.configure(text="开始转换", state="normal", bg=PRIMARY, cursor="hand2")
        else:
            self.start_btn.configure(text="开始转换", state="disabled", bg=PRIMARY_DISABLED, cursor="arrow")

        self.add_btn.configure(state="disabled" if running else "normal", cursor="arrow" if running else "hand2")
        self.clear_btn.configure(
            state="normal" if (self.items and not running) else "disabled",
            cursor="hand2" if (self.items and not running) else "arrow",
        )
        has_selection = bool(self.tree.selection()) if not running else False
        self.remove_btn.configure(
            state="normal" if (has_selection and not running) else "disabled",
            cursor="hand2" if (has_selection and not running) else "arrow",
        )

        state = "disabled" if running else "normal"
        try:
            self.radio_same.configure(state=state)
            self.radio_custom.configure(state=state)
        except tk.TclError:
            pass
        self.choose_dir_btn.configure(state=state, cursor="arrow" if running else "hand2")

        can_open = (not running) and self.last_output_dir is not None
        self.open_btn.configure(
            state="normal" if can_open else "disabled",
            cursor="hand2" if can_open else "arrow",
        )

    def _set_status(self, text: str) -> None:
        self.status_var.set(text)

    def _set_progress(self, value: float) -> None:
        self.progress_var.set(max(0.0, min(100.0, value)))

    # ------------------------------------------------------------------ options
    def _on_output_mode(self) -> None:
        if self.output_mode.get() == "custom" and self.custom_dir is None:
            if not self.choose_custom_dir():
                self.output_mode.set("same")

    def choose_custom_dir(self) -> bool:
        if self.running:
            return False
        initial = self.custom_dir
        if initial is None:
            try:
                initial = Path.home()
            except Exception:
                initial = None
        try:
            chosen = filedialog.askdirectory(
                parent=self.root,
                title="选择输出文件夹",
                initialdir=str(initial) if initial else None,
                mustexist=True,
            )
        except Exception as exc:
            LOGGER.exception("Folder dialog failed")
            messagebox.showerror("无法选择文件夹", friendly_exception(exc), parent=self.root)
            return False
        if not chosen:
            return False
        self.custom_dir = Path(chosen)
        self.custom_path_var.set(ellipsize_middle(str(self.custom_dir), 38))
        self.output_mode.set("custom")
        return True

    # ------------------------------------------------------------------ actions
    def remove_selected(self) -> None:
        if self.running:
            return
        selection = list(self.tree.selection())
        if not selection:
            return
        for iid in selection:
            item = self.items.pop(iid, None)
            if item is not None:
                key = os.path.normcase(str(item.path))
                if self.path_to_iid.get(key) == iid:
                    self.path_to_iid.pop(key, None)
            try:
                self.tree.delete(iid)
            except tk.TclError:
                pass
        self._update_count()
        self._update_controls()
        if self.items:
            self._set_status("已移除选中文件。")
        else:
            self._set_status("准备就绪，点击上方区域添加 PDF。")

    def clear_all(self) -> None:
        if self.running or not self.items:
            return
        try:
            self.tree.delete(*self.tree.get_children())
        except tk.TclError:
            pass
        self.items.clear()
        self.path_to_iid.clear()
        self.last_output_dir = None
        self._set_progress(0.0)
        self._update_count()
        self._update_controls()
        self._set_status("准备就绪，点击上方区域添加 PDF。")

    def _on_tree_double_click(self, event=None) -> None:
        if event is not None and getattr(event, "y", None) is not None:
            try:
                iid = self.tree.identify_row(event.y)
            except tk.TclError:
                iid = ""
            if iid:
                try:
                    self.tree.selection_set(iid)
                except tk.TclError:
                    pass
        else:
            selection = self.tree.selection()
            iid = selection[0] if selection else ""
        if not iid:
            return
        item = self.items.get(iid)
        if item is None:
            return

        if item.state == "done" and item.output is not None:
            if not item.output.exists():
                messagebox.showwarning("文件不存在", f"输出文件已被移动或删除：\n{item.output}", parent=self.root)
                return
            self._open_path(item.output)
        elif item.state in ("failed", "invalid"):
            title = "无法读取 PDF" if item.state == "invalid" else "转换失败"
            messagebox.showerror(
                title,
                f"{item.name}\n\n{item.error or '未知错误'}",
                parent=self.root,
            )
        elif item.state == "encrypted":
            messagebox.showinfo(
                "需要密码",
                f"“{item.name}” 已加密。\n点击“开始转换”时会提示输入打开密码。",
                parent=self.root,
            )

    def _open_path(self, path: Path) -> None:
        try:
            if hasattr(os, "startfile"):
                os.startfile(str(path))  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception as exc:
            LOGGER.exception("Could not open %s", path)
            messagebox.showerror("无法打开", f"无法打开：\n{path}\n\n{friendly_exception(exc)}", parent=self.root)

    def open_output_folder(self) -> None:
        if self.last_output_dir is None:
            return
        self._open_path(self.last_output_dir)

    # ------------------------------------------------------------------ password
    def _prompt_password(self, item: Item) -> str | None:
        first_try = True
        while True:
            prompt = (
                f"“{item.name}” 已加密。\n\n请输入打开密码："
                if first_try
                else "密码不正确，请重新输入："
            )
            password = simpledialog.askstring("需要密码", prompt, show="*", parent=self.root)
            if password is None:
                return None
            first_try = False
            if password == "":
                messagebox.showwarning("需要密码", "密码不能为空。", parent=self.root)
                continue
            try:
                info = inspect_pdf(item.path, password=password)
            except PdfPasswordError:
                messagebox.showwarning("密码错误", "无法用该密码打开该 PDF，请重新输入。", parent=self.root)
                continue
            except PdfError as exc:
                item.state = "invalid"
                item.error = str(exc)
                self._set_row(item, "无法读取", "failed")
                self._update_controls()
                return None
            item.info = info
            item.state = "ready"
            if info.scan_likely:
                self._set_row(item, "等待 · 扫描件 OCR", "warning")
            else:
                self._set_row(item, "等待转换", "")
            return password

    # ------------------------------------------------------------------ conversion
    def start_conversion(self) -> None:
        if self.running:
            return
        if self.checking > 0:
            self._set_status("仍在检查文件，请稍候…")
            return

        if self.output_mode.get() == "custom" and self.custom_dir is None:
            if not self.choose_custom_dir():
                return

        targets: list[tuple[str, Path, str | None]] = []
        for item in list(self.items.values()):
            if item.state not in ("ready", "encrypted", "failed"):
                continue
            if not item.path.exists():
                item.state = "failed"
                item.error = "文件不存在，可能已被移动或删除。"
                self._set_row(item, "失败 · 双击查看", "failed")
                continue

            password: str | None = None
            if (item.info is not None and item.info.encrypted and not item.info.authenticated) or item.state == "encrypted":
                password = self._prompt_password(item)
                if password is None:
                    item.state = "encrypted"
                    self._set_row(item, "已跳过 · 需要密码", "warning")
                    continue
            targets.append((item.iid, item.path, password))

        if not targets:
            self._update_controls()
            if self.items:
                self._set_status("没有可转换的文件。")
            return

        for iid, _path, _password in targets:
            item = self.items.get(iid)
            if item is not None and item.state == "failed":
                item.state = "ready"
                item.error = ""
                self._set_row(item, "等待转换", "")

        self.running = True
        self.cancel_event.clear()
        self._run_success = 0
        self._run_failed = 0
        self._run_ocr_pages = 0
        self._run_ocr_missed = 0
        self._active_pos = 0
        self._active_total = len(targets)
        self._set_progress(0.0)
        self._set_status(f"准备转换 {len(targets)} 个文件…")
        self._update_controls()

        use_custom = self.output_mode.get() == "custom"
        custom_dir = self.custom_dir
        LOGGER.info("Starting batch: %s files, custom_output=%s", len(targets), use_custom)
        threading.Thread(
            target=self._convert_worker,
            args=(targets, use_custom, custom_dir),
            daemon=True,
            name="convert",
        ).start()

    def _convert_worker(self, targets, use_custom: bool, custom_dir: Path | None) -> None:
        total = len(targets)
        for position, (iid, path, password) in enumerate(targets, start=1):
            if self.cancel_event.is_set():
                break
            self.queue.put(("item_start", iid, position, total))
            out_dir = custom_dir if (use_custom and custom_dir is not None) else path.parent

            def on_progress(stage, *details, identifier=iid):
                self.queue.put(("item_stage", identifier, stage, details))

            try:
                result = convert_pdf(
                    path,
                    out_dir,
                    password=password,
                    progress=on_progress,
                )
            except Exception as exc:
                if not isinstance(exc, PdfError):
                    LOGGER.exception("Unexpected conversion failure for %s", path)
                self.queue.put(("item_failed", iid, friendly_exception(exc)))
            else:
                self.queue.put(("item_done", iid, result))
        self.queue.put(("all_done", self.cancel_event.is_set()))

    # ------------------------------------------------------------------ queue
    def _poll_queue(self) -> None:
        try:
            while True:
                event = self.queue.get_nowait()
                self._handle_event(event)
        except queue.Empty:
            pass
        except Exception:
            LOGGER.exception("Error while handling UI events")
        try:
            self.root.after(80, self._poll_queue)
        except tk.TclError:
            pass

    def _handle_event(self, event: tuple) -> None:
        kind = event[0]
        if kind == "inspected":
            _, iid, info, error = event
            self._handle_inspected(iid, info, error)
            return

        if kind == "item_start":
            _, iid, position, total = event
            self._active_pos, self._active_total = position, total
            item = self.items.get(iid)
            if item is not None:
                item.state = "converting"
                self._set_row(item, "正在转换…", "converting")
                self._set_status(f"正在转换 ({position}/{total})：{item.name}")
            self._set_progress((position - 1) / max(1, total) * 100.0)
            return

        if kind == "item_stage":
            _, iid, stage = event[:3]
            details = event[3] if len(event) > 3 else ()
            item = self.items.get(iid)
            if item is None or item.state != "converting":
                return
            if stage == "ocr" and len(details) >= 2:
                current, total = int(details[0]), max(1, int(details[1]))
                self._set_row(item, f"OCR {current}/{total}", "converting")
                self._set_status(f"正在 OCR ({current}/{total})：{item.name}")
                overall = ((self._active_pos - 1) + current / total) / max(1, self._active_total) * 100.0
                self._set_progress(overall)
            elif stage == "converting":
                self._set_row(item, "正在生成 Word…", "converting")
                self._set_status(f"正在生成 Word ({self._active_pos}/{self._active_total})：{item.name}")
            elif stage == "inspecting":
                self._set_row(item, "正在检查扫描页…", "converting")
            else:
                label = "正在分析 PDF…" if stage == "analyzing" else "正在处理…"
                self._set_row(item, label, "converting")
            return

        if kind == "item_done":
            _, iid, result = event
            item = self.items.get(iid)
            self._run_success += 1
            if result.ocr_pages > 0:
                self._run_ocr_pages += result.ocr_pages
                missed = result.ocr_no_text + result.ocr_failed
                self._run_ocr_missed += missed
                if missed:
                    status, tag = "完成 · 部分 OCR", "warning"
                else:
                    status, tag = "完成 · OCR可编辑", "done"
            elif result.ocr_no_text or result.ocr_failed:
                self._run_ocr_missed += result.ocr_no_text + result.ocr_failed
                status, tag = "完成 · 扫描页保留图片", "warning"
            else:
                status, tag = "完成", "done"
            if item is not None:
                item.state = "done"
                item.output = result.output
                item.error = ""
                self._set_row(item, status, tag)
            self.last_output_dir = result.output.parent
            self._set_progress(self._active_pos / max(1, self._active_total) * 100.0)
            self._update_controls()
            return

        if kind == "item_failed":
            _, iid, message = event
            item = self.items.get(iid)
            self._run_failed += 1
            if item is not None:
                item.state = "failed"
                item.error = message
                self._set_row(item, "失败 · 双击查看", "failed")
            self._set_progress(self._active_pos / max(1, self._active_total) * 100.0)
            self._update_controls()
            return

        if kind == "all_done":
            _, was_cancelled = event
            self.running = False
            success, failed = self._run_success, self._run_failed
            ocr_pages, ocr_missed = self._run_ocr_pages, self._run_ocr_missed
            if was_cancelled:
                self._set_status(f"已中止转换：成功 {success} 个，失败 {failed} 个。")
            elif success > 0 and failed == 0:
                self._set_progress(100.0)
                if ocr_pages and not ocr_missed:
                    self._set_status(f"转换完成：{ocr_pages} 页已 OCR 为可编辑文字。")
                elif ocr_pages:
                    self._set_status(f"转换完成：{ocr_pages} 页已 OCR，{ocr_missed} 页未识别，已保留原图。")
                elif ocr_missed:
                    self._set_status(f"转换完成：成功 {success} 个，有 {ocr_missed} 个扫描页未识别，已保留原图。")
                else:
                    self._set_status(f"转换完成：成功 {success} 个。可在输出文件夹中查看。")
            elif success > 0:
                self._set_progress(100.0)
                self._set_status(f"完成：成功 {success} 个，失败 {failed} 个；双击失败项查看原因。")
            elif failed > 0:
                self._set_progress(100.0)
                self._set_status("转换结束，但没有文件成功。双击条目查看失败原因。")
            else:
                self._set_status("没有文件被转换。")
            self._update_controls()
            LOGGER.info(
                "Batch finished: success=%s failed=%s ocr_pages=%s ocr_missed=%s cancelled=%s",
                success,
                failed,
                ocr_pages,
                ocr_missed,
                was_cancelled,
            )
            return

    # ------------------------------------------------------------------ closing
    def _on_close(self) -> None:
        if self.running:
            if not messagebox.askyesno(
                "退出",
                "正在转换文件，确定要退出吗？\n未完成的转换将被中止。",
                parent=self.root,
            ):
                return
            self.cancel_event.set()
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def _report_callback_exception(self, exc_type, exc_value, exc_tb) -> None:
        LOGGER.error("Unhandled Tk callback exception", exc_info=(exc_type, exc_value, exc_tb))
        try:
            messagebox.showerror(
                "程序错误",
                f"发生了一个意外错误：\n{friendly_exception(exc_value)}\n\n详细日志已写入本地日志文件。",
                parent=self.root,
            )
        except Exception:
            pass


def run_gui(initial_paths: list[str] | None = None) -> int:
    """Create the window and enter the Tk main loop."""
    root: tk.Tk | None = None
    dnd_enabled = False
    try:
        from tkinterdnd2 import TkinterDnD

        root = TkinterDnD.Tk()
        dnd_enabled = True
    except Exception:
        LOGGER.info("Drag-and-drop support unavailable; continuing with file picker", exc_info=True)
        root = tk.Tk()

    app = Pdf2WordApp(root, dnd_enabled=dnd_enabled, initial_paths=initial_paths)
    root.mainloop()
    return 0

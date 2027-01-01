"""Desktop GUI for Collection Report Processor (standalone Windows .exe ready)."""

from __future__ import annotations

import ctypes
import json
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Optional

from processor import (
    ExportOptions,
    ParsedReport,
    amount_to_indian_rupees_words,
    generate_print_html,
    generate_reports,
    is_cash_ledger,
    is_phonepe_ledger,
    parse_raw_file,
    save_print_template,
)


APP_TITLE = "Collection Report Processor"
APP_VERSION = "1.0"
BUILDER_NAME = "Abhishek Shevante(AK-47)"

MODE_MAP = {
    "Separate Excel per CO (1 file per CO)": "separate",
    "Combined Excel (1 sheet per CO)": "combined",
    "Both (Separate + Combined)": "both",
}
MODE_REV = {v: k for k, v in MODE_MAP.items()}

SORT_MAP = {
    "Receipt No. → Group → Member": "receipt",
    "Group → Member": "group",
    "Original Order": "original",
}
SORT_REV = {v: k for k, v in SORT_MAP.items()}


def _config_path() -> Path:
    appdata = os.environ.get("APPDATA")
    if appdata:
        folder = Path(appdata) / "CollectionReportProcessor"
    else:
        folder = Path.home() / ".collection_report_processor"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / "config.json"


def _load_config() -> dict:
    try:
        p = _config_path()
        if p.is_file():
            return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        pass
    return {}


def _save_config(cfg: dict) -> None:
    try:
        _config_path().write_text(json.dumps(cfg, indent=2), encoding="utf-8")
    except Exception:
        pass


def _enable_hidpi() -> None:
    if sys.platform == "win32":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


def _open_path(path: str) -> None:
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        import subprocess
        subprocess.Popen(["open", path])
    else:
        import subprocess
        subprocess.Popen(["xdg-open", path])


def _fmt_money(v: float) -> str:
    if abs(v - round(v)) > 1e-6:
        return f"{v:,.2f}"
    return f"{int(round(v)):,}"


_RAW_REPORT_RE = re.compile(
    r"^\d{8}_CollectionReport(?:\s*\(\d+\))?\.(?:xls|xlsx|xlsm|html|htm|csv)$",
    re.IGNORECASE,
)


def _get_user_downloads_dir() -> Path:
    """Resolve the current Windows user's real Downloads folder (even if relocated)."""
    if sys.platform == "win32":
        try:
            import uuid
            from ctypes import byref, c_void_p, c_wchar_p, windll

            folder_id = uuid.UUID("{374DE290-123F-4565-9164-39C4925E467B}")
            guid_bytes = (ctypes.c_byte * 16).from_buffer_copy(folder_id.bytes_le)
            out_ptr = c_wchar_p()
            hr = windll.shell32.SHGetKnownFolderPath(byref(guid_bytes), 0, c_void_p(0), byref(out_ptr))
            if hr == 0 and out_ptr.value:
                p = Path(out_ptr.value)
                windll.ole32.CoTaskMemFree(out_ptr)
                if p.is_dir():
                    return p
        except Exception:
            pass
    return Path.home() / "Downloads"


def _find_latest_collection_report(downloads_dir: Optional[Path] = None) -> Optional[str]:
    """Find the most recently modified YYYYMMDD_CollectionReport[ (N)].<ext> file in Downloads."""
    folder = downloads_dir or _get_user_downloads_dir()
    if not folder.is_dir():
        return None
    matches: list[tuple[float, Path]] = []
    try:
        for entry in folder.iterdir():
            if not entry.is_file() or entry.name.startswith("~$"):
                continue
            if _RAW_REPORT_RE.match(entry.name):
                try:
                    matches.append((entry.stat().st_mtime, entry))
                except OSError:
                    continue
    except OSError:
        return None
    if not matches:
        return None
    matches.sort(key=lambda t: t[0], reverse=True)
    return str(matches[0][1])


def _cleanup_old_temp_dirs(max_age_hours: int = 24) -> None:
    base = Path(tempfile.gettempdir()) / "CollectionReportTemp"
    if not base.is_dir():
        return
    cutoff = time.time() - max_age_hours * 3600
    for child in base.iterdir():
        try:
            if child.stat().st_mtime < cutoff:
                if child.is_dir():
                    shutil.rmtree(child, ignore_errors=True)
                else:
                    child.unlink(missing_ok=True)
        except OSError:
            pass


class CollectionReportApp(tk.Tk):
    def __init__(self, initial_file: Optional[str] = None) -> None:
        super().__init__()
        self.title(f"{APP_TITLE} v{APP_VERSION}")
        self.geometry("980x620")
        self.minsize(820, 560)
        self.configure(bg="#F3F5F8")

        _cleanup_old_temp_dirs()
        self.cfg = _load_config()
        self.report: Optional[ParsedReport] = None
        self.selected_cos: dict[str, bool] = {}
        self.last_output_dir: Optional[str] = None
        self.last_output_files: list[str] = []
        self._busy = False

        self._setup_styles()
        self._build_vars()
        self._build_ui()
        self._center_window()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

        if initial_file and os.path.isfile(initial_file):
            self.after(100, lambda: self._load_raw_file(initial_file))
        else:
            self.after(150, lambda: self._auto_detect_latest(silent=True))

    def _setup_styles(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("vista" if sys.platform == "win32" else "clam")
        except tk.TclError:
            pass

        base_font = ("Segoe UI", 9)
        style.configure(".", font=base_font)
        style.configure("TFrame", background="#F3F5F8")
        style.configure("Card.TFrame", background="#FFFFFF", relief="solid", borderwidth=1)
        style.configure("Card.TLabelframe", background="#FFFFFF", padding=(10, 8))
        style.configure(
            "Card.TLabelframe.Label",
            background="#FFFFFF",
            foreground="#1B365D",
            font=("Segoe UI", 9, "bold"),
        )
        style.configure("White.TLabel", background="#FFFFFF", foreground="#222222")
        style.configure("Muted.TLabel", background="#FFFFFF", foreground="#5F6B7A", font=("Segoe UI", 8))
        style.configure("Summary.TLabel", background="#EEF3F9", foreground="#1B365D", font=("Segoe UI", 9, "bold"))
        style.configure("White.TCheckbutton", background="#FFFFFF")
        style.configure("Treeview", rowheight=24, font=("Segoe UI", 9))
        style.configure("Treeview.Heading", font=("Segoe UI", 9, "bold"))

        # Custom colored accent buttons (use tk.Button for reliable cross-theme colors)

    def _build_vars(self) -> None:
        self.raw_path_var = tk.StringVar()
        self.output_dir_var = tk.StringVar(value=self.cfg.get("output_dir", ""))
        self.mode_var = tk.StringVar(value=MODE_REV.get(self.cfg.get("mode", "separate"), "Separate Excel per CO (1 file per CO)"))
        self.sort_var = tk.StringVar(value=SORT_REV.get(self.cfg.get("sort_by", "receipt"), "Receipt No. → Group → Member"))
        self.org_var = tk.StringVar()
        self.branch_var = tk.StringVar()
        self.district_var = tk.StringVar()
        self.title_var = tk.StringVar(value="Collection Report")
        self.include_meta_row6_var = tk.BooleanVar(value=bool(self.cfg.get("include_meta_row6", False)))

        self.paper_var = tk.StringVar(value=self.cfg.get("paper_size", "A4"))
        self.orient_var = tk.StringVar(value=self.cfg.get("orientation", "Portrait").title())
        self.fit_one_page_var = tk.BooleanVar(value=bool(self.cfg.get("fit_one_page", False)))
        self.template_path_var = tk.StringVar(value=self.cfg.get("template_path", ""))

        self.auto_open_var = tk.BooleanVar(value=bool(self.cfg.get("auto_open", True)))
        self.open_folder_var = tk.BooleanVar(value=bool(self.cfg.get("open_folder", False)))
        self.remember_branch_var = tk.BooleanVar(value=bool(self.cfg.get("remember_branch", False)))

        self.status_var = tk.StringVar(value="Ready. Select a raw collection report file (.xls, .xlsx, .html, .csv) to begin.")
        self.file_info_var = tk.StringVar(value="No file loaded yet.")
        self.selection_summary_var = tk.StringVar(value="Selected: 0 CO(s)  |  0 rows  |  Total: ₹0")

    def _build_ui(self) -> None:
        # ---- 1) Header banner (TOP) ----
        banner = tk.Frame(self, bg="#1B365D", padx=16, pady=8)
        banner.pack(fill="x", side="top")

        banner_left = tk.Frame(banner, bg="#1B365D")
        banner_left.pack(side="left", fill="x", expand=True)
        tk.Label(
            banner_left,
            text=APP_TITLE,
            bg="#1B365D",
            fg="#FFFFFF",
            font=("Segoe UI", 14, "bold"),
        ).pack(anchor="w")
        tk.Label(
            banner_left,
            text="Auto-detects latest YYYYMMDD_CollectionReport from Downloads → Click 'Open in Excel (Temp)' to view & print",
            bg="#1B365D",
            fg="#CBD5E1",
            font=("Segoe UI", 8),
        ).pack(anchor="w")

        banner_right = tk.Frame(banner, bg="#1B365D")
        banner_right.pack(side="right", anchor="ne")
        tk.Label(
            banner_right,
            text=f"Built by {BUILDER_NAME}",
            bg="#254A7C",
            fg="#F8FAFC",
            font=("Segoe UI", 8, "bold"),
            padx=10,
            pady=4,
        ).pack(anchor="e")

        # ---- 2) Status bar & Action bar (PACKED BOTTOM FIRST so NEVER cut off!) ----
        status_frame = tk.Frame(self, bg="#E2E8F0", padx=12, pady=4)
        status_frame.pack(fill="x", side="bottom")
        tk.Label(
            status_frame,
            text=f"Builder: {BUILDER_NAME}",
            bg="#E2E8F0",
            fg="#334155",
            font=("Segoe UI", 8, "bold"),
        ).pack(side="right", padx=(10, 0))
        self.progress = ttk.Progressbar(status_frame, mode="indeterminate", length=130)
        self.progress.pack(side="right", padx=(8, 0))
        tk.Label(
            status_frame,
            textvariable=self.status_var,
            bg="#E2E8F0",
            fg="#1E293B",
            font=("Segoe UI", 8),
            anchor="w",
        ).pack(side="left", fill="x", expand=True)

        action_wrap = tk.Frame(self, bg="#FFFFFF", bd=1, relief="solid", padx=12, pady=8)
        action_wrap.pack(fill="x", side="bottom", padx=10, pady=(0, 6))

        self.btn_open_temp = tk.Button(
            action_wrap,
            text="  Open in Excel (Temp)  ",
            command=self._run_open_temp,
            bg="#15803D",
            fg="#FFFFFF",
            activebackground="#166534",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 10, "bold"),
            padx=16,
            pady=6,
            cursor="hand2",
        )
        self.btn_open_temp.pack(side="left", padx=(0, 8))

        self.btn_process = tk.Button(
            action_wrap,
            text="  Save to Folder  ",
            command=self._run_process,
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.btn_process.pack(side="left", padx=(0, 8))

        self.btn_preview = tk.Button(
            action_wrap,
            text="  Print Preview (A4)  ",
            command=self._run_print_preview,
            bg="#1E40AF",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=6,
            cursor="hand2",
        )
        self.btn_preview.pack(side="left", padx=(0, 8))

        self.btn_open_folder = ttk.Button(action_wrap, text="Open Folder", command=self._open_output_folder)
        self.btn_open_folder.pack(side="left", padx=(0, 6))

        ttk.Button(action_wrap, text="Reset Headers", command=self._reset_headers).pack(side="right")

        # ---- 3) Main scrollable-safe compact body ----
        body = ttk.Frame(self, padding=(10, 8, 10, 4))
        body.pack(fill="both", expand=True)

        # ---- Card 1: Raw Input File ----
        input_card = ttk.LabelFrame(body, text=" 1. Raw Data File ", style="Card.TLabelframe")
        input_card.pack(fill="x", pady=(0, 6))

        row_file = tk.Frame(input_card, bg="#FFFFFF")
        row_file.pack(fill="x")
        ttk.Entry(row_file, textvariable=self.raw_path_var).pack(side="left", fill="x", expand=True, padx=(0, 8))
        tk.Button(
            row_file,
            text="Browse Raw File...",
            command=self._browse_raw_file,
            bg="#2563EB",
            fg="#FFFFFF",
            activebackground="#1D4ED8",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=3,
            cursor="hand2",
        ).pack(side="left", padx=(0, 6))
        ttk.Button(
            row_file,
            text="Auto-Latest",
            command=lambda: self._auto_detect_latest(silent=False),
        ).pack(side="left", padx=(0, 6))
        tk.Button(
            row_file,
            text="Open Now (Temp)",
            command=self._run_open_temp,
            bg="#15803D",
            fg="#FFFFFF",
            activebackground="#166534",
            activeforeground="#FFFFFF",
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            padx=12,
            pady=3,
            cursor="hand2",
        ).pack(side="left")

        info_strip = tk.Frame(input_card, bg="#EEF3F9", padx=8, pady=3)
        info_strip.pack(fill="x", pady=(5, 0))
        ttk.Label(info_strip, textvariable=self.file_info_var, style="Summary.TLabel").pack(anchor="w")

        # ---- Card 2: Settings (2 columns) ----
        mid_row = ttk.Frame(body)
        mid_row.pack(fill="x", pady=(0, 6))
        mid_row.columnconfigure(0, weight=1, uniform="half")
        mid_row.columnconfigure(1, weight=1, uniform="half")

        # Left: Report Header Overrides
        hdr_card = ttk.LabelFrame(mid_row, text=" 2. Report Header (Editable) ", style="Card.TLabelframe")
        hdr_card.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        hdr_card.columnconfigure(1, weight=1)

        fields = [
            ("Organization:", self.org_var),
            ("Branch Name:", self.branch_var),
            ("District:", self.district_var),
            ("Report Title:", self.title_var),
        ]
        for r_idx, (lbl, var) in enumerate(fields):
            ttk.Label(hdr_card, text=lbl, style="White.TLabel").grid(row=r_idx, column=0, sticky="w", pady=2, padx=(0, 6))
            ttk.Entry(hdr_card, textvariable=var).grid(row=r_idx, column=1, sticky="ew", pady=2)

        opts_row = tk.Frame(hdr_card, bg="#FFFFFF")
        opts_row.grid(row=4, column=0, columnspan=2, sticky="w", pady=(3, 0))
        ttk.Checkbutton(
            opts_row,
            text="Show EDC & Date in Row 6",
            variable=self.include_meta_row6_var,
            style="White.TCheckbutton",
        ).pack(side="left", padx=(0, 10))
        ttk.Checkbutton(
            opts_row,
            text="Keep custom Branch Name",
            variable=self.remember_branch_var,
            style="White.TCheckbutton",
        ).pack(side="left")

        ttk.Label(
            hdr_card,
            text="Auto-extracted from EDC (e.g. 013-BEED → BEED). Editable anytime.",
            style="Muted.TLabel",
        ).grid(row=5, column=0, columnspan=2, sticky="w", pady=(2, 0))

        # Right: Output & Print Format
        out_card = ttk.LabelFrame(mid_row, text=" 3. Output & Print Format ", style="Card.TLabelframe")
        out_card.grid(row=0, column=1, sticky="nsew", padx=(4, 0))
        out_card.columnconfigure(1, weight=1)

        ttk.Label(out_card, text="Save Folder:", style="White.TLabel").grid(row=0, column=0, sticky="w", pady=2, padx=(0, 6))
        out_dir_box = tk.Frame(out_card, bg="#FFFFFF")
        out_dir_box.grid(row=0, column=1, sticky="ew", pady=2)
        ttk.Entry(out_dir_box, textvariable=self.output_dir_var).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(out_dir_box, text="...", width=3, command=self._browse_output_dir).pack(side="left")

        ttk.Label(out_card, text="Output Mode:", style="White.TLabel").grid(row=1, column=0, sticky="w", pady=2, padx=(0, 6))
        ttk.Combobox(
            out_card, textvariable=self.mode_var, values=list(MODE_MAP.keys()), state="readonly"
        ).grid(row=1, column=1, sticky="ew", pady=2)

        ttk.Label(out_card, text="Sort Rows:", style="White.TLabel").grid(row=2, column=0, sticky="w", pady=2, padx=(0, 6))
        ttk.Combobox(
            out_card, textvariable=self.sort_var, values=list(SORT_MAP.keys()), state="readonly"
        ).grid(row=2, column=1, sticky="ew", pady=2)

        ttk.Label(out_card, text="Page Setup:", style="White.TLabel").grid(row=3, column=0, sticky="w", pady=2, padx=(0, 6))
        ps_box = tk.Frame(out_card, bg="#FFFFFF")
        ps_box.grid(row=3, column=1, sticky="ew", pady=2)
        ttk.Combobox(ps_box, textvariable=self.paper_var, values=["A4", "Letter", "Legal"], width=7, state="readonly").pack(side="left", padx=(0, 6))
        ttk.Combobox(ps_box, textvariable=self.orient_var, values=["Portrait", "Landscape"], width=10, state="readonly").pack(side="left", padx=(0, 8))
        ttk.Checkbutton(ps_box, text="Fit 1 page tall", variable=self.fit_one_page_var, style="White.TCheckbutton").pack(side="left")

        ttk.Label(out_card, text="Template:", style="White.TLabel").grid(row=4, column=0, sticky="w", pady=2, padx=(0, 6))
        tpl_box = tk.Frame(out_card, bg="#FFFFFF")
        tpl_box.grid(row=4, column=1, sticky="ew", pady=2)
        ttk.Entry(tpl_box, textvariable=self.template_path_var).pack(side="left", fill="x", expand=True, padx=(0, 4))
        ttk.Button(tpl_box, text="Pick", width=5, command=self._browse_template).pack(side="left", padx=(0, 2))
        ttk.Button(tpl_box, text="Clear", width=5, command=lambda: self.template_path_var.set("")).pack(side="left", padx=(0, 2))
        ttk.Button(tpl_box, text="Save", width=5, command=self._save_template).pack(side="left")

        open_box = tk.Frame(out_card, bg="#FFFFFF")
        open_box.grid(row=5, column=0, columnspan=2, sticky="w", pady=(3, 0))
        ttk.Checkbutton(open_box, text="Auto-open on Save", variable=self.auto_open_var, style="White.TCheckbutton").pack(side="left", padx=(0, 12))
        ttk.Checkbutton(open_box, text="Also open folder", variable=self.open_folder_var, style="White.TCheckbutton").pack(side="left")
        ttk.Label(open_box, text="  (A4 • Narrow • Fit Columns)", style="Muted.TLabel").pack(side="left")

        # ---- Card 3: CO Selection Table ----
        co_card = ttk.LabelFrame(body, text=" 4. CO Names Detected (Click row to include / exclude) ", style="Card.TLabelframe")
        co_card.pack(fill="both", expand=True, pady=(0, 2))

        co_toolbar = tk.Frame(co_card, bg="#FFFFFF")
        co_toolbar.pack(fill="x", pady=(0, 4))
        ttk.Button(co_toolbar, text="Select All", command=lambda: self._set_all_cos(True)).pack(side="left", padx=(0, 6))
        ttk.Button(co_toolbar, text="Clear All", command=lambda: self._set_all_cos(False)).pack(side="left")
        ttk.Label(
            co_toolbar,
            textvariable=self.selection_summary_var,
            background="#FFFFFF",
            foreground="#0F766E",
            font=("Segoe UI", 9, "bold"),
        ).pack(side="right")

        tree_frame = tk.Frame(co_card, bg="#FFFFFF")
        tree_frame.pack(fill="both", expand=True)

        cols = ("use", "co", "rows", "cash", "phonepe", "other", "total")
        self.tree = ttk.Treeview(tree_frame, columns=cols, show="headings", selectmode="browse", height=5)
        self.tree.heading("use", text="✓")
        self.tree.heading("co", text="CO Name")
        self.tree.heading("rows", text="Rows")
        self.tree.heading("cash", text="Cash Rs")
        self.tree.heading("phonepe", text="Phone Pay Rs")
        self.tree.heading("other", text="Other Rs")
        self.tree.heading("total", text="Total Rs")

        self.tree.column("use", width=44, anchor="center", stretch=False)
        self.tree.column("co", width=310, anchor="w", stretch=True)
        self.tree.column("rows", width=65, anchor="center", stretch=False)
        self.tree.column("cash", width=105, anchor="e", stretch=False)
        self.tree.column("phonepe", width=110, anchor="e", stretch=False)
        self.tree.column("other", width=90, anchor="e", stretch=False)
        self.tree.column("total", width=110, anchor="e", stretch=False)

        self.tree.tag_configure("odd", background="#F8FAFC")
        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.tag_configure("unchecked", foreground="#94A3B8")

        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<space>", self._on_tree_space)

    def _center_window(self) -> None:
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2 - 20)
        self.geometry(f"{w}x{h}+{x}+{y}")

    # ------------------------------------------------------------------
    # Event handlers
    # ------------------------------------------------------------------

    def _browse_raw_file(self) -> None:
        initial_dir = self.cfg.get("last_input_dir")
        if not initial_dir or not os.path.isdir(initial_dir):
            initial_dir = str(_get_user_downloads_dir())
        path = filedialog.askopenfilename(
            title="Select Raw Collection Report File",
            initialdir=initial_dir,
            filetypes=[
                ("Collection Report Files", "*.xls *.xlsx *.xlsm *.html *.htm *.csv"),
                ("Excel Files", "*.xls *.xlsx *.xlsm"),
                ("HTML / Web Table", "*.html *.htm"),
                ("CSV Files", "*.csv *.tsv"),
                ("All Files", "*.*"),
            ],
        )
        if path:
            self._load_raw_file(path)

    def _auto_detect_latest(self, silent: bool = False) -> None:
        dl = _get_user_downloads_dir()
        latest = _find_latest_collection_report(dl)
        if latest:
            self._load_raw_file(latest)
            self.status_var.set(f"Auto-detected latest report from Downloads: {Path(latest).name}")
        elif not silent:
            messagebox.showinfo(
                APP_TITLE,
                f"No file matching 'YYYYMMDD_CollectionReport' was found in:\n{dl}\n\n"
                "Use 'Browse Raw File...' to select it manually.",
            )

    def _browse_output_dir(self) -> None:
        current = self.output_dir_var.get().strip() or str(Path.home())
        folder = filedialog.askdirectory(title="Select Output Folder", initialdir=current)
        if folder:
            self.output_dir_var.set(folder)

    def _browse_template(self) -> None:
        current = self.template_path_var.get().strip()
        init_dir = str(Path(current).parent) if current else str(Path.home())
        path = filedialog.askopenfilename(
            title="Select Reference Print Format Template (.xlsx)",
            initialdir=init_dir,
            filetypes=[("Excel Workbook", "*.xlsx *.xlsm"), ("All Files", "*.*")],
        )
        if path:
            self.template_path_var.set(path)
            self.status_var.set(f"Print format template selected: {Path(path).name}")

    def _save_template(self) -> None:
        path = filedialog.asksaveasfilename(
            title="Save Current Print Format as Reusable Template",
            defaultextension=".xlsx",
            initialfile="CollectionReport_PrintTemplate.xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return
        try:
            opts = self._collect_options(output_dir=str(Path(path).parent))
            saved = save_print_template(path, opts)
            self.template_path_var.set(saved)
            self.status_var.set(f"Saved print template: {Path(saved).name}")
            messagebox.showinfo(APP_TITLE, f"Print format template saved:\n{saved}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not save print template:\n{exc}")

    def _load_raw_file(self, path: str) -> None:
        self._set_busy(True, f"Reading {Path(path).name}...")
        self.raw_path_var.set(path)
        self.cfg["last_input_dir"] = str(Path(path).parent)

        def worker() -> None:
            try:
                parsed = parse_raw_file(path)
                self.after(0, lambda: self._on_raw_loaded(parsed))
            except Exception as exc:
                self.after(0, lambda: self._on_raw_load_error(str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_raw_loaded(self, parsed: ParsedReport) -> None:
        self._set_busy(False)
        self.report = parsed

        # Auto-fill header fields (respect remembered custom branch if toggled)
        self.org_var.set(parsed.org_name)
        if not (self.remember_branch_var.get() and self.branch_var.get().strip()):
            self.branch_var.set(parsed.branch_name)
        self.district_var.set(parsed.district)
        self.title_var.set(parsed.report_title or "Collection Report")

        # Default output folder next to raw file if empty
        if not self.output_dir_var.get().strip():
            self.output_dir_var.set(str(Path(parsed.source_path).parent / "Processed_Reports"))

        # Select all COs by default
        self.selected_cos = {co: True for co in parsed.co_names}
        self._refresh_co_tree()

        date_str = parsed.from_date
        if parsed.to_date and parsed.to_date != parsed.from_date:
            date_str = f"{parsed.from_date} to {parsed.to_date}"
        total = parsed.total_amount()
        fmt_label = {"html_xls": "HTML-XLS", "xlsx": "XLSX", "binary_xls": "XLS", "csv": "CSV"}.get(
            parsed.source_format, parsed.source_format.upper()
        )
        self.file_info_var.set(
            f"Format: {fmt_label}   |   EDC: {parsed.edc or '-'}   |   Date: {date_str or '-'}   |   "
            f"COs: {len(parsed.co_names)}   |   Records: {len(parsed.records)}   |   Total: ₹{_fmt_money(total)}"
        )
        self.status_var.set(
            f"Loaded {len(parsed.records)} records across {len(parsed.co_names)} CO(s) "
            f"({', '.join(parsed.ledger_names)})."
        )

    def _on_raw_load_error(self, err: str) -> None:
        self._set_busy(False)
        self.report = None
        self.selected_cos = {}
        self._refresh_co_tree()
        self.file_info_var.set("Failed to load file.")
        self.status_var.set("Error loading raw file.")
        messagebox.showerror(APP_TITLE, f"Could not read the raw data file:\n\n{err}")

    def _reset_headers(self) -> None:
        if not self.report:
            return
        self.org_var.set(self.report.org_name)
        self.branch_var.set(self.report.branch_name)
        self.district_var.set(self.report.district)
        self.title_var.set(self.report.report_title or "Collection Report")
        self.status_var.set("Header fields reset from raw file.")

    def _refresh_co_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        if not self.report:
            self.selection_summary_var.set("Selected: 0 CO(s)  |  0 rows  |  Total: ₹0")
            return

        sel_cos = 0
        sel_rows = 0
        sel_cash = 0.0
        sel_phone = 0.0
        sel_total = 0.0

        for idx, co in enumerate(self.report.co_names):
            recs = self.report.records_for_co(co)
            cash = sum(r.total_amount for r in recs if is_cash_ledger(r.ledger_name))
            phone = sum(r.total_amount for r in recs if not is_cash_ledger(r.ledger_name) and is_phonepe_ledger(r.ledger_name))
            other = sum(r.total_amount for r in recs if not is_cash_ledger(r.ledger_name) and not is_phonepe_ledger(r.ledger_name))
            tot = cash + phone + other
            checked = self.selected_cos.get(co, True)

            if checked:
                sel_cos += 1
                sel_rows += len(recs)
                sel_cash += cash
                sel_phone += phone
                sel_total += tot

            tags = ["even" if idx % 2 == 0 else "odd"]
            if not checked:
                tags.append("unchecked")

            self.tree.insert(
                "",
                "end",
                iid=co,
                values=(
                    "☑" if checked else "☐",
                    co,
                    len(recs),
                    _fmt_money(cash),
                    _fmt_money(phone),
                    _fmt_money(other),
                    _fmt_money(tot),
                ),
                tags=tuple(tags),
            )

        self.selection_summary_var.set(
            f"Selected: {sel_cos} CO(s)  |  {sel_rows} rows  |  "
            f"Cash: ₹{_fmt_money(sel_cash)}  |  Phone Pay: ₹{_fmt_money(sel_phone)}  |  Total: ₹{_fmt_money(sel_total)}"
        )

    def _on_tree_click(self, event: tk.Event) -> None:
        item = self.tree.identify_row(event.y)
        if not item:
            return
        self.selected_cos[item] = not self.selected_cos.get(item, True)
        self._refresh_co_tree()
        self.tree.selection_set(item)

    def _on_tree_space(self, _event: tk.Event) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        item = sel[0]
        self.selected_cos[item] = not self.selected_cos.get(item, True)
        self._refresh_co_tree()
        self.tree.selection_set(item)

    def _set_all_cos(self, checked: bool) -> None:
        if not self.report:
            return
        for co in self.report.co_names:
            self.selected_cos[co] = checked
        self._refresh_co_tree()

    def _collect_options(self, output_dir: Optional[str] = None) -> ExportOptions:
        out_dir = output_dir or self.output_dir_var.get().strip()
        if not out_dir and self.report:
            out_dir = str(Path(self.report.source_path).parent / "Processed_Reports")
            self.output_dir_var.set(out_dir)

        selected = [co for co, ok in self.selected_cos.items() if ok] if self.report else []
        tpl = self.template_path_var.get().strip() or None

        return ExportOptions(
            output_dir=out_dir,
            mode=MODE_MAP.get(self.mode_var.get(), "separate"),
            selected_cos=selected,
            sort_by=SORT_MAP.get(self.sort_var.get(), "receipt"),
            org_name=self.org_var.get().strip(),
            branch_name=self.branch_var.get().strip(),
            district=self.district_var.get().strip(),
            report_title=self.title_var.get().strip() or "Collection Report",
            include_meta_row6=self.include_meta_row6_var.get(),
            orientation=self.orient_var.get().lower(),
            fit_one_page=self.fit_one_page_var.get(),
            paper_size=self.paper_var.get(),
            template_path=tpl,
        )

    def _persist_prefs(self) -> None:
        self.cfg.update(
            {
                "output_dir": self.output_dir_var.get().strip(),
                "mode": MODE_MAP.get(self.mode_var.get(), "separate"),
                "sort_by": SORT_MAP.get(self.sort_var.get(), "receipt"),
                "paper_size": self.paper_var.get(),
                "orientation": self.orient_var.get(),
                "fit_one_page": self.fit_one_page_var.get(),
                "include_meta_row6": self.include_meta_row6_var.get(),
                "template_path": self.template_path_var.get().strip(),
                "auto_open": self.auto_open_var.get(),
                "open_folder": self.open_folder_var.get(),
                "remember_branch": self.remember_branch_var.get(),
            }
        )
        _save_config(self.cfg)

    def _run_open_temp(self) -> None:
        """Create temporary formatted Excel file(s) using the selected Output Mode and open them in Excel."""
        if self._busy:
            return
        if not self.report:
            messagebox.showwarning(APP_TITLE, "Please select a raw Collection Report file first.")
            return

        temp_dir = Path(tempfile.gettempdir()) / "CollectionReportTemp" / datetime.now().strftime("%Y%m%d_%H%M%S")
        opts = self._collect_options(output_dir=str(temp_dir))
        if not opts.selected_cos:
            messagebox.showwarning(APP_TITLE, "Please select at least one CO Name to open.")
            return

        self._persist_prefs()
        self._set_busy(True, "Opening temporary Excel file(s)...")

        def worker() -> None:
            try:
                files, summaries = generate_reports(
                    self.report,
                    opts,
                    progress_cb=lambda msg: self.after(0, lambda m=msg: self.status_var.set(m)),
                )
                self.after(0, lambda: self._on_process_done(files, summaries, str(temp_dir), force_open=True))
            except Exception as exc:
                self.after(0, lambda: self._on_process_error(str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _run_process(self) -> None:
        if self._busy:
            return
        if not self.report:
            messagebox.showwarning(APP_TITLE, "Please select a raw Collection Report file first.")
            return

        opts = self._collect_options()
        if not opts.selected_cos:
            messagebox.showwarning(APP_TITLE, "Please select at least one CO Name to process.")
            return

        self._persist_prefs()
        self._set_busy(True, "Saving formatted Excel report(s)...")

        def worker() -> None:
            try:
                files, summaries = generate_reports(
                    self.report,
                    opts,
                    progress_cb=lambda msg: self.after(0, lambda m=msg: self.status_var.set(m)),
                )
                self.after(0, lambda: self._on_process_done(files, summaries, opts.output_dir, force_open=False))
            except Exception as exc:
                self.after(0, lambda: self._on_process_error(str(exc)))

        threading.Thread(target=worker, daemon=True).start()

    def _on_process_done(
        self,
        files: list[str],
        summaries: list[dict],
        output_dir: str,
        force_open: bool = False,
    ) -> None:
        self._set_busy(False)
        self.last_output_files = files
        self.last_output_dir = output_dir

        grand_total = round(sum(float(s["total"]) for s in summaries), 2)
        total_rows = sum(int(s["count"]) for s in summaries)
        label = "Opened temp" if force_open else "Saved"

        self.status_var.set(
            f"Done! {label} {len(files)} file(s) ({len(summaries)} CO sheet(s), {total_rows} rows, "
            f"Total ₹{_fmt_money(grand_total)})."
        )

        # Auto-open ALL generated CO file(s) (always for Temp mode, optional for Save mode)
        opened_any = False
        if force_open or self.auto_open_var.get():
            for f in files:
                try:
                    _open_path(f)
                    opened_any = True
                except Exception:
                    pass
        if not force_open and self.open_folder_var.get():
            try:
                _open_path(output_dir)
                opened_any = True
            except Exception:
                pass

        if not opened_any:
            file_list = "\n".join(f"• {Path(f).name}" for f in files)
            messagebox.showinfo(
                APP_TITLE,
                f"Processed {len(summaries)} CO(s), {total_rows} rows.\n"
                f"Grand Total: ₹{_fmt_money(grand_total)}\n"
                f"({amount_to_indian_rupees_words(grand_total)})\n\n"
                f"Saved to:\n{output_dir}\n\n{file_list}",
            )

    def _on_process_error(self, err: str) -> None:
        self._set_busy(False)
        self.status_var.set("Processing failed.")
        messagebox.showerror(APP_TITLE, f"Error while generating Excel report:\n\n{err}")

    def _run_print_preview(self) -> None:
        if not self.report:
            messagebox.showwarning(APP_TITLE, "Please select a raw Collection Report file first.")
            return
        opts = self._collect_options()
        if not opts.selected_cos:
            messagebox.showwarning(APP_TITLE, "Please select at least one CO Name to preview.")
            return
        try:
            html_path = generate_print_html(self.report, opts)
            self.last_output_dir = opts.output_dir
            _open_path(html_path)
            self.status_var.set(f"Opened A4 print preview: {Path(html_path).name}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not create print preview:\n\n{exc}")

    def _open_last_file(self) -> None:
        if self.last_output_files and os.path.isfile(self.last_output_files[0]):
            _open_path(self.last_output_files[0])
        else:
            messagebox.showinfo(APP_TITLE, "No processed file has been created yet in this session.")

    def _open_output_folder(self) -> None:
        folder = self.last_output_dir or self.output_dir_var.get().strip()
        if folder and os.path.isdir(folder):
            _open_path(folder)
        elif folder:
            Path(folder).mkdir(parents=True, exist_ok=True)
            _open_path(folder)
        else:
            messagebox.showinfo(APP_TITLE, "Please load a file or select an output folder first.")

    def _set_busy(self, busy: bool, msg: Optional[str] = None) -> None:
        self._busy = busy
        state = "disabled" if busy else "normal"
        self.btn_open_temp.configure(state=state)
        self.btn_process.configure(state=state)
        self.btn_preview.configure(state=state)
        if busy:
            self.progress.start(12)
        else:
            self.progress.stop()
        if msg:
            self.status_var.set(msg)

    def _on_close(self) -> None:
        self._persist_prefs()
        self.destroy()


def main() -> None:
    _enable_hidpi()
    initial = sys.argv[1] if len(sys.argv) > 1 else None
    app = CollectionReportApp(initial_file=initial)
    app.mainloop()


if __name__ == "__main__":
    main()

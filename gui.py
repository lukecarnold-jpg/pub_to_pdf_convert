"""Tkinter desktop interface for the Publisher to PDF converter."""

from __future__ import annotations

import importlib
import json
import logging
import os
import queue
import subprocess
import sys
import threading
import time
import traceback
from dataclasses import dataclass, field
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from app_settings import SETTINGS_VALIDATORS, app_data_dir, output_record_path, sanitize_settings
from converter import (
    ENGINE_CHOICES,
    LIBREOFFICE_IGNORED_OPTIONS,
    STATUS_DONE,
    STATUS_FAILED,
    STATUS_SKIPPED,
    STATUS_TIMED_OUT,
    INTENT_CHOICES,
    MAX_TIMEOUT_SECONDS,
    PRINT_STYLE_CHOICES,
    CancelledError,
    ConversionSettings,
    ConversionWorker,
    format_exception,
    format_time,
    is_windows,
    iter_pub_files,
    normalize_key,
    output_folder_to_open,
    resolve_engine,
    write_report,
)
from version import APP_VERSION

# Try to import ttkbootstrap for modern Windows 11 styling
try:
    ttk_bootstrap = importlib.import_module("ttkbootstrap")
    HAS_TTKBOOTSTRAP = True
except ImportError:
    ttk_bootstrap = None
    HAS_TTKBOOTSTRAP = False


try:
    sv_ttk = importlib.import_module("sv_ttk")
except ImportError:
    sv_ttk = None

# Optional drag and drop of files/folders onto the file list.
try:
    tkdnd = importlib.import_module("tkinterdnd2")
except ImportError:
    tkdnd = None


def apply_sv_ttk_theme(theme: str) -> None:
    """Apply an sv_ttk theme if the installed version supports it."""
    if sv_ttk is None:
        return

    theme_setter = getattr(sv_ttk, "set_theme", None)
    if not callable(theme_setter):
        return

    try:
        theme_setter(theme)
    except Exception:
        pass


def get_sv_ttk_theme() -> str | None:
    """Return the current sv_ttk theme if the API supports it."""
    if sv_ttk is None:
        return None

    theme_getter = getattr(sv_ttk, "get_theme", None)
    if not callable(theme_getter):
        return None

    try:
        return theme_getter()
    except Exception:
        return None


def is_windows_dark_mode() -> bool:
    if not is_windows():
        return False

    try:
        import winreg

        with winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
        ) as key:
            value, _ = winreg.QueryValueEx(key, "AppsUseLightTheme")

        return value == 0
    except Exception:
        return False


@dataclass(frozen=True)
class ThemeColors:
    background: str
    foreground: str
    field_background: str
    field_foreground: str


def theme_colors(widget: tk.Misc) -> ThemeColors:
    """
    Return the colors of whatever ttk theme is currently active.

    Reading them from ttk.Style (rather than hard-coding a palette) keeps
    plain tk widgets such as tooltips and the log panel matching the theme
    after it is switched at runtime, whichever theming library is in use.
    """
    style = ttk.Style(widget)

    def lookup(style_name: str, option: str, fallback: str) -> str:
        try:
            value = style.lookup(style_name, option)
        except Exception:
            value = ""
        return str(value) if value else fallback

    try:
        default_bg = str(widget.winfo_toplevel().cget("bg"))
    except Exception:
        default_bg = "#f0f0f0"

    background = lookup("TFrame", "background", lookup(".", "background", default_bg))
    foreground = lookup("TLabel", "foreground", lookup(".", "foreground", "#000000"))

    return ThemeColors(
        background=background,
        foreground=foreground,
        field_background=lookup("TEntry", "fieldbackground", background),
        field_foreground=lookup("TEntry", "foreground", foreground),
    )


def open_in_system_viewer(path: Path) -> None:
    """Open a file or folder with the system's default application."""
    if is_windows():
        os.startfile(str(path))
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def resource_path(relative_path: str) -> Path:
    """Get absolute path to resource, works for dev and for PyInstaller."""
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return Path(base_path) / relative_path


class _LogFileHandler(logging.Handler):
    """Sends warnings from the converter to the app's log file."""

    def __init__(self, app: "PublisherPdfGui") -> None:
        super().__init__(level=logging.WARNING)
        self._app = app

    def emit(self, record: logging.LogRecord) -> None:
        try:
            self._app.log_to_file(record.getMessage())
        except Exception:
            pass


class ToolTip:
    """A simple tooltip implementation for tkinter widgets with Windows 11 styling."""

    def __init__(self, widget: tk.Widget, text: str) -> None:
        self.widget = widget
        self.text = text
        self.tip_window: tk.Toplevel | None = None
        self.id: str | None = None
        self.widget.bind("<Enter>", self.enter)
        self.widget.bind("<Leave>", self.leave)
        self.widget.bind("<ButtonPress>", self.leave)

    def enter(self, event=None) -> None:
        self.schedule()

    def leave(self, event=None) -> None:
        self.unschedule()
        self.hidetip()

    def schedule(self) -> None:
        self.unschedule()
        self.id = self.widget.after(500, self.showtip)

    def unschedule(self) -> None:
        id_ = self.id
        self.id = None
        if id_:
            self.widget.after_cancel(id_)

    def showtip(self, event=None) -> None:
        if self.tip_window or not self.text:
            return

        # Calculate tooltip position based on the widget's dimensions and location
        x = self.widget.winfo_rootx() + 25
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 5

        self.tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        
        # Match the active theme, so the tooltip follows runtime theme changes.
        colors = theme_colors(self.widget)

        label = tk.Label(
            tw,
            text=self.text,
            justify=tk.LEFT,
            background=colors.field_background,
            foreground=colors.field_foreground,
            relief=tk.SOLID,
            borderwidth=1,
            font=("Segoe UI", 9) if HAS_TTKBOOTSTRAP else ("TkDefaultFont", 9),
            padx=8,
            pady=6,
        )
        label.pack(ipadx=1)

    def hidetip(self) -> None:
        tw = self.tip_window
        self.tip_window = None
        if tw:
            tw.destroy()


PAUSE_LABEL = "⏸ Pause"
RESUME_LABEL = "▶ Resume"


@dataclass
class FolderScan:
    """A folder scan running in the background. Only one runs at a time."""

    folders: list[Path]
    include_subfolders: bool
    # For a bulk load: where the PDFs go. None when just adding folders.
    bulk_output: Path | None = None
    convert_when_done: bool = False
    # Files already added directly, e.g. dropped together with the folders.
    already_added: int = 0
    cancelled: threading.Event = field(default_factory=threading.Event)


class PublisherPdfGui(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title(f"Publisher to PDF Converter v{APP_VERSION}")
        self.minsize(1100, 800)
        self.geometry("1100x800")

        icon_path = resource_path("icon.ico")
        if icon_path.exists():
            self.iconbitmap(str(icon_path))

        self.files: list[Path] = []
        self.file_keys: set[str] = set()
        self.file_source_roots: dict[str, Path | None] = {}

        self.ui_queue: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.pause_event = threading.Event()
        self.worker: ConversionWorker | None = None
        self._scan: FolderScan | None = None
        self._close_when_stopped = False
        self._run_outputs: list[Path] = []
        # Latest result per file key: {"source", "status", "output", "error"}.
        self._results: dict[str, dict[str, str]] = {}

        self.output_mode = tk.StringVar(value="same_folder")
        self.output_folder = tk.StringVar(value="")

        self.include_subfolders = tk.BooleanVar(value=True)
        self.overwrite_existing = tk.BooleanVar(value=False)
        self.skip_existing = tk.BooleanVar(value=False)
        self.include_document_properties = tk.BooleanVar(value=True)
        self.use_pdfa = tk.BooleanVar(value=False)
        self.show_publisher_window = tk.BooleanVar(value=False)
        self.open_output_folder_var = tk.BooleanVar(value=False)
        self.timeout_seconds = tk.IntVar(value=300)
        self.reuse_publisher = tk.BooleanVar(value=False)

        self.intent_label = tk.StringVar(value="Printing - like desktop/copy-shop print")
        self.engine_label = tk.StringVar(value=next(iter(ENGINE_CHOICES)))
        self.print_style_label = tk.StringVar(value="One page per sheet")

        self.bulk_source_folder = tk.StringVar(value="")
        self.bulk_output_folder = tk.StringVar(value="")
        self.preserve_subfolders = tk.BooleanVar(value=True)
        self._ttkbootstrap_style = None
        self._ttkbootstrap_themes = ["darkly", "flatly", "litera", "minty", "solar", "superhero"]
        # Start on a dark or light theme to match the Windows app setting.
        self._ttkbootstrap_theme_index = 0 if is_windows_dark_mode() else 1

        self.status_text = tk.StringVar(value="Add Publisher files to begin.")
        self.progress_info = tk.StringVar(value="")
        self.start_time = 0.0
        self.pause_start = 0.0
        self.total_paused_time = 0.0

        self._prepare_log_file()
        logging.getLogger("pub_to_pdf_convert").addHandler(_LogFileHandler(self))
        self._load_saved_settings()

        self._build_ui()

        # Apply theme if ttkbootstrap is available
        if HAS_TTKBOOTSTRAP:
            self._apply_ttkbootstrap_theme()
        else:
            apply_sv_ttk_theme("dark" if is_windows_dark_mode() else "light")

        self._apply_theme_colors()
        self._fit_to_content()

        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self._drain_ui_queue)

        self.log_line(f"--- Application started (v{APP_VERSION}) ---")

    def _fit_to_content(self) -> None:
        """
        Open large enough to show everything. How much that takes depends on
        the theme, fonts and display scaling, so measure it, but never ask for
        more than the screen has.
        """
        self.update_idletasks()
        screen_width = self.winfo_screenwidth()
        # Leave room for the title bar and the taskbar (or menu bar and Dock).
        screen_height = self.winfo_screenheight() - 120

        min_width = min(max(1100, self.winfo_reqwidth()), screen_width)
        min_height = min(self.winfo_reqheight(), screen_height)
        # Open a little taller than the minimum where there is room, for a
        # longer file list and log.
        height = min(max(min_height, 900), screen_height)

        self.minsize(min_width, min_height)
        # Near the top of the screen, so the bottom isn't pushed off it.
        self.geometry(f"{min_width}x{height}+{(screen_width - min_width) // 2}+30")

    def _apply_theme_colors(self) -> None:
        """Recolor the plain tk widgets that ttk themes don't style themselves."""
        colors = theme_colors(self)

        try:
            self.configure(bg=colors.background)
            self.log.configure(
                background=colors.field_background,
                foreground=colors.field_foreground,
                insertbackground=colors.field_foreground,
            )
        except tk.TclError:
            pass

    def _apply_ttkbootstrap_theme(self) -> None:
        """Apply ttkbootstrap theme for modern Windows 11 look."""
        if HAS_TTKBOOTSTRAP:
            style_cls = getattr(ttk_bootstrap, "Style", None)
            if style_cls is None:
                return

            try:
                self._ttkbootstrap_style = style_cls(theme=self._ttkbootstrap_themes[self._ttkbootstrap_theme_index])
            except Exception:
                self._ttkbootstrap_style = style_cls()

    # -----------------------------------------------------------------------
    # UI construction
    # -----------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=16)
        root.pack(fill=tk.BOTH, expand=True)

        # Only the file list (row 2) and the log (row 6) stretch and shrink, so
        # the options, buttons and progress stay visible on a small screen.
        root.columnconfigure(0, weight=1)
        root.rowconfigure(2, weight=1, minsize=110)
        root.rowconfigure(6, weight=1)

        manual_frame = ttk.LabelFrame(root, text="Manual file selection", padding=12)
        manual_frame.grid(row=0, sticky="ew", pady=(0, 10))

        manual_row = ttk.Frame(manual_frame)
        manual_row.pack(fill=tk.X)

        ttk.Button(
            manual_row,
            text="Add .pub files",
            command=self.add_files,
        ).pack(side=tk.LEFT, padx=(0, 6))

        ttk.Button(
            manual_row,
            text="Add folder",
            command=self.add_folder,
        ).pack(side=tk.LEFT, padx=(0, 6))

        incl_sub_chk = ttk.Checkbutton(
            manual_row,
            text="Include subfolders",
            variable=self.include_subfolders,
        )
        incl_sub_chk.pack(side=tk.LEFT, padx=(12, 0))
        ToolTip(incl_sub_chk, "When adding a folder, search inside its subfolders too.")

        ttk.Button(
            manual_row,
            text="Remove selected",
            command=self.remove_selected,
        ).pack(side=tk.LEFT, padx=(20, 6))

        ttk.Button(
            manual_row,
            text="Clear list",
            command=self.clear_files,
        ).pack(side=tk.LEFT, padx=(0, 0))

        bulk_frame = ttk.LabelFrame(root, text="Bulk folder conversion", padding=12)
        bulk_frame.grid(row=1, sticky="ew", pady=(0, 10))

        bulk_input_row = ttk.Frame(bulk_frame)
        bulk_input_row.pack(fill=tk.X)

        ttk.Label(
            bulk_input_row,
            text="Input folder:",
            width=14,
        ).pack(side=tk.LEFT)

        ttk.Entry(
            bulk_input_row,
            textvariable=self.bulk_source_folder,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(8, 6))

        ttk.Button(
            bulk_input_row,
            text="Browse",
            command=self.choose_bulk_source_folder,
        ).pack(side=tk.LEFT)

        bulk_output_row = ttk.Frame(bulk_frame)
        bulk_output_row.pack(fill=tk.X, pady=(8, 0))

        ttk.Label(
            bulk_output_row,
            text="Output folder:",
            width=14,
        ).pack(side=tk.LEFT)

        ttk.Entry(
            bulk_output_row,
            textvariable=self.bulk_output_folder,
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(8, 6))

        ttk.Button(
            bulk_output_row,
            text="Browse",
            command=self.choose_bulk_output_folder,
        ).pack(side=tk.LEFT)

        bulk_options_row = ttk.Frame(bulk_frame)
        bulk_options_row.pack(fill=tk.X, pady=(8, 0))

        bulk_incl_sub_chk = ttk.Checkbutton(
            bulk_options_row,
            text="Include subfolders",
            variable=self.include_subfolders,
        )
        bulk_incl_sub_chk.pack(side=tk.LEFT)
        ToolTip(bulk_incl_sub_chk, "Search inside subfolders of the input folder.")

        bulk_pres_sub_chk = ttk.Checkbutton(
            bulk_options_row,
            text="Preserve subfolder structure in output",
            variable=self.preserve_subfolders,
        )
        bulk_pres_sub_chk.pack(side=tk.LEFT, padx=(20, 0))
        ToolTip(bulk_pres_sub_chk, "Replicate the input folder's structure in the output directory.")

        ttk.Button(
            bulk_options_row,
            text="Load for bulk conversion",
            command=self.load_bulk_folder,
        ).pack(side=tk.LEFT, padx=(20, 6))

        ttk.Button(
            bulk_options_row,
            text="Load and convert now",
            command=self.convert_bulk_folder_now,
        ).pack(side=tk.LEFT, padx=(0, 6))

        self.cancel_scan_btn = ttk.Button(
            bulk_options_row,
            text="Cancel scan",
            command=self.cancel_scan,
            state=tk.DISABLED,
        )
        self.cancel_scan_btn.pack(side=tk.LEFT)
        ToolTip(self.cancel_scan_btn, "Stop looking for files. The current list is kept.")

        list_frame = ttk.LabelFrame(root, text="Files to convert", padding=8)
        list_frame.grid(row=2, sticky="nsew", pady=(0, 10))

        tree_frame = ttk.Frame(list_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(
            tree_frame,
            columns=("file", "folder", "status", "output"),
            show="headings",
            height=6,  # rows it needs at least; it grows with the window
        )

        self.tree.heading(
            "file",
            text="Publisher file",
            command=lambda c="file": self._sort_treeview(c, False),
        )
        self.tree.heading(
            "folder",
            text="Folder",
            command=lambda c="folder": self._sort_treeview(c, False),
        )
        self.tree.heading(
            "status",
            text="Status",
            command=lambda c="status": self._sort_treeview(c, False),
        )

        self.tree.heading(
            "output",
            text="PDF",
            command=lambda c="output": self._sort_treeview(c, False),
        )

        self.tree.column("file", width=260, anchor=tk.W)
        self.tree.column("folder", width=380, anchor=tk.W)
        self.tree.column("status", width=100, anchor=tk.CENTER)
        self.tree.column("output", width=300, anchor=tk.W)

        self.tree.bind("<Double-1>", self._open_selected_pdf)
        ToolTip(
            self.tree,
            "Double-click a converted file to open its PDF."
            + (" Drop .pub files or folders here to add them." if tkdnd else ""),
        )
        self._enable_drag_and_drop()

        tree_scroll = ttk.Scrollbar(
            tree_frame,
            orient=tk.VERTICAL,
            command=self.tree.yview,
        )

        self.tree.configure(yscrollcommand=tree_scroll.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        options = ttk.LabelFrame(root, text="PDF output options", padding=12)
        options.grid(row=3, sticky="ew", pady=(0, 10))

        output_row = ttk.Frame(options)
        output_row.pack(fill=tk.X)

        same_folder_radio = ttk.Radiobutton(
            output_row,
            text="Save PDFs beside each .pub file",
            variable=self.output_mode,
            value="same_folder",
            command=self._sync_output_controls,
        )
        same_folder_radio.pack(side=tk.LEFT)
        ToolTip(same_folder_radio, "Each PDF will be saved in the same folder as its original Publisher file.")

        chosen_folder_radio = ttk.Radiobutton(
            output_row,
            text="Save all PDFs in this folder:",
            variable=self.output_mode,
            value="chosen_folder",
            command=self._sync_output_controls,
        )
        chosen_folder_radio.pack(side=tk.LEFT, padx=(20, 6))
        ToolTip(chosen_folder_radio, "All PDFs will be saved into the single folder chosen below.")

        self.output_entry = ttk.Entry(
            output_row,
            textvariable=self.output_folder,
        )
        self.output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.browse_output_btn = ttk.Button(
            output_row,
            text="Browse",
            command=self.choose_output_folder,
        )
        self.browse_output_btn.pack(side=tk.LEFT, padx=(6, 0))

        format_row = ttk.Frame(options)
        format_row.pack(fill=tk.X, pady=(10, 0))

        ttk.Label(format_row, text="Quality intent:").pack(side=tk.LEFT)

        self.intent_combo = ttk.Combobox(
            format_row,
            textvariable=self.intent_label,
            values=list(INTENT_CHOICES.keys()),
            state="readonly",
            width=38,
        )
        self.intent_combo.pack(side=tk.LEFT, padx=(6, 16))
        ToolTip(self.intent_combo, "Select the quality and file size balance for the output PDF.")

        ttk.Label(format_row, text="Print style:").pack(side=tk.LEFT)

        self.print_style_combo = ttk.Combobox(
            format_row,
            textvariable=self.print_style_label,
            values=list(PRINT_STYLE_CHOICES.keys()),
            state="readonly",
            width=30,
        )
        self.print_style_combo.pack(side=tk.LEFT, padx=(6, 16))
        ToolTip(self.print_style_combo, "How the pages should be formatted on the output PDF sheets.")

        ttk.Label(format_row, text="Per-file timeout (s):").pack(side=tk.LEFT)

        self.timeout_spinbox = ttk.Spinbox(
            format_row,
            from_=0,
            to=MAX_TIMEOUT_SECONDS,
            increment=30,
            textvariable=self.timeout_seconds,
            width=6,
        )
        self.timeout_spinbox.pack(side=tk.LEFT, padx=(6, 0))
        ToolTip(
            self.timeout_spinbox,
            "If a single file doesn't finish within this many seconds "
            "(e.g. Publisher is stuck on a dialog), it is force-closed and "
            "marked failed so the rest of the batch can continue. Set to 0 "
            "to disable the timeout.",
        )

        engine_row = ttk.Frame(options)
        engine_row.pack(fill=tk.X, pady=(10, 0))

        ttk.Label(engine_row, text="Converter:").pack(side=tk.LEFT)

        self.engine_combo = ttk.Combobox(
            engine_row,
            textvariable=self.engine_label,
            values=list(ENGINE_CHOICES.keys()),
            state="readonly",
            width=46,
        )
        self.engine_combo.pack(side=tk.LEFT, padx=(6, 0))
        ToolTip(
            self.engine_combo,
            "Microsoft Publisher gives the most faithful PDFs. LibreOffice is free "
            "and works without Publisher, but complex layouts may not match "
            f"exactly, and it ignores {LIBREOFFICE_IGNORED_OPTIONS}.",
        )

        show_pub_chk = ttk.Checkbutton(
            engine_row,
            text="Show Publisher window while converting",
            variable=self.show_publisher_window,
        )
        show_pub_chk.pack(side=tk.LEFT, padx=(20, 0))
        ToolTip(show_pub_chk, "Make the Microsoft Publisher application window visible during conversion.")

        reuse_chk = ttk.Checkbutton(
            engine_row,
            text="Reuse Publisher between files (faster)",
            variable=self.reuse_publisher,
        )
        reuse_chk.pack(side=tk.LEFT, padx=(20, 0))
        ToolTip(
            reuse_chk,
            "Keep one Publisher running for the whole batch instead of starting "
            "it for every file. Much faster for large batches. Publisher is "
            "restarted automatically after any failure and every "
            "25 files.",
        )

        checks = ttk.Frame(options)
        checks.pack(fill=tk.X, pady=(10, 0))

        overwrite_chk = ttk.Checkbutton(
            checks,
            text="Overwrite existing PDFs",
            variable=self.overwrite_existing,
            command=self._on_overwrite_toggled,
        )
        overwrite_chk.pack(side=tk.LEFT)
        ToolTip(overwrite_chk, "Replace existing PDFs. If unchecked, new files will be numbered automatically.")

        skip_chk = ttk.Checkbutton(
            checks,
            text="Skip files that already have a PDF",
            variable=self.skip_existing,
            command=self._on_skip_toggled,
        )
        skip_chk.pack(side=tk.LEFT, padx=(20, 0))
        ToolTip(skip_chk, "Leave alone any file whose PDF already exists. Useful for re-running an archive.")

        incl_props_chk = ttk.Checkbutton(
            checks,
            text="Include document properties",
            variable=self.include_document_properties,
        )
        incl_props_chk.pack(side=tk.LEFT, padx=(20, 0))
        ToolTip(incl_props_chk, "Include metadata such as title and author in the output PDF.")

        pdfa_chk = ttk.Checkbutton(
            checks,
            text="PDF/A compatible",
            variable=self.use_pdfa,
        )
        pdfa_chk.pack(side=tk.LEFT, padx=(20, 0))
        ToolTip(pdfa_chk, "Create a PDF/A compliant document suitable for long-term archiving.")

        action_row = ttk.Frame(root)
        action_row.grid(row=4, sticky="ew", pady=(0, 8))

        self.start_btn = ttk.Button(
            action_row,
            text="▶ Convert to PDF",
            command=self.start_conversion,
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.pause_btn = ttk.Button(
            action_row,
            text=PAUSE_LABEL,
            command=self.toggle_pause,
            state=tk.DISABLED,
        )
        self.pause_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.stop_btn = ttk.Button(
            action_row,
            text="⏹ Stop",
            command=self.stop_conversion,
            state=tk.DISABLED,
        )
        self.stop_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.retry_btn = ttk.Button(
            action_row,
            text="↻ Retry failed",
            command=self.retry_failed,
            state=tk.DISABLED,
        )
        self.retry_btn.pack(side=tk.LEFT, padx=(0, 0))
        ToolTip(
            self.retry_btn,
            "Re-run conversion only for the files that failed or timed out in the last run.",
        )

        self.report_btn = ttk.Button(
            action_row,
            text="🗎 Save report",
            command=self.save_report,
            state=tk.DISABLED,
        )
        self.report_btn.pack(side=tk.LEFT, padx=(6, 0))
        ToolTip(
            self.report_btn,
            "Save a CSV listing every converted file with its status, PDF path and any error.",
        )

        open_folder_chk = ttk.Checkbutton(
            action_row,
            text="Open folder when finished",
            variable=self.open_output_folder_var,
        )
        open_folder_chk.pack(side=tk.LEFT, padx=(16, 0))
        ToolTip(open_folder_chk, "Automatically open the folder containing the converted PDFs after the batch finishes.")

        ttk.Label(
            action_row,
            textvariable=self.status_text,
        ).pack(side=tk.LEFT, padx=(16, 0))

        if HAS_TTKBOOTSTRAP or sv_ttk is not None:
            ttk.Button(
                action_row,
                text="🌓 Theme",
                command=self.toggle_theme,
            ).pack(side=tk.RIGHT, padx=(0, 0))

        progress_frame = ttk.Frame(root)
        progress_frame.grid(row=5, sticky="ew", pady=(0, 10))

        self.progress = ttk.Progressbar(
            progress_frame,
            orient=tk.HORIZONTAL,
            mode="determinate",
        )
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True)

        ttk.Label(
            progress_frame,
            textvariable=self.progress_info,
            anchor=tk.E,
            width=30,
        ).pack(side=tk.RIGHT, padx=(10, 0))

        log_frame = ttk.LabelFrame(root, text="Log", padding=8)
        log_frame.grid(row=6, sticky="nsew")

        self.log = tk.Text(
            log_frame,
            height=6,  # lines it needs at least; it grows with the window
            wrap=tk.WORD,
            font=("Consolas", 9),
            state=tk.DISABLED,
        )
        self.log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        log_scroll = ttk.Scrollbar(
            log_frame,
            orient=tk.VERTICAL,
            command=self.log.yview,
        )
        log_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        self.log.configure(yscrollcommand=log_scroll.set)

        self._sync_output_controls()

    # -----------------------------------------------------------------------
    # Basic UI helpers
    # -----------------------------------------------------------------------

    def toggle_theme(self) -> None:
        if HAS_TTKBOOTSTRAP:
            if self._ttkbootstrap_style is None:
                self._apply_ttkbootstrap_theme()

            if self._ttkbootstrap_style is None:
                messagebox.showwarning("Theme error", "Could not initialize ttkbootstrap themes.")
                return

            self._ttkbootstrap_theme_index = (
                self._ttkbootstrap_theme_index + 1
            ) % len(self._ttkbootstrap_themes)
            next_theme = self._ttkbootstrap_themes[self._ttkbootstrap_theme_index]

            try:
                self._ttkbootstrap_style.theme_use(next_theme)
                self._apply_theme_colors()
                self.status_text.set(f"Theme: {next_theme}")
            except Exception as exc:
                messagebox.showwarning("Theme error", f"Could not switch theme:\n\n{exc}")
            return

        current_theme = get_sv_ttk_theme()
        if current_theme is None:
            return

        apply_sv_ttk_theme("light" if current_theme == "dark" else "dark")
        self._apply_theme_colors()

    def _on_overwrite_toggled(self) -> None:
        if self.overwrite_existing.get():
            self.skip_existing.set(False)

    def _on_skip_toggled(self) -> None:
        if self.skip_existing.get():
            self.overwrite_existing.set(False)

    def is_conversion_running(self) -> bool:
        return self.worker is not None and self.worker.is_alive()

    def _sync_output_controls(self) -> None:
        state = tk.NORMAL if self.output_mode.get() == "chosen_folder" else tk.DISABLED
        self.output_entry.configure(state=state)
        self.browse_output_btn.configure(state=state)

    _MAX_LOG_PANEL_LINES = 5000

    def log_line(self, text: str) -> None:
        self.log.configure(state=tk.NORMAL)
        self.log.insert(tk.END, text + "\n")

        # Keep the panel responsive on very large batches; the full history
        # is still in the log file.
        line_count = int(self.log.index("end-1c").split(".")[0])
        if line_count > self._MAX_LOG_PANEL_LINES:
            self.log.delete("1.0", f"{line_count - self._MAX_LOG_PANEL_LINES + 1}.0")

        self.log.see(tk.END)
        self.log.configure(state=tk.DISABLED)
        self.log_to_file(text)

    def log_to_file(self, text: str) -> None:
        if self._log_file_path is not None:
            try:
                timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
                with open(self._log_file_path, "a", encoding="utf-8") as handle:
                    handle.write(f"[{timestamp}] {text}\n")
            except Exception:
                pass

    def on_close(self) -> None:
        if self.is_conversion_running():
            if not messagebox.askyesno(
                "Conversion in progress",
                "A conversion is still running.\n\n"
                "Stop it and close the app? The file currently being "
                "converted will be abandoned.",
            ):
                return

            self._close_when_stopped = True
            self.stop_conversion()
            return

        self.cancel_scan()
        self._save_settings()
        self.destroy()

    # -----------------------------------------------------------------------
    # Persistence: a log file and remembered settings under app_data_dir()
    # -----------------------------------------------------------------------

    _MAX_LOG_BYTES = 2 * 1024 * 1024

    def _prepare_log_file(self) -> None:
        """
        Open (rotating if it has grown too large) a persistent log file so
        conversion history survives after the app window is closed.
        """
        self._log_file_path: Path | None = None

        try:
            log_dir = app_data_dir()
            log_dir.mkdir(parents=True, exist_ok=True)
            log_path = log_dir / "log.txt"

            if log_path.exists() and log_path.stat().st_size > self._MAX_LOG_BYTES:
                rotated_path = log_dir / "log.txt.old"
                rotated_path.unlink(missing_ok=True)
                log_path.rename(rotated_path)

            self._log_file_path = log_path
        except Exception:
            self._log_file_path = None

    def _settings_path(self) -> Path:
        return app_data_dir() / "settings.json"

    def _load_saved_settings(self) -> None:
        """Restore the last-used settings, if any were saved previously."""
        try:
            data = json.loads(self._settings_path().read_text(encoding="utf-8"))
        except Exception:
            return

        for key, value in sanitize_settings(data).items():
            try:
                getattr(self, key).set(value)
            except Exception:
                pass

    def _save_settings(self) -> None:
        """Persist the current settings for next launch. Best-effort only."""
        data = {}

        for key in SETTINGS_VALIDATORS:
            try:
                data[key] = getattr(self, key).get()
            except Exception:
                pass

        try:
            path = self._settings_path()
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps(data, indent=2), encoding="utf-8")
        except Exception:
            pass

    def report_callback_exception(self, exc, val, tb) -> None:
        """
        Handle exceptions raised inside Tkinter callbacks (button commands,
        event bindings, `after()` timers).

        Tkinter's default implementation prints the traceback to stderr, but
        the packaged EXE is built with --windowed (no console), so without
        this override a bug in a callback would fail silently with no
        feedback to the user.
        """
        message = format_exception(val) if val else str(exc)
        details = "".join(traceback.format_exception(exc, val, tb))

        try:
            self.log_line(f"UNHANDLED ERROR: {message}")
            self.log_line(details)
        except Exception:
            pass

        try:
            messagebox.showerror("Unexpected error", message)
        except Exception:
            pass

    # -----------------------------------------------------------------------
    # File list management
    # -----------------------------------------------------------------------

    def _sort_treeview(self, col: str, reverse: bool) -> None:
        """Sort treeview content when clicking on a column header."""
        data = [(self.tree.set(child, col), child) for child in self.tree.get_children("")]

        # Sort based on column data, case-insensitively
        data.sort(key=lambda t: str(t[0]).lower(), reverse=reverse)

        for index, (_, child) in enumerate(data):
            self.tree.move(child, "", index)

        # Reverse the sort direction for the next click
        self.tree.heading(col, command=lambda c=col: self._sort_treeview(c, not reverse))

    def _list_is_locked(self) -> bool:
        """True (after telling the user why) if the file list can't change now."""
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "You cannot change the file list while conversion is running.",
            )
            return True

        if self._scan is not None:
            messagebox.showinfo(
                "Scan in progress",
                "Wait for the folder scan to finish, or click Cancel scan.",
            )
            return True

        return False

    def add_path(self, path: Path, source_root: Path | None = None) -> bool:
        path = path.resolve()

        if path.suffix.lower() != ".pub":
            return False

        if not path.is_file():
            return False

        if path.name.startswith("~$"):
            return False

        return self._add_checked_path(path, source_root)

    def _add_checked_path(self, path: Path, source_root: Path | None) -> bool:
        """Add a resolved .pub path without touching the disk again."""
        key = normalize_key(path)

        if key in self.file_keys:
            return False

        self.file_keys.add(key)
        self.files.append(path)
        self.file_source_roots[key] = source_root

        self.tree.insert(
            "",
            tk.END,
            iid=key,
            values=(path.name, str(path.parent), "Ready", ""),
        )

        return True

    def add_files(self) -> None:
        if self._list_is_locked():
            return

        filenames = filedialog.askopenfilenames(
            title="Select Microsoft Publisher files",
            filetypes=[("Publisher files", "*.pub"), ("All files", "*.*")],
        )

        added = sum(1 for name in filenames if self.add_path(Path(name), source_root=None))

        if added:
            self.status_text.set(f"Added {added} file(s).")
        else:
            self.status_text.set("No new .pub files were added.")

    def add_folder(self) -> None:
        if self._list_is_locked():
            return

        folder = filedialog.askdirectory(title="Select folder containing Publisher files")

        if not folder:
            return

        self._start_scan(FolderScan([Path(folder).resolve()], self.include_subfolders.get()))

    def _start_scan(self, scan: FolderScan) -> None:
        """
        Find the .pub files in folders on a background thread, so a slow or
        network folder can't freeze the window. The outcome comes back on the
        UI queue and is handled by _finish_scan.
        """
        self._scan = scan
        self.start_btn.configure(state=tk.DISABLED)
        self.retry_btn.configure(state=tk.DISABLED)
        self.cancel_scan_btn.configure(state=tk.NORMAL)
        self.status_text.set("Scanning for .pub files...")

        def report_skipped(exc: OSError) -> None:
            self.ui_queue.put(("log", f"Skipped unreadable folder: {exc.filename} ({exc.strerror or exc})"))

        def run() -> None:
            found: list[tuple[Path, Path]] = []
            errors: list[str] = []

            for folder in scan.folders:
                try:
                    for path in iter_pub_files(
                        folder,
                        scan.include_subfolders,
                        on_error=report_skipped,
                        should_stop=scan.cancelled.is_set,
                    ):
                        if scan.cancelled.is_set():
                            return

                        # Resolved here because it can be slow on a network.
                        path = path.resolve()

                        if path.is_file():
                            found.append((path, folder))
                except CancelledError:
                    return
                except Exception as exc:
                    errors.append(f"{folder}:\n{exc}")

            self.ui_queue.put(("scan_done", scan, found, errors))

        threading.Thread(target=run, daemon=True).start()

    def _end_scan(self) -> None:
        self._scan = None
        self.start_btn.configure(state=tk.NORMAL)
        self.cancel_scan_btn.configure(state=tk.DISABLED)
        self._update_retry_button()

    def cancel_scan(self) -> None:
        """Abandon the scan at once, even if the thread is stuck on a slow folder."""
        if self._scan is None:
            return

        self._scan.cancelled.set()
        self._end_scan()
        self.status_text.set("Scan cancelled.")

    def _finish_scan(self, scan: FolderScan, found: list[tuple[Path, Path]], errors: list[str]) -> None:
        if scan is not self._scan:
            return  # Cancelled after it had already finished.

        self._end_scan()

        if errors:
            messagebox.showerror("Folder scan error", "Could not scan:\n\n" + "\n\n".join(errors))

        if scan.bulk_output is not None:
            self._finish_bulk_load(scan, found, failed=bool(errors))
            return

        added = scan.already_added + sum(self._add_checked_path(path, folder) for path, folder in found)
        self.status_text.set(f"Added {added} file(s)." if added else "No new .pub files were added.")

    def add_paths(self, paths: list[str]) -> None:
        """Queue dropped or command-line paths: .pub files and folders."""
        if self.is_conversion_running():
            self.status_text.set("Can't add files while a conversion is running.")
            return

        if self._scan is not None:
            self.status_text.set("Can't add files while a folder scan is running.")
            return

        added = 0
        folders: list[Path] = []

        for raw in paths:
            path = Path(raw)

            if path.is_dir():
                folders.append(path.resolve())
            elif self.add_path(path, source_root=None):
                added += 1

        if folders:
            self._start_scan(FolderScan(folders, self.include_subfolders.get(), already_added=added))
        elif added:
            self.status_text.set(f"Added {added} file(s).")
        else:
            self.status_text.set("No new .pub files were added.")

    def remove_selected(self) -> None:
        if self._list_is_locked():
            return

        selected = list(self.tree.selection())

        for key in selected:
            self.tree.delete(key)
            self.file_keys.discard(key)
            self.file_source_roots.pop(key, None)
            self._results.pop(key, None)

        self.files = [p for p in self.files if normalize_key(p) in self.file_keys]

        self.status_text.set(f"Removed {len(selected)} file(s).")

    def clear_files(self) -> None:
        if self._list_is_locked():
            return

        self._clear_list()
        self.status_text.set("File list cleared.")

    def _clear_list(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)

        self.files.clear()
        self.file_keys.clear()
        self.file_source_roots.clear()
        self._results.clear()
        self.report_btn.configure(state=tk.DISABLED)
        self._update_retry_button()

    # -----------------------------------------------------------------------
    # Folder choosing
    # -----------------------------------------------------------------------

    def choose_output_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select output folder")

        if folder:
            self.output_folder.set(folder)
            self.output_mode.set("chosen_folder")
            self._sync_output_controls()

    def choose_bulk_source_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select folder containing Publisher files")

        if folder:
            self.bulk_source_folder.set(folder)

    def choose_bulk_output_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select folder for converted PDFs")

        if folder:
            self.bulk_output_folder.set(folder)

    # -----------------------------------------------------------------------
    # Bulk folder conversion
    # -----------------------------------------------------------------------

    def load_bulk_folder(self, convert_when_done: bool = False) -> None:
        """
        Load every .pub file from the chosen input folder and configure the app
        to save PDFs into the chosen output folder. The folder is scanned in
        the background; the current list is replaced only if that succeeds.
        """
        if self._list_is_locked():
            return

        source_raw = self.bulk_source_folder.get().strip()
        output_raw = self.bulk_output_folder.get().strip()

        if not source_raw:
            messagebox.showerror(
                "Input folder required",
                "Choose the folder containing your .pub files.",
            )
            return

        if not output_raw:
            messagebox.showerror(
                "Output folder required",
                "Choose the folder where PDFs should be saved.",
            )
            return

        try:
            source_folder = Path(source_raw).expanduser().resolve()
            output_folder = Path(output_raw).expanduser().resolve()
        except Exception as exc:
            messagebox.showerror(
                "Folder error",
                f"Could not read one of the selected folders:\n\n{exc}",
            )
            return

        if not source_folder.exists() or not source_folder.is_dir():
            messagebox.showerror(
                "Invalid input folder",
                "The selected input folder does not exist or is not a folder.",
            )
            return

        try:
            output_folder.mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            messagebox.showerror(
                "Output folder error",
                f"Could not create the output folder:\n\n{exc}",
            )
            return

        if normalize_key(source_folder) == normalize_key(output_folder):
            answer = messagebox.askyesno(
                "Same folder selected",
                "The input and output folders are the same.\n\n"
                "This is allowed, but for bulk conversion you probably want "
                "a different output folder.\n\n"
                "Continue anyway?",
            )

            if not answer:
                return

        self._start_scan(
            FolderScan(
                [source_folder],
                self.include_subfolders.get(),
                bulk_output=output_folder,
                convert_when_done=convert_when_done,
            )
        )

    def _finish_bulk_load(self, scan: FolderScan, found: list[tuple[Path, Path]], failed: bool) -> None:
        source_folder = scan.folders[0]

        if failed:
            self.status_text.set("Bulk folder not loaded. The file list is unchanged.")
            return

        if not found:
            self.status_text.set("No .pub files found. The file list is unchanged.")
            messagebox.showinfo(
                "No files found",
                "No .pub files were found in the selected input folder.",
            )
            return

        self._clear_list()
        added = sum(self._add_checked_path(path, folder) for path, folder in found)

        self.output_mode.set("chosen_folder")
        self.output_folder.set(str(scan.bulk_output))
        self._sync_output_controls()

        self.status_text.set(f"Loaded {added} .pub file(s) for bulk conversion.")
        self.log_line("--- Bulk folder loaded ---")
        self.log_line(f"Input folder: {source_folder}")
        self.log_line(f"Output folder: {scan.bulk_output}")
        self.log_line(f"Include subfolders: {'ON' if scan.include_subfolders else 'OFF'}")
        self.log_line(
            f"Preserve subfolder structure: "
            f"{'ON' if self.preserve_subfolders.get() else 'OFF'}"
        )

        if scan.convert_when_done:
            self.start_conversion()

    def convert_bulk_folder_now(self) -> None:
        self.load_bulk_folder(convert_when_done=True)

    # -----------------------------------------------------------------------
    # Conversion settings
    # -----------------------------------------------------------------------

    def current_settings(self) -> ConversionSettings | None:
        mode = self.output_mode.get()
        folder = None

        if mode == "chosen_folder":
            raw = self.output_folder.get().strip()

            if not raw:
                messagebox.showerror(
                    "Output folder required",
                    "Choose an output folder, or save PDFs beside each .pub file.",
                )
                return None

            try:
                folder = Path(raw).expanduser().resolve()
                folder.mkdir(parents=True, exist_ok=True)
            except Exception as exc:
                messagebox.showerror(
                    "Output folder error",
                    f"Could not create output folder:\n\n{exc}",
                )
                return None

        try:
            timeout_seconds = int(self.timeout_seconds.get())
        except (tk.TclError, ValueError):
            messagebox.showerror(
                "Invalid timeout",
                "Per-file timeout must be a whole number of seconds.",
            )
            return None

        if timeout_seconds < 0:
            messagebox.showerror(
                "Invalid timeout",
                "Per-file timeout cannot be negative. Use 0 to disable it.",
            )
            return None

        if timeout_seconds > MAX_TIMEOUT_SECONDS:
            messagebox.showerror(
                "Invalid timeout",
                f"Per-file timeout cannot be more than {MAX_TIMEOUT_SECONDS} seconds.",
            )
            return None

        if self.overwrite_existing.get() and self.skip_existing.get():
            messagebox.showerror(
                "Conflicting options",
                "Choose either Overwrite existing PDFs or Skip files that already have a PDF, not both.",
            )
            return None

        return ConversionSettings(
            output_mode=mode,
            output_folder=folder,
            overwrite_existing=self.overwrite_existing.get(),
            include_document_properties=self.include_document_properties.get(),
            use_pdfa=self.use_pdfa.get(),
            show_publisher_window=self.show_publisher_window.get(),
            intent=INTENT_CHOICES[self.intent_label.get()],
            print_style=PRINT_STYLE_CHOICES[self.print_style_label.get()],
            preserve_subfolders=self.preserve_subfolders.get(),
            timeout_seconds=timeout_seconds,
            reuse_publisher=self.reuse_publisher.get(),
            engine=ENGINE_CHOICES[self.engine_label.get()],
            skip_existing=self.skip_existing.get(),
        )

    # -----------------------------------------------------------------------
    # Conversion controls
    # -----------------------------------------------------------------------

    def start_conversion(self, files: list[Path] | None = None) -> None:
        if self.is_conversion_running() or self._scan is not None:
            return

        # Check up front that the chosen converter is available, so the user
        # gets a clear message instead of a batch of failures.
        try:
            resolve_engine(ENGINE_CHOICES[self.engine_label.get()])
        except RuntimeError as exc:
            messagebox.showerror("Can't convert", str(exc))
            return

        files_to_convert = list(files) if files is not None else list(self.files)

        if not files_to_convert:
            messagebox.showinfo("No files", "Add one or more .pub files first.")
            return

        settings = self.current_settings()

        if settings is None:
            return

        for path in files_to_convert:
            key = normalize_key(path)

            if self.tree.exists(key):
                self.tree.set(key, "status", "Queued")
                self.tree.set(key, "output", "")

        self.cancel_event.clear()
        self.pause_event.clear()
        self._run_outputs = []
        self.total_paused_time = 0.0
        self.pause_start = 0.0
        self.progress.configure(value=0, maximum=len(files_to_convert))
        self.progress_info.set("")
        self.start_time = time.time()
        self.start_btn.configure(state=tk.DISABLED)
        self.pause_btn.configure(state=tk.NORMAL, text=PAUSE_LABEL)
        self.stop_btn.configure(state=tk.NORMAL)
        self.retry_btn.configure(state=tk.DISABLED)
        self.status_text.set("Converting...")
        self.log_line("--- Conversion started ---")

        self.worker = ConversionWorker(
            files_to_convert,
            dict(self.file_source_roots),
            settings,
            self.ui_queue,
            self.cancel_event,
            self.pause_event,
            record_path=output_record_path(),
        )
        self.worker.start()
        self.after(1000, self._tick_progress_info)

    def retry_failed(self) -> None:
        if self.is_conversion_running():
            return

        retry_keys = {
            key
            for key in self.tree.get_children()
            if self.tree.set(key, "status") in (STATUS_FAILED, STATUS_TIMED_OUT)
        }

        retry_files = [path for path in self.files if normalize_key(path) in retry_keys]

        if not retry_files:
            messagebox.showinfo(
                "Nothing to retry",
                "There are no failed or timed-out files to retry.",
            )
            return

        self.start_conversion(files=retry_files)

    def stop_conversion(self) -> None:
        self.cancel_event.set()
        self.pause_event.clear()  # Ensure the worker is unblocked if paused
        self.status_text.set("Stopping...")
        self.stop_btn.configure(state=tk.DISABLED)
        self.pause_btn.configure(state=tk.DISABLED)

    def toggle_pause(self) -> None:
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.total_paused_time += time.time() - self.pause_start
            self.pause_btn.configure(text=PAUSE_LABEL)
            self.status_text.set("Converting...")
            self.log_line("--- Conversion resumed ---")
        else:
            self.pause_event.set()
            self.pause_start = time.time()
            self.pause_btn.configure(text=RESUME_LABEL)
            self.status_text.set("Paused. Click Resume to continue.")
            self.log_line("--- Conversion paused ---")

    # -----------------------------------------------------------------------
    # Worker-to-GUI message handling
    # -----------------------------------------------------------------------

    def _set_file_status(self, path_string: str, status: str) -> None:
        key = normalize_key(Path(path_string))

        if self.tree.exists(key):
            self.tree.set(key, "status", status)

    def _record_result(self, source: str, status: str, output: str, error: str) -> None:
        key = normalize_key(Path(source))
        self._results[key] = {"source": source, "status": status, "output": output, "error": error}

        if self.tree.exists(key):
            self.tree.set(key, "output", output or error)

        if status == STATUS_DONE and output:
            self._run_outputs.append(Path(output))

    def _open_selected_pdf(self, event=None) -> None:
        if event is not None:
            # Only a double-click on a file row, not on the column headers.
            if self.tree.identify_region(event.x, event.y) != "cell":
                return
            key = self.tree.identify_row(event.y)
        else:
            key = self.tree.focus()

        result = self._results.get(key)

        if not result or result["status"] not in (STATUS_DONE, STATUS_SKIPPED):
            return

        pdf = Path(result["output"])

        try:
            if pdf.exists():
                open_in_system_viewer(pdf)
            else:
                self.status_text.set(f"PDF no longer exists: {pdf.name}")
        except Exception as exc:
            self.log_line(f"Could not open {pdf}: {exc}")

    def save_report(self) -> None:
        if not self._results:
            return

        filename = filedialog.asksaveasfilename(
            title="Save conversion report",
            defaultextension=".csv",
            initialfile=f"conversion_report_{time.strftime('%Y%m%d_%H%M%S')}.csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        )

        if not filename:
            return

        # Report in list order, for the files that have been converted.
        rows = [self._results[key] for key in self.tree.get_children() if key in self._results]

        try:
            write_report(Path(filename), rows)
        except OSError as exc:
            messagebox.showerror("Report error", f"Could not save the report:\n\n{exc}")
            return

        self.status_text.set(f"Report saved: {Path(filename).name}")

    def _enable_drag_and_drop(self) -> None:
        if tkdnd is None:
            return

        try:
            tkdnd.TkinterDnD._require(self)
            self.tree.drop_target_register(tkdnd.DND_FILES)
            self.tree.dnd_bind("<<Drop>>", self._on_drop)
        except Exception as exc:
            self.log_to_file(f"Drag and drop unavailable: {exc}")

    def _on_drop(self, event):
        self.add_paths(list(self.tk.splitlist(event.data)))
        return event.action

    def _drain_ui_queue(self) -> None:
        close_now = False

        try:
            while True:
                message = self.ui_queue.get_nowait()
                kind = message[0]

                if kind == "progress_setup":
                    total = message[1]
                    self.progress.configure(maximum=total, value=0)
                    self.progress_info.set("0%")

                elif kind == "progress":
                    self.progress.configure(value=message[1])
                    self._update_progress_info()

                elif kind == "file_status":
                    self._set_file_status(message[1], message[2])

                elif kind == "result":
                    self._record_result(*message[1:])

                elif kind == "scan_done":
                    self._finish_scan(*message[1:])

                elif kind == "log":
                    self.log_line(message[1])

                elif kind == "debug":
                    # Tracebacks always go to the log file for bug reports,
                    # but only clutter the panel if Python is in debug mode.
                    if sys.flags.debug:
                        self.log_line(message[1])
                    else:
                        self.log_to_file(message[1])

                elif kind == "fatal":
                    self.log_line("FATAL: " + message[1])
                    messagebox.showerror("Conversion error", message[1])
                    self._finish_ui()

                    if self._close_when_stopped:
                        close_now = True
                        break

                elif kind == "done":
                    succeeded, failed, cancelled = message[1], message[2], message[3]

                    if cancelled:
                        self.status_text.set(
                            f"Stopped. {succeeded} succeeded, {failed} failed."
                        )
                        self.log_line(
                            f"--- Stopped. {succeeded} succeeded, {failed} failed. ---"
                        )
                    else:
                        self.status_text.set(
                            f"Finished. {succeeded} succeeded, {failed} failed."
                        )
                        self.log_line(
                            f"--- Finished. {succeeded} succeeded, {failed} failed. ---"
                        )

                        if succeeded > 0 and self.open_output_folder_var.get():
                            self._open_output_folder()

                    if cancelled:
                        self._reset_queued_statuses()

                    self._update_progress_info()
                    self._finish_ui()
                    self._update_retry_button()
                    self.report_btn.configure(state=tk.NORMAL if self._results else tk.DISABLED)

                    if self._close_when_stopped:
                        close_now = True
                        break

        except queue.Empty:
            pass

        finally:
            if close_now:
                self._save_settings()
                self.destroy()
            else:
                self.after(100, self._drain_ui_queue)

    def _update_progress_info(self) -> None:
        total = float(self.progress.cget("maximum") or 0)

        if total <= 0:
            return

        current = float(self.progress.cget("value") or 0)
        percent = int((current / total) * 100)

        current_time = time.time()
        active_pause = (current_time - self.pause_start) if self.pause_event.is_set() else 0.0
        elapsed = current_time - self.start_time - self.total_paused_time - active_pause
        elapsed = max(0.0, elapsed)

        if 0 < current < total:
            est_total = elapsed / (current / total)
            remaining = est_total - elapsed
            time_str = f"{format_time(elapsed)} (ETA: {format_time(remaining)})"
        else:
            time_str = f"{format_time(elapsed)}"

        self.progress_info.set(f"{percent}%  |  {time_str}")

    def _tick_progress_info(self) -> None:
        """Keep the elapsed time moving while a slow file is converting."""
        if not self.is_conversion_running():
            return

        self._update_progress_info()
        self.after(1000, self._tick_progress_info)

    def _reset_queued_statuses(self) -> None:
        """
        Files a stopped run never reached go back to the result they had
        before (so a failed file still shows Failed and can be retried).
        """
        for key in self.tree.get_children():
            if self.tree.set(key, "status") == "Queued":
                previous = self._results.get(key)

                if previous:
                    self.tree.set(key, "status", previous["status"])
                    self.tree.set(key, "output", previous["output"] or previous["error"])
                else:
                    self.tree.set(key, "status", "Ready")

        self._update_retry_button()

    def _update_retry_button(self) -> None:
        retryable = any(
            self.tree.set(key, "status") in (STATUS_FAILED, STATUS_TIMED_OUT)
            for key in self.tree.get_children()
        )
        self.retry_btn.configure(state=tk.NORMAL if retryable else tk.DISABLED)

    def _finish_ui(self) -> None:
        self.start_btn.configure(state=tk.NORMAL)
        self.pause_btn.configure(state=tk.DISABLED, text=PAUSE_LABEL)
        self.stop_btn.configure(state=tk.DISABLED)
        self.worker = None

    def _open_output_folder(self) -> None:
        try:
            folder = output_folder_to_open(self._run_outputs)

            if folder is not None and folder.exists():
                open_in_system_viewer(folder)
        except Exception as exc:
            self.log_line(f"Could not open output folder: {exc}")


def main(initial_paths: list[str] | None = None) -> int:
    app = PublisherPdfGui()

    if initial_paths:
        app.add_paths(initial_paths)

    app.mainloop()
    return 0

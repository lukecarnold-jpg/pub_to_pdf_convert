from __future__ import annotations

import gc
import importlib
import json
import os
import queue
import subprocess
import sys
import time
import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

APP_VERSION = "1.1.0"

# Try to import ttkbootstrap for modern Windows 11 styling
try:
    ttk_bootstrap = importlib.import_module("ttkbootstrap")
    HAS_TTKBOOTSTRAP = True
except ImportError:
    ttk_bootstrap = None
    HAS_TTKBOOTSTRAP = False

try:
    import pythoncom
    import pywintypes
    from win32com.client import DispatchEx
except ImportError:
    pythoncom = None
    pywintypes = None
    DispatchEx = None

try:
    sv_ttk = importlib.import_module("sv_ttk")
except ImportError:
    sv_ttk = None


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


# ---------------------------------------------------------------------------
# Microsoft Publisher constants.
#
# These are hard-coded so the app can use late-bound COM automation without
# needing generated makepy wrapper files.
# ---------------------------------------------------------------------------

PB_FIXED_FORMAT_TYPE_PDF = 2

PB_INTENT_MINIMUM = 1
PB_INTENT_STANDARD = 2
PB_INTENT_PRINTING = 3
PB_INTENT_COMMERCIAL = 4

PB_PRINT_STYLE_DEFAULT = 0
PB_PRINT_STYLE_ONE_PAGE_PER_SHEET = 1
PB_PRINT_STYLE_TILED = 2
PB_PRINT_STYLE_MULTIPLE_COPIES_PER_SHEET = 3
PB_PRINT_STYLE_MULTIPLE_PAGES_PER_SHEET = 4
PB_PRINT_STYLE_BOOKLET_SIDE_FOLD = 5
PB_PRINT_STYLE_BOOKLET_TOP_FOLD = 6
PB_PRINT_STYLE_HALF_FOLD_SIDE = 7
PB_PRINT_STYLE_HALF_FOLD_TOP = 8
PB_PRINT_STYLE_QUARTER_FOLD_TOP = 9
PB_PRINT_STYLE_QUARTER_FOLD_SIDE = 10
PB_PRINT_STYLE_ENVELOPE = 11

PB_DO_NOT_SAVE_CHANGES = 3

# Office shared enum. Used where supported to stop auto-running macros.
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


INTENT_CHOICES = {
    "Printing - like desktop/copy-shop print": PB_INTENT_PRINTING,
    "Commercial press - highest quality": PB_INTENT_COMMERCIAL,
    "Standard - mixed screen/print": PB_INTENT_STANDARD,
    "Minimum - smallest file": PB_INTENT_MINIMUM,
}

PRINT_STYLE_CHOICES = {
    "One page per sheet": PB_PRINT_STYLE_ONE_PAGE_PER_SHEET,
    "Publisher default": PB_PRINT_STYLE_DEFAULT,
    "Tiled": PB_PRINT_STYLE_TILED,
    "Multiple copies per sheet": PB_PRINT_STYLE_MULTIPLE_COPIES_PER_SHEET,
    "Multiple pages per sheet": PB_PRINT_STYLE_MULTIPLE_PAGES_PER_SHEET,
    "Booklet, side fold": PB_PRINT_STYLE_BOOKLET_SIDE_FOLD,
    "Booklet, top fold": PB_PRINT_STYLE_BOOKLET_TOP_FOLD,
    "Half fold, side": PB_PRINT_STYLE_HALF_FOLD_SIDE,
    "Half fold, top": PB_PRINT_STYLE_HALF_FOLD_TOP,
    "Quarter fold, top": PB_PRINT_STYLE_QUARTER_FOLD_TOP,
    "Quarter fold, side": PB_PRINT_STYLE_QUARTER_FOLD_SIDE,
    "Envelope": PB_PRINT_STYLE_ENVELOPE,
}


@dataclass(frozen=True)
class ConversionSettings:
    output_mode: str  # "same_folder" or "chosen_folder"
    output_folder: Path | None
    overwrite_existing: bool
    include_document_properties: bool
    use_pdfa: bool
    show_publisher_window: bool
    intent: int
    print_style: int
    preserve_subfolders: bool = False
    timeout_seconds: float = 300.0


class CancelledError(Exception):
    pass


def is_windows() -> bool:
    return sys.platform.startswith("win")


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


def get_system_color_scheme() -> tuple[str, str, str]:
    """Return (bg_primary, bg_secondary, fg_primary) for the current system theme."""
    if HAS_TTKBOOTSTRAP:
        return "#1e1e1e", "#2d2d2d", "#ffffff"

    if is_windows_dark_mode():
        return "#1e1e1e", "#2d2d2d", "#ffffff"

    root = None
    try:
        root = tk.Tk()
        root.withdraw()
        bg_primary = root.cget("bg")
        rgb = root.winfo_rgb(bg_primary)
    except Exception:
        bg_primary = "#f0f0f0"
        rgb = (65535, 65535, 65535)
    finally:
        if root is not None:
            root.destroy()

    brightness = (rgb[0] + rgb[1] + rgb[2]) / (3 * 65535)
    if brightness < 0.5:
        bg_secondary = "#2d2d2d"
        fg_primary = "#ffffff"
    else:
        bg_secondary = "#ffffff"
        fg_primary = "#000000"

    return bg_primary, bg_secondary, fg_primary


def normalize_key(path: Path) -> str:
    """
    Return a normalized absolute path string.

    Used for comparing paths in a Windows-friendly way.
    """
    return os.path.normcase(os.path.abspath(str(path)))


def format_time(seconds: float) -> str:
    """Format seconds into HH:MM:SS or MM:SS."""
    m, s = divmod(int(seconds), 60)
    h, m = divmod(m, 60)
    if h > 0:
        return f"{h:02d}:{m:02d}:{s:02d}"
    return f"{m:02d}:{s:02d}"


def resource_path(relative_path: str) -> Path:
    """Get absolute path to resource, works for dev and for PyInstaller."""
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return Path(base_path) / relative_path


def app_data_dir() -> Path:
    """Return a per-user directory for persistent app data (settings, logs)."""
    if is_windows():
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    else:
        base = os.path.expanduser("~")
    return Path(base) / "pub_to_pdf_convert"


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
        
        # Windows 11 tooltip styling
        bg_primary, _, fg_primary = get_system_color_scheme()
        background = bg_primary if fg_primary == "#ffffff" else "#ffffe0"
        foreground = fg_primary if fg_primary == "#ffffff" else "#000000"

        label = tk.Label(
            tw,
            text=self.text,
            justify=tk.LEFT,
            background=background,
            foreground=foreground,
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


def iter_pub_files(folder: Path, recursive: bool) -> Iterable[Path]:
    """
    Yield .pub files from a folder.

    Temporary Publisher lock files such as ~$example.pub are skipped.
    """
    paths = folder.rglob("*") if recursive else folder.iterdir()

    for path in sorted(paths, key=lambda p: str(p).lower()):
        if not path.is_file():
            continue

        if path.name.startswith("~$"):
            continue

        if path.suffix.lower() == ".pub":
            yield path


def make_unique_path(path: Path, used_output_keys: set[str]) -> Path:
    """
    Return a unique path.

    If example.pdf already exists, this returns example (2).pdf,
    example (3).pdf, and so on.
    """
    candidate = path
    counter = 2

    while candidate.exists() or normalize_key(candidate) in used_output_keys:
        candidate = path.with_name(f"{path.stem} ({counter}){path.suffix}")
        counter += 1

    return candidate


def target_pdf_path(
    source_pub: Path,
    settings: ConversionSettings,
    used_output_keys: set[str],
    source_root: Path | None = None,
) -> Path:
    """
    Decide where the PDF should be written.

    Supports:
      1. Saving beside each .pub file.
      2. Saving all PDFs into one output folder.
      3. Preserving subfolders when bulk converting a folder.
    """
    if settings.output_mode == "same_folder":
        base = source_pub.with_suffix(".pdf")

    else:
        if settings.output_folder is None:
            raise ValueError("No output folder was selected.")

        if settings.preserve_subfolders and source_root is not None:
            try:
                relative_source = source_pub.resolve().relative_to(source_root.resolve())
            except ValueError:
                relative_source = Path(source_pub.name)

            base = settings.output_folder / relative_source.with_suffix(".pdf")
        else:
            base = settings.output_folder / f"{source_pub.stem}.pdf"

    # Even if overwriting is enabled, never overwrite another output created
    # earlier in this same conversion run.
    already_used_this_run = normalize_key(base) in used_output_keys

    if settings.overwrite_existing and not already_used_this_run:
        return base

    return make_unique_path(base, used_output_keys)


def format_exception(exc: BaseException) -> str:
    """
    Create a readable message from normal exceptions and pywin32 COM errors.
    """
    if pywintypes is not None and isinstance(exc, pywintypes.com_error):
        parts = []

        if exc.args:
            parts.append(str(exc.args[1] if len(exc.args) > 1 else exc.args[0]))

        try:
            excepinfo = exc.args[2]
            if excepinfo:
                source = excepinfo[1]
                description = excepinfo[2]

                if source:
                    parts.append(str(source))

                if description:
                    parts.append(str(description))
        except Exception:
            pass

        return " - ".join(p for p in parts if p) or repr(exc)

    return str(exc) or repr(exc)


def try_set(obj, attr: str, value) -> None:
    """
    Safely set a COM property when it exists.

    Publisher versions differ, so missing properties are ignored.
    """
    try:
        setattr(obj, attr, value)
    except Exception:
        pass


def open_publisher_document(app, source_pub: Path):
    """
    Open a Publisher document using positional parameters so it works with
    late-bound COM automation.

    Publisher Application.Open parameters are commonly:
      FileName, ReadOnly, AddToRecentFiles, SaveChanges, OpenConflictDocument
    """
    try:
        doc = app.Open(str(source_pub), True, False, PB_DO_NOT_SAVE_CHANGES, False)
    except TypeError:
        # Older Publisher versions may expose only four parameters.
        doc = app.Open(str(source_pub), True, False, PB_DO_NOT_SAVE_CHANGES)

    if doc is None:
        doc = app.ActiveDocument

    return doc


def close_publisher_document(doc) -> None:
    """
    Close a Publisher document without saving changes.
    """
    try:
        doc.Close(PB_DO_NOT_SAVE_CHANGES)
    except TypeError:
        try:
            doc.Close()
        except Exception:
            pass
    except Exception:
        pass


def export_document_to_pdf(
    doc,
    target_pdf: Path,
    settings: ConversionSettings,
) -> None:
    """
    Export a Publisher document to PDF using Publisher's fixed-format exporter.

    The first call uses keyword arguments because it is clearer.
    The fallback uses positional arguments because some Publisher/pywin32
    combinations do not accept named arguments reliably.
    """
    target_pdf.parent.mkdir(parents=True, exist_ok=True)

    if target_pdf.exists() and settings.overwrite_existing:
        target_pdf.unlink()

    target_pdf_string = str(target_pdf)

    try:
        doc.ExportAsFixedFormat(
            Format=PB_FIXED_FORMAT_TYPE_PDF,
            FileName=target_pdf_string,
            Intent=settings.intent,
            IncludeDocumentProperties=settings.include_document_properties,
            PrintStyle=settings.print_style,
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=settings.use_pdfa,
        )
        return

    except Exception as first_error:
        try:
            try:
                page_count = int(doc.Pages.Count)
            except Exception:
                page_count = 1

            # Publisher ExportAsFixedFormat positional order:
            #
            # Format,
            # FileName,
            # Intent,
            # IncludeDocumentProperties,
            # ColorDownsampleTarget,
            # ColorDownsampleThreshold,
            # OneBitDownsampleTarget,
            # OneBitDownsampleThreshold,
            # From,
            # To,
            # Copies,
            # Collate,
            # PrintStyle,
            # DocStructureTags,
            # BitmapMissingFonts,
            # UseISO19005_1
            doc.ExportAsFixedFormat(
                PB_FIXED_FORMAT_TYPE_PDF,
                target_pdf_string,
                settings.intent,
                settings.include_document_properties,
                300,
                450,
                1200,
                1800,
                1,
                page_count,
                1,
                True,
                settings.print_style,
                True,
                True,
                settings.use_pdfa,
            )
            return

        except Exception as second_error:
            first = format_exception(first_error)
            second = format_exception(second_error)

            raise RuntimeError(
                f"Export failed. Keyword call error: {first}. "
                f"Positional call error: {second}."
            ) from second_error


def convert_one_file(
    source_pub: Path,
    target_pdf: Path,
    settings: ConversionSettings,
) -> None:
    """
    Convert one .pub file to one .pdf file.

    A fresh Publisher instance is used for each file. This is slower than
    reusing one instance, but it is more reliable for bulk conversion because
    one bad document is less likely to poison the whole batch.
    """
    if DispatchEx is None:
        raise RuntimeError("pywin32 is not installed. Run: py -m pip install pywin32")

    app = None
    doc = None

    try:
        app = DispatchEx("Publisher.Application")

        try_set(app, "AutomationSecurity", MSO_AUTOMATION_SECURITY_FORCE_DISABLE)
        try_set(app, "ScreenUpdating", False)
        try_set(app, "DisplayAlerts", False)
        try_set(app, "Visible", bool(settings.show_publisher_window))

        doc = open_publisher_document(app, source_pub)

        try:
            app.ActiveWindow.Visible = bool(settings.show_publisher_window)
        except Exception:
            pass

        export_document_to_pdf(doc, target_pdf, settings)

        if not target_pdf.exists() or target_pdf.stat().st_size == 0:
            raise RuntimeError("Publisher reported success, but the PDF was not created.")

    finally:
        if doc is not None:
            close_publisher_document(doc)
            doc = None

        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass

            app = None

        gc.collect()


def _list_publisher_pids() -> set[int]:
    """
    Return the PIDs of all currently running MSPUB.EXE (Publisher) processes.

    Used to detect which Publisher process a timed-out conversion started,
    so it can be force-closed. Returns an empty set on non-Windows platforms
    or if the process list cannot be read for any reason.
    """
    if not is_windows():
        return set()

    try:
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        output = subprocess.check_output(
            ["tasklist", "/FI", "IMAGENAME eq MSPUB.EXE", "/FO", "CSV", "/NH"],
            creationflags=creationflags,
            stderr=subprocess.DEVNULL,
        ).decode("oem", errors="ignore")
    except Exception:
        return set()

    pids: set[int] = set()

    for line in output.splitlines():
        fields = [field.strip('"') for field in line.strip().split('","')]

        if len(fields) >= 2 and fields[0].upper() == "MSPUB.EXE":
            try:
                pids.add(int(fields[1]))
            except ValueError:
                continue

    return pids


def _force_kill_process(pid: int) -> None:
    """Force-terminate a process (and its children) by PID."""
    if not is_windows():
        return

    try:
        creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.run(
            ["taskkill", "/F", "/T", "/PID", str(pid)],
            creationflags=creationflags,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        pass


def convert_one_file_with_timeout(
    source_pub: Path,
    target_pdf: Path,
    settings: ConversionSettings,
) -> None:
    """
    Run convert_one_file() with a timeout so one stuck document cannot
    freeze the whole batch.

    Publisher can block indefinitely on a modal dialog (a corrupted file,
    a password-protected file, a missing add-in, etc.) even with
    DisplayAlerts turned off. Because that block happens inside a
    synchronous COM call, the only way to recover is to run the conversion
    on its own thread and, if it doesn't finish in time, force-close the
    Publisher process that thread is stuck talking to. Killing the process
    unblocks the COM call (with an error), so the helper thread is not
    left running forever, and it lets the batch move on to the next file.
    """
    timeout = settings.timeout_seconds

    if not timeout or timeout <= 0:
        convert_one_file(source_pub, target_pdf, settings)
        return

    pids_before = _list_publisher_pids()
    outcome: dict[str, object] = {}

    def _run() -> None:
        if pythoncom is not None:
            pythoncom.CoInitialize()

        try:
            convert_one_file(source_pub, target_pdf, settings)
        except BaseException:
            outcome["exc_info"] = sys.exc_info()
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    conversion_thread = threading.Thread(target=_run, daemon=True)
    conversion_thread.start()
    conversion_thread.join(timeout)

    if conversion_thread.is_alive():
        newly_started = _list_publisher_pids() - pids_before

        for pid in newly_started:
            _force_kill_process(pid)

        if newly_started:
            detail = f"Force-closed Publisher process(es): {sorted(newly_started)}."
        else:
            detail = "Could not identify the Publisher process to close it automatically."

        raise TimeoutError(
            f"Conversion did not finish within {timeout:.0f}s and appeared to be stuck "
            f"(Publisher may have been waiting on a dialog). {detail}"
        )

    exc_info = outcome.get("exc_info")
    if exc_info is not None:
        exc_type, exc_value, exc_tb = exc_info
        raise exc_value.with_traceback(exc_tb)


class ConversionWorker(threading.Thread):
    def __init__(
        self,
        files: list[Path],
        source_roots: dict[str, Path | None],
        settings: ConversionSettings,
        ui_queue: queue.Queue,
        cancel_event: threading.Event,
        pause_event: threading.Event,
    ):
        super().__init__(daemon=True)
        self.files = files
        self.source_roots = source_roots
        self.settings = settings
        self.ui_queue = ui_queue
        self.cancel_event = cancel_event
        self.pause_event = pause_event

    def emit(self, kind: str, *payload) -> None:
        self.ui_queue.put((kind, *payload))

    def run(self) -> None:
        if pythoncom is None:
            self.emit("fatal", "pywin32 is not installed. Run: py -m pip install pywin32")
            return

        pythoncom.CoInitialize()

        succeeded = 0
        failed = 0
        used_output_keys: set[str] = set()

        try:
            self.emit("progress_setup", len(self.files))

            for index, source_pub in enumerate(self.files, start=1):
                while self.pause_event.is_set():
                    if self.cancel_event.is_set():
                        raise CancelledError()
                    time.sleep(0.1)

                if self.cancel_event.is_set():
                    raise CancelledError()

                try:
                    source_root = self.source_roots.get(normalize_key(source_pub))
                    target_pdf = target_pdf_path(
                        source_pub,
                        self.settings,
                        used_output_keys,
                        source_root=source_root,
                    )

                    used_output_keys.add(normalize_key(target_pdf))

                    self.emit("file_status", str(source_pub), "Converting")
                    self.emit(
                        "log",
                        f"[{index}/{len(self.files)}] {source_pub} -> {target_pdf}",
                    )

                    convert_one_file_with_timeout(source_pub, target_pdf, self.settings)

                    succeeded += 1
                    self.emit("file_status", str(source_pub), "Done")
                    self.emit("log", f"  OK: {target_pdf}")

                except TimeoutError as exc:
                    failed += 1
                    self.emit("file_status", str(source_pub), "Timed out")
                    self.emit("log", f"  TIMED OUT: {source_pub}")
                    self.emit("log", f"  {format_exception(exc)}")
                    self.emit("debug", traceback.format_exc())

                except Exception as exc:
                    failed += 1
                    self.emit("file_status", str(source_pub), "Failed")
                    self.emit("log", f"  FAILED: {source_pub}")
                    self.emit("log", f"  {format_exception(exc)}")
                    self.emit("debug", traceback.format_exc())

                finally:
                    self.emit("progress", index)

            self.emit("done", succeeded, failed, False)

        except CancelledError:
            self.emit("done", succeeded, failed, True)

        finally:
            pythoncom.CoUninitialize()


class PublisherPdfGui(tk.Tk):
    def __init__(self):
        super().__init__()

        self.title(f"Publisher to PDF Converter v{APP_VERSION}")
        self.minsize(1100, 800)
        self.geometry("1100x800")

        icon_path = resource_path("icon.ico")
        if icon_path.exists():
            self.iconbitmap(str(icon_path))

        # Apply Windows 11 styling with Segoe UI font
        self._apply_windows11_style()

        self.files: list[Path] = []
        self.file_keys: set[str] = set()
        self.file_source_roots: dict[str, Path | None] = {}

        self.ui_queue: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.pause_event = threading.Event()
        self.worker: ConversionWorker | None = None

        self.output_mode = tk.StringVar(value="same_folder")
        self.output_folder = tk.StringVar(value="")

        self.include_subfolders = tk.BooleanVar(value=True)
        self.overwrite_existing = tk.BooleanVar(value=False)
        self.include_document_properties = tk.BooleanVar(value=True)
        self.use_pdfa = tk.BooleanVar(value=False)
        self.show_publisher_window = tk.BooleanVar(value=False)
        self.open_output_folder_var = tk.BooleanVar(value=False)
        self.timeout_seconds = tk.IntVar(value=300)

        self.intent_label = tk.StringVar(value="Printing - like desktop/copy-shop print")
        self.print_style_label = tk.StringVar(value="One page per sheet")

        self.bulk_source_folder = tk.StringVar(value="")
        self.bulk_output_folder = tk.StringVar(value="")
        self.preserve_subfolders = tk.BooleanVar(value=True)
        self._ttkbootstrap_style = None
        self._ttkbootstrap_themes = ["darkly", "flatly", "litera", "minty", "solar", "superhero"]
        self._ttkbootstrap_theme_index = 0

        self.status_text = tk.StringVar(value="Add Publisher files to begin.")
        self.progress_info = tk.StringVar(value="")
        self.start_time = 0.0
        self.pause_start = 0.0
        self.total_paused_time = 0.0

        self._prepare_log_file()
        self._load_saved_settings()

        self._build_ui()

        # Apply theme if ttkbootstrap is available
        if HAS_TTKBOOTSTRAP:
            self._apply_ttkbootstrap_theme()
        else:
            apply_sv_ttk_theme("dark")

        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self._drain_ui_queue)

        self.log_line(f"--- Application started (v{APP_VERSION}) ---")

    def _apply_windows11_style(self) -> None:
        """Apply Windows 11 Fluent Design colors and fonts."""
        self.bg_primary, self.bg_secondary, self.fg_primary = get_system_color_scheme()
        self.configure(bg=self.bg_primary)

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

        manual_frame = ttk.LabelFrame(root, text="Manual file selection", padding=12)
        manual_frame.pack(fill=tk.X, padx=(0, 0), pady=(0, 10))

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
        bulk_frame.pack(fill=tk.X, pady=(0, 10))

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
        ).pack(side=tk.LEFT, padx=(0, 0))

        list_frame = ttk.LabelFrame(root, text="Files to convert", padding=8)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        tree_frame = ttk.Frame(list_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(
            tree_frame,
            columns=("file", "folder", "status"),
            show="headings",
            height=12,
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

        self.tree.column("file", width=300, anchor=tk.W)
        self.tree.column("folder", width=620, anchor=tk.W)
        self.tree.column("status", width=120, anchor=tk.CENTER)

        tree_scroll = ttk.Scrollbar(
            tree_frame,
            orient=tk.VERTICAL,
            command=self.tree.yview,
        )

        self.tree.configure(yscrollcommand=tree_scroll.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        options = ttk.LabelFrame(root, text="PDF output options", padding=12)
        options.pack(fill=tk.X, pady=(0, 10))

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
            to=3600,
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

        checks = ttk.Frame(options)
        checks.pack(fill=tk.X, pady=(10, 0))

        overwrite_chk = ttk.Checkbutton(
            checks,
            text="Overwrite existing PDFs",
            variable=self.overwrite_existing,
        )
        overwrite_chk.pack(side=tk.LEFT)
        ToolTip(overwrite_chk, "Replace existing PDFs. If unchecked, new files will be numbered automatically.")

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

        show_pub_chk = ttk.Checkbutton(
            checks,
            text="Show Publisher window while converting",
            variable=self.show_publisher_window,
        )
        show_pub_chk.pack(side=tk.LEFT, padx=(20, 0))
        ToolTip(show_pub_chk, "Make the Microsoft Publisher application window visible during conversion.")

        action_row = ttk.Frame(root)
        action_row.pack(fill=tk.X, pady=(0, 8))

        self.start_btn = ttk.Button(
            action_row,
            text="▶ Convert to PDF",
            command=self.start_conversion,
        )
        self.start_btn.pack(side=tk.LEFT, padx=(0, 6))

        self.pause_btn = ttk.Button(
            action_row,
            text="⏸ Pause",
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
        progress_frame.pack(fill=tk.X, pady=(0, 10))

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
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log = tk.Text(log_frame, height=10, wrap=tk.WORD, font=("Consolas", 9))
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
                self.status_text.set(f"Theme: {next_theme}")
            except Exception as exc:
                messagebox.showwarning("Theme error", f"Could not switch theme:\n\n{exc}")
            return

        current_theme = get_sv_ttk_theme()
        if current_theme is None:
            return

        apply_sv_ttk_theme("light" if current_theme == "dark" else "dark")

    def is_conversion_running(self) -> bool:
        return self.worker is not None and self.worker.is_alive()

    def _sync_output_controls(self) -> None:
        state = tk.NORMAL if self.output_mode.get() == "chosen_folder" else tk.DISABLED
        self.output_entry.configure(state=state)
        self.browse_output_btn.configure(state=state)

    def log_line(self, text: str) -> None:
        self.log.insert(tk.END, text + "\n")
        self.log.see(tk.END)

        if self._log_file_path is not None:
            try:
                timestamp = time.strftime("%Y-%m-%d %H:%M:%S")
                with open(self._log_file_path, "a", encoding="utf-8") as handle:
                    handle.write(f"[{timestamp}] {text}\n")
            except Exception:
                pass

    def on_close(self) -> None:
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "A conversion is still running. Stop it first, then close the app.",
            )
            return

        self._save_settings()
        self.destroy()

    # -----------------------------------------------------------------------
    # Persistence: a log file and remembered settings under app_data_dir()
    # -----------------------------------------------------------------------

    _MAX_LOG_BYTES = 2 * 1024 * 1024

    _SETTINGS_KEYS = (
        "output_mode",
        "output_folder",
        "include_subfolders",
        "overwrite_existing",
        "include_document_properties",
        "use_pdfa",
        "show_publisher_window",
        "open_output_folder_var",
        "intent_label",
        "print_style_label",
        "preserve_subfolders",
        "timeout_seconds",
        "bulk_source_folder",
        "bulk_output_folder",
    )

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

        for key in self._SETTINGS_KEYS:
            if key not in data:
                continue

            try:
                getattr(self, key).set(data[key])
            except Exception:
                pass

    def _save_settings(self) -> None:
        """Persist the current settings for next launch. Best-effort only."""
        data = {}

        for key in self._SETTINGS_KEYS:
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

    def add_path(self, path: Path, source_root: Path | None = None) -> bool:
        path = path.resolve()

        if path.suffix.lower() != ".pub":
            return False

        if not path.is_file():
            return False

        if path.name.startswith("~$"):
            return False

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
            values=(path.name, str(path.parent), "Ready"),
        )

        return True

    def add_files(self) -> None:
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "You cannot change the file list while conversion is running.",
            )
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
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "You cannot change the file list while conversion is running.",
            )
            return

        folder = filedialog.askdirectory(title="Select folder containing Publisher files")

        if not folder:
            return

        source_folder = Path(folder).resolve()

        added = 0

        try:
            for path in iter_pub_files(source_folder, self.include_subfolders.get()):
                if self.add_path(path, source_root=source_folder):
                    added += 1
        except Exception as exc:
            messagebox.showerror(
                "Folder scan error",
                f"Could not scan the selected folder:\n\n{exc}",
            )
            return

        self.status_text.set(f"Added {added} file(s) from folder.")

    def remove_selected(self) -> None:
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "You cannot change the file list while conversion is running.",
            )
            return

        selected = list(self.tree.selection())

        for key in selected:
            self.tree.delete(key)
            self.file_keys.discard(key)
            self.file_source_roots.pop(key, None)

        self.files = [p for p in self.files if normalize_key(p) in self.file_keys]

        self.status_text.set(f"Removed {len(selected)} file(s).")

    def clear_files(self) -> None:
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "You cannot clear the file list while conversion is running.",
            )
            return

        for item in self.tree.get_children():
            self.tree.delete(item)

        self.files.clear()
        self.file_keys.clear()
        self.file_source_roots.clear()

        self.status_text.set("File list cleared.")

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

    def load_bulk_folder(self) -> bool:
        """
        Load every .pub file from the chosen input folder and configure the app
        to save PDFs into the chosen output folder.
        """
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "You cannot load a bulk folder while conversion is running.",
            )
            return False

        source_raw = self.bulk_source_folder.get().strip()
        output_raw = self.bulk_output_folder.get().strip()

        if not source_raw:
            messagebox.showerror(
                "Input folder required",
                "Choose the folder containing your .pub files.",
            )
            return False

        if not output_raw:
            messagebox.showerror(
                "Output folder required",
                "Choose the folder where PDFs should be saved.",
            )
            return False

        try:
            source_folder = Path(source_raw).expanduser().resolve()
            output_folder = Path(output_raw).expanduser().resolve()
        except Exception as exc:
            messagebox.showerror(
                "Folder error",
                f"Could not read one of the selected folders:\n\n{exc}",
            )
            return False

        if not source_folder.exists() or not source_folder.is_dir():
            messagebox.showerror(
                "Invalid input folder",
                "The selected input folder does not exist or is not a folder.",
            )
            return False

        try:
            output_folder.mkdir(parents=True, exist_ok=True)
        except Exception as exc:
            messagebox.showerror(
                "Output folder error",
                f"Could not create the output folder:\n\n{exc}",
            )
            return False

        if normalize_key(source_folder) == normalize_key(output_folder):
            answer = messagebox.askyesno(
                "Same folder selected",
                "The input and output folders are the same.\n\n"
                "This is allowed, but for bulk conversion you probably want "
                "a different output folder.\n\n"
                "Continue anyway?",
            )

            if not answer:
                return False

        self.clear_files()

        added = 0

        try:
            for path in iter_pub_files(source_folder, self.include_subfolders.get()):
                if self.add_path(path, source_root=source_folder):
                    added += 1
        except Exception as exc:
            messagebox.showerror(
                "Folder scan error",
                f"Could not scan the selected input folder:\n\n{exc}",
            )
            return False

        if added == 0:
            self.status_text.set("No .pub files found in the selected input folder.")
            messagebox.showinfo(
                "No files found",
                "No .pub files were found in the selected input folder.",
            )
            return False

        self.output_mode.set("chosen_folder")
        self.output_folder.set(str(output_folder))
        self._sync_output_controls()

        self.status_text.set(f"Loaded {added} .pub file(s) for bulk conversion.")
        self.log_line("--- Bulk folder loaded ---")
        self.log_line(f"Input folder: {source_folder}")
        self.log_line(f"Output folder: {output_folder}")
        self.log_line(f"Include subfolders: {'ON' if self.include_subfolders.get() else 'OFF'}")
        self.log_line(
            f"Preserve subfolder structure: "
            f"{'ON' if self.preserve_subfolders.get() else 'OFF'}"
        )

        return True

    def convert_bulk_folder_now(self) -> None:
        loaded = self.load_bulk_folder()

        if loaded:
            self.start_conversion()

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
        )

    # -----------------------------------------------------------------------
    # Conversion controls
    # -----------------------------------------------------------------------

    def start_conversion(self, files: list[Path] | None = None) -> None:
        if self.worker and self.worker.is_alive():
            return

        if not is_windows():
            messagebox.showerror(
                "Windows required",
                "This app uses Microsoft Publisher COM automation and must run on Windows.",
            )
            return

        if DispatchEx is None:
            messagebox.showerror(
                "pywin32 required",
                "Install pywin32 first:\n\npy -m pip install pywin32",
            )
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
                values = list(self.tree.item(key, "values"))
                values[2] = "Queued"
                self.tree.item(key, values=values)

        self.cancel_event.clear()
        self.pause_event.clear()
        self.total_paused_time = 0.0
        self.pause_start = 0.0
        self.progress.configure(value=0, maximum=len(files_to_convert))
        self.progress_info.set("")
        self.start_time = time.time()
        self.start_btn.configure(state=tk.DISABLED)
        self.pause_btn.configure(state=tk.NORMAL, text="Pause")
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
        )
        self.worker.start()

    def retry_failed(self) -> None:
        if self.is_conversion_running():
            return

        retry_keys = {
            key
            for key in self.tree.get_children()
            if self.tree.set(key, "status") in ("Failed", "Timed out")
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
        self.status_text.set("Will stop after the current file finishes.")
        self.stop_btn.configure(state=tk.DISABLED)
        self.pause_btn.configure(state=tk.DISABLED)

    def toggle_pause(self) -> None:
        if self.pause_event.is_set():
            self.pause_event.clear()
            self.total_paused_time += time.time() - self.pause_start
            self.pause_btn.configure(text="Pause")
            self.status_text.set("Converting...")
            self.log_line("--- Conversion resumed ---")
        else:
            self.pause_event.set()
            self.pause_start = time.time()
            self.pause_btn.configure(text="Resume")
            self.status_text.set("Paused. Click Resume to continue.")
            self.log_line("--- Conversion paused ---")

    # -----------------------------------------------------------------------
    # Worker-to-GUI message handling
    # -----------------------------------------------------------------------

    def _set_file_status(self, path_string: str, status: str) -> None:
        key = normalize_key(Path(path_string))

        if self.tree.exists(key):
            values = list(self.tree.item(key, "values"))
            values[2] = status
            self.tree.item(key, values=values)

    def _drain_ui_queue(self) -> None:
        try:
            while True:
                message = self.ui_queue.get_nowait()
                kind = message[0]

                if kind == "progress_setup":
                    total = message[1]
                    self.progress.configure(maximum=total, value=0)
                    self.progress_info.set("0%")

                elif kind == "progress":
                    current = message[1]
                    total = float(self.progress.cget("maximum") or 0)
                    self.progress.configure(value=current)

                    if total > 0:
                        percent = int((current / total) * 100)
                        
                        current_time = time.time()
                        active_pause = (current_time - self.pause_start) if self.pause_event.is_set() else 0.0
                        elapsed = current_time - self.start_time - self.total_paused_time - active_pause
                        elapsed = max(0.0, elapsed)
                        
                        if current > 0 and current < total:
                            est_total = elapsed / (current / total)
                            remaining = est_total - elapsed
                            time_str = f"{format_time(elapsed)} (ETA: {format_time(remaining)})"
                        else:
                            time_str = f"{format_time(elapsed)}"
                            
                        self.progress_info.set(f"{percent}%  |  {time_str}")

                elif kind == "file_status":
                    self._set_file_status(message[1], message[2])

                elif kind == "log":
                    self.log_line(message[1])

                elif kind == "debug":
                    # Tracebacks are only shown if Python is run in debug mode.
                    if sys.flags.debug:
                        self.log_line(message[1])

                elif kind == "fatal":
                    self.log_line("FATAL: " + message[1])
                    messagebox.showerror("Conversion error", message[1])
                    self._finish_ui()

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

                    self._finish_ui()
                    self.retry_btn.configure(state=tk.NORMAL if failed > 0 else tk.DISABLED)

        except queue.Empty:
            pass

        finally:
            self.after(100, self._drain_ui_queue)

    def _finish_ui(self) -> None:
        self.start_btn.configure(state=tk.NORMAL)
        self.pause_btn.configure(state=tk.DISABLED, text="Pause")
        self.stop_btn.configure(state=tk.DISABLED)
        self.worker = None

    def _open_output_folder(self) -> None:
        try:
            if self.output_mode.get() == "chosen_folder":
                folder = self.output_folder.get().strip()
            else:
                if self.files:
                    folder = str(self.files[0].parent)
                else:
                    return

            if folder and os.path.exists(folder):
                os.startfile(folder)
        except Exception as exc:
            self.log_line(f"Could not open output folder: {exc}")


def main() -> int:
    app = PublisherPdfGui()
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

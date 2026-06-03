from __future__ import annotations

import gc
import os
import queue
import sys
import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import pythoncom
    import pywintypes
    from win32com.client import DispatchEx
except ImportError:
    pythoncom = None
    pywintypes = None
    DispatchEx = None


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

    # Used for folder-to-folder bulk conversion.
    source_root: Path | None = None
    preserve_subfolders: bool = False


class CancelledError(Exception):
    pass


def is_windows() -> bool:
    return sys.platform.startswith("win")


def normalize_key(path: Path) -> str:
    """
    Return a normalized absolute path string.

    Used for comparing paths in a Windows-friendly way.
    """
    return os.path.normcase(os.path.abspath(str(path)))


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

        if settings.preserve_subfolders and settings.source_root is not None:
            try:
                relative_source = source_pub.resolve().relative_to(settings.source_root.resolve())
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


class ConversionWorker(threading.Thread):
    def __init__(
        self,
        files: list[Path],
        settings: ConversionSettings,
        ui_queue: queue.Queue,
        cancel_event: threading.Event,
    ):
        super().__init__(daemon=True)
        self.files = files
        self.settings = settings
        self.ui_queue = ui_queue
        self.cancel_event = cancel_event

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
                if self.cancel_event.is_set():
                    raise CancelledError()

                try:
                    target_pdf = target_pdf_path(
                        source_pub,
                        self.settings,
                        used_output_keys,
                    )

                    used_output_keys.add(normalize_key(target_pdf))

                    self.emit("file_status", str(source_pub), "Converting")
                    self.emit(
                        "log",
                        f"[{index}/{len(self.files)}] {source_pub} -> {target_pdf}",
                    )

                    convert_one_file(source_pub, target_pdf, self.settings)

                    succeeded += 1
                    self.emit("file_status", str(source_pub), "Done")
                    self.emit("log", f"  OK: {target_pdf}")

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

        self.title("Publisher to PDF Converter")
        self.minsize(1080, 760)

        self.files: list[Path] = []
        self.file_keys: set[str] = set()

        self.ui_queue: queue.Queue = queue.Queue()
        self.cancel_event = threading.Event()
        self.worker: ConversionWorker | None = None

        self.output_mode = tk.StringVar(value="same_folder")
        self.output_folder = tk.StringVar(value="")

        self.include_subfolders = tk.BooleanVar(value=True)
        self.overwrite_existing = tk.BooleanVar(value=False)
        self.include_document_properties = tk.BooleanVar(value=True)
        self.use_pdfa = tk.BooleanVar(value=False)
        self.show_publisher_window = tk.BooleanVar(value=False)

        self.intent_label = tk.StringVar(value="Printing - like desktop/copy-shop print")
        self.print_style_label = tk.StringVar(value="One page per sheet")

        self.bulk_source_folder = tk.StringVar(value="")
        self.bulk_output_folder = tk.StringVar(value="")
        self.preserve_subfolders = tk.BooleanVar(value=True)
        self.source_root_for_output: Path | None = None

        self.status_text = tk.StringVar(value="Add Publisher files to begin.")

        self._build_ui()

        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self._drain_ui_queue)

    # -----------------------------------------------------------------------
    # UI construction
    # -----------------------------------------------------------------------

    def _build_ui(self) -> None:
        root = ttk.Frame(self, padding=12)
        root.pack(fill=tk.BOTH, expand=True)

        manual_frame = ttk.LabelFrame(root, text="Manual file selection", padding=10)
        manual_frame.pack(fill=tk.X)

        manual_row = ttk.Frame(manual_frame)
        manual_row.pack(fill=tk.X)

        ttk.Button(
            manual_row,
            text="Add .pub files",
            command=self.add_files,
        ).pack(side=tk.LEFT)

        ttk.Button(
            manual_row,
            text="Add folder",
            command=self.add_folder,
        ).pack(side=tk.LEFT, padx=(8, 0))

        ttk.Checkbutton(
            manual_row,
            text="Include subfolders when adding folders",
            variable=self.include_subfolders,
        ).pack(side=tk.LEFT, padx=(12, 0))

        ttk.Button(
            manual_row,
            text="Remove selected",
            command=self.remove_selected,
        ).pack(side=tk.LEFT, padx=(20, 0))

        ttk.Button(
            manual_row,
            text="Clear list",
            command=self.clear_files,
        ).pack(side=tk.LEFT, padx=(8, 0))

        bulk_frame = ttk.LabelFrame(root, text="Bulk folder conversion", padding=10)
        bulk_frame.pack(fill=tk.X, pady=(10, 0))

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

        ttk.Checkbutton(
            bulk_options_row,
            text="Include subfolders",
            variable=self.include_subfolders,
        ).pack(side=tk.LEFT)

        ttk.Checkbutton(
            bulk_options_row,
            text="Preserve subfolder structure in output folder",
            variable=self.preserve_subfolders,
        ).pack(side=tk.LEFT, padx=(20, 0))

        ttk.Button(
            bulk_options_row,
            text="Load folder for bulk conversion",
            command=self.load_bulk_folder,
        ).pack(side=tk.LEFT, padx=(20, 0))

        ttk.Button(
            bulk_options_row,
            text="Load and convert now",
            command=self.convert_bulk_folder_now,
        ).pack(side=tk.LEFT, padx=(8, 0))

        list_frame = ttk.LabelFrame(root, text="Files to convert", padding=6)
        list_frame.pack(fill=tk.BOTH, expand=True, pady=(10, 10))

        tree_frame = ttk.Frame(list_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(
            tree_frame,
            columns=("file", "folder", "status"),
            show="headings",
            height=12,
        )

        self.tree.heading("file", text="Publisher file")
        self.tree.heading("folder", text="Folder")
        self.tree.heading("status", text="Status")

        self.tree.column("file", width=280, anchor=tk.W)
        self.tree.column("folder", width=620, anchor=tk.W)
        self.tree.column("status", width=120, anchor=tk.W)

        tree_scroll = ttk.Scrollbar(
            tree_frame,
            orient=tk.VERTICAL,
            command=self.tree.yview,
        )

        self.tree.configure(yscrollcommand=tree_scroll.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scroll.pack(side=tk.RIGHT, fill=tk.Y)

        options = ttk.LabelFrame(root, text="PDF output options", padding=10)
        options.pack(fill=tk.X, pady=(0, 10))

        output_row = ttk.Frame(options)
        output_row.pack(fill=tk.X)

        ttk.Radiobutton(
            output_row,
            text="Save PDFs beside each .pub file",
            variable=self.output_mode,
            value="same_folder",
            command=self._sync_output_controls,
        ).pack(side=tk.LEFT)

        ttk.Radiobutton(
            output_row,
            text="Save all PDFs in this folder:",
            variable=self.output_mode,
            value="chosen_folder",
            command=self._sync_output_controls,
        ).pack(side=tk.LEFT, padx=(20, 6))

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

        ttk.Label(format_row, text="Print style:").pack(side=tk.LEFT)

        self.print_style_combo = ttk.Combobox(
            format_row,
            textvariable=self.print_style_label,
            values=list(PRINT_STYLE_CHOICES.keys()),
            state="readonly",
            width=30,
        )
        self.print_style_combo.pack(side=tk.LEFT, padx=(6, 16))

        checks = ttk.Frame(options)
        checks.pack(fill=tk.X, pady=(10, 0))

        ttk.Checkbutton(
            checks,
            text="Overwrite existing PDFs",
            variable=self.overwrite_existing,
        ).pack(side=tk.LEFT)

        ttk.Checkbutton(
            checks,
            text="Include document properties",
            variable=self.include_document_properties,
        ).pack(side=tk.LEFT, padx=(20, 0))

        ttk.Checkbutton(
            checks,
            text="PDF/A compatible",
            variable=self.use_pdfa,
        ).pack(side=tk.LEFT, padx=(20, 0))

        ttk.Checkbutton(
            checks,
            text="Show Publisher window while converting",
            variable=self.show_publisher_window,
        ).pack(side=tk.LEFT, padx=(20, 0))

        action_row = ttk.Frame(root)
        action_row.pack(fill=tk.X, pady=(0, 8))

        self.start_btn = ttk.Button(
            action_row,
            text="Convert to PDF",
            command=self.start_conversion,
        )
        self.start_btn.pack(side=tk.LEFT)

        self.stop_btn = ttk.Button(
            action_row,
            text="Stop after current file",
            command=self.stop_conversion,
            state=tk.DISABLED,
        )
        self.stop_btn.pack(side=tk.LEFT, padx=(8, 0))

        ttk.Label(
            action_row,
            textvariable=self.status_text,
        ).pack(side=tk.LEFT, padx=(16, 0))

        self.progress = ttk.Progressbar(
            root,
            orient=tk.HORIZONTAL,
            mode="determinate",
        )
        self.progress.pack(fill=tk.X, pady=(0, 10))

        log_frame = ttk.LabelFrame(root, text="Log", padding=6)
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log = tk.Text(log_frame, height=10, wrap=tk.WORD)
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

    def is_conversion_running(self) -> bool:
        return self.worker is not None and self.worker.is_alive()

    def _sync_output_controls(self) -> None:
        state = tk.NORMAL if self.output_mode.get() == "chosen_folder" else tk.DISABLED
        self.output_entry.configure(state=state)
        self.browse_output_btn.configure(state=state)

    def log_line(self, text: str) -> None:
        self.log.insert(tk.END, text + "\n")
        self.log.see(tk.END)

    def on_close(self) -> None:
        if self.is_conversion_running():
            messagebox.showinfo(
                "Conversion in progress",
                "A conversion is still running. Stop it first, then close the app.",
            )
            return

        self.destroy()

    # -----------------------------------------------------------------------
    # File list management
    # -----------------------------------------------------------------------

    def add_path(self, path: Path) -> bool:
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

        if filenames:
            # Individual files might come from different roots, so folder
            # structure preservation is disabled for this list.
            self.source_root_for_output = None

        added = sum(1 for name in filenames if self.add_path(Path(name)))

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
        self.source_root_for_output = source_folder

        added = 0

        try:
            for path in iter_pub_files(source_folder, self.include_subfolders.get()):
                if self.add_path(path):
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

        self.files = [p for p in self.files if normalize_key(p) in self.file_keys]

        if not self.files:
            self.source_root_for_output = None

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
        self.source_root_for_output = None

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
                if self.add_path(path):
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
        self.source_root_for_output = source_folder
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

        return ConversionSettings(
            output_mode=mode,
            output_folder=folder,
            overwrite_existing=self.overwrite_existing.get(),
            include_document_properties=self.include_document_properties.get(),
            use_pdfa=self.use_pdfa.get(),
            show_publisher_window=self.show_publisher_window.get(),
            intent=INTENT_CHOICES[self.intent_label.get()],
            print_style=PRINT_STYLE_CHOICES[self.print_style_label.get()],
            source_root=self.source_root_for_output,
            preserve_subfolders=self.preserve_subfolders.get(),
        )

    # -----------------------------------------------------------------------
    # Conversion controls
    # -----------------------------------------------------------------------

    def start_conversion(self) -> None:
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

        if not self.files:
            messagebox.showinfo("No files", "Add one or more .pub files first.")
            return

        settings = self.current_settings()

        if settings is None:
            return

        for path in self.files:
            key = normalize_key(path)

            if self.tree.exists(key):
                values = list(self.tree.item(key, "values"))
                values[2] = "Queued"
                self.tree.item(key, values=values)

        self.cancel_event.clear()
        self.progress.configure(value=0, maximum=len(self.files))
        self.start_btn.configure(state=tk.DISABLED)
        self.stop_btn.configure(state=tk.NORMAL)
        self.status_text.set("Converting...")
        self.log_line("--- Conversion started ---")

        self.worker = ConversionWorker(
            list(self.files),
            settings,
            self.ui_queue,
            self.cancel_event,
        )
        self.worker.start()

    def stop_conversion(self) -> None:
        self.cancel_event.set()
        self.status_text.set("Will stop after the current file finishes.")
        self.stop_btn.configure(state=tk.DISABLED)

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

                elif kind == "progress":
                    self.progress.configure(value=message[1])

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

                    self._finish_ui()

        except queue.Empty:
            pass

        finally:
            self.after(100, self._drain_ui_queue)

    def _finish_ui(self) -> None:
        self.start_btn.configure(state=tk.NORMAL)
        self.stop_btn.configure(state=tk.DISABLED)
        self.worker = None


def main() -> int:
    app = PublisherPdfGui()
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

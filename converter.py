"""
Publisher-to-PDF conversion logic.

Drives Microsoft Publisher through late-bound COM automation (pywin32) and
contains everything needed to convert a batch of files: choosing output
paths, exporting safely, guarding against stuck documents, and the
background worker. It has no GUI dependencies, so it can be used from the
command line and tested on any OS without Publisher installed.
"""

from __future__ import annotations

import csv
import gc
import logging
import os
import queue
import shutil
import signal
import sqlite3
import subprocess
import sys
import tempfile
import threading
import time
import traceback
from collections import Counter
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Callable, Iterable

logger = logging.getLogger("pub_to_pdf_convert")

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


OUTPUT_MODES = ("same_folder", "chosen_folder")

MAX_TIMEOUT_SECONDS = 3600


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
    # Keep one Publisher running across files (faster) instead of starting
    # a fresh instance per file (most isolated).
    reuse_publisher: bool = False
    # "publisher", "libreoffice", or "auto" (Publisher if installed, else
    # LibreOffice). The worker resolves "auto" before converting.
    engine: str = "publisher"
    # Leave alone files whose PDF already exists and is up to date, instead of
    # writing a numbered copy. Cannot be combined with overwrite_existing.
    skip_existing: bool = False

    def __post_init__(self) -> None:
        if self.skip_existing and self.overwrite_existing:
            raise ValueError("overwrite_existing and skip_existing cannot both be set.")


# Final per-file outcomes, as reported in "result" events and reports.
STATUS_DONE = "Done"
STATUS_FAILED = "Failed"
STATUS_TIMED_OUT = "Timed out"
STATUS_CANCELLED = "Cancelled"
STATUS_SKIPPED = "Skipped"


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


def format_time(seconds: float) -> str:
    """Format seconds into HH:MM:SS or MM:SS."""
    m, s = divmod(int(seconds), 60)
    h, m = divmod(m, 60)
    if h > 0:
        return f"{h:02d}:{m:02d}:{s:02d}"
    return f"{m:02d}:{s:02d}"


def iter_pub_files(
    folder: Path,
    recursive: bool,
    on_error: Callable[[OSError], None] | None = None,
    should_stop: Callable[[], bool] | None = None,
) -> Iterable[Path]:
    """
    Yield .pub files from a folder.

    Temporary Publisher lock files such as ~$example.pub are skipped.

    When recursing, a subfolder that can't be read (e.g. access denied) is
    reported to on_error and skipped rather than aborting the whole scan.
    An unreadable top-level folder still raises.

    should_stop is checked for each folder; once it returns True the scan
    raises CancelledError.
    """
    def check_stop() -> None:
        if should_stop is not None and should_stop():
            raise CancelledError()

    check_stop()

    if recursive:
        def walk_error(exc: OSError) -> None:
            if exc.filename is not None and normalize_key(Path(exc.filename)) == normalize_key(folder):
                raise exc

            if on_error is not None:
                on_error(exc)

        paths = []

        for dirpath, _dirnames, filenames in os.walk(folder, onerror=walk_error):
            check_stop()
            paths.extend(Path(dirpath) / name for name in filenames)
    else:
        paths = [path for path in folder.iterdir() if path.is_file()]

    for path in sorted(paths, key=lambda p: str(p).lower()):
        if path.name.startswith("~$"):
            continue

        if path.suffix.lower() == ".pub":
            yield path


def output_folder_to_open(outputs: list[Path]) -> Path | None:
    """
    Pick the folder to show after a run: the one folder all PDFs went to,
    or the deepest folder containing all of them. If the only shared
    ancestor is a drive root (or there is none), fall back to the first
    PDF's folder rather than opening an unhelpfully broad location.
    """
    parents = list(dict.fromkeys(path.parent for path in outputs))

    if not parents:
        return None

    if len(parents) == 1:
        return parents[0]

    try:
        common = Path(os.path.commonpath([str(p) for p in parents]))
    except ValueError:
        return parents[0]

    if common == Path(common.anchor):
        return parents[0]

    return common


REPORT_FIELDS = ("source", "status", "output", "error")


def write_report(path: Path, rows: list[dict[str, str]]) -> None:
    """Write per-file results (dicts keyed by REPORT_FIELDS) as CSV."""
    path.parent.mkdir(parents=True, exist_ok=True)

    # utf-8-sig so Excel opens non-ASCII file names correctly.
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=REPORT_FIELDS)
        writer.writeheader()
        writer.writerows(rows)


class ReportWriter:
    """
    Writes the CSV report one row at a time, so a long run that is stopped
    or crashes still leaves a report of everything it finished.
    """

    def __init__(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self._handle = open(path, "w", newline="", encoding="utf-8-sig")
        self._writer = csv.DictWriter(self._handle, fieldnames=REPORT_FIELDS)
        self._writer.writeheader()
        self._handle.flush()

    def add(self, row: dict[str, str]) -> None:
        self._writer.writerow(row)
        self._handle.flush()

    def close(self) -> None:
        self._handle.close()


def make_unique_path(path: Path, used_output_keys: set[str], check_disk: bool = True) -> Path:
    """
    Return a unique path.

    If example.pdf already exists, this returns example (2).pdf,
    example (3).pdf, and so on. With check_disk=False, only names already
    produced in this run count as taken (used when overwriting, so that
    re-running a batch replaces its own earlier output).
    """
    candidate = path
    counter = 2

    while (check_disk and candidate.exists()) or normalize_key(candidate) in used_output_keys:
        candidate = path.with_name(f"{path.stem} ({counter}){path.suffix}")
        counter += 1

    return candidate


def expected_pdf_path(
    source_pub: Path,
    settings: ConversionSettings,
    source_root: Path | None = None,
) -> Path:
    """
    The PDF path a .pub file maps to, before any renaming to avoid clashes.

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

    return base


def target_pdf_path(
    source_pub: Path,
    settings: ConversionSettings,
    used_output_keys: set[str],
    source_root: Path | None = None,
) -> Path:
    """Decide where the PDF should be written, avoiding clashes."""
    base = expected_pdf_path(source_pub, settings, source_root)

    # Even if overwriting is enabled, never overwrite another output created
    # earlier in this same conversion run.
    already_used_this_run = normalize_key(base) in used_output_keys

    if settings.overwrite_existing and not already_used_this_run:
        return base

    return make_unique_path(base, used_output_keys, check_disk=not settings.overwrite_existing)


# Some drives (FAT, some network shares) only store times to within 2 seconds.
TIMESTAMP_TOLERANCE_NS = 2_000_000_000


@dataclass(frozen=True)
class FileStamp:
    """A file's size and modified time, used to notice that it has changed."""

    mtime_ns: int
    size: int

    @classmethod
    def of(cls, path: Path) -> FileStamp | None:
        try:
            info = path.stat()
        except OSError:
            return None

        return cls(info.st_mtime_ns, info.st_size)

    def matches(self, other: FileStamp | None) -> bool:
        return (
            other is not None
            and self.size == other.size
            and abs(self.mtime_ns - other.mtime_ns) <= TIMESTAMP_TOLERANCE_NS
        )


@dataclass(frozen=True)
class OutputEntry:
    """What is remembered about one PDF. Entries from v1.3.0 or earlier have no stamps."""

    source_key: str
    source_stamp: FileStamp | None = None  # the .pub, just before converting
    pdf_stamp: FileStamp | None = None  # the PDF, just after converting


class OutputRecord:
    """
    Remembers which .pub file each PDF was made from, and what both files
    looked like at the time.

    "Skip existing" needs this: when two files are both called x.pub, finding
    an x.pdf doesn't say which of them it came from, or whether that file has
    changed since. The record is a small SQLite database, saved after every
    file. If it can't be used, the current run is still tracked in memory.

    Use it from one thread only.
    """

    _STAMP_COLUMNS = ("source_mtime_ns", "source_size", "pdf_mtime_ns", "pdf_size")

    def __init__(self, path: Path | None = None):
        self._entries: dict[str, OutputEntry] = {}  # this run, by PDF key
        self._db: sqlite3.Connection | None = None

        if path is None:
            return

        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            self._db = sqlite3.connect(path)
            # Locked, so two copies of the app can't both add the columns.
            self._db.execute("BEGIN IMMEDIATE")
            self._db.execute("CREATE TABLE IF NOT EXISTS outputs (pdf TEXT PRIMARY KEY, source TEXT NOT NULL)")
            self._db.execute("CREATE INDEX IF NOT EXISTS outputs_source ON outputs (source)")
            existing = {row[1] for row in self._db.execute("PRAGMA table_info(outputs)")}

            for column in self._STAMP_COLUMNS:
                if column not in existing:
                    self._db.execute(f"ALTER TABLE outputs ADD COLUMN {column} INTEGER")

            self._db.commit()
        except (OSError, sqlite3.Error) as exc:
            self._stop_saving(exc)

    def _stop_saving(self, exc: Exception) -> None:
        logger.warning("Could not use the record of converted files: %s", exc)
        self.close()

    def _saved(self, column: str, key: str) -> dict[str, OutputEntry]:
        if self._db is None:
            return {}

        try:
            rows = self._db.execute(
                f"SELECT pdf, source, {', '.join(self._STAMP_COLUMNS)} FROM outputs WHERE {column} = ? ORDER BY pdf",
                (key,),
            ).fetchall()
        except sqlite3.Error as exc:
            self._stop_saving(exc)
            return {}

        def stamp(mtime_ns: int | None, size: int | None) -> FileStamp | None:
            return None if mtime_ns is None or size is None else FileStamp(mtime_ns, size)

        return {row[0]: OutputEntry(row[1], stamp(row[2], row[3]), stamp(row[4], row[5])) for row in rows}

    def entry_for(self, pdf: Path) -> OutputEntry | None:
        """What is known about a PDF, or None if this app has no record of it."""
        key = normalize_key(pdf)
        return self._entries.get(key) or self._saved("pdf", key).get(key)

    def pdfs_from(self, source_pub: Path, folder: Path) -> list[tuple[Path, OutputEntry]]:
        """The PDFs in folder that were made from source_pub and still exist."""
        source_key = normalize_key(source_pub)
        folder_key = normalize_key(folder)
        # This run's entries win: it may have replaced a PDF with another file's.
        entries = {**self._saved("source", source_key), **self._entries}
        found = []

        for pdf_key, entry in entries.items():
            pdf = Path(pdf_key)

            if entry.source_key == source_key and normalize_key(pdf.parent) == folder_key and pdf.exists():
                # Keys are lower case on Windows; show the name as it is on disk.
                found.append((folder / pdf.resolve().name, entry))

        return found

    def add(self, source_pub: Path, pdf: Path, source_stamp: FileStamp | None = None) -> None:
        """Remember a new PDF. source_stamp must be from before the conversion."""
        key = normalize_key(pdf)
        entry = OutputEntry(normalize_key(source_pub), source_stamp, FileStamp.of(pdf))
        self._entries[key] = entry

        if self._db is None:
            return

        values: list[str | int | None] = [key, entry.source_key]

        for stamp in (entry.source_stamp, entry.pdf_stamp):
            values += [stamp.mtime_ns, stamp.size] if stamp else [None, None]

        try:
            self._db.execute(
                f"INSERT OR REPLACE INTO outputs (pdf, source, {', '.join(self._STAMP_COLUMNS)}) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                values,
            )
            self._db.commit()
        except sqlite3.Error as exc:
            self._stop_saving(exc)

    def close(self) -> None:
        if self._db is not None:
            self._db.close()
            self._db = None


@dataclass(frozen=True)
class ExistingPdf:
    """What "skip existing" found for a file."""

    up_to_date: Path | None = None  # nothing to do
    outdated: Path | None = None  # an older PDF of this file
    can_replace: bool = False  # the outdated PDF is ours, and untouched since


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


def try_set(obj, attr: str, value) -> bool:
    """
    Safely set a COM property when it exists. Returns False if it could not
    be set.

    Publisher versions differ, so missing properties are ignored.
    """
    try:
        setattr(obj, attr, value)
        return True
    except Exception:
        return False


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


def close_publisher_document(doc) -> bool:
    """
    Close a Publisher document. Returns False if Publisher refused, so a
    reused instance can be recycled before the next file.

    Document.Close takes no arguments. Documents are opened read-only, so
    there are no unsaved changes to discard.
    """
    try:
        doc.Close()
        return True
    except Exception:
        logger.warning("Publisher did not close the document cleanly.", exc_info=True)
        return False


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


def partial_pdf_path(target_pdf: Path) -> Path:
    """
    Return the temporary path a PDF is exported to before being moved into
    place. It lives beside the target so the final move is a same-volume
    rename, and is deterministic so a timed-out conversion can clean it up.
    """
    return target_pdf.with_name(f"~{target_pdf.stem}.partial.pdf")


def remove_file_quietly(path: Path) -> None:
    try:
        path.unlink(missing_ok=True)
    except Exception:
        pass


def write_pdf_atomically(target_pdf: Path, write_to) -> None:
    """
    Call write_to(partial_path) to produce a PDF, then move it onto target_pdf.

    The target is only touched once a complete, non-empty PDF exists, so a
    failed or timed-out export never destroys an existing PDF (when
    overwriting) or leaves a truncated one behind.
    """
    target_pdf.parent.mkdir(parents=True, exist_ok=True)
    partial = partial_pdf_path(target_pdf)
    remove_file_quietly(partial)

    try:
        write_to(partial)

        if not partial.exists() or partial.stat().st_size == 0:
            raise RuntimeError("Publisher reported success, but the PDF was not created.")

        try:
            os.replace(partial, target_pdf)
        except PermissionError as exc:
            raise RuntimeError(
                f"Could not replace {target_pdf.name}. "
                "Is it open in another program?"
            ) from exc
    finally:
        remove_file_quietly(partial)


def start_publisher(settings: ConversionSettings):
    """Launch a new, hidden-by-default Publisher instance for automation."""
    if DispatchEx is None:
        raise RuntimeError("pywin32 is not installed. Run: py -m pip install pywin32")

    app = DispatchEx("Publisher.Application")

    if not try_set(app, "AutomationSecurity", MSO_AUTOMATION_SECURITY_FORCE_DISABLE):
        logger.warning(
            "Could not turn off automatic macros (AutomationSecurity) in this "
            "Publisher version. Conversion continues."
        )
    try_set(app, "ScreenUpdating", False)
    try_set(app, "DisplayAlerts", False)
    try_set(app, "Visible", bool(settings.show_publisher_window))

    return app


def quit_publisher(app) -> None:
    if app is None:
        return

    try:
        app.Quit()
    except Exception:
        pass


def convert_with_app(
    app,
    source_pub: Path,
    target_pdf: Path,
    settings: ConversionSettings,
) -> bool:
    """
    Convert one .pub file using an already-running Publisher instance.
    Returns whether the document closed cleanly.
    """
    doc = None
    closed = True

    try:
        doc = open_publisher_document(app, source_pub)

        try:
            app.ActiveWindow.Visible = bool(settings.show_publisher_window)
        except Exception:
            pass

        write_pdf_atomically(
            target_pdf,
            lambda partial: export_document_to_pdf(doc, partial, settings),
        )

    finally:
        if doc is not None:
            closed = close_publisher_document(doc)

    return closed


def start_publisher_tracked(settings: ConversionSettings):
    """
    Start Publisher and return (app, pids of the process(es) it started).

    The process list is read immediately before and after starting, so only
    processes that appeared in between are counted. That keeps a Publisher
    the user opened themselves out of the set that a timeout may force-close.
    """
    before = _list_publisher_pids()
    app = start_publisher(settings)
    return app, _list_publisher_pids() - before


def convert_one_file(
    source_pub: Path,
    target_pdf: Path,
    settings: ConversionSettings,
    on_started: Callable[[set[int]], None] | None = None,
) -> None:
    """
    Convert one .pub file to one .pdf file.

    A fresh Publisher instance is used for each file. This is slower than
    reusing one instance (see PublisherSession), but it is more reliable for
    bulk conversion because one bad document is less likely to poison the
    whole batch.
    """
    app = None

    try:
        app, pids = start_publisher_tracked(settings)

        if on_started is not None:
            on_started(pids)

        convert_with_app(app, source_pub, target_pdf, settings)

    finally:
        quit_publisher(app)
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


# How many files a reused Publisher instance converts before it is restarted,
# so slow resource leaks inside Publisher can't build up over a huge batch.
SESSION_RESTART_EVERY = 25


class _ConversionJob:
    def __init__(self, source_pub: Path, target_pdf: Path, settings: ConversionSettings):
        self.source_pub = source_pub
        self.target_pdf = target_pdf
        self.settings = settings
        self.done = threading.Event()
        self.exc_info = None


class _SessionThread(threading.Thread):
    """
    Owns one Publisher instance. COM objects belong to the thread that
    created them, so every call to this instance happens on this thread.
    """

    def __init__(self, restart_every: int):
        super().__init__(daemon=True)
        self.jobs: queue.Queue[_ConversionJob | None] = queue.Queue()
        self.restart_every = restart_every
        self.pids: set[int] = set()

    def run(self) -> None:
        if pythoncom is not None:
            pythoncom.CoInitialize()

        app = None
        converted = 0

        try:
            while True:
                job = self.jobs.get()

                if job is None:
                    break

                try:
                    if app is None or converted >= self.restart_every:
                        quit_publisher(app)
                        app = None
                        app, self.pids = start_publisher_tracked(job.settings)
                        converted = 0

                    closed = convert_with_app(app, job.source_pub, job.target_pdf, job.settings)
                    converted += 1

                    if not closed:
                        # The document is still open in this instance, so the
                        # next file would be opened into a dirty state.
                        quit_publisher(app)
                        app = None

                except BaseException:
                    job.exc_info = sys.exc_info()
                    # Don't trust an instance that just failed; start fresh
                    # for the next file.
                    quit_publisher(app)
                    app = None

                finally:
                    job.done.set()

        finally:
            quit_publisher(app)
            app = None
            gc.collect()

            if pythoncom is not None:
                pythoncom.CoUninitialize()


class PublisherSession:
    """
    Reuses one Publisher instance across many files, which is much faster
    than starting Publisher for every file.

    The instance is restarted after any failure and every
    SESSION_RESTART_EVERY files. If a file gets stuck, abandon() force-closes
    the instance and the next file starts a new one.
    """

    def __init__(self, restart_every: int = SESSION_RESTART_EVERY):
        self.restart_every = restart_every
        self._thread: _SessionThread | None = None

    def submit(self, source_pub: Path, target_pdf: Path, settings: ConversionSettings) -> _ConversionJob:
        if self._thread is None or not self._thread.is_alive():
            self._thread = _SessionThread(self.restart_every)
            self._thread.start()

        job = _ConversionJob(source_pub, target_pdf, settings)
        self._thread.jobs.put(job)
        return job

    def abandon(self) -> set[int]:
        """Force-close the current instance. Returns the PIDs that were killed."""
        thread = self._thread
        self._thread = None

        if thread is None:
            return set()

        pids = set(thread.pids)

        for pid in pids:
            _force_kill_process(pid)

        # Once its stuck call fails, the old thread finds this and exits.
        thread.jobs.put(None)
        return pids

    def close(self) -> None:
        thread = self._thread
        self._thread = None

        if thread is not None:
            thread.jobs.put(None)
            thread.join(30)


# ---------------------------------------------------------------------------
# Conversion engines.
#
# Microsoft Publisher gives the most faithful output but must be installed
# (and is no longer sold or supported). LibreOffice can also read .pub files
# through its libmspub importer: less faithful for complex layouts, but free,
# and it works on machines (and operating systems) without Publisher.
# ---------------------------------------------------------------------------

ENGINE_AUTO = "auto"
ENGINE_PUBLISHER = "publisher"
ENGINE_LIBREOFFICE = "libreoffice"
ENGINES = (ENGINE_AUTO, ENGINE_PUBLISHER, ENGINE_LIBREOFFICE)

ENGINE_CHOICES = {
    "Automatic (Publisher if installed, else LibreOffice)": ENGINE_AUTO,
    "Microsoft Publisher": ENGINE_PUBLISHER,
    "LibreOffice (no Publisher needed)": ENGINE_LIBREOFFICE,
}

# Publisher-only settings that the LibreOffice engine doesn't use.
LIBREOFFICE_IGNORED_OPTIONS = "quality intent, print style and the document properties setting"


def publisher_installed() -> bool:
    """True if Publisher's COM server is registered (so DispatchEx can start it)."""
    if not is_windows() or DispatchEx is None or pywintypes is None:
        return False

    try:
        # Resolves the ProgID the same way COM itself will, including
        # Click-to-Run Office installs.
        pywintypes.IID("Publisher.Application")
        return True
    except Exception:
        return False


def find_soffice() -> Path | None:
    """
    Locate LibreOffice's soffice executable. The PUB2PDF_SOFFICE environment
    variable overrides the search, for non-standard installs.
    """
    override = os.environ.get("PUB2PDF_SOFFICE")
    if override:
        path = Path(override)
        return path if path.is_file() else None

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return Path(found)

    candidates: list[Path] = []

    if is_windows():
        for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)")):
            if base:
                candidates.append(Path(base) / "LibreOffice" / "program" / "soffice.exe")
    elif sys.platform == "darwin":
        candidates.append(Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"))

    return next((path for path in candidates if path.is_file()), None)


def resolve_engine(requested: str) -> str:
    """
    Turn the requested engine (possibly "auto") into the one to use, or
    raise RuntimeError explaining why neither is usable.
    """
    if requested == ENGINE_PUBLISHER:
        # pywin32 only installs on Windows, so this covers both cases.
        if pythoncom is None:
            if not is_windows():
                raise RuntimeError("Microsoft Publisher conversion requires Windows.")
            raise RuntimeError("pywin32 is not installed. Run: py -m pip install pywin32")
        return ENGINE_PUBLISHER

    if requested == ENGINE_LIBREOFFICE:
        if find_soffice() is None:
            raise RuntimeError(
                "LibreOffice was not found. Install it from libreoffice.org, or set "
                "the PUB2PDF_SOFFICE environment variable to the path of soffice."
            )
        return ENGINE_LIBREOFFICE

    if requested != ENGINE_AUTO:
        raise ValueError(f"Unknown conversion engine: {requested!r}")

    if publisher_installed():
        return ENGINE_PUBLISHER

    if find_soffice() is not None:
        return ENGINE_LIBREOFFICE

    raise RuntimeError(
        "Neither Microsoft Publisher nor LibreOffice was found. Install one of "
        "them to convert files (LibreOffice is free from libreoffice.org)."
    )


def _libreoffice_profile_uri() -> str:
    """
    A dedicated LibreOffice profile. Without one, a headless conversion
    hands its work to any LibreOffice window the user already has open and
    exits without converting anything.
    """
    # Per process, so two copies of the app (or CLI runs) never share a profile.
    profile = Path(tempfile.gettempdir()) / f"pub_to_pdf_convert_libreoffice_profile_{os.getpid()}"
    return profile.as_uri()


def _libreoffice_export_filter(settings: ConversionSettings) -> str:
    # .pub files open in LibreOffice Draw, so use Draw's PDF exporter.
    if settings.use_pdfa:
        # PDF/A-1b, matching Publisher's UseISO19005_1 option.
        return 'pdf:draw_pdf_Export:{"SelectPdfVersion":{"type":"long","value":"1"}}'
    return "pdf:draw_pdf_Export"


def _soffice_command(soffice: Path) -> list[str]:
    return [str(soffice)]


def _kill_process_tree(process: subprocess.Popen) -> None:
    if is_windows():
        _force_kill_process(process.pid)
    else:
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except Exception:
            process.kill()

    try:
        process.wait(5)
    except Exception:
        pass


def convert_with_libreoffice(
    source_pub: Path,
    target_pdf: Path,
    settings: ConversionSettings,
    cancel_event: threading.Event | None = None,
) -> None:
    """
    Convert one .pub file with LibreOffice in headless mode, honoring the
    same timeout and Stop behavior as the Publisher engine.
    """
    soffice = find_soffice()
    if soffice is None:
        raise RuntimeError("LibreOffice was not found.")

    timeout = settings.timeout_seconds
    deadline = time.monotonic() + timeout if timeout and timeout > 0 else None

    def export(partial: Path) -> None:
        with tempfile.TemporaryDirectory(prefix="pub2pdf_", ignore_cleanup_errors=True) as tmp:
            out_dir = Path(tmp)
            console_log = out_dir / "soffice_output.txt"

            command = _soffice_command(soffice) + [
                f"-env:UserInstallation={_libreoffice_profile_uri()}",
                "--headless",
                "--invisible",
                "--norestore",
                "--nolockcheck",
                "--convert-to",
                _libreoffice_export_filter(settings),
                "--outdir",
                str(out_dir),
                str(source_pub),
            ]

            with open(console_log, "wb") as log_handle:
                process = subprocess.Popen(
                    command,
                    stdin=subprocess.DEVNULL,
                    stdout=log_handle,
                    stderr=subprocess.STDOUT,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    # Own process group, so a stuck conversion can be killed
                    # along with any helper processes it started.
                    start_new_session=not is_windows(),
                )

                while True:
                    try:
                        process.wait(0.2)
                        break
                    except subprocess.TimeoutExpired:
                        pass

                    if cancel_event is not None and cancel_event.is_set():
                        _kill_process_tree(process)
                        raise CancelledError()

                    if deadline is not None and time.monotonic() >= deadline:
                        _kill_process_tree(process)
                        raise TimeoutError(
                            f"Conversion did not finish within {timeout:.0f}s and appeared "
                            "to be stuck. LibreOffice was force-closed."
                        )

            produced = out_dir / f"{source_pub.stem}.pdf"

            if not produced.exists():
                output = console_log.read_text(encoding="utf-8", errors="replace").strip()
                detail = f" LibreOffice said: {output[-500:]}" if output else ""
                raise RuntimeError(
                    f"LibreOffice could not convert this file (exit code {process.returncode}).{detail}"
                )

            shutil.move(str(produced), str(partial))

    write_pdf_atomically(target_pdf, export)


def convert_one_file_with_timeout(
    source_pub: Path,
    target_pdf: Path,
    settings: ConversionSettings,
    cancel_event: threading.Event | None = None,
    session: PublisherSession | None = None,
) -> None:
    """
    Convert one file with a timeout so one stuck document cannot freeze the
    whole batch, and so Stop can abandon the current file.

    Publisher can block indefinitely on a modal dialog (a corrupted file,
    a password-protected file, a missing add-in, etc.) even with
    DisplayAlerts turned off. Because that block happens inside a
    synchronous COM call, the only way to recover is to run the conversion
    on another thread and, if it doesn't finish in time (or the user
    stops the batch), force-close the Publisher process that thread is
    stuck talking to. Killing the process unblocks the COM call (with an
    error), so the helper thread is not left running forever, and it lets
    the batch move on to the next file.

    With a session, the file is converted by the session's long-lived
    Publisher instance; otherwise a fresh instance is started for it.

    A timeout of 0 disables the time limit, but Stop still works.
    """
    if settings.engine == ENGINE_LIBREOFFICE:
        convert_with_libreoffice(source_pub, target_pdf, settings, cancel_event)
        return

    timeout = settings.timeout_seconds
    deadline = time.monotonic() + timeout if timeout and timeout > 0 else None

    if session is not None:
        job = session.submit(source_pub, target_pdf, settings)
        done = job.done

        def kill_stuck_publisher() -> set[int]:
            return session.abandon()

        def outcome():
            return job.exc_info

    else:
        result: dict[str, object] = {"pids": set()}
        done = threading.Event()

        def _run() -> None:
            if pythoncom is not None:
                pythoncom.CoInitialize()

            try:
                convert_one_file(
                    source_pub,
                    target_pdf,
                    settings,
                    on_started=lambda pids: result.__setitem__("pids", pids),
                )
            except BaseException:
                result["exc_info"] = sys.exc_info()
            finally:
                if pythoncom is not None:
                    pythoncom.CoUninitialize()
                done.set()

        threading.Thread(target=_run, daemon=True).start()

        def kill_stuck_publisher() -> set[int]:
            started = set(result.get("pids", set()))

            for pid in started:
                _force_kill_process(pid)

            return started

        def outcome():
            return result.get("exc_info")

    cancelled = False

    while not done.wait(0.2):
        if cancel_event is not None and cancel_event.is_set():
            cancelled = True
            break

        if deadline is not None and time.monotonic() >= deadline:
            break

    if not done.is_set():
        killed = kill_stuck_publisher()

        # Give the helper thread a moment to unwind now that Publisher is
        # gone, then make sure no half-written PDF is left behind.
        done.wait(5)
        remove_file_quietly(partial_pdf_path(target_pdf))

        if cancelled:
            raise CancelledError()

        if killed:
            detail = f"Force-closed Publisher process(es): {sorted(killed)}."
        else:
            detail = "Could not identify the Publisher process to close it automatically."

        raise TimeoutError(
            f"Conversion did not finish within {timeout:.0f}s and appeared to be stuck "
            f"(Publisher may have been waiting on a dialog). {detail}"
        )

    exc_info = outcome()
    if exc_info is not None:
        exc_type, exc_value, exc_tb = exc_info
        raise exc_value.with_traceback(exc_tb)


class ConversionWorker(threading.Thread):
    """
    Converts a batch of files on a background thread.

    Progress is reported as tuples put on ui_queue:
      ("progress_setup", total)            before the first file
      ("file_status", source, status)      e.g. "Converting"
      ("result", source, status, target, error)
                                           once per finished file; status is
                                           one of the STATUS_* values, error
                                           is "" on success
      ("progress", files_finished)
      ("log", text) / ("debug", traceback_text)
      ("fatal", message)                   the batch could not start
      ("done", succeeded, failed, cancelled)
    """

    def __init__(
        self,
        files: list[Path],
        source_roots: dict[str, Path | None],
        settings: ConversionSettings,
        ui_queue: queue.Queue,
        cancel_event: threading.Event,
        pause_event: threading.Event,
        record_path: Path | None = None,
    ):
        super().__init__(daemon=True)
        # Where to remember which .pub each PDF came from (see OutputRecord).
        self.record_path = record_path
        self.files = files
        self.source_roots = source_roots
        self.settings = settings
        self.ui_queue = ui_queue
        self.cancel_event = cancel_event
        self.pause_event = pause_event

    def _count_expected_outputs(self) -> Counter[str]:
        """How many files in this batch would like each PDF path."""
        counts: Counter[str] = Counter()

        for source_pub in self.files:
            try:
                root = self.source_roots.get(normalize_key(source_pub))
                counts[normalize_key(expected_pdf_path(source_pub, self.settings, root))] += 1
            except (OSError, RuntimeError, ValueError):
                pass  # Reported when the file's own turn comes.

        return counts

    def _find_existing_pdf(
        self,
        source_pub: Path,
        source_root: Path | None,
        record: OutputRecord,
        expected_counts: Counter[str],
    ) -> ExistingPdf:
        """
        Look for a PDF an earlier run made from this file, and whether the
        file has changed since. When unsure whose PDF it is, report nothing
        so the file is converted: an extra PDF is better than a file that was
        silently missed.
        """
        expected = expected_pdf_path(source_pub, self.settings, source_root)
        current = FileStamp.of(source_pub)

        def is_up_to_date(pdf: Path, made_from: FileStamp | None) -> bool:
            if made_from is not None and current is not None:
                return made_from.matches(current)

            # No record of what it was made from, so go by which is newer.
            made = FileStamp.of(pdf)
            return (
                current is None
                or made is None
                or current.mtime_ns <= made.mtime_ns + TIMESTAMP_TOLERANCE_NS
            )

        recorded = record.pdfs_from(source_pub, expected.parent)

        for pdf, entry in recorded:
            if is_up_to_date(pdf, entry.source_stamp):
                return ExistingPdf(up_to_date=pdf)

        for pdf, entry in recorded:
            # Never replace a PDF that someone has edited since we made it.
            if entry.pdf_stamp is not None and entry.pdf_stamp.matches(FileStamp.of(pdf)):
                return ExistingPdf(outdated=pdf, can_replace=True)

        if recorded:
            return ExistingPdf(outdated=recorded[0][0])

        # A PDF with no record (made by an older version or another program)
        # is taken to be this file's only if no other file here could own it.
        if (
            expected.exists()
            and record.entry_for(expected) is None
            and expected_counts[normalize_key(expected)] == 1
        ):
            if is_up_to_date(expected, None):
                return ExistingPdf(up_to_date=expected)
            return ExistingPdf(outdated=expected)

        return ExistingPdf()

    def emit(self, kind: str, *payload) -> None:
        self.ui_queue.put((kind, *payload))

    def run(self) -> None:
        try:
            engine = resolve_engine(self.settings.engine)
        except Exception as exc:
            self.emit("fatal", str(exc))
            return

        uses_publisher = engine == ENGINE_PUBLISHER
        self.settings = replace(self.settings, engine=engine)

        if uses_publisher:
            pythoncom.CoInitialize()
            self.emit("log", "Converting with Microsoft Publisher.")
        else:
            self.emit("log", f"Converting with LibreOffice ({find_soffice()}).")
            self.emit("log", f"Note: LibreOffice ignores {LIBREOFFICE_IGNORED_OPTIONS}.")

        succeeded = 0
        failed = 0
        used_output_keys: set[str] = set()
        session = PublisherSession() if uses_publisher and self.settings.reuse_publisher else None
        record = OutputRecord(self.record_path)

        try:
            expected_counts = self._count_expected_outputs() if self.settings.skip_existing else Counter()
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

                    existing = ExistingPdf()

                    if self.settings.skip_existing:
                        existing = self._find_existing_pdf(source_pub, source_root, record, expected_counts)

                    if existing.up_to_date is not None:
                        used_output_keys.add(normalize_key(existing.up_to_date))
                        self._report(source_pub, STATUS_SKIPPED, existing.up_to_date)
                        self.emit("log", f"  SKIPPED (PDF is up to date): {source_pub}")
                        continue

                    if existing.outdated is not None and existing.can_replace:
                        target_pdf = existing.outdated
                        self.emit("log", f"  CHANGED since its PDF was made, replacing it: {source_pub}")
                    else:
                        target_pdf = target_pdf_path(
                            source_pub,
                            self.settings,
                            used_output_keys,
                            source_root=source_root,
                        )

                        if existing.outdated is not None:
                            self.emit(
                                "log",
                                f"  CHANGED since its PDF was made. Keeping {existing.outdated.name}, "
                                f"which may have been edited: {source_pub}",
                            )

                    # Taken before converting, so an edit made meanwhile is
                    # noticed next time.
                    source_stamp = FileStamp.of(source_pub)
                    used_output_keys.add(normalize_key(target_pdf))

                    self.emit("file_status", str(source_pub), "Converting")
                    self.emit(
                        "log",
                        f"[{index}/{len(self.files)}] {source_pub} -> {target_pdf}",
                    )

                    convert_one_file_with_timeout(
                        source_pub,
                        target_pdf,
                        self.settings,
                        cancel_event=self.cancel_event,
                        session=session,
                    )

                    record.add(source_pub, target_pdf, source_stamp)
                    succeeded += 1
                    self._report(source_pub, STATUS_DONE, target_pdf)
                    self.emit("log", f"  OK: {target_pdf}")

                except CancelledError:
                    self._report(source_pub, STATUS_CANCELLED, None)
                    self.emit("log", f"  CANCELLED: {source_pub}")
                    raise

                except TimeoutError as exc:
                    failed += 1
                    self._report(source_pub, STATUS_TIMED_OUT, None, format_exception(exc))
                    self.emit("log", f"  TIMED OUT: {source_pub}")
                    self.emit("log", f"  {format_exception(exc)}")
                    self.emit("debug", traceback.format_exc())

                except Exception as exc:
                    failed += 1
                    self._report(source_pub, STATUS_FAILED, None, format_exception(exc))
                    self.emit("log", f"  FAILED: {source_pub}")
                    self.emit("log", f"  {format_exception(exc)}")
                    self.emit("debug", traceback.format_exc())

                finally:
                    self.emit("progress", index)

            self.emit("done", succeeded, failed, False)

        except CancelledError:
            self.emit("done", succeeded, failed, True)

        finally:
            record.close()

            if session is not None:
                session.close()

            if uses_publisher:
                pythoncom.CoUninitialize()

    def _report(self, source_pub: Path, status: str, target_pdf: Path | None, error: str = "") -> None:
        self.emit("file_status", str(source_pub), status)
        self.emit("result", str(source_pub), status, str(target_pdf) if target_pdf else "", error)

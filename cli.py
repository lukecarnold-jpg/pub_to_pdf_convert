"""
Command-line interface:

    pub_to_pdf_convert convert INPUT [INPUT ...] [options]

Converts .pub files (and folders of them) without opening the window, for
scripts, scheduled tasks and large archive runs. Exit code is 0 when every
file converted, 1 when any failed, 2 for usage errors, and 130 when stopped
with Ctrl+C.
"""

from __future__ import annotations

import argparse
import logging
import queue
import sys
import threading
import time
from pathlib import Path

from app_settings import app_data_dir, output_record_path

from converter import (
    ENGINE_AUTO,
    ENGINES,
    PB_INTENT_COMMERCIAL,
    PB_INTENT_MINIMUM,
    PB_INTENT_PRINTING,
    PB_INTENT_STANDARD,
    PRINT_STYLE_CHOICES,
    STATUS_DONE,
    STATUS_SKIPPED,
    ConversionSettings,
    ConversionWorker,
    MAX_TIMEOUT_SECONDS,
    ReportWriter,
    is_windows,
    iter_pub_files,
    resolve_engine,
    normalize_key,
)
from version import APP_VERSION

INTENT_NAMES = {
    "printing": PB_INTENT_PRINTING,
    "commercial": PB_INTENT_COMMERCIAL,
    "standard": PB_INTENT_STANDARD,
    "minimum": PB_INTENT_MINIMUM,
}


def _slug(label: str) -> str:
    return label.lower().replace(",", "").replace(" ", "-")


# "Booklet, side fold" -> "booklet-side-fold", etc.
PRINT_STYLE_NAMES = {_slug(label): value for label, value in PRINT_STYLE_CHOICES.items()}

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="pub_to_pdf_convert convert",
        description="Convert Microsoft Publisher (.pub) files to PDF.",
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        type=Path,
        metavar="INPUT",
        help=".pub files and/or folders containing them",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="folder to save PDFs in (default: beside each .pub file)",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="also convert .pub files in subfolders of input folders",
    )
    parser.add_argument(
        "--flat",
        action="store_true",
        help="with --output, put every PDF directly in the output folder "
        "instead of recreating the input folders' subfolder structure",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="replace existing PDFs (default: add a number to the new file's name)",
    )
    parser.add_argument(
        "--skip-existing",
        action="store_true",
        help="leave alone any file whose PDF already exists and is up to date; files "
        "changed since are converted again (useful for re-running an archive; "
        "cannot be combined with --overwrite)",
    )
    parser.add_argument(
        "--intent",
        choices=INTENT_NAMES,
        default="printing",
        help="PDF quality intent (default: printing)",
    )
    parser.add_argument(
        "--print-style",
        choices=PRINT_STYLE_NAMES,
        default="one-page-per-sheet",
        help="page layout on the PDF sheets (default: one-page-per-sheet)",
    )
    parser.add_argument("--pdfa", action="store_true", help="create PDF/A output for archiving")
    parser.add_argument(
        "--no-document-properties",
        action="store_true",
        help="leave out document metadata such as title and author",
    )
    parser.add_argument(
        "--timeout",
        type=int,
        default=300,
        metavar="SECONDS",
        help="give up on a file after this many seconds; 0 disables (default: 300)",
    )
    parser.add_argument(
        "--engine",
        choices=ENGINES,
        default=ENGINE_AUTO,
        help="converter to use: Microsoft Publisher (best fidelity), LibreOffice "
        "(free, no Publisher needed; ignores --intent, --print-style and "
        "--no-document-properties), or auto: Publisher if installed, otherwise "
        "LibreOffice (default: auto)",
    )
    parser.add_argument(
        "--reuse-publisher",
        action="store_true",
        help="keep one Publisher running between files: much faster, slightly "
        "less isolated if a document misbehaves",
    )
    parser.add_argument(
        "--show-publisher",
        action="store_true",
        help="show the Publisher window while converting",
    )
    parser.add_argument(
        "--report",
        type=Path,
        metavar="CSV",
        help="write a CSV with each file's status, output path and error",
    )
    parser.add_argument("-q", "--quiet", action="store_true", help="only print failures and the summary")
    return parser


def collect_files(inputs: list[Path], recursive: bool, warn) -> tuple[list[Path], dict[str, Path | None]]:
    """
    Expand the inputs into .pub files, remembering which input folder each
    came from so subfolder structure can be recreated in the output folder.
    """
    files: list[Path] = []
    source_roots: dict[str, Path | None] = {}

    def add(path: Path, root: Path | None) -> None:
        key = normalize_key(path)
        if key not in source_roots:
            source_roots[key] = root
            files.append(path)

    for raw in inputs:
        path = raw.expanduser().resolve()

        if path.is_dir():
            for pub in iter_pub_files(
                path,
                recursive,
                on_error=lambda exc: warn(f"Skipped unreadable folder: {exc.filename}"),
            ):
                add(pub, path)
        elif path.is_file() and path.suffix.lower() == ".pub":
            add(path, None)
        elif path.exists():
            warn(f"Skipped (not a .pub file): {raw}")
        else:
            warn(f"Not found: {raw}")

    return files, source_roots


def attach_parent_console() -> None:
    """
    The packaged EXE is a windowed app, so it has no console of its own.
    When run from a terminal, attach to that terminal's console so output
    is visible there.
    """
    if not is_windows() or not getattr(sys, "frozen", False):
        return

    try:
        import ctypes

        ATTACH_PARENT_PROCESS = -1
        if ctypes.windll.kernel32.AttachConsole(ATTACH_PARENT_PROCESS):
            sys.stdout = open("CONOUT$", "w", encoding="utf-8", errors="replace")
            sys.stderr = open("CONOUT$", "w", encoding="utf-8", errors="replace")
            # Start on a fresh line after the prompt, which the shell has
            # already printed because it doesn't wait for windowed apps.
            print()
    except Exception:
        pass


def _log_to_file(text: str) -> None:
    """Keep tracebacks in the same log file the app uses, for bug reports."""
    try:
        log_dir = app_data_dir()
        log_dir.mkdir(parents=True, exist_ok=True)
        with open(log_dir / "log.txt", "a", encoding="utf-8") as handle:
            handle.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {text}\n")
    except OSError:
        pass


def run(argv: list[str]) -> int:
    attach_parent_console()
    # Warnings from the converter (e.g. a setting Publisher refused) go to stderr.
    logging.basicConfig(level=logging.WARNING, format="%(message)s")

    parser = build_parser()
    args = parser.parse_args(argv)

    def say(text: str) -> None:
        if not args.quiet:
            print(text, flush=True)

    def warn(text: str) -> None:
        print(text, file=sys.stderr, flush=True)

    try:
        engine = resolve_engine(args.engine)
    except RuntimeError as exc:
        warn(str(exc))
        return 2

    if not 0 <= args.timeout <= MAX_TIMEOUT_SECONDS:
        parser.error(f"--timeout must be between 0 and {MAX_TIMEOUT_SECONDS}")

    if args.flat and args.output is None:
        parser.error("--flat only applies together with --output")

    if args.overwrite and args.skip_existing:
        parser.error("--overwrite and --skip-existing cannot be used together")

    # Anything the user asked for that could not be read is a problem worth a
    # non-zero exit code, so a scheduled job can't quietly miss files.
    input_problems: list[str] = []

    def note_input_problem(text: str) -> None:
        input_problems.append(text)
        warn(text)

    files, source_roots = collect_files(args.inputs, args.recursive, note_input_problem)

    if not files:
        warn("No .pub files to convert.")
        return 2

    output_folder = None
    if args.output is not None:
        output_folder = args.output.expanduser().resolve()
        try:
            output_folder.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            warn(f"Could not create output folder {output_folder}: {exc}")
            return 2

    report = None
    if args.report is not None:
        try:
            report = ReportWriter(args.report)
        except OSError as exc:
            warn(f"Could not write report {args.report}: {exc}")
            return 2

    try:
        settings = ConversionSettings(
            output_mode="chosen_folder" if output_folder else "same_folder",
            output_folder=output_folder,
            overwrite_existing=args.overwrite,
            include_document_properties=not args.no_document_properties,
            use_pdfa=args.pdfa,
            show_publisher_window=args.show_publisher,
            intent=INTENT_NAMES[args.intent],
            print_style=PRINT_STYLE_NAMES[args.print_style],
            preserve_subfolders=not args.flat,
            timeout_seconds=args.timeout,
            reuse_publisher=args.reuse_publisher,
            engine=engine,
            skip_existing=args.skip_existing,
        )

        say(f"Publisher to PDF Converter v{APP_VERSION}: converting {len(files)} file(s)")

        events: queue.Queue = queue.Queue()
        cancel_event = threading.Event()
        worker = ConversionWorker(
            files,
            source_roots,
            settings,
            events,
            cancel_event,
            threading.Event(),
            record_path=output_record_path(),
        )
        worker.start()

        summary = None
        interrupted = False
        skipped = 0
        report_failed = False

        while summary is None:
            try:
                try:
                    event = events.get(timeout=0.2)
                except queue.Empty:
                    if not worker.is_alive() and events.empty():
                        break
                    continue

                kind = event[0]

                if kind == "log":
                    say(event[1])
                elif kind == "debug":
                    _log_to_file(event[1])
                elif kind == "result":
                    _, source, status, output, error = event
                    row = {"source": source, "status": status, "output": output, "error": error}

                    if status == STATUS_SKIPPED:
                        skipped += 1

                    if report is not None and not report_failed:
                        try:
                            report.add(row)
                        except OSError as exc:
                            report_failed = True
                            warn(f"Could not write report {args.report}: {exc}")

                    if status not in (STATUS_DONE, STATUS_SKIPPED) and args.quiet:
                        warn(f"{status.upper()}: {source}\n  {error}")
                elif kind == "fatal":
                    warn(event[1])
                    return 2
                elif kind == "done":
                    summary = event[1:]

            except KeyboardInterrupt:
                # Ctrl+C: let the worker close Publisher and finish cleanly.
                if not interrupted:
                    interrupted = True
                    cancel_event.set()
                    warn("Stopping...")

        worker.join()

    finally:
        if report is not None:
            report.close()

    if report is not None and not report_failed:
        say(f"Report written to {args.report}")

    if summary is None:
        warn("The conversion ended unexpectedly.")
        return 1

    succeeded, failed, cancelled = summary
    print(
        f"{'Stopped' if cancelled else 'Finished'}: {succeeded} succeeded, "
        f"{failed} failed, {skipped} skipped.",
        flush=True,
    )

    if cancelled:
        return 130
    if failed or input_problems or report_failed:
        return 1
    return 0

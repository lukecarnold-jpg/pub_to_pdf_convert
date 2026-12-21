"""
Where per-user app data lives, and validation of remembered settings.
"""

from __future__ import annotations

import os
from pathlib import Path

from converter import (
    ENGINE_CHOICES,
    INTENT_CHOICES,
    MAX_TIMEOUT_SECONDS,
    OUTPUT_MODES,
    PRINT_STYLE_CHOICES,
    is_windows,
)

def _is_bool(value) -> bool:
    return isinstance(value, bool)


def _is_str(value) -> bool:
    return isinstance(value, str)


def _is_one_of(choices):
    return lambda value: isinstance(value, str) and value in choices


def _is_timeout(value) -> bool:
    return (
        isinstance(value, int)
        and not isinstance(value, bool)
        and 0 <= value <= MAX_TIMEOUT_SECONDS
    )


# Every remembered setting, with a check its saved value must pass to be
# restored. A value that fails (hand-edited file, or a label renamed in a
# newer version) is dropped so the default is used instead.
SETTINGS_VALIDATORS = {
    "output_mode": _is_one_of(OUTPUT_MODES),
    "output_folder": _is_str,
    "include_subfolders": _is_bool,
    "overwrite_existing": _is_bool,
    "skip_existing": _is_bool,
    "include_document_properties": _is_bool,
    "use_pdfa": _is_bool,
    "show_publisher_window": _is_bool,
    "open_output_folder_var": _is_bool,
    "intent_label": _is_one_of(INTENT_CHOICES),
    "print_style_label": _is_one_of(PRINT_STYLE_CHOICES),
    "preserve_subfolders": _is_bool,
    "timeout_seconds": _is_timeout,
    "reuse_publisher": _is_bool,
    "engine_label": _is_one_of(ENGINE_CHOICES),
    "bulk_source_folder": _is_str,
    "bulk_output_folder": _is_str,
}


def sanitize_settings(data) -> dict:
    """Return only the saved settings that are known and still valid."""
    if not isinstance(data, dict):
        return {}

    return {
        key: value
        for key, value in data.items()
        if key in SETTINGS_VALIDATORS and SETTINGS_VALIDATORS[key](value)
    }


def app_data_dir() -> Path:
    """Return a per-user directory for persistent app data (settings, logs)."""
    if is_windows():
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    else:
        base = os.path.expanduser("~")
    return Path(base) / "pub_to_pdf_convert"


def output_record_path() -> Path:
    """Database of which .pub file each PDF was made from."""
    return app_data_dir() / "converted.sqlite3"

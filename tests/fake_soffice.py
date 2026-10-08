"""
Stand-in for LibreOffice's soffice, used by test_libreoffice.py.

Behaves like `soffice --convert-to FILTER --outdir DIR INPUT` and decides
what to do from the input's file name: "fail" -> exits without producing a
PDF, "stuck" -> hangs, anything else -> writes DIR/<stem>.pdf containing the
arguments it was given (so tests can check them).
"""

import sys
import time
from pathlib import Path

args = sys.argv[1:]
out_dir = Path(args[args.index("--outdir") + 1])
source = Path(args[-1])

if "fail" in source.name:
    print("Error: source file could not be loaded")
    sys.exit(0)  # Real soffice often exits 0 even when conversion fails.

if "stuck" in source.name:
    time.sleep(60)

(out_dir / f"{source.stem}.pdf").write_text("%PDF-1.7 fake\n" + "\n".join(args), encoding="utf-8")

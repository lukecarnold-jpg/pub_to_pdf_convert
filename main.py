"""
Entry point for the Publisher to PDF converter.

    pub_to_pdf_convert                    open the app
    pub_to_pdf_convert FILE_OR_FOLDER...  open the app with these queued
                                          (e.g. files dropped on the EXE)
    pub_to_pdf_convert convert ...        convert from the command line
                                          (see "convert --help")
    pub_to_pdf_convert --version
"""

from __future__ import annotations

import sys


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv

    if args and args[0] == "convert":
        import cli

        return cli.run(args[1:])

    if args and args[0] in ("--version", "-V", "--help", "-h"):
        import cli
        from version import APP_VERSION

        cli.attach_parent_console()

        if args[0] in ("--version", "-V"):
            print(APP_VERSION)
        else:
            print(__doc__.strip())
        return 0

    import gui

    return gui.main(initial_paths=args)


if __name__ == "__main__":
    raise SystemExit(main())

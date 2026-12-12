"""Command-line entry point for Cell Transit."""
import argparse
import json
import os
import sys
from pathlib import Path

from .report import html_report, text_report

VERSION = "1.0.0"


def arguments(argv):
    parser = argparse.ArgumentParser(
        prog="python -m cell_transit",
        description="Audit selected columns through an XLSX → CSV → XLSX handoff.",
        allow_abbrev=False,
        epilog="Exit 0 for pass, 1 for review, 2 for invalid input or output.",
    )
    parser.add_argument("--version", action="version", version="Cell Transit " + VERSION)
    parser.add_argument("source", type=Path, help="original XLSX")
    parser.add_argument("exchange", type=Path, help="actual UTF-8 CSV export")
    parser.add_argument("returned", type=Path, help="XLSX saved after importing the CSV")
    parser.add_argument("--key", required=True, metavar="COLUMN", help="independent stable row key")
    for flag, hint in (
        ("id", "identifier stored as text"),
        ("date", "calendar date or YYYY-MM-DD"),
        ("blank", "empty, whitespace-only or present"),
    ):
        parser.add_argument("--" + flag, action="append", default=[], metavar="COLUMN",
                            help=hint + " (repeatable)")
    parser.add_argument("--width", action="append", default=[], metavar="COLUMN=N",
                        help="expected character count for an --id column (repeatable)")
    parser.add_argument("--source-sheet", help="exact original sheet name")
    parser.add_argument("--returned-sheet", help="exact returned sheet name")
    parser.add_argument("--json", action="store_true", help="emit stable JSON to stdout")
    parser.add_argument("--html", type=Path, metavar="NEW.html",
                        help="also write a standalone report to a new .html file")
    parser.add_argument("--show-values", action="store_true",
                        help="include potentially private keys and cell values in all outputs")
    args = parser.parse_args(argv)
    widths = {}
    for spec in args.width:
        name, _, width = spec.rpartition("=")
        if (name not in args.id or name in widths or not width.isascii()
                or not width.isdecimal() or len(width) > 5 or not 1 <= int(width) <= 32767):
            parser.error("use --width COLUMN=N once per --id column, with N from 1 to 32767")
        widths[name] = int(width)
    args.widths = widths
    if not (args.id or args.date or args.blank):
        parser.error("select at least one --id, --date or --blank column")
    if args.html and args.html.suffix.lower() != ".html":
        parser.error("--html needs a new file ending in .html")
    return args


class ReportError(Exception):
    """A safe message about the requested output."""


def write_html(path, document):
    # Exclusive creation also prevents following a pre-existing symlink.
    if os.name == "nt" and (":" in path.name or path.name.split(".")[0].upper() in {
        "CON", "PRN", "AUX", "NUL", *("COM" + str(n) for n in range(10)),
        *("LPT" + str(n) for n in range(10)),
    }):
        raise ReportError("Choose a regular HTML file name.")
    try:
        with open(path, "x", encoding="utf-8", newline="\n",
                  opener=lambda name, flags: os.open(name, flags, 0o600)) as handle:
            handle.write(document)
    except FileExistsError:
        raise ReportError("Report already exists. Choose a new --html path.") from None
    except OSError:
        raise ReportError("Cannot write report. Check the destination directory and permissions.") from None


def main(argv=None):
    args = arguments(argv)
    try:
        from .engine import AuditError, audit
    except ImportError:
        print("Install dependencies with python -m pip install -r requirements.txt", file=sys.stderr)
        return 2

    try:
        report = audit(
            args.source, args.exchange, args.returned, key=args.key,
            ids=args.id, dates=args.date, blanks=args.blank, widths=args.widths,
            source_sheet=args.source_sheet, returned_sheet=args.returned_sheet,
            show_values=args.show_values,
        )
        report.update(
            version=VERSION,
            values_included=args.show_values,
            rules=dict(key=args.key, ids=args.id, dates=args.date, blanks=args.blank,
                       widths=args.widths, source_sheet=args.source_sheet,
                       returned_sheet=args.returned_sheet),
        )
        if args.html:
            write_html(args.html, html_report(report))
    except (AuditError, ReportError) as exc:
        if args.json:
            print(json.dumps({"status": "invalid", "error": str(exc)}, sort_keys=True))
        else:
            print("Invalid input or output. " + str(exc), file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(report, ensure_ascii=False, sort_keys=True, indent=2))
    else:
        print(text_report(report))
    return 1 if report["issue_count"] else 0


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace", newline="\n")
    sys.exit(main())

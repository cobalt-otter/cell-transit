"""Command-line entry point for Cell Transit."""
import argparse
import csv
import io
import json
import os
import sys
from contextlib import contextmanager
from pathlib import Path

from .report import html_report, text_report

VERSION = "1.1.0"


def invalid(message, as_json):
    if as_json:
        print(json.dumps({"status": "invalid", "error": message}, sort_keys=True))
    else:
        print("Invalid input or output. " + message, file=sys.stderr)
    return 2


def arguments(argv):
    argv = sys.argv[1:] if argv is None else list(argv)
    parser = argparse.ArgumentParser(
        prog="python -m cell_transit",
        usage=("%(prog)s --demo [--json] [--html NEW.html] [--show-values]\n"
               "       %(prog)s source exchange returned --key COLUMN [checks] [options]"),
        description=(
            "Audit selected columns through an XLSX → CSV → XLSX handoff.\n\n"
            "Try fictional data / 试跑合成样例 (expect REVIEW, exit 1 / 预期复核)\n"
            "  python -m cell_transit --demo --html review.html\n\n"
            "Check your files / 核查自己的文件 (choose --id, --date or --blank)\n"
            "  python -m cell_transit a.xlsx b.csv c.xlsx --key ticket --id student"
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        allow_abbrev=False, exit_on_error=False,
        epilog="Exit 0 for pass, 1 for review, 2 for invalid input or output.",
    )
    parser.add_argument("--version", action="version", version="Cell Transit " + VERSION)
    parser.add_argument("--demo", action="store_true", help="audit temporary fictional files")
    parser.add_argument("source", nargs="?", type=Path, help="original XLSX")
    parser.add_argument("exchange", nargs="?", type=Path, help="actual UTF-8 CSV export")
    parser.add_argument("returned", nargs="?", type=Path, help="XLSX saved after importing the CSV")
    parser.add_argument("--key", metavar="COLUMN", help="independent stable row key")
    for flag, hint in (
        ("id", "identifier stored as text"),
        ("date", "calendar date or YYYY-MM-DD"),
        ("blank", "empty, whitespace-only or present"),
        ("text", "exact text content and storage type"),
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
    parser.add_argument("--csv", type=Path, metavar="NEW.csv",
                        help="also write bounded sample findings to a new .csv file")
    parser.add_argument("--show-values", action="store_true",
                        help="include potentially private keys and cell values in all outputs")
    def usage_error(message):
        options = argv[:argv.index("--")] if "--" in argv else argv
        if "--json" in options:
            parser.exit(invalid(message, True))
        parser.error(message)

    # argparse's default errors can echo extra paths or values into logs.
    try:
        args, extras = parser.parse_known_intermixed_args(argv or ["--help"])
    except argparse.ArgumentError as exc:
        if exc.argument_name in ("--json", "--show-values", "--demo", "--version", "-h/--help"):
            usage_error(f"{exc.argument_name} does not take a value")
        usage_error(f"supply one value for {exc.argument_name}")
    if extras:
        usage_error("unknown option or extra argument. Run with --help to check the syntax")
    if args.demo:
        if (args.source or args.key is not None or args.id or args.date or args.blank or args.text or args.width
                or args.source_sheet is not None or args.returned_sheet is not None):
            usage_error("use --demo only with --json, --html or --show-values")
        args.key, args.id, args.date, args.blank = "ticket", ["student", "badge"], ["day"], ["note"]
        args.width = ["student=5"]
    elif args.returned is None:
        usage_error("supply the original XLSX, exported CSV and returned XLSX in order, or use --demo")
    elif args.key is None:
        usage_error("set --key to an independent, stable column such as --key ticket")

    widths = {}
    for spec in args.width:
        name, _, width = spec.rpartition("=")
        if (name not in args.id or name in widths or not width.isascii()
                or not width.isdecimal() or len(width) > 5 or not 1 <= int(width) <= 32767):
            usage_error("use --width COLUMN=N once per --id column, with N from 1 to 32767")
        widths[name] = int(width)
    args.widths = widths
    if not (args.id or args.date or args.blank or args.text):
        usage_error("select at least one --id, --date, --blank or --text column")
    if args.html and args.html.suffix.lower() != ".html":
        usage_error("--html needs a new file ending in .html")
    if args.csv and args.csv.suffix.lower() != ".csv":
        usage_error("--csv needs a new file ending in .csv")
    return args


@contextmanager
def input_paths(args):
    if not args.demo:
        yield args.source, args.exchange, args.returned
        return

    from runpy import run_path
    from tempfile import TemporaryDirectory

    # Use the bundled generator even if an unrelated "examples" package is installed.
    generator = Path(__file__).resolve().parents[1] / "examples" / "make_demo.py"
    try:
        with TemporaryDirectory(prefix="cell-transit-") as work:
            folder = Path(work) / "demo"
            run_path(str(generator))["create_demo"](folder)
            yield folder / "source.xlsx", folder / "changed.csv", folder / "changed.xlsx"
    except OSError:
        raise ReportError("Check examples/make_demo.py and access to the temporary folder.") from None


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


def _csv_safe(value):
    text = "" if value is None else str(value)
    if text.lstrip(" \t\r\n\ufeff")[:1] in ("=", "+", "-", "@"):
        text = "'" + text
    return text


def write_csv(path, report):
    if os.name == "nt" and (":" in path.name or path.name.split(".")[0].upper() in {
        "CON", "PRN", "AUX", "NUL", *("COM" + str(n) for n in range(10)),
        *("LPT" + str(n) for n in range(10)),
    }):
        raise ReportError("Choose a regular CSV file name.")
    private = report["values_included"]
    header = ["stage", "source_row", "csv_row", "returned_row", "column", "code",
              "before_type", "after_type"]
    if private:
        header.extend(["key", "before", "after"])
    rows = [header]
    for item in report["issues"]:
        row = [
            item["stage"], item["source_row"] or "", item["csv_row"] or "",
            item["returned_row"] or "", _csv_safe(item["column"]), item["code"],
            item["before_type"], item["after_type"],
        ]
        if private:
            row.extend([_csv_safe(item.get("key")), _csv_safe(item.get("before")),
                        _csv_safe(item.get("after"))])
        rows.append(row)
    try:
        with open(path, "x", encoding="utf-8-sig", newline="",
                  opener=lambda name, flags: os.open(name, flags, 0o600)) as handle:
            csv.writer(handle, lineterminator="\r\n").writerows(rows)
    except FileExistsError:
        raise ReportError("CSV already exists. Choose a new --csv path.") from None
    except OSError:
        raise ReportError("Cannot write CSV. Check the destination directory and permissions.") from None


def main(argv=None):
    args = arguments(argv)
    try:
        from .engine import AuditError, audit
    except ImportError:
        return invalid("Install dependencies with python -m pip install -r requirements.txt",
                       args.json)

    rules = dict(key=args.key, ids=args.id, dates=args.date, blanks=args.blank,
                 widths=args.widths, source_sheet=args.source_sheet,
                 returned_sheet=args.returned_sheet)
    try:
        with input_paths(args) as paths:
            report = audit(*paths, **rules, texts=args.text, show_values=args.show_values)
        display_rules = dict(rules)
        if args.text:
            display_rules["texts"] = list(args.text)
        report.update(version=VERSION, values_included=args.show_values, rules=display_rules)
        if args.html:
            write_html(args.html, html_report(report))
        if args.csv:
            write_csv(args.csv, report)
    except (AuditError, ReportError) as exc:
        if args.json:
            print(json.dumps({"status": "invalid", "error": str(exc)}, sort_keys=True))
        else:
            print("Invalid input or output. " + str(exc), file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(report, ensure_ascii=False, sort_keys=True, indent=2))
    else:
        if args.demo:
            print("Demo · 合成样例 | Expect REVIEW with four findings (exit 1).")
        print(text_report(report))
    return 1 if report["issue_count"] else 0


if __name__ == "__main__":
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace", newline="\n")
    sys.exit(main())

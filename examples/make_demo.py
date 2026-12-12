"""Generate a small fictional handoff. Never overwrite an existing directory."""
import argparse
import csv
from datetime import date
from pathlib import Path

from openpyxl import Workbook

HEADER = ("ticket", "student", "badge", "day", "note")
FIRST = ("r-A", "00127", "826491035270146213", date(2026, 3, 4), None)
SECOND = ("r-B", "00352", "826491035270146214", date(2026, 3, 5), "ok, 已核")


def workbook(path, rows):
    book = Workbook()
    sheet = book.active
    sheet.title = "Roster"
    sheet.append(HEADER)
    for row in rows:
        sheet.append(row)
    book.save(path)
    book.close()


def exchange(path, rows):
    with path.open("x", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(HEADER)
        writer.writerows(rows)


def create_demo(folder):
    folder.mkdir()
    workbook(folder / "source.xlsx", [FIRST, SECOND])
    exchange(folder / "clean.csv", [SECOND, FIRST])
    workbook(folder / "clean.xlsx", [SECOND, FIRST])

    # The first student's ID loses two zeros during export. The note gains a space.
    changed = ("r-A", "127", FIRST[2], FIRST[3], " ")
    exchange(folder / "changed.csv", [SECOND, changed])
    # On import the long badge is stored as a number and the month and day flip.
    imported = ("r-A", "127", 826491035270146000, date(2026, 4, 3), " ")
    workbook(folder / "changed.xlsx", [imported, SECOND])

    # A numeric ID was present before export, even though the style pads it.
    book = Workbook()
    sheet = book.active
    sheet.append(HEADER)
    sheet.append(("r-A", 127, *FIRST[2:]))
    sheet["B2"].number_format = "00000"
    sheet.append(SECOND)
    book.save(folder / "numeric-source.xlsx")
    book.close()
    exchange(folder / "duplicate.csv", [FIRST, FIRST])


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", nargs="?", type=Path, default=Path("demo"))
    args = parser.parse_args()
    try:
        create_demo(args.directory)
    except FileExistsError:
        parser.error("Choose a new directory. The requested one already exists.")
    print("Demo ready. See README.md for the audit commands.")

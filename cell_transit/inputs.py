"""Read a bounded, rectangular table without evaluating workbook formulas."""

import csv
import io
import os
import re
import stat
import warnings
from contextlib import closing
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Dict, NamedTuple, Optional, Tuple
from zipfile import ZipFile

from defusedxml.ElementTree import iterparse
from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.xml import DEFUSEDXML
from openpyxl.xml.constants import SHEET_MAIN_NS

MAX_FILE = 16 * 1024**2
MAX_UNPACKED = 96 * 1024**2
MAX_ROWS = 50_000
MAX_COLUMNS = 256
MAX_CELLS = 2_000_000
MAX_FIELD = 32_767


class AuditError(ValueError):
    """A user-facing message that contains no cell contents or paths."""


class Value(NamedTuple):
    kind: str
    text: Optional[str]


class Row(NamedTuple):
    number: int
    values: Tuple[Value, ...]


Table = Dict[str, Row]
EMPTY = Value("empty", None)
MISSING = Value("missing", None)


class _InvalidDate(NamedTuple):
    # Preserve the nonempty cell for row and width checks. Only headers and
    # selected values should stop the audit for an ambiguous date.
    value: date
    reason: str


def _value(cell, is_csv, location):
    if isinstance(cell, _InvalidDate):
        raise AuditError(f"{location}: {cell.reason}")
    raw = cell if is_csv else getattr(cell, "value", None)
    if not is_csv and getattr(cell, "data_type", None) in ("e", "f"):
        raise AuditError(f"{location}: replace formulas and errors with verified values.")
    if raw is None or raw == "":
        return EMPTY
    if isinstance(raw, str):
        if len(raw) > MAX_FIELD or "\0" in raw:
            raise AuditError(f"{location}: remove NUL characters or shorten the field to 32,767 characters.")
        return Value("whitespace" if raw.isspace() else "text", raw)
    if isinstance(raw, bool):
        return Value("boolean", str(raw))
    if isinstance(raw, Decimal):
        text = format(raw, "f") if raw else "0"
        if "." in text:
            text = text.rstrip("0").rstrip(".")
        return Value("number", text)
    if isinstance(raw, datetime) and raw.time() == time.min:
        raw = raw.date()
    if isinstance(raw, date):
        if raw.year == 1900 and raw.month == 2 and raw.day == 28:
            raise AuditError(f"{location}: verify ambiguous Excel serials 59/60 and use ISO text.")
        return Value("datetime" if isinstance(raw, datetime) else "date", raw.isoformat())
    if isinstance(raw, time):
        return Value("time", raw.isoformat())
    if isinstance(raw, timedelta):
        return Value("duration", str(raw))
    raise AuditError(f"{location}: use a supported scalar cell value.")


def _header(row, stage, names):
    if not row or len(row) > MAX_COLUMNS:
        raise AuditError(f"{stage} row 1: supply a header with 1–256 columns.")
    headers = {}
    for index, cell in enumerate(row):
        loc = f"{stage} row 1 column {index + 1}"
        value = _value(cell, stage == "csv", loc)
        if value.kind != "text" or value.text in headers:
            raise AuditError(f"{loc}: use unique, nonblank text headers.")
        headers[value.text] = index
    if any(name not in headers for name in names):
        raise AuditError(f"{stage} row 1: include every requested header exactly as specified.")
    return [headers[name] for name in names]


def _read_rows(rows, stage, names):
    is_csv = stage == "csv"
    header = next(rows, ())
    indexes = _header(header, stage, names)
    table = {}
    for number, row in enumerate(rows, 2):
        loc = f"{stage} row {number}"
        if number > MAX_ROWS + 1 or number * len(header) > MAX_CELLS:
            raise AuditError(f"{loc}: split the table into at most 50,000 data rows and 2,000,000 cells.")
        if not row:
            continue
        if len(row) > len(header) or (is_csv and len(row) != len(header)):
            raise AuditError(f"{loc}: match the width of the header row.")
        if is_csv:
            if any(len(field) > MAX_FIELD or "\0" in field for field in row):
                raise AuditError(f"{loc}: remove NUL characters or shorten fields to 32,767 characters.")
            if not any(row):
                continue
        elif all(cell.value is None or cell.value == "" for cell in row):
            continue
        values = tuple(
            _value(row[i] if i < len(row) else None, is_csv, f"{loc} column {i + 1}")
            for i in indexes
        )
        key = values[0]
        if key.kind != "text" and not (
            key.kind == "number" and key.text.lstrip("-").isdigit()
            and len(key.text.lstrip("-")) <= 15
        ):
            raise AuditError(f"{loc}: use a nonblank text key or an integer of at most 15 digits.")
        if key.text in table:
            raise AuditError(f"{loc}: supply unique keys (duplicate of row {table[key.text].number}).")
        table[key.text] = Row(number, values)
    return table


class _Number(NamedTuple):
    value: Decimal


_ROW = "{" + SHEET_MAIN_NS + "}row"
_CELL = "{" + SHEET_MAIN_NS + "}c"
_VALUE = "{" + SHEET_MAIN_NS + "}v"
_ISO_DAY = re.compile(
    r"[0-9]{4}-[0-9]{2}-[0-9]{2}(?:T[0-9]{2}:[0-9]{2}(?::[0-9]{2}(?:\.[0-9]{1,3})?)?)?"
)


def _decimal(text, loc):
    # Bound the input and exponent before expanding scientific notation.
    if (not text or len(text) > MAX_FIELD
            or not re.fullmatch(r"[+-]?(?:[0-9]+(?:[.][0-9]*)?|[.][0-9]+)(?:[Ee][+-]?[0-9]+)?", text)):
        raise AuditError(f"{loc}: re-save the malformed number as text.")
    number = Decimal(text)
    if not -324 <= number.adjusted() <= 308:
        raise AuditError(f"{loc}: store numbers outside Excel's range as text.")
    return number


def _exact_rows(sheet, stage):
    """Keep openpyxl's typing, replacing binary floats from the original XML.

    Stream both readers in lockstep, rejecting ambiguous coordinates instead of
    silently attributing a value to the wrong physical row or column.
    """
    previous = 0
    # _get_source is the read-only worksheet's XML stream in openpyxl 3.1.
    with sheet._get_source() as xml, closing(sheet.iter_rows()) as rows:
        for _, element in iterparse(xml):
            if element.tag != _ROW:
                continue
            number = int(element.get("r", previous + 1))
            if not previous < number <= MAX_ROWS + 1:
                raise AuditError(f"{stage}: use ordered, unique rows with at most 50,000 data rows.")
            if len(element) > MAX_COLUMNS:
                raise AuditError(f"{stage} row {number}: reduce the table to 256 columns.")
            for _ in range(previous + 1, number):
                if next(rows):
                    raise AuditError(f"{stage}: re-save the inconsistent worksheet rows.")
                yield ()
            loc = f"{stage} row {number}"
            cells = list(next(rows))
            column = 0
            content_width = 0
            for node in element:
                if node.tag != _CELL:
                    raise AuditError(f"{loc}: re-save the malformed worksheet row.")
                address = node.get("r")
                r, c = coordinate_to_tuple(address) if address else (number, column + 1)
                if r != number or not column < c <= min(MAX_COLUMNS, len(cells)):
                    raise AuditError(f"{loc}: use ordered, unique cell coordinates within 256 columns.")
                column = c
                raw = cells[c - 1].value
                # A style-only cell can make a short row look wider. Keep
                # internal gaps and any XML payload, even a formula or zero.
                if raw is not None or len(node):
                    content_width = c
                position = f"{loc} column {c}"
                if type(raw) in (int, float):
                    cells[c - 1] = _Number(_decimal(node.findtext(_VALUE), position))
                elif isinstance(raw, date) and node.get("t") == "d":
                    # openpyxl can parse just the prefix of a typed ISO date.
                    # Never discard offsets, suffixes or sub-millisecond times.
                    token = node.findtext(_VALUE) or ""
                    if not _ISO_DAY.fullmatch(token):
                        cells[c - 1] = _InvalidDate(
                            raw, "verify the ISO date and use a local calendar day."
                        )
                elif (isinstance(raw, datetime) and raw.time() == time.min
                      and node.get("t", "n") == "n"):
                    # openpyxl rounds serials to milliseconds. Do not silently
                    # accept a fractional day rounded to midnight as date-only.
                    serial = _decimal(node.findtext(_VALUE), position)
                    if serial != serial.to_integral_value():
                        cells[c - 1] = _InvalidDate(
                            raw, "verify the fractional day and use date-only values."
                        )
            previous = number
            element.clear()
            del cells[content_width:]
            yield cells
        if next(rows, None) is not None:
            raise AuditError(f"{stage}: re-save the inconsistent worksheet rows.")


def _workbook(stream, stage, names, sheet):
    if not DEFUSEDXML:
        raise AuditError(f"{stage}: install and enable defusedxml before reading XLSX.")
    with ZipFile(stream) as archive:
        entries = archive.infolist()
        if len(entries) > 2000 or sum(e.file_size for e in entries) > MAX_UNPACKED:
            raise AuditError(f"{stage}: reduce the XLSX to 2,000 members and 96 MiB uncompressed.")
        if len(set(archive.namelist())) != len(entries):
            raise AuditError(f"{stage}: re-save the workbook without duplicate ZIP members.")
    stream.seek(0)
    with closing(load_workbook(stream, read_only=True, keep_links=False, data_only=False)) as book:
        sheets = book.worksheets
        if sheet is None and len(sheets) != 1:
            raise AuditError(f"{stage}: specify one worksheet by its exact name.")
        selected = next((ws for ws in sheets if sheet is None or ws.title == sheet), None)
        if selected is None:
            raise AuditError(f"{stage}: check the selected worksheet name.")
        # Some producers leave stale dimensions, silently truncating read-only iteration.
        selected.reset_dimensions()
        with closing(_exact_rows(selected, stage)) as rows:
            return _read_rows(rows, stage, names)


def read_table(path: Path, stage: str, names, sheet=None) -> Table:
    """Translate parser and filesystem errors at the privacy boundary."""
    fd = -1
    raw = None
    try:
        before = path.lstat()
        flags = os.O_RDONLY | getattr(os, "O_NONBLOCK", 0) | getattr(os, "O_NOFOLLOW", 0)
        fd = os.open(path, flags)
        raw = os.fdopen(fd, "rb")
        fd = -1
        info = os.fstat(raw.fileno())
        if (stat.S_ISLNK(before.st_mode) or not stat.S_ISREG(before.st_mode)
                or not stat.S_ISREG(info.st_mode) or not os.path.samestat(before, info)
                or info.st_size > MAX_FILE):
            raise AuditError(f"{stage}: supply a regular file of at most 16 MiB.")
        if stage == "csv":
            with raw:
                stream = io.TextIOWrapper(raw, encoding="utf-8-sig", newline="")
                return _read_rows(csv.reader(stream, strict=True), stage, names)
        with raw, warnings.catch_warnings():
            warnings.simplefilter("ignore")
            return _workbook(raw, stage, names, sheet)
    except AuditError:
        raise
    except Exception:
        hint = "a UTF-8 comma-delimited CSV" if stage == "csv" else "a valid, unencrypted XLSX"
        raise AuditError(f"{stage}: cannot read input. Check file access and re-save as {hint}.") from None
    finally:
        if raw is not None and not raw.closed:
            raw.close()
        elif fd >= 0:
            os.close(fd)

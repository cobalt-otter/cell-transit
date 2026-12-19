"""Exercise the public audit function against synthetic files on disk."""

import csv
import json
import tempfile
import unittest
from datetime import date, datetime
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904

from cell_transit.engine import AuditError, audit


class AuditTests(unittest.TestCase):
    header = ["key", "id", "day", "note"]
    row = ["A", "0012", "2024-02-29", ""]

    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        root = Path(folder.name)
        self.source = root / "secret-source.xlsx"
        self.exchange = root / "secret-exchange.csv"
        self.returned = root / "secret-returned.xlsx"
        self.files([self.row])

    def book(self, path, rows, header=None, second=False, mac=False):
        book = Workbook()
        if mac:
            book.epoch = CALENDAR_MAC_1904
        sheet = book.active
        sheet.append(header or self.header)
        for row in rows:
            sheet.append(row)
        if second:
            book.create_sheet("other")
        book.save(path)
        book.close()

    def csv(self, rows, header=None):
        with self.exchange.open("w", newline="", encoding="utf-8-sig") as stream:
            writer = csv.writer(stream)
            writer.writerow(header or self.header)
            writer.writerows(rows)

    def files(self, rows):
        self.book(self.source, rows)
        self.csv(rows)
        self.book(self.returned, rows)

    def audit(self, **options):
        config = dict(key="key", ids=["id"], dates=["day"], blanks=["note"], widths={})
        config.update(options)
        return audit(self.source, self.exchange, self.returned, **config)

    def codes(self, **options):
        return [(i["stage"], i["code"]) for i in self.audit(**options)["issues"]]

    def test_trailing_styled_blanks_do_not_extend_xlsx_table(self):
        for address in ("G1", "G2", "G3"):
            with self.subTest(address=address):
                book = Workbook()
                book.active.append(self.header)
                book.active.append(self.row)
                book.active[address].number_format = "0.00"
                book.save(self.source)
                book.close()
                self.assertEqual(self.audit()["status"], "pass")

    def test_real_extra_cells_and_internal_header_gaps_still_fail(self):
        for extra in (" ", 0, False, "=1"):
            with self.subTest(extra=extra):
                self.book(self.source, [self.row + [None, extra]])
                with self.assertRaisesRegex(AuditError, "width"):
                    self.audit()
        self.book(self.source, [self.row], self.header + [None, "extra"])
        with self.assertRaisesRegex(AuditError, "headers"):
            self.audit()
        self.book(self.source, [self.row])
        self.csv([self.row + [""]])
        with self.assertRaisesRegex(AuditError, "width"):
            self.audit()

    def test_reordered_columns_rows_dates_and_presence_only(self):
        rows = [[7, "0012", date(2024, 2, 29), "payload"], ["007", "7", "", "  "]]
        self.book(self.source, rows, mac=True)
        self.csv([["\t", "", "7", "007"], ["line\nwith, comma", "2024-02-29", "0012", "7"]],
                 self.header[::-1])
        self.book(self.returned, rows[::-1])
        self.assertEqual(self.audit()["status"], "pass")

    def test_source_numeric_risk_and_storage_change(self):
        self.files([["A", 7000000000000000, "", ""], ["B", 7, "", ""]])
        self.assertEqual(self.codes(widths={"id": 16}), [
            ("source", "long_numeric_id"), ("source", "numeric_id"),
            ("source", "id_width_mismatch"), ("import", "id_became_number"),
            ("import", "id_became_number"),
        ])

    def test_intermediate_corruption_counts_twice_and_redacts(self):
        self.files([["secret-key", "12345678901234567", "2024-02-29", ""]])
        self.csv([["secret-key", "12345678901234560", "29/02/2024", " "]])
        result = self.audit()
        self.assertEqual(result["counts"], {"source": 0, "export": 3, "import": 3})
        self.assertEqual([i["code"] for i in result["issues"]], [
            "long_id_changed", "invalid_date", "blank_state_changed",
            "long_id_changed", "date_changed", "blank_state_changed",
        ])
        for token in ("secret", "123456", "2024"):
            self.assertNotIn(token, json.dumps(result))
        self.assertEqual(self.audit(show_values=True)["issues"][0]["key"], "secret-key")

    def test_key_drift_never_pairs_unrelated_rows(self):
        self.csv([["a", "12", "", ""]])
        self.assertEqual(self.codes(), [
            ("export", "missing_key"), ("export", "added_key"),
            ("import", "missing_key"), ("import", "added_key"),
        ])
        first = self.audit()["issues"][0]
        self.assertEqual((first["source_row"], first["csv_row"], first["returned_row"]), (2, None, 2))

    def test_all_roles_handle_blank_and_whitespace(self):
        self.csv([["A", "", " ", "x"]])
        self.assertEqual([c for _, c in self.codes()], ["blank_state_changed"] * 6)

    def test_zero_loss_and_recovery(self):
        self.csv([["A", "012", self.row[2], ""]])
        self.assertEqual(self.codes(), [("export", "leading_zero_loss"), ("import", "id_changed")])

    def test_invalid_date_and_time_do_not_silently_pass(self):
        self.files([["A", "", "2023-02-29", ""]])
        self.assertEqual(self.codes(), [("source", "invalid_date")])
        self.book(self.source, [["A", "", datetime(2024, 2, 29, 13, 5), ""]])
        self.csv([["A", "", "2024-02-29", ""]])
        self.book(self.returned, [["A", "", datetime(2024, 2, 29, 13, 5), ""]])
        self.assertEqual(self.codes(), [
            ("source", "time_present"), ("export", "date_changed"), ("import", "time_present")
        ])

    def test_date_storage_changes_in_both_directions(self):
        real = [["A", "0012", date(2024, 2, 29), ""]]
        self.book(self.source, real)
        self.assertEqual(self.codes(), [("import", "date_type_changed")])
        self.assertEqual(self.audit()["issues"][0]["before_type"], "date")
        self.book(self.source, [self.row])
        self.book(self.returned, real)
        self.assertEqual(self.codes(), [("import", "date_type_changed")])

    def test_invalid_keys_and_unsafe_cells(self):
        for key in (None, "", " ", True, 1.2, 1000000000000000, date.today(), "=1"):
            with self.subTest(key=key):
                self.book(self.source, [[key, "other", "", ""]])
                with self.assertRaises(AuditError):
                    self.audit()
        for raw in ("=1+1", "#N/A", date(1900, 2, 28)):
            self.book(self.source, [["A", "0012", raw, ""]])
            with self.assertRaises(AuditError):
                self.audit()

    def test_duplicate_keys_and_headers(self):
        self.csv([self.row, self.row])
        with self.assertRaisesRegex(AuditError, "duplicate"):
            self.audit()
        self.csv([self.row], ["key", "id", "day", "day"])
        with self.assertRaisesRegex(AuditError, "headers"):
            self.audit()

    def test_malformed_inputs_do_not_leak(self):
        for payload in (b'key,id,day,note\n"secret', b"secret\xff", b"key,id,day,note\nA,secret"):
            self.exchange.write_bytes(payload)
            with self.assertRaises(AuditError) as caught:
                self.audit()
            self.assertNotIn("secret", str(caught.exception))
        self.source.write_bytes(b"secret")
        with self.assertRaisesRegex(AuditError, "source") as caught:
            self.audit()
        self.assertNotIn("secret", str(caught.exception))

    def replace_xml(self, path, old, new):
        with ZipFile(path) as archive:
            data = {name: archive.read(name) for name in archive.namelist()}
        xml = "xl/worksheets/sheet1.xml"
        self.assertIn(old, data[xml])
        data[xml] = data[xml].replace(old, new)
        with ZipFile(path, "w") as archive:
            for name, content in data.items():
                archive.writestr(name, content)

    def test_numeric_values_come_from_decimal_xml(self):
        for literal, expected in [
            ("8.26491035270146e+17", "826491035270146000"),
            ("826491035270146001.0", "826491035270146001"),
            ("0.10000000000000001", "0.10000000000000001"),
        ]:
            with self.subTest(literal=literal):
                self.files([["A", expected, "", ""]])
                self.book(self.returned, [[], ["A", 123, "", ""]])
                self.replace_xml(self.returned, b"<v>123</v>", f"<v>{literal}</v>".encode())
                issue, = self.audit(show_values=True)["issues"]
                self.assertEqual(issue["after"], expected)
                self.assertEqual(issue["code"], "id_became_number")
                self.assertEqual(issue["returned_row"], 3)

    def test_typed_dates_must_not_lose_an_unparsed_suffix(self):
        self.book(self.source, [["A", "0012", date(2024, 2, 29), ""]])
        for suffix in ("T00:00:00.0009", "T00:00:00+05:00", "junk", "", "T00:00:00.000"):
            with self.subTest(suffix=suffix):
                book = Workbook(iso_dates=True)
                book.active.append(self.header)
                book.active.append(["A", "0012", date(2024, 2, 29), ""])
                book.save(self.returned)
                book.close()
                self.replace_xml(self.returned, b"2024-02-29</v>",
                                 f"2024-02-29{suffix}</v>".encode())
                if suffix in ("", "T00:00:00.000"):
                    self.assertEqual(self.audit()["status"], "pass")
                else:
                    self.assertEqual(self.audit(dates=[])["status"], "pass")
                    with self.assertRaisesRegex(AuditError, "ISO"):
                        self.audit()

    def test_unchecked_timestamps_do_not_hide_id_changes(self):
        rows = [["A", "0012", datetime(2025, 1, 1, 23, 59, 59, 999900), ""]]
        self.book(self.source, rows)
        self.book(self.returned, rows)
        self.csv([["A", "12", "2025-01-02", ""]])
        self.assertEqual(self.codes(dates=[]), [
            ("export", "leading_zero_loss"), ("import", "id_changed")
        ])
        with self.assertRaisesRegex(AuditError, "source row 2 column 3: verify the fractional day"):
            self.audit()

    def test_submillisecond_time_cannot_pass_as_date(self):
        self.book(self.returned, [["A", "0012", date(2024, 2, 29), ""]])
        self.replace_xml(self.returned, b"<v>45351</v>", b"<v>45351.000000001</v>")
        with self.assertRaisesRegex(AuditError, "fractional day"):
            self.audit()

    def test_rejects_extreme_exponents_and_misaligned_cells(self):
        for unsafe in (b"1E+99999999", b"1E-99999999"):
            self.book(self.returned, [["A", 123, "", ""]])
            self.replace_xml(self.returned, b"<v>123</v>", b"<v>" + unsafe + b"</v>")
            with self.assertRaises(AuditError):
                self.audit()
        self.book(self.returned, [self.row])
        self.replace_xml(self.returned, b'r="B2"', b'r="B3"')
        with self.assertRaisesRegex(AuditError, "coordinates"):
            self.audit()

    def test_sheet_selection_and_stale_dimension(self):
        self.book(self.source, [self.row], second=True)
        with self.assertRaises(AuditError):
            self.audit()
        self.assertEqual(self.audit(source_sheet="Sheet")["status"], "pass")
        self.replace_xml(self.returned, b'<dimension ref="A1:D2"', b'<dimension ref="A1"')
        self.assertEqual(self.audit(source_sheet="Sheet")["status"], "pass")

    def test_bounded_samples_include_all_stages(self):
        rows = [[str(n), 9, "", ""] for n in range(401)]
        self.files(rows)
        self.csv([[str(n), "007", "", ""] for n in range(401)])
        result = self.audit()
        self.assertEqual(result["issue_count"], 1203)
        self.assertEqual(len(result["issues"]), 200)
        self.assertEqual({i["stage"] for i in result["issues"]}, {"source", "export", "import"})
        self.assertEqual(result, self.audit())

    def test_empty_and_invalid_configuration(self):
        self.files([])
        with self.assertRaises(AuditError):
            self.audit()
        for options in ({"key": "id"}, {"widths": {"day": 4}}, {"widths": {"id": 0}}):
            with self.assertRaisesRegex(AuditError, "configuration"):
                self.audit(**options)

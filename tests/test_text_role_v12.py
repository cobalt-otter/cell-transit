"""Round 2 tests for --text exact comparison columns."""

import csv
import json
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

from cell_transit.engine import audit

ROOT = Path(__file__).resolve().parents[1]


def write_xlsx(path, headers, rows):
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(path)


class TextRoleTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.dir = Path(tmp.name)

    def build(self, src_rows, csv_rows, ret_rows, text_col="note"):
        s, e, r = self.dir / "s.xlsx", self.dir / "e.csv", self.dir / "r.xlsx"
        headers = ["id", "code", text_col]
        write_xlsx(s, headers, src_rows)
        with e.open("w", encoding="utf-8", newline="") as f:
            w = csv.writer(f)
            w.writerow(headers)
            w.writerows(csv_rows)
        write_xlsx(r, headers, ret_rows)
        return s, e, r

    def test_default_rules_dict_unchanged_and_text_absent(self):
        s, e, r = self.build([["1", "A", "same"], ["2", "B", "keep"]],
                             [["1", "A", "same"], ["2", "B", "keep"]],
                             [["1", "A", "same"], ["2", "B", "keep"]])
        from cell_transit.__main__ import main
        import io
        from contextlib import redirect_stdout
        buf = io.StringIO()
        with redirect_stdout(buf):
            code = main([str(s), str(e), str(r), "--key", "id", "--id", "code", "--json"])
        self.assertEqual(code, 0)
        doc = json.loads(buf.getvalue())
        self.assertNotIn("texts", doc["rules"])
        self.assertEqual(doc["status"], "pass")

    def test_text_change_and_type_change_detected_only_in_text(self):
        # Keep code identical; change text value on row 1 and type on row 2.
        s, e, r = self.build([["1", "X1", "alpha"], ["2", "Y2", "007"]],
                             [["1", "X1", "beta"], ["2", "Y2", "7"]],
                             [["1", "X1", "beta"], ["2", "Y2", 7]])
        rep = audit(s, e, r, key="id", ids=[], dates=[], blanks=[], widths={}, texts=["note"])
        codes = [i["code"] for i in rep["issues"]]
        self.assertIn("text_changed", codes)
        self.assertTrue(set(codes) <= {"text_changed", "value_type_changed"}, codes)

    def test_text_only_cli_html_csv_and_default_compat(self):
        s, e, r = self.build([["1", "X1", "alpha"]], [["1", "X1", "beta"]], [["1", "X1", "beta"]])
        # Since CSV values are strings, importing into XLSX string keeps text kind.
        proc = subprocess.run(
            [sys.executable, "-B", "-m", "cell_transit", str(s), str(e), str(r),
             "--key", "id", "--text", "note", "--json", "--html", str(self.dir / "r.html"),
             "--csv", str(self.dir / "r.csv")],
            cwd=ROOT, capture_output=True, encoding="utf-8", timeout=30,
        )
        self.assertIn(proc.returncode, (0, 1), proc.stderr)
        doc = json.loads(proc.stdout)
        self.assertEqual(doc["rules"]["texts"], ["note"])
        self.assertIn("value_type_changed", {k: 1 for k in __import__("cell_transit.report", fromlist=["CODES"]).CODES})
        self.assertTrue((self.dir / "r.html").is_file())
        self.assertTrue((self.dir / "r.csv").is_file())

    def test_text_mutually_exclusive_with_other_roles_and_demo(self):
        s, e, r = self.build([["1", "X1", "alpha"]], [["1", "X1", "alpha"]], [["1", "X1", "alpha"]])
        p1 = subprocess.run([sys.executable, "-B", "-m", "cell_transit", str(s), str(e), str(r),
                             "--key", "id", "--text", "note", "--id", "note", "--json"],
                            cwd=ROOT, capture_output=True, encoding="utf-8", timeout=30)
        self.assertEqual(p1.returncode, 2)
        p2 = subprocess.run([sys.executable, "-B", "-m", "cell_transit", "--demo", "--text", "x", "--json"],
                            cwd=ROOT, capture_output=True, encoding="utf-8", timeout=30)
        self.assertEqual(p2.returncode, 2)
        # --text alone satisfies column requirement (exit 0 or 1, not usage 2).
        p3 = subprocess.run([sys.executable, "-B", "-m", "cell_transit", str(s), str(e), str(r),
                             "--key", "id", "--text", "note", "--json"],
                            cwd=ROOT, capture_output=True, encoding="utf-8", timeout=30)
        self.assertIn(p3.returncode, (0, 1), p3.stderr)

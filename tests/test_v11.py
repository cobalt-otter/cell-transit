"""Tests for counts_by_code, sample CSV export and safe input handles."""

import contextlib
import csv
import io
import json
import os
from pathlib import Path
import tempfile
import unittest

from cell_transit.__main__ import VERSION, main
from cell_transit.inputs import AuditError, read_table

ROOT = Path(__file__).resolve().parents[1]


class V11Tests(unittest.TestCase):
    def invoke(self, *args):
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = main(list(args))
        return code, out.getvalue(), err.getvalue()

    def test_demo_csv_sample_defaults_and_counts_by_code(self):
        with tempfile.TemporaryDirectory() as tmp:
            csv_path = Path(tmp) / "sample.csv"
            code, out, _ = self.invoke("--demo", "--json", "--csv", str(csv_path))
            self.assertEqual(code, 1)
            report = json.loads(out)
            self.assertEqual(VERSION, "1.1.0")
            self.assertEqual(sum(report["counts_by_code"].values()), report["issue_count"])
            self.assertEqual(report["sample_limit"], 200)
            self.assertFalse(report["samples_truncated"])
            with csv_path.open(encoding="utf-8-sig", newline="") as stream:
                rows = list(csv.reader(stream))
            self.assertEqual(len(rows), len(report["issues"]) + 1)
            self.assertNotIn("key", rows[0])
            self.assertIn("code", rows[0])

            private_csv = Path(tmp) / "private.csv"
            code2, _, _ = self.invoke("--demo", "--csv", str(private_csv), "--show-values")
            self.assertEqual(code2, 1)
            with private_csv.open(encoding="utf-8-sig", newline="") as stream:
                header = next(csv.reader(stream))
            self.assertIn("key", header)
            self.assertIn("before", header)

            before_text = csv_path.read_bytes()
            code3, _, err3 = self.invoke("--demo", "--csv", str(csv_path))
            self.assertEqual(code3, 2)
            self.assertIn("CSV already exists", err3)
            self.assertEqual(csv_path.read_bytes(), before_text)

    def test_csv_formula_injection_guard(self):
        from cell_transit.__main__ import _csv_safe

        for bad in ("=1+1", "  @cmd", "\t-sum", "-2"):
            self.assertTrue(_csv_safe(bad).startswith("'"))
        self.assertEqual(_csv_safe("normal=1"), "normal=1")

    def test_input_symlink_rejected(self):
        if os.name != "posix":
            self.skipTest("POSIX symlink test")
        with tempfile.TemporaryDirectory() as tmp:
            csv_file = Path(tmp) / "data.csv"
            csv_file.write_text("k,v\nA,1\n", encoding="utf-8")
            link = Path(tmp) / "link.csv"
            link.symlink_to(csv_file)
            with self.assertRaises(AuditError):
                read_table(link, "csv", ["k", "v"])


if __name__ == "__main__":
    unittest.main()

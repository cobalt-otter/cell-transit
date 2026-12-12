"""Run the same entry points a user invokes, in paths with non-ASCII text and spaces."""
import csv
import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
CHECKS = ["--key", "ticket", "--id", "student", "--width", "student=5",
          "--id", "badge", "--date", "day", "--blank", "note"]


def command(*args):
    return subprocess.run(
        [sys.executable, *args], cwd=ROOT, capture_output=True, timeout=30, check=False
    )


class PublicCLI(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        work = tempfile.TemporaryDirectory()
        cls.addClassCleanup(work.cleanup)
        cls.demo = Path(work.name) / "private 合成数据"
        result = command("examples/make_demo.py", cls.demo)
        if result.returncode:
            raise AssertionError(result.stderr)

    def invoke(self, *extra, source="source.xlsx", csv_name="changed.csv",
               returned="changed.xlsx", rules=CHECKS, expected=1):
        p = command("-m", "cell_transit", self.demo / source, self.demo / csv_name,
                    self.demo / returned, *rules, *extra)
        self.assertEqual(p.returncode, expected, (p.stdout, p.stderr))
        self.assertNotIn(b"Traceback", p.stderr)
        return p

    def test_reordering_is_a_pass(self):
        p = self.invoke("--json", csv_name="clean.csv", returned="clean.xlsx", expected=0)
        self.assertEqual(json.loads(p.stdout)["status"], "pass")
        self.assertFalse(p.stderr)

    def test_scope_excludes_unrequested_changes(self):
        # The student ID changes only outside these checks.
        p = self.invoke("--json", source="numeric-source.xlsx", csv_name="clean.csv",
                        returned="clean.xlsx", rules=["--key", "ticket", "--date", "day"], expected=0)
        self.assertEqual(json.loads(p.stdout)["issue_count"], 0)

    def test_redacted_reports_are_repeatable_and_leave_input_untouched(self):
        def evidence():
            return {f.name: hashlib.sha256(f.read_bytes()).hexdigest()
                    for f in self.demo.iterdir() if f.suffix in {".xlsx", ".csv"}}

        original = evidence()
        a, b = (self.demo / name for name in ("report-a.html", "report-b.html"))
        first = self.invoke("--json", "--html", a)
        second = self.invoke("--json", "--html", b)
        self.assertEqual(first.stdout, second.stdout)
        self.assertEqual(a.read_bytes(), b.read_bytes())
        if os.name == "posix":
            self.assertEqual(a.stat().st_mode & 0o077, 0)
        report = json.loads(first.stdout)
        self.assertEqual(report["counts"], {"source": 0, "export": 2, "import": 2})
        self.assertEqual([i["code"] for i in report["issues"]], [
            "leading_zero_loss", "blank_state_changed", "long_id_changed", "date_changed",
        ])
        for i in report["issues"]:
            self.assertEqual([i["source_row"], i["csv_row"], i["returned_row"]], [2, 3, 2])
        text = self.invoke().stdout
        for output in (first.stdout, first.stderr, a.read_bytes(), text):
            for secret in (b"r-A", b"00127", b"826491", b"2026-03-04", b"private ", b"changed.csv"):
                self.assertNotIn(secret, output)
        self.assertIn(b"2 / 3 / 2", text)
        self.assertEqual(original, evidence())

    def test_opt_in_preserves_exact_workbook_decimal(self):
        p = self.invoke("--show-values", "--json")
        issue = json.loads(p.stdout)["issues"][2]
        self.assertEqual((issue["key"], issue["before"], issue["after"]),
                         ("r-A", "826491035270146213", "826491035270146000"))

    def test_existing_risk_is_visible_even_when_a_style_pads_the_id(self):
        p = self.invoke("--json", source="numeric-source.xlsx", csv_name="clean.csv",
                        returned="clean.xlsx")
        self.assertEqual(json.loads(p.stdout)["counts"], {"source": 2, "export": 1, "import": 0})

    def test_duplicate_key_stops_report(self):
        output = self.demo / "invalid.html"
        p = self.invoke("--html", output, "--json", csv_name="duplicate.csv", expected=2)
        self.assertFalse(output.exists())
        self.assertIn("duplicate", json.loads(p.stdout)["error"])
        self.assertNotIn(b"r-A", p.stdout + p.stderr)

    def test_bad_options_and_output_collisions(self):
        for options in (["--width", "student=6"], ["--width", "unknown=5"],
                        ["--width", "badge=-1"], ["--html", self.demo / "source.xlsx"]):
            self.invoke(*options, expected=2)
        path = self.demo / "preserve.html"
        path.write_bytes(b"existing file")
        p = self.invoke("--html", path, expected=2)
        self.assertEqual(path.read_bytes(), b"existing file")
        self.assertNotIn(b"private ", p.stderr)
        if os.name == "posix":
            link = self.demo / "alias.html"
            link.symlink_to(path)
            self.invoke("--html", link, expected=2)
            self.assertEqual(path.read_bytes(), b"existing file")

    def test_output_escapes_data_and_reports_csv_record_not_line(self):
        header = ["票", "<b>ID</b>"]
        key = 'K</td><script>alert(1)</script>'
        book = Workbook()
        for row in [header, ["1", "line\nbreak"], [key, "abc"]]:
            book.active.append(row)
        book.save(self.demo / "escape.xlsx")
        book.close()
        with (self.demo / "escape.csv").open("w", encoding="utf-8", newline="") as handle:
            csv.writer(handle).writerows([header, ["1", "line\nbreak"],
                                         [key, "\x1b[31m</td><img src=x>"]])
        dest = self.demo / "safe.html"
        p = self.invoke("--show-values", "--html", dest, source="escape.xlsx",
                        returned="escape.xlsx", csv_name="escape.csv",
                        rules=["--key", "票", "--id", header[1]])
        self.assertNotIn(b"\x1b", p.stdout)
        self.assertIn(b"3 / 3 / 3", p.stdout)
        page = dest.read_text(encoding="utf-8")
        self.assertIn("default-src 'none'", page)
        self.assertIn("&lt;script&gt;", page)
        self.assertIn("&lt;b&gt;ID&lt;/b&gt;", page)
        for tag in ("<script", "<img", "<b>ID"):
            self.assertNotIn(tag, page)

    def test_unreadable_or_oversized_input_is_safe(self):
        location = self.demo / "broken.xlsx"
        location.write_bytes(b"private value")
        for which in ("absent.xlsx", "broken.xlsx"):
            p = self.invoke("--json", source=which, expected=2)
            self.assertEqual(json.loads(p.stdout)["status"], "invalid")
            self.assertNotIn(b"private", p.stdout + p.stderr)
        with location.open("wb") as f:
            f.truncate(16 * 1024**2 + 1)
        p = self.invoke(source="broken.xlsx", expected=2)
        self.assertIn(b"16 MiB", p.stderr)
        with ZipFile(location, "w") as archive:
            for n in range(2001):
                archive.writestr(str(n), "")
        p = self.invoke(source="broken.xlsx", expected=2)
        self.assertIn(b"2,000 members", p.stderr)

    def test_generator_refuses_existing_folder(self):
        p = command("examples/make_demo.py", self.demo)
        self.assertEqual(p.returncode, 2)
        self.assertIn(b"already exists", p.stderr)

"""Exercise the public CLI in a clean folder, including its temporary files."""
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


class FirstRun(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.work = Path(folder.name)
        self.env = dict(os.environ, PYTHONPATH=str(ROOT), PYTHONDONTWRITEBYTECODE="1",
                        TMPDIR=folder.name, TEMP=folder.name, TMP=folder.name)

    def cli(self, *args, expected=0, no_site=False):
        command = [sys.executable]
        if no_site:
            command.append("-S")
        result = subprocess.run([*command, "-m", "cell_transit", *args], cwd=self.work,
                                env=self.env, capture_output=True, timeout=30)
        self.assertEqual(result.returncode, expected, (result.stdout, result.stderr))
        self.assertNotIn(b"Traceback", result.stderr)
        return result

    def test_empty_invocation_teaches_both_workflows_without_dependencies(self):
        result = self.cli(no_site=True)
        self.assertFalse(result.stderr)
        self.assertEqual(result.stdout, self.cli("--help", no_site=True).stdout)
        self.assertIn(b"python -m cell_transit --demo --html", result.stdout)
        self.assertIn(b"--key ticket --id student", result.stdout)
        self.assertIn(b"exit 1", result.stdout)

    def test_demo_reviews_real_fixtures_without_touching_existing_files(self):
        demo = self.work / "demo"
        demo.mkdir()
        existing = demo / "changed.csv"
        existing.write_bytes(b"keep me")
        result = self.cli("--demo", expected=1)
        self.assertFalse(result.stderr)
        self.assertIn(b"REVIEW", result.stdout)
        self.assertIn(b"exit 1", result.stdout)
        self.assertIn(b"leading_zero_loss", result.stdout)
        self.assertNotIn(b"00127", result.stdout)
        self.assertEqual(existing.read_bytes(), b"keep me")
        self.assertEqual(list(self.work.rglob("*")), [demo, existing])

    def test_demo_matches_manual_audit_and_respects_output_flags(self):
        subprocess.run([sys.executable, ROOT / "examples" / "make_demo.py"],
                       cwd=self.work, env=self.env, capture_output=True, check=True, timeout=30)
        explicit = self.cli("demo/source.xlsx", "--key", "ticket", "demo/changed.csv",
                            "demo/changed.xlsx", "--id", "student", "--width", "student=5",
                            "--id", "badge", "--date", "day", "--blank", "note",
                            "--json", "--show-values", expected=1)
        report = self.work / "复核 1.html"
        result = self.cli("--json", "--demo", "--html", report, "--show-values", expected=1)
        self.assertFalse(result.stderr)
        self.assertEqual(result.stdout, explicit.stdout)
        self.assertEqual(json.loads(result.stdout)["counts"], {"source": 0, "export": 2, "import": 2})
        contents = report.read_bytes()
        self.assertIn(b"00127", contents)
        retry = self.cli("--demo", "--json", "--html", report, expected=2)
        self.assertEqual(json.loads(retry.stdout)["status"], "invalid")
        self.assertEqual(report.read_bytes(), contents)

    def test_demo_rejects_mixed_inputs_before_writing(self):
        for mixed in (["one.xlsx"], ["--key", "ticket"], ["--date", "day"],
                      ["--source-sheet", "Roster"], ["--width", "student=3"]):
            with self.subTest(mixed=mixed):
                result = self.cli("--demo", *mixed, "--html", "out.html", "--json", expected=2)
                self.assertFalse(result.stderr)
                self.assertIn("--demo", json.loads(result.stdout)["error"])
                self.assertFalse(list(self.work.iterdir()))

    def test_invalid_options_emit_one_redacted_json_error(self):
        files = ["private.xlsx", "private.csv", "private-returned.xlsx"]
        checks = ["--key", "ticket", "--id", "student"]
        for args, hint in [
            (files[:1], "XLSX"),
            (files, "--key"),
            (files + checks[:2], "--id"),
            (files + checks + ["--width", "student=0"], "--width"),
            (files + checks + ["--html", "private.csv"], ".html"),
            (files + checks + ["--blank"], "--blank"),
            (files + checks + ["--show-values=private"], "--show-values"),
            (files + checks + ["--unexpected", "private"], "--help"),
        ]:
            with self.subTest(hint=hint):
                result = self.cli(*args, "--json", expected=2)
                self.assertFalse(result.stderr)
                self.assertNotIn(b"private", result.stdout)
                payload = json.loads(result.stdout)
                self.assertEqual(payload["status"], "invalid")
                self.assertIn(hint, payload["error"])

    def test_text_error_guides_without_echoing_extra_path(self):
        result = self.cli("a.xlsx", "b.csv", "c.xlsx", "--key", "ticket", "--id", "student",
                          "private.xlsx", expected=2)
        self.assertFalse(result.stdout)
        self.assertNotIn(b"private.xlsx", result.stderr)
        self.assertIn(b"--help", result.stderr)

    def test_missing_dependencies_have_actionable_json_error(self):
        result = self.cli("--demo", "--json", expected=2, no_site=True)
        self.assertFalse(result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(payload["status"], "invalid")
        self.assertIn("pip install -r requirements.txt", payload["error"])

"""P68 hardening tests: fail-closed local path validation for --policy and --list-sheets,
plus CLI bounds validation for --preview-rows and --port."""
import io
import json
import tempfile
import unittest
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path

import format_convert as fc


class TestP68CliAndPathHardening(unittest.TestCase):
    def test_load_policy_rejects_unc_reserved_ads_nul_and_directory(self):
        bad_paths = [
            r"\\server\share\policy.json",
            "//server/share/policy.json",
            "C:policy.json",
            "CON.json",
            "policy.json:secret",
            "bad\x00policy.json",
        ]
        for raw in bad_paths:
            with (
                self.subTest(path=raw),
                fc._capture_context(capture_errors=True),
                self.assertRaises(fc.ConversionError),
            ):
                fc.load_policy(raw)

        with (
            tempfile.TemporaryDirectory() as td,
            fc._capture_context(capture_errors=True),
            self.assertRaises(fc.ConversionError) as ctx,
        ):
            fc.load_policy(td)
        self.assertIn("Verzeichnis", str(ctx.exception))

    def test_list_sheets_rejects_unsafe_local_paths_fail_closed(self):
        bad_paths = [
            r"\\server\share\book.xlsx",
            "//server/share/book.xlsx",
            "C:book.xlsx",
            "CON.xlsx",
            "book.xlsx:ads",
            "bad\x00book.xlsx",
        ]
        for raw in bad_paths:
            with self.subTest(path=raw):
                stderr = io.StringIO()
                with redirect_stderr(stderr), self.assertRaises(SystemExit) as ctx:
                    fc.main([raw, "--list-sheets"])
                self.assertEqual(ctx.exception.code, 2)
                self.assertIn("FEHLER:", stderr.getvalue())

    def test_inspect_rejects_negative_preview_rows_and_allows_zero(self):
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "sample.csv"
            src.write_text("a,b\n1,2\n3,4\n", encoding="utf-8")

            stderr = io.StringIO()
            with redirect_stderr(stderr), self.assertRaises(SystemExit) as ctx:
                fc.main([str(src), "--inspect", "--preview-rows", "-1"])
            self.assertEqual(ctx.exception.code, 2)
            self.assertIn("--preview-rows", stderr.getvalue())

            stdout = io.StringIO()
            with redirect_stdout(stdout):
                rc = fc.main([str(src), "--inspect", "--preview-rows", "0", "--json"])
            self.assertEqual(rc, 0)
            payload = json.loads(stdout.getvalue())
            self.assertTrue(payload["can_convert"])
            self.assertEqual(payload["preview"]["rows"], [])

    def test_ui_rejects_out_of_range_port_before_binding(self):
        for bad_port in ("0", "-1", "65536", "99999"):
            with self.subTest(port=bad_port):
                stderr = io.StringIO()
                with redirect_stderr(stderr), self.assertRaises(SystemExit) as ctx:
                    fc.main(["--ui", "--port", bad_port])
                self.assertEqual(ctx.exception.code, 2)
                self.assertIn("--port", stderr.getvalue())


if __name__ == "__main__":
    unittest.main()

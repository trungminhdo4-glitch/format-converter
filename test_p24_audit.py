"""Phase 24 roundtrip-audit review: outcome vs status/exit rules, positional column
mapping (renamed, duplicate, reordered columns), numerically equal values, and
duplicate JSON keys that the reader used to drop silently."""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import format_convert
import format_convert_audit as fa

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"


def run(*args):
    return subprocess.run([sys.executable, str(CONV), *args], capture_output=True, timeout=120, check=False)


def outcomes(report):
    return {(f["column"], f["category"]): f["outcome"] for f in report["findings"]}


class _Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()


class StatusAndExitRuleTests(_Base):
    """The outcome is additive: status and exit code keep the category-based rules."""

    def test_expected_only_findings_keep_status_findings_and_exit_1(self):
        src = self.d / "s.json"
        src.write_text('[{"n":42}]', encoding="utf-8")
        dst = self.d / "d.csv"
        dst.write_text("n\n42\n", encoding="utf-8")
        p = run(str(src), str(dst), "--audit", "--json")
        report = json.loads(p.stdout.decode("utf-8"))
        self.assertEqual(report["summary"]["by_outcome"]["unexpected_loss"], 0)
        self.assertEqual(report["status"], "findings")
        self.assertEqual(p.returncode, 1)

    def test_conversion_with_audit_exits_0_even_with_loss_findings(self):
        # -o ... --audit reports; the exit code belongs to the conversion (old rule).
        src = self.d / "s.csv"
        src.write_text("a\n1\n", encoding="utf-8")
        p = run(str(src), "-o", str(self.d / "o.json"), "--audit", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)

    def test_multi_input_audit_skip_reports_not_checkable_like_single_skip(self):
        a = self.d / "a.png"
        b = self.d / "b.png"
        from PIL import Image

        for path in (a, b):
            Image.new("RGB", (4, 4), "white").save(path)
        p = run(str(a), str(b), "-o", str(self.d / "x.pdf"), "--audit", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        audit = json.loads(p.stdout.decode("utf-8"))["audit"]
        self.assertEqual(audit["status"], "skipped")
        self.assertEqual(
            audit["summary"]["by_outcome"],
            {"unexpected_loss": 0, "expected_conversion": 0, "intended_change": 0, "not_checkable": 1},
        )
        self.assertEqual(set(audit["summary"]["by_category"]), set(fa._CATEGORIES))


class ColumnMappingTests(unittest.TestCase):
    """Columns are matched by position, not by name (documented limitation)."""

    def test_renamed_column_is_header_drift_only(self):
        r = fa.audit_tables(["a", "b"], [["1", "2"]], ["a", "B"], [["1", "2"]])
        self.assertEqual(r["summary"]["by_category"]["structure_drift"], 1)
        self.assertEqual(r["summary"]["by_category"]["value_mismatch"], 0)
        self.assertEqual(r["summary"]["by_outcome"]["unexpected_loss"], 1)

    def test_reordered_columns_show_drift_plus_value_mismatch_per_cell(self):
        r = fa.audit_tables(["a", "b"], [["1", "x"]], ["b", "a"], [["x", "1"]])
        self.assertEqual(r["summary"]["by_category"]["structure_drift"], 1)
        self.assertEqual(r["summary"]["by_category"]["value_mismatch"], 2)

    def test_duplicate_column_names_are_compared_by_position(self):
        r = fa.audit_tables(["a", "a"], [["1", "2"]], ["a", "a"], [["1", "3"]])
        self.assertEqual([(f["row"], f["column"]) for f in r["findings"]], [(1, "a")])
        self.assertEqual(r["findings"][0]["source_value"], "2")


class NumericEquivalenceTests(unittest.TestCase):
    def test_numeric_type_change_with_equal_value_is_expected(self):
        for s, d in ((42, "42"), (1.5, "1.5"), (1, 1.0), ("7", 7)):
            with self.subTest(src=s, dst=d):
                r = fa.audit_tables(["v"], [[s]], ["v"], [[d]])
                self.assertEqual(r["summary"]["by_outcome"]["expected_conversion"], 1)
                self.assertEqual(r["summary"]["by_outcome"]["unexpected_loss"], 0)

    def test_rewritten_text_of_a_numeric_looking_string_is_loss(self):
        # Both cells are text; the converter keeps cell text unchanged, so a
        # different spelling of an equal number is a changed value
        # ("1.10" -> "1.1" loses a version number).
        for s, d in (("1.10", "1.1"), ("1.0", "1.00"), ("+5", "5"), ("1e3", "1000")):
            with self.subTest(src=s, dst=d):
                r = fa.audit_tables(["v"], [[s]], ["v"], [[d]])
                self.assertEqual(r["summary"]["by_outcome"]["unexpected_loss"], 1)
                self.assertEqual(r["summary"]["by_outcome"]["expected_conversion"], 0)

    def test_float_rounding_is_loss(self):
        r = fa.audit_tables(["v"], [[9007199254740993]], ["v"], [[9007199254740992.0]])
        self.assertEqual(r["findings"][0]["category"], "precision_loss")
        self.assertEqual(r["findings"][0]["outcome"], "unexpected_loss")


class DuplicateJsonKeyTests(_Base):
    def test_duplicate_key_in_json_object_is_refused(self):
        for suffix, text in ((".json", '[{"a":1,"a":2}]'), (".jsonl", '{"a":1,"a":2}\n')):
            with self.subTest(suffix=suffix):
                src = self.d / f"dup{suffix}"
                src.write_text(text, encoding="utf-8")
                out = self.d / f"dup{suffix}.csv"
                p = run(str(src), "-o", str(out))
                self.assertEqual(p.returncode, 2, p.stdout)
                self.assertIn("doppelt", p.stderr.decode("utf-8"))
                self.assertFalse(out.exists())

    def test_audit_refuses_source_with_duplicate_keys(self):
        src = self.d / "dup.json"
        src.write_text('{"a":1,"a":2}', encoding="utf-8")
        dst = self.d / "d.csv"
        dst.write_text("a\n2\n", encoding="utf-8")
        with self.assertRaises(format_convert.ConversionError):
            fa.audit_tabular(src, dst, capture_errors=True)


if __name__ == "__main__":
    unittest.main()

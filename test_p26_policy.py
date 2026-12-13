"""Phase 26 (strand E): opt-in policy for precision loss and expected transformations.

--policy FILE.json is optional. Without it nothing changes: precision loss stays a
warning with exit 0, and a standalone audit with only expected_conversion findings
still exits 1 (DefaultUnchanged; green before and after the feature).

Policy v1:
  {"format_convert_policy": 1,
   "refuse_diagnostics": ["xlsx_precision_loss", ...],   # tighten: warning -> exit 2, no output
   "audit_accept_outcomes": ["expected_conversion"]}      # loosen: only this outcome may be accepted
Unknown keys, codes or outcomes, and accepting unexpected_loss, are refused (exit 2).
"""
import hashlib
import json
import re
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"
LOSSY_JSON = '[{"id": "A", "betrag": 0.30000000000000004}]'


class _Tmp(unittest.TestCase):
    tmp: tempfile.TemporaryDirectory[str]
    d: Path

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def write(self, name: str, text: str) -> Path:
        path = self.d / name
        path.write_text(text, encoding="utf-8")
        return path

    def policy(self, obj) -> Path:
        return self.write("policy.json", obj if isinstance(obj, str) else json.dumps(obj))

    def cli(self, *args):
        return subprocess.run(
            [sys.executable, str(CONV), *map(str, args)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=False,
        )

    def expected_only_pair(self):
        # number -> CSV string: same value in the target's representation (expected_conversion)
        return self.write("src.json", '[{"a": 1}]'), self.write("dst.csv", "a\n1\n")

    def lossy_pair(self):
        # text "1.10" rewritten as "1.1": unexpected_loss
        return self.write("src.csv", "a\n1.10\n"), self.write("dst.csv", "a\n1.1\n")


class DefaultUnchanged(_Tmp):
    """Controls: pass on the base commit and after the feature."""

    def test_precision_loss_is_a_warning_with_exit_0(self):
        src = self.write("in.json", LOSSY_JSON)
        out = self.d / "out.xlsx"
        res = self.cli(src, "-o", out, "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        report = json.loads(res.stdout)
        self.assertIn("xlsx_precision_loss", [d["code"] for d in report["diagnostics"]])
        self.assertNotIn("policy", report)
        self.assertTrue(out.exists())

    def test_expected_conversion_only_audit_still_exits_1(self):
        src, dst = self.expected_only_pair()
        res = self.cli(src, dst, "--audit", "--json")
        self.assertEqual(res.returncode, 1, res.stderr)
        report = json.loads(res.stdout)
        self.assertEqual(report["status"], "findings")
        by_outcome = report["summary"]["by_outcome"]
        self.assertEqual(by_outcome.get("unexpected_loss", 0), 0)
        self.assertGreater(by_outcome.get("expected_conversion", 0), 0)
        self.assertNotIn("policy", report)


class RefuseDiagnostics(_Tmp):
    def test_refused_precision_loss_exits_2_without_output(self):
        src = self.write("in.json", LOSSY_JSON)
        out = self.d / "out.xlsx"
        pol = self.policy({"format_convert_policy": 1, "refuse_diagnostics": ["xlsx_precision_loss"]})
        res = self.cli(src, "-o", out, "--policy", pol)
        self.assertEqual(res.returncode, 2)
        self.assertIn("Policy", res.stderr)
        self.assertIn("xlsx_precision_loss", res.stderr)
        self.assertFalse(out.exists())
        self.assertEqual(sorted(p.name for p in self.d.iterdir()), ["in.json", "policy.json"])

    def test_refusal_leaves_an_existing_target_untouched(self):
        src = self.write("in.json", LOSSY_JSON)
        out = self.write("out.xlsx", "alt")
        pol = self.policy({"format_convert_policy": 1, "refuse_diagnostics": ["xlsx_precision_loss"]})
        res = self.cli(src, "-o", out, "--overwrite", "--policy", pol)
        self.assertEqual(res.returncode, 2)
        self.assertIn("xlsx_precision_loss", res.stderr)  # refused by the policy, not by argparse
        self.assertEqual(out.read_text(encoding="utf-8"), "alt")

    def test_policy_not_triggered_converts_and_is_recorded(self):
        src = self.write("in.json", '[{"id": "A", "betrag": 0.5}]')
        out = self.d / "out.xlsx"
        pol = self.policy({"format_convert_policy": 1, "refuse_diagnostics": ["xlsx_precision_loss"]})
        res = self.cli(src, "-o", out, "--policy", pol, "--json")
        self.assertEqual(res.returncode, 0, res.stderr)
        report = json.loads(res.stdout)
        self.assertEqual(report["policy"]["sha256"], hashlib.sha256(pol.read_bytes()).hexdigest())
        self.assertEqual(report["policy"]["refuse_diagnostics"], ["xlsx_precision_loss"])
        self.assertTrue(out.exists())


class AuditAcceptOutcomes(_Tmp):
    def accept(self):
        return self.policy({"format_convert_policy": 1, "audit_accept_outcomes": ["expected_conversion"]})

    def test_expected_only_audit_exits_0_and_keeps_findings_visible(self):
        src, dst = self.expected_only_pair()
        res = self.cli(src, dst, "--audit", "--json", "--policy", self.accept())
        self.assertEqual(res.returncode, 0, res.stderr)
        report = json.loads(res.stdout)
        self.assertEqual(report["status"], "accepted_by_policy")
        self.assertGreater(report["summary"]["total_findings"], 0)
        self.assertEqual(report["policy"]["accepted_findings"], report["summary"]["total_findings"])

    def test_unexpected_loss_still_exits_1(self):
        src, dst = self.lossy_pair()
        res = self.cli(src, dst, "--audit", "--json", "--policy", self.accept())
        self.assertEqual(res.returncode, 1, res.stderr)
        self.assertEqual(json.loads(res.stdout)["status"], "findings")

    def test_human_output_names_the_policy(self):
        src, dst = self.expected_only_pair()
        res = self.cli(src, dst, "--audit", "--policy", self.accept())
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertIn("Policy", res.stdout)

    def test_with_output_the_exit_code_stays_the_conversions(self):
        src = self.write("in.json", '[{"a": 1}]')
        out = self.d / "out.csv"
        res = self.cli(src, "-o", out, "--audit", "--json", "--policy", self.accept())
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertEqual(json.loads(res.stdout)["audit"]["status"], "accepted_by_policy")


class InvalidPolicies(_Tmp):
    def assert_refused(self, obj, needle: str):
        src, dst = self.expected_only_pair()
        res = self.cli(src, dst, "--audit", "--policy", self.policy(obj))
        self.assertEqual(res.returncode, 2, res.stdout + res.stderr)
        self.assertIn("Policy", res.stderr)
        self.assertIn(needle, res.stderr)

    def test_unknown_key(self):
        self.assert_refused({"format_convert_policy": 1, "allow": ["x"]}, "allow")

    def test_unknown_diagnostic_code(self):
        self.assert_refused({"format_convert_policy": 1, "refuse_diagnostics": ["xlsx_precison_loss"]}, "xlsx_precison_loss")

    def test_accepting_unexpected_loss_is_never_allowed(self):
        self.assert_refused({"format_convert_policy": 1, "audit_accept_outcomes": ["unexpected_loss"]}, "unexpected_loss")

    def test_wrong_version(self):
        self.assert_refused({"format_convert_policy": 2}, "format_convert_policy")

    def test_not_json(self):
        self.assert_refused("{kaputt", "JSON")

    def test_list_expected(self):
        self.assert_refused({"format_convert_policy": 1, "refuse_diagnostics": "xlsx_precision_loss"}, "Liste")

    def test_missing_file(self):
        src, dst = self.expected_only_pair()
        res = self.cli(src, dst, "--audit", "--policy", self.d / "fehlt.json")
        self.assertEqual(res.returncode, 2)
        self.assertIn("Policy", res.stderr)

    def test_batch_is_not_supported(self):
        src = self.write("in.json", '[{"a": 1}]')
        pol = self.policy({"format_convert_policy": 1})
        res = self.cli(src, "--batch", "--to", ".csv", "--output-dir", self.d, "--policy", pol)
        self.assertEqual(res.returncode, 2)
        self.assertIn("--policy gilt nur", res.stderr)  # own message, not argparse's
        self.assertFalse((self.d / "in.csv").exists())


class KnownCodesInSync(unittest.TestCase):
    def test_policy_knows_exactly_the_emitted_diagnostic_codes(self):
        import format_convert as fc

        emitted = set()
        for file in ROOT.glob("format_convert*.py"):
            emitted |= set(re.findall(r'_emit_diagnostic\(\s*"([a-z0-9_]+)"', file.read_text(encoding="utf-8")))
        self.assertEqual(set(fc.POLICY_DIAGNOSTIC_CODES), emitted)


if __name__ == "__main__":
    unittest.main()

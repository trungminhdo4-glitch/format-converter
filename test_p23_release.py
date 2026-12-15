"""Phase 23 release checks: Windows pipe encoding, JSON null rendering, ZIP containers
whose metadata lies, JSONL/leading-blank-line integration of inspect/audit, parallel
conversions and temp cleanup."""
import concurrent.futures
import io
import json
import struct
import subprocess
import sys
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path

import format_convert

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"


def run_bytes(*args):
    """Run the CLI without forcing an encoding on the child (as a Windows pipe consumer would)."""
    return subprocess.run(
        [sys.executable, str(CONV), *args], capture_output=True, timeout=120, check=False
    )


def _rebuild(base: bytes, replace: dict[str, bytes]) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(base))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            dst.writestr(info.filename, replace.get(info.filename, src.read(info.filename)))
    return out.getvalue()


def _declare_size(blob: bytes, name: str, fake: int) -> bytes:
    """Overwrite the uncompressed size of `name` in local header and central directory."""
    data, raw, hits = bytearray(blob), name.encode(), 0
    for sig, size_at, nlen_at, name_at in ((b"PK\x03\x04", 22, 26, 30), (b"PK\x01\x02", 24, 28, 46)):
        i = data.find(sig)
        while i >= 0:
            nlen = struct.unpack_from("<H", data, i + nlen_at)[0]
            if bytes(data[i + name_at:i + name_at + nlen]) == raw:
                struct.pack_into("<I", data, i + size_at, fake)
                hits += 1
            i = data.find(sig, i + 4)
    assert hits == 2, hits
    return bytes(data)


def _docx_bytes() -> bytes:
    import docx

    document = docx.Document()
    document.add_paragraph("hello")
    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


def _xlsx_bytes() -> bytes:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["a", "b"])
    ws.append(["x", "y"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class Tmp(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()


class PipeEncodingTests(Tmp):
    def test_json_output_and_errors_are_utf8_when_piped(self):
        src = self.d / "de.csv"
        src.write_bytes("PLZ;Name\n01067;Müller\n".encode("cp1252"))
        p = run_bytes(str(src), "--inspect", "--to", ".json", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        report = json.loads(p.stdout.decode("utf-8"))  # strict: must not be cp1252
        self.assertEqual(report["preview"]["rows"][0], ["01067", "Müller"])

        missing = self.d / "Müller.csv"
        p = run_bytes(str(missing), "-o", str(self.d / "out.json"))
        self.assertEqual(p.returncode, 2)
        self.assertIn("Müller.csv", p.stderr.decode("utf-8"))


class NullRenderingTests(Tmp):
    def test_json_null_is_empty_in_markdown_and_text(self):
        src = self.d / "n.json"
        src.write_text('[{"a":null,"b":"x"},{"b":"y"}]', encoding="utf-8")
        for suffix in (".md", ".txt"):
            with self.subTest(suffix=suffix):
                out = self.d / f"n{suffix}"
                p = run_bytes(str(src), "-o", str(out))
                self.assertEqual(p.returncode, 0, p.stderr)
                text = out.read_text(encoding="utf-8")
                self.assertNotIn("None", text)
                self.assertEqual(text.splitlines()[2], "|  | x |")


class ZipMetadataTests(Tmp):
    def _check(self, path, label, limit):
        with format_convert._capture_context(capture_errors=True):
            format_convert._check_zip_safety(path, label, max_uncompressed_bytes=limit)

    def test_understated_entry_size_is_refused_by_actual_bytes(self):
        payload = b"<w:t>" + b"A" * (3 * 2**20) + b"</w:t>"
        blob = _declare_size(_rebuild(_docx_bytes(), {"word/document.xml": payload}), "word/document.xml", 4096)
        path = self.d / "lying.docx"
        path.write_bytes(blob)
        with self.assertRaises(format_convert.ConversionError) as ctx:
            self._check(path, "DOCX", 1 * 2**20)
        self.assertIn("inkonsistente ZIP-Metadaten", str(ctx.exception))

    def test_honest_entry_over_limit_is_refused_by_counted_bytes(self):
        payload = b"<w:t>" + b"A" * (3 * 2**20) + b"</w:t>"
        path = self.d / "honest.docx"
        path.write_bytes(_rebuild(_docx_bytes(), {"word/document.xml": payload}))
        with self.assertRaises(format_convert.ConversionError) as ctx:
            self._check(path, "DOCX", 1 * 2**20)
        self.assertIn("Sicherheitslimit", str(ctx.exception))

    def test_inconsistent_size_under_limit_is_refused_before_parsing(self):
        payload = b"<w:t>" + b"B" * 200_000 + b"</w:t>"
        blob = _declare_size(_rebuild(_docx_bytes(), {"word/document.xml": payload}), "word/document.xml", 4096)
        path = self.d / "inconsistent.docx"
        path.write_bytes(blob)
        with self.assertRaises(format_convert.ConversionError) as ctx:
            self._check(path, "DOCX", 100 * 2**20)
        self.assertIn("inkonsistent", str(ctx.exception))
        out = self.d / "inconsistent.txt"
        p = run_bytes(str(path), "-o", str(out))
        self.assertEqual(p.returncode, 2)
        self.assertIn("inkonsistent", p.stderr.decode("utf-8"))
        self.assertNotIn("Traceback", p.stderr.decode("utf-8"))
        self.assertFalse(out.exists())

    def test_lying_shared_strings_in_xlsx_refused(self):
        sst = (b'<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               b"<si><t>" + b"C" * 300_000 + b"</t></si></sst>")
        base = _xlsx_bytes()
        names = zipfile.ZipFile(io.BytesIO(base)).namelist()
        member = "xl/sharedStrings.xml" if "xl/sharedStrings.xml" in names else "xl/styles.xml"
        blob = _declare_size(_rebuild(base, {member: sst}), member, 1024)
        path = self.d / "lying.xlsx"
        path.write_bytes(blob)
        out = self.d / "lying.csv"
        p = run_bytes(str(path), "-o", str(out))
        self.assertEqual(p.returncode, 2)
        self.assertIn("inkonsistent", p.stderr.decode("utf-8"))
        self.assertFalse(out.exists())

    def test_honest_container_still_converts(self):
        path = self.d / "ok.xlsx"
        path.write_bytes(_xlsx_bytes())
        out = self.d / "ok.csv"
        p = run_bytes(str(path), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(out.read_text(encoding="utf-8").splitlines(), ["a,b", "x,y"])


class InspectAuditIntegrationTests(Tmp):
    def test_audit_accepts_jsonl_and_is_clean_for_lossless_route(self):
        src = self.d / "r.jsonl"
        src.write_text('{"a":"1","b":"x"}\n{"a":"2","b":"y"}\n', encoding="utf-8")
        out = self.d / "r.csv"
        p = run_bytes(str(src), "-o", str(out), "--audit", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        report = json.loads(p.stdout.decode("utf-8"))
        self.assertEqual(report["audit"]["status"], "clean")

    def test_inspect_jsonl_reports_schema_and_preview(self):
        src = self.d / "r.jsonl"
        src.write_text('{"a":1}\n{"a":2,"b":null}\n', encoding="utf-8")
        p = run_bytes(str(src), "--inspect", "--to", ".csv", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        report = json.loads(p.stdout.decode("utf-8"))
        self.assertEqual(report["schema"]["columns"], ["a", "b"])
        self.assertEqual(report["schema"]["row_count"], 2)
        self.assertEqual(report["preview"]["header"], ["a", "b"])

    def test_audit_skips_leading_blank_lines_like_the_converter(self):
        src = self.d / "blank.csv"
        src.write_text("\n\nPLZ;Ort\n01067;Dresden\n", encoding="utf-8")
        out = self.d / "blank.xlsx"
        p = run_bytes(str(src), "-o", str(out), "--audit", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(json.loads(p.stdout.decode("utf-8"))["audit"]["status"], "clean")


class ParallelAndTempTests(Tmp):
    def test_parallel_cli_conversions_to_one_target_have_one_winner_and_no_temp_leftovers(self):
        src = self.d / "s.csv"
        src.write_text("a,b\n1,2\n", encoding="utf-8")
        target = self.d / "same.xlsx"
        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
            results = list(pool.map(lambda _: run_bytes(str(src), "-o", str(target)), range(6)))
        codes = sorted(r.returncode for r in results)
        self.assertEqual(codes.count(0), 1, [r.stderr for r in results])
        self.assertEqual(codes.count(2), 5)
        for r in results:
            self.assertNotIn(b"Traceback", r.stderr)
        self.assertEqual(sorted(p.name for p in self.d.iterdir()), ["s.csv", "same.xlsx"])

    def test_parallel_in_process_diagnostics_do_not_leak_between_threads(self):
        legacy = self.d / "legacy.csv"
        legacy.write_bytes("Name\nMüller\n".encode("cp1252"))
        plain = self.d / "plain.csv"
        plain.write_text("Name\nAda\n", encoding="utf-8")
        errors: list[str] = []
        barrier = threading.Barrier(8)

        def job(i):
            src = legacy if i % 2 else plain
            out = self.d / f"o{i}.json"
            barrier.wait()
            report = format_convert.convert_with_report([src], out, capture_errors=True)
            codes = {d["code"] for d in report["diagnostics"]}
            if (src is legacy) != ("legacy_encoding" in codes):
                errors.append(f"{i}: {codes}")

        with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
            list(pool.map(job, range(8)))
        self.assertEqual(errors, [])
        leftovers = [p.name for p in self.d.iterdir() if p.suffix not in (".csv", ".json")]
        self.assertEqual(leftovers, [])


class AuditOutcomeTests(Tmp):
    """roundtrip-audit separates unexpected loss / expected conversion / intended change / not checkable."""

    def _audit(self, *args):
        p = run_bytes(*args, "--audit", "--json")
        self.assertIn(p.returncode, (0, 1), p.stderr)
        data = json.loads(p.stdout.decode("utf-8"))
        return data.get("audit", data)

    def test_json_to_csv_string_representation_is_expected_conversion_only(self):
        src = self.d / "t.json"
        src.write_text('[{"id":"00123","n":42,"f":1.5,"ok":true,"note":null}]', encoding="utf-8")
        audit = self._audit(str(src), "-o", str(self.d / "t.csv"))
        self.assertEqual(audit["status"], "findings")  # unchanged for compatibility
        self.assertEqual(audit["summary"]["by_outcome"],
                         {"unexpected_loss": 0, "expected_conversion": 4, "intended_change": 0, "not_checkable": 0})
        self.assertEqual({f["outcome"] for f in audit["findings"]}, {"expected_conversion"})

    def test_real_loss_and_equivalent_numbers_are_separated(self):
        a = self.d / "a.csv"
        a.write_text("PLZ,v,w\n01067,1.0,x\n", encoding="utf-8")
        b = self.d / "b.json"
        b.write_text('[{"PLZ":1067,"v":"1.00","w":"y"}]', encoding="utf-8")
        audit = self._audit(str(a), str(b))
        by = {f["column"]: f["outcome"] for f in audit["findings"]}
        self.assertEqual(by["PLZ"], "unexpected_loss")       # leading zeros lost
        # p24: both cells are text and cell text is kept as is, so "1.0" -> "1.00" is a
        # changed value (cf. "1.10" -> "1.1"), not a representation change.
        self.assertEqual(by["v"], "unexpected_loss")
        self.assertEqual(by["w"], "unexpected_loss")         # value changed
        self.assertEqual(audit["summary"]["by_outcome"]["unexpected_loss"], 3)

    def test_non_tabular_target_is_not_checkable(self):
        src = self.d / "m.csv"
        src.write_text("a\nAda\n", encoding="utf-8")
        audit = self._audit(str(src), "-o", str(self.d / "m.md"))
        self.assertEqual(audit["status"], "skipped")
        self.assertEqual(audit["summary"]["by_outcome"]["not_checkable"], 1)

    def test_limitations_name_positional_mapping_and_intent(self):
        src = self.d / "o.csv"
        src.write_text("a,b\n1,2\n", encoding="utf-8")
        audit = self._audit(str(src), "-o", str(self.d / "o.json"))
        text = " ".join(audit["limitations"])
        self.assertIn("position", text)
        self.assertIn("intended_change", text)


class DemoTests(unittest.TestCase):
    def test_end_user_demo_passes(self):
        p = subprocess.run([sys.executable, str(ROOT / "examples" / "demo.py")], capture_output=True, timeout=180, check=False)
        out = p.stdout.decode("utf-8", "replace")
        self.assertEqual(p.returncode, 0, out + p.stderr.decode("utf-8", "replace"))
        self.assertIn("DEMO OK", out)


if __name__ == "__main__":
    unittest.main()

"""Phase 21 tests: local web UI security, UX hygiene, distribution, and 6 real E2E workflows."""
import base64
import csv
import http.client
import json
import os
import subprocess
import sys
import tempfile
import threading
import tomllib
import unittest
from unittest import mock
import zipfile
from pathlib import Path

import format_convert
import format_convert_ui

# Loopback TCP on the dev machine sometimes stalls for 10+ s (retransmits; seen with a
# plain-socket probe without any app code, setup-notes/p24-b-format-converter.md), so
# client timeouts must exceed the Windows SYN retransmit backoff (3+6+12 s).
HTTP_TEST_TIMEOUT = 30

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"


def run_cli(*args):
    return subprocess.run(
        [sys.executable, str(CONV), *args],
        text=True,
        encoding="utf-8",
        capture_output=True,
        timeout=60,
        check=False,
    )


def _inject_cached_formula_value(xlsx_path: Path, formula_text: str, cached_value: str):
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}
    xml = entries["xl/worksheets/sheet1.xml"].decode("utf-8")
    target = f"<f>{formula_text}</f>"
    assert target in xml, f"Formula {target} not found"
    entries["xl/worksheets/sheet1.xml"] = xml.replace(
        target, f"{target}<v>{cached_value}</v>", 1
    ).encode("utf-8")
    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)


class Phase21LocalSecurityTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)
        self.server = format_convert_ui.create_server(host="127.0.0.1", port=0)
        self.port = self.server.server_address[1]
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=5)
        self.tmp.cleanup()

    def _raw_request(self, method: str, path: str, body: bytes | None = None, headers: dict | None = None):
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=HTTP_TEST_TIMEOUT)
        try:
            conn.putrequest(method, path, skip_host=bool(headers and "Host" in headers))
            req_headers = dict(headers or {})
            if body is not None and "Content-Length" not in req_headers:
                req_headers["Content-Length"] = str(len(body))
            for k, v in req_headers.items():
                conn.putheader(k, v)
            conn.endheaders(body)
            resp = conn.getresponse()
            return resp.status, dict(resp.getheaders()), resp.read()
        finally:
            conn.close()

    def test_refuses_non_loopback_bind_host(self):
        with self.assertRaises(ValueError):
            format_convert_ui.create_server(host="0.0.0.0", port=0)
        with self.assertRaises(ValueError):
            format_convert_ui.create_server(host="192.168.1.50", port=0)

    def test_host_header_dns_rebinding_blocked(self):
        status, _, _ = self._raw_request("GET", "/api/matrix", headers={"Host": f"evil.example:{self.port}"})
        self.assertEqual(status, 403)
        status2, _, _ = self._raw_request("GET", "/", headers={"Host": f"127.0.0.1:{self.port + 1}"})
        self.assertEqual(status2, 403)
        status3, _, _ = self._raw_request("GET", "/api/matrix", headers={"Host": f"localhost:{self.port}"})
        self.assertEqual(status3, 200)

    def test_cross_origin_csrf_and_content_type_blocked(self):
        payload = json.dumps({"paths": [], "output_dir": str(self.d), "target_format": ".json"}).encode("utf-8")
        # 1. Cross-origin Origin header
        st1, _, _ = self._raw_request(
            "POST",
            "/api/batch",
            body=payload,
            headers={"Content-Type": "application/json", "Origin": "https://evil.example"},
        )
        self.assertEqual(st1, 403)

        # 2. Null Origin header
        st2, _, _ = self._raw_request(
            "POST",
            "/api/batch",
            body=payload,
            headers={"Content-Type": "application/json", "Origin": "null"},
        )
        self.assertEqual(st2, 403)

        # 3. Cross-site Sec-Fetch-Site
        st3, _, _ = self._raw_request(
            "POST",
            "/api/batch",
            body=payload,
            headers={"Content-Type": "application/json", "Sec-Fetch-Site": "cross-site"},
        )
        self.assertEqual(st3, 403)

        # 4. Cross-origin Referer without Origin
        st4, _, _ = self._raw_request(
            "POST",
            "/api/batch",
            body=payload,
            headers={"Content-Type": "application/json", "Referer": "https://evil.example/page"},
        )
        self.assertEqual(st4, 403)

        # 5. Non-JSON Content-Type (simple CORS POST bypass attempt)
        st5, _, _ = self._raw_request(
            "POST",
            "/api/batch",
            body=payload,
            headers={"Content-Type": "text/plain"},
        )
        self.assertEqual(st5, 415)

        # 6. Same-origin POST succeeds (returns 400 only because paths is empty, not 403)
        st6, _, _ = self._raw_request(
            "POST",
            "/api/batch",
            body=payload,
            headers={
                "Content-Type": "application/json",
                "Origin": f"http://127.0.0.1:{self.port}",
                "Sec-Fetch-Site": "same-origin",
            },
        )
        self.assertEqual(st6, 400)

    def test_security_headers_and_ui_xss_accessibility_hygiene(self):
        st, headers, raw = self._raw_request("GET", "/")
        self.assertEqual(st, 200)
        lower_headers = {k.lower(): v for k, v in headers.items()}
        self.assertEqual(lower_headers.get("x-content-type-options"), "nosniff")
        self.assertEqual(lower_headers.get("x-frame-options"), "DENY")
        self.assertIn("frame-ancestors 'none'", lower_headers.get("content-security-policy", ""))
        html = raw.decode("utf-8")
        # Keyboard accessibility & ARIA
        self.assertIn('role="tablist"', html)
        self.assertIn('tabindex="0"', html)
        self.assertIn('aria-live="polite"', html)
        # No unsafe innerHTML interpolation of user/path data
        self.assertNotIn("tr.innerHTML =", html)
        self.assertNotIn("meta.innerHTML +=", html)

    def test_request_size_limit_and_upload_sanitization(self):
        # Oversized Content-Length -> 413 Payload Too Large (rejected before reading body)
        st, _, _ = self._raw_request(
            "POST",
            "/api/inspect",
            body=None,
            headers={
                "Content-Type": "application/json",
                "Content-Length": str(format_convert_ui.MAX_UPLOAD_BYTES + 1),
            },
        )
        self.assertEqual(st, 413)

        # Path traversal in target_format rejected on /api/convert
        csv_b64 = base64.b64encode(b"A,B\n1,2\n").decode("ascii")
        bad_target = json.dumps(
            {"uploads": [{"name": "ok.csv", "content_b64": csv_b64}], "target_format": "/../../pwn.txt"}
        ).encode("utf-8")
        st2, _, _ = self._raw_request(
            "POST", "/api/convert", body=bad_target, headers={"Content-Type": "application/json"}
        )
        self.assertEqual(st2, 400)

        # Unsafe NTFS ADS colon filename rejected
        bad_name = json.dumps(
            {"uploads": [{"name": "evil:ads.csv", "content_b64": csv_b64}], "target_format": ".json"}
        ).encode("utf-8")
        st3, _, _ = self._raw_request(
            "POST", "/api/convert", body=bad_name, headers={"Content-Type": "application/json"}
        )
        self.assertEqual(st3, 400)

        # Path traversal target_format rejected in /api/batch
        src = self.d / "a.csv"
        src.write_text("A,B\n1,2\n", encoding="utf-8")
        bad_batch = json.dumps(
            {"paths": [str(src)], "output_dir": str(self.d / "out"), "target_format": "../../evil.json"}
        ).encode("utf-8")
        st4, _, _ = self._raw_request(
            "POST", "/api/batch", body=bad_batch, headers={"Content-Type": "application/json"}
        )
        self.assertEqual(st4, 400)

    def test_directory_and_symlink_target_protection(self):
        src = self.d / "in.csv"
        src.write_text("A,B\n1,2\n", encoding="utf-8")
        # Target is an existing directory
        target_dir = self.d / "already_dir.json"
        target_dir.mkdir()
        p = run_cli(str(src), "-o", str(target_dir), "--overwrite")
        self.assertEqual(p.returncode, 2)
        self.assertIn("Verzeichnis", p.stderr)
        self.assertNotIn("Traceback", p.stderr)

        # Target is a symlink: verify both real OS symlink (if permitted) and direct guard
        real_target = self.d / "real.json"
        real_target.write_text("KEEP_ME", encoding="utf-8")
        link_target = self.d / "link.json"
        created_real_symlink = False
        try:
            os.symlink(real_target, link_target)
            created_real_symlink = True
        except OSError:
            pass
        if created_real_symlink:
            p_link = run_cli(str(src), "-o", str(link_target), "--overwrite")
            self.assertEqual(p_link.returncode, 2)
            self.assertIn("Symlink", p_link.stderr)
            self.assertEqual(real_target.read_text(encoding="utf-8"), "KEEP_ME")
        else:
            with mock.patch.object(Path, "is_symlink", autospec=True, side_effect=lambda p: p == link_target):
                with self.assertRaises(format_convert.ConversionError) as ctx:
                    format_convert.convert_with_report(
                        [src], link_target, overwrite=True, capture_errors=True
                    )
                self.assertIn("Symlink", str(ctx.exception))


class Phase21EndToEndWorkflowsTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_workflow1_german_excel_csv_semicolon_bom_and_cp1252_to_json(self):
        # 1a. UTF-8-BOM German Excel CSV with semicolon & decimal comma
        bom_csv = self.d / "german_bom.csv"
        bom_csv.write_bytes(
            "\ufeffPLZ;Stadt;Betrag;Hinweis\r\n01067;Dresden;12,50 €;Straße\r\n80331;München;1.234,99 €;ÄÖÜß\r\n".encode(
                "utf-8"
            )
        )
        out_bom = self.d / "german_bom.json"
        p1 = run_cli(str(bom_csv), "-o", str(out_bom), "--json")
        self.assertEqual(p1.returncode, 0, p1.stderr)
        self.assertEqual(
            json.loads(out_bom.read_text(encoding="utf-8")),
            [
                {"PLZ": "01067", "Stadt": "Dresden", "Betrag": "12,50 €", "Hinweis": "Straße"},
                {"PLZ": "80331", "Stadt": "München", "Betrag": "1.234,99 €", "Hinweis": "ÄÖÜß"},
            ],
        )

        # 1b. CP1252 German Excel CSV with semicolon & decimal comma
        cp_csv = self.d / "german_cp1252.csv"
        cp_csv.write_bytes("PLZ;Artikel;Preis\r\n00123;Brötchen;0,85 €\r\n".encode("cp1252"))
        out_cp = self.d / "german_cp1252.json"
        p2 = run_cli(str(cp_csv), "-o", str(out_cp), "--json")
        self.assertEqual(p2.returncode, 0, p2.stderr)
        rep = json.loads(p2.stdout)
        self.assertIn("legacy_encoding", [d["code"] for d in rep["diagnostics"]])
        self.assertEqual(
            json.loads(out_cp.read_text(encoding="utf-8")),
            [{"PLZ": "00123", "Artikel": "Brötchen", "Preis": "0,85 €"}],
        )

    def test_workflow2_xlsx_with_formulas_and_leading_zeros_to_csv_and_json(self):
        import openpyxl

        src = self.d / "rechnungen.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.append(["KundenNr", "Netto", "MwSt", "Brutto", "Uncached"])
        ws.append(["00123", 100, 19, "=SUM(B2:C2)", "=B2*2"])
        ws["A2"].number_format = "@"
        wb.save(src)
        _inject_cached_formula_value(src, "SUM(B2:C2)", "119")

        # XLSX -> CSV
        out_csv = self.d / "rechnungen.csv"
        p_csv = run_cli(str(src), "-o", str(out_csv), "--json")
        self.assertEqual(p_csv.returncode, 0, p_csv.stderr)
        codes_csv = [d["code"] for d in json.loads(p_csv.stdout)["diagnostics"]]
        self.assertIn("xlsx_formulas_uncached", codes_csv)
        with out_csv.open(encoding="utf-8", newline="") as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows[0], ["KundenNr", "Netto", "MwSt", "Brutto", "Uncached"])
        self.assertEqual(rows[1], ["00123", "100", "19", "119", ""])

        # XLSX -> JSON
        out_json = self.d / "rechnungen.json"
        p_json = run_cli(str(src), "-o", str(out_json), "--json")
        self.assertEqual(p_json.returncode, 0, p_json.stderr)
        self.assertEqual(
            json.loads(out_json.read_text(encoding="utf-8")),
            [{"KundenNr": "00123", "Netto": 100, "MwSt": 19, "Brutto": 119, "Uncached": ""}],
        )

    def test_workflow3_multiple_images_to_single_pdf(self):
        from PIL import Image
        from pypdf import PdfReader

        img1 = self.d / "page1.png"
        Image.new("RGBA", (100, 160), (20, 120, 220, 180)).save(img1)
        img2 = self.d / "page2.jpg"
        Image.new("RGB", (200, 100), (220, 80, 40)).save(img2)
        img3 = self.d / "page3.jpeg"
        im3 = Image.new("RGB", (120, 80), (40, 180, 90))
        exif = im3.getexif()
        exif[274] = 6  # Rotate 90 CW -> portrait
        im3.save(img3, exif=exif)

        out_pdf = self.d / "merged_images.pdf"
        p = run_cli(str(img1), str(img2), str(img3), "-o", str(out_pdf), "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        codes = [d["code"] for d in json.loads(p.stdout)["diagnostics"]]
        self.assertIn("image_alpha_flattened", codes)
        self.assertIn("image_exif_transposed", codes)
        self.assertIn("image_mixed_sizes", codes)

        reader = PdfReader(str(out_pdf))
        self.assertEqual(len(reader.pages), 3)
        self.assertGreater(float(reader.pages[0].mediabox.height), float(reader.pages[0].mediabox.width))
        self.assertGreater(float(reader.pages[1].mediabox.width), float(reader.pages[1].mediabox.height))
        self.assertGreater(float(reader.pages[2].mediabox.height), float(reader.pages[2].mediabox.width))

    def test_workflow4_batch_conversion_per_file_atomicity(self):
        ok1 = self.d / "first.csv"
        ok1.write_text("ID;Name\n001;Alpha\n", encoding="utf-8")
        bad = self.d / "second.csv"
        bad.write_text("X,X\n1,2\n", encoding="utf-8")  # duplicate header -> fails JSON
        ok3 = self.d / "third.csv"
        ok3.write_text("ID;Name\n003;Gamma\n", encoding="utf-8")

        out_dir = self.d / "batch_out"
        p = run_cli(
            str(ok1), str(bad), str(ok3), "--batch", "--to", ".json", "--output-dir", str(out_dir), "--json"
        )
        self.assertEqual(p.returncode, 2)
        summary = json.loads(p.stdout)
        self.assertEqual(summary["atomicity"], "per_file")
        self.assertEqual(summary["succeeded"], 2)
        self.assertEqual(summary["failed"], 1)
        # Per-file atomicity: first.json and third.json exist; second.json does NOT exist
        self.assertTrue((out_dir / "first.json").is_file())
        self.assertFalse((out_dir / "second.json").exists())
        self.assertTrue((out_dir / "third.json").is_file())

        # --fail-fast stops after second.csv fails, keeping first.json but not processing third.csv
        out_ff = self.d / "batch_ff"
        p_ff = run_cli(
            str(ok1),
            str(bad),
            str(ok3),
            "--batch",
            "--to",
            ".json",
            "--output-dir",
            str(out_ff),
            "--fail-fast",
            "--json",
        )
        self.assertEqual(p_ff.returncode, 2)
        sum_ff = json.loads(p_ff.stdout)
        self.assertEqual(sum_ff["total"], 2)
        self.assertTrue((out_ff / "first.json").is_file())
        self.assertFalse((out_ff / "second.json").exists())
        self.assertFalse((out_ff / "third.json").exists())

    def test_workflow5_corrupt_source_never_corrupts_or_deletes_existing_target(self):
        sentinel = b'[{"safe": "EXISTING_TARGET_MUST_SURVIVE"}]\n'
        cases = [
            ("corrupt.xlsx", b"not-a-valid-zip-xlsx", ".json"),
            ("corrupt.json", b'{"unterminated": [1, 2', ".csv"),
            ("corrupt.pdf", b"%PDF-1.7\ngarbage-not-a-pdf", ".pdf"),
            ("corrupt.png", b"\x89PNG\r\n\x1a\ncorrupt", ".pdf"),
            ("corrupt.docx", b"not-a-valid-docx-zip", ".txt"),
        ]
        for name, raw_bytes, out_ext in cases:
            with self.subTest(source=name):
                src = self.d / name
                src.write_bytes(raw_bytes)
                target = self.d / f"existing_{src.stem}{out_ext}"
                target.write_bytes(sentinel)
                # Even WITH --overwrite, corrupt input must fail cleanly and leave target intact!
                p = run_cli(str(src), "-o", str(target), "--overwrite")
                self.assertEqual(p.returncode, 2, f"Expected exit 2 for {name}, got {p.returncode}")
                self.assertNotIn("Traceback", p.stderr)
                self.assertTrue(target.is_file())
                self.assertEqual(target.read_bytes(), sentinel)

    def test_workflow6_table_encodings_utf8_bom_cp1252_latin1(self):
        encodings = [
            ("utf8.csv", "PLZ;Ort\n01067;Köln\n".encode("utf-8"), "Köln", False),
            ("utf8bom.csv", "\ufeffPLZ;Ort\n01067;München\n".encode("utf-8"), "München", False),
            ("cp1252.csv", "PLZ;Ort\n01067;12,50 €\n".encode("cp1252"), "12,50 €", True),
            ("latin1.csv", b"PLZ;Ort\n01067;A\x81B\n", "A\x81B", True),
        ]
        for fname, raw, expected_val, expect_legacy in encodings:
            with self.subTest(encoding_file=fname):
                src = self.d / fname
                src.write_bytes(raw)
                out_json = self.d / f"{src.stem}.json"
                p = run_cli(str(src), "-o", str(out_json), "--json")
                self.assertEqual(p.returncode, 0, p.stderr)
                codes = [d["code"] for d in json.loads(p.stdout)["diagnostics"]]
                if expect_legacy:
                    self.assertIn("legacy_encoding", codes)
                else:
                    self.assertNotIn("legacy_encoding", codes)
                data = json.loads(out_json.read_text(encoding="utf-8"))
                self.assertEqual(data, [{"PLZ": "01067", "Ort": expected_val}])

    def test_distribution_pyproject_and_module_launch(self):
        pyproject = ROOT / "pyproject.toml"
        self.assertTrue(pyproject.is_file())
        parsed = tomllib.loads(pyproject.read_text(encoding="utf-8"))
        self.assertEqual(parsed["project"]["scripts"]["format-convert"], "format_convert:main")
        self.assertEqual(parsed["project"]["scripts"]["format-convert-ui"], "format_convert_ui:main")

        p_mod = subprocess.run(
            [sys.executable, "-m", "format_convert", "--list"],
            cwd=str(ROOT),
            text=True,
            encoding="utf-8",
            capture_output=True,
            timeout=30,
            check=False,
        )
        self.assertEqual(p_mod.returncode, 0, p_mod.stderr)
        self.assertIn(".xlsx", json.loads(p_mod.stdout)["inputs"])

        p_ui_help = subprocess.run(
            [sys.executable, "-m", "format_convert_ui", "--help"],
            cwd=str(ROOT),
            text=True,
            encoding="utf-8",
            capture_output=True,
            timeout=30,
            check=False,
        )
        self.assertEqual(p_ui_help.returncode, 0, p_ui_help.stderr)
        self.assertIn("--port", p_ui_help.stdout)


if __name__ == "__main__":
    unittest.main()

"""Phase 20 tests: edge cases, data-integrity diagnostics, --inspect, --batch, and offline UI."""
import base64
import csv
import datetime
import json
import subprocess
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.request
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


def run(*args):
    return subprocess.run(
        [sys.executable, str(CONV), *args],
        text=True,
        encoding="utf-8",
        capture_output=True,
        timeout=60,
        check=False,
    )


def _inject_cached_formula_value(xlsx_path: Path, formula_text: str, cached_value: str):
    """Add a <v> cached result next to a <f> formula in sheet1.xml to simulate Excel saving."""
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}
    xml = entries["xl/worksheets/sheet1.xml"].decode("utf-8")
    target = f"<f>{formula_text}</f>"
    assert target in xml, f"Formula {target} not found in sheet1.xml"
    entries["xl/worksheets/sheet1.xml"] = xml.replace(
        target, f"{target}<v>{cached_value}</v>", 1
    ).encode("utf-8")
    with zipfile.ZipFile(xlsx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)


class Phase20EdgeCasesTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_csv_pipe_and_tab_delimiters(self):
        pipe_csv = self.d / "pipe.csv"
        pipe_csv.write_text("PLZ|Ort|Notiz\n01067|Dresden|Altstadt\n80331|München|Zentrum\n", encoding="utf-8")
        out_json = self.d / "pipe.json"
        p = run(str(pipe_csv), "-o", str(out_json), "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        records = json.loads(out_json.read_text(encoding="utf-8"))
        self.assertEqual(
            records,
            [
                {"PLZ": "01067", "Ort": "Dresden", "Notiz": "Altstadt"},
                {"PLZ": "80331", "Ort": "München", "Notiz": "Zentrum"},
            ],
        )

        tab_csv = self.d / "tab.csv"
        tab_csv.write_text("ID\tName\n00123\tAda\n", encoding="utf-8")
        out_tab_json = self.d / "tab.json"
        p2 = run(str(tab_csv), "-o", str(out_tab_json))
        self.assertEqual(p2.returncode, 0, p2.stderr)
        self.assertEqual(json.loads(out_tab_json.read_text(encoding="utf-8")), [{"ID": "00123", "Name": "Ada"}])

    def test_encodings_utf8_bom_cp1252_latin1_and_invalid_json(self):
        # UTF-8-BOM JSON
        bom_json = self.d / "bom.json"
        bom_json.write_bytes(b'\xef\xbb\xbf[{"PLZ": "01067", "Ort": "K\xc3\xb6ln"}]')
        out_csv = self.d / "bom.csv"
        p = run(str(bom_json), "-o", str(out_csv))
        self.assertEqual(p.returncode, 0, p.stderr)
        with out_csv.open(encoding="utf-8", newline="") as f:
            self.assertEqual(list(csv.reader(f)), [["PLZ", "Ort"], ["01067", "Köln"]])

        # Latin-1 byte 0x81 (undefined in cp1252) falls back cleanly with diagnostic
        latin1_csv = self.d / "latin1.csv"
        latin1_csv.write_bytes(b"Name;Code\nA\x81B;00123\n")
        out_l1 = self.d / "latin1.json"
        p2 = run(str(latin1_csv), "-o", str(out_l1), "--json")
        self.assertEqual(p2.returncode, 0, p2.stderr)
        rep = json.loads(p2.stdout)
        codes = [d["code"] for d in rep["diagnostics"]]
        self.assertIn("legacy_encoding", codes)

        # CP1252 text file -> PDF without UnicodeDecodeError
        cp_txt = self.d / "ansi.txt"
        cp_txt.write_bytes("Preis: 12,50 € — Köln\n".encode("cp1252"))
        out_pdf = self.d / "ansi.pdf"
        p3 = run(str(cp_txt), "-o", str(out_pdf), "--json")
        self.assertEqual(p3.returncode, 0, p3.stderr)
        self.assertTrue(out_pdf.read_bytes().startswith(b"%PDF"))
        self.assertIn("legacy_encoding", [d["code"] for d in json.loads(p3.stdout)["diagnostics"]])

        # Invalid JSON syntax refused cleanly (no traceback)
        bad_json = self.d / "bad.json"
        bad_json.write_text('{"broken": ', encoding="utf-8")
        p4 = run(str(bad_json), "-o", str(self.d / "bad.csv"))
        self.assertEqual(p4.returncode, 2)
        self.assertIn("fehlerhaftes JSON", p4.stderr)
        self.assertNotIn("Traceback", p4.stderr)

    def test_xlsx_formulas_uncached_vs_cached_diagnostics(self):
        import openpyxl

        # 1. Uncached formula (saved by openpyxl without Excel recalculation)
        uncached = self.d / "uncached.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.append(["A", "B", "Summe"])
        ws.append([10, 20, "=SUM(A2:B2)"])
        wb.save(uncached)

        out_csv = self.d / "uncached.csv"
        p = run(str(uncached), "-o", str(out_csv), "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        rep = json.loads(p.stdout)
        self.assertIn("xlsx_formulas_uncached", [d["code"] for d in rep["diagnostics"]])

        # 2. Cached formula (simulating Excel-saved workbook with <v>30</v>)
        cached = self.d / "cached.xlsx"
        wb.save(cached)
        _inject_cached_formula_value(cached, "SUM(A2:B2)", "30")

        out_json = self.d / "cached.json"
        p2 = run(str(cached), "-o", str(out_json), "--json")
        self.assertEqual(p2.returncode, 0, p2.stderr)
        rep2 = json.loads(p2.stdout)
        self.assertIn("xlsx_formulas_cached", [d["code"] for d in rep2["diagnostics"]])
        self.assertEqual(json.loads(out_json.read_text(encoding="utf-8")), [{"A": 10, "B": 20, "Summe": 30}])

    def test_leading_zeros_preserved_with_text_format_in_xlsx(self):
        from openpyxl import load_workbook

        src = self.d / "plz.csv"
        src.write_text("PLZ;ID;Ort\n01067;00123;Dresden\n", encoding="utf-8")
        out = self.d / "plz.xlsx"
        p = run(str(src), "-o", str(out), "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        rep = json.loads(p.stdout)
        self.assertIn("leading_zeros_preserved", [d["code"] for d in rep["diagnostics"]])

        wb = load_workbook(out, data_only=False)
        try:
            ws = wb.active
            assert ws is not None
            self.assertEqual(ws["A2"].value, "01067")
            self.assertEqual(ws["A2"].data_type, "s")
            self.assertEqual(ws["A2"].number_format, "@")
            self.assertEqual(ws["B2"].value, "00123")
            self.assertEqual(ws["B2"].number_format, "@")
        finally:
            wb.close()

    def test_xlsx_to_csv_dates_iso8601(self):
        import openpyxl

        src = self.d / "dates.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.append(["Event", "Datum", "Zeitpunkt"])
        ws.append(["Start", datetime.date(2026, 12, 9), datetime.datetime(2026, 12, 9, 14, 30)])
        wb.save(src)

        out = self.d / "dates.csv"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        with out.open(encoding="utf-8", newline="") as f:
            rows = list(csv.reader(f))
        self.assertEqual(rows[1], ["Start", "2026-12-09T00:00:00", "2026-12-09T14:30:00"])

    def test_nested_json_nulls_and_large_int_to_xlsx_md_pdf(self):
        from openpyxl import load_workbook

        # Nested JSON cell values are refused (upstream #9/#11 semantics), not serialized.
        nested = self.d / "nested.json"
        nested.write_text(json.dumps([{"id": 1, "tags": ["math"], "meta": {"role": "admin"}}]), encoding="utf-8")
        refused = self.d / "nested.xlsx"
        p = run(str(nested), "-o", str(refused))
        self.assertEqual(p.returncode, 2, p.stderr)
        self.assertIn("verschachtelten Zellwert", p.stderr)
        self.assertFalse(refused.exists())

        src = self.d / "complex.json"
        payload = [{"id": 9007199254740993, "name": "Ada | Lovelace\nZeile 2", "note": None}]
        src.write_text(json.dumps(payload), encoding="utf-8")

        # JSON -> XLSX must warn about null flattening and IEEE-754 precision
        out_xlsx = self.d / "complex.xlsx"
        p = run(str(src), "-o", str(out_xlsx), "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        codes = [d["code"] for d in json.loads(p.stdout)["diagnostics"]]
        self.assertIn("null_flattened", codes)
        self.assertIn("xlsx_precision_loss", codes)
        self.assertNotIn("nested_json_serialized", codes)

        wb = load_workbook(out_xlsx, data_only=False)
        try:
            ws = wb.active
            assert ws is not None
            self.assertEqual(ws["B2"].value, "Ada | Lovelace\nZeile 2")
            self.assertIsNone(ws["C2"].value)
        finally:
            wb.close()

        # JSON -> MD/TXT: null must NOT become literal "None"; pipe & newline escaped in MD
        out_md = self.d / "complex.md"
        p_md = run(str(src), "-o", str(out_md))
        self.assertEqual(p_md.returncode, 0, p_md.stderr)
        md = out_md.read_text(encoding="utf-8")
        self.assertNotIn("None", md)
        self.assertIn("Ada &#124; Lovelace<br>Zeile 2", md)
        out_txt = self.d / "complex.txt"
        p_txt = run(str(src), "-o", str(out_txt))
        self.assertEqual(p_txt.returncode, 0, p_txt.stderr)
        self.assertNotIn("None", out_txt.read_text(encoding="utf-8"))

    def test_large_table_csv_xlsx_roundtrip_streaming(self):
        src = self.d / "large.csv"
        with src.open("w", encoding="utf-8", newline="") as f:
            w = csv.writer(f, delimiter=";")
            w.writerow(["ID", "PLZ", "Wert"])
            for i in range(1500):
                w.writerow([f"{i:05d}", "01067", f"{i},50"])
        xlsx = self.d / "large.xlsx"
        p = run(str(src), "-o", str(xlsx))
        self.assertEqual(p.returncode, 0, p.stderr)
        back = self.d / "large-back.csv"
        p2 = run(str(xlsx), "-o", str(back))
        self.assertEqual(p2.returncode, 0, p2.stderr)
        with back.open(encoding="utf-8", newline="") as f:
            rows = list(csv.reader(f))
        self.assertEqual(len(rows), 1501)
        self.assertEqual(rows[1], ["00000", "01067", "0,50"])
        self.assertEqual(rows[-1], ["01499", "01067", "1499,50"])

    def test_pdf_table_page_breaks_repeated_headers_truncation_and_winansi(self):
        from pypdf import PdfReader

        src = self.d / "many.csv"
        lines = ["Name,Beschreibung,Preis"]
        for i in range(70):
            lines.append(
                f"Zeile {i},Sehr langer Beschreibungstext der im PDF gekuerzt werden muss Nummer {i},12.50 € ✓"
            )
        src.write_text("\n".join(lines) + "\n", encoding="utf-8")
        out_pdf = self.d / "many.pdf"
        p = run(str(src), "-o", str(out_pdf), "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        codes = [d["code"] for d in json.loads(p.stdout)["diagnostics"]]
        self.assertIn("pdf_cell_truncated", codes)
        self.assertIn("pdf_chars_replaced", codes)

        reader = PdfReader(str(out_pdf))
        self.assertGreaterEqual(len(reader.pages), 2)
        page2_text = reader.pages[1].extract_text() or ""
        self.assertIn("Beschreibung", page2_text)
        self.assertIn("Seite 2", page2_text)
        self.assertIn("€", page2_text)

    def test_images_exif_alpha_and_mixed_sizes_to_pdf(self):
        from PIL import Image
        from pypdf import PdfReader

        # 1. Portrait JPEG with EXIF Orientation=6 (90 deg CW -> landscape after transpose)
        img_exif = self.d / "rotated.jpg"
        im1 = Image.new("RGB", (80, 40), (200, 50, 50))
        exif = im1.getexif()
        exif[274] = 6  # Rotate 90 CW -> 40x80 portrait
        im1.save(img_exif, exif=exif)

        # 2. RGBA PNG with transparent pixels (landscape 120x60)
        img_alpha = self.d / "transparent.png"
        im2 = Image.new("RGBA", (120, 60), (0, 128, 255, 128))
        im2.save(img_alpha)

        out_pdf = self.d / "album.pdf"
        p = run(str(img_exif), str(img_alpha), "-o", str(out_pdf), "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        codes = [d["code"] for d in json.loads(p.stdout)["diagnostics"]]
        self.assertIn("image_exif_transposed", codes)
        self.assertIn("image_alpha_flattened", codes)
        self.assertIn("image_mixed_sizes", codes)

        reader = PdfReader(str(out_pdf))
        self.assertEqual(len(reader.pages), 2)
        # Page 1 (transposed 40x80 -> portrait): height > width
        p1_box = reader.pages[0].mediabox
        self.assertGreater(float(p1_box.height), float(p1_box.width))
        # Page 2 (120x60 -> landscape): width > height
        p2_box = reader.pages[1].mediabox
        self.assertGreater(float(p2_box.width), float(p2_box.height))

    def test_missing_output_parent_dir_refused_cleanly(self):
        src = self.d / "a.txt"
        src.write_text("hello\n", encoding="utf-8")
        missing_out = self.d / "no_such_dir" / "a.pdf"
        p = run(str(src), "-o", str(missing_out))
        self.assertEqual(p.returncode, 2)
        self.assertIn("Zielverzeichnis fehlt", p.stderr)
        self.assertNotIn("Traceback", p.stderr)


class Phase20InspectBatchAndUITests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_inspect_csv_and_blocking_json_route(self):
        src = self.d / "de.csv"
        src.write_bytes("PLZ;Name;Betrag\n01067;Müller;12,50\n".encode("cp1252"))
        p = run(str(src), "--inspect", "--to", ".json", "--json")
        self.assertEqual(p.returncode, 0, p.stderr)
        rep = json.loads(p.stdout)
        self.assertTrue(rep["can_convert"])
        self.assertEqual(rep["inputs"][0]["encoding"], "cp1252")
        self.assertEqual(rep["inputs"][0]["delimiter"], ";")
        self.assertEqual(rep["schema"]["leading_zero_cells"], 1)
        self.assertEqual(rep["preview"]["rows"][0], ["01067", "Müller", "12,50"])

        # Duplicate header blocks JSON conversion in --inspect with exit code 2
        dup = self.d / "dup.csv"
        dup.write_text("A,A\n1,2\n", encoding="utf-8")
        p_dup = run(str(dup), "--inspect", "--to", ".json", "--json")
        self.assertEqual(p_dup.returncode, 2)
        rep_dup = json.loads(p_dup.stdout)
        self.assertFalse(rep_dup["can_convert"])
        self.assertTrue(any("doppelte" in e for e in rep_dup["blocking_errors"]))

    def test_batch_conversion_atomic_errors_and_collision_protection(self):
        ok1 = self.d / "ok1.csv"
        ok1.write_text("PLZ;Ort\n01067;Dresden\n", encoding="utf-8")
        bad = self.d / "bad.csv"
        bad.write_text("A,A\n1,2\n", encoding="utf-8")  # duplicate header -> fails JSON
        sub = self.d / "sub"
        sub.mkdir()
        collide = sub / "ok1.csv"
        collide.write_text("PLZ;Ort\n80331;München\n", encoding="utf-8")

        out_dir = self.d / "batch_out"
        p = run(str(ok1), str(bad), str(collide), "--batch", "--to", ".json", "--output-dir", str(out_dir), "--json")
        self.assertEqual(p.returncode, 2)
        summary = json.loads(p.stdout)
        self.assertEqual(summary["total"], 3)
        self.assertEqual(summary["succeeded"], 1)
        self.assertEqual(summary["failed"], 2)
        self.assertTrue((out_dir / "ok1.json").is_file())
        self.assertFalse((out_dir / "bad.json").exists())
        # Verify ok1.json was NOT overwritten by collide
        self.assertEqual(json.loads((out_dir / "ok1.json").read_text(encoding="utf-8"))[0]["Ort"], "Dresden")

        # All-valid batch returns 0
        out_dir2 = self.d / "batch_ok"
        p2 = run(str(ok1), "--batch", "--to", ".xlsx", "--output-dir", str(out_dir2), "--json")
        self.assertEqual(p2.returncode, 0, p2.stderr)
        self.assertTrue((out_dir2 / "ok1.xlsx").is_file())

    def test_offline_ui_http_endpoints(self):
        server = format_convert_ui.create_server(host="127.0.0.1", port=0)
        port = server.server_address[1]
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()
        base = f"http://127.0.0.1:{port}"
        try:
            # 1. GET /
            with urllib.request.urlopen(f"{base}/", timeout=HTTP_TEST_TIMEOUT) as resp:
                self.assertEqual(resp.status, 200)
                html = resp.read().decode("utf-8")
                self.assertIn("Format Converter", html)

            # 2. GET /api/matrix
            with urllib.request.urlopen(f"{base}/api/matrix", timeout=HTTP_TEST_TIMEOUT) as resp:
                matrix = json.loads(resp.read().decode("utf-8"))
                self.assertIn(".csv", matrix["inputs"])

            # 3. POST /api/inspect (uploaded German semicolon CP1252 CSV with umlaut)
            csv_b64 = base64.b64encode("PLZ;Ort;Betrag\n01067;Köln;12,50\n".encode("cp1252")).decode("ascii")
            req = urllib.request.Request(
                f"{base}/api/inspect",
                data=json.dumps({"uploads": [{"name": "test.csv", "content_b64": csv_b64}], "target_format": ".json"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=HTTP_TEST_TIMEOUT) as resp:
                insp = json.loads(resp.read().decode("utf-8"))
                self.assertTrue(insp["can_convert"])
                self.assertEqual(insp["inputs"][0]["delimiter"], ";")
                self.assertEqual(insp["inputs"][0]["encoding"], "cp1252")

            # 4. POST /api/convert (uploaded CSV -> JSON)
            req2 = urllib.request.Request(
                f"{base}/api/convert",
                data=json.dumps({"uploads": [{"name": "test.csv", "content_b64": csv_b64}], "target_format": ".json"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req2, timeout=HTTP_TEST_TIMEOUT) as resp:
                conv = json.loads(resp.read().decode("utf-8"))
                self.assertEqual(conv["status"], "ok")
                self.assertEqual(conv["filename"], "test.json")
                decoded = json.loads(base64.b64decode(conv["content_b64"]).decode("utf-8"))
                self.assertEqual(decoded, [{"PLZ": "01067", "Ort": "Köln", "Betrag": "12,50"}])

            # 5. POST /api/batch (local files)
            f1 = self.d / "u1.csv"
            f1.write_text("A,B\n1,2\n", encoding="utf-8")
            batch_out = self.d / "ui_batch"
            req3 = urllib.request.Request(
                f"{base}/api/batch",
                data=json.dumps({"paths": [str(f1)], "output_dir": str(batch_out), "target_format": ".json"}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req3, timeout=HTTP_TEST_TIMEOUT) as resp:
                bsum = json.loads(resp.read().decode("utf-8"))
                self.assertEqual(bsum["succeeded"], 1)
                self.assertEqual(bsum["failed"], 0)
                self.assertTrue((batch_out / "u1.json").is_file())
        finally:
            server.shutdown()
            server.server_close()
            thread.join(timeout=5)


if __name__ == "__main__":
    unittest.main()

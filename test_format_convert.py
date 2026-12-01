"""Tests fuer dashboard/format_convert.py (offline, temporaere Dateien)."""
import csv
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import format_convert

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"


def run(*args):
    p = subprocess.run([sys.executable, str(CONV), *args], text=True,
                       encoding="utf-8", capture_output=True, timeout=60, check=False)
    return p


class FormatConvertTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_list_matrix(self):
        p = run("--list")
        self.assertEqual(p.returncode, 0)
        m = json.loads(p.stdout)
        self.assertIn(".md", m["inputs"])
        self.assertIn(".pdf", m["inputs"][".md"])

    def test_md_to_pdf(self):
        src = self.d / "a.md"
        src.write_text("# Titel\n\nHallo Welt\n", encoding="utf-8")
        out = self.d / "a.pdf"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertTrue(out.read_bytes().startswith(b"%PDF"))

    def test_txt_to_docx_back(self):
        src = self.d / "b.txt"
        src.write_text("# Kopf\n\nText eins\n", encoding="utf-8")
        docx = self.d / "b.docx"
        self.assertEqual(run(str(src), "-o", str(docx)).returncode, 0)
        back = self.d / "b2.txt"
        p = run(str(docx), "-o", str(back))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("Text eins", back.read_text(encoding="utf-8"))

    def test_csv_xlsx_roundtrip_and_md(self):
        src = self.d / "c.csv"
        src.write_text('name,wert\na,1\n"b, inc.",2\n"c\nmehrzeilig",\n', encoding="utf-8")
        xlsx = self.d / "c.xlsx"
        self.assertEqual(run(str(src), "-o", str(xlsx)).returncode, 0)
        back = self.d / "c2.csv"
        self.assertEqual(run(str(xlsx), "-o", str(back)).returncode, 0)
        with (
            src.open(encoding="utf-8", newline="") as original,
            back.open(encoding="utf-8", newline="") as converted,
        ):
            self.assertEqual(list(csv.reader(converted)), list(csv.reader(original)))
        md = self.d / "c.md"
        self.assertEqual(run(str(src), "-o", str(md)).returncode, 0)
        self.assertIn("| name | wert |", md.read_text(encoding="utf-8"))

    def test_json_to_xlsx(self):
        src = self.d / "d.json"
        src.write_text('[{"a": 1, "b": "x"}]', encoding="utf-8")
        out = self.d / "d.xlsx"
        self.assertEqual(run(str(src), "-o", str(out)).returncode, 0)

    def test_xlsx_export_accepts_brackets_in_the_input_filename(self):
        from openpyxl import load_workbook

        src = self.d / "Report [2026].csv"
        _ = src.write_text("Name;Betrag\nAda;12,50\n", encoding="utf-8")
        out = self.d / "report.xlsx"
        result = run(str(src), "-o", str(out))
        self.assertEqual(result.returncode, 0, result.stderr)
        book = load_workbook(out, read_only=True)
        try:
            self.assertEqual(book.sheetnames, ["Report _2026_"])
            self.assertEqual(
                list(book["Report _2026_"].values),
                [("Name", "Betrag"), ("Ada", "12,50")],
            )
        finally:
            book.close()

    def test_xlsx_keeps_imported_strings_literal_and_json_numbers_numeric(self):
        from openpyxl import load_workbook

        for suffix, content, number in (
            ("csv", '=1+2,Value\n=3+4,0042\n#N/A,42\n', "0042"),
            ("json", '[{"=1+2":"=3+4","Value":42},{"=1+2":"#N/A","Value":42}]', 42),
        ):
            with self.subTest(suffix=suffix):
                src = self.d / f"table.{suffix}"
                src.write_text(content, encoding="utf-8")
                out = self.d / f"{suffix}.xlsx"
                result = run(str(src), "-o", str(out))
                self.assertEqual(result.returncode, 0, result.stderr)
                book = load_workbook(out, data_only=False)
                try:
                    sheet = book["table"]
                    for position, value in (("A1", "=1+2"), ("A2", "=3+4"), ("A3", "#N/A")):
                        self.assertEqual(sheet[position].data_type, "s")
                        self.assertEqual(sheet[position].value, value)
                    self.assertEqual(sheet["B2"].value, number)
                finally:
                    book.close()

    def test_image_to_pdf(self):
        from PIL import Image
        img = self.d / "e.png"
        Image.new("RGB", (40, 40), "red").save(img)
        out = self.d / "e.pdf"
        p = run(str(img), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertTrue(out.read_bytes().startswith(b"%PDF"))

    def test_pdf_merge(self):
        from PIL import Image
        outs = []
        for i in range(2):
            img = self.d / f"m{i}.png"
            Image.new("RGB", (20, 20), "blue").save(img)
            pdf = self.d / f"m{i}.pdf"
            self.assertEqual(run(str(img), "-o", str(pdf)).returncode, 0)
            outs.append(str(pdf))
        merged = self.d / "merged.pdf"
        p = run(*outs, "-o", str(merged))
        self.assertEqual(p.returncode, 0, p.stderr)
        from pypdf import PdfReader
        self.assertEqual(len(PdfReader(str(merged)).pages), 2)

    def test_no_overwrite_without_flag(self):
        src = self.d / "f.md"
        src.write_text("x\n", encoding="utf-8")
        out = self.d / "f.pdf"
        self.assertEqual(run(str(src), "-o", str(out)).returncode, 0)
        p = run(str(src), "-o", str(out))
        self.assertNotEqual(p.returncode, 0)

    def test_target_created_during_conversion_is_preserved(self):
        out = self.d / "result.txt"

        def write_conversion(_inputs, temporary_output, _sheet):
            temporary_output.write_bytes(b"converted")
            out.write_bytes(b"concurrent")

        with (
            patch.object(format_convert, "_write_conversion", write_conversion),
            self.assertRaises(SystemExit) as error,
        ):
            format_convert.convert([], out)
        self.assertEqual(error.exception.code, 2)
        self.assertEqual(out.read_bytes(), b"concurrent")
        self.assertEqual(list(self.d.iterdir()), [out])

    def test_unsupported_refused(self):
        src = self.d / "g.mp4"
        src.write_bytes(b"fake")
        p = run(str(src), "-o", str(self.d / "g.pdf"))
        self.assertNotEqual(p.returncode, 0)

    def test_bad_route_refused(self):
        src = self.d / "h.png"
        from PIL import Image
        Image.new("RGB", (10, 10), "green").save(src)
        p = run(str(src), "-o", str(self.d / "h.xlsx"))
        self.assertNotEqual(p.returncode, 0)

    def test_html_to_pdf_and_txt(self):
        src = self.d / "i.html"
        src.write_text("<html><body><h1>Hi</h1><p>A &amp; B</p></body></html>", encoding="utf-8")
        pdf = self.d / "i.pdf"
        self.assertEqual(run(str(src), "-o", str(pdf)).returncode, 0)
        self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
        txt = self.d / "i.txt"
        self.assertEqual(run(str(src), "-o", str(txt)).returncode, 0)
        content = txt.read_text(encoding="utf-8")
        self.assertIn("Hi", content)
        self.assertIn("A & B", content)

    def test_html_and_htm_to_docx(self):
        from docx import Document

        listing = run("--list")
        self.assertEqual(listing.returncode, 0, listing.stderr)
        matrix = json.loads(listing.stdout)["inputs"]
        for suffix in (".html", ".htm"):
            with self.subTest(suffix=suffix):
                self.assertIn(".docx", matrix[suffix])
                src = self.d / f"input{suffix}"
                src.write_text("<h1>Übersicht</h1><p>A &amp; B</p>", encoding="utf-8")
                out = self.d / f"{suffix[1:]}.docx"
                result = run(str(src), "-o", str(out))
                self.assertEqual(result.returncode, 0, result.stderr)
                self.assertEqual(
                    [paragraph.text for paragraph in Document(str(out)).paragraphs],
                    ["Übersicht", "A & B"],
                )

    def test_xlsx_to_pdf_and_md(self):
        import openpyxl
        src = self.d / "j.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.append(["n", "w"])
        ws.append(["a", 1])
        wb.save(str(src))
        pdf = self.d / "j.pdf"
        self.assertEqual(run(str(src), "-o", str(pdf)).returncode, 0)
        self.assertTrue(pdf.read_bytes().startswith(b"%PDF"))
        md = self.d / "j.md"
        self.assertEqual(run(str(src), "-o", str(md)).returncode, 0)
        self.assertIn("| n | w |", md.read_text(encoding="utf-8"))

    def test_docx_to_pdf(self):
        import docx
        src = self.d / "k.docx"
        doc = docx.Document()
        doc.add_heading("Titel", level=1)
        doc.add_paragraph("Inhalt")
        doc.save(str(src))
        out = self.d / "k.pdf"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertTrue(out.read_bytes().startswith(b"%PDF"))

    def test_single_pdf_copy(self):
        from pypdf import PdfReader, PdfWriter

        one = self.d / "l.pdf"
        writer = PdfWriter()
        writer.add_blank_page(width=100, height=100)
        writer.add_metadata({"/Title": "Quarterly report"})
        writer.add_outline_item("Section 1", 0)
        writer.write(one)
        copy = self.d / "l-copy.pdf"
        p = run(str(one), "-o", str(copy))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(copy.read_bytes(), one.read_bytes())
        self.assertEqual(len(PdfReader(copy).pages), 1)

    def test_sheet_select(self):
        import openpyxl
        src = self.d / "m.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Erstes"
        ws.append(["x"])
        ws2 = wb.create_sheet("Zweites")
        ws2.append(["n", "w"])
        ws2.append(["a", 1])
        wb.save(str(src))
        out = self.d / "m.md"
        p = run(str(src), "-o", str(out), "--sheet", "Zweites")
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("| n | w |", out.read_text(encoding="utf-8"))

    def test_list_sheets_and_export_selected_sheet(self):
        import openpyxl
        from openpyxl.chart import BarChart, Reference

        src = self.d / "sheets.xlsx"
        wb = openpyxl.Workbook()
        overview = wb.active
        assert overview is not None
        overview.title = "Übersicht"
        detail = wb.create_sheet("Daten 2026")
        detail.append(["Name", "Notiz"])
        detail.append(["Ada", "Komma, und\nZeilenumbruch"])
        detail.append([None, 12.5])
        chart = BarChart()
        chart.add_data(Reference(detail, min_col=2, min_row=3, max_row=3))
        wb.create_chartsheet("Diagramm").add_chart(chart)
        wb.save(src)

        listing = run(str(src), "--list-sheets")
        self.assertEqual(listing.returncode, 0, listing.stderr)
        self.assertEqual(json.loads(listing.stdout), ["Übersicht", "Daten 2026"])
        out = self.d / "sheets.csv"
        export = run(str(src), "-o", str(out), "--sheet", "Daten 2026")
        self.assertEqual(export.returncode, 0, export.stderr)
        with out.open(encoding="utf-8", newline="") as stream:
            self.assertEqual(list(csv.reader(stream)), [
                ["Name", "Notiz"], ["Ada", "Komma, und\nZeilenumbruch"], ["", "12.5"],
            ])

    def test_missing_sheet_preserves_existing_destination(self):
        import openpyxl
        src = self.d / "sheets.xlsx"
        openpyxl.Workbook().save(src)
        out = self.d / "sheets.csv"
        out.write_text("original", encoding="utf-8")
        result = run(str(src), "-o", str(out), "--overwrite", "--sheet", "Fehlt")
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn("Fehlt", result.stderr)
        self.assertNotIn("Traceback", result.stderr)
        self.assertEqual(out.read_text(encoding="utf-8"), "original")

    # German Excel "CSV (Trennzeichen-getrennt)": ';' as separator, ',' as decimal mark, often Windows-1252.
    def test_csv_excel_de_semicolon_utf8(self):
        src = self.d / "de.csv"
        src.write_bytes("﻿Name;Betrag;Ort\nMüller;12,50;Köln\n".encode())
        out = self.d / "de.md"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        md = out.read_text(encoding="utf-8")
        self.assertIn("| Name | Betrag | Ort |", md)
        self.assertIn("| Müller | 12,50 | Köln |", md)

    def test_csv_excel_de_cp1252(self):
        src = self.d / "ansi.csv"
        src.write_bytes("Name;Ort\r\nSchäfer;Gießen\r\n".encode("cp1252"))
        out = self.d / "ansi.md"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("| Schäfer | Gießen |", out.read_text(encoding="utf-8"))

    def test_csv_semicolon_after_multiline_quoted_header(self):
        from openpyxl import load_workbook

        src = self.d / "multiline.csv"
        src.write_bytes(b'"Titel\r\nFortsetzung";Wert\r\nAlpha;42\r\n')
        out = self.d / "multiline.xlsx"
        result = run(str(src), "-o", str(out))
        self.assertEqual(result.returncode, 0, result.stderr)
        workbook = load_workbook(out)
        try:
            self.assertEqual(
                list(workbook["multiline"].values),
                [("Titel\r\nFortsetzung", "Wert"), ("Alpha", "42")],
            )
        finally:
            workbook.close()

    def test_csv_utf16_refused_cleanly(self):
        src = self.d / "u16.csv"
        src.write_bytes("Name;Ort\r\nA;B\r\n".encode("utf-16"))
        p = run(str(src), "-o", str(self.d / "u16.md"))
        self.assertEqual(p.returncode, 2)
        self.assertIn("FEHLER", p.stderr)
        self.assertNotIn("Traceback", p.stderr)
        self.assertFalse((self.d / "u16.md").exists())

    def test_csv_comma_with_quoted_semicolon_stays_comma(self):
        src = self.d / "q.csv"
        src.write_text('"Name; Vorname","Notiz; kurz; lang",Ort\n"Do; Trung","x; y",Berlin\n', encoding="utf-8")
        out = self.d / "q.md"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        md = out.read_text(encoding="utf-8")
        self.assertIn("| Name; Vorname | Notiz; kurz; lang | Ort |", md)
        self.assertIn("| Do; Trung | x; y | Berlin |", md)

    def test_csv_single_column_keeps_semicolons_in_data(self):
        src = self.d / "one.csv"
        src.write_text("Notiz\nerst a; dann b\n", encoding="utf-8")
        out = self.d / "one.md"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("| erst a; dann b |", out.read_text(encoding="utf-8"))


class JsonTableShapeTests(unittest.TestCase):
    def test_json_non_record_rows_fail_without_partial_output(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for index, payload in enumerate(([1, 2, 3], [{"a": 1}, 2], "text", None, True, 5, [{"a": 1}, None])):
                with self.subTest(payload=payload):
                    source = root / f"invalid-{index}.json"
                    source.write_text(json.dumps(payload), encoding="utf-8")
                    output = root / f"invalid-{index}.md"
                    result = run(str(source), "-o", str(output))
                    self.assertEqual(result.returncode, 2, result.stderr)
                    self.assertIn("Objekt", result.stderr)
                    self.assertNotIn("Traceback", result.stderr)
                    self.assertFalse(output.exists())
            self.assertTrue(all(path.suffix == ".json" for path in root.iterdir()))

    def test_json_invalid_shape_preserves_existing_targets_on_overwrite(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "mixed.json"
            source.write_text('[{"name":"Ada"},"discarded"]', encoding="utf-8")
            for suffix in (".md", ".txt", ".xlsx"):
                with self.subTest(suffix=suffix):
                    output = root / ("existing" + suffix)
                    output.write_bytes(b"existing destination must survive")
                    result = run(str(source), "-o", str(output), "--overwrite")
                    self.assertEqual(result.returncode, 2, result.stderr)
                    self.assertEqual(output.read_bytes(), b"existing destination must survive")

    def test_json_single_record_and_record_list_still_convert(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for index, payload in enumerate(({"name": "Ada", "score": 1}, [{"name": "Ada", "score": 1}, {"name": "Lin"}])):
                with self.subTest(payload=payload):
                    source = root / f"records-{index}.json"
                    source.write_text(json.dumps(payload), encoding="utf-8")
                    output = root / f"records-{index}.md"
                    result = run(str(source), "-o", str(output))
                    self.assertEqual(result.returncode, 0, result.stderr)
                    text = output.read_text(encoding="utf-8")
                    self.assertIn("| name | score |", text)
                    self.assertIn("| Ada | 1 |", text)
                    if isinstance(payload, list):
                        self.assertIn("| Lin |  |", text)

    def test_json_nonfinite_numbers_fail_at_any_depth_without_committing_output(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for token in ("NaN", "Infinity", "-Infinity", "1e999"):
                for template in ('{"value":TOKEN}', '{"nested":{"values":[TOKEN]}}'):
                    with self.subTest(token=token, template=template):
                        source = root / "nonfinite.json"
                        source.write_text(template.replace("TOKEN", token), encoding="utf-8")
                        fresh = root / "fresh.xlsx"
                        result = run(str(source), "-o", str(fresh))
                        self.assertEqual(result.returncode, 2, result.stderr)
                        self.assertIn("nicht endliche Zahl", result.stderr)
                        self.assertNotIn("Traceback", result.stderr)
                        self.assertFalse(fresh.exists())
                        existing = root / "existing.md"
                        existing.write_bytes(b"existing destination must survive")
                        result = run(str(source), "-o", str(existing), "--overwrite")
                        self.assertEqual(result.returncode, 2, result.stderr)
                        self.assertEqual(existing.read_bytes(), b"existing destination must survive")
                        self.assertEqual(set(root.iterdir()), {source, existing})


if __name__ == "__main__":
    unittest.main()

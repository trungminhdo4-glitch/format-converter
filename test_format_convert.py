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
    _directory: Path | None = None

    def setUp(self) -> None:
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self._directory = Path(tmp.name)

    @property
    def d(self) -> Path:
        directory = self._directory
        assert directory is not None
        return directory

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

    def test_xlsx_export_rejects_oversized_text_without_replacing_output(self) -> None:
        oversized = "x" * 32_768
        cases = (
            ("csv", f"{oversized}\nvalue\n", "A1"),
            ("json", json.dumps({"name": "example", "notes": oversized}), "B2"),
        )
        out = self.d / "existing.xlsx"
        _ = out.write_bytes(b"original destination")
        for suffix, content, cell in cases:
            with self.subTest(suffix=suffix, cell=cell):
                src = self.d / f"too-long.{suffix}"
                _ = src.write_text(content, encoding="utf-8")
                result = run(str(src), "-o", str(out), "--overwrite")
                self.assertEqual(result.returncode, 2, result.stderr)
                self.assertIn(cell, result.stderr)
                self.assertIn("32767", result.stderr)
                self.assertEqual(out.read_bytes(), b"original destination")

    def test_xlsx_export_preserves_text_at_the_length_limit(self) -> None:
        value = "x" * 32_766 + "z"
        src = self.d / "limit.csv"
        _ = src.write_text(f"name\n{value}\n", encoding="utf-8")
        xlsx = self.d / "limit.xlsx"
        result = run(str(src), "-o", str(xlsx))
        self.assertEqual(result.returncode, 0, result.stderr)
        back = self.d / "roundtrip.csv"
        result = run(str(xlsx), "-o", str(back))
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(back.read_text(encoding="utf-8"), f"name\n{value}\n")

    def test_json_rejects_non_tabular_shapes_without_replacing_output(self):
        cases = [42, None, "text", [1, 2], [{"a": 1}, "extra"],
                 {"a": {"nested": 1}}, {"a": [1, 2]},
                 {"a": float("nan")}, {"a": float("inf")}]
        src = self.d / "invalid-table.json"
        for data in cases:
            for suffix in (".md", ".txt", ".xlsx", ".csv", ".jsonl"):
                with self.subTest(data=data, suffix=suffix):
                    src.write_text(json.dumps(data), encoding="utf-8")
                    out = self.d / ("existing" + suffix)
                    out.write_bytes(b"preserve this output")
                    result = run(str(src), "-o", str(out), "--overwrite")
                    self.assertEqual(result.returncode, 2, result.stderr)
                    self.assertIn("JSON", result.stderr)
                    self.assertNotIn("Traceback", result.stderr)
                    self.assertEqual(out.read_bytes(), b"preserve this output")
                    self.assertEqual(set(self.d.iterdir()), {src, out})
                    out.unlink()

    def test_json_flat_records_preserve_values_and_column_order(self):
        src = self.d / "records.json"
        src.write_text('[{"b":true,"a":null},{"c":2.5,"b":false}]', encoding="utf-8")
        self.assertEqual(
            format_convert.read_table(src, ".json"),
            (["b", "a", "c"], [[True, None, ""], [False, "", 2.5]]),
        )
        src.write_text('{"value":42}', encoding="utf-8")
        self.assertEqual(format_convert.read_table(src, ".json"), (["value"], [[42]]))
        src.write_text('[]', encoding="utf-8")
        self.assertEqual(format_convert.read_table(src, ".json"), ([], []))

    def test_markdown_keeps_pipes_and_line_breaks_inside_cells(self) -> None:
        src = self.d / "cells.csv"
        _ = src.write_bytes(
            b'"Heading|one",Note\r\n"a\\|b","line 1\r\nline 2\rline 3\n<text> &"\r\n'
        )
        md = self.d / "cells.md"
        result = run(str(src), "-o", str(md))
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(
            md.read_text(encoding="utf-8").splitlines(),
            [
                "| Heading&#124;one | Note |",
                "| --- | --- |",
                "| a&#92;&#124;b | line 1<br>line 2<br>line 3<br>&lt;text&gt; &amp; |",
            ],
        )

    def test_plain_text_table_is_unchanged(self) -> None:
        src = self.d / "cells.csv"
        _ = src.write_bytes(b'"Heading|one",Note\n"a|b","line 1\nline 2"\n')
        txt = self.d / "cells.txt"
        result = run(str(src), "-o", str(txt))
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(
            txt.read_text(encoding="utf-8"),
            "| Heading|one | Note |\n| --- | --- |\n| a|b | line 1\nline 2 |\n",
        )

    def test_markdown_shows_backticks_literally_inside_a_cell(self) -> None:
        cases = {
            "Prefix `R&D` suffix": "Prefix &#96;R&amp;D&#96; suffix",
            "`a|b` and ``one ` two``": (
                "&#96;a&#124;b&#96; and &#96;&#96;one &#96; two&#96;&#96;"
            ),
            "`line 1\r\nline 2`": "&#96;line 1<br>line 2&#96;",
            # GFM review: an odd number of backslashes escapes only the first
            # backtick, so the rest of the run still opened a code span that
            # displayed the HTML entities verbatim.
            "\\```a&b``": "&#92;&#96;&#96;&#96;a&amp;b&#96;&#96;",
            "x \\```a|b`` y": "x &#92;&#96;&#96;&#96;a&#124;b&#96;&#96; y",
            "\\\\\\```a<b``": "&#92;&#92;&#92;&#96;&#96;&#96;a&lt;b&#96;&#96;",
            "\\\\```a&b``": "&#92;&#92;&#96;&#96;&#96;a&amp;b&#96;&#96;",
            "C:\\Temp \\\\server": "C:\\Temp &#92;\\server",
        }
        for content, expected in cases.items():
            with self.subTest(content=content):
                self.assertEqual(format_convert.markdown_cell(content), expected)

    def test_markdown_cell_never_opens_a_code_span(self) -> None:
        for slashes in range(5):
            for opener in range(1, 4):
                for closer in range(1, 4):
                    content = "\\" * slashes + "`" * opener + "a&b|c" + "`" * closer
                    with self.subTest(content=content):
                        cell = format_convert.markdown_cell(content)
                        self.assertNotIn("`", cell)
                        self.assertNotIn("\\", cell)
                        self.assertNotIn("|", cell)

    def test_markdown_cell_keeps_emphasis_links_and_strikethrough_literal(self) -> None:
        # GFM review (markdown-it-py 4.2.0, table + strikethrough): these
        # rendered as <em>, <strong>, <s>, <a> and <img> instead of text.
        cases = {
            "*a* _b_": "&#42;a&#42; &#95;b&#95;",
            "**www.x.de**": "&#42;&#42;www.x.de&#42;&#42;",
            "~~old~~": "&#126;&#126;old&#126;&#126;",
            "[x](u) ![i](u)": "&#91;x&#93;(u) !&#91;i&#93;(u)",
            "\\*a\\*": "&#92;&#42;a&#92;&#42;",
            "snake_case :smile:": "snake&#95;case :smile:",
        }
        for content, expected in cases.items():
            with self.subTest(content=content):
                self.assertEqual(format_convert.markdown_cell(content), expected)

    def test_markdown_cell_property_inert_and_round_trips(self) -> None:
        # Seeded fuzzing without a renderer: every Markdown-active character
        # is an entity, a remaining backslash escapes nothing, and decoding
        # the entities gives back the cell text.
        import html
        import random
        import re

        alphabet = list("ab 1*_[]`|\\<>&~!():#-") + [
            ":smile:", "\n", "\r\n", "\r", "&amp;", "&#42;", "](u)", "![",
            "**", "__", "~~", "www.x.de", "\U0001F600",
        ]
        rnd = random.Random(20261123)
        for _ in range(9000):
            content = "".join(rnd.choice(alphabet) for _ in range(rnd.randint(0, 10)))
            cell = format_convert.markdown_cell(content)
            for char in "*_~[]`|\n\r":
                self.assertNotIn(char, cell, content)
            self.assertIsNone(re.search(r"\\[!-/:-@\[-`{-~]", cell), content)
            expected = content.replace("\r\n", "\n").replace("\r", "\n")
            self.assertEqual(html.unescape(cell.replace("<br>", "\n")), expected)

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

    def test_html_scripts_and_styles_are_not_text(self):
        src = self.d / "page.html"
        src.write_text(
            "<head><style>p{color:red}</style><SCRIPT>var x = '<p>code</p>';</SCRIPT></head>"
            "<body><p>Vorher</p><script type='module'>run()</script><p>Nachher</p></body>",
            encoding="utf-8",
        )
        txt = self.d / "page.txt"
        self.assertEqual(run(str(src), "-o", str(txt)).returncode, 0)
        self.assertEqual(txt.read_text(encoding="utf-8").split(), ["Vorher", "Nachher"])

    def test_html_inline_tags_do_not_split_lines(self):
        cases = {
            "<p>Hallo <b>Welt</b>!</p><p>Neu</p>": "Hallo Welt!\nNeu",
            "<p>Zeile\n   im   Quelltext</p>": "Zeile im Quelltext",
            "a<br>b<ul><li>c</li><li><a href='x'>d</a>e</li></ul>": "a\nb\nc\nde",
            "<table><tr><td>1</td><td>2</td></tr></table>": "1\n2",
            "<pre>x\n  y</pre>z": "x\n  y\nz",
            "<p>H<sub>2</sub>O<!-- c --> ist<script>f()</script> nass</p>": "H2O ist nass",
            "<p>10&nbsp;km</p>": "10\u00a0km",
            "<p>A</p>AT&T": "A\nAT&T",  # the parser holds back a trailing & until it is closed
        }
        for i, (html, expected) in enumerate(cases.items()):
            with self.subTest(html=html):
                src, txt = self.d / f"inline{i}.html", self.d / f"inline{i}.txt"
                src.write_text(html, encoding="utf-8")
                self.assertEqual(run(str(src), "-o", str(txt)).returncode, 0)
                self.assertEqual(txt.read_text(encoding="utf-8").strip(), expected)

    def test_crlf_text_keeps_single_line_ends(self):
        src, out = self.d / "crlf.txt", self.d / "crlf.md"
        src.write_bytes(b"a\r\nb\r\n")
        self.assertEqual(run(str(src), "-o", str(out)).returncode, 0)
        self.assertEqual(out.read_bytes().replace(b"\r\n", b"\n"), b"a\nb\n")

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
        sheet = wb.active
        assert sheet is not None
        sheet.append(["n", "w"])
        sheet.append(["a", 1])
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

    def test_sheet_on_non_xlsx_does_not_write_output(self) -> None:
        src = self.d / "source.csv"
        _ = src.write_text("name,score\nAda,10\n", encoding="utf-8")
        out = self.d / "result.xlsx"
        result = run(str(src), "-o", str(out), "--sheet", "Report")
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertIn("--sheet", result.stderr)
        self.assertFalse(out.exists())

    def test_sheet_select(self):
        import openpyxl
        src = self.d / "m.xlsx"
        wb = openpyxl.Workbook()
        sheet = wb.active
        assert sheet is not None
        sheet.title = "Erstes"
        sheet.append(["x"])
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

    def test_csv_delimiter_uses_first_logical_record(self):
        from format_convert import read_table

        cases = [
            ('"Name\ncontinued";Amount\nAlice;12,50\n', ["Name\ncontinued", "Amount"], ["Alice", "12,50"]),
            ('"Name\r\ncontinued"\tAmount\r\nAlice\t12,50\r\n', ["Name\r\ncontinued", "Amount"], ["Alice", "12,50"]),
            ('Name;Amount\rAlice;12,50, EUR\r', ["Name", "Amount"], ["Alice", "12,50, EUR"]),
        ]
        for contents, header, row in cases:
            with self.subTest(contents=contents):
                src = self.d / "records.csv"
                src.write_bytes(contents.encode("utf-8"))
                self.assertEqual(read_table(src, ".csv"), (header, [row]))


    def test_csv_ignores_blank_preamble_but_preserves_later_empty_rows(self) -> None:
        src = self.d / "preamble.csv"
        _ = src.write_bytes(
            b'\xef\xbb\xbf\r\n\n"Name\r\ncontinued";Amount\r\n\r\nAda;12,50\r\n'
        )
        self.assertEqual(
            format_convert.read_table(src, ".csv"),
            (["Name\r\ncontinued", "Amount"], [[], ["Ada", "12,50"]]),
        )

    def test_csv_preserves_quoted_empty_record_and_handles_only_blank_lines(self) -> None:
        src = self.d / "empty.csv"
        _ = src.write_bytes(b'\r\n""\r\nvalue\r\n')
        self.assertEqual(format_convert.read_table(src, ".csv"), ([""], [["value"]]))
        _ = src.write_bytes(b'\r\n\n\r')
        self.assertEqual(format_convert.read_table(src, ".csv"), ([], []))

    def test_csv_quote_only_opens_at_start_of_field(self):
        from format_convert import read_table

        cases = [
            ('Display "name;City\nAlice;Berlin\n', ['Display "name', "City"]),
            ('Id;"Label ""with"" commas, a, b, c";City\r\n1;Plain;Berlin\r\n',
             ["Id", 'Label "with" commas, a, b, c', "City"]),
        ]
        for contents, header in cases:
            with self.subTest(contents=contents):
                src = self.d / "quoted-header.csv"
                src.write_bytes(contents.encode("utf-8"))
                self.assertEqual(read_table(src, ".csv")[0], header)

    def test_csv_single_column_keeps_semicolons_in_data(self):
        src = self.d / "one.csv"
        src.write_text("Notiz\nerst a; dann b\n", encoding="utf-8")
        out = self.d / "one.md"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn("| erst a; dann b |", out.read_text(encoding="utf-8"))

    def test_invalid_json_preserves_existing_output(self) -> None:
        source = self.d / "bad.json"
        out = self.d / "result.md"
        _ = out.write_text("original", encoding="utf-8")
        for payload, diagnostic in ((b'{"key":', "Zeile 1, Spalte 8"), (b'"\xff"', "UTF-8")):
            with self.subTest(diagnostic=diagnostic):
                _ = source.write_bytes(payload)
                result = run(str(source), "-o", str(out), "--overwrite")
                self.assertEqual(result.returncode, 2, result.stderr)
                self.assertIn(source.name, result.stderr)
                self.assertIn(diagnostic, result.stderr)
                self.assertNotIn("Traceback", result.stderr)
                self.assertEqual(out.read_text(encoding="utf-8"), "original")

    def test_csv_to_json_and_jsonl_preserves_literal_strings_and_empty_tables(self) -> None:
        src = self.d / "de-export.csv"
        _ = src.write_bytes("Name;Code;Formel\r\nMüller;0042;=1+2\r\n".encode("cp1252"))
        json_out = self.d / "de-export.json"
        jsonl_out = self.d / "de-export.jsonl"
        self.assertEqual(run(str(src), "-o", str(json_out)).returncode, 0)
        self.assertEqual(run(str(src), "-o", str(jsonl_out)).returncode, 0)
        expected = [{"Name": "Müller", "Code": "0042", "Formel": "=1+2"}]
        self.assertEqual(json.loads(json_out.read_text(encoding="utf-8")), expected)
        self.assertEqual(
            [json.loads(line) for line in jsonl_out.read_text(encoding="utf-8").splitlines()],
            expected,
        )

        empty_csv = self.d / "empty.csv"
        _ = empty_csv.write_text("", encoding="utf-8")
        empty_json = self.d / "empty.json"
        empty_jsonl = self.d / "empty.jsonl"
        self.assertEqual(run(str(empty_csv), "-o", str(empty_json)).returncode, 0)
        self.assertEqual(run(str(empty_csv), "-o", str(empty_jsonl)).returncode, 0)
        self.assertEqual(json.loads(empty_json.read_text(encoding="utf-8")), [])
        self.assertEqual(empty_jsonl.read_text(encoding="utf-8"), "")

    def test_json_jsonl_and_csv_interoperability_and_pdf_table_export(self) -> None:
        records = [
            {"name": "Ada", "score": 98.5, "active": True, "note": None},
            {"name": "Lin", "score": 100, "extra": "ok"},
        ]
        json_src = self.d / "input.json"
        _ = json_src.write_text(json.dumps(records), encoding="utf-8")

        jsonl_mid = self.d / "mid.jsonl"
        res_jsonl = run(str(json_src), "-o", str(jsonl_mid))
        self.assertEqual(res_jsonl.returncode, 0, res_jsonl.stderr)
        json_roundtrip = self.d / "roundtrip.json"
        res_json = run(str(jsonl_mid), "-o", str(json_roundtrip))
        self.assertEqual(res_json.returncode, 0, res_json.stderr)
        self.assertEqual(json.loads(json_roundtrip.read_text(encoding="utf-8")), records)

        csv_out = self.d / "from-jsonl.csv"
        res_csv = run(str(jsonl_mid), "-o", str(csv_out))
        self.assertEqual(res_csv.returncode, 0, res_csv.stderr)
        with csv_out.open(encoding="utf-8", newline="") as stream:
            self.assertEqual(
                list(csv.reader(stream)),
                [
                    ["name", "score", "active", "note", "extra"],
                    ["Ada", "98.5", "True", "", ""],
                    ["Lin", "100", "", "", "ok"],
                ],
            )

        for tabular in (json_src, jsonl_mid, csv_out):
            pdf_out = self.d / f"{tabular.stem}.pdf"
            res_pdf = run(str(tabular), "-o", str(pdf_out))
            self.assertEqual(res_pdf.returncode, 0, res_pdf.stderr)
            self.assertTrue(pdf_out.read_bytes().startswith(b"%PDF"))

    def test_xlsx_to_json_and_jsonl_supports_sheet_selection_and_dates(self) -> None:
        import datetime as dt

        import openpyxl

        xlsx = self.d / "book.xlsx"
        wb = openpyxl.Workbook()
        first = wb.active
        assert first is not None
        first.title = "Roh"
        first.append(["ignore"])
        report = wb.create_sheet("Auswertung")
        report.append(["Kunde", "Datum", "Betrag", "Aktiv"])
        report.append(["Müller", dt.date(2026, 12, 3), 49.95, True])
        report.append(["Bäcker", None, 0, False])
        wb.save(xlsx)

        json_out = self.d / "report.json"
        res = run(str(xlsx), "-o", str(json_out), "--sheet", "Auswertung")
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertEqual(
            json.loads(json_out.read_text(encoding="utf-8")),
            [
                {
                    "Kunde": "Müller",
                    "Datum": "2026-12-03T00:00:00",
                    "Betrag": 49.95,
                    "Aktiv": True,
                },
                {"Kunde": "Bäcker", "Datum": "", "Betrag": 0, "Aktiv": False},
            ],
        )
        self.assertEqual(
            format_convert.table_to_records(["Tag"], [[dt.date(2026, 12, 3)]]),
            [{"Tag": "2026-12-03"}],
        )

    def test_table_to_json_rejects_duplicate_empty_or_overflow_columns_safely(self) -> None:
        out = self.d / "target.json"
        _ = out.write_text('[{"keep": true}]\n', encoding="utf-8")
        bad_csvs = (
            ("dup.csv", "Name,Name\nAda,Lin\n", "Doppelter Spaltenname"),
            ("empty-col.csv", "Name,\nAda,1\n", "Leerer Spaltenname"),
            ("overflow.csv", "Name,Score\nAda,10,EXTRA\n", "mehr Spalten"),
        )
        for filename, content, expected_msg in bad_csvs:
            with self.subTest(filename=filename):
                src = self.d / filename
                _ = src.write_text(content, encoding="utf-8")
                res = run(str(src), "-o", str(out), "--overwrite")
                self.assertEqual(res.returncode, 2, res.stderr)
                self.assertIn(expected_msg, res.stderr)
                self.assertNotIn("Traceback", res.stderr)
                self.assertEqual(out.read_text(encoding="utf-8"), '[{"keep": true}]\n')

    def test_invalid_jsonl_reports_line_and_preserves_existing_output(self) -> None:
        source = self.d / "bad.jsonl"
        out = self.d / "existing.csv"
        _ = out.write_text("keep\n1\n", encoding="utf-8")
        cases = (
            (b'{"a": 1}\n\n{"a":\n', "Zeile 3"),
            (b'{"a": 1}\n[1, 2]\n', "Zeile 2 muss ein Objekt sein"),
            (b'{"a": {"nested": 1}}\n', "Zeile 1 enthaelt einen verschachtelten Zellwert"),
            (b'{"a": NaN}\n', "Zeile 1 enthaelt eine nicht endliche Zahl"),
            (b'\xff\n', "UTF-8"),
        )
        for payload, diagnostic in cases:
            with self.subTest(diagnostic=diagnostic):
                _ = source.write_bytes(payload)
                res = run(str(source), "-o", str(out), "--overwrite")
                self.assertEqual(res.returncode, 2, res.stderr)
                self.assertIn(diagnostic, res.stderr)
                self.assertNotIn("Traceback", res.stderr)
                self.assertEqual(out.read_text(encoding="utf-8"), "keep\n1\n")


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
                        # Flat values name the nonfinite number; nested containers are
                        # refused first as nested cell values (upstream #9 semantics).
                        expected = "nicht endliche Zahl" if template == '{"value":TOKEN}' else "verschachtelten Zellwert"
                        self.assertIn(expected, result.stderr)
                        self.assertNotIn("Traceback", result.stderr)
                        self.assertFalse(fresh.exists())
                        existing = root / "existing.md"
                        existing.write_bytes(b"existing destination must survive")
                        result = run(str(source), "-o", str(existing), "--overwrite")
                        self.assertEqual(result.returncode, 2, result.stderr)
                        self.assertEqual(existing.read_bytes(), b"existing destination must survive")
                        self.assertEqual(set(root.iterdir()), {source, existing})


class TabularJsonAndImageMergeTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_matrix_includes_tabular_json_csv_pdf_routes(self):
        p = run("--list")
        self.assertEqual(p.returncode, 0, p.stderr)
        inputs = json.loads(p.stdout)["inputs"]
        self.assertIn(".json", inputs[".csv"])
        self.assertIn(".pdf", inputs[".csv"])
        self.assertIn(".csv", inputs[".json"])
        self.assertIn(".pdf", inputs[".json"])
        self.assertIn(".json", inputs[".xlsx"])

    def test_csv_to_json_and_back_preserves_german_values_and_short_rows(self):
        src = self.d / "daten.csv"
        src.write_bytes("Name;Betrag;Code\nMüller;12,50;0042\nAda;9,00\n".encode())
        out_json = self.d / "daten.json"
        p = run(str(src), "-o", str(out_json))
        self.assertEqual(p.returncode, 0, p.stderr)
        records = json.loads(out_json.read_text(encoding="utf-8"))
        self.assertEqual(
            records,
            [
                {"Name": "Müller", "Betrag": "12,50", "Code": "0042"},
                {"Name": "Ada", "Betrag": "9,00", "Code": ""},
            ],
        )
        back_csv = self.d / "daten-back.csv"
        p2 = run(str(out_json), "-o", str(back_csv))
        self.assertEqual(p2.returncode, 0, p2.stderr)
        with back_csv.open(encoding="utf-8", newline="") as stream:
            self.assertEqual(
                list(csv.reader(stream)),
                [
                    ["Name", "Betrag", "Code"],
                    ["Müller", "12,50", "0042"],
                    ["Ada", "9,00", ""],
                ],
            )

    def test_csv_to_json_refuses_duplicate_empty_headers_and_wide_rows_atomically(self):
        cases = (
            ("dup.csv", "Name,Name\nAda,Lin\n", "Doppelter Spaltenname"),
            ("blank.csv", "Name,\nAda,1\n", "Leerer Spaltenname"),
            ("wide.csv", "Name,Wert\nAda,1,EXTRA\n", "mehr Spalten"),
        )
        for filename, content, expected_msg in cases:
            with self.subTest(filename=filename):
                src = self.d / filename
                src.write_text(content, encoding="utf-8")
                out = self.d / f"{src.stem}.json"
                out.write_text('{"keep": true}', encoding="utf-8")
                p = run(str(src), "-o", str(out), "--overwrite")
                self.assertEqual(p.returncode, 2, p.stderr)
                self.assertIn(expected_msg, p.stderr)
                self.assertNotIn("Traceback", p.stderr)
                self.assertEqual(out.read_text(encoding="utf-8"), '{"keep": true}')

    def test_xlsx_to_json_with_sheet_selection_dates_and_numbers(self):
        import datetime

        import openpyxl

        src = self.d / "report.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.title = "Ignorieren"
        ws.append(["X"])
        ws2 = wb.create_sheet("Umsatz 2026")
        ws2.append(["Name", "Betrag", "Aktiv", "Datum", "Notiz"])
        ws2.append(["Ada", 42.5, True, datetime.date(2026, 12, 9), None])
        ws2.append(["Lin", 10, False, datetime.datetime(2026, 12, 9, 14, 30), "OK"])
        wb.save(str(src))

        out = self.d / "umsatz.json"
        p = run(str(src), "-o", str(out), "--sheet", "Umsatz 2026")
        self.assertEqual(p.returncode, 0, p.stderr)
        records = json.loads(out.read_text(encoding="utf-8"))
        self.assertEqual(
            records,
            [
                {
                    "Name": "Ada",
                    "Betrag": 42.5,
                    "Aktiv": True,
                    "Datum": "2026-12-09T00:00:00",
                    "Notiz": "",
                },
                {
                    "Name": "Lin",
                    "Betrag": 10,
                    "Aktiv": False,
                    "Datum": "2026-12-09T14:30:00",
                    "Notiz": "OK",
                },
            ],
        )

    def test_json_to_csv_handles_sparse_keys_refuses_nested_values_and_empty_array(self):
        src = self.d / "nested.json"
        src.write_text(json.dumps([{"id": 1, "tags": ["a", "b"]}]), encoding="utf-8")
        refused = self.d / "nested.csv"
        p = run(str(src), "-o", str(refused))
        self.assertEqual(p.returncode, 2, p.stderr)
        self.assertIn("verschachtelten Zellwert", p.stderr)
        self.assertFalse(refused.exists())

        src.write_text(json.dumps([{"id": 1, "name": "Ada"}, {"id": 2, "extra": None}]), encoding="utf-8")
        out = self.d / "sparse.csv"
        p = run(str(src), "-o", str(out))
        self.assertEqual(p.returncode, 0, p.stderr)
        with out.open(encoding="utf-8", newline="") as stream:
            rows = list(csv.reader(stream))
        self.assertEqual(rows, [["id", "name", "extra"], ["1", "Ada", ""], ["2", "", ""]])

        empty_src = self.d / "empty.json"
        empty_src.write_text("[]", encoding="utf-8")
        empty_out = self.d / "empty.csv"
        p_empty = run(str(empty_src), "-o", str(empty_out))
        self.assertEqual(p_empty.returncode, 0, p_empty.stderr)
        self.assertEqual(empty_out.read_text(encoding="utf-8"), "")

    def test_csv_and_json_to_pdf(self):
        from pypdf import PdfReader

        csv_src = self.d / "table.csv"
        csv_src.write_text("Name,Score\nAda,100\n", encoding="utf-8")
        csv_pdf = self.d / "table-csv.pdf"
        p1 = run(str(csv_src), "-o", str(csv_pdf))
        self.assertEqual(p1.returncode, 0, p1.stderr)
        self.assertEqual(len(PdfReader(str(csv_pdf)).pages), 1)

        json_src = self.d / "table.json"
        json_src.write_text('[{"Name": "Ada", "Score": 100}]', encoding="utf-8")
        json_pdf = self.d / "table-json.pdf"
        p2 = run(str(json_src), "-o", str(json_pdf))
        self.assertEqual(p2.returncode, 0, p2.stderr)
        self.assertEqual(len(PdfReader(str(json_pdf)).pages), 1)

    def test_multi_image_to_pdf_merge_and_corrupt_image_refusal(self):
        from PIL import Image
        from pypdf import PdfReader

        img1 = self.d / "page1.png"
        img2 = self.d / "page2.jpg"
        img3 = self.d / "page3.jpeg"
        Image.new("RGB", (60, 40), "red").save(img1)
        Image.new("RGB", (40, 60), "green").save(img2)
        Image.new("RGB", (50, 50), "blue").save(img3)

        album = self.d / "album.pdf"
        p = run(str(img1), str(img2), str(img3), "-o", str(album))
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertEqual(len(PdfReader(str(album)).pages), 3)

        corrupt = self.d / "broken.png"
        corrupt.write_bytes(b"not a real png image")
        p_bad = run(str(img1), str(corrupt), "-o", str(album), "--overwrite")
        self.assertEqual(p_bad.returncode, 2, p_bad.stderr)
        self.assertIn("Bild kann nicht gelesen werden", p_bad.stderr)
        self.assertNotIn("Traceback", p_bad.stderr)
        self.assertEqual(len(PdfReader(str(album)).pages), 3)

        p_mixed = run(str(album), str(img1), "-o", str(self.d / "mixed.pdf"))
        self.assertEqual(p_mixed.returncode, 2, p_mixed.stderr)
        self.assertIn("Mehrere Eingaben", p_mixed.stderr)

    def test_need_reports_real_pip_package_names(self):
        import builtins
        import format_convert as fc

        real_import = builtins.__import__
        for mod, expected_pkg in (
            ("reportlab", "reportlab"),
            ("openpyxl", "openpyxl"),
            ("docx", "python-docx"),
            ("PIL", "Pillow"),
            ("pypdf", "pypdf"),
        ):
            def blocked_import(name, *args, _mod=mod, **kwargs):
                if name == _mod:
                    raise ImportError(f"simulated missing {_mod}")
                return real_import(name, *args, **kwargs)

            with self.subTest(mod=mod):
                with fc._capture_context(capture_errors=True):
                    builtins.__import__ = blocked_import
                    try:
                        with self.assertRaises(fc.ConversionError) as ctx:
                            fc.need(mod)
                    finally:
                        builtins.__import__ = real_import
                self.assertIn(f"pip install {expected_pkg}", str(ctx.exception))


if __name__ == "__main__":
    unittest.main()

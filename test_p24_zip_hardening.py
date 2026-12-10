"""Phase 24 ZIP-container hardening: compression methods, duplicate entry names,
resource use before the checks (container size, central directory), re-opening the
file after the check (TOCTOU) and temp cleanup after a refusal. Only small synthetic
files are used."""
import io
import struct
import subprocess
import sys
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path
from unittest import mock

import format_convert

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"


def _docx_bytes(text: str = "hello") -> bytes:
    import docx

    document = docx.Document()
    document.add_paragraph(text)
    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


def _xlsx_bytes(value: str) -> bytes:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["col"])
    ws.append([value])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _recompress(base: bytes, member: str, compress_type: int) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(base))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            ct = compress_type if info.filename == member else zipfile.ZIP_DEFLATED
            dst.writestr(info.filename, src.read(info.filename), compress_type=ct)
    return out.getvalue()


def _empty_entries_zip(count: int) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as zf:
        for i in range(count):
            zf.writestr(f"e{i}", b"")
    return out.getvalue()


class _Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _check(self, path, label="DOCX", **limits):
        with format_convert._capture_context(capture_errors=True):
            return format_convert._check_zip_safety(path, label, **limits)


class CompressionMethodTests(_Base):
    def test_bzip2_and_lzma_entries_are_refused_without_inflating(self):
        # zipfile inflates bzip2/LZMA without an output bound per read call, so the
        # chunked byte count cannot cap memory for them; OOXML only uses stored/deflate.
        for name, ct in (("bzip2", zipfile.ZIP_BZIP2), ("lzma", zipfile.ZIP_LZMA)):
            with self.subTest(method=name):
                path = self.d / f"{name}.docx"
                path.write_bytes(_recompress(_docx_bytes(), "word/document.xml", ct))
                with mock.patch.object(zipfile.ZipFile, "open", side_effect=AssertionError("inflated")):
                    with self.assertRaises(format_convert.ConversionError) as ctx:
                        self._check(path)
                self.assertIn("Kompressionsverfahren", str(ctx.exception))

    def test_cli_refuses_bzip2_docx_and_leaves_no_temp_files(self):
        src = self.d / "in.docx"
        src.write_bytes(_recompress(_docx_bytes(), "word/document.xml", zipfile.ZIP_BZIP2))
        outdir = self.d / "out"
        outdir.mkdir()
        p = subprocess.run(
            [sys.executable, str(CONV), str(src), "-o", str(outdir / "x.txt")],
            capture_output=True, timeout=120, check=False,
        )
        self.assertEqual(p.returncode, 2, p.stderr)
        self.assertNotIn(b"Traceback", p.stderr)
        self.assertEqual(list(outdir.iterdir()), [])


class DuplicateEntryTests(_Base):
    def test_duplicate_entry_names_are_refused(self):
        # Parsers disagree on which copy wins (zipfile: the last one), so the
        # converted content could differ from what Word/Excel show.
        out = io.BytesIO()
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            with zipfile.ZipFile(out, "w") as zf:
                zf.writestr("word/document.xml", b"<a/>")
                zf.writestr("word/document.xml", b"<b/>")
        path = self.d / "dup.docx"
        path.write_bytes(out.getvalue())
        with self.assertRaises(format_convert.ConversionError) as ctx:
            self._check(path)
        self.assertIn("doppelt", str(ctx.exception))


class BeforeParseLimitTests(_Base):
    def test_container_size_is_checked_before_zip_parsing(self):
        path = self.d / "big.xlsx"
        path.write_bytes(_xlsx_bytes("x"))
        with mock.patch.object(format_convert.zipfile, "ZipFile", side_effect=AssertionError("parsed")):
            with self.assertRaises(format_convert.ConversionError) as ctx:
                self._check(path, "XLSX", max_container_bytes=1000)
        self.assertIn("Sicherheitslimit", str(ctx.exception))

    def test_entry_count_is_checked_before_central_directory_is_parsed(self):
        path = self.d / "many.docx"
        path.write_bytes(_empty_entries_zip(50))
        with mock.patch.object(format_convert.zipfile, "ZipFile", side_effect=AssertionError("parsed")):
            with self.assertRaises(format_convert.ConversionError) as ctx:
                self._check(path, max_entries=10)
        self.assertIn("ZIP-Eintraege", str(ctx.exception))

    def test_understated_entry_count_is_bounded_by_central_directory_size(self):
        blob = bytearray(_empty_entries_zip(50))
        eocd = blob.rfind(b"PK\x05\x06")
        struct.pack_into("<HH", blob, eocd + 8, 1, 1)  # claim a single entry
        path = self.d / "lying-count.docx"
        path.write_bytes(bytes(blob))
        with mock.patch.object(format_convert.zipfile, "ZipFile", side_effect=AssertionError("parsed")):
            with self.assertRaises(format_convert.ConversionError) as ctx:
                self._check(path, max_entries=1)
        self.assertIn("Central Directory", str(ctx.exception))

    def test_zip64_end_record_is_read_for_the_entry_count(self):
        out = io.BytesIO()
        with mock.patch.object(zipfile, "ZIP_FILECOUNT_LIMIT", 1):
            with zipfile.ZipFile(out, "w") as zf:
                for i in range(3):
                    zf.writestr(f"e{i}", b"x")
        blob = out.getvalue()
        self.assertIn(b"PK\x06\x06", blob)  # really a ZIP64 end record
        path = self.d / "zip64.docx"
        path.write_bytes(blob)
        with mock.patch.object(format_convert.zipfile, "ZipFile", side_effect=AssertionError("parsed")):
            with self.assertRaises(format_convert.ConversionError):
                self._check(path, max_entries=2)
        self._check(path, max_entries=3)  # within limits: accepted

    def test_honest_containers_pass(self):
        for label, blob in (("DOCX", _docx_bytes()), ("XLSX", _xlsx_bytes("ok"))):
            with self.subTest(label=label):
                path = self.d / f"ok.{label.lower()}"
                path.write_bytes(blob)
                self._check(path, label)


class ReopenAfterCheckTests(_Base):
    """The parser must read exactly the bytes that were checked, not re-open the path."""

    def _swap_after_check(self, path: Path, replacement: bytes):
        original = format_convert._check_zip_safety

        def wrapper(*args, **kwargs):
            result = original(*args, **kwargs)
            path.write_bytes(replacement)  # file changes between check and parse
            return result

        return mock.patch.object(format_convert, "_check_zip_safety", side_effect=wrapper)

    def test_xlsx_parser_uses_checked_bytes(self):
        src = self.d / "in.xlsx"
        src.write_bytes(_xlsx_bytes("checked"))
        out = self.d / "out.csv"
        with self._swap_after_check(src, _xlsx_bytes("swapped")):
            format_convert.convert([str(src)], str(out))
        self.assertEqual(out.read_text(encoding="utf-8").splitlines(), ["col", "checked"])

    def test_docx_parser_uses_checked_bytes(self):
        src = self.d / "in.docx"
        src.write_bytes(_docx_bytes("checked"))
        out = self.d / "out.txt"
        with self._swap_after_check(src, _docx_bytes("swapped")):
            format_convert.convert([str(src)], str(out))
        self.assertIn("checked", out.read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main()

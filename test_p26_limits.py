"""Phase 26 (strand E): resource limits at their exact boundaries with legitimate input.

Earlier tests check "far over the limit". These pin the off-by-one semantics with the
real default limits where that is cheap (limit itself accepted, limit + 1 refused), and
with a lowered limit where the real one would take minutes (same code path, same
comparison). Large-but-legitimate files near the real limits are measured once in
bench/p26_limit_probe.py (evidence), not in this suite.
"""
import base64
import io
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import format_convert as fc
import format_convert_ui as ui

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"


def _zip(entries, method=zipfile.ZIP_DEFLATED) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", method) as zf:
        for name, body in entries:
            zf.writestr(name, body)
    return out.getvalue()


def _workbook(rows) -> bytes:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    for row in rows:
        ws.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


class _Tmp(unittest.TestCase):
    tmp: tempfile.TemporaryDirectory[str]
    d: Path

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def put(self, data: bytes, name: str) -> Path:
        path = self.d / name
        path.write_bytes(data)
        return path

    def check(self, path: Path, **limits):
        with fc._capture_context(capture_errors=True):
            return fc._check_zip_safety(path, "XLSX", **limits)

    def cli(self, *args):
        return subprocess.run(
            [sys.executable, str(CONV), *map(str, args)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            check=False,
        )


class ZipEntryCountBoundary(_Tmp):
    """Real default MAX_ZIP_ENTRIES (2000)."""

    def entries(self, n: int):
        return [(f"e/{i}", b"") for i in range(n)]

    def test_exactly_the_limit_is_accepted(self):
        path = self.put(_zip(self.entries(fc.MAX_ZIP_ENTRIES)), "at.xlsx")
        self.check(path)

    def test_one_over_the_limit_is_refused(self):
        path = self.put(_zip(self.entries(fc.MAX_ZIP_ENTRIES + 1)), "over.xlsx")
        with self.assertRaises(fc.ConversionError) as ctx:
            self.check(path)
        self.assertIn("ZIP-Eintraege", str(ctx.exception))


class ZipUncompressedBoundary(_Tmp):
    """Real default MAX_ZIP_UNCOMPRESSED_BYTES (100 MiB) of zeros: ~100 KB on disk."""

    def zeros(self, total: int) -> bytes:
        out = io.BytesIO()
        chunk = b"\0" * (1 << 20)
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf, zf.open("big.bin", "w") as f:
            left = total
            while left:
                n = min(left, len(chunk))
                f.write(chunk[:n])
                left -= n
        return out.getvalue()

    def test_exactly_the_limit_is_accepted(self):
        path = self.put(self.zeros(fc.MAX_ZIP_UNCOMPRESSED_BYTES), "at.xlsx")
        self.check(path)

    def test_one_byte_over_the_limit_is_refused(self):
        path = self.put(self.zeros(fc.MAX_ZIP_UNCOMPRESSED_BYTES + 1), "over.xlsx")
        with self.assertRaises(fc.ConversionError) as ctx:
            self.check(path)
        self.assertIn(str(fc.MAX_ZIP_UNCOMPRESSED_BYTES), str(ctx.exception))


class ZipContainerBoundary(_Tmp):
    """Same comparison as the 100 MiB default, with the limit set to the file size."""

    def test_size_equal_to_limit_is_accepted_and_one_byte_less_is_refused(self):
        blob = _workbook([["a"], [1]])
        path = self.put(blob, "wb.xlsx")
        self.check(path, max_container_bytes=len(blob))
        with self.assertRaises(fc.ConversionError) as ctx:
            self.check(path, max_container_bytes=len(blob) - 1)
        self.assertIn("Dateigroesse", str(ctx.exception))


class GridCellBoundary(_Tmp):
    """MAX_XLSX_GRID_CELLS lowered to the sheet's exact grid (6 x 5 = 30 cells)."""

    def rows(self, limit: int):
        path = self.put(_workbook([[r * 10 + c for c in range(6)] for r in range(5)]), "grid.xlsx")
        with mock.patch.object(fc, "MAX_XLSX_GRID_CELLS", limit), fc._capture_context(capture_errors=True), fc.worksheet_rows(
            path, None
        ) as it:
            return list(it)

    def test_grid_equal_to_limit_is_accepted(self):
        self.assertEqual(len(self.rows(30)), 5)

    def test_grid_one_over_limit_is_refused(self):
        with self.assertRaises(fc.ConversionError) as ctx:
            self.rows(29)
        self.assertIn("Sicherheitslimit", str(ctx.exception))


class XlsxCellTextBoundary(_Tmp):
    """Real default XLSX_MAX_CELL_TEXT_LENGTH (32,767) via JSON -> XLSX."""

    def convert(self, text: str):
        src = self.d / "in.json"
        src.write_text(json.dumps([{"t": text}]), encoding="utf-8")
        out = self.d / "out.xlsx"
        return self.cli(src, "-o", out), out

    def test_exactly_the_limit_is_written_unchanged(self):
        text = "x" * fc.XLSX_MAX_CELL_TEXT_LENGTH
        res, out = self.convert(text)
        self.assertEqual(res.returncode, 0, res.stderr)
        import openpyxl

        wb = openpyxl.load_workbook(out, read_only=True)
        try:
            ws = wb.active
            assert ws is not None
            values = [r[0] for r in ws.iter_rows(min_row=2, values_only=True)]
        finally:
            wb.close()
        self.assertEqual(values, [text])

    def test_one_over_the_limit_is_refused_without_output(self):
        res, out = self.convert("x" * (fc.XLSX_MAX_CELL_TEXT_LENGTH + 1))
        self.assertEqual(res.returncode, 2)
        self.assertIn(str(fc.XLSX_MAX_CELL_TEXT_LENGTH), res.stderr)
        self.assertFalse(out.exists())


    # Excel counts the limit in UTF-16 code units. Reproduced with Excel 16 (COM,
    # setup-notes/p26-e-evidence/excel-cell-limit.txt): 16,383 emoji + "x" (32,767 units)
    # opens, 16,384 emoji (32,768 units, only 16,384 code points) does not open at all.
    def test_limit_counts_utf16_code_units_like_excel(self):
        at_limit = "\U0001F600" * 16383 + "x"  # 32,767 UTF-16 units
        res, out = self.convert(at_limit)
        self.assertEqual(res.returncode, 0, res.stderr)
        self.assertTrue(out.exists())

    def test_astral_text_over_the_utf16_limit_is_refused(self):
        res, out = self.convert("\U0001F600" * 16384)  # 32,768 UTF-16 units
        self.assertEqual(res.returncode, 2, "Excel cannot open this file")
        self.assertIn("32767", res.stderr.replace(".", "").replace(",", ""))
        self.assertFalse(out.exists())

class UploadBoundaries(_Tmp):
    """Real defaults of the loopback UI: MAX_UPLOAD_FILES (50), MAX_DECODED_BYTES (40 MiB)."""

    def upload(self, n: int, size: int = 1):
        body = base64.b64encode(b"a" * size).decode("ascii")
        return [{"name": f"f{i}.txt", "content_b64": body} for i in range(n)]

    def test_exactly_max_files_is_accepted(self):
        paths = ui._materialize_uploads(self.upload(ui.MAX_UPLOAD_FILES), self.d)
        self.assertEqual(len(paths), ui.MAX_UPLOAD_FILES)

    def test_one_file_over_is_refused(self):
        with self.assertRaises(ValueError):
            ui._materialize_uploads(self.upload(ui.MAX_UPLOAD_FILES + 1), self.d)

    def test_exactly_max_decoded_bytes_is_accepted(self):
        half = ui.MAX_DECODED_BYTES // 2
        paths = ui._materialize_uploads(
            [
                {"name": "a.txt", "content_b64": base64.b64encode(b"a" * half).decode()},
                {"name": "b.txt", "content_b64": base64.b64encode(b"b" * (ui.MAX_DECODED_BYTES - half)).decode()},
            ],
            self.d,
        )
        self.assertEqual(sum(p.stat().st_size for p in paths), ui.MAX_DECODED_BYTES)

    def test_one_decoded_byte_over_is_refused(self):
        with self.assertRaises(ui.PayloadTooLargeError):
            ui._materialize_uploads(self.upload(1, ui.MAX_DECODED_BYTES + 1), self.d)


if __name__ == "__main__":
    unittest.main()

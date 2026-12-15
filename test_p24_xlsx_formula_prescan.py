"""Phase 24: the two full formula-scan parses run only if a part contains a formula element."""
import io
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import format_convert


def _xlsx(cell) -> bytes:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    ws.append(["a"])
    ws.append([cell])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _prefix_formula_tags(blob: bytes) -> bytes:
    """Rewrite <f> as <x:f> with a declared prefix, as some writers do."""
    src = zipfile.ZipFile(io.BytesIO(blob))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename.startswith("xl/worksheets/"):
                data = data.replace(b"<f>", b'<x:f xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
                data = data.replace(b"</f>", b"</x:f>")
            dst.writestr(info.filename, data)
    return out.getvalue()


class FormulaPrescanTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def _convert(self, blob: bytes):
        src = self.d / "in.xlsx"
        src.write_bytes(blob)
        return format_convert.convert_with_report([str(src)], str(self.d / "o.csv"), overwrite=True,
                                                  capture_errors=True)

    def test_formula_free_workbook_skips_the_two_extra_parses(self):
        with mock.patch.object(format_convert, "_scan_xlsx_formulas", side_effect=AssertionError("scanned")):
            rep = self._convert(_xlsx("plain"))
        self.assertNotIn("xlsx_formulas_cached", [d["code"] for d in rep["diagnostics"]])

    def test_formula_text_in_a_string_cell_does_not_count(self):
        with mock.patch.object(format_convert, "_scan_xlsx_formulas", side_effect=AssertionError("scanned")):
            self._convert(_xlsx("<f>=1+2</f> &lt;f&gt;"))

    def test_formula_workbook_is_still_scanned(self):
        for name, blob in (("plain", _xlsx("=1+2")), ("prefixed", _prefix_formula_tags(_xlsx("=1+2")))):
            with self.subTest(tags=name):
                rep = self._convert(blob)
                self.assertIn("xlsx_formulas_uncached", [d["code"] for d in rep["diagnostics"]])


if __name__ == "__main__":
    unittest.main()

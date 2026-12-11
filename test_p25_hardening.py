"""Phase 25 hardening, test-first. Every finding has a test that failed before the fix
and a control test that passed before and after. Only small synthetic files."""
import io
import json
import os
import re
import struct
import subprocess
import sys
import tempfile
import typing
import unicodedata
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import format_convert as fc

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"
SHEET = "xl/worksheets/sheet1.xml"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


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


def _base(formula: bool = False) -> bytes:
    return _workbook([["a", "b"], [1, "=A2+1" if formula else 2]])


def _rewrite(data: bytes, fn, member: str = SHEET, extra=()) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            body = src.read(info)
            dst.writestr(info.filename, fn(body) if info.filename == member else body)
        for name, body in extra:
            dst.writestr(name, body)
    return out.getvalue()


def _drop(data: bytes, member: str) -> bytes:
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            if info.filename != member:
                dst.writestr(info.filename, src.read(info))
    return out.getvalue()


def _sheet(fn):
    return lambda body: fn(body.decode("utf-8")).encode("utf-8")


def _stored(entries) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as zf:
        for name, body in entries:
            zf.writestr(zipfile.ZipInfo(name), body)
    return out.getvalue()


def _cd_only(count: int) -> bytes:
    """Central directory of count records (1-byte names) and an end record."""
    rec = struct.pack("<4sHHHHHHIIIHHHHHII", b"PK\x01\x02", 20, 20, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0)
    return rec * count


class _Tmp(unittest.TestCase):
    _td: tempfile.TemporaryDirectory[str]
    tmp: Path

    def setUp(self):
        self._td = tempfile.TemporaryDirectory()
        self.tmp = Path(self._td.name)

    def tearDown(self):
        self._td.cleanup()

    def put(self, data: bytes, name: str = "in.xlsx") -> Path:
        path = self.tmp / name
        path.write_bytes(data)
        return path

    def check(self, data: bytes):
        """(accepted, ZipFile constructions) of _check_zip_safety on data."""
        built = []
        real = zipfile.ZipFile

        def spy(*args, **kwargs):
            built.append(1)
            return real(*args, **kwargs)

        path = self.put(data)
        with mock.patch.object(fc.zipfile, "ZipFile", spy):
            try:
                fc._check_zip_safety(path, "XLSX")
                return True, len(built)
            except (SystemExit, fc.ConversionError):
                return False, len(built)

    def cli(self, *args):
        env = dict(os.environ, PYTHONIOENCODING="utf-8")
        return subprocess.run(
            [sys.executable, str(CONV), *map(str, args)],
            capture_output=True, text=True, encoding="utf-8", env=env, timeout=120, check=False,
        )

    def convert(self, data: bytes, target: str = "out.csv"):
        path = self.put(data)
        out = self.tmp / target
        result = self.cli(path, "-o", out, "--json")
        return result, out


class CentralDirectoryBound(_Tmp):
    """Finding 1: the pre-parse entry bound trusted the 32-bit end record only."""

    def test_end_record_count_ffff_without_zip64_is_refused_before_zipfile(self):
        cd = _cd_only(5000)
        eocd = struct.pack("<4sHHHHIIH", b"PK\x05\x06", 0, 0, 0xFFFF, 0xFFFF, len(cd), 0, 0)
        accepted, built = self.check(cd + eocd)
        self.assertFalse(accepted)
        self.assertEqual(built, 0, "zipfile must not materialize 5000 ZipInfo objects first")

    def test_zip64_locator_overriding_small_end_record_is_refused_before_zipfile(self):
        many = _stored([(f"{i}", b"") for i in range(5000)])
        end = many.rfind(b"PK\x05\x06")
        cd_size, cd_off = struct.unpack_from("<II", many, end + 12)
        z64 = struct.pack("<4sQHHIIQQQQ", b"PK\x06\x06", 44, 45, 45, 0, 0, 5000, 5000, cd_size, cd_off)
        loc = struct.pack("<4sIQI", b"PK\x06\x07", 0, end, 1)
        eocd = bytearray(many[end:])
        struct.pack_into("<HHII", eocd, 8, 1, 1, 46, cd_off)
        accepted, built = self.check(many[:end] + z64 + loc + bytes(eocd))
        self.assertFalse(accepted)
        self.assertEqual(built, 0)

    def test_control_valid_workbook_is_accepted(self):
        accepted, built = self.check(_base())
        self.assertTrue(accepted)
        self.assertEqual(built, 1)


class EquivalentEntryNames(_Tmp):
    """Finding 2: names that OPC/other readers treat as the same part were accepted."""

    ALIASES = (
        "XL/worksheets/sheet1.xml",
        "./xl/worksheets/sheet1.xml",
        "/xl/worksheets/sheet1.xml",
        "xl//worksheets/sheet1.xml",
        "xl\\worksheets\\sheet1.xml",
    )

    def test_aliases_of_an_existing_part_are_refused(self):
        for alias in self.ALIASES:
            with self.subTest(alias=alias):
                accepted, _ = self.check(_rewrite(_base(), lambda b: b, extra=[(alias, b"<x/>")]))
                self.assertFalse(accepted)

    def test_nfc_and_nfd_spellings_are_refused(self):
        nfc = unicodedata.normalize("NFC", "café.xml")
        nfd = unicodedata.normalize("NFD", nfc)
        self.assertNotEqual(nfc, nfd)
        accepted, _ = self.check(_stored([(nfc, b"1"), (nfd, b"2")]))
        self.assertFalse(accepted)

    def test_control_distinct_names_are_accepted(self):
        accepted, _ = self.check(_stored([("xl/a.xml", b"1"), ("xl/b.xml", b"2"), ("xl/", b"")]))
        self.assertTrue(accepted)


class LocalHeaderConsistency(_Tmp):
    """Finding 3: the local header may contradict the central directory unnoticed."""

    def _one(self) -> bytearray:
        data = bytearray(_stored([("a.xml", b"<a/>" * 10)]))
        self.assertEqual(bytes(data[:4]), b"PK\x03\x04")
        return data

    def test_local_method_differs(self):
        data = self._one()
        struct.pack_into("<H", data, 8, 8)
        self.assertFalse(self.check(bytes(data))[0])

    def test_local_crc_differs(self):
        data = self._one()
        struct.pack_into("<I", data, 14, 0xDEADBEEF)
        self.assertFalse(self.check(bytes(data))[0])

    def test_local_size_differs(self):
        data = self._one()
        struct.pack_into("<I", data, 18, 999)
        self.assertFalse(self.check(bytes(data))[0])

    def test_control_consistent_archive_and_data_descriptor_writer(self):
        self.assertTrue(self.check(bytes(self._one()))[0])
        # zipfile writing to an unseekable stream uses data descriptors (flag bit 3)
        class Unseekable(io.RawIOBase):
            def __init__(self):
                self.buf = bytearray()

            def writable(self):
                return True

            def write(self, b):
                self.buf += b
                return len(b)

        sink = Unseekable()
        with zipfile.ZipFile(sink, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("a.xml", b"<a/>" * 50)
        self.assertTrue(struct.unpack_from("<H", sink.buf, 6)[0] & 0x08)
        self.assertTrue(self.check(bytes(sink.buf))[0])


def _prefixed(prefix: str):
    def fn(text: str) -> str:
        text = re.sub(r"<(/?)(?![?!])([A-Za-z]\w*)", lambda m: f"<{m.group(1)}{prefix}:{m.group(2)}", text)
        return text.replace(f'xmlns="{MAIN_NS}"', f'xmlns:{prefix}="{MAIN_NS}"')

    return fn


FORMULA_VARIANTS = {
    "default_ns": lambda b: b,
    "ascii_prefix": _sheet(_prefixed("x")),
    "non_ascii_prefix": _sheet(_prefixed("é")),
    "utf16": lambda b: b.decode("utf-8").replace('encoding="UTF-8"', 'encoding="UTF-16"').replace(
        "encoding='UTF-8'", "encoding='UTF-16'").encode("utf-16"),
    "dtd_entity": lambda b: b.replace(b"<f>A2+1</f>", b"&e;").replace(
        b"<worksheet", b'<!DOCTYPE worksheet [<!ENTITY e "&#60;f>A2+1&#60;/f>">]><worksheet', 1),
}


class FormulaPrescan(_Tmp):
    """Finding 4: the fast prescan missed formulas the full parse sees (false negatives)."""

    def test_prescan_never_misses_a_valid_formula_spelling(self):
        for name, fn in FORMULA_VARIANTS.items():
            with self.subTest(variant=name):
                data = _rewrite(_base(formula=True), fn)
                self.assertTrue(fc._xlsx_may_contain_formulas(data))

    def test_prescan_agrees_with_full_parse(self):
        # The full parse is the reference; where it reads the formula, the prescan must too.
        for name, fn in FORMULA_VARIANTS.items():
            data = _rewrite(_base(formula=True), fn)
            try:
                full, _, _ = fc._scan_xlsx_formulas(Path("x.xlsx"), None, data)
            except (SystemExit, fc.ConversionError):
                continue  # refused workbook: nothing exported, nothing to warn about
            with self.subTest(variant=name):
                self.assertEqual(full, 1)
                self.assertTrue(fc._xlsx_may_contain_formulas(data))

    def test_non_ascii_prefix_formula_warns_end_to_end(self):
        result, _ = self.convert(_rewrite(_base(formula=True), FORMULA_VARIANTS["non_ascii_prefix"]))
        self.assertEqual(result.returncode, 0, result.stderr)
        codes = [d["code"] for d in json.loads(result.stdout)["diagnostics"]]
        self.assertIn("xlsx_formulas_uncached", codes)

    def test_control_plain_workbook_keeps_fast_path(self):
        self.assertFalse(fc._xlsx_may_contain_formulas(_base()))
        self.assertFalse(fc._xlsx_may_contain_formulas(_workbook([["note"], ["text <f> =1+2"]])))


class FormulaFullScanTypes(_Tmp):
    """Finding 5: the full scan counted text cells starting with '=' as formulas."""

    def test_text_cell_with_equals_is_not_a_formula(self):
        import openpyxl

        wb = openpyxl.Workbook()
        ws = wb.active
        assert ws is not None
        ws.append(["h"])
        ws.append(["x"])
        ws["A2"].value = "=1+2"
        ws["A2"].data_type = "s"
        buf = io.BytesIO()
        wb.save(buf)
        self.assertEqual(fc._scan_xlsx_formulas(Path("x.xlsx"), None, buf.getvalue())[0], 0)

    def test_control_real_formula_is_counted(self):
        self.assertEqual(fc._scan_xlsx_formulas(Path("x.xlsx"), None, _base(formula=True))[:2], (1, 1))


class SheetStructure(_Tmp):
    """Finding 6: contradictory sheet metadata silently dropped or padded data."""

    def _fails(self, data: bytes):
        for target in ("out.csv", "out.json"):
            with self.subTest(target=target):
                result, out = self.convert(data, target)
                self.assertEqual(result.returncode, 2, result.stderr)
                self.assertNotIn("Traceback", result.stderr)
                self.assertFalse(out.exists())

    def test_dimension_smaller_than_data(self):
        self._fails(_rewrite(_base(), _sheet(lambda t: re.sub(r'<dimension ref="[^"]*"/>', '<dimension ref="A1:A1"/>', t))))

    def test_duplicate_row_number(self):
        self._fails(_rewrite(_base(), _sheet(lambda t: t.replace('<row r="2">', '<row r="1">'))))

    def test_rows_out_of_order(self):
        def swap(t):
            rows = re.findall(r"<row .*?</row>", t)
            return t.replace("".join(rows), "".join(reversed(rows)))

        self._fails(_rewrite(_base(), _sheet(swap)))

    def test_duplicate_cell_reference(self):
        self._fails(_rewrite(_base(), _sheet(lambda t: t.replace('<c r="B2"', '<c r="A2"'))))

    def test_cell_row_contradicts_row_number(self):
        self._fails(_rewrite(_base(), _sheet(lambda t: t.replace('<c r="B2"', '<c r="B7"'))))

    def test_sparse_grid_amplification_is_bounded(self):
        def far(t):
            t = re.sub(r'<dimension ref="[^"]*"/>', '<dimension ref="A1:XFD60"/>', t)
            return t.replace("</sheetData>", '<row r="60"><c r="XFD60" t="n"><v>9</v></c></row></sheetData>')

        data = _rewrite(_base(), _sheet(far))
        path = self.put(data)
        with (
            mock.patch.object(fc, "MAX_XLSX_GRID_CELLS", 100_000),
            self.assertRaises((SystemExit, fc.ConversionError)),
        ):
            fc.read_table(path, ".xlsx")

    def test_control_correct_workbook_round_trips(self):
        result, out = self.convert(_base())
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(out.read_text("utf-8"), "a,b\n1,2\n")

    def test_control_gap_rows_and_short_rows_unchanged(self):
        data = _workbook([["a", "b", "c"], [], [1]])
        result, out = self.convert(data)
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertEqual(out.read_text("utf-8"), "a,b,c\n,,\n1,,\n")


class CorruptWorkbookExit(_Tmp):
    """Finding 7: corrupt parts raised tracebacks (exit 1) instead of FEHLER (exit 2)."""

    CASES: typing.ClassVar[dict[str, typing.Callable[[bytes], bytes]]] = {
        "malformed_sheet_xml": lambda d: _rewrite(d, lambda b: b.replace(b"</sheetData>", b"</sheetDat>")),
        "truncated_sheet_xml": lambda d: _rewrite(d, lambda b: b[:-30]),
        "missing_workbook": lambda d: _drop(d, "xl/workbook.xml"),
        "missing_content_types": lambda d: _drop(d, "[Content_Types].xml"),
        "shared_string_index": lambda d: _rewrite(d, _sheet(lambda t: re.sub(
            r'<c r="A1" t="inlineStr"><is><t>a</t></is></c>', '<c r="A1" t="s"><v>99</v></c>', t))),
        "bad_number": lambda d: _rewrite(d, lambda b: b.replace(b"<v>1</v>", b"<v>abc</v>", 1)),
    }

    def test_corrupt_workbooks_fail_cleanly(self):
        for name, make in self.CASES.items():
            data = make(_base())
            with self.subTest(case=name):
                result, out = self.convert(data)
                self.assertEqual(result.returncode, 2, result.stderr)
                self.assertNotIn("Traceback", result.stderr)
                self.assertIn("FEHLER", result.stderr)
                self.assertFalse(out.exists())

    def test_list_sheets_on_missing_workbook_part(self):
        result = self.cli(self.put(_drop(_base(), "xl/workbook.xml")), "--list-sheets")
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertNotIn("Traceback", result.stderr)


class JsonValueRoundTrip(_Tmp):
    """Finding 8: unencodable text crashed with a traceback; precision loss was silent."""

    def _json(self, text: str, target: str):
        path = self.put(text.encode("utf-8"), "in.json")
        out = self.tmp / target
        return self.cli(path, "-o", out, "--json"), out

    def test_control_character_to_xlsx_fails_cleanly_without_leftovers(self):
        result, _ = self._json('[{"k":"a\\u0001b"}]', "out.xlsx")
        self.assertEqual(result.returncode, 2, result.stderr)
        self.assertNotIn("Traceback", result.stderr)
        self.assertEqual(sorted(p.name for p in self.tmp.iterdir()), ["in.json"])

    def test_lone_surrogate_fails_cleanly(self):
        for target in ("out.csv", "out.xlsx", "out.md"):
            with self.subTest(target=target):
                result, out = self._json('[{"k":"\\ud800"}]', target)
                self.assertEqual(result.returncode, 2, result.stderr)
                self.assertNotIn("Traceback", result.stderr)
                self.assertFalse(out.exists())

    def test_json_number_precision_loss_is_reported(self):
        for i, number in enumerate(("0.12345678901234567890", "1e-400")):
            with self.subTest(number=number):
                result, _ = self._json(f'[{{"k":{number}}}]', f"out{i}.csv")
                self.assertEqual(result.returncode, 0, result.stderr)
                codes = [d["code"] for d in json.loads(result.stdout)["diagnostics"]]
                self.assertIn("json_number_precision", codes)

    def test_xlsx_float_with_17_digits_is_reported(self):
        result, _ = self._json('[{"k":0.30000000000000004}]', "out.xlsx")
        self.assertEqual(result.returncode, 0, result.stderr)
        codes = [d["code"] for d in json.loads(result.stdout)["diagnostics"]]
        self.assertIn("xlsx_precision_loss", codes)

    def test_control_exact_values_round_trip_without_warning(self):
        text = '[{"n":"cafe\\u0301","c":"caf\\u00e9","d":0.1,"e":1.5e-7,"i":-12,"z":null}]'
        result, out = self._json(text, "out.xlsx")
        self.assertEqual(result.returncode, 0, result.stderr)
        codes = [d["code"] for d in json.loads(result.stdout)["diagnostics"]]
        self.assertNotIn("json_number_precision", codes)
        self.assertNotIn("xlsx_precision_loss", codes)
        back = self.tmp / "back.json"
        self.assertEqual(self.cli(out, "-o", back).returncode, 0)
        record = json.loads(back.read_text("utf-8"))[0]
        self.assertEqual(record["n"], "café")  # NFD stays NFD
        self.assertEqual(record["c"], "café")
        self.assertEqual((record["d"], record["e"], record["i"]), (0.1, 1.5e-7, -12))


if __name__ == "__main__":
    unittest.main()

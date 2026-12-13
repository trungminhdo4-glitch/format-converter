"""Phase 26 (strand E): the only openpyxl internals the converter uses live in one adapter.

The validating row reader needs openpyxl's private sheet parser: the public
iter_rows()/values API is exactly the path that trusts <dimension> and silently drops
repeated rows/cells (see test_p25_hardening.SheetStructure). So the internals cannot be
replaced by public API without losing the fail-closed checks. Instead they are
encapsulated; these tests pin that boundary:

- an openpyxl release without the private parser, source or cell format fails closed
  (ConversionError naming openpyxl) instead of a traceback or a misleading "damaged" error;
- on well-formed sheets the adapter yields exactly what the public API yields (contract
  test: an openpyxl update that changes value conversion shows up here);
- no other function touches openpyxl private names (static AST check).
"""
import ast
import datetime as dt
import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import format_convert as fc

ROOT = Path(__file__).resolve().parent
ADAPTER = "_openpyxl_sheet_cells"
PRIVATE_NAMES = {
    "_get_source",
    "_shared_strings",
    "_date_formats",
    "_timedelta_formats",
    "_archive",
    "_worksheet_path",
    "_cells_by_row",
    "_get_row",
}


def _workbook_bytes(rows, *, sparse=None) -> bytes:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    assert ws is not None
    for row in rows:
        ws.append(row)
    for ref, value in (sparse or {}).items():
        ws[ref] = value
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

    def put(self, data: bytes, name: str = "in.xlsx") -> Path:
        path = self.d / name
        path.write_bytes(data)
        return path

    def rows(self, path: Path):
        # capture_errors: fail() raises ConversionError instead of SystemExit (as the UI/ops do)
        with fc._capture_context(capture_errors=True), fc.worksheet_rows(path, None) as it:
            return list(it)


class InternalApiDriftFailsClosed(_Tmp):
    """Simulate an openpyxl release that renamed or removed the internals."""

    def assert_api_refusal(self, ctx):
        msg = str(ctx.exception)
        self.assertIn("openpyxl", msg)
        self.assertIn("interne", msg)
        self.assertNotIn("beschaedigt", msg)

    def test_private_parser_module_missing(self):
        path = self.put(_workbook_bytes([["a"], [1]]))
        with mock.patch.dict(sys.modules, {"openpyxl.worksheet._reader": None}), self.assertRaises(
            fc.ConversionError
        ) as ctx:
            self.rows(path)
        self.assert_api_refusal(ctx)

    def test_private_sheet_source_missing(self):
        from openpyxl.worksheet._read_only import ReadOnlyWorksheet

        original = getattr(ReadOnlyWorksheet, "_get_source")  # noqa: B009 - private, unknown to the stubs

        def gone(self):
            # openpyxl keeps using its own (renamed) method; only the converter's access fails
            if sys._getframe(1).f_globals.get("__name__") == "format_convert":
                raise AttributeError("'ReadOnlyWorksheet' object has no attribute '_get_source'")
            return original.__get__(self)

        path = self.put(_workbook_bytes([["a"], [1]]))
        with mock.patch.object(ReadOnlyWorksheet, "_get_source", property(gone)), self.assertRaises(
            fc.ConversionError
        ) as ctx:
            self.rows(path)
        self.assert_api_refusal(ctx)

    def test_private_cell_format_changed(self):
        from openpyxl.worksheet._reader import WorkSheetParser

        def renamed(_self):
            yield 1, [{"r": 1, "c": 1, "v": "a", "t": "s"}]

        path = self.put(_workbook_bytes([["a"], [1]]))
        with mock.patch.object(WorkSheetParser, "parse", renamed), self.assertRaises(fc.ConversionError) as ctx:
            self.rows(path)
        self.assert_api_refusal(ctx)

    def test_cli_reports_drift_with_exit_2_and_no_traceback(self):
        # In-process main(): the module patch must be visible to the converter.
        src = self.put(_workbook_bytes([["a"], [1]]))
        out = self.d / "out.csv"
        err = io.StringIO()
        with mock.patch.dict(sys.modules, {"openpyxl.worksheet._reader": None}), mock.patch.object(
            sys, "stderr", err
        ):
            try:
                code = fc.main([str(src), "-o", str(out)])
            except SystemExit as exc:  # fail() ends the CLI with SystemExit(2)
                code = exc.code
        self.assertEqual(code, 2)
        self.assertIn("openpyxl", err.getvalue())
        self.assertNotIn("Traceback", err.getvalue())
        self.assertFalse(out.exists())


class AdapterMatchesPublicApi(_Tmp):
    """Control (green before and after): on honest sheets the validating reader yields
    exactly the public read-only API's values."""

    def public_rows(self, path: Path):
        import openpyxl

        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.active
            assert ws is not None
            return [tuple(r) for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()

    def test_mixed_types_gaps_and_short_rows(self):
        rows = [
            ["text", "zahl", "datum", "bool", "leer"],
            ["a", 1, dt.datetime(2026, 12, 12, 8, 30), True, None],
            ["01067", 2.5, dt.date(2026, 1, 1), False],
            [],
            ["=1+2 als Text"],
            [None, -3e-9, dt.time(13, 45), None, "ende"],
        ]
        path = self.put(_workbook_bytes(rows, sparse={"G9": "weit"}))
        self.assertEqual(self.rows(path), self.public_rows(path))

    def test_formula_cell_cached_value_is_none_in_both(self):
        path = self.put(_workbook_bytes([["a", "b"], [1, "=A2+1"]]))
        self.assertEqual(self.rows(path), self.public_rows(path))


class PrivateNamesOnlyInAdapter(unittest.TestCase):
    def test_no_private_openpyxl_access_outside_adapter(self):
        offenders = []
        for file in sorted(ROOT.glob("format_convert*.py")):
            tree = ast.parse(file.read_text(encoding="utf-8"), filename=str(file))
            inside_adapter = {
                id(node)
                for func in ast.walk(tree)
                if isinstance(func, ast.FunctionDef) and func.name == ADAPTER
                for node in ast.walk(func)
            }
            for node in ast.walk(tree):
                if id(node) in inside_adapter:
                    continue
                private_import = (
                    isinstance(node, ast.ImportFrom)
                    and (node.module or "").startswith("openpyxl")
                    and any(part.startswith("_") for part in (node.module or "").split("."))
                )
                private_attr = isinstance(node, ast.Attribute) and node.attr in PRIVATE_NAMES
                if private_import or private_attr:
                    offenders.append(f"{file.name}:{getattr(node, 'lineno', '?')}")
        self.assertEqual(offenders, [], "openpyxl internals outside the adapter")

    def test_adapter_exists(self):
        self.assertTrue(callable(getattr(fc, ADAPTER, None)))


if __name__ == "__main__":
    unittest.main()

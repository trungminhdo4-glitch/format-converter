"""Large but legitimate XLSX files just below / above the real 100 MiB uncompressed limit.

Usage: python bench/p26_limit_probe.py WORKDIR OUT.json

Dense sheets in Excel's own layout (every cell with an r attribute, 10 columns,
numbers, inline-string header) sized to MAX_ZIP_UNCOMPRESSED_BYTES - 1 MiB and + 1 MiB.
Each is converted once XLSX -> CSV in a fresh interpreter; records exit code, wall time,
peak working set (Win32) and, for the accepted file, that the CSV has every row.
Deterministic input; SHA-256 of each input is recorded.
"""
import hashlib
import io
import json
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent))

import format_convert as fc
from bench.p25_bench import _package, make_sheet, run_once

COLS = 10
MIB = 1 << 20


def sized(target: int) -> tuple[bytes, int]:
    """Largest row count whose package stays <= target uncompressed bytes."""
    probe = len(make_sheet(10_001, COLS, refs=True, formulas=False)) - len(make_sheet(1, COLS, refs=True, formulas=False))
    per_row = probe / 10_000
    rows = int(target / per_row)
    while True:
        data = _package(make_sheet(rows, COLS, refs=True, formulas=False))
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            total = sum(i.file_size for i in zf.infolist())
        if total <= target:
            return data, rows
        rows -= max(1, int((total - target) / per_row) + 1)


def main(argv: list[str]) -> int:
    work, out_json = Path(argv[0]), Path(argv[1])
    work.mkdir(parents=True, exist_ok=True)
    limit = fc.MAX_ZIP_UNCOMPRESSED_BYTES
    results = {"limit_uncompressed": limit, "python": sys.version.split()[0], "cases": {}}
    for name, target in (("under_by_1MiB", limit - MIB), ("over_by_1MiB", limit + MIB)):
        data, rows = sized(target)
        src = work / f"{name}.xlsx"
        src.write_bytes(data)
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            uncompressed = sum(i.file_size for i in zf.infolist())
        out = work / f"{name}.csv"
        run = run_once(str(HERE.parent / "format_convert.py"), str(src), out)
        case = {
            "rows": rows,
            "cols": COLS,
            "cells": rows * COLS,
            "file_bytes": len(data),
            "uncompressed_bytes": uncompressed,
            "sha256": hashlib.sha256(data).hexdigest(),
            **run,
        }
        if out.exists():
            with out.open("rb") as fh:
                case["csv_lines"] = sum(1 for _ in fh)
            out.unlink()
        results["cases"][name] = case
        print(name, {k: case[k] for k in ("rows", "uncompressed_bytes", "exit", "wall_s", "peak_working_set")}, file=sys.stderr)
    out_json.write_text(json.dumps(results, indent=2), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))

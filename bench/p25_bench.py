"""Phase 25 benchmark: XLSX -> CSV on identical, deterministic input files.

usage: python bench/p25_bench.py WORKDIR OUT.json --impl NAME=PATH/format_convert.py [...] [--reps N]

Each run is a fresh interpreter (subprocess). Recorded per run: wall time, peak working
set of the child (Win32 GetProcessMemoryInfo; PeakWorkingSetSize), exit code. Files are
generated once with fixed content (no randomness) and hashed, so every implementation
reads byte-identical input. No third-party packages beyond the converter's own.
Cache: Windows offers no unprivileged way to drop the file cache, so all timed runs are
warm-cache; run 0 of each file/implementation pair is a discarded warm-up.
"""
import argparse
import ctypes
import hashlib
import io
import json
import os
import platform
import statistics
import subprocess
import sys
import time
import zipfile
from ctypes import wintypes
from pathlib import Path
from typing import Any

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


class PMC(ctypes.Structure):
    _fields_ = [
        ("cb", wintypes.DWORD), ("PageFaultCount", wintypes.DWORD),
        ("PeakWorkingSetSize", ctypes.c_size_t), ("WorkingSetSize", ctypes.c_size_t),
        ("QuotaPeakPagedPoolUsage", ctypes.c_size_t), ("QuotaPagedPoolUsage", ctypes.c_size_t),
        ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t), ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
        ("PagefileUsage", ctypes.c_size_t), ("PeakPagefileUsage", ctypes.c_size_t),
    ]


def peak_working_set(handle) -> int:
    pmc = PMC()
    pmc.cb = ctypes.sizeof(PMC)
    ok = ctypes.WinDLL("psapi").GetProcessMemoryInfo(wintypes.HANDLE(int(handle)), ctypes.byref(pmc), pmc.cb)
    return pmc.PeakWorkingSetSize if ok else -1


def _package(sheet_xml: bytes) -> bytes:
    """Minimal valid SpreadsheetML package with one sheet."""
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", (
            '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            "</Types>"))
        zf.writestr("_rels/.rels", (
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"))
        zf.writestr("xl/workbook.xml", (
            f'<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{NS}" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Daten" sheetId="1" r:id="rId1"/></sheets></workbook>'))
        zf.writestr("xl/_rels/workbook.xml.rels", (
            '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>"))
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return out.getvalue()


def _col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def make_sheet(rows: int, cols: int, *, refs: bool, formulas: bool) -> bytes:
    """Deterministic sheet: header row of inline strings, then numbers; with formulas the
    last column of each data row is =A{r}+1 with a cached value."""
    parts = [(f'<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{NS}">'
              f'<dimension ref="A1:{_col(cols)}{rows}"/><sheetData>')]
    head = "".join(
        (f'<c r="{_col(c)}1" t="inlineStr">' if refs else '<c t="inlineStr">') + f"<is><t>h{c}</t></is></c>"
        for c in range(1, cols + 1))
    parts.append(f'<row r="1">{head}</row>')
    for r in range(2, rows + 1):
        cells = []
        for c in range(1, cols + 1):
            ref = f' r="{_col(c)}{r}"' if refs else ""
            if formulas and c == cols:
                cells.append(f"<c{ref}><f>A{r}+1</f><v>{(r * 7) % 1000 + 1}</v></c>")
            else:
                cells.append(f"<c{ref}><v>{(r * 7 + c * 13) % 1000}</v></c>")
        parts.append(f'<row r="{r}">{"".join(cells)}</row>')
    parts.append("</sheetData></worksheet>")
    return "".join(parts).encode("utf-8")


FILES = {
    # name: (rows, cols, refs, formulas)
    "400k_plain": (40_000, 10, True, False),
    "400k_formula": (40_000, 10, True, True),
    "4m_norefs": (400_000, 10, False, False),
}


def ensure_files(workdir: Path) -> dict[str, dict[str, Any]]:
    meta = {}
    for name, (rows, cols, refs, formulas) in FILES.items():
        path = workdir / f"{name}.xlsx"
        if not path.exists():
            path.write_bytes(_package(make_sheet(rows, cols, refs=refs, formulas=formulas)))
        data = path.read_bytes()
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            uncompressed = sum(i.file_size for i in zf.infolist())
        meta[name] = {
            "path": str(path), "bytes": len(data), "uncompressed_bytes": uncompressed,
            "sha256": hashlib.sha256(data).hexdigest(), "rows": rows, "cols": cols,
            "cells": rows * cols, "cell_refs": refs, "formulas": formulas,
        }
    return meta


def run_once(script: str, src: str, out: Path) -> dict[str, Any]:
    if out.exists():
        out.unlink()
    start = time.perf_counter()
    proc = subprocess.Popen([sys.executable, script, src, "-o", str(out)],
                            stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)
    _, err = proc.communicate()
    wall = time.perf_counter() - start
    peak = peak_working_set(proc._handle)  # type: ignore[attr-defined]  # pyright: ignore[reportAttributeAccessIssue]
    size = out.stat().st_size if out.exists() else None
    digest = hashlib.sha256(out.read_bytes()).hexdigest() if out.exists() else None
    return {"wall_s": round(wall, 3), "peak_working_set": peak, "exit": proc.returncode,
            "out_bytes": size, "out_sha256": digest, "stderr_tail": err.decode("utf-8", "replace")[-300:]}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("workdir")
    ap.add_argument("out")
    ap.add_argument("--impl", action="append", required=True)
    ap.add_argument("--reps", type=int, default=5)
    ap.add_argument("--only", action="append")
    args = ap.parse_args()
    workdir = Path(args.workdir)
    workdir.mkdir(parents=True, exist_ok=True)
    meta = ensure_files(workdir)
    impls = dict(item.split("=", 1) for item in args.impl)
    runs_out: dict[str, Any] = {}
    report: dict[str, Any] = {"python": sys.version, "platform": platform.platform(), "cpu": platform.processor(),
              "cpu_count": os.cpu_count(), "reps": args.reps, "files": meta, "impls": impls, "runs": runs_out}
    names = args.only or list(FILES)
    for name in names:
        for impl, script in impls.items():
            key = f"{name}|{impl}"
            out = workdir / f"out_{impl}.csv"
            warm = run_once(script, meta[name]["path"], out)  # discarded warm-up
            runs = [run_once(script, meta[name]["path"], out) for _ in range(args.reps)]
            walls = [r["wall_s"] for r in runs]
            peaks = [r["peak_working_set"] for r in runs]
            runs_out[key] = {
                "warmup": warm, "runs": runs,
                "wall_median_s": statistics.median(walls), "wall_min_s": min(walls), "wall_max_s": max(walls),
                "wall_stdev_s": round(statistics.stdev(walls), 3) if len(walls) > 1 else 0.0,
                "peak_ws_median": statistics.median(peaks), "peak_ws_max": max(peaks),
            }
            print(key, runs_out[key]["wall_median_s"], runs_out[key]["peak_ws_median"], flush=True)
            Path(args.out).write_text(json.dumps(report, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()

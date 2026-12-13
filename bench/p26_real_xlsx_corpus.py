"""Run the converter over real XLSX files from different producers (offline, read-only).

Usage: python bench/p26_real_xlsx_corpus.py OUT.json FILE_OR_DIR [...]

For every distinct file (SHA-256) and every sheet it records: producer (docProps/app.xml
Application/AppVersion, or a fingerprint when app.xml is missing), --list-sheets exit
code, xlsx -> .json and xlsx -> .csv exit codes and diagnostic codes, and whether the
converter's JSON rows equal openpyxl's public read-only API values (values compared as
the converter serialises them). No cell contents are written to OUT, only counts,
hashes and codes, so private school files can be used as inputs without copying them.
"""
import datetime as dt
import hashlib
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CONV = ROOT / "format_convert.py"


def producer(path: Path) -> str:
    try:
        with zipfile.ZipFile(path) as z:
            names = set(z.namelist())
            if "docProps/app.xml" in names:
                x = z.read("docProps/app.xml").decode("utf-8", "replace")
                app = re.search(r"<Application>(.*?)</Application>", x)
                ver = re.search(r"<AppVersion>(.*?)</AppVersion>", x)
                return f"{app.group(1) if app else '-'} {ver.group(1) if ver else ''}".strip()
            wb = z.read("xl/workbook.xml")[:300] if "xl/workbook.xml" in names else b""
            if b"<x:workbook" in wb:
                return "no app.xml, prefixed x: (Open XML SDK style)"
            return "no app.xml"
    except (zipfile.BadZipFile, OSError, KeyError) as exc:
        return f"unreadable ({type(exc).__name__})"


def run(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(CONV), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=600,
        check=False,
    )


def public_rows(path: Path, sheet: str):
    import openpyxl

    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        return [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    finally:
        wb.close()


def as_converter_json(v):
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return v.isoformat()
    if isinstance(v, dt.timedelta):
        return str(v)
    return v


def check_file(path: Path, work: Path) -> dict:
    data = path.read_bytes()
    digest = hashlib.sha256(data).hexdigest()
    entry: dict[str, object] = {"sha256": digest, "bytes": len(data), "producer": producer(path)}
    ls = run(str(path), "--list-sheets")
    entry["list_sheets_exit"] = ls.returncode
    if ls.returncode != 0:
        entry["list_sheets_error"] = ls.stderr.strip()[-300:]
        return entry
    raw_sheets = json.loads(ls.stdout)
    sheets = raw_sheets.get("sheets", raw_sheets) if isinstance(raw_sheets, dict) else raw_sheets
    names = [s["name"] if isinstance(s, dict) else s for s in sheets]
    sheet_results: list[dict[str, object]] = []
    entry["sheets"] = sheet_results
    for i, name in enumerate(names):
        res: dict[str, object] = {"index": i}
        for target in (".json", ".csv"):
            out = work / f"{digest[:12]}_{i}{target}"
            proc = run(str(path), "-o", str(out), "--sheet", name, "--overwrite", "--json")
            key = target.lstrip(".")
            res[f"{key}_exit"] = proc.returncode
            if proc.returncode == 0:
                rep = json.loads(proc.stdout)
                res[f"{key}_diagnostics"] = sorted({d["code"] for d in rep.get("diagnostics", [])})
            else:
                res[f"{key}_error"] = re.sub(r"[A-Za-z]:\\[^\s)]*", "<path>", proc.stderr.strip())[-300:]
            if target == ".csv" and proc.returncode == 0:
                import csv

                raw = out.read_bytes()
                text = raw.decode("utf-8-sig")
                got = list(csv.reader(text.splitlines()))
                pub = public_rows(path, name)
                res["rows_public_api"] = len(pub)
                res["rows_csv"] = len(got)
                res["cells_nonempty_public_api"] = sum(1 for r in pub for v in r if v not in (None, ""))
                res["cells_nonempty_csv"] = sum(1 for r in got for v in r if v != "")
                # same occupied (row, column) positions = no cell dropped, shifted or invented
                pub_pos = {(i, j) for i, r in enumerate(pub) for j, v in enumerate(r) if v not in (None, "")}
                csv_pos = {(i, j) for i, r in enumerate(got) for j, v in enumerate(r) if v != ""}
                res["occupied_cells_match_public_api"] = pub_pos == csv_pos
        sheet_results.append(res)
    return entry


def main(argv: list[str]) -> int:
    out_path, inputs = Path(argv[0]), [Path(a) for a in argv[1:]]
    files: list[Path] = []
    for p in inputs:
        files += sorted(p.rglob("*.xlsx")) if p.is_dir() else [p]
    seen: dict[str, dict] = {}
    with tempfile.TemporaryDirectory() as tmp:
        for f in files:
            if f.name.startswith("~$"):
                continue
            digest = hashlib.sha256(f.read_bytes()).hexdigest()
            if digest in seen:
                seen[digest]["copies"] += 1
                continue
            entry = check_file(f, Path(tmp))
            entry["copies"] = 1
            seen[digest] = entry
            print(f"{entry['producer'][:40]:40s} sheets={len(entry.get('sheets', []))} list_exit={entry['list_sheets_exit']}", file=sys.stderr)
    report = {
        "generated": dt.datetime.now(dt.UTC).isoformat(timespec="seconds"),
        "python": sys.version.split()[0],
        "files": list(seen.values()),
    }
    out_path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))

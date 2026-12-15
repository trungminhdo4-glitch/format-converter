"""Reproducible end-user demo for format_convert (offline, from source, ~10 s).

    python examples/demo.py   # runs in a fresh temporary folder, removes it afterwards
    python examples/demo.py --keep  # keeps the folder and prints its path

Every step checks its own result; exit code 0 means the demo behaved as documented.
"""
import json
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

CONV = Path(__file__).resolve().parent.parent / "format_convert.py"


def cli(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(CONV), *args], capture_output=True, text=True, encoding="utf-8", check=False
    )


def step(title: str, ok: bool, detail: str) -> bool:
    print(f"[{'OK ' if ok else 'BAD'}] {title}: {detail}")
    return ok


def main() -> int:
    keep = "--keep" in sys.argv[1:]
    work = Path(tempfile.mkdtemp(prefix="format-convert-demo-"))
    results = []
    try:
        # A German Excel CSV: Windows-1252, ';' separator, decimal comma, leading-zero postcodes.
        src = work / "kunden.csv"
        src.write_bytes("PLZ;Ort;Umsatz\n01067;Dresden;12,50\n80331;München;7,00\n".encode("cp1252"))

        p = cli(str(src), "--inspect", "--to", ".xlsx", "--json")
        rep = json.loads(p.stdout) if p.returncode == 0 else {}
        results.append(step("1 inspect", p.returncode == 0 and rep.get("can_convert") is True
                            and rep["inputs"][0]["encoding"] == "cp1252",
                            f"encoding={rep.get('inputs', [{}])[0].get('encoding')}, "
                            f"delimiter={rep.get('inputs', [{}])[0].get('delimiter')!r}, rows={rep.get('schema', {}).get('row_count')}"))

        xlsx = work / "kunden.xlsx"
        p = cli(str(src), "-o", str(xlsx), "--audit", "--json")
        rep = json.loads(p.stdout) if p.returncode == 0 else {}
        audit = rep.get("audit", {})
        results.append(step("2 CSV -> XLSX + audit", p.returncode == 0 and audit.get("status") == "clean",
                            f"audit={audit.get('status')}, diagnostics={[d['code'] for d in rep.get('diagnostics', [])]}"))

        js = work / "kunden.json"
        p = cli(str(xlsx), "-o", str(js))
        data = json.loads(js.read_text(encoding="utf-8")) if p.returncode == 0 else None
        results.append(step("3 XLSX -> JSON", data == [
            {"PLZ": "01067", "Ort": "Dresden", "Umsatz": "12,50"},
            {"PLZ": "80331", "Ort": "München", "Umsatz": "7,00"},
        ], f"{data}"))

        csv_back = work / "kunden-zurueck.csv"
        p = cli(str(js), "-o", str(csv_back), "--audit", "--json")
        rep = json.loads(p.stdout) if p.returncode == 0 else {}
        loss = rep.get("audit", {}).get("summary", {}).get("by_outcome", {}).get("unexpected_loss")
        results.append(step("4 JSON -> CSV roundtrip", p.returncode == 0 and loss == 0,
                            f"unexpected_loss={loss}, first line={csv_back.read_text(encoding='utf-8').splitlines()[:1] if csv_back.exists() else None}"))

        nested = work / "verschachtelt.json"
        nested.write_text('[{"id": 1, "tags": ["a", "b"]}]', encoding="utf-8")
        refused = work / "verschachtelt.csv"
        refused.write_text("bestehende Datei\n", encoding="utf-8")
        p = cli(str(nested), "-o", str(refused), "--overwrite")
        results.append(step("5 fail-closed", p.returncode == 2
                            and refused.read_text(encoding="utf-8") == "bestehende Datei\n",
                            f"exit={p.returncode}, {p.stderr.strip()[:80]}, existing file untouched"))

        p = cli(str(src), "-o", str(work / "kunden.xlsx"))
        results.append(step("6 no silent overwrite", p.returncode == 2 and "--overwrite" in p.stderr,
                            p.stderr.strip()[:80]))
    finally:
        if keep:
            print(f"Demo-Ordner: {work}")
        else:
            shutil.rmtree(work, ignore_errors=True)
    print("DEMO OK" if all(results) else "DEMO FEHLGESCHLAGEN")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())

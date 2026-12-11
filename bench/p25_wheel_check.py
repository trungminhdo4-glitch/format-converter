"""Prepared wheel / install / uninstall / clean-environment check (Phase 25).

Default is a dry run: it only reports whether the prerequisites exist and prints the
steps. --execute runs them, and refuses unless every build wheel in WHEELHOUSE matches
the SHA-256 the owner approved in setup-notes/p24-build-tools-approval.md. Nothing is
downloaded: pip runs with --no-index against the local wheelhouse only.

usage: python bench/p25_wheel_check.py [--execute --wheelhouse DIR --workdir DIR]
"""
import argparse
import hashlib
import importlib.util
import subprocess
import sys
import venv
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
# From setup-notes/p24-build-tools-approval.md (minimal set: setuptools + wheel).
APPROVED = {
    "setuptools-84.2.1-py3-none-any.whl": "ca140b45d5325a9478f880e351484f62fef15f336462e449ca0c03c873d589c2",
    "wheel-0.48.0-py3-none-any.whl": "3217dcc807155e45db462d7ef2431f5ddda0d7273b700d05a67b271ceb1287ab",
}
RUNTIME = ("reportlab", "openpyxl", "docx", "PIL", "pypdf")


def steps(work: Path, house: Path) -> list[list[str]]:
    build_py = str(work / "build-venv" / "Scripts" / "python.exe")
    clean_py = str(work / "clean-venv" / "Scripts" / "python.exe")
    dist = str(work / "dist")
    return [
        # 1. build the wheel offline in its own venv (setuptools + wheel from the wheelhouse)
        [build_py, "-m", "pip", "install", "--no-index", "--find-links", str(house), "--require-hashes",
         "-r", str(work / "build-requirements.txt")],
        [build_py, "-m", "pip", "wheel", "--no-index", "--no-build-isolation", "--no-deps", "-w", dist, str(ROOT)],
        # 2. install into a clean venv; runtime deps must also come from the wheelhouse
        [clean_py, "-m", "pip", "install", "--no-index", "--find-links", str(house), "--find-links", dist,
         "format-converter"],
        [clean_py, "-c", "import format_convert, format_convert_ops, format_convert_ui, format_convert_audit"],
        [str(work / "clean-venv" / "Scripts" / "format-convert.exe"), "--list"],
        # 3. uninstall leaves no module or entry point behind
        [clean_py, "-m", "pip", "uninstall", "-y", "format-converter"],
        [clean_py, "-c", "import importlib.util,sys; sys.exit(importlib.util.find_spec('format_convert') is not None)"],
    ]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--execute", action="store_true")
    ap.add_argument("--wheelhouse", type=Path)
    ap.add_argument("--workdir", type=Path)
    args = ap.parse_args()
    missing = [m for m in ("setuptools", "wheel") if importlib.util.find_spec(m) is None]
    print(f"python {sys.version.split()[0]}; missing in system python: {missing or 'none'}")
    print("runtime deps present:", {m: importlib.util.find_spec(m) is not None for m in RUNTIME})
    work = args.workdir or Path("<WORKDIR>")
    house = args.wheelhouse or Path("<WHEELHOUSE>")
    for cmd in steps(work, house):
        print("STEP:", " ".join(cmd))
    if not args.execute:
        print("DRY RUN: nothing executed (needs owner approval of setuptools/wheel first)")
        return 0
    if not (args.wheelhouse and args.workdir):
        print("--execute needs --wheelhouse and --workdir", file=sys.stderr)
        return 2
    for name, digest in APPROVED.items():
        path = house / name
        if not path.is_file() or hashlib.sha256(path.read_bytes()).hexdigest() != digest:
            print(f"BLOCKED: {name} missing or hash differs from the approval note", file=sys.stderr)
            return 2
    work.mkdir(parents=True, exist_ok=True)
    (work / "build-requirements.txt").write_text(
        "".join(f"{n.split('-')[0]}=={n.split('-')[1]} --hash=sha256:{d}\n" for n, d in APPROVED.items()),
        encoding="utf-8",
    )
    for name in ("build-venv", "clean-venv"):
        venv.create(work / name, with_pip=True, clear=True)
    for cmd in steps(work, house):
        print("RUN:", " ".join(cmd), flush=True)
        if subprocess.run(cmd, check=False).returncode != 0:
            print("FAILED at the step above", file=sys.stderr)
            return 1
    print("OK: wheel built, installed in a clean venv, imported, CLI ran, uninstalled cleanly")
    return 0


if __name__ == "__main__":
    sys.exit(main())

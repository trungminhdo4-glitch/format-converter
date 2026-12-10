"""Universeller Datei-Formatkonverter (offline, fail-closed).

Verwendung durch Agenten, CLI und lokale Weboberflaeche:
  python format_convert.py EINGABE -o AUSGABE [--overwrite] [--sheet BLATT] [--json]
  python format_convert.py EINGABE --inspect [--to .json] [--sheet BLATT] [--preview-rows 5] [--json]
  python format_convert.py *.csv --batch --to .json --output-dir ./out [--overwrite] [--json]
  python format_convert.py --list
  python format_convert.py Mappe.xlsx --list-sheets
  python format_convert.py A.pdf B.pdf -o GESAMT.pdf   (PDF-Merge)
  python format_convert.py A.png B.jpg -o BILDER.pdf   (Bilder-PDF)
  python format_convert.py --ui [--port 8765]          (lokale Offline-UI)

Unterstuetzte Matrix (--list zeigt sie als JSON):
  .md/.txt/.html -> .pdf / .docx / .txt / .md
  .csv           -> .xlsx / .json / .jsonl / .md / .txt / .pdf
  .json          -> .xlsx / .csv / .jsonl / .md / .txt / .pdf
  .jsonl         -> .xlsx / .csv / .json / .md / .txt / .pdf
  .xlsx          -> .csv / .json / .jsonl / .md / .txt / .pdf
  .docx          -> .txt / .md / .pdf
  .png/.jpg/.jpeg-> .pdf (ein Bild pro Seite; mehrere Bilder moeglich)
  .pdf + .pdf    -> .pdf (Merge, pypdf)

Absichtlich NICHT enthalten: Audio/Video/Archive/Ausfuehrbares/Office-Makros.
Unbekannte Endungen und fehlende Abhaengigkeiten brechen mit klarer
Fehlermeldung ab (Exit != 0), statt Teilergebnisse zu liefern.
Keine Netzwerkzugriffe, keine Secrets, atomares Schreiben.
"""
import argparse
import contextvars
import csv
import datetime as dt
import decimal
import io
import json
import math
import os
import re
import shutil
import struct
import sys
import tempfile
from collections.abc import Sequence
from contextlib import closing, contextmanager
from html import escape
from html.parser import HTMLParser
from itertools import chain
from pathlib import Path
from typing import NoReturn
import zipfile
import zlib
from zipfile import BadZipFile

DEPS = {
    "pdf": ("reportlab", "reportlab"),
    "xlsx": ("openpyxl", "openpyxl"),
    "docx": ("python-docx", "docx"),
    "image": ("Pillow", "PIL"),
    "pdfmerge": ("pypdf", "pypdf"),
}

IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg"}
TABULAR_SUFFIXES = {".csv", ".json", ".jsonl", ".xlsx"}
TEXT_SUFFIXES = {".md", ".txt", ".html", ".htm", ".docx"}

MATRIX = {
    ".md": [".pdf", ".docx", ".txt", ".md"],
    ".txt": [".pdf", ".docx", ".txt", ".md"],
    ".html": [".pdf", ".docx", ".txt", ".md"],
    ".htm": [".pdf", ".docx", ".txt", ".md"],
    ".csv": [".xlsx", ".json", ".jsonl", ".md", ".txt", ".pdf"],
    ".json": [".xlsx", ".csv", ".jsonl", ".md", ".txt", ".pdf"],
    ".jsonl": [".xlsx", ".csv", ".json", ".md", ".txt", ".pdf"],
    ".xlsx": [".csv", ".json", ".jsonl", ".md", ".txt", ".pdf"],
    ".docx": [".txt", ".md", ".pdf"],
    ".png": [".pdf"],
    ".jpg": [".pdf"],
    ".jpeg": [".pdf"],
    ".pdf": [".pdf"],
}

REFUSED = {
    ".exe", ".msi", ".bat", ".ps1", ".zip", ".7z", ".rar",
    ".mp3", ".mp4", ".avi", ".mkv", ".wav", ".mov",
}

XLSX_TITLE_REPLACEMENTS = str.maketrans(dict.fromkeys("[]:*?/\\", "_"))
IEEE754_MAX_SAFE_INT = (1 << 53) - 1  # 9007199254740991 (~15-16 significant digits)
MAX_ZIP_UNCOMPRESSED_BYTES = 100 * 1024 * 1024  # 100 MiB safety limit for DOCX/XLSX ZIP archives
MAX_ZIP_ENTRIES = 2000
MAX_ZIP_CONTAINER_BYTES = 100 * 1024 * 1024  # file size read into memory before any ZIP parsing
_ZIP_MAX_CD_RECORD = 2048  # generous bytes per central-directory record (46 + name + extra + comment)
_ZIP_VERIFY_CHUNK = 1024 * 1024
_WINDOWS_RESERVED_NAMES = frozenset(
    {"CON", "PRN", "AUX", "NUL"}
    | {f"COM{i}" for i in range(1, 10)}
    | {f"LPT{i}" for i in range(1, 10)}
)

_ACTIVE_DIAGNOSTICS: contextvars.ContextVar[list[dict] | None] = contextvars.ContextVar(
    "_ACTIVE_DIAGNOSTICS", default=None
)
_CAPTURE_ERRORS: contextvars.ContextVar[bool] = contextvars.ContextVar(
    "_CAPTURE_ERRORS", default=False
)


class ConversionError(Exception):
    """Structured fail-closed conversion error used in batch/inspect/UI contexts."""


def _emit_diagnostic(code: str, severity: str, message: str):
    sink = _ACTIVE_DIAGNOSTICS.get()
    if sink is None:
        return
    entry = {"code": code, "severity": severity, "message": message}
    if entry not in sink:
        sink.append(entry)


@contextmanager
def _capture_context(capture_errors: bool = False):
    diags: list[dict] = []
    t_diag = _ACTIVE_DIAGNOSTICS.set(diags)
    t_err = _CAPTURE_ERRORS.set(capture_errors)
    try:
        yield diags
    finally:
        _ACTIVE_DIAGNOSTICS.reset(t_diag)
        _CAPTURE_ERRORS.reset(t_err)


XLSX_MAX_CELL_TEXT_LENGTH = 32_767


def fail(msg: str) -> NoReturn:
    if _CAPTURE_ERRORS.get():
        raise ConversionError(msg)
    print(f"FEHLER: {msg}", file=sys.stderr)
    raise SystemExit(2)


def need(mod):
    try:
        return __import__(mod)
    except ImportError:
        pkg = next((p for p, m in DEPS.items() if m[1] == mod), mod)
        fail(f"Abhaengigkeit fehlt: {pkg} (pip install {pkg})")


def normalize_ext(ext: str) -> str:
    ext = ext.strip().lower()
    if ext and not ext.startswith("."):
        ext = "." + ext
    return ext


def _is_windows_reserved_name(name: str) -> bool:
    """Return True if a filename (with or without extension/trailing spaces/dots) is a Windows device name."""
    cleaned = name.rstrip(" .")
    if not cleaned:
        return False
    base = cleaned.split(".", 1)[0].rstrip(" ").upper()
    return base in _WINDOWS_RESERVED_NAMES


def _validate_local_path(raw_path, role: str = "Pfad", check_leaf_name: bool = True) -> Path:
    """Validate a local filesystem path against Windows/offline edge cases (UNC, drive-relative, reserved names, ADS)."""
    text = os.fspath(raw_path) if not isinstance(raw_path, str) else raw_path
    if not isinstance(text, str) or not text.strip():
        fail(f"Ungueltiger {role}: leerer Pfad")
    if "\x00" in text:
        fail(f"Ungueltiger {role} (NUL-Byte): {text!r}")

    # Reject UNC network paths (\\server\share, //server/share, \\?\UNC\...) to preserve offline/no-SMB guarantee.
    # Allow Windows extended-length local drive paths like \\?\C:\...
    is_ext_local = len(text) >= 7 and text.startswith("\\\\?\\") and text[4].isalpha() and text[5] == ":" and text[6] in ("\\", "/")
    if not is_ext_local and (text.startswith("\\\\") or text.startswith("//")):
        fail(f"UNC-Netzwerkpfade sind im Offline-Modus nicht erlaubt ({role}): {text}")

    # Reject Windows drive-relative paths like C:foo.csv (ambiguous per-drive CWD)
    if len(text) >= 2 and text[0].isalpha() and text[1] == ":" and (len(text) == 2 or text[2] not in ("\\", "/")):
        fail(f"Laufwerks-relativer Pfad nicht erlaubt ({role}): {text}")

    path = Path(text)
    # Inspect filename components for reserved Windows device names and NTFS ADS colons
    check_parts = [p for p in path.parts if p and p not in ("\\", "/", ".", "..")]
    for idx, part in enumerate(check_parts):
        # Skip drive root like "C:\\" or "\\\\?\\C:\\"
        if idx == 0 and (part.endswith(":\\") or part.endswith(":/") or part.startswith("\\\\?\\")):
            continue
        if ":" in part:
            fail(f"Ungueltiger Doppelpunkt/NTFS-Stream im {role}: {part!r}")
        if _is_windows_reserved_name(part):
            fail(f"Reservierter Windows-Geraetename nicht erlaubt ({role}): {part!r}")

    if check_leaf_name:
        leaf = path.name
        if leaf and leaf not in (".", "..") and leaf.endswith((" ", ".")):
            fail(f"Dateiname darf nicht mit Leerzeichen oder Punkt enden ({role}): {leaf!r}")

    return path


def _zip_directory_bounds(data: bytes) -> tuple[int, int] | None:
    """(entry count, central directory size) from the end record, ZIP64-aware; None if absent."""
    eocd = data.rfind(b"PK\x05\x06", max(0, len(data) - 22 - 0xFFFF))
    if eocd < 0 or eocd + 22 > len(data):
        return None
    count, cd_size = struct.unpack_from("<xxxxxxxxHHI", data, eocd)[1:]
    if count == 0xFFFF or cd_size == 0xFFFFFFFF:
        loc = eocd - 20
        if loc < 0 or data[loc:loc + 4] != b"PK\x06\x07":
            return None
        rec = struct.unpack_from("<Q", data, loc + 8)[0]
        if rec + 56 > len(data) or data[rec:rec + 4] != b"PK\x06\x06":
            return None
        count, cd_size = struct.unpack_from("<QQ", data, rec + 32)
    return count, cd_size


def _check_zip_safety(
    path: Path,
    label: str,
    max_uncompressed_bytes: int = MAX_ZIP_UNCOMPRESSED_BYTES,
    max_entries: int = MAX_ZIP_ENTRIES,
    max_container_bytes: int = MAX_ZIP_CONTAINER_BYTES,
) -> bytes:
    """Check a ZIP-based Office container (DOCX/XLSX) and return the bytes that were checked.

    The file is read once (size-capped); callers parse the returned bytes, so a file
    replaced after the check is never parsed (no TOCTOU re-open by path).
    """
    try:
        with open(path, "rb") as handle:
            data = handle.read(max_container_bytes + 1)
    except OSError as exc:
        fail(f"{label} kann nicht geoeffnet werden: {path} ({exc})")
    if len(data) > max_container_bytes:
        fail(f"{label} ueberschreitet Sicherheitslimit fuer Dateigroesse (> {max_container_bytes} Bytes): {path}")
    # zipfile materializes one ZipInfo (~0.5 KiB) per central-directory record before
    # infolist() exists, so bound count and directory size from the end record first.
    bounds = _zip_directory_bounds(data)
    if bounds is not None:
        count, cd_size = bounds
        if count > max_entries:
            fail(f"{label} ueberschreitet Sicherheitslimit ({count} > {max_entries} ZIP-Eintraege): {path}")
        if cd_size > max_entries * _ZIP_MAX_CD_RECORD:
            fail(
                f"{label} ueberschreitet Sicherheitslimit fuer die Central Directory "
                f"({cd_size} > {max_entries * _ZIP_MAX_CD_RECORD} Bytes): {path}"
            )
    try:
        with zipfile.ZipFile(io.BytesIO(data), "r") as zf:
            infos = zf.infolist()
            if len(infos) > max_entries:
                fail(
                    f"{label} ueberschreitet Sicherheitslimit ({len(infos)} > {max_entries} ZIP-Eintraege): {path}"
                )
            names = set()
            for info in infos:
                if info.filename in names:
                    fail(f"{label} enthaelt doppelte ZIP-Eintraege ({info.filename}): {path}")
                names.add(info.filename)
                if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                    # zipfile inflates bzip2/LZMA without an output bound per read call.
                    fail(
                        f"{label} nutzt nicht unterstuetztes ZIP-Kompressionsverfahren "
                        f"{info.compress_type} ({info.filename}): {path}"
                    )
            total_uncompressed = 0
            for info in infos:
                if info.file_size < 0:
                    fail(f"{label} enthaelt ungueltige ZIP-Groessenangabe: {path}")
                total_uncompressed += info.file_size
                if total_uncompressed > max_uncompressed_bytes:
                    fail(
                        f"{label} ueberschreitet Sicherheitslimit fuer entpackte Groesse "
                        f"({total_uncompressed} > {max_uncompressed_bytes} Bytes): {path}"
                    )
            # Declared sizes are attacker-controlled metadata, not a resource bound:
            # inflate every entry in bounded chunks and count the bytes that really
            # come out, before any Office parser calls ZipFile.read() on a member.
            actual_total = 0
            for info in infos:
                if info.is_dir():
                    continue
                actual = 0
                with zf.open(info) as member:
                    while True:
                        try:
                            # zipfile caps output at the declared size and then checks the CRC,
                            # so an understated size ends here instead of inflating unbounded.
                            chunk = member.read(min(_ZIP_VERIFY_CHUNK, info.file_size - actual + 1))
                        except (BadZipFile, EOFError, zlib.error) as exc:
                            fail(
                                f"{label} hat inkonsistente ZIP-Metadaten oder beschaedigte Daten "
                                f"({info.filename}: {exc}): {path}"
                            )
                        if not chunk:
                            break
                        actual += len(chunk)
                        actual_total += len(chunk)
                        if actual_total > max_uncompressed_bytes:
                            fail(
                                f"{label} ueberschreitet Sicherheitslimit fuer entpackte Groesse "
                                f"(tatsaechlich > {max_uncompressed_bytes} Bytes): {path}"
                            )
                        if actual > info.file_size:
                            fail(
                                f"{label} hat inkonsistente ZIP-Metadaten ({info.filename}: mehr Daten "
                                f"als die angegebenen {info.file_size} Bytes): {path}"
                            )
                if actual != info.file_size:
                    fail(
                        f"{label} hat inkonsistente ZIP-Metadaten ({info.filename}: {actual} statt "
                        f"{info.file_size} Bytes): {path}"
                    )
    except (OSError, BadZipFile, EOFError, zlib.error, NotImplementedError, RuntimeError) as exc:
        fail(f"{label} kann nicht geoeffnet werden: {path} ({exc})")
    return data


def _validate_target_ext(ext: str) -> str:
    """Validate that a normalized target extension is a simple extension without path traversal."""
    norm = normalize_ext(ext)
    if (
        not norm
        or len(norm) < 2
        or "/" in norm
        or "\\" in norm
        or ".." in norm
        or "\x00" in norm
        or any(ch.isspace() for ch in norm)
        or norm.count(".") != 1
    ):
        fail(f"Ungueltiges Zielformat: {ext!r}")
    return norm


def _has_leading_zero_code(value) -> bool:
    if not isinstance(value, str):
        return False
    s = value.strip()
    return len(s) >= 2 and s[0] == "0" and s.isdigit()


def _decode_text_bytes(raw: bytes, filename: str, allow_latin1: bool = True) -> tuple[str, str]:
    """Decode UTF-8 (with/without BOM), CP1252, or Latin-1. Refuses NUL bytes (UTF-16/binary)."""
    if b"\x00" in raw:
        fail(f"{filename}: keine UTF-8/ANSI-Datei (UTF-16 oder binaer?) - als UTF-8 speichern")
    has_bom = raw.startswith(b"\xef\xbb\xbf")
    try:
        return raw.decode("utf-8-sig"), ("utf-8-bom" if has_bom else "utf-8")
    except UnicodeDecodeError:
        pass
    encodings = ("cp1252", "latin-1") if allow_latin1 else ("cp1252",)
    for enc in encodings:
        try:
            return raw.decode(enc), enc
        except UnicodeDecodeError:
            continue
    fail(f"{filename}: Zeichenkodierung weder UTF-8 noch Windows-1252/Latin-1")


class _TextExtractor(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts = []

    def handle_data(self, data):
        text = data.strip()
        if text:
            self.parts.append(text)


def read_text_input(path, suffix):
    path = Path(path)
    if suffix in (".md", ".txt"):
        text, enc = _decode_text_bytes(path.read_bytes(), path.name)
        if enc in ("cp1252", "latin-1"):
            _emit_diagnostic(
                "legacy_encoding",
                "info",
                f"Textdatei {path.name} als {enc} erkannt und nach UTF-8 konvertiert.",
            )
        return text
    if suffix in (".html", ".htm"):
        text, enc = _decode_text_bytes(path.read_bytes(), path.name)
        if enc in ("cp1252", "latin-1"):
            _emit_diagnostic(
                "legacy_encoding",
                "info",
                f"HTML-Datei {path.name} als {enc} erkannt und nach UTF-8 konvertiert.",
            )
        parser = _TextExtractor()
        parser.feed(text)
        _emit_diagnostic(
            "html_text_extraction",
            "info",
            "HTML-Konvertierung extrahiert nur Textinhalte; Layout, Styles und Skripte werden nicht uebernommen.",
        )
        return "\n".join(parser.parts)
    if suffix == ".docx":
        docx = need("docx")
        checked = _check_zip_safety(path, "DOCX")
        try:
            doc = docx.Document(io.BytesIO(checked))
        except Exception as exc:
            fail(f"DOCX kann nicht geoeffnet werden: {path} ({exc})")
        heads = []
        for p in doc.paragraphs:
            t = p.text.strip()
            if t:
                heads.append(("# " if p.style.name.startswith("Heading 1") else "") + t)
        if doc.tables:
            _emit_diagnostic(
                "docx_layout_simplified",
                "warning",
                f"DOCX enthaelt {len(doc.tables)} Tabelle(n) und komplexes Layout; nur Absaetze und Ueberschriften werden uebernommen.",
            )
        else:
            _emit_diagnostic(
                "docx_layout_simplified",
                "info",
                "DOCX-Export uebernimmt Text und Ueberschriften; komplexes Seitenlayout bleibt nicht erhalten.",
            )
        return "\n\n".join(heads)
    fail(f"kein Text-Import fuer {suffix}")


def read_csv_text_with_meta(path: Path) -> tuple[str, str]:
    """UTF-8 (with/without BOM), Windows-1252, or Latin-1. Refuses NUL bytes (UTF-16/binary)."""
    raw = path.read_bytes()
    if b"\x00" in raw:
        fail(f"{path.name}: keine UTF-8/ANSI-CSV (UTF-16 oder binaer?) - in Excel als 'CSV UTF-8' speichern")
    text, enc = _decode_text_bytes(raw, path.name, allow_latin1=True)
    return text, enc


def read_csv_text(path):
    """UTF-8 (with/without BOM), else Windows-1252/Latin-1."""
    text, _ = read_csv_text_with_meta(Path(path))
    return text


def csv_delimiter(text):
    """Separator of the first CSV record: the most frequent of , ; TAB | outside double quotes (tie -> ',')."""
    counts = {",": 0, ";": 0, "\t": 0, "|": 0}
    quoted = False
    at_field_start = True
    characters = iter(enumerate(text))
    for index, ch in characters:
        if quoted:
            if ch == '"':
                if text[index + 1:index + 2] == '"':
                    next(characters)
                else:
                    quoted = False
            continue
        if ch in "\r\n":
            break
        if ch == '"' and at_field_start:
            quoted = True
        at_field_start = ch in counts
        if at_field_start:
            counts[ch] += 1
    return max(counts, key=lambda c: (counts[c], c == ","))


def open_workbook(path: Path, data_only: bool = True, checked: bytes | None = None):
    """Open a workbook from bytes that passed _check_zip_safety (checked now unless given)."""
    oxl = need("openpyxl")
    from openpyxl.utils.exceptions import InvalidFileException

    if checked is None:
        checked = _check_zip_safety(path, "XLSX")
    try:
        return closing(oxl.load_workbook(io.BytesIO(checked), read_only=True, data_only=data_only))
    except (OSError, BadZipFile, InvalidFileException) as exc:
        fail(f"XLSX kann nicht geöffnet werden: {path} ({exc})")


def _select_worksheet(workbook, sheet: str | None):
    worksheet = workbook.active
    if sheet:
        if sheet not in [ws.title for ws in workbook.worksheets]:
            fail(f"Tabellenblatt fehlt: {sheet!r} (--list-sheets zeigt die Namen)")
        worksheet = workbook[sheet]
    if worksheet not in workbook.worksheets:
        fail("Kein aktives Tabellenblatt (--list-sheets zeigt die Namen)")
    return worksheet


@contextmanager
def worksheet_rows(path: Path, sheet: str | None, checked: bytes | None = None):
    with open_workbook(path, data_only=True, checked=checked) as workbook:
        worksheet = _select_worksheet(workbook, sheet)
        yield worksheet.iter_rows(values_only=True)


def _validate_flat_json_record(item: object, label: str) -> dict[str, object]:
    if not isinstance(item, dict):
        fail(f"{label} muss ein Objekt sein")
    for value in item.values():
        if isinstance(value, (dict, list)):
            fail(f"{label} enthaelt einen verschachtelten Zellwert")
        if isinstance(value, float) and not math.isfinite(value):
            fail(f"{label} enthaelt eine nicht endliche Zahl")
    return item


def _unique_json_object(pairs):
    """object_pairs_hook: json.loads would silently keep only the last duplicate key."""
    item = {}
    for key, value in pairs:
        if key in item:
            fail(f"JSON-Objekt enthaelt den Schluessel {key!r} doppelt")
        item[key] = value
    return item


def read_json_records(path: Path, suffix: str) -> list[dict[str, object]]:
    if suffix == ".json":
        try:
            data = json.loads(path.read_text(encoding="utf-8-sig"), object_pairs_hook=_unique_json_object)
        except UnicodeDecodeError:
            fail(f"{path.name}: JSON-Eingabe muss UTF-8 sein")
        except json.JSONDecodeError as exc:
            fail(f"{path.name}: fehlerhaftes JSON (Zeile {exc.lineno}, Spalte {exc.colno})")
        items = data if isinstance(data, list) else [data]
        return [
            _validate_flat_json_record(item, f"JSON: Datensatz {row_number}")
            for row_number, item in enumerate(items, 1)
        ]
    if suffix == ".jsonl":
        try:
            raw_text = path.read_text(encoding="utf-8-sig")
        except UnicodeDecodeError:
            fail(f"{path.name}: JSONL-Eingabe muss UTF-8 sein")
        records: list[dict[str, object]] = []
        for line_number, raw_line in enumerate(raw_text.splitlines(), 1):
            if not raw_line.strip():
                continue
            try:
                item = json.loads(raw_line, object_pairs_hook=_unique_json_object)
            except json.JSONDecodeError as exc:
                fail(f"{path.name}: fehlerhaftes JSONL (Zeile {line_number}, Spalte {exc.colno})")
            records.append(_validate_flat_json_record(item, f"JSONL: Zeile {line_number}"))
        return records
    fail(f"kein JSON-Import fuer {suffix}")


def _json_keys(items: Sequence[dict[str, object]]) -> list[str]:
    keys: list[str] = []
    for item in items:
        for key in item:
            if key not in keys:
                keys.append(key)
    return keys


def _load_json_records(path: Path):
    """(keys, records) of a .json/.jsonl table input (used by inspect/audit)."""
    path = Path(path)
    items = read_json_records(path, path.suffix.lower())
    return _json_keys(items), items


def _json_cell_value(value: object, row_number: int, column_name: str) -> object:
    if value is None or isinstance(value, (bool, int, str)):
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            fail(f"Nicht endliche Zahl in Zeile {row_number}, Spalte {column_name!r}")
        return value
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, decimal.Decimal):
        if not value.is_finite():
            fail(f"Nicht endliche Zahl in Zeile {row_number}, Spalte {column_name!r}")
        return str(value)
    fail(
        f"Nicht serialisierbarer Zellwert in Zeile {row_number}, "
        f"Spalte {column_name!r}: {type(value).__name__}"
    )


def table_to_records(header: Sequence[object], rows: Sequence[Sequence[object]]) -> list[dict[str, object]]:
    if not header and not any(rows):
        return []
    if not header:
        fail("Tabellen-Export nach JSON erfordert eine nicht-leere Kopfzeile")
    columns: list[str] = []
    seen: set[str] = set()
    for col_index, raw_name in enumerate(header, 1):
        name = "" if raw_name is None else str(raw_name)
        if name == "":
            fail(f"Leerer Spaltenname in Spalte {col_index}")
        if name in seen:
            fail(f"Doppelter Spaltenname in Spalte {col_index}: {name!r}")
        seen.add(name)
        columns.append(name)
    records: list[dict[str, object]] = []
    width = len(columns)
    for row_number, row in enumerate(rows, 2):
        if len(row) > width:
            fail(
                f"Tabellenzeile {row_number} hat mehr Spalten ({len(row)}) "
                f"als die Kopfzeile ({width})"
            )
        padded = list(row) + [""] * (width - len(row))
        records.append(
            {
                col_name: _json_cell_value(val, row_number, col_name)
                for col_name, val in zip(columns, padded)
            }
        )
    return records


def _scan_xlsx_formulas(path: Path, sheet: str | None, checked: bytes) -> tuple[int, int, list[str]]:
    """Compare formula cells (data_only=False) against cached values (data_only=True)."""
    formula_count = 0
    uncached_count = 0
    examples: list[str] = []
    with (
        open_workbook(path, data_only=False, checked=checked) as wb_f,
        open_workbook(path, data_only=True, checked=checked) as wb_v,
    ):
        ws_f = _select_worksheet(wb_f, sheet)
        ws_v = _select_worksheet(wb_v, sheet)
        for row_idx, (rf, rv) in enumerate(
            zip(ws_f.iter_rows(values_only=True), ws_v.iter_rows(values_only=True)),
            start=1,
        ):
            for col_idx, (vf, vv) in enumerate(zip(rf, rv), start=1):
                if isinstance(vf, str) and vf.startswith("="):
                    formula_count += 1
                    if vv is None:
                        uncached_count += 1
                        if len(examples) < 3:
                            examples.append(f"R{row_idx}C{col_idx}:{vf}")
    return formula_count, uncached_count, examples


# A SpreadsheetML formula is an element named f (optionally prefixed). Text cannot
# contain a raw "<", so a part without this tag holds no formula.
_XLSX_FORMULA_TAG = re.compile(rb"<(?:[A-Za-z_][\w.-]*:)?f[\s/>]")


def _xlsx_may_contain_formulas(checked: bytes) -> bool:
    """Cheap streaming byte scan of all parts; True if any formula element could exist."""
    overlap = 64
    with zipfile.ZipFile(io.BytesIO(checked)) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            tail = b""
            with zf.open(info) as member:
                while chunk := member.read(_ZIP_VERIFY_CHUNK):
                    window = tail + chunk
                    if _XLSX_FORMULA_TAG.search(window):
                        return True
                    tail = window[-overlap:]
    return False


def _emit_xlsx_formula_diagnostics(path: Path, sheet: str | None, checked: bytes | None = None):
    if checked is None:
        checked = _check_zip_safety(path, "XLSX")
    if _xlsx_may_contain_formulas(checked):
        # Two full parses (formulas and cached values): only when a formula can exist.
        formula_count, uncached_count, examples = _scan_xlsx_formulas(path, sheet, checked)
    else:
        formula_count, uncached_count, examples = 0, 0, []
    if uncached_count > 0:
        sample = f" (z. B. {', '.join(examples)})" if examples else ""
        _emit_diagnostic(
            "xlsx_formulas_uncached",
            "warning",
            f"{uncached_count} von {formula_count} Excel-Formeln haben keinen zwischengespeicherten Wert "
            f"und werden leer exportiert{sample}. Arbeitsmappe in Excel/LibreOffice neu berechnen und speichern.",
        )
    elif formula_count > 0:
        _emit_diagnostic(
            "xlsx_formulas_cached",
            "warning",
            f"{formula_count} Excel-Formeln werden als zwischengespeicherte Werte exportiert; "
            "Formellogik bleibt im Zielformat nicht erhalten.",
        )
    return formula_count, uncached_count


def read_table(path: Path, suffix, sheet=None):
    path = Path(path)
    if suffix == ".csv":
        text, enc = read_csv_text_with_meta(path)
        if enc in ("cp1252", "latin-1"):
            _emit_diagnostic(
                "legacy_encoding",
                "info",
                f"CSV-Datei {path.name} als {enc} erkannt und nach UTF-8 konvertiert.",
            )
        # Drop only the empty physical lines before the first record. Later
        # blank records and line breaks inside quoted fields are data.
        text = text.lstrip("\r\n")
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=csv_delimiter(text)))
        return rows[0] if rows else [], rows[1:]
    if suffix in (".json", ".jsonl"):
        items = read_json_records(path, suffix)
        keys = _json_keys(items)
        return keys, [[r.get(k, "") for k in keys] for r in items]
    if suffix == ".xlsx":
        checked = _check_zip_safety(path, "XLSX")
        _emit_xlsx_formula_diagnostics(path, sheet, checked)
        with worksheet_rows(path, sheet, checked) as source_rows:
            rows = [
                [value if value is not None else "" for value in row]
                for row in source_rows
            ]
        return (rows[0] if rows else []), rows[1:]
    fail(f"kein Tabellen-Import fuer {suffix}")


# A backslash only escapes ASCII punctuation (CommonMark); "\n" becomes "<br>".
_ESCAPING_BACKSLASH = re.compile(r"\\(?=[!-/:-@\[-`{-~\n])")
# Characters that open inline Markdown (code, emphasis, strikethrough, links).
_INLINE_ENTITIES = str.maketrans({
    "|": "&#124;", "`": "&#96;", "*": "&#42;", "_": "&#95;",
    "~": "&#126;", "[": "&#91;", "]": "&#93;", "\n": "<br>",
})


def _display_cell_value(value) -> str:
    if value is None:
        return ""
    if isinstance(value, (dt.datetime, dt.date, dt.time)):
        return value.isoformat()
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, allow_nan=False)
    return str(value)


def markdown_cell(value: object) -> str:
    """Render a cell value as literal text inside a GFM table cell.

    Inline delimiters become entities, so no code span, emphasis,
    strikethrough or link can open; a backslash that would escape the next
    character becomes an entity, so it stays visible.
    """
    text = "" if value is None else str(value)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return _ESCAPING_BACKSLASH.sub("&#92;", escape(text, quote=False)).translate(
        _INLINE_ENTITIES
    )


def _plain_cell(value: object) -> str:
    return "" if value is None else str(value)


def table_to_markdown(header, rows, *, escape_cells: bool = True):
    cell_text = markdown_cell if escape_cells else _plain_cell
    out = [
        "| " + " | ".join(map(cell_text, header)) + " |",
        "| " + " | ".join("---" for _ in header) + " |",
    ]
    out += ["| " + " | ".join(map(cell_text, r)) + " |" for r in rows]
    return "\n".join(out) + "\n"


def _xlsx_cell_value(value):
    if value is None:
        return None
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False, allow_nan=False)
    if isinstance(value, float) and not math.isfinite(value):
        fail("XLSX-Export enthaelt eine nicht endliche Zahl (NaN oder Infinity)")
    return value


def _pdf_safe_text(text: str) -> tuple[str, int]:
    """Encode text for ReportLab's built-in WinAnsi (CP1252) font, counting replaced characters."""
    try:
        text.encode("cp1252")
        return text, 0
    except UnicodeEncodeError:
        out = []
        replaced = 0
        for ch in text:
            try:
                ch.encode("cp1252")
                out.append(ch)
            except UnicodeEncodeError:
                out.append("?")
                replaced += 1
        return "".join(out), replaced


def write_pdf_text(target, title, text):
    rl = need("reportlab")
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(target), pagesize=A4)
    c.setTitle(title[:100])
    _, height = A4
    y = height - 20 * rl.lib.units.mm
    c.setFont("Helvetica", 10)
    total_replaced = 0
    for raw in text.splitlines() or [""]:
        line, replaced = _pdf_safe_text(raw)
        total_replaced += replaced
        while len(line) > 95:
            if y < 25 * rl.lib.units.mm:
                c.showPage()
                c.setFont("Helvetica", 10)
                y = height - 20 * rl.lib.units.mm
            c.drawString(20 * rl.lib.units.mm, y, line[:95])
            y -= 5 * rl.lib.units.mm
            line = line[95:]
        if y < 25 * rl.lib.units.mm:
            c.showPage()
            c.setFont("Helvetica", 10)
            y = height - 20 * rl.lib.units.mm
        if line.startswith("# "):
            c.setFont("Helvetica-Bold", 14)
            c.drawString(20 * rl.lib.units.mm, y, line[2:110])
            c.setFont("Helvetica", 10)
        else:
            c.drawString(20 * rl.lib.units.mm, y, line)
        y -= 5 * rl.lib.units.mm
    c.save()
    if total_replaced:
        _emit_diagnostic(
            "pdf_chars_replaced",
            "warning",
            f"{total_replaced} Zeichen ausserhalb WinAnsi/CP1252 wurden im PDF durch '?' ersetzt.",
        )


def write_pdf_table(target, title, header, rows):
    rl = need("reportlab")
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.pdfgen import canvas
    mm = rl.lib.units.mm
    page = landscape(A4)
    c = canvas.Canvas(str(target), pagesize=page)
    c.setTitle(title[:100])
    width, height = page
    cols = max(len(header), 1)
    col_w = (width - 30 * mm) / cols
    max_chars = max(8, min(40, int(col_w / (1.8 * mm))))
    safe_title, total_replaced = _pdf_safe_text(title[:110])
    truncated_cells = 0
    page_num = 1

    def draw_page_header(is_first: bool):
        nonlocal total_replaced, truncated_cells
        y_pos = height - 15 * mm
        c.setFont("Helvetica-Bold", 11)
        suffix_label = "" if is_first else f" (Fortsetzung, Seite {page_num})"
        c.drawString(15 * mm, y_pos, safe_title + suffix_label)
        y_pos -= 7 * mm
        c.setFont("Helvetica-Bold", 8)
        for i, cell in enumerate(list(header) + [""] * (cols - len(header))):
            raw_s = _display_cell_value(cell).replace("\r\n", " ").replace("\n", " ")
            if len(raw_s) > max_chars:
                truncated_cells += 1
                raw_s = raw_s[: max_chars - 1] + "..." if max_chars > 3 else raw_s[:max_chars]
            safe_s, rep = _pdf_safe_text(raw_s)
            total_replaced += rep
            c.drawString(15 * mm + i * col_w, y_pos, safe_s)
        y_pos -= 1.5 * mm
        c.line(15 * mm, y_pos, width - 15 * mm, y_pos)
        y_pos -= 4.0 * mm
        c.setFont("Helvetica", 8)
        return y_pos

    def draw_footer():
        c.setFont("Helvetica", 7)
        c.drawRightString(width - 15 * mm, 8 * mm, f"Seite {page_num}")

    y = draw_page_header(is_first=True)
    for row in rows:
        if y < 16 * mm:
            draw_footer()
            c.showPage()
            page_num += 1
            y = draw_page_header(is_first=False)
        for i, cell in enumerate(list(row) + [""] * (cols - len(row))):
            raw_s = _display_cell_value(cell).replace("\r\n", " ").replace("\n", " ")
            if len(raw_s) > max_chars:
                truncated_cells += 1
                raw_s = raw_s[: max_chars - 1] + "..." if max_chars > 3 else raw_s[:max_chars]
            safe_s, rep = _pdf_safe_text(raw_s)
            total_replaced += rep
            c.drawString(15 * mm + i * col_w, y, safe_s)
        y -= 4.5 * mm
    draw_footer()
    c.save()
    if truncated_cells:
        _emit_diagnostic(
            "pdf_cell_truncated",
            "warning",
            f"{truncated_cells} Tabellenzelle(n) wurden im PDF auf maximal {max_chars} Zeichen gekuerzt.",
        )
    if total_replaced:
        _emit_diagnostic(
            "pdf_chars_replaced",
            "warning",
            f"{total_replaced} Zeichen ausserhalb WinAnsi/CP1252 wurden im PDF durch '?' ersetzt.",
        )


def write_pdf_images(target, title, images):
    need("PIL")
    need("reportlab")
    from PIL import Image, ImageOps, UnidentifiedImageError
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(str(target), pagesize=A4)
    c.setTitle(title[:100])
    alpha_count = 0
    exif_count = 0
    sizes = set()
    for img_path in images:
        try:
            with Image.open(str(img_path)) as raw_im:
                raw_im.load()
                exif = raw_im.getexif()
                orientation = exif.get(274, 1) if exif else 1
                if orientation != 1:
                    im = ImageOps.exif_transpose(raw_im)
                    exif_count += 1
                else:
                    im = raw_im.copy()
        except (OSError, UnidentifiedImageError, ValueError, Image.DecompressionBombError) as exc:
            fail(f"Bild kann nicht gelesen werden: {img_path} ({exc})")

        has_alpha = im.mode in ("RGBA", "LA") or (
            im.mode == "P" and "transparency" in im.info
        )
        if has_alpha:
            rgba = im.convert("RGBA")
            bg = Image.new("RGB", rgba.size, (255, 255, 255))
            bg.paste(rgba, mask=rgba.getchannel("A"))
            im = bg
            alpha_count += 1
        elif im.mode not in ("RGB", "L"):
            im = im.convert("RGB")

        iw, ih = im.size
        sizes.add((iw, ih))
        page_size = landscape(A4) if iw > ih else A4
        c.setPageSize(page_size)
        width, height = page_size
        scale = min(width / iw, height / ih)
        w, h = iw * scale, ih * scale
        reader = ImageReader(im)
        c.drawImage(reader, (width - w) / 2, (height - h) / 2, w, h, preserveAspectRatio=True)
        c.showPage()
    c.save()
    if exif_count:
        _emit_diagnostic(
            "image_exif_transposed",
            "info",
            f"EXIF-Ausrichtung bei {exif_count} Bild(ern) automatisch korrigiert.",
        )
    if alpha_count:
        _emit_diagnostic(
            "image_alpha_flattened",
            "warning",
            f"Transparenz/Alpha-Kanal bei {alpha_count} Bild(ern) auf weissen Hintergrund abgeflacht.",
        )
    if len(sizes) > 1:
        _emit_diagnostic(
            "image_mixed_sizes",
            "info",
            f"Unterschiedliche Bildgroessen ({len(sizes)} Varianten) proportional auf A4 (Hoch-/Querformat) eingepasst.",
        )


def write_docx(target, text):
    docx = need("docx")
    doc = docx.Document()
    for raw in text.splitlines():
        s = raw.strip()
        if s.startswith("# "):
            doc.add_heading(s[2:], level=1)
        elif s.startswith("## "):
            doc.add_heading(s[3:], level=2)
        elif s:
            doc.add_paragraph(raw)
    doc.save(str(target))


def _check_json_tabular_diagnostics(items: list[dict], keys: list[str], out_suf: str):
    nested_count = 0
    null_count = 0
    large_int_count = 0
    for item in items:
        for k in keys:
            if k not in item:
                continue
            v = item[k]
            if isinstance(v, (dict, list)):
                nested_count += 1
            elif v is None:
                null_count += 1
            elif isinstance(v, int) and not isinstance(v, bool) and abs(v) > IEEE754_MAX_SAFE_INT:
                large_int_count += 1
    if nested_count:
        _emit_diagnostic(
            "nested_json_serialized",
            "warning",
            f"{nested_count} verschachtelte JSON-Objekte/Arrays wurden als kompakte JSON-Strings serialisiert.",
        )
    if null_count:
        _emit_diagnostic(
            "null_flattened",
            "warning",
            f"{null_count} JSON-null-Wert(e) wurden als leere Zellen exportiert (Unterscheidung null vs. leerer String entfällt).",
        )
    if large_int_count and out_suf == ".xlsx":
        _emit_diagnostic(
            "xlsx_precision_loss",
            "warning",
            f"{large_int_count} Ganzzahl(en) mit >15 Stellen koennen in Excel (IEEE-754) Praezision verlieren.",
        )


def _read_table_for_export(src: Path, suf: str, sheet, out_suf: str):
    """read_table plus JSON/JSONL-specific loss diagnostics for non-JSON targets."""
    header, rows = read_table(src, suf, sheet)
    if suf in (".json", ".jsonl"):
        items = [dict(zip(header, row)) for row in rows]
        _check_json_tabular_diagnostics(items, [str(h) for h in header], out_suf)
    return header, rows


def _write_xlsx_streaming(tmp: Path, title: str, rows_iter):
    oxl = need("openpyxl")
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.utils import get_column_letter

    wb = oxl.Workbook(write_only=True)
    ws = wb.create_sheet(title=title.translate(XLSX_TITLE_REPLACEMENTS)[:31] or "Sheet")
    leading_zeros = 0
    for row_idx, row in enumerate(rows_iter, start=1):
        cells = []
        for column, raw_val in enumerate(row, start=1):
            value = _xlsx_cell_value(raw_val)
            if isinstance(value, str) and len(value) > XLSX_MAX_CELL_TEXT_LENGTH:
                coordinate = f"{get_column_letter(column)}{row_idx}"
                fail(f"XLSX-Zelle {coordinate}: {len(value)} Zeichen (maximal {XLSX_MAX_CELL_TEXT_LENGTH})")
            cell = WriteOnlyCell(ws, value=value)
            if isinstance(value, str):
                cell.data_type = "s"
                if row_idx > 1 and _has_leading_zero_code(value):
                    cell.number_format = "@"
                    leading_zeros += 1
            cells.append(cell)
        ws.append(cells)
    wb.save(str(tmp))
    if leading_zeros:
        _emit_diagnostic(
            "leading_zeros_preserved",
            "info",
            f"{leading_zeros} Wert(e) mit fuehrender Null (z. B. PLZ/IDs) als Textformat ('@') in XLSX erhalten.",
        )


def convert_with_report(inputs, output, overwrite=False, sheet=None, capture_errors=False):
    """Convert inputs to output atomically and return {'output': str, 'diagnostics': list}."""
    with _capture_context(capture_errors=capture_errors) as diagnostics:
        validated_inputs = [_validate_local_path(p, role="Eingabe", check_leaf_name=False) for p in inputs]
        out = _validate_local_path(output, role="Ziel", check_leaf_name=True)
        try:
            if not out.parent.is_dir():
                fail(f"Zielverzeichnis fehlt: {out.parent}")
            if out.is_symlink():
                fail(f"Ziel darf kein Symlink sein: {out}")
            if out.is_dir():
                fail(f"Ziel ist ein Verzeichnis: {out}")
            if out.exists() and not overwrite:
                fail(f"Ziel existiert (ohne --overwrite kein Ueberschreiben): {out}")
        except OSError as exc:
            fail(f"Zielpfad kann nicht geprueft werden: {out} ({exc})")
        try:
            with tempfile.TemporaryDirectory(dir=out.parent) as directory:
                tmp = Path(directory) / out.name
                _write_conversion(validated_inputs, tmp, sheet)
                try:
                    if overwrite:
                        tmp.replace(out)
                    elif os.name == "nt":
                        tmp.rename(out)
                    else:
                        out.hardlink_to(tmp)
                except FileExistsError:
                    fail(f"Ziel existiert (ohne --overwrite kein Ueberschreiben): {out}")
        except OSError as exc:
            fail(f"Dateisystemfehler bei {out}: {exc}")
        return {"output": str(out), "diagnostics": diagnostics}


def convert(inputs, output, overwrite=False, sheet=None):
    report = convert_with_report(inputs, output, overwrite=overwrite, sheet=sheet, capture_errors=False)
    return report["output"]


def _write_conversion(inputs, tmp: Path, sheet):
    srcs = [Path(p) for p in inputs]
    for s in srcs:
        if not s.is_file():
            fail(f"Eingabe fehlt: {s}")
        if s.suffix.lower() in REFUSED:
            fail(f"Typ ausgenommen (kein Audio/Video/Archiv/Ausfuehrbar): {s.suffix}")
        if s.suffix.lower() not in MATRIX:
            fail(f"Quelltyp nicht unterstuetzt: {s.suffix} (--list zeigt die Matrix)")
    in_suf = [s.suffix.lower() for s in srcs]
    if sheet is not None and in_suf != [".xlsx"]:
        fail("--sheet erwartet genau eine XLSX-Eingabedatei")
    out_suf = tmp.suffix.lower()
    if out_suf == ".pdf" and all(s == ".pdf" for s in in_suf):
        pypdf = need("pypdf")
        if len(srcs) == 1:
            try:
                with srcs[0].open("rb") as source:
                    # Resolve the page tree before copying the original document bytes.
                    pypdf.PdfReader(source).get_num_pages()
                    source.seek(0)
                    with tmp.open("wb") as destination:
                        shutil.copyfileobj(source, destination)
            except Exception as exc:
                fail(f"PDF kann nicht gelesen werden: {srcs[0]} ({exc})")
            return
        writer = pypdf.PdfWriter()
        for s in srcs:
            try:
                for page in pypdf.PdfReader(str(s)).pages:
                    writer.add_page(page)
            except Exception as exc:
                fail(f"PDF kann nicht gelesen werden: {s} ({exc})")
        with tmp.open("wb") as f:
            writer.write(f)
        return
    if out_suf == ".pdf" and all(s in IMAGE_SUFFIXES for s in in_suf):
        write_pdf_images(tmp, srcs[0].stem, srcs)
        return
    if len(srcs) > 1:
        fail("Mehrere Eingaben nur als PDF-Merge (.pdf -> .pdf) oder Bilder-PDF (.png/.jpg/.jpeg -> .pdf)")
    src, suf = srcs[0], in_suf[0]
    if out_suf not in MATRIX[suf]:
        fail(f"{suf} -> {out_suf} nicht unterstuetzt (--list zeigt die Matrix)")
    if out_suf == ".pdf":
        if suf in IMAGE_SUFFIXES:
            write_pdf_images(tmp, src.stem, [src])
        elif suf in TABULAR_SUFFIXES:
            header, rows = _read_table_for_export(src, suf, sheet, out_suf)
            write_pdf_table(tmp, src.stem, [str(h) for h in header], rows)
        else:
            write_pdf_text(tmp, src.stem, read_text_input(src, suf))
    elif out_suf == ".xlsx":
        header, rows = _read_table_for_export(src, suf, sheet, out_suf)
        _write_xlsx_streaming(tmp, src.stem, chain(([str(h) for h in header],), rows))
    elif out_suf == ".docx":
        write_docx(tmp, read_text_input(src, suf))
    elif out_suf == ".csv":
        if suf == ".xlsx":
            checked = _check_zip_safety(src, "XLSX")
            _emit_xlsx_formula_diagnostics(src, sheet, checked)
            with (
                worksheet_rows(src, sheet, checked) as rows,
                tmp.open("w", encoding="utf-8", newline="") as stream,
            ):
                csv.writer(stream).writerows(
                    [v.isoformat() if isinstance(v, (dt.datetime, dt.date, dt.time)) else v for v in row]
                    for row in rows
                )
        else:
            header, rows = _read_table_for_export(src, suf, sheet, out_suf)
            with tmp.open("w", encoding="utf-8", newline="") as stream:
                if header:
                    writer = csv.writer(stream)
                    writer.writerow(header)
                    writer.writerows(rows)
    elif out_suf in (".json", ".jsonl"):
        if suf in (".json", ".jsonl"):
            records = read_json_records(src, suf)
        else:
            header, rows = read_table(src, suf, sheet)
            records = table_to_records(header, rows)
        if out_suf == ".json":
            _ = tmp.write_text(
                json.dumps(records, indent=2, ensure_ascii=False, allow_nan=False) + "\n",
                encoding="utf-8",
            )
        else:
            lines = [
                json.dumps(record, ensure_ascii=False, allow_nan=False)
                for record in records
            ]
            _ = tmp.write_text(
                ("\n".join(lines) + "\n") if lines else "",
                encoding="utf-8",
            )
    else:
        if suf in TABULAR_SUFFIXES:
            header, rows = _read_table_for_export(src, suf, sheet, out_suf)
            _ = tmp.write_text(
                table_to_markdown(header, rows, escape_cells=out_suf == ".md"),
                encoding="utf-8",
            )
        else:
            _ = tmp.write_text(read_text_input(src, suf), encoding="utf-8")


def inspect_inputs(inputs, target_format=None, sheet=None, preview_rows=5):
    import format_convert_ops
    return format_convert_ops.inspect_inputs(
        inputs, target_format=target_format, sheet=sheet, preview_rows=preview_rows
    )


def convert_batch(inputs, output_dir, target_format, overwrite=False, sheet=None, fail_fast=False):
    import format_convert_ops
    return format_convert_ops.convert_batch(
        inputs, output_dir, target_format, overwrite=overwrite, sheet=sheet, fail_fast=fail_fast
    )


def audit_tabular(source_path, target_path, sheet=None, target_sheet=None, capture_errors=False):
    import format_convert_audit
    return format_convert_audit.audit_tabular(
        source_path,
        target_path,
        sheet=sheet,
        target_sheet=target_sheet,
        capture_errors=capture_errors,
    )


def _format_audit_human(report: dict) -> str:
    import format_convert_audit
    return format_convert_audit.format_audit_human(report)


def _print_diagnostics_stderr(diagnostics: list[dict]):
    for d in diagnostics:
        prefix = "WARNUNG" if d["severity"] == "warning" else "HINWEIS"
        print(f"{prefix} [{d['code']}]: {d['message']}", file=sys.stderr)


def _format_inspect_human(report: dict) -> str:
    import format_convert_ops
    return format_convert_ops.format_inspect_human(report)


def _format_batch_human(summary: dict) -> str:
    import format_convert_ops
    return format_convert_ops.format_batch_human(summary)


def _utf8_streams():
    """JSON is UTF-8 (RFC 8259); Windows pipes default to the ANSI code page."""
    for stream in (sys.stdout, sys.stderr):
        try:
            if not stream.isatty() and (stream.encoding or "").lower().replace("-", "") != "utf8":
                stream.reconfigure(encoding="utf-8")
        except (AttributeError, OSError, ValueError):
            pass


def main(argv=None):
    _utf8_streams()
    ap = argparse.ArgumentParser(description="Offline Formatkonverter (fail-closed).")
    ap.add_argument("inputs", nargs="*", help="Eingabedatei(en)")
    ap.add_argument("-o", "--output", help="Zieldatei")
    ap.add_argument("--overwrite", action="store_true")
    ap.add_argument("--sheet", help="XLSX-Blattname (Standard: aktives Blatt)")
    ap.add_argument("--to", dest="target_format", help="Zielformat fuer --inspect oder --batch (z. B. .json, .xlsx)")
    ap.add_argument("--output-dir", help="Zielverzeichnis fuer --batch")
    ap.add_argument("--preview-rows", type=int, default=5, help="Anzahl Vorschauzeilen fuer --inspect (Standard: 5)")
    ap.add_argument("--fail-fast", action="store_true", help="Batch bei erstem Fehler abbrechen")
    ap.add_argument("--json", dest="as_json", action="store_true", help="Strukturierte JSON-Ausgabe")
    ap.add_argument(
        "--audit",
        action="store_true",
        help="Tabellen-Roundtrip-Audit (nach Konvertierung mit -o oder direkt fuer zwei Dateien QUELLE ZIEL)",
    )
    ap.add_argument("--port", type=int, default=8765, help="Port fuer lokale Offline-UI (--ui)")
    ap.add_argument("--open", dest="open_browser", action="store_true", help="Offline-UI im Standardbrowser oeffnen (--ui)")
    modes = ap.add_mutually_exclusive_group()
    modes.add_argument("--list", action="store_true", help="Matrix als JSON zeigen")
    modes.add_argument(
        "--list-sheets", action="store_true", help="XLSX-Tabellenblätter als JSON zeigen"
    )
    modes.add_argument("--inspect", action="store_true", help="Datei(en) vorab pruefen, Vorschau und Diagnosen anzeigen")
    modes.add_argument("--batch", action="store_true", help="Mehrere Dateien einzeln in --output-dir konvertieren")
    modes.add_argument("--ui", action="store_true", help="Lokale Offline-Weboberflaeche (127.0.0.1) starten")
    args = ap.parse_args(argv)

    if args.list:
        print(json.dumps({"inputs": MATRIX, "refused": sorted(REFUSED),
                          "deps": {k: v[0] for k, v in DEPS.items()}},
                         indent=2, sort_keys=True))
        return 0

    if args.list_sheets:
        if len(args.inputs) != 1 or args.output is not None or args.sheet is not None or args.overwrite:
            ap.error("--list-sheets erwartet genau eine XLSX-Datei ohne Konvertierungsoptionen")
        source = Path(args.inputs[0])
        if source.suffix.lower() != ".xlsx":
            ap.error("--list-sheets erwartet eine XLSX-Datei")
        with open_workbook(source) as workbook:
            print(json.dumps([ws.title for ws in workbook.worksheets]))
        return 0

    if args.ui:
        import format_convert_ui
        format_convert_ui.serve(port=args.port, open_browser=args.open_browser)
        return 0

    if args.inspect:
        if not args.inputs:
            fail("--inspect benoetigt mindestens eine Eingabedatei")
        target_fmt = args.target_format or (Path(args.output).suffix if args.output else None)
        report = inspect_inputs(args.inputs, target_format=target_fmt, sheet=args.sheet, preview_rows=args.preview_rows)
        if args.as_json:
            print(json.dumps(report, ensure_ascii=False, indent=2))
        else:
            print(_format_inspect_human(report))
        return 0 if report["can_convert"] else 2

    if args.batch:
        if not args.inputs:
            fail("--batch benoetigt mindestens eine Eingabedatei")
        if not args.output_dir or not args.target_format:
            fail("--batch benoetigt --output-dir VERZEICHNIS und --to .FORMAT")
        try:
            summary = convert_batch(
                args.inputs,
                args.output_dir,
                args.target_format,
                overwrite=args.overwrite,
                sheet=args.sheet,
                fail_fast=args.fail_fast,
            )
        except ConversionError as exc:
            fail(str(exc))
        if args.as_json:
            print(json.dumps(summary, ensure_ascii=False, indent=2))
        else:
            print(_format_batch_human(summary))
        return 0 if summary["failed"] == 0 else 2

    if args.audit and not args.output:
        if len(args.inputs) != 2:
            fail("--audit ohne -o erwartet genau zwei Tabellendateien: QUELLE ZIEL")
        audit_rep = audit_tabular(args.inputs[0], args.inputs[1], sheet=args.sheet, capture_errors=False)
        if args.as_json:
            print(json.dumps(audit_rep, ensure_ascii=False, indent=2))
        else:
            print(_format_audit_human(audit_rep))
        return 1 if audit_rep["status"] == "findings" else 0

    if not args.inputs or not args.output:
        fail("EINGABE und -o AUSGABE angeben (oder --list / --inspect / --batch / --audit / --ui)")
    report = convert_with_report(args.inputs, args.output, args.overwrite, args.sheet, capture_errors=False)
    if args.audit:
        if len(args.inputs) == 1:
            report["audit"] = audit_tabular(args.inputs[0], report["output"], sheet=args.sheet, capture_errors=False)
        else:
            import format_convert_audit
            report["audit"] = {
                "status": "skipped",
                "reason": "Roundtrip-Audit gilt nur fuer Einzeldatei-Tabellenkonvertierungen.",
                "summary": format_convert_audit.skipped_summary(),
                "findings": [],
                "truncated": False,
            }
    if args.as_json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        _print_diagnostics_stderr(report["diagnostics"])
        if args.audit and "audit" in report:
            print(_format_audit_human(report["audit"]), file=sys.stderr)
        print(report["output"])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Lightweight tabular roundtrip-audit for format_convert (offline, zero new dependencies).

Compares tabular input vs output (.csv, .json, .xlsx) to detect silent data corruption:
- stripped leading zeros (e.g., "00123" -> 123 or "123")
- numeric precision loss (e.g., >15-digit integers rounded by IEEE-754 float)
- NULL / empty-string conflation (None <-> "")
- date / timezone shifts (dropped/altered tz offset, datetime->date truncation, shifted wall time)
- silent type coercions (str <-> int/float/bool, int <-> float, nested dict/list -> str)
- structural drift (header/row-count changes) and residual value mismatches
"""
import csv
import datetime
import decimal
import io
import json
import re
from pathlib import Path
from typing import cast

import format_convert as fc

MAX_DETAILED_FINDINGS = 200
AUDIT_LIMITATIONS = [
    "Compares tabular formats (.csv, .json, .xlsx) only; PDF, Markdown, and DOCX outputs are not parsed back.",
    "CSV has no native type metadata (all CSV cells are strings), so JSON/XLSX -> CSV reflects CSV's string-only representation.",
    "XLSX formula cells are compared by cached values (data_only=True), not formula expressions.",
    (
        "Rows and columns are matched by position, not by header name; reordered columns show as "
        "structure_drift plus value_mismatch."
    ),
    (
        "Each finding carries an outcome: unexpected_loss (value, digits, zeros, time, text or structure "
        "changed), expected_conversion (same value in the target format's representation, e.g. number "
        "as CSV string, null as empty cell, 1 vs 1.0). A text cell rewritten to another spelling of the "
        "same number (\"1.10\" -> \"1.1\") is unexpected_loss, because cell text is kept as is. "
        "intended_change is never assigned automatically: the audit cannot know user intent, so "
        "deliberate edits appear as unexpected_loss. not_checkable marks skipped non-tabular targets."
    ),
    "JSON: a missing key and an explicit null both read as null, so the audit cannot tell them apart.",
    (
        "Status and exit code stay category-based: any finding, even expected_conversion only, gives "
        "status 'findings' and exit 1 for standalone --audit; with -o the exit code is the conversion's."
    ),
]

OUTCOMES = ("unexpected_loss", "expected_conversion", "intended_change", "not_checkable")


def _outcome(category: str, severity: str, message: str) -> str:
    """Map a symptom category to one of OUTCOMES (status/exit codes stay category-based)."""
    if category in ("type_coercion", "null_empty_conflation"):
        return "expected_conversion"
    if category == "date_timezone_shift" and message.startswith("Datum zu Zeitstempel erweitert"):
        return "expected_conversion"
    return "unexpected_loss"



def skipped_summary() -> dict:
    """Summary block of a skipped (not checkable) audit."""
    return {
        "total_findings": 0,
        "by_category": {cat: 0 for cat in _CATEGORIES},
        "by_outcome": {name: int(name == "not_checkable") for name in OUTCOMES},
    }


_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_ISO_DATETIME_RE = re.compile(
    r"^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?$"
)
_NUMERIC_STR_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$")
_LEADING_ZERO_STR_RE = re.compile(r"^0\d+$")

_CATEGORIES = (
    "leading_zero_stripped",
    "precision_loss",
    "null_empty_conflation",
    "date_timezone_shift",
    "type_coercion",
    "structure_drift",
    "value_mismatch",
)


def _type_name(val) -> str:
    if val is None:
        return "null"
    if isinstance(val, bool):
        return "bool"
    if isinstance(val, int):
        return "int"
    if isinstance(val, float):
        return "float"
    if isinstance(val, datetime.datetime):
        return "datetime"
    if isinstance(val, datetime.date):
        return "date"
    if isinstance(val, datetime.time):
        return "time"
    if isinstance(val, dict):
        return "object"
    if isinstance(val, list):
        return "array"
    return type(val).__name__


def _json_safe_repr(val):
    if val is None or isinstance(val, (bool, int, float, str)):
        return val
    if isinstance(val, (datetime.datetime, datetime.date, datetime.time)):
        return val.isoformat()
    if isinstance(val, (dict, list)):
        return json.dumps(val, ensure_ascii=False)
    return str(val)


def _to_decimal(val) -> decimal.Decimal | None:
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, int):
        return decimal.Decimal(val)
    if isinstance(val, float):
        try:
            return decimal.Decimal(str(val))
        except decimal.InvalidOperation:
            return None
    if isinstance(val, str):
        s = val.strip()
        if not s or not _NUMERIC_STR_RE.match(s):
            return None
        try:
            return decimal.Decimal(s)
        except decimal.InvalidOperation:
            return None
    return None


def _parse_temporal(val):
    """Return ('datetime'|'date', obj, has_tz) or None if val is not a date/datetime."""
    if isinstance(val, datetime.datetime):
        return ("datetime", val, val.tzinfo is not None)
    if isinstance(val, datetime.date):
        return ("date", val, False)
    if isinstance(val, str):
        s = val.strip()
        if _ISO_DATE_RE.match(s):
            try:
                return ("date", datetime.date.fromisoformat(s), False)
            except ValueError:
                return None
        if _ISO_DATETIME_RE.match(s):
            norm = s[:-1] + "+00:00" if s.endswith("Z") else s
            try:
                dt = datetime.datetime.fromisoformat(norm)
                return ("datetime", dt, dt.tzinfo is not None)
            except ValueError:
                return None
    return None


def _read_raw_table(path: Path, sheet: str | None = None) -> tuple[list[str], list[list]]:
    """Read a tabular file while preserving native types and None vs empty string."""
    suf = path.suffix.lower()
    if suf not in fc.TABULAR_SUFFIXES:
        fc.fail(f"Roundtrip-Audit unterstuetzt nur Tabellenformate (.csv, .json, .xlsx), nicht {suf}")
    if suf == ".csv":
        text, _ = fc.read_csv_text_with_meta(path)
        text = text.lstrip("\r\n")  # same leading-blank-line rule as the converter
        delim = fc.csv_delimiter(text)
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delim))
        if not rows:
            return [], []
        return [str(h) for h in rows[0]], rows[1:]
    if suf in (".json", ".jsonl"):
        keys, items = fc._load_json_records(path)
        header = [str(k) for k in keys]
        rows = [[item.get(k, None) for k in keys] for item in items]
        return header, rows
    if suf == ".xlsx":
        with fc.worksheet_rows(path, sheet) as source_rows:
            rows = [list(r) for r in source_rows]
        if not rows:
            return [], []
        header = [str(h) if h is not None else "" for h in rows[0]]
        return header, rows[1:]
    fc.fail(f"Nicht unterstuetztes Audit-Format: {suf}")


def _classify_cell_diff(src_val, dst_val) -> tuple[str, str, str] | None:
    """Compare a single source cell against target cell.

    Returns (category, severity, message) or None if cells are identical in value and type.
    """
    # Exact same type and value (note: in Python True == 1 and 1 == 1.0, so check type first)
    if type(src_val) is type(dst_val) and src_val == dst_val:
        if isinstance(src_val, datetime.datetime) and isinstance(dst_val, datetime.datetime):
            if src_val.utcoffset() == dst_val.utcoffset() and (src_val.tzinfo is None) == (dst_val.tzinfo is None):
                return None
        else:
            return None

    # 1. NULL / empty-string conflation
    if (src_val is None and dst_val == "") or (src_val == "" and dst_val is None):
        return (
            "null_empty_conflation",
            "warning",
            f"NULL/Leerstring-Vermischung: {_type_name(src_val)}({src_val!r}) -> {_type_name(dst_val)}({dst_val!r})",
        )

    # 2. Leading zeros stripped (e.g., "00123" -> 123 or "00123" -> "123")
    if isinstance(src_val, str) and _LEADING_ZERO_STR_RE.match(src_val.strip()):
        src_stripped = src_val.strip()
        src_int = int(src_stripped)
        dst_dec = _to_decimal(dst_val)
        if (
            dst_dec is not None
            and dst_dec == decimal.Decimal(src_int)
            and not (isinstance(dst_val, str) and dst_val.strip() == src_stripped)
        ):
            return (
                "leading_zero_stripped",
                "error",
                f"Fuehrende Nullen verloren: {src_val!r} -> {dst_val!r} ({_type_name(dst_val)})",
            )

    # 3. Date / timezone shifts
    src_temp = _parse_temporal(src_val)
    dst_temp = _parse_temporal(dst_val)
    if src_temp is not None and dst_temp is not None:
        skind, sobj, stz = src_temp
        dkind, dobj, dtz = dst_temp
        if skind != dkind:
            # datetime -> date truncation or date -> datetime expansion
            if skind == "datetime" and dkind == "date":
                return (
                    "date_timezone_shift",
                    "warning",
                    f"Zeitanteil abgeschnitten (datetime -> date): {_json_safe_repr(src_val)!r} -> {_json_safe_repr(dst_val)!r}",
                )
            return (
                "date_timezone_shift",
                "warning",
                f"Datum zu Zeitstempel erweitert (date -> datetime): {_json_safe_repr(src_val)!r} -> {_json_safe_repr(dst_val)!r}",
            )
        if skind == "datetime":
            if stz != dtz:
                return (
                    "date_timezone_shift",
                    "error",
                    f"Zeitzone verloren oder hinzugefuegt: {_json_safe_repr(src_val)!r} -> {_json_safe_repr(dst_val)!r}",
                )
            if stz and dtz:
                # kind "datetime" guarantees datetime objects (see _parse_temporal)
                sdt = cast(datetime.datetime, sobj)
                ddt = cast(datetime.datetime, dobj)
                if sdt.utcoffset() != ddt.utcoffset() or sdt != ddt:
                    return (
                        "date_timezone_shift",
                        "error",
                        f"Zeitzone/Zeitpunkt verschoben: {_json_safe_repr(src_val)!r} -> {_json_safe_repr(dst_val)!r}",
                    )
            elif sobj != dobj:
                return (
                    "date_timezone_shift",
                    "error",
                    f"Zeitstempel verschoben: {_json_safe_repr(src_val)!r} -> {_json_safe_repr(dst_val)!r}",
                )
            # Same datetime and tz, only Python type differed (e.g. datetime -> str)
            if type(src_val) is not type(dst_val):
                return (
                    "type_coercion",
                    "warning",
                    f"Typumwandlung: {_type_name(src_val)} -> {_type_name(dst_val)} ({_json_safe_repr(src_val)!r})",
                )
            return None
        # Both are dates
        if sobj != dobj:
            return (
                "date_timezone_shift",
                "error",
                f"Datum verschoben: {_json_safe_repr(src_val)!r} -> {_json_safe_repr(dst_val)!r}",
            )
        if type(src_val) is not type(dst_val):
            return (
                "type_coercion",
                "warning",
                f"Typumwandlung: {_type_name(src_val)} -> {_type_name(dst_val)} ({_json_safe_repr(src_val)!r})",
            )
        return None

    # 4. Numeric precision loss & numeric type coercion
    src_dec = _to_decimal(src_val)
    dst_dec = _to_decimal(dst_val)
    if src_dec is not None and dst_dec is not None:
        if src_dec != dst_dec:
            # Check if this is precision loss / rounding (close numeric value, e.g. IEEE-754 float truncation)
            denom = max(abs(src_dec), abs(dst_dec), decimal.Decimal(1))
            rel_diff = abs(src_dec - dst_dec) / denom
            if rel_diff <= decimal.Decimal("1e-6"):
                return (
                    "precision_loss",
                    "error",
                    f"Numerischer Praezisionsverlust: {src_val!r} ({_type_name(src_val)}) -> {dst_val!r} ({_type_name(dst_val)})",
                )
            return (
                "value_mismatch",
                "error",
                f"Zahlenwert geaendert: {src_val!r} -> {dst_val!r}",
            )
        # Numeric value is equal, check if type changed (e.g. int -> str, str -> int, int -> float)
        if type(src_val) is not type(dst_val):
            return (
                "type_coercion",
                "warning",
                f"Typumwandlung: {_type_name(src_val)}({src_val!r}) -> {_type_name(dst_val)}({dst_val!r})",
            )
        # Same type and numerically equal (e.g. "1.0" vs "1.00")
        if src_val != dst_val:
            return (
                "precision_loss",
                "warning",
                f"Numerische Format-/Stellenabweichung: {src_val!r} -> {dst_val!r}",
            )
        return None

    # 5. Boolean <-> String coercion
    if (
        isinstance(src_val, bool)
        and isinstance(dst_val, str)
        and dst_val.strip().lower() == ("true" if src_val else "false")
    ):
        return (
            "type_coercion",
            "warning",
            f"Typumwandlung: bool({src_val!r}) -> str({dst_val!r})",
        )
    if (
        isinstance(src_val, str)
        and isinstance(dst_val, bool)
        and src_val.strip().lower() == ("true" if dst_val else "false")
    ):
        return (
            "type_coercion",
            "warning",
            f"Typumwandlung: str({src_val!r}) -> bool({dst_val!r})",
        )

    # 6. Nested JSON (dict/list) serialized to string
    if isinstance(src_val, (dict, list)) and isinstance(dst_val, str):
        try:
            if json.loads(dst_val) == src_val:
                return (
                    "type_coercion",
                    "warning",
                    f"Verschachtelter Typ serialisiert: {_type_name(src_val)} -> str",
                )
        except json.JSONDecodeError:
            pass

    # 7. Residual value mismatch
    return (
        "value_mismatch",
        "error",
        f"Wertabweichung: {_type_name(src_val)}({_json_safe_repr(src_val)!r}) -> {_type_name(dst_val)}({_json_safe_repr(dst_val)!r})",
    )


def audit_tables(
    src_header: list[str],
    src_rows: list[list],
    dst_header: list[str],
    dst_rows: list[list],
    *,
    source_meta: dict | None = None,
    target_meta: dict | None = None,
    max_findings: int = MAX_DETAILED_FINDINGS,
) -> dict:
    """Compare two in-memory tabular datasets and return a structured audit report."""
    counts = {cat: 0 for cat in _CATEGORIES}
    outcome_counts = {name: 0 for name in OUTCOMES}
    findings: list[dict] = []
    truncated = False

    def record(category: str, severity: str, row: int, column: str, s_val, d_val, message: str):
        nonlocal truncated
        counts[category] += 1
        outcome = _outcome(category, severity, message)
        outcome_counts[outcome] += 1
        if len(findings) < max_findings:
            findings.append(
                {
                    "category": category,
                    "outcome": outcome,
                    "severity": severity,
                    "row": row,
                    "column": column,
                    "source_value": _json_safe_repr(s_val),
                    "source_type": _type_name(s_val),
                    "target_value": _json_safe_repr(d_val),
                    "target_type": _type_name(d_val),
                    "message": message,
                }
            )
        else:
            truncated = True

    if src_header != dst_header:
        record(
            "structure_drift",
            "error",
            0,
            "<header>",
            src_header,
            dst_header,
            f"Spaltenkoepfe weichen ab: {src_header!r} -> {dst_header!r}",
        )

    if len(src_rows) != len(dst_rows):
        record(
            "structure_drift",
            "error",
            0,
            "<rows>",
            len(src_rows),
            len(dst_rows),
            f"Zeilenanzahl weicht ab: {len(src_rows)} -> {len(dst_rows)}",
        )

    common_rows = min(len(src_rows), len(dst_rows))
    for r_idx in range(common_rows):
        s_row = src_rows[r_idx]
        d_row = dst_rows[r_idx]
        cols = max(len(s_row), len(d_row), len(src_header), len(dst_header))
        for c_idx in range(cols):
            col_name = (
                src_header[c_idx]
                if c_idx < len(src_header)
                else (dst_header[c_idx] if c_idx < len(dst_header) else f"col_{c_idx + 1}")
            )
            s_val = s_row[c_idx] if c_idx < len(s_row) else None
            d_val = d_row[c_idx] if c_idx < len(d_row) else None
            diff = _classify_cell_diff(s_val, d_val)
            if diff is not None:
                cat, sev, msg = diff
                record(cat, sev, r_idx + 1, col_name, s_val, d_val, msg)

    total = sum(counts.values())
    return {
        "status": "clean" if total == 0 else "findings",
        "source": {
            **(source_meta or {}),
            "rows": len(src_rows),
            "columns": len(src_header),
        },
        "target": {
            **(target_meta or {}),
            "rows": len(dst_rows),
            "columns": len(dst_header),
        },
        "summary": {
            "total_findings": total,
            "by_category": counts,
            "by_outcome": outcome_counts,
        },
        "findings": findings,
        "truncated": truncated,
        "limitations": list(AUDIT_LIMITATIONS),
    }


def audit_tabular(
    source_path,
    target_path,
    *,
    sheet: str | None = None,
    target_sheet: str | None = None,
    capture_errors: bool = False,
) -> dict:
    """Compare a tabular source file against a tabular target file (.csv, .json, .xlsx)."""
    with fc._capture_context(capture_errors=capture_errors):
        src = fc._validate_local_path(source_path, role="Eingabe", check_leaf_name=False)
        dst = fc._validate_local_path(target_path, role="Ausgabe", check_leaf_name=False)
        if not src.is_file():
            fc.fail(f"Eingabe fehlt: {src}")
        if not dst.is_file():
            fc.fail(f"Ausgabe fehlt: {dst}")
        src_suf = src.suffix.lower()
        dst_suf = dst.suffix.lower()
        if src_suf not in fc.TABULAR_SUFFIXES or dst_suf not in fc.TABULAR_SUFFIXES:
            return {
                "status": "skipped",
                "reason": (
                    f"Roundtrip-Audit gilt nur fuer Tabellenformate (.csv, .json, .xlsx); "
                    f"erhalten: {src_suf} -> {dst_suf}"
                ),
                "source": {"path": str(src), "suffix": src_suf},
                "target": {"path": str(dst), "suffix": dst_suf},
                "summary": skipped_summary(),
                "findings": [],
                "truncated": False,
                "limitations": list(AUDIT_LIMITATIONS),
            }
        src_header, src_rows = _read_raw_table(src, sheet=sheet)
        dst_header, dst_rows = _read_raw_table(dst, sheet=target_sheet)
        return audit_tables(
            src_header,
            src_rows,
            dst_header,
            dst_rows,
            source_meta={"path": str(src), "suffix": src_suf},
            target_meta={"path": str(dst), "suffix": dst_suf},
        )


def format_audit_human(report: dict) -> str:
    """Render a concise human-readable audit summary."""
    status = report.get("status")
    if status == "skipped":
        return f"AUDIT UEBERSPRUNGEN: {report.get('reason', '')}"
    summary = report.get("summary", {})
    total = summary.get("total_findings", 0)
    if total == 0:
        return (
            f"AUDIT OK: Keine stillen Abweichungen erkannt "
            f"({report['source'].get('rows', 0)} Zeilen x {report['source'].get('columns', 0)} Spalten)."
        )
    by_cat = summary.get("by_category", {})
    parts = [f"{k}={v}" for k, v in by_cat.items() if v]
    by_out = summary.get("by_outcome", {})
    lines = []
    if status == "accepted_by_policy":
        pol = report.get("policy", {})
        lines.append(
            f"AUDIT OK laut Policy: alle {total} Abweichung(en) sind akzeptierte "
            f"{'/'.join(pol.get('audit_accept_outcomes', []))} ({pol.get('file', '?')})"
        )
    lines += [
        f"AUDIT HINWEISE ({total} Abweichung(en)): {', '.join(parts)}",
        (
            f"  unerwarteter Verlust: {by_out.get('unexpected_loss', 0)}, "
            f"erwartete Formatumwandlung: {by_out.get('expected_conversion', 0)}"
        ),
    ]
    for f in report.get("findings", [])[:15]:
        loc = f"Zeile {f['row']}, Spalte {f['column']!r}" if f["row"] > 0 else f["column"]
        lines.append(f"  [{f['category']}] {loc}: {f['message']}")
    if len(report.get("findings", [])) > 15 or report.get("truncated"):
        lines.append(f"  ... ({total} gesamt; --json zeigt Details)")
    return "\n".join(lines)

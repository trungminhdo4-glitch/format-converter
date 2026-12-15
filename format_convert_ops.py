"""Pre-conversion inspection, preview, diagnostics, and atomic batch operations."""
import csv
import datetime
import io
from pathlib import Path

import format_convert as fc


def inspect_inputs(inputs, target_format=None, sheet=None, preview_rows=5):
    """Inspect input file(s), return schema/encoding/delimiter/preview and integrity diagnostics."""
    target_ext = fc.normalize_ext(target_format) if target_format else None
    file_infos = []
    diagnostics: list[dict] = []
    blocking_errors: list[str] = []
    preview = None
    schema = None

    def add_diag(code: str, severity: str, message: str):
        entry = {"code": code, "severity": severity, "message": message}
        if entry not in diagnostics:
            diagnostics.append(entry)

    if not inputs:
        return {
            "inputs": [],
            "target_format": target_ext,
            "can_convert": False,
            "blocking_errors": ["Keine Eingabedatei angegeben."],
            "diagnostics": [],
            "schema": None,
            "preview": None,
        }

    srcs: list[Path] = []
    for raw_p in inputs:
        try:
            with fc._capture_context(capture_errors=True):
                s = fc._validate_local_path(raw_p, role="Eingabe", check_leaf_name=False)
        except fc.ConversionError as exc:
            blocking_errors.append(str(exc))
            file_infos.append(
                {
                    "path": str(raw_p),
                    "name": str(raw_p),
                    "suffix": "",
                    "exists": False,
                    "size_bytes": None,
                    "supported_outputs": [],
                }
            )
            continue
        srcs.append(s)
        suf = s.suffix.lower()
        try:
            exists = s.is_file()
            size_bytes = s.stat().st_size if exists else None
        except OSError as exc:
            exists = False
            size_bytes = None
            blocking_errors.append(f"Eingabepfad kann nicht geprueft werden: {s} ({exc})")
        info = {
            "path": str(s),
            "name": s.name,
            "suffix": suf,
            "exists": exists,
            "size_bytes": size_bytes,
            "supported_outputs": fc.MATRIX.get(suf, []),
        }
        if not exists:
            if not any(str(s) in e for e in blocking_errors):
                blocking_errors.append(f"Eingabe fehlt: {s}")
        elif suf in fc.REFUSED:
            blocking_errors.append(f"Typ ausgenommen (kein Audio/Video/Archiv/Ausfuehrbar): {suf}")
        elif suf not in fc.MATRIX:
            blocking_errors.append(f"Quelltyp nicht unterstuetzt: {suf}")
        file_infos.append(info)

    if blocking_errors:
        return {
            "inputs": file_infos,
            "target_format": target_ext,
            "can_convert": False,
            "blocking_errors": blocking_errors,
            "diagnostics": diagnostics,
            "schema": None,
            "preview": None,
        }

    in_sufs = [f["suffix"] for f in file_infos]

    if target_ext:
        if len(srcs) > 1:
            if not (
                target_ext == ".pdf"
                and (all(s == ".pdf" for s in in_sufs) or all(s in fc.IMAGE_SUFFIXES for s in in_sufs))
            ):
                blocking_errors.append(
                    "Mehrere Eingaben nur als PDF-Merge (.pdf -> .pdf) oder Bilder-PDF (.png/.jpg/.jpeg -> .pdf)"
                )
        elif target_ext not in fc.MATRIX[in_sufs[0]]:
            blocking_errors.append(f"{in_sufs[0]} -> {target_ext} nicht unterstuetzt")

    if all(s in fc.IMAGE_SUFFIXES for s in in_sufs):
        try:
            fc.need("PIL")
            from PIL import Image, UnidentifiedImageError
            sizes = set()
            alpha_count = 0
            exif_count = 0
            for idx, s in enumerate(srcs):
                try:
                    with Image.open(str(s)) as im:
                        im.load()
                        exif = im.getexif()
                        orientation = exif.get(274, 1) if exif else 1
                        has_alpha = im.mode in ("RGBA", "LA") or (
                            im.mode == "P" and "transparency" in im.info
                        )
                        file_infos[idx].update({
                            "width": im.width,
                            "height": im.height,
                            "mode": im.mode,
                            "has_alpha": has_alpha,
                            "exif_orientation": orientation,
                        })
                        sizes.add((im.width, im.height))
                        if has_alpha:
                            alpha_count += 1
                        if orientation != 1:
                            exif_count += 1
                except (OSError, UnidentifiedImageError, ValueError, Image.DecompressionBombError) as exc:
                    blocking_errors.append(f"Bild kann nicht gelesen werden: {s} ({exc})")
            if exif_count:
                add_diag(
                    "image_exif_transposed",
                    "info",
                    f"EXIF-Ausrichtung bei {exif_count} Bild(ern) wird beim PDF-Export automatisch korrigiert.",
                )
            if alpha_count:
                add_diag(
                    "image_alpha_flattened",
                    "warning",
                    f"Transparenz/Alpha-Kanal bei {alpha_count} Bild(ern) wird beim PDF-Export auf weissen Hintergrund abgeflacht.",
                )
            if len(sizes) > 1:
                add_diag(
                    "image_mixed_sizes",
                    "info",
                    f"Unterschiedliche Bildgroessen ({len(sizes)} Varianten) werden proportional auf A4 (Hoch-/Querformat) eingepasst.",
                )
        except fc.ConversionError as exc:
            blocking_errors.append(str(exc))

    elif all(s == ".pdf" for s in in_sufs):
        try:
            with fc._capture_context(capture_errors=True):
                pypdf = fc.need("pypdf")
                total_pages = 0
                for idx, s in enumerate(srcs):
                    try:
                        pages = pypdf.PdfReader(str(s)).get_num_pages()
                        file_infos[idx]["page_count"] = pages
                        total_pages += pages
                    except Exception as exc:  # noqa: BLE001 - pypdf raises arbitrary types on damaged PDFs; report, never crash
                        blocking_errors.append(f"PDF kann nicht gelesen werden: {s} ({exc})")
                preview = {"type": "pdf", "total_pages": total_pages, "file_count": len(srcs)}
        except fc.ConversionError as exc:
            blocking_errors.append(str(exc))

    elif len(srcs) == 1:
        src = srcs[0]
        suf = in_sufs[0]
        try:
            with fc._capture_context(capture_errors=True) as inner_diags:
                if suf == ".csv":
                    text, enc = fc.read_csv_text_with_meta(src)
                    text = text.lstrip("\r\n")  # same leading-blank-line rule as the converter
                    delim = fc.csv_delimiter(text)
                    delim_label = {"\t": "TAB", ",": ",", ";": ";", "|": "|"}.get(delim, delim)
                    file_infos[0]["encoding"] = enc
                    file_infos[0]["delimiter"] = delim
                    file_infos[0]["delimiter_label"] = delim_label
                    if enc in ("cp1252", "latin-1"):
                        add_diag(
                            "legacy_encoding",
                            "info",
                            f"CSV-Datei als {enc} erkannt und wird beim Export nach UTF-8 konvertiert.",
                        )
                    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delim)
                    header = next(reader, [])
                    row_count = 0
                    sample_rows = []
                    leading_zeros = 0
                    wide_rows = 0
                    for row in reader:
                        row_count += 1
                        if len(row) > len(header):
                            wide_rows += 1
                        if len(sample_rows) < preview_rows:
                            sample_rows.append(row)
                        for val in row:
                            if fc._has_leading_zero_code(val):
                                leading_zeros += 1
                    dup_headers = sorted({h for h in header if header.count(h) > 1})
                    empty_headers = sum(1 for h in header if str(h) == "")
                    schema = {
                        "columns": header,
                        "column_count": len(header),
                        "row_count": row_count,
                        "leading_zero_cells": leading_zeros,
                        "wide_rows": wide_rows,
                        "duplicate_headers": dup_headers,
                        "empty_headers": empty_headers,
                    }
                    preview = {"type": "table", "header": header, "rows": sample_rows}
                    if leading_zeros:
                        add_diag(
                            "leading_zeros_detected",
                            "info",
                            f"{leading_zeros} Zelle(n) mit fuehrender Null erkannt (werden als Text erhalten).",
                        )
                    if target_ext in (".json", ".jsonl"):
                        if empty_headers:
                            blocking_errors.append("JSON-Export erfordert nicht-leere Spaltenueberschriften")
                        if dup_headers:
                            blocking_errors.append(
                                f"JSON-Export verweigert doppelte Spaltenueberschrift(en): {', '.join(dup_headers)}"
                            )
                        if wide_rows:
                            blocking_errors.append(
                                f"{wide_rows} Zeile(n) haben mehr Spalten als die Kopfzeile (JSON-Export wuerde Daten verlieren)"
                            )
                    elif wide_rows:
                        add_diag(
                            "csv_wide_rows",
                            "warning",
                            f"{wide_rows} Zeile(n) haben mehr Spalten als die Kopfzeile.",
                        )

                elif suf in (".json", ".jsonl"):
                    keys, items = fc._load_json_records(src)
                    file_infos[0]["encoding"] = "utf-8"
                    nested_count = 0
                    null_count = 0
                    leading_zeros = 0
                    large_ints = 0
                    for item in items:
                        for k in keys:
                            if k not in item:
                                continue
                            v = item[k]
                            if isinstance(v, (dict, list)):
                                nested_count += 1
                            elif v is None:
                                null_count += 1
                            elif isinstance(v, int) and not isinstance(v, bool) and abs(v) > fc.IEEE754_MAX_SAFE_INT:
                                large_ints += 1
                            elif fc._has_leading_zero_code(v):
                                leading_zeros += 1
                    schema = {
                        "columns": keys,
                        "column_count": len(keys),
                        "row_count": len(items),
                        "nested_values": nested_count,
                        "null_values": null_count,
                        "leading_zero_cells": leading_zeros,
                        "large_integers": large_ints,
                    }
                    sample_rows = [
                        [fc._display_cell_value(r.get(k, "")) for k in keys]
                        for r in items[:preview_rows]
                    ]
                    preview = {"type": "table", "header": keys, "rows": sample_rows}
                    if nested_count:
                        add_diag(
                            "nested_json_serialized",
                            "warning",
                            f"{nested_count} verschachtelte JSON-Objekte/Arrays werden beim Tabellen-Export als JSON-Strings serialisiert.",
                        )
                    if null_count:
                        add_diag(
                            "null_flattened",
                            "warning",
                            f"{null_count} JSON-null-Wert(e) werden beim Tabellen-Export als leere Zellen dargestellt.",
                        )
                    if large_ints and (target_ext in (None, ".xlsx")):
                        add_diag(
                            "xlsx_precision_loss",
                            "warning",
                            f"{large_ints} Ganzzahl(en) mit >15 Stellen koennen in Excel (IEEE-754) Praezision verlieren.",
                        )

                elif suf == ".xlsx":
                    checked = fc._check_zip_safety(src, "XLSX")
                    with fc.open_workbook(src, data_only=True, checked=checked) as wb:
                        sheets = [ws.title for ws in wb.worksheets]
                        ws = fc._select_worksheet(wb, sheet)
                        active_sheet = ws.title
                        file_infos[0]["sheets"] = sheets
                        file_infos[0]["selected_sheet"] = active_sheet
                        rows_iter = fc._sheet_rows(ws, src)
                        raw_header = next(rows_iter, None)
                        header = [str(h) if h is not None else "" for h in (raw_header or [])]
                        row_count = 0
                        sample_rows = []
                        date_cells = 0
                        leading_zeros = 0
                        wide_rows = 0
                        for row in rows_iter:
                            row_count += 1
                            if len(row) > len(header):
                                wide_rows += 1
                            if len(sample_rows) < preview_rows:
                                sample_rows.append([fc._display_cell_value(v) for v in row])
                            for v in row:
                                if isinstance(v, (datetime.datetime, datetime.date, datetime.time)):
                                    date_cells += 1
                                elif fc._has_leading_zero_code(v):
                                    leading_zeros += 1
                    formula_count, uncached_count = fc._emit_xlsx_formula_diagnostics(src, sheet, checked)
                    dup_headers = sorted({h for h in header if header.count(h) > 1})
                    empty_headers = sum(1 for h in header if h == "")
                    schema = {
                        "columns": header,
                        "column_count": len(header),
                        "row_count": row_count,
                        "formula_cells": formula_count,
                        "uncached_formulas": uncached_count,
                        "date_cells": date_cells,
                        "leading_zero_cells": leading_zeros,
                        "duplicate_headers": dup_headers,
                        "empty_headers": empty_headers,
                    }
                    preview = {"type": "table", "header": header, "rows": sample_rows}
                    if date_cells:
                        add_diag(
                            "xlsx_dates_iso8601",
                            "info",
                            f"{date_cells} Datums-/Zeitwert(e) werden im ISO-8601-Format exportiert.",
                        )
                    if target_ext in (".json", ".jsonl"):
                        if empty_headers:
                            blocking_errors.append("JSON-Export erfordert nicht-leere Spaltenueberschriften")
                        if dup_headers:
                            blocking_errors.append(
                                f"JSON-Export verweigert doppelte Spaltenueberschrift(en): {', '.join(dup_headers)}"
                            )
                        if wide_rows:
                            blocking_errors.append(
                                f"{wide_rows} Zeile(n) haben mehr Spalten als die Kopfzeile"
                            )

                elif suf in fc.TEXT_SUFFIXES:
                    text = fc.read_text_input(src, suf)
                    lines = text.splitlines()
                    schema = {"line_count": len(lines), "char_count": len(text)}
                    preview = {"type": "text", "lines": lines[: max(preview_rows, 10)]}

                for d in inner_diags:
                    add_diag(d["code"], d["severity"], d["message"])
        except fc.ConversionError as exc:
            blocking_errors.append(str(exc))

    return {
        "inputs": file_infos,
        "target_format": target_ext,
        "can_convert": len(blocking_errors) == 0,
        "blocking_errors": blocking_errors,
        "diagnostics": diagnostics,
        "schema": schema,
        "preview": preview,
    }


def convert_batch(inputs, output_dir, target_format, overwrite=False, sheet=None, fail_fast=False):
    """Convert multiple files independently into output_dir with per-file atomic error handling.

    Batch atomicity is per-file (not whole-batch transactional): each file writes to a temporary
    file and atomically replaces/renames on success. If a later file fails, already-succeeded
    outputs remain in output_dir while the failed file leaves no partial output.
    """
    with fc._capture_context(capture_errors=True):
        target_ext = fc._validate_target_ext(str(target_format or ""))
        out_dir = fc._validate_local_path(output_dir, role="Zielverzeichnis", check_leaf_name=False)
    if out_dir.is_symlink():
        raise fc.ConversionError(f"Zielverzeichnis darf kein Symlink sein: {out_dir}")
    if out_dir.exists() and not out_dir.is_dir():
        raise fc.ConversionError(f"Zielverzeichnis ist eine Datei: {out_dir}")
    try:
        out_dir.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        raise fc.ConversionError(f"Zielverzeichnis kann nicht erstellt werden: {out_dir} ({exc})")
    resolved_out_dir = out_dir.resolve()
    results = []
    seen_targets: set[Path] = set()
    succeeded = 0
    failed = 0
    warnings_count = 0

    for raw_in in inputs:
        try:
            with fc._capture_context(capture_errors=True):
                src = fc._validate_local_path(raw_in, role="Eingabe", check_leaf_name=False)
        except fc.ConversionError as exc:
            failed += 1
            results.append({
                "input": str(raw_in),
                "output": "",
                "status": "error",
                "error": str(exc),
                "diagnostics": [],
            })
            if fail_fast:
                break
            continue
        safe_stem = Path(src.name).stem
        dest = out_dir / (safe_stem + target_ext)
        resolved_dest = dest.resolve()
        if resolved_dest.parent != resolved_out_dir:
            failed += 1
            results.append({
                "input": str(src),
                "output": str(dest),
                "status": "error",
                "error": f"Ungueltiger Ausgabepfad ausserhalb des Zielverzeichnisses: {dest.name}",
                "diagnostics": [],
            })
            if fail_fast:
                break
            continue
        if resolved_dest in seen_targets:
            failed += 1
            results.append({
                "input": str(src),
                "output": str(dest),
                "status": "error",
                "error": f"Zielkonflikt im Batch: mehrere Eingaben wuerden {dest.name} schreiben",
                "diagnostics": [],
            })
            if fail_fast:
                break
            continue
        seen_targets.add(resolved_dest)
        try:
            report = fc.convert_with_report(
                [src], dest, overwrite=overwrite, sheet=sheet, capture_errors=True
            )
            diags = report["diagnostics"]
            warnings_count += sum(1 for d in diags if d["severity"] == "warning")
            succeeded += 1
            results.append({
                "input": str(src),
                "output": report["output"],
                "status": "ok",
                "diagnostics": diags,
            })
        except fc.ConversionError as exc:
            failed += 1
            results.append({
                "input": str(src),
                "output": str(dest),
                "status": "error",
                "error": str(exc),
                "diagnostics": [],
            })
            if fail_fast:
                break

    return {
        "output_dir": str(out_dir),
        "target_format": target_ext,
        "atomicity": "per_file",
        "total": len(results),
        "succeeded": succeeded,
        "failed": failed,
        "warnings_count": warnings_count,
        "results": results,
    }


def format_inspect_human(report: dict) -> str:
    lines = []
    for f in report["inputs"]:
        meta = [f["suffix"]]
        if f.get("encoding"):
            meta.append(f"encoding={f['encoding']}")
        if f.get("delimiter_label"):
            meta.append(f"delimiter={f['delimiter_label']!r}")
        if f.get("sheets"):
            meta.append(f"sheets={len(f['sheets'])} (aktiv: {f.get('selected_sheet')})")
        if f.get("width") and f.get("height"):
            meta.append(f"{f['width']}x{f['height']} {f.get('mode')}")
        if f.get("page_count") is not None:
            meta.append(f"{f['page_count']} Seite(n)")
        lines.append(f"Datei: {f['name']} ({', '.join(meta)})")
    if report.get("target_format"):
        lines.append(f"Zielformat: {report['target_format']} | Konvertierbar: {'ja' if report['can_convert'] else 'NEIN'}")
    schema = report.get("schema")
    if schema:
        if "columns" in schema:
            lines.append(f"Schema: {schema['row_count']} Zeile(n), {schema['column_count']} Spalte(n): {', '.join(schema['columns'])}")
        elif "line_count" in schema:
            lines.append(f"Text: {schema['line_count']} Zeile(n), {schema['char_count']} Zeichen")
    preview = report.get("preview")
    if preview and preview.get("type") == "table":
        lines.append("Vorschau:")
        lines.append(fc.table_to_markdown(preview["header"], preview["rows"]).rstrip())
    elif preview and preview.get("type") == "text":
        lines.append("Vorschau:")
        lines.extend(f"  {ln}" for ln in preview["lines"])
    for err in report.get("blocking_errors", []):
        lines.append(f"BLOCKER: {err}")
    for d in report.get("diagnostics", []):
        tag = "WARNUNG" if d["severity"] == "warning" else "HINWEIS"
        lines.append(f"{tag} [{d['code']}]: {d['message']}")
    return "\n".join(lines)


def format_batch_human(summary: dict) -> str:
    lines = [
        (
            f"Batch -> {summary['output_dir']} ({summary['target_format']}): "
            f"{summary['succeeded']}/{summary['total']} OK, {summary['failed']} Fehler, "
            f"{summary['warnings_count']} Warnung(en)"
        )
    ]
    for r in summary["results"]:
        if r["status"] == "ok":
            w = sum(1 for d in r["diagnostics"] if d["severity"] == "warning")
            suffix = f" ({w} Warnung(en))" if w else ""
            lines.append(f"  [OK] {Path(r['input']).name} -> {Path(r['output']).name}{suffix}")
        else:
            lines.append(f"  [FEHLER] {Path(r['input']).name}: {r['error']}")
    return "\n".join(lines)

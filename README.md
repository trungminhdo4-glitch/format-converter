# format-converter

Offline, fail-closed file format converter. One CLI (plus an optional zero-dependency local web UI) for the conversions school and office work actually needs — with explicit data-integrity diagnostics instead of silent data loss.

## Quickstart & Local Launch

Run directly from a checkout (no installation required if dependencies are installed):

```bash
python -m format_convert --ui --open          # launch local offline web UI in browser (127.0.0.1:8765)
python -m format_convert --list               # show supported conversion matrix as JSON
python format_convert.py EINGABE -o AUSGABE [--overwrite] [--sheet BLATT] [--audit] [--json]
python format_convert.py QUELLE.json ZIEL.csv --audit [--json]
python format_convert.py EINGABE --inspect [--to .json] [--sheet BLATT] [--preview-rows 5] [--json]
python format_convert.py datei1.csv datei2.csv --batch --to .json --output-dir ./out [--overwrite] [--fail-fast] [--json]
python format_convert.py Mappe.xlsx --list-sheets
python format_convert.py Mappe.xlsx -o Daten.csv --sheet "Daten 2026"
python format_convert.py Seite1.png Seite2.jpg -o Scan.pdf
```

### Demo in one minute

```bash
python examples/demo.py          # self-checking walkthrough in a temporary folder; prints DEMO OK
python examples/demo.py --keep   # keep the folder to open the produced files
```

The demo converts a German Excel CSV (Windows-1252, `;`, decimal comma,
postcodes like `01067`) to XLSX with `--audit`, back to JSON and CSV
(`unexpected_loss=0`), and shows two refusals: nested JSON with an existing
target left untouched, and no overwrite without `--overwrite`.

Or install locally as an editable package with console entry points (`pyproject.toml`).
Not verified in the phase-23 check: building needs `setuptools`, which was not
installed there.

```bash
pip install -e .
format-convert --ui --open
format-convert-ui --port 8765 --open
```

## Matrix

| Input | Output |
|---|---|
| `.md` / `.txt` | `.pdf`, `.docx`, `.txt`, `.md` |
| `.html` / `.htm` | `.pdf`, `.docx`, `.txt`, `.md` (text extraction) |
| `.csv` | `.xlsx`, `.json`, `.jsonl`, `.md`, `.txt`, `.pdf` |
| `.json` | `.xlsx`, `.csv`, `.jsonl`, `.md`, `.txt`, `.pdf` |
| `.jsonl` | `.xlsx`, `.csv`, `.json`, `.md`, `.txt`, `.pdf` |
| `.xlsx` | `.csv`, `.json`, `.jsonl`, `.md`, `.txt`, `.pdf` (`--sheet` selects a sheet, default: active) |
| `.docx` | `.txt`, `.md`, `.pdf` (text + headings; complex layout is not preserved) |
| `.png` / `.jpg` / `.jpeg` | `.pdf` (one image per page; multiple images can be combined) |
| `.pdf` + `.pdf` | `.pdf` (merge; single `.pdf` → `.pdf` copies) |

CSV input: UTF-8 (with or without BOM) or Windows-1252, as German Excel saves
"CSV (Trennzeichen-getrennt)"; the separator (`,` `;` TAB or `|`) is the most frequent one
outside quotes in the first record after any empty leading lines (tie: `,`).
UTF-16 CSV ("Unicode-Text") is refused with
exit code 2 — save as "CSV UTF-8". Cell values stay text (`12,50` is not converted).
In XLSX output, strings from CSV and JSON are stored as literal text, including
values such as `=1+2` and `#N/A`. JSON numbers remain numeric.
An XLSX export with text longer than 32,767 characters in a cell fails with
exit code 2 and reports the affected cell. Characters are counted in UTF-16 units, as
Excel counts them: an emoji counts twice (Excel 16 does not open a file whose cell has
32,768 units). Any existing output remains intact.

JSON input (`.json`) must be an object or an array of objects with flat cell values:
strings, finite numbers, booleans, or `null`. JSON Lines input (`.jsonl`) parses each
non-empty UTF-8 line as a flat JSON object with line-accurate error messages. For example,
`[{"name":"Ada","hours":2.5},{"name":"Lin","active":true}]` creates columns
in first-seen key order, leaving missing values blank in tabular exports while
preserving per-record keys and `null` values in `.json` ↔ `.jsonl` conversions.
An empty array or empty `.jsonl` file creates an empty table. Scalar records,
nested objects/arrays, duplicate keys in one object, and non-finite numbers are refused with exit code 2
before the destination is replaced.

CSV and XLSX exports to `.json` and `.jsonl` require unique, non-empty column names
in the header row and reject data rows with more columns than the header (preventing
silent column overwrite or truncation). XLSX dates and timestamps are serialized as
ISO-8601 strings.

## Data Integrity & Edge-Case Behavior

- **CSV delimiters & encodings**: Detects `,`, `;`, `TAB`, and `|` from the first record outside quotes (tie: `,`). Reads UTF-8, UTF-8-BOM (also for `.json`/`.jsonl`), Windows-1252 (German Excel), and Latin-1, surfacing a diagnostic when legacy encodings are normalized to UTF-8. UTF-16 ("Unicode-Text") and binary files with NUL bytes are refused with exit code 2.
- **Leading zeros & literal strings**: Cell values stay text (`01067`, `00123`, `12,50` are not coerced). In XLSX output, strings from CSV/JSON are stored as literal text (`data_type="s"`), including `=1+2` and `#N/A`, with text number format (`@`) on leading-zero codes.
- **Contradictory or damaged sheets**: Rows are read with openpyxl's parser but fail-closed (exit code 2, no output) where openpyxl itself would drop or pad data silently: cells or rows outside the `<dimension>` declaration, a repeated or decreasing row number, a repeated or decreasing cell reference in a row, a cell whose reference names another row, and grids above 20,000,000 cells including padding (a few KB of sparse cells could otherwise expand into gigabytes). Missing parts, broken XML, out-of-range shared-string indexes and non-numeric number cells also end with exit code 2 instead of a traceback.
- **Excel formulas vs cached values**: Formulas are inspected against their cached values. Cached formula exports emit `xlsx_formulas_cached` (formula logic is not preserved); uncached formulas (`None`) emit an explicit `xlsx_formulas_uncached` warning so missing results are never silently ignored. A formula is a cell with a formula element (`data_type` `f`), not a text cell that starts with `=`. A fast byte scan skips the two-pass formula check only when no part can hold a formula element; any namespace prefix, UTF-16/UTF-32 or non-UTF-8 parts and DTDs always take the full check.
- **JSON tables, nulls, nested structures & precision**: Top-level scalars, non-object rows, invalid JSON syntax, and non-finite numbers (`NaN`, `Infinity`, `-Infinity`, `1e999`) are refused atomically with exit code 2. Nested JSON objects/arrays are refused (exit code 2) instead of being flattened or serialized. JSON `null` values export as empty cells (never literal `"None"`) with a `null_flattened` warning. Integers exceeding IEEE-754 exact precision (`> 2^53`) and floats that need 17 significant digits (openpyxl writes 16) emit `xlsx_precision_loss` when targeting `.xlsx`. JSON numbers whose decimal text a float cannot hold (more than 17 significant digits, underflow such as `1e-400` to `0`) are rounded and reported as `json_number_precision` (warning, exit code unchanged). Lone surrogates (`\ud800`) in JSON keys or values and control characters XLSX cannot store are refused with exit code 2 before any output is written.
- **Dates & timestamps**: Date/time cells from `.xlsx` export as ISO 8601 strings in both `.json` and `.csv`.
- **Large tables**: Both `.xlsx` → `.csv` and `.csv` → `.xlsx` stream rows (`read_only=True` / `write_only=True`) to bound memory usage.
- **PDF tables & text**: Multi-page tables repeat bold column headers on every page break and include page numbers. Uses WinAnsi (CP1252) so `€` and German punctuation render cleanly, and emits `pdf_cell_truncated` / `pdf_chars_replaced` warnings whenever truncation or character substitution occurs.
- **Images to PDF**: Automatically applies EXIF orientation (`ImageOps.exif_transpose`), flattens RGBA/LA/palette transparency onto a white background (emitting `image_alpha_flattened`), and adapts each page to portrait or landscape A4 for mixed image dimensions.
- **Safety & atomicity**: Refuses audio, video, archives, executables, and unknown extensions with exit code 2. Existing outputs are never overwritten without `--overwrite`; missing parent directories fail cleanly without tracebacks; writes are atomic (temp + replace).

## Optional policy (`--policy FILE.json`)

Without `--policy` nothing changes. With it, a single conversion (`-o`) or `--audit`
can be made stricter or a known, harmless audit result accepted:

```json
{"format_convert_policy": 1,
 "refuse_diagnostics": ["xlsx_precision_loss", "json_number_precision"],
 "audit_accept_outcomes": ["expected_conversion"]}
```

- `refuse_diagnostics`: these warnings end the conversion with exit code 2; no target is
  created and an existing one stays untouched. Codes are the diagnostic codes listed by
  the converter (for example `xlsx_precision_loss`, `null_flattened`, `xlsx_formulas_cached`).
- `audit_accept_outcomes`: only `expected_conversion` is allowed. If every audit finding
  has an accepted outcome, the status becomes `accepted_by_policy` and standalone
  `--audit` exits 0; the findings stay in the report. `unexpected_loss` can never be accepted.
- The report records the policy file and its SHA-256. Unknown keys, codes or outcomes,
  invalid JSON and `--policy` with `--batch`, `--inspect`, `--list*` or `--ui` end with exit code 2.

## Preview, Batch & Local Offline UI

- `--inspect [--to .ext] [--sheet NAME] [--preview-rows N] [--json]`: Inspects encoding, delimiter, sheets, dimensions, schema, preview rows/lines, blocking errors, and format-specific data-integrity warnings before converting.
- `--batch --to .ext --output-dir DIR [--overwrite] [--fail-fast] [--json]`: Converts multiple files independently with **per-file atomic** error handling, filename collision protection, and a structured per-file summary. **Batch atomicity note**: batch mode is per-file atomic, *not* whole-batch transactional — if file 1 succeeds and file 2 fails, file 1's output remains in `DIR` while file 2 leaves no partial file (and any existing target for file 2 stays untouched).
- `--ui [--port 8765] [--open]` (or `python -m format_convert_ui`): Starts a zero-dependency local HTTP UI bound strictly to `127.0.0.1` for drag-and-drop preview, integrity diagnostics, optional roundtrip-audit, single/multi-file conversion, and batch conversion.
- `--audit` (with `-o AUSGABE` or standalone `QUELLE ZIEL --audit`): Compares tabular input vs output (`.csv`, `.json`, `.xlsx`) to detect stripped leading zeros, IEEE-754 numeric precision loss, `NULL`/empty-string conflation, date/timezone shifts, silent type coercions, and structural drift. Standalone `--audit` exits `0` when clean and `1` when findings are detected, also when every finding is an `expected_conversion`; with `-o` the exit code is the conversion's. Each finding also has an `outcome` (summary `by_outcome`): `unexpected_loss` (zeros, digits, values, text, time or structure changed) vs `expected_conversion` (same value in the target's representation, e.g. a number as CSV string, `null` as empty cell, `1` vs `1.0`). A text cell rewritten to another spelling of the same number (`"1.10"` → `"1.1"`) counts as `unexpected_loss`. `not_checkable` marks skipped targets (non-tabular or multi-file), and `intended_change` is never assigned automatically. Rows and columns are compared by position, not by header name: a renamed column is one header finding, reordered columns also give one value finding per cell. A missing JSON key and an explicit `null` cannot be told apart.

Markdown tables keep literal `|` characters and embedded line breaks inside
their original cells using HTML entities and `<br>`. Backticks and escaping
backslashes are written as entities too, so they show as typed and never open
an inline code span. `.txt` export is unchanged.

Deliberately refused with exit code 2: audio, video, archives,
executables, and any unknown extension. Existing output files are never
overwritten without `--overwrite`. Writes are atomic (temp + replace).

## Local Security Model

- **Loopback-only binding**: `create_server()` refuses non-loopback bind hosts (only `127.0.0.1`, `localhost`, `::1` allowed); CLI binds `127.0.0.1`.
- **DNS rebinding & CSRF protection**: Every HTTP request validates the `Host` header against loopback + active port; state-changing `POST` endpoints additionally enforce `Content-Type: application/json`, `Origin` / `Referer` same-origin checks, and `Sec-Fetch-Site` checks.
- **Upload, ZIP & path hardening**: Request bodies are capped at 50 MiB (`413 Payload Too Large`), uploads at 50 files / 40 MiB decoded, DOCX/XLSX ZIP containers at 100 MiB file size / 100 MiB uncompressed / 2,000 entries (zip-bomb guard; entry count and central-directory size are bounded from the end record before parsing, every entry is inflated in bounded chunks and the real bytes are counted, so understated or inconsistent size metadata is refused before any Office parser runs; the central-directory signature count bounds the records zipfile may parse whatever the (ZIP64) end records claim; only stored/deflate entries are accepted; entry names must stay unique after ASCII case folding, NFC, `\` → `/` and dropping `./`, `//` and a leading `/`; every local header must match its central-directory record (method, encryption and data-descriptor flags, CRC and sizes); the parser reads exactly the bytes that were checked), `preview_rows` clamped to `1..100`, uploaded filenames and target extensions sanitized against path traversal, Windows reserved device names (`CON`, `NUL`, `AUX`, `COM1`..`LPT9`), trailing spaces/dots, NTFS ADS colons, drive-relative paths, and UNC network paths (`\\server\share`). Symlink or directory targets are refused.
- **Safe atomic writes**: Conversions write to a private temporary directory beside the output and atomically rename/replace only after full success, cleaning up temporary files on error and leaving existing targets untouched if a source file is corrupt.

## Requirements

Measured versions: Python 3.12, reportlab 5.0.1, openpyxl 3.1.5,
python-docx 1.2.0, Pillow 12.3.0, pypdf 6.20.1. No network access.

Tested combination (2026-12-13): Python 3.12.10 on Windows 11 with exactly the versions
above (plus lxml 6.1.3, et_xmlfile 2.0.0, defusedxml 0.7.1 present). Other Python versions
allowed by `requires-python >=3.11` and other dependency versions allowed by the lower
bounds in `pyproject.toml` are untested.

The fail-closed XLSX row reader needs openpyxl's private sheet parser (the public
`iter_rows()` API trusts `<dimension>` and drops repeated rows or cells silently). All
private access is in one adapter, `_openpyxl_sheet_cells`. If an openpyxl release renames
or removes it, XLSX input ends with exit code 2 and a message naming the installed and the
tested openpyxl version, never with silently changed data.

## Tests

```bash
python -m unittest discover -s . -p "test_*.py"   # offline
```

The [quality pilot](pilot/README.md) replays historical regressions and
records independent verification for queued agent changes.

## License

MIT — see LICENSE.

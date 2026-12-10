"""Phase 22 tests: product acceptance, hardening (zip bombs, Windows paths, concurrency,
aborted requests, temp cleanup, offline packaging) and roundtrip-audit integration."""
import base64
import concurrent.futures
import datetime
import http.client
import importlib
import importlib.metadata
import json
import os
import socket
import subprocess
import sys
import tempfile
import threading
import tomllib
import unittest
import zipfile
from pathlib import Path
from unittest import mock

import format_convert
import format_convert_audit
import format_convert_ui

# Loopback TCP on the dev machine sometimes stalls for 10+ s (retransmits; seen with a
# plain-socket probe without any app code, setup-notes/p24-b-format-converter.md), so
# client timeouts must exceed the Windows SYN retransmit backoff (3+6+12 s).
HTTP_TEST_TIMEOUT = 30

ROOT = Path(__file__).resolve().parent
CONV = ROOT / "format_convert.py"


def run_cli(*args, cwd=None, env=None):
    return subprocess.run(
        [sys.executable, str(CONV), *args],
        cwd=str(cwd) if cwd else None,
        env=env,
        text=True,
        encoding="utf-8",
        capture_output=True,
        timeout=60,
        check=False,
    )


def _make_zip_bomb(dest: Path, uncompressed_bytes: int, entry_name: str = "xl/worksheets/sheet1.xml"):
    """Create a tiny valid ZIP archive whose uncompressed payload exceeds uncompressed_bytes."""
    chunk = b"0" * (1024 * 1024)  # 1 MiB of zeros compresses to ~1 KB
    with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        with zf.open(entry_name, "w") as f:
            remaining = uncompressed_bytes
            while remaining > 0:
                n = min(len(chunk), remaining)
                f.write(chunk[:n])
                remaining -= n


def _make_many_entries_zip(dest: Path, count: int):
    with zipfile.ZipFile(dest, "w", compression=zipfile.ZIP_STORED) as zf:
        for i in range(count):
            zf.writestr(f"e_{i}.txt", b"x")


class Phase22PackagingAndHardeningTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_offline_pyproject_modules_entrypoints_and_deps(self):
        from packaging.requirements import Requirement

        pyproject = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
        py_modules = set(pyproject["tool"]["setuptools"]["py-modules"])
        actual_modules = {
            p.stem for p in ROOT.glob("*.py") if not p.name.startswith("test_")
        }
        self.assertEqual(py_modules, actual_modules)

        # Verify declared console scripts resolve cleanly to callables
        scripts = pyproject["project"]["scripts"]
        for name, target in scripts.items():
            mod_name, attr_name = target.split(":", 1)
            mod = importlib.import_module(mod_name)
            self.assertTrue(callable(getattr(mod, attr_name)), f"Entry point {name} -> {target} not callable")

        # Verify all declared runtime dependencies match installed versions offline
        for raw_req in pyproject["project"]["dependencies"]:
            req = Requirement(raw_req)
            installed_ver = importlib.metadata.version(req.name)
            self.assertIn(installed_ver, req.specifier, f"{req.name}=={installed_ver} fails {raw_req}")

        # Verify isolated execution from an unrelated working directory via PYTHONPATH
        env = dict(os.environ)
        env["PYTHONPATH"] = str(ROOT)
        p = subprocess.run(
            [sys.executable, "-m", "format_convert", "--list"],
            cwd=str(self.d),
            env=env,
            text=True,
            encoding="utf-8",
            capture_output=True,
            timeout=30,
            check=False,
        )
        self.assertEqual(p.returncode, 0, p.stderr)
        self.assertIn(".xlsx", json.loads(p.stdout)["inputs"])

    def test_xlsx_and_docx_zip_bomb_and_entry_limit_rejected(self):
        # 1. XLSX decompressed size > MAX_ZIP_UNCOMPRESSED_BYTES (105 MiB of zeros -> ~105 KB on disk)
        bomb_xlsx = self.d / "bomb.xlsx"
        _make_zip_bomb(bomb_xlsx, format_convert.MAX_ZIP_UNCOMPRESSED_BYTES + 5 * 1024 * 1024)
        self.assertLess(bomb_xlsx.stat().st_size, 512 * 1024)  # tiny compressed bomb

        out_csv = self.d / "out.csv"
        p = run_cli(str(bomb_xlsx), "-o", str(out_csv))
        self.assertEqual(p.returncode, 2)
        self.assertIn("Sicherheitslimit", p.stderr)
        self.assertNotIn("Traceback", p.stderr)
        self.assertFalse(out_csv.exists())

        # Inspect also blocks cleanly without OOM
        rep = format_convert.inspect_inputs([bomb_xlsx], target_format=".csv")
        self.assertFalse(rep["can_convert"])
        self.assertTrue(any("Sicherheitslimit" in e for e in rep["blocking_errors"]))

        # 2. DOCX decompressed size > MAX_ZIP_UNCOMPRESSED_BYTES
        bomb_docx = self.d / "bomb.docx"
        _make_zip_bomb(
            bomb_docx,
            format_convert.MAX_ZIP_UNCOMPRESSED_BYTES + 5 * 1024 * 1024,
            entry_name="word/document.xml",
        )
        out_txt = self.d / "out.txt"
        p_docx = run_cli(str(bomb_docx), "-o", str(out_txt))
        self.assertEqual(p_docx.returncode, 2)
        self.assertIn("Sicherheitslimit", p_docx.stderr)
        self.assertNotIn("Traceback", p_docx.stderr)
        self.assertFalse(out_txt.exists())

        # 3. Excessive ZIP entry count (> MAX_ZIP_ENTRIES)
        many_xlsx = self.d / "many.xlsx"
        _make_many_entries_zip(many_xlsx, format_convert.MAX_ZIP_ENTRIES + 5)
        p_many = run_cli(str(many_xlsx), "-o", str(self.d / "many.csv"))
        self.assertEqual(p_many.returncode, 2)
        self.assertIn("ZIP-Eintraege", p_many.stderr)
        self.assertNotIn("Traceback", p_many.stderr)

    def test_windows_path_edge_cases_rejected_cleanly(self):
        src = self.d / "valid.csv"
        src.write_text("A,B\n1,2\n", encoding="utf-8")

        # 1. Reserved Windows device names (with and without extensions)
        for bad_name in ("CON.json", "NUL.json", "aux.json", "COM1.json", "LPT9.json", "prn .json"):
            with self.subTest(reserved_output=bad_name):
                p = run_cli(str(src), "-o", str(self.d / bad_name))
                self.assertEqual(p.returncode, 2)
                self.assertIn("Windows-Geraetename", p.stderr)
                self.assertNotIn("Traceback", p.stderr)

        # 2. UNC network paths (offline guarantee)
        for unc in (r"\\evil-server\share\in.csv", "//evil-server/share/in.csv", r"\\?\UNC\server\share\in.csv"):
            with self.subTest(unc_path=unc):
                p = run_cli(unc, "-o", str(self.d / "out.json"))
                self.assertEqual(p.returncode, 2)
                self.assertIn("UNC", p.stderr)
                self.assertNotIn("Traceback", p.stderr)

                rep = format_convert.inspect_inputs([unc], target_format=".json")
                self.assertFalse(rep["can_convert"])
                self.assertTrue(any("UNC" in e for e in rep["blocking_errors"]))

        # 3. Windows drive-relative paths (e.g. C:foo.csv)
        p_dr = run_cli("C:relative_input.csv", "-o", str(self.d / "out.json"))
        self.assertEqual(p_dr.returncode, 2)
        self.assertIn("Laufwerks-relativer Pfad", p_dr.stderr)
        self.assertNotIn("Traceback", p_dr.stderr)

        # 4. Trailing space or dot in output filename
        for bad_leaf in ("trailing.json ", "trailing."):
            with self.subTest(trailing=bad_leaf):
                with self.assertRaises(format_convert.ConversionError) as ctx:
                    format_convert.convert_with_report(
                        [src], str(self.d / bad_leaf), overwrite=True, capture_errors=True
                    )
                self.assertIn("Leerzeichen oder Punkt", str(ctx.exception))

        # 5. NTFS ADS colon in output filename
        with self.assertRaises(format_convert.ConversionError) as ctx:
            format_convert.convert_with_report(
                [src], str(self.d / "out.json:ads"), overwrite=True, capture_errors=True
            )
        self.assertIn("Doppelpunkt", str(ctx.exception))

        # 6. Long path OSError handled cleanly without traceback
        deep_dir = self.d / ("a" * 120) / ("b" * 120) / ("c" * 60)
        p_long = run_cli(str(src), "-o", str(deep_dir / "out.json"))
        self.assertEqual(p_long.returncode, 2)
        self.assertNotIn("Traceback", p_long.stderr)


class Phase22LocalUIConcurrencyAndCleanupTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)
        self.isolated_tmp = self.d / "srv_tmp"
        self.isolated_tmp.mkdir()
        self.server = format_convert_ui.create_server(host="127.0.0.1", port=0)
        self.port = self.server.server_address[1]
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

    def tearDown(self):
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=5)
        self.tmp.cleanup()

    def _post_json(self, path: str, payload: dict, headers: dict | None = None):
        body = json.dumps(payload).encode("utf-8")
        req_headers = {
            "Content-Type": "application/json",
            "Origin": f"http://127.0.0.1:{self.port}",
            "Sec-Fetch-Site": "same-origin",
        }
        if headers:
            req_headers.update(headers)
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=HTTP_TEST_TIMEOUT)
        try:
            conn.request("POST", path, body=body, headers=req_headers)
            resp = conn.getresponse()
            raw = resp.read()
            return resp.status, json.loads(raw.decode("utf-8")) if raw else {}
        finally:
            conn.close()

    def test_concurrent_conversions_no_temp_collisions_or_leaks(self):
        def worker(idx: int):
            csv_text = f"ID,Name\n00{idx},User_{idx}\n".encode("utf-8")
            st, data = self._post_json(
                "/api/convert",
                {
                    "uploads": [{"name": f"file_{idx}.csv", "content_b64": base64.b64encode(csv_text).decode("ascii")}],
                    "target_format": ".json",
                    "audit": True,
                },
            )
            return idx, st, data

        with mock.patch.object(tempfile, "tempdir", str(self.isolated_tmp)):
            with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
                results = list(pool.map(worker, range(12)))

        for idx, st, data in results:
            self.assertEqual(st, 200, f"Worker {idx} failed: {data}")
            self.assertEqual(data["status"], "ok")
            decoded = json.loads(base64.b64decode(data["content_b64"]).decode("utf-8"))
            self.assertEqual(decoded, [{"ID": f"00{idx}", "Name": f"User_{idx}"}])
            self.assertEqual(data["audit"]["status"], "clean")

        # Zero temp directories/files leaked after all concurrent requests
        self.assertEqual(list(self.isolated_tmp.iterdir()), [])

    def test_concurrent_overwrite_protection_local_target(self):
        src = self.d / "shared_in.csv"
        src.write_text("A,B\n1,2\n", encoding="utf-8")
        target = self.d / "shared_out.json"

        def worker(_):
            return self._post_json(
                "/api/convert",
                {"paths": [str(src)], "output": str(target), "overwrite": False},
            )

        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
            results = list(pool.map(worker, range(6)))

        statuses = [st for st, _ in results]
        self.assertEqual(statuses.count(200), 1, f"Expected exactly 1 success, got {results}")
        self.assertEqual(statuses.count(422), 5)
        self.assertEqual(json.loads(target.read_text(encoding="utf-8")), [{"A": "1", "B": "2"}])

    def test_aborted_request_and_reserved_upload_name_and_temp_cleanup(self):
        # 1. Aborted/truncated client socket mid-POST must not wedge or crash the server
        sock = socket.create_connection(("127.0.0.1", self.port), timeout=HTTP_TEST_TIMEOUT)
        try:
            req = (
                f"POST /api/convert HTTP/1.1\r\n"
                f"Host: 127.0.0.1:{self.port}\r\n"
                f"Content-Type: application/json\r\n"
                f"Content-Length: 50000\r\n\r\n"
                f"{{\"uploads\": [{{\"name\": \"a.csv\""
            ).encode("utf-8")
            sock.sendall(req)
        finally:
            sock.close()

        # Server remains healthy immediately after aborted connection
        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=HTTP_TEST_TIMEOUT)
        try:
            conn.request("GET", "/api/matrix")
            resp = conn.getresponse()
            self.assertEqual(resp.status, 200)
        finally:
            conn.close()

        # 2. Reserved Windows filename and trailing space/dot rejected in upload
        csv_b64 = base64.b64encode(b"A,B\n1,2\n").decode("ascii")
        with mock.patch.object(tempfile, "tempdir", str(self.isolated_tmp)):
            for bad in ("CON.csv", "nul.csv", "report.csv ", "report."):
                st, data = self._post_json(
                    "/api/convert",
                    {"uploads": [{"name": bad, "content_b64": csv_b64}], "target_format": ".json"},
                )
                self.assertEqual(st, 400, f"Expected 400 for {bad!r}, got {st}: {data}")

            # 3. Failed conversion (corrupt zip bomb) also leaves zero temp files
            bomb = self.d / "ui_bomb.xlsx"
            _make_zip_bomb(bomb, format_convert.MAX_ZIP_UNCOMPRESSED_BYTES + 2 * 1024 * 1024)
            bomb_b64 = base64.b64encode(bomb.read_bytes()).decode("ascii")
            st_b, data_b = self._post_json(
                "/api/convert",
                {"uploads": [{"name": "bomb.xlsx", "content_b64": bomb_b64}], "target_format": ".csv"},
            )
            self.assertEqual(st_b, 422)
            self.assertIn("Sicherheitslimit", data_b["error"])

        self.assertEqual(list(self.isolated_tmp.iterdir()), [])

    def test_ui_audit_endpoint_and_csrf_protection(self):
        # Cross-origin blocked on /api/audit
        st_csrf, _ = self._post_json(
            "/api/audit",
            {"source": "a.csv", "target": "b.csv"},
            headers={"Origin": "https://evil.example", "Sec-Fetch-Site": "cross-site"},
        )
        self.assertEqual(st_csrf, 403)

        # Valid /api/audit upload comparing JSON with leading zero against coerced JSON
        src_b64 = base64.b64encode(b'[{"plz": "00123", "note": null}]').decode("ascii")
        dst_b64 = base64.b64encode(b'[{"plz": 123, "note": ""}]').decode("ascii")
        st_ok, data = self._post_json(
            "/api/audit",
            {
                "uploads": [
                    {"name": "src.json", "content_b64": src_b64},
                    {"name": "dst.json", "content_b64": dst_b64},
                ]
            },
        )
        self.assertEqual(st_ok, 200, data)
        self.assertEqual(data["status"], "findings")
        self.assertEqual(data["summary"]["by_category"]["leading_zero_stripped"], 1)
        self.assertEqual(data["summary"]["by_category"]["null_empty_conflation"], 1)


class Phase22RoundtripAuditTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_audit_detects_all_silent_corruption_classes(self):
        src_header = ["plz", "big_id", "nullable", "ts_tz", "ts_trunc", "flag", "amount"]
        src_rows = [
            [
                "00123",                                           # leading zero stripped -> 123
                9007199254740993,                                  # IEEE-754 precision loss -> 9007199254740992
                None,                                              # NULL/empty conflation -> ""
                "2026-05-01T10:00:00+02:00",                       # timezone dropped -> naive
                datetime.datetime(2026, 5, 1, 14, 30, 0),          # datetime truncated to date
                True,                                              # bool -> str type coercion
                "42",                                              # str -> int type coercion
            ]
        ]
        dst_header = list(src_header)
        dst_rows = [
            [
                123,
                9007199254740992,
                "",
                "2026-05-01T10:00:00",
                datetime.date(2026, 5, 1),
                "True",
                42,
            ]
        ]
        rep = format_convert_audit.audit_tables(src_header, src_rows, dst_header, dst_rows)
        self.assertEqual(rep["status"], "findings")
        by_cat = rep["summary"]["by_category"]
        self.assertEqual(by_cat["leading_zero_stripped"], 1)
        self.assertEqual(by_cat["precision_loss"], 1)
        self.assertEqual(by_cat["null_empty_conflation"], 1)
        self.assertEqual(by_cat["date_timezone_shift"], 2)
        self.assertEqual(by_cat["type_coercion"], 2)
        self.assertEqual(rep["summary"]["total_findings"], 7)

    def test_audit_date_timezone_offset_shift_and_structure_drift(self):
        rep = format_convert_audit.audit_tables(
            ["ts", "day"],
            [["2026-05-01T10:00:00+02:00", "2026-05-01"]],
            ["ts", "day_renamed"],
            [["2026-05-01T08:00:00Z", "2026-05-02"], ["extra", "row"]],
        )
        by_cat = rep["summary"]["by_category"]
        self.assertEqual(by_cat["structure_drift"], 2)  # header + row count
        self.assertEqual(by_cat["date_timezone_shift"], 2)  # tz offset changed + date shifted

    def test_audit_cli_convert_and_standalone_modes(self):
        # 1. Clean CSV -> XLSX conversion with leading zeros preserved
        src_csv = self.d / "clean.csv"
        src_csv.write_text("PLZ;Stadt\n01067;Dresden\n00123;Berlin\n", encoding="utf-8")
        out_xlsx = self.d / "clean.xlsx"
        p_clean = run_cli(str(src_csv), "-o", str(out_xlsx), "--audit", "--json")
        self.assertEqual(p_clean.returncode, 0, p_clean.stderr)
        rep_clean = json.loads(p_clean.stdout)
        self.assertEqual(rep_clean["audit"]["status"], "clean")
        self.assertEqual(rep_clean["audit"]["summary"]["total_findings"], 0)

        # 2. JSON with null, int, bool -> CSV triggers audit findings (null conflation + type coercions).
        #    Nested values are refused by the converter (upstream semantics), so none are used here.
        src_json = self.d / "typed.json"
        src_json.write_text(
            json.dumps([{"id": "00123", "count": 42, "active": True, "note": None}]),
            encoding="utf-8",
        )
        out_csv = self.d / "typed.csv"
        p_conv = run_cli(str(src_json), "-o", str(out_csv), "--audit", "--json")
        self.assertEqual(p_conv.returncode, 0, p_conv.stderr)
        audit = json.loads(p_conv.stdout)["audit"]
        self.assertEqual(audit["status"], "findings")
        self.assertEqual(audit["summary"]["by_category"]["leading_zero_stripped"], 0)  # format_convert preserves "00123"!
        self.assertEqual(audit["summary"]["by_category"]["null_empty_conflation"], 1)
        self.assertEqual(audit["summary"]["by_category"]["type_coercion"], 2)  # count, active

        # 3. Standalone --audit comparing two files exits 1 when findings exist, 0 when clean
        p_stand_findings = run_cli(str(src_json), str(out_csv), "--audit", "--json")
        self.assertEqual(p_stand_findings.returncode, 1)
        self.assertEqual(json.loads(p_stand_findings.stdout)["status"], "findings")

        p_stand_clean = run_cli(str(src_csv), str(out_xlsx), "--audit")
        self.assertEqual(p_stand_clean.returncode, 0)
        self.assertIn("AUDIT OK", p_stand_clean.stdout)

        # 4. Non-tabular output with --audit skips cleanly without error
        out_pdf = self.d / "clean.pdf"
        p_pdf = run_cli(str(src_csv), "-o", str(out_pdf), "--audit", "--json")
        self.assertEqual(p_pdf.returncode, 0, p_pdf.stderr)
        self.assertEqual(json.loads(p_pdf.stdout)["audit"]["status"], "skipped")


if __name__ == "__main__":
    unittest.main()

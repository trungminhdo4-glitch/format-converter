"""Phase 26 (strand E): packaging metadata checks that need no build backend.

The wheel build/install/uninstall cycle is blocked until the owner approves setuptools
(setup-notes/p24-build-tools-approval.md, bench/p25_wheel_check.py). These offline checks
cover what a wrong pyproject.toml would break before any build: the module list, the
console entry points, the declared runtime dependencies and the Python lower bound.
"""
import importlib
import re
import sys
import tomllib
import unittest
from pathlib import Path

import format_convert as fc

ROOT = Path(__file__).resolve().parent
PYPROJECT = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))


class PyprojectMatchesSource(unittest.TestCase):
    def test_py_modules_are_exactly_the_shipped_modules(self):
        declared = set(PYPROJECT["tool"]["setuptools"]["py-modules"])
        on_disk = {p.stem for p in ROOT.glob("format_convert*.py")}
        self.assertEqual(declared, on_disk)

    def test_console_scripts_resolve_to_callables(self):
        scripts = PYPROJECT["project"]["scripts"]
        self.assertEqual(set(scripts), {"format-convert", "format-convert-ui"})
        for name, target in scripts.items():
            module, _, attr = target.partition(":")
            with self.subTest(script=name):
                self.assertTrue(callable(getattr(importlib.import_module(module), attr)))

    def test_every_lazy_runtime_dependency_is_declared(self):
        declared = {
            re.split(r"[<>=!~ ;\[]", dep, maxsplit=1)[0].lower() for dep in PYPROJECT["project"]["dependencies"]
        }
        needed = {dist.lower() for dist, _module in fc.DEPS.values()}
        self.assertEqual(needed - declared, set())

    def test_running_python_satisfies_requires_python(self):
        spec = PYPROJECT["project"]["requires-python"]
        match = re.fullmatch(r">=(\d+)\.(\d+)", spec)
        assert match is not None, spec
        self.assertGreaterEqual(sys.version_info[:2], (int(match.group(1)), int(match.group(2))))

    def test_build_backend_is_the_one_awaiting_approval(self):
        # If this changes, update the approval template and bench/p25_wheel_check.py.
        self.assertEqual(PYPROJECT["build-system"]["build-backend"], "setuptools.build_meta")
        self.assertEqual(PYPROJECT["build-system"]["requires"], ["setuptools>=61"])


if __name__ == "__main__":
    unittest.main()

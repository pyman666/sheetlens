"""Verify the package has no service, web, database, or Redis imports."""

from __future__ import annotations

import ast
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PACKAGE_DIR = ROOT / "src" / "sheetlens"
FORBIDDEN = {
    "infra",
    "document",
    "fastapi",
    "starlette",
    "sqlalchemy",
    "redis",
    "flask",
    "django",
    "celery",
}


def test_source_has_no_forbidden_imports():
    bad: list[str] = []
    for path in sorted(PACKAGE_DIR.rglob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    root = alias.name.split(".")[0]
                    if root in FORBIDDEN:
                        bad.append(f"{path.relative_to(ROOT)}: import {alias.name}")
            elif isinstance(node, ast.ImportFrom):
                if node.level:
                    continue
                if node.module and node.module.split(".")[0] in FORBIDDEN:
                    bad.append(f"{path.relative_to(ROOT)}: from {node.module} import ...")
    assert bad == []
    assert not (PACKAGE_DIR / "clients").exists()


def test_source_has_no_provider_sdk_imports():
    providers = {
        "anthropic",
        "google",
        "httpx",
        "litellm",
        "openai",
        "requests",
        "urllib3",
    }
    bad: list[str] = []
    for path in sorted(PACKAGE_DIR.rglob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    if alias.name.split(".")[0] in providers:
                        bad.append(f"{path.relative_to(ROOT)}: import {alias.name}")
            elif isinstance(node, ast.ImportFrom):
                if node.level == 0 and node.module and node.module.split(".")[0] in providers:
                    bad.append(f"{path.relative_to(ROOT)}: from {node.module} import ...")
    assert bad == []


def test_package_imports_and_extracts_with_forbidden_modules_blocked():
    script = r"""
import io
import json
import sys

FORBIDDEN = {'infra', 'document', 'fastapi', 'starlette', 'sqlalchemy', 'redis', 'flask', 'django', 'celery'}

class Blocker:
    def find_spec(self, fullname, path=None, target=None):
        if fullname.split('.')[0] in FORBIDDEN:
            raise ImportError('blocked: ' + fullname)
        return None

sys.meta_path.insert(0, Blocker())

import sheetlens
from openpyxl import Workbook

assert isinstance(sheetlens.__version__, str) and sheetlens.__version__


def workbook_bytes(rows):
    workbook = Workbook()
    sheet = workbook.active
    for row in rows:
        sheet.append(row)
    buffer = io.BytesIO()
    workbook.save(buffer)
    return buffer.getvalue()


long_raw = workbook_bytes([
    ['parts', 'day', 'qty'],
    ['P1', '2026-01-05', 2],
])
long_spec = sheetlens.parse_spec(json.dumps({
    'layout': 'long',
    'fields': [
        {'key': 'partNo', 'column': 'parts'},
        {'key': 'date', 'column': 'day'},
        {'key': 'qty', 'column': 'qty'},
    ],
}))
long_report = sheetlens.preview_spec(long_raw, long_spec, label='probe-long')
assert long_report.ok, long_report.issues
long_result = sheetlens.extract_long(
    long_raw,
    sheetlens.compile_config('probe-long', long_spec),
)
assert long_result.via == 'python'
assert long_result.rows == [{'partNo': 'P1', 'date': '2026-01-05', 'qty': 2}]

wide_raw = workbook_bytes([
    ['parts', '2026-01-05'],
    ['P1', 4],
])
wide_spec = sheetlens.parse_spec(json.dumps({
    'layout': 'wide',
    'var_pattern': r'^20\d{2}-\d{2}-\d{2}$',
    'fields': [{'key': 'partNo', 'column': 'parts'}],
}))
wide_result = sheetlens.extract_wide(
    wide_raw,
    sheetlens.compile_config('probe-wide', wide_spec),
)
assert wide_result.rows == [
    {'partNo': 'P1', 'data': [{'date': '2026-01-05', 'qty': 4}]}
]
"""
    env = os.environ.copy()
    src = str(ROOT / "src")
    env["PYTHONPATH"] = src + os.pathsep + env.get("PYTHONPATH", "")
    proc = subprocess.run(
        [sys.executable, "-c", script],
        cwd=str(ROOT),
        env=env,
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr


def test_optional_llm_layer_and_provider_sdks_are_lazy():
    script = r"""
import sys

BLOCKED = {'httpx', 'openai', 'litellm', 'google', 'google.genai'}

class Blocker:
    def find_spec(self, fullname, path=None, target=None):
        if fullname in BLOCKED or fullname.split('.')[0] in BLOCKED:
            raise ImportError('blocked: ' + fullname)
        return None

sys.meta_path.insert(0, Blocker())

import sheetlens

assert 'sheetlens.llm' not in sys.modules
assert not BLOCKED.intersection(sys.modules)

import sheetlens.llm as llm

assert callable(llm.generate_spec)
assert callable(llm.repair_config)
assert callable(llm.extract_with_repair)
assert not BLOCKED.intersection(sys.modules)
"""
    env = os.environ.copy()
    src = str(ROOT / "src")
    env["PYTHONPATH"] = src + os.pathsep + env.get("PYTHONPATH", "")
    proc = subprocess.run(
        [sys.executable, "-c", script],
        cwd=str(ROOT),
        env=env,
        capture_output=True,
        text=True,
        check=False,
    )
    assert proc.returncode == 0, proc.stderr

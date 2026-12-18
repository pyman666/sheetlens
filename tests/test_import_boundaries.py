"""Guard the standalone boundary: no business service, web, DB, or Redis imports."""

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


def test_package_imports_and_extracts_with_forbidden_modules_blocked():
    script = """
import sys

FORBIDDEN = {'infra', 'document', 'fastapi', 'starlette', 'sqlalchemy', 'redis', 'flask', 'django', 'celery'}

class Blocker:
    def find_spec(self, fullname, path=None, target=None):
        if fullname.split('.')[0] in FORBIDDEN:
            raise ImportError('blocked: ' + fullname)
        return None

sys.meta_path.insert(0, Blocker())
import sheetlens
assert sheetlens.__version__ == '0.1.0'
spec = sheetlens.parse_spec('{"layout":"long","sheet":1,"fields":[{"key":"date","column":"日期"},{"key":"qty","column":"数量"}]}')
raw = None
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

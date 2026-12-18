"""Keep the runtime version and package metadata in sync."""

from __future__ import annotations

import tomllib
from pathlib import Path

import sheetlens

ROOT = Path(__file__).resolve().parents[1]


def test_version_matches_pyproject():
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    assert sheetlens.__version__ == project["project"]["version"]

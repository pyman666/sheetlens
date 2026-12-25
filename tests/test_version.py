"""Keep the runtime version and package metadata in sync."""

from __future__ import annotations

import tomllib
from pathlib import Path

import sheetlens

ROOT = Path(__file__).resolve().parents[1]


def test_version_matches_pyproject():
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    assert sheetlens.__version__ == project["project"]["version"]


def test_all_exports_are_sorted_unique_and_resolvable():
    names = sheetlens.__all__
    assert len(names) == len(set(names))
    assert names == sorted(names)
    missing = [name for name in names if not hasattr(sheetlens, name)]
    assert missing == []


def test_typing_marker_and_project_links_are_packaged_metadata():
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]
    assert (ROOT / "src" / "sheetlens" / "py.typed").is_file()
    assert "Typing :: Typed" in project["classifiers"]
    assert project["urls"]["Repository"].endswith("/sheetlens")

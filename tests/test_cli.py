"""CLI integration tests against the shipped synthetic demo files."""

from __future__ import annotations

import io
import json
from pathlib import Path

from sheetlens.cli import main
from tests.helpers import long_spec

ROOT = Path(__file__).resolve().parents[1]
EXAMPLES = ROOT / "examples"


def test_cli_preview_and_extract_long_demo(capsys, tmp_path):
    workbook = str(EXAMPLES / "demo_long.xlsx")
    spec = str(EXAMPLES / "long_spec.json")

    assert main(["preview", workbook, "--spec", spec, "--label", "demo-long"]) == 0
    report = json.loads(capsys.readouterr().out)
    assert report["ok"] is True
    assert report["layout"] == "long"
    assert report["total_rows"] == 4
    assert report["coverage"]["note"] == 0.75

    out = tmp_path / "long-rows.json"
    assert main(["extract", workbook, "--spec", spec, "--label", "demo-long", "--output", str(out)]) == 0
    result = json.loads(out.read_text(encoding="utf-8"))
    assert result["via"] == "python"
    assert len(result["rows"]) == 4
    assert result["rows"][0] == {
        "partNo": "DEMO-P001",
        "date": "2026-01-05",
        "qty": 120,
        "note": "正常出库",
    }


def test_cli_preview_and_extract_wide_demo(capsys, tmp_path):
    workbook = str(EXAMPLES / "demo_wide.xlsx")
    spec = str(EXAMPLES / "wide_spec.json")

    assert main(["preview", workbook, "--spec", spec]) == 0
    report = json.loads(capsys.readouterr().out)
    assert report["ok"] is True
    assert report["layout"] == "wide"
    assert report["meta"]["dynamic_columns"] == 3
    assert report["total_rows"] == 2

    out = tmp_path / "wide-rows.json"
    assert main(["extract", workbook, "--spec", spec, "--output", str(out)]) == 0
    result = json.loads(out.read_text(encoding="utf-8"))
    assert [row["partNo"] for row in result["rows"]] == ["DEMO-P001", "DEMO-P002"]
    assert result["meta"] == {"dynamic_columns": 3}


def test_cli_validate_spec_and_stdin(capsys, monkeypatch):
    spec = str(EXAMPLES / "long_spec.json")
    assert main(["validate-spec", "--spec", spec]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["ok"] is True
    assert payload["config_type"] == "LongExcelConfig"

    monkeypatch.setattr("sys.stdin", io.StringIO(long_spec().model_dump_json()))
    assert main(["validate-spec", "--spec", "-"]) == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["layout"] == "long"
    assert payload["fields"] == ["partNo", "date", "qty", "note"]


def test_cli_errors_return_nonzero_with_json(capsys, tmp_path):
    bad_spec = tmp_path / "bad.json"
    bad_spec.write_text('{"layout": "wide"}', encoding="utf-8")
    assert main(["validate-spec", "--spec", str(bad_spec)]) == 2
    captured = capsys.readouterr()
    assert captured.out == ""
    error = json.loads(captured.err)
    assert error["ok"] is False

    missing_workbook = tmp_path / "missing.xlsx"
    assert main(["preview", str(missing_workbook), "--spec", str(EXAMPLES / "long_spec.json")]) == 2
    error = json.loads(capsys.readouterr().err)
    assert error["ok"] is False
    assert error["type"] == "FileNotFoundError"


def test_cli_preview_failure_returns_one_and_prints_report(capsys):
    # The wide spec points at sheet "需求", which does not exist in the long demo workbook.
    assert (
        main(
            [
                "preview",
                str(EXAMPLES / "demo_long.xlsx"),
                "--spec",
                str(EXAMPLES / "wide_spec.json"),
            ]
        )
        == 1
    )
    report = json.loads(capsys.readouterr().out)
    assert report["ok"] is False
    assert report["issues"][0]["code"] == "parse_failed"


def test_cli_version_flag(capsys):
    import pytest

    from sheetlens import __version__

    with pytest.raises(SystemExit) as exc_info:
        main(["--version"])
    assert exc_info.value.code == 0
    assert __version__ in capsys.readouterr().out

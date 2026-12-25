"""Command-line interface for sheetlens."""

from __future__ import annotations

import argparse
import json
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from . import __version__
from .api import extract
from .errors import ExtractionError
from .preview import preview_spec
from .spec import LongSpec, WideSpec, compile_config, parse_spec


def _read_spec(path: str) -> LongSpec | WideSpec:
    if path == "-":
        buffer = getattr(sys.stdin, "buffer", None)
        text = buffer.read().decode("utf-8") if buffer is not None else sys.stdin.read()
    else:
        text = Path(path).read_text(encoding="utf-8")
    return parse_spec(text)


def _read_workbook(path: str) -> bytes:
    return Path(path).read_bytes()


def _write_stream(stream: Any, text: str) -> None:
    """Write text to a stream as UTF-8."""
    payload = text + "\n"
    encoding = (getattr(stream, "encoding", None) or "").lower().replace("_", "-")
    if encoding in {"utf-8", "utf8"}:
        stream.write(payload)
        stream.flush()
        return
    buffer = getattr(stream, "buffer", None)
    if buffer is not None:
        buffer.write(payload.encode("utf-8"))
        buffer.flush()
    else:
        stream.write(payload)
        stream.flush()


def _error_payload(exc: BaseException) -> dict[str, Any]:
    if isinstance(exc, ExtractionError):
        payload: dict[str, Any] = {"error": exc.reason, "type": type(exc).__name__}
        ctx = getattr(exc, "ctx", None)
        if ctx:
            payload["ctx"] = ctx
        return payload
    return {"error": str(exc), "type": type(exc).__name__}


def _dump(payload: Any, *, output: str | None = None) -> None:
    text = json.dumps(payload, ensure_ascii=False, indent=2)
    if output:
        Path(output).write_text(text + "\n", encoding="utf-8")
    else:
        _write_stream(sys.stdout, text)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sheetlens", description="Deterministic Excel extraction from declarative specs."
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    preview = sub.add_parser("preview", help="compile a spec and validate it on a sample workbook")
    preview.add_argument("workbook", help="path to .xlsx file")
    preview.add_argument("--spec", required=True, help="spec JSON file (or '-' for stdin)")
    preview.add_argument("--label", default="preview", help="config label used in diagnostics")
    preview.add_argument(
        "--check-formulas",
        action="store_true",
        help="scan the sheet for formula cells with no cached value",
    )
    preview.add_argument(
        "--strict-values",
        action="store_true",
        help="treat skipped non-numeric dynamic value cells in wide layout as errors",
    )
    preview.add_argument("--output", help="write JSON report to this file instead of stdout")

    extract_parser = sub.add_parser("extract", help="run deterministic extraction")
    extract_parser.add_argument("workbook", help="path to .xlsx file")
    extract_parser.add_argument("--spec", required=True, help="spec JSON file (or '-' for stdin)")
    extract_parser.add_argument("--label", default="extract", help="config label used in diagnostics")
    extract_parser.add_argument("--output", help="write JSON result to this file instead of stdout")

    validate = sub.add_parser("validate-spec", help="validate and compile a spec without a workbook")
    validate.add_argument("--spec", required=True, help="spec JSON file (or '-' for stdin)")
    validate.add_argument("--label", default="spec", help="config label used in diagnostics")
    validate.add_argument("--output", help="write JSON result to this file instead of stdout")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    try:
        spec = _read_spec(args.spec)
        if args.command == "validate-spec":
            config = compile_config(args.label, spec)
            _dump(
                {
                    "ok": True,
                    "layout": spec.layout,
                    "label": args.label,
                    "fields": [field.key for field in spec.fields],
                    "config_type": type(config).__name__,
                },
                output=args.output,
            )
            return 0

        raw = _read_workbook(args.workbook)
        if args.command == "preview":
            report = preview_spec(
                raw,
                spec,
                label=args.label,
                check_formulas=args.check_formulas,
                strict_values=args.strict_values,
            )
            _dump(report.model_dump(mode="json"), output=args.output)
            return 0 if report.ok else 1

        result = extract(raw, spec, label=args.label)
        _dump(result.model_dump(mode="json"), output=args.output)
        return 0
    except (ExtractionError, OSError, ValueError, json.JSONDecodeError) as exc:
        _write_stream(sys.stderr, json.dumps({"ok": False, **_error_payload(exc)}, ensure_ascii=False))
        return 2


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())

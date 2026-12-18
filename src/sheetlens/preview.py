"""Deterministic sample validation for declarative specs."""

from __future__ import annotations

import math
import re
from typing import Any, Literal

from pydantic import BaseModel, Field

from .cells import is_nullish
from .errors import ExtractionError
from .long import LongExcelConfig, try_extract_long
from .spec import LongSpec, WideSpec, compile_config
from .wide import WideExcelConfig, try_extract_wide


class PreviewIssue(BaseModel):
    level: Literal["error", "warning"]
    code: str
    message: str


class PreviewReport(BaseModel):
    ok: bool
    layout: Literal["long", "wide"]
    total_rows: int = 0
    sample: list[dict] = Field(default_factory=list)
    tail: list[dict] = Field(default_factory=list)
    coverage: dict[str, float] = Field(default_factory=dict)
    meta: dict[str, Any] = Field(default_factory=dict)
    issues: list[PreviewIssue] = Field(default_factory=list)


def _json_value(value: Any) -> Any:
    if isinstance(value, dict):
        return {str(k): _json_value(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_json_value(v) for v in value]
    if hasattr(value, "item"):
        try:
            return _json_value(value.item())
        except (TypeError, ValueError):
            pass
    if hasattr(value, "isoformat"):
        return value.isoformat()
    if isinstance(value, float) and not math.isfinite(value):
        return None
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _coverage(rows: list[dict], keys: list[str]) -> dict[str, float]:
    if not rows:
        return {key: 0.0 for key in keys}
    return {
        key: round(sum(not is_nullish(row.get(key)) for row in rows) / len(rows), 4)
        for key in keys
    }


def _is_total_row(value: Any) -> bool:
    if value is None:
        return False
    return bool(
        re.match(r"^(合计|总计|小计|汇总|total\b|sum\b|subtotal\b)", str(value).strip(), re.I)
    )


def preview_spec(
    raw: bytes,
    spec: LongSpec | WideSpec,
    *,
    label: str = "preview",
) -> PreviewReport:
    """Compile and run a spec on sample workbook bytes, returning diagnostics."""
    issues: list[PreviewIssue] = []
    try:
        config = compile_config(label, spec)
        if isinstance(spec, LongSpec):
            rows, report = try_extract_long(raw, config)
            if not isinstance(config, LongExcelConfig):  # pragma: no cover - defensive typing
                raise TypeError("LongSpec did not compile to LongExcelConfig")
            meta: dict[str, Any] = {"date_report": report.model_dump()}
            if report.unparseable_rows:
                issues.append(
                    PreviewIssue(
                        level="error",
                        code="unparseable_dates",
                        message=f"{report.unparseable_rows} date cell(s) could not be normalized.",
                    )
                )
        else:
            rows, dynamic_count = try_extract_wide(raw, config)
            if not isinstance(config, WideExcelConfig):  # pragma: no cover - defensive typing
                raise TypeError("WideSpec did not compile to WideExcelConfig")
            dates = [
                point.get(spec.var_name)
                for row in rows
                for point in row.get("data", [])
                if isinstance(point, dict)
            ]
            meta = {
                "dynamic_columns": dynamic_count,
                "sample_dates": dates[:8],
                "data_points": len(dates),
            }
            non_iso = [
                value
                for value in dates
                if not re.fullmatch(
                    r"\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:\d{2}:\d{2}(?:\.\d+)?)?",
                    str(value),
                )
            ]
            if non_iso:
                issues.append(
                    PreviewIssue(
                        level="warning",
                        code="non_iso_dynamic_headers",
                        message=f"{len(non_iso)} dynamic header value(s) are not YYYY-MM-DD.",
                    )
                )

        primary_key = spec.fields[0].key
        if any(_is_total_row(row.get(primary_key)) for row in rows):
            issues.append(
                PreviewIssue(
                    level="warning",
                    code="possible_total_rows",
                    message="Result may contain total/subtotal rows; they are not filtered automatically.",
                )
            )

        keys = [field.key for field in spec.fields]
        coverage = _coverage(rows, keys)
        for field in spec.fields:
            missing = sum(is_nullish(row.get(field.key)) for row in rows)
            if field.required and missing:
                issues.append(
                    PreviewIssue(
                        level="error",
                        code="empty_required_field",
                        message=f"Required field {field.key!r} is empty in {missing} row(s).",
                    )
                )
            elif not field.required and rows and missing == len(rows):
                issues.append(
                    PreviewIssue(
                        level="warning",
                        code="empty_optional_field",
                        message=f"Optional field {field.key!r} is empty in every row.",
                    )
                )

        ok = bool(rows) and not any(issue.level == "error" for issue in issues)
        return PreviewReport(
            ok=ok,
            layout=spec.layout,
            total_rows=len(rows),
            sample=[_json_value(row) for row in rows[:5]],
            tail=[_json_value(row) for row in rows[-2:]],
            coverage=coverage,
            meta=_json_value(meta),
            issues=issues,
        )
    except (ExtractionError, ValueError, RuntimeError, IndexError) as exc:
        reason = exc.reason if isinstance(exc, ExtractionError) else str(exc)
        meta = {}
        ctx = getattr(exc, "ctx", None)
        if ctx:
            meta["ctx"] = _json_value(ctx)
        return PreviewReport(
            ok=False,
            layout=spec.layout,
            meta=meta,
            issues=[
                PreviewIssue(
                    level="error",
                    code="parse_failed",
                    message=reason or type(exc).__name__,
                )
            ],
        )

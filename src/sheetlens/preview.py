"""Deterministic sample validation for declarative specs."""

from __future__ import annotations

import io
import re
from typing import Any, Literal

from openpyxl import load_workbook
from pydantic import BaseModel, Field

try:
    from openpyxl.worksheet.formula import ArrayFormula as _ArrayFormula
except ImportError:  # pragma: no cover - openpyxl < 3.1
    _ArrayFormula = None  # type: ignore[assignment,misc]

from .cells import is_nullish, to_json_value
from .errors import ExtractionError
from .long import LongExcelConfig, try_extract_long
from .spec import LongSpec, WideSpec, compile_config
from .wide import (
    WideExcelConfig,
    _extract_wide_stats_from_matrix,
    build_clean_matrix,
)


class PreviewIssue(BaseModel):
    level: Literal["error", "warning"]
    code: str
    message: str


class PreviewReport(BaseModel):
    ok: bool
    layout: Literal["long", "wide"]
    total_rows: int = 0
    skipped_cells: int = 0
    sample: list[dict] = Field(default_factory=list)
    tail: list[dict] = Field(default_factory=list)
    coverage: dict[str, float] = Field(default_factory=dict)
    meta: dict[str, Any] = Field(default_factory=dict)
    issues: list[PreviewIssue] = Field(default_factory=list)


def _select_ws(wb: Any, sheet: int | str) -> Any:
    if isinstance(sheet, str):
        return wb[sheet] if sheet in wb.sheetnames else None
    if 1 <= sheet <= len(wb.worksheets):
        return wb.worksheets[sheet - 1]
    return None


def _is_formula_cell(value: object) -> bool:
    if isinstance(value, str) and value.startswith("="):
        return True
    if _ArrayFormula is not None and isinstance(value, _ArrayFormula):
        return True
    return hasattr(value, "text") and isinstance(getattr(value, "text", None), str) and value.text.startswith("=")


def _count_uncached_formula_cells(raw: bytes, sheet: int | str) -> int:
    """Count formula cells whose cached value is None under data_only=True."""
    try:
        wb_formula = load_workbook(io.BytesIO(raw), read_only=True, data_only=False)
    except Exception:
        return 0
    formula_coords: set[tuple[int, int]] = set()
    try:
        ws = _select_ws(wb_formula, sheet)
        if ws is None:
            return 0
        for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            for c_idx, val in enumerate(row, start=1):
                if _is_formula_cell(val):
                    formula_coords.add((r_idx, c_idx))
    except Exception:
        return 0
    finally:
        wb_formula.close()

    if not formula_coords:
        return 0

    try:
        wb_values = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception:
        return 0
    uncached = 0
    try:
        ws_val = _select_ws(wb_values, sheet)
        if ws_val is None:
            return 0
        max_r = max(r for r, _ in formula_coords)
        for r_idx, row in enumerate(
            ws_val.iter_rows(min_row=1, max_row=max_r, values_only=True),
            start=1,
        ):
            for c_idx, val in enumerate(row, start=1):
                if (r_idx, c_idx) in formula_coords and val is None:
                    uncached += 1
        return uncached
    except Exception:
        return 0
    finally:
        wb_values.close()


def _coverage(rows: list[dict], keys: list[str]) -> dict[str, float]:
    if not rows:
        return {key: 0.0 for key in keys}
    return {key: round(sum(not is_nullish(row.get(key)) for row in rows) / len(rows), 4) for key in keys}


def _is_total_row(value: Any) -> bool:
    if value is None:
        return False
    return bool(re.match(r"^(合计|总计|小计|汇总|total\b|sum\b|subtotal\b)", str(value).strip(), re.I))


def preview_spec(
    raw: bytes,
    spec: LongSpec | WideSpec,
    *,
    label: str = "preview",
    check_formulas: bool = False,
    strict_values: bool = False,
) -> PreviewReport:
    """Compile and run a spec on sample workbook bytes, returning diagnostics."""
    issues: list[PreviewIssue] = []
    skipped_cells = 0
    try:
        config = compile_config(label, spec)
        if isinstance(spec, LongSpec):
            if not isinstance(config, LongExcelConfig):  # pragma: no cover
                raise TypeError("LongSpec did not compile to LongExcelConfig")
            rows, report = try_extract_long(raw, config)
            meta: dict[str, Any] = {"date_report": report.model_dump()}
            if report.unparseable_rows:
                issues.append(
                    PreviewIssue(
                        level="error",
                        code="unparseable_dates",
                        message=f"{report.unparseable_rows} date cell(s) could not be normalized.",
                    )
                )
            if "excel_serial" in report.source_date_format:
                issues.append(
                    PreviewIssue(
                        level="warning",
                        code="excel_serial_dates",
                        message=(
                            "Date column contains numeric Excel serial cells; verify they are "
                            "dates and not quantities or identifiers."
                        ),
                    )
                )
            if report.ambiguous_rows:
                issues.append(
                    PreviewIssue(
                        level="warning",
                        code="ambiguous_dates",
                        message=(
                            f"{report.ambiguous_rows} date cell(s) match both day-first and "
                            "month-first formats; values are parsed day-first."
                        ),
                    )
                )
        else:
            if not isinstance(config, WideExcelConfig):  # pragma: no cover
                raise TypeError("WideSpec did not compile to WideExcelConfig")
            matrix = build_clean_matrix(raw, config=config)
            stats = _extract_wide_stats_from_matrix(matrix, config)
            rows = stats.rows
            skipped_cells = stats.skipped_cells
            dates = [
                point.get(spec.var_name) for row in rows for point in row.get("data", []) if isinstance(point, dict)
            ]
            meta = {
                "dynamic_columns": stats.dynamic_columns,
                "sample_dates": dates[:8],
                "data_points": len(dates),
            }
            if stats.skipped_cells:
                meta["skipped_cells"] = stats.skipped_cells
                meta["skipped_samples"] = stats.skipped_samples
                issues.append(
                    PreviewIssue(
                        level="error" if strict_values else "warning",
                        code="non_numeric_value_cells",
                        message=(
                            f"{stats.skipped_cells} non-numeric dynamic value cell(s) "
                            "could not be parsed as numbers and were skipped."
                        ),
                    )
                )
            if stats.serial_headers:
                issues.append(
                    PreviewIssue(
                        level="warning",
                        code="excel_serial_dates",
                        message=(
                            f"{stats.serial_headers} dynamic header cell(s) were numeric Excel "
                            "serials normalized to ISO dates; verify they are dates."
                        ),
                    )
                )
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

        if check_formulas:
            uncached_formulas = _count_uncached_formula_cells(raw, spec.sheet)
            if uncached_formulas:
                meta["uncached_formula_cells"] = uncached_formulas
                issues.append(
                    PreviewIssue(
                        level="warning",
                        code="uncached_formula_cells",
                        message=(
                            f"{uncached_formulas} formula cell(s) have no cached value and read as null "
                            "under data_only=True; save the workbook in Excel to populate cached values."
                        ),
                    )
                )

        primary_key = (spec.primary_id or spec.fields[0].key) if isinstance(spec, WideSpec) else spec.fields[0].key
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
            skipped_cells=skipped_cells,
            sample=[{str(k): to_json_value(v) for k, v in row.items()} for row in rows[:5]],
            tail=[{str(k): to_json_value(v) for k, v in row.items()} for row in rows[-2:]],
            coverage=coverage,
            meta={str(k): to_json_value(v) for k, v in meta.items()},
            issues=issues,
        )
    except (ExtractionError, ValueError) as exc:
        reason = exc.reason if isinstance(exc, ExtractionError) else str(exc)
        meta = {}
        ctx = getattr(exc, "ctx", None)
        if ctx:
            meta["ctx"] = to_json_value(ctx)
        return PreviewReport(
            ok=False,
            layout=spec.layout,
            skipped_cells=int(ctx.get("skipped_cells", 0)) if isinstance(ctx, dict) else 0,
            meta=meta,
            issues=[
                PreviewIssue(
                    level="error",
                    code="parse_failed",
                    message=reason or type(exc).__name__,
                )
            ],
        )

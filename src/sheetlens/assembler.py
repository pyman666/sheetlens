"""Deterministic multi-sheet workbook assembly and skeleton helpers."""

from __future__ import annotations

import io
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import dataclass, field
from typing import Any, Literal

import numpy as np
from openpyxl import load_workbook
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet
from pydantic import BaseModel, ConfigDict, Field

from ._validation import validate_positive_int
from .cells import is_nullish
from .core import PyXL, _matrix_from_worksheet
from .errors import ExtractionFailure, WorkbookReadError
from .overrides import ConfigOverride


@dataclass(frozen=True)
class SheetMatch:
    """Result of matching a configured sheet name against a workbook."""

    actual: str | None = None
    prefix: bool = False
    ambiguous: list[str] = field(default_factory=list)


def match_sheet(wb: Workbook, name: str) -> SheetMatch:
    """Match a sheet by exact name or unidirectional prefix (``actual.startswith(name)``).

    Multiple prefix matches are reported via ``ambiguous`` rather than guessing.
    """
    if name in wb.sheetnames:
        return SheetMatch(actual=name)
    candidates = [sn for sn in wb.sheetnames if sn.startswith(name)]
    if len(candidates) > 1:
        return SheetMatch(ambiguous=candidates)
    if candidates:
        return SheetMatch(actual=candidates[0], prefix=True)
    return SheetMatch()


def find_sheet(wb: Workbook, name: str) -> Worksheet | None:
    """Return the matched worksheet or ``None``; raise ``ExtractionFailure`` on ambiguity."""
    matched = match_sheet(wb, name)
    if matched.ambiguous:
        raise ExtractionFailure(
            f"Sheet name {name!r} has multiple prefix matches: {matched.ambiguous}",
            ctx={"name": name, "matches": matched.ambiguous},
            repairable=False,
        )
    return wb[matched.actual] if matched.actual else None


@contextmanager
def open_sheet(raw: bytes, name: str) -> Iterator[Worksheet]:
    """Open ``raw`` and yield the matched worksheet, closing the workbook on exit."""
    try:
        wb = load_workbook(io.BytesIO(raw), data_only=True)
    except Exception as exc:
        raise WorkbookReadError(f"Failed to read workbook: {type(exc).__name__}: {exc}") from exc
    try:
        ws = find_sheet(wb, name)
        if ws is None:
            raise ExtractionFailure(
                f"Sheet {name!r} not found; available sheets: {wb.sheetnames}",
                ctx={"sheet": name, "sheets": list(wb.sheetnames)},
            )
        yield ws
    finally:
        wb.close()


def workbook_sheet_overview(
    raw: bytes,
    *,
    max_sheets: int = 16,
    max_rows: int = 2,
    max_cell_chars: int = 24,
    max_preview_chars: int = 300,
) -> str:
    """Render each sheet name and a short preview of its top rows using streaming reads."""
    validate_positive_int(max_sheets, "max_sheets")
    validate_positive_int(max_rows, "max_rows")
    validate_positive_int(max_cell_chars, "max_cell_chars")
    validate_positive_int(max_preview_chars, "max_preview_chars")
    try:
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
    except Exception as exc:
        raise WorkbookReadError(f"Failed to read workbook: {type(exc).__name__}: {exc}") from exc
    try:
        lines: list[str] = []
        sheet_names = list(wb.sheetnames)
        for sheet_name in sheet_names[:max_sheets]:
            ws = wb[sheet_name]
            rows = list(ws.iter_rows(min_row=1, max_row=max_rows, values_only=True))
            preview = " | ".join(str(v)[:max_cell_chars] for r in rows for v in r if not is_nullish(v))[
                :max_preview_chars
            ]
            lines.append(f"- {sheet_name!r}: {preview or '(empty)'}")
        if len(sheet_names) > max_sheets:
            lines.append(f"... (+{len(sheet_names) - max_sheets} more sheets)")
        return "\n".join(lines)
    finally:
        wb.close()


def ws_to_matrix(ws: Worksheet) -> np.ndarray:
    """Convert an openpyxl worksheet into a trimmed rectangular object ndarray."""
    matrix, _ = _matrix_from_worksheet(ws, include_merged=False)
    return matrix


def _skeleton_text(value: Any, *, max_chars: int = 24) -> str | None:
    if is_nullish(value):
        return None
    if isinstance(value, np.generic):
        try:
            value = value.item()
        except (TypeError, ValueError):
            pass
    if hasattr(value, "isoformat"):
        try:
            text = value.isoformat()
        except Exception:
            text = str(value)
    else:
        text = str(value)
    return text if len(text) <= max_chars else text[:max_chars] + "..."


def compact_skeleton(
    matrix: np.ndarray,
    *,
    header_notes: Sequence[str] | None = None,
    max_rows: int = 24,
    max_cols: int = 16,
    total_shape: tuple[int, int] | None = None,
) -> str:
    """Render the top-left of a matrix in compact ``R<row> | col=value`` form."""
    if matrix.ndim != 2:
        return "shape: rows=0, cols=0"
    win_rows, win_cols = matrix.shape
    n_rows, n_cols = total_shape if total_shape is not None else (win_rows, win_cols)
    rmax = min(max_rows, win_rows)
    cmax = min(max_cols, win_cols)
    lines: list[str] = [f"shape: rows={n_rows}, cols={n_cols} (showing first {rmax}x{cmax})"]
    if header_notes:
        lines.extend(f"# {note}" for note in header_notes)
    lines.append("format: R<row_1b> | <col_1b>=<value> | ...")
    lines.append("")
    for r in range(rmax):
        cells: list[str] = []
        for c in range(cmax):
            text = _skeleton_text(matrix[r, c])
            if text is not None:
                cells.append(f"{c + 1}={text}")
        lines.append(f"R{r + 1:02d} | " + (" | ".join(cells) if cells else "(empty)"))
    return "\n".join(lines)


def _format_index_list(items: list[int], *, limit: int) -> str:
    if len(items) <= limit:
        return str(items)
    shown = ", ".join(str(x) for x in items[:limit])
    return f"[{shown}, ... (+{len(items) - limit})]"


def render_row_skeleton(
    xl: PyXL,
    *,
    id_cols: int = 3,
    max_preview_cols: int = 3,
    max_rows: int = 200,
    max_cell_chars: int = 80,
    max_hidden_items: int = 20,
) -> str:
    """Render a bounded row-by-row compact skeleton (leading id columns + preview slice)."""
    validate_positive_int(max_rows, "max_rows")
    validate_positive_int(max_cell_chars, "max_cell_chars")
    validate_positive_int(max_hidden_items, "max_hidden_items")
    mat = xl.matrix_filled
    n_rows, n_cols = mat.shape
    id_cols = min(id_cols, n_cols)
    hidden_rows = sorted(xl.hidden_rows_1b)
    hidden_cols_1b = sorted(c + 1 for c in xl.hidden_cols_0b)

    def _cell(v: Any) -> str:
        if v is None:
            return ""
        if hasattr(v, "isoformat"):
            try:
                text = v.isoformat()
            except Exception:
                text = str(v).strip()
        else:
            text = str(v).strip()
        return text if len(text) <= max_cell_chars else text[:max_cell_chars] + "..."

    header_lines = [
        f"sheet_shape: rows={n_rows}, cols={n_cols}",
        f"hidden_rows: {_format_index_list(hidden_rows, limit=max_hidden_items)}",
        f"hidden_cols: {_format_index_list(hidden_cols_1b, limit=max_hidden_items)}",
        f"format: R<row> | <col1..col{id_cols}> | preview=<next {max_preview_cols} cols>",
        "",
    ]
    body_lines: list[str] = []
    omitted = 0
    for r in range(n_rows):
        row = mat[r]
        ids = [_cell(row[c]) if c < n_cols else "" for c in range(id_cols)]
        preview_cells = [_cell(row[c]) for c in range(id_cols, min(id_cols + max_preview_cols, n_cols))]
        if not any(ids) and not any(preview_cells):
            continue
        if len(body_lines) >= max_rows:
            omitted += 1
            continue
        preview = " | ".join(preview_cells) if any(preview_cells) else ""
        line = f"R{r + 1:02d} | " + " | ".join(ids)
        if preview:
            line += f" | preview={preview}"
        body_lines.append(line)
    if omitted:
        body_lines.append(f"... ({omitted} more non-empty rows omitted)")
    return "\n".join(header_lines + body_lines)


@dataclass
class SheetRepairSpec:
    """Wiring for config-delta repair of one custom sheet extractor."""

    override_schema: type[ConfigOverride]
    apply_override: Callable[[Any, Any], Any]
    try_path: Callable[[bytes, Any], tuple[list[dict[str, Any]], Any]]
    render_config: Callable[[Any], str]
    system_prompt: str
    build_skeleton: Callable[[bytes, Any], str]


@dataclass
class SheetSpec:
    """Extraction contract for one sheet inside a multi-sheet workbook.

    ``parse(ws, acc, ctx)`` writes extracted fields into ``acc``. Keys starting
    with ``"_"`` in ``acc`` are treated as internal scratch state and stripped
    before validating ``output_schema``.
    """

    name: str
    parse: Callable[[Worksheet, dict[str, Any], dict[str, Any]], None]
    required: bool = True
    output_hint: str = ""
    repair_config: Any = None
    build_repair_spec: Callable[[Any, dict[str, Any]], SheetRepairSpec] | None = None
    merge_repaired: Callable[[dict[str, Any], Any], None] | None = None
    repair_instructions: str = ""
    sheet_repair: bool = False

    def __post_init__(self) -> None:
        if not isinstance(self.name, str) or not self.name.strip():
            raise ValueError("SheetSpec.name must not be empty")
        if self.build_repair_spec is not None and self.merge_repaired is None:
            raise ValueError(f"SheetSpec {self.name!r} defines build_repair_spec without merge_repaired")
        if self.sheet_repair and (
            self.repair_config is None or self.build_repair_spec is None or self.merge_repaired is None
        ):
            raise ValueError(
                f"SheetSpec {self.name!r} with sheet_repair=True requires "
                "repair_config, build_repair_spec, and merge_repaired"
            )


@dataclass
class AssemblerConfig:
    """Declarative config for assembling a multi-sheet workbook into a Pydantic model."""

    sheet_specs: list[SheetSpec]
    output_schema: type[BaseModel]
    label: str = "default"
    defaults: dict[str, Any] = field(default_factory=dict)

    def __post_init__(self) -> None:
        if not isinstance(self.label, str) or not self.label.strip():
            raise ValueError("AssemblerConfig.label must not be empty")


class AssemblyResult(BaseModel):
    """Result of assembling a multi-sheet workbook into a Pydantic model."""

    model_config = ConfigDict(extra="forbid")

    model: dict[str, Any]
    via: Literal["python", "llm_repair"] = "python"
    sheet_matches: dict[str, dict[str, Any]] = Field(default_factory=dict)
    skipped_sheets: list[dict[str, str]] = Field(default_factory=list)


def _finalize_assembly(
    acc: dict[str, Any],
    output_schema: type[BaseModel],
    *,
    defaults: Mapping[str, Any] | None,
    via: Literal["python", "llm_repair"],
    sheet_matches: dict[str, dict[str, Any]],
    skipped_sheets: list[dict[str, str]],
) -> AssemblyResult:
    if defaults:
        for key, value in defaults.items():
            if value is not None and (key not in acc or acc[key] is None or acc[key] == ""):
                acc[key] = value
    for key in [k for k in acc if k.startswith("_")]:
        acc.pop(key)
    obj = output_schema.model_validate(acc)
    return AssemblyResult(
        model=obj.model_dump(),
        via=via,
        sheet_matches=sheet_matches,
        skipped_sheets=skipped_sheets,
    )


def _match_all_sheets(
    wb: Workbook,
    sheet_specs: Sequence[SheetSpec],
) -> dict[str, dict[str, Any]]:
    matches: dict[str, dict[str, Any]] = {}
    for spec in sheet_specs:
        m = match_sheet(wb, spec.name)
        matches[spec.name] = {
            "matched": m.actual,
            "prefix": m.prefix,
            "ambiguous": bool(m.ambiguous),
            "required": spec.required,
        }
    return matches


def _parse_sheet_step(
    wb: Workbook,
    spec: SheetSpec,
    acc: dict[str, Any],
    run_ctx: dict[str, Any],
    *,
    allow_repair: bool,
) -> tuple[dict[str, str] | None, ExtractionFailure | None]:
    """Run one SheetSpec step, returning ``(skipped_entry, repairable_failure)``."""
    ws = find_sheet(wb, spec.name)
    if ws is None:
        if not spec.required:
            return {"sheet": spec.name, "reason": "optional sheet not found"}, None
        missing_err = ExtractionFailure(
            f"Missing required sheet: {spec.name!r}; available: {wb.sheetnames}",
            ctx={"required_sheet": spec.name, "sheets": list(wb.sheetnames)},
            repairable=spec.sheet_repair,
        )
        if allow_repair and spec.sheet_repair and spec.build_repair_spec is not None and spec.repair_config is not None:
            return None, missing_err
        raise missing_err
    try:
        spec.parse(ws, acc, run_ctx)
        return None, None
    except ExtractionFailure as exc:
        if not spec.required:
            if allow_repair and not exc.repairable:
                raise
            return {"sheet": spec.name, "reason": exc.reason}, None
        if allow_repair and exc.repairable and spec.build_repair_spec is not None and spec.repair_config is not None:
            return None, exc
        raise
    except Exception as exc:
        if not spec.required:
            return {"sheet": spec.name, "reason": f"{type(exc).__name__}: {exc}"}, None
        raise RuntimeError(f"Sheet {spec.name!r} extractor error: {type(exc).__name__}: {exc}") from exc


def assemble_workbook(
    raw: bytes,
    sheet_specs: Sequence[SheetSpec],
    output_schema: type[BaseModel],
    *,
    ctx: Mapping[str, Any] | None = None,
    defaults: Mapping[str, Any] | None = None,
    on_event: Callable[[str, dict[str, Any]], None] | None = None,
) -> AssemblyResult:
    """Deterministically extract multiple sheets and assemble them into ``output_schema``.

    ``defaults`` fills keys that are missing, ``None``, or empty string in the
    accumulated dict. Keys prefixed with ``"_"`` are stripped before validating
    ``output_schema``.
    """
    try:
        wb = load_workbook(io.BytesIO(raw), data_only=True)
    except Exception as exc:
        raise WorkbookReadError(f"Failed to read workbook: {type(exc).__name__}: {exc}") from exc

    try:
        run_ctx = dict(ctx or {})
        acc: dict[str, Any] = {}
        skipped: list[dict[str, str]] = []
        sheet_matches = _match_all_sheets(wb, sheet_specs)
        if on_event is not None:
            on_event("sheet_match", {"matches": sheet_matches})

        for spec in sheet_specs:
            skipped_entry, _ = _parse_sheet_step(wb, spec, acc, run_ctx, allow_repair=False)
            if skipped_entry is not None:
                skipped.append(skipped_entry)
                if on_event is not None:
                    on_event("sheet_skipped", skipped_entry)

        return _finalize_assembly(
            acc,
            output_schema,
            defaults=defaults,
            via="python",
            sheet_matches=sheet_matches,
            skipped_sheets=skipped,
        )
    finally:
        wb.close()

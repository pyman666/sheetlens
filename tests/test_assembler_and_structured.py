"""Tests for multi-sheet workbook assembly, skeletons, date_columns, and complete_structured."""

from __future__ import annotations

import asyncio
import io
from dataclasses import dataclass
from datetime import datetime

import pytest
from openpyxl import Workbook, load_workbook
from pydantic import BaseModel, Field

from sheetlens import (
    ConfigOverride,
    CustomExcelConfig,
    ExtractionFailure,
    LLMGenerationError,
    PyXL,
    SheetRepairSpec,
    SheetSpec,
    assemble_workbook,
    compact_skeleton,
    date_columns,
    find_sheet,
    match_sheet,
    open_sheet,
    render_row_skeleton,
    try_extract_custom,
    workbook_sheet_overview,
    ws_to_matrix,
)
from sheetlens.llm import (
    ChatResponse,
    assemble_with_repair,
    complete_structured,
    extract_custom_with_plan,
)
from tests.helpers import to_bytes
from tests.llm_fakes import ScriptedChatClient, call, tool_response


class _BudgetModel(BaseModel):
    region: str
    items: list[dict]
    note: str = "default-note"


def _multi_sheet_bytes(*, items_sheet: str = "2_Items", header_row: int = 1) -> bytes:
    wb = Workbook()
    meta = wb.active
    meta.title = "1_Meta(v2)"
    meta.append(["Region"])
    meta.append(["APAC"])

    items = wb.create_sheet(items_sheet)
    for _ in range(header_row - 1):
        items.append(["banner"])
    items.append(["Code", "Qty"])
    items.append(["A1", 10])
    items.append(["A2", 20])
    return to_bytes(wb)


def _parse_meta(ws, acc, ctx):
    rows = list(ws.iter_rows(values_only=True))
    acc["region"] = str(rows[1][0])
    acc["_scratch"] = "internal"


def _parse_items_rows(ws, header_row: int = 1) -> list[dict]:
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < header_row:
        raise ExtractionFailure("empty sheet")
    header = [str(v) if v is not None else "" for v in rows[header_row - 1]]
    if "Code" not in header or "Qty" not in header:
        raise ExtractionFailure(
            f"missing Code/Qty on row {header_row}",
            ctx={"header": header},
        )
    ci, qi = header.index("Code"), header.index("Qty")
    return [{"code": r[ci], "qty": r[qi]} for r in rows[header_row:] if r and r[ci] is not None]


def test_match_sheet_exact_prefix_and_ambiguous():
    wb = Workbook()
    wb.active.title = "1_Meta(v2)"
    wb.create_sheet("2_Data_A")
    wb.create_sheet("2_Data_B")

    assert match_sheet(wb, "1_Meta(v2)").actual == "1_Meta(v2)"
    assert match_sheet(wb, "1_Meta").prefix is True
    assert match_sheet(wb, "1_Meta").actual == "1_Meta(v2)"
    assert match_sheet(wb, "2_Data").ambiguous == ["2_Data_A", "2_Data_B"]
    assert find_sheet(wb, "missing") is None
    with pytest.raises(ExtractionFailure) as exc_info:
        find_sheet(wb, "2_Data")
    assert exc_info.value.repairable is False


def test_assemble_workbook_deterministic_and_optional_skip():
    raw = _multi_sheet_bytes()
    events: list[tuple[str, dict]] = []

    def _parse_items(ws, acc, ctx):
        acc["items"] = _parse_items_rows(ws, header_row=1)

    def _parse_optional(ws, acc, ctx):
        raise ExtractionFailure("broken optional")

    specs = [
        SheetSpec(name="1_Meta", parse=_parse_meta, required=True),
        SheetSpec(name="OptionalMissing", parse=_parse_optional, required=False),
        SheetSpec(name="2_Items", parse=_parse_items, required=True),
    ]
    res = assemble_workbook(
        raw,
        specs,
        _BudgetModel,
        defaults={"note": "fallback-note"},
        on_event=lambda kind, payload: events.append((kind, payload)),
    )
    assert res.via == "python"
    assert res.model == {
        "region": "APAC",
        "items": [{"code": "A1", "qty": 10}, {"code": "A2", "qty": 20}],
        "note": "fallback-note",
    }
    assert res.sheet_matches["1_Meta"]["prefix"] is True
    assert len(res.skipped_sheets) == 1
    assert [k for k, _ in events] == ["sheet_match", "sheet_skipped"]

    # defaults also fill empty strings / None without clobbering explicit values
    def _parse_meta_empty_note(ws, acc, ctx):
        _parse_meta(ws, acc, ctx)
        acc["note"] = ""

    res_empty = assemble_workbook(
        raw,
        [
            SheetSpec(name="1_Meta", parse=_parse_meta_empty_note, required=True),
            SheetSpec(name="2_Items", parse=_parse_items, required=True),
        ],
        _BudgetModel,
        defaults={"note": "filled-empty"},
    )
    assert res_empty.model["note"] == "filled-empty"

    with pytest.raises(ValueError, match="merge_repaired"):
        SheetSpec(name="S", parse=_parse_meta, build_repair_spec=lambda c, ctx: c)  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="sheet_repair"):
        SheetSpec(name="S", parse=_parse_meta, sheet_repair=True)


def test_assemble_with_repair_fixes_drifted_sheet():
    raw = _multi_sheet_bytes(header_row=2)

    @dataclass
    class _ItemCfg:
        header_row: int = 1
        sheet_name: str = "2_Items"

    class _ItemOverride(ConfigOverride):
        header_row: int | None = Field(None, ge=1)

    def _apply(cfg: _ItemCfg, ov: _ItemOverride) -> _ItemCfg:
        return _ItemCfg(header_row=ov.header_row or cfg.header_row, sheet_name=cfg.sheet_name)

    def _try_path(raw_bytes: bytes, cfg: _ItemCfg):
        wb = load_workbook(io.BytesIO(raw_bytes), data_only=True)
        try:
            ws = find_sheet(wb, cfg.sheet_name)
            assert ws is not None
            return _parse_items_rows(ws, header_row=cfg.header_row), None
        finally:
            wb.close()

    def _skeleton(raw_bytes: bytes, cfg: _ItemCfg) -> str:
        wb = load_workbook(io.BytesIO(raw_bytes), data_only=True)
        try:
            ws = find_sheet(wb, cfg.sheet_name)
            assert ws is not None
            return compact_skeleton(ws_to_matrix(ws), header_notes=[f"header_row={cfg.header_row}"])
        finally:
            wb.close()

    specs = [
        SheetSpec(name="1_Meta", parse=_parse_meta, required=True),
        SheetSpec(
            name="2_Items",
            parse=lambda ws, acc, ctx: acc.__setitem__("items", _parse_items_rows(ws, 1)),
            required=True,
            repair_config=_ItemCfg(),
            build_repair_spec=lambda cfg, ctx: SheetRepairSpec(
                override_schema=_ItemOverride,
                apply_override=_apply,
                try_path=_try_path,
                render_config=lambda c: f"header_row={c.header_row}",
                system_prompt="Adjust header_row for 2_Items.",
                build_skeleton=_skeleton,
            ),
            merge_repaired=lambda acc, rep: acc.__setitem__("items", rep.rows),
        ),
    ]
    client = ScriptedChatClient(
        [tool_response(call("apply_config_override", {"reason": "banner on row 1", "header_row": 2}))]
    )
    res = asyncio.run(assemble_with_repair(raw, specs, _BudgetModel, client=client))
    assert res.via == "llm_repair"
    assert res.model["items"] == [{"code": "A1", "qty": 10}, {"code": "A2", "qty": 20}]
    assert len(client.calls) == 1


def test_date_columns_and_row_skeleton():
    wb = Workbook()
    ws = wb.active
    ws.append(["Car", "PN", "日期", datetime(2026, 1, 5), "2026-01-06", "not-date"])
    ws.append(["C1", "P1", "PartA", 1, 2, 3])
    ws.column_dimensions["E"].hidden = True
    xl = PyXL(to_bytes(wb), sheet=1)

    assert date_columns(xl, 1) == [(3, "2026-01-05")]
    skel = render_row_skeleton(xl, id_cols=3, max_preview_cols=2)
    assert "hidden_cols: [5]" in skel
    assert "R02 | C1 | P1 | PartA | preview=1 | 2" in skel

    wb_big = Workbook()
    ws_big = wb_big.active
    for idx in range(1, 12):
        ws_big.append([f"C{idx}", f"P{idx}", f"Part{idx}", idx])
    with PyXL(to_bytes(wb_big), sheet=1) as xl_big:
        capped = render_row_skeleton(xl_big, max_rows=3)
        assert "R03 | C3 | P3 | Part3" in capped
        assert "R04 |" not in capped
        assert "8 more non-empty rows omitted" in capped
        with pytest.raises(ValueError, match="max_rows"):
            render_row_skeleton(xl_big, max_rows=0)
        with pytest.raises(ValueError, match="max_rows"):
            render_row_skeleton(xl_big, max_rows=True)

    # Large hidden row/column lists are truncated to keep skeletons bounded.
    wb_hid = Workbook()
    ws_hid = wb_hid.active
    for idx in range(1, 35):
        ws_hid.append([f"C{idx}", f"P{idx}", f"Part{idx}", idx])
        if idx > 2:
            ws_hid.row_dimensions[idx].hidden = True
    with PyXL(to_bytes(wb_hid), sheet=1) as xl_hid:
        hid_skel = render_row_skeleton(xl_hid, max_hidden_items=5)
        assert "... (+27)" in hid_skel


def test_complete_structured_tool_call_retry_and_fence_fallback():
    class _Plan(BaseModel):
        header_row: int = Field(..., ge=1)
        summary: str

    # 1) Tool call validation failure -> retries and succeeds on turn 2
    client_retry = ScriptedChatClient(
        [
            tool_response(call("output_plan", {"header_row": 0, "summary": "bad"})),
            tool_response(call("output_plan", {"header_row": 3, "summary": "ok"})),
        ]
    )
    plan = asyncio.run(
        complete_structured(
            [{"role": "user", "content": "plan"}],
            _Plan,
            client=client_retry,
            max_attempts=2,
        )
    )
    assert plan == _Plan(header_row=3, summary="ok")
    assert len(client_retry.calls) == 2

    # 2) Streaming prose with code fence suppresses fenced JSON from on_text and parses fallback
    seen: list[str] = []

    class _FenceClient:
        async def complete(self, messages, tools=None, *, on_text=None):
            chunks = ["Anal", "ysis. ", "```json\n", '{"header_row": 2, "summary": "fenced"}\n', "```"]
            if on_text is not None:
                for chunk in chunks:
                    await on_text(chunk)
            return ChatResponse(content="".join(chunks), tool_calls=[])

    plan2 = asyncio.run(
        complete_structured(
            [{"role": "user", "content": "plan"}],
            _Plan,
            client=_FenceClient(),
            on_text=seen.append,
        )
    )
    assert plan2 == _Plan(header_row=2, summary="fenced")
    assert "".join(seen).strip() == "Analysis."

    # 3) Exhausting max_attempts raises LLMGenerationError
    bad_client = ScriptedChatClient([ChatResponse(content="no plan")])
    with pytest.raises(LLMGenerationError):
        asyncio.run(
            complete_structured(
                [{"role": "user", "content": "plan"}],
                _Plan,
                client=bad_client,
                max_attempts=1,
            )
        )


def test_open_sheet_and_workbook_overview():
    raw = _multi_sheet_bytes()
    with open_sheet(raw, "1_Meta") as ws:
        assert ws.title == "1_Meta(v2)"
        assert ws["A2"].value == "APAC"

    with pytest.raises(ExtractionFailure, match="not found"):
        with open_sheet(raw, "DoesNotExist"):
            pass

    overview = workbook_sheet_overview(raw, max_rows=2)
    assert "1_Meta(v2)" in overview
    assert "APAC" in overview
    assert "2_Items" in overview

    wb_many = Workbook()
    wb_many.active.title = "S1"
    for i in range(2, 10):
        wb_many.create_sheet(f"S{i}").append([i])
    capped_overview = workbook_sheet_overview(to_bytes(wb_many), max_sheets=3)
    assert "'S1'" in capped_overview
    assert "'S3'" in capped_overview
    assert "'S4'" not in capped_overview
    assert "... (+6 more sheets)" in capped_overview

    for kwargs in ({"max_sheets": 0}, {"max_rows": 0}, {"max_cell_chars": 0}, {"max_preview_chars": 0}):
        with pytest.raises(ValueError):
            workbook_sheet_overview(raw, **kwargs)


def test_custom_extract_python_first_fallback_and_feedback():
    class _Plan(BaseModel):
        start_row: int = Field(..., ge=1)

    class _Row(BaseModel):
        val: str

    class _Exec:
        def __init__(self, *, fail_python: bool = False) -> None:
            self.fail_python = fail_python
            self.seen_plans: list[_Plan] = []

        def build_skeleton(self, raw: bytes, *, sheet: int | str = 1) -> str:
            return "R01 | A | B"

        def try_python(self, raw: bytes, *, sheet: int | str = 1):
            if self.fail_python:
                raise ExtractionFailure("structure changed")
            return [_Row(val="py")], "parsed deterministically"

        async def execute(self, plan: _Plan, raw: bytes, *, sheet: int | str = 1) -> list[_Row]:
            self.seen_plans.append(plan)
            return [_Row(val=f"llm@{plan.start_row}")]

    # 1) Python-first path (0 LLM calls)
    exec_ok = _Exec(fail_python=False)
    cfg_ok = CustomExcelConfig(
        label="demo",
        plan_schema=_Plan,
        row_schema=_Row,
        plan_prompt="Plan the sheet.",
        executor=exec_ok,
    )
    rows, notice = try_extract_custom(b"", cfg_ok)
    assert rows == [_Row(val="py")] and notice == "parsed deterministically"

    events: list[tuple[str, dict]] = []
    unused_client = ScriptedChatClient([])
    res_py = asyncio.run(
        extract_custom_with_plan(
            b"",
            cfg_ok,
            client=unused_client,
            on_event=lambda kind, payload: events.append((kind, payload)),
        )
    )
    assert res_py.via == "python"
    assert res_py.notice == "parsed deterministically"
    assert events == [("python_notice", {"notice": "parsed deterministically"})]
    assert len(unused_client.calls) == 0

    # 2) Python failure falls back to LLM planning + execute
    exec_fail = _Exec(fail_python=True)
    cfg_fail = CustomExcelConfig(
        label="demo",
        plan_schema=_Plan,
        row_schema=_Row,
        plan_prompt="Plan the sheet.",
        executor=exec_fail,
    )
    fb_events: list[tuple[str, dict]] = []
    client = ScriptedChatClient([tool_response(call("output_plan", {"start_row": 4}))])
    res_llm = asyncio.run(
        extract_custom_with_plan(
            b"",
            cfg_fail,
            client=client,
            context_sections=("Memory rule 1",),
            on_event=lambda kind, payload: fb_events.append((kind, payload)),
        )
    )
    assert res_llm.via == "llm_repair"
    assert res_llm.rows == [_Row(val="llm@4")]
    assert fb_events == [("llm_repair", {"reason": "structure changed"})]
    assert "Memory rule 1" in client.calls[0]["messages"][0]["content"]
    assert "structure changed" in client.calls[0]["messages"][1]["content"]

    # 3) Explicit feedback bypasses try_python and goes straight to LLM planner
    client_fb = ScriptedChatClient([tool_response(call("output_plan", {"start_row": 7}))])
    res_fb = asyncio.run(
        extract_custom_with_plan(
            b"",
            cfg_ok,
            client=client_fb,
            feedback="start from row 7",
        )
    )
    assert res_fb.via == "llm_repair"
    assert res_fb.rows == [_Row(val="llm@7")]
    assert "start from row 7" in client_fb.calls[0]["messages"][1]["content"]

    # 4) numpy array returned by try_python is handled without truth-value ambiguity
    import numpy as np

    class _ArrayExec:
        def __init__(self, arr):
            self._arr = arr

        def build_skeleton(self, raw: bytes, *, sheet: int | str = 1) -> str:
            return ""

        def try_python(self, raw: bytes, *, sheet: int | str = 1):
            return self._arr

        async def execute(self, plan, raw: bytes, *, sheet: int | str = 1):
            return []

    cfg_arr = CustomExcelConfig(
        label="arr",
        plan_schema=_Plan,
        row_schema=_Row,
        plan_prompt="Plan.",
        executor=_ArrayExec(np.array([{"val": "a"}, {"val": "b"}])),
    )
    arr_rows, arr_notice = try_extract_custom(b"", cfg_arr)
    assert arr_rows == [_Row(val="a"), _Row(val="b")] and arr_notice is None

    # Unexpected non-ExtractionFailure errors in try_python are not swallowed into LLM fallback.
    class _BuggyExec:
        def build_skeleton(self, raw: bytes, *, sheet: int | str = 1) -> str:
            return ""

        def try_python(self, raw: bytes, *, sheet: int | str = 1):
            raise KeyError("executor bug")

        async def execute(self, plan, raw: bytes, *, sheet: int | str = 1):
            return []

    cfg_buggy = CustomExcelConfig(
        label="buggy",
        plan_schema=_Plan,
        row_schema=_Row,
        plan_prompt="Plan.",
        executor=_BuggyExec(),
    )
    with pytest.raises(KeyError, match="executor bug"):
        asyncio.run(extract_custom_with_plan(b"", cfg_buggy, client=ScriptedChatClient([])))

    cfg_empty_arr = CustomExcelConfig(
        label="arr-empty",
        plan_schema=_Plan,
        row_schema=_Row,
        plan_prompt="Plan.",
        executor=_ArrayExec(np.array([])),
    )
    with pytest.raises(ExtractionFailure, match="0 rows"):
        try_extract_custom(b"", cfg_empty_arr)

    # Non-empty labels with spaces or slashes are accepted without URL constraints.
    from sheetlens import AssemblerConfig

    assert AssemblerConfig(sheet_specs=[], output_schema=_Row, label="region/v1 report").label == "region/v1 report"
    assert (
        CustomExcelConfig(
            label="region/v1 custom",
            plan_schema=_Plan,
            row_schema=_Row,
            plan_prompt="Plan.",
            executor=exec_ok,
        ).label
        == "region/v1 custom"
    )

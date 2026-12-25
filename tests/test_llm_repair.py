"""Tests for closed-loop config-delta repair using an injected chat client."""

from __future__ import annotations

import asyncio
import json

import pytest
from openpyxl import Workbook

from sheetlens import (
    ExtractionFailure,
    FieldBinding,
    LongConfigOverride,
    NormalizeReport,
    WideConfigOverride,
    WideSpec,
    WorkbookReadError,
    apply_long_override,
    apply_wide_override,
    compile_config,
    extract_long,
    extract_wide,
)
from sheetlens.errors import LLMClientError, LLMRepairError
from sheetlens.llm import (
    DEFAULT_REPAIR_PROMPT,
    ChatResponse,
    ConfigRepairResult,
    RepairPolicy,
    extract_with_repair,
    repair_config,
)
from tests.helpers import long_spec, long_workbook_bytes, to_bytes, wide_spec, wide_workbook_bytes
from tests.llm_fakes import ScriptedChatClient, call, tool_messages, tool_response


def _long_bad_config():
    good = compile_config("monthly-issue", long_spec())
    return apply_long_override(
        good,
        LongConfigOverride(reason="simulate a stale header row", header_row=1),
    )


def test_repair_config_long_feeds_back_failures_until_python_succeeds():
    raw = long_workbook_bytes()
    bad = _long_bad_config()
    with pytest.raises(ExtractionFailure) as failure_info:
        extract_long(raw, bad)
    failure = failure_info.value

    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "try the third row", "header_row": 3},
                )
            ),
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "the banner pushed the header to row 2", "header_row": 2},
                )
            ),
        ]
    )
    result = asyncio.run(
        repair_config(
            raw,
            bad,
            failure,
            client=client,
            max_rounds=3,
            extra_instructions="Prefer the smallest structural change.",
        )
    )

    assert isinstance(result, ConfigRepairResult)
    assert result.override == LongConfigOverride(reason="the banner pushed the header to row 2", header_row=2)
    assert result.config == apply_long_override(bad, result.override)
    assert result.config.header_row == 2
    assert isinstance(result.meta, NormalizeReport)
    assert result.meta.total_rows == 4
    assert result.meta.parsed_rows == 4
    assert result.rows == extract_long(raw, result.config).rows
    assert result.rows[0] == {
        "partNo": "DEMO-P001",
        "date": "2026-01-05",
        "qty": 120,
        "note": "正常出库",
    }

    assert len(client.calls) == 2
    first_messages = client.calls[0]["messages"]
    assert first_messages[0]["role"] == "system"
    system_prompt = first_messages[0]["content"]
    assert "# Current config" in system_prompt
    assert "Prefer the smallest structural change." in system_prompt
    assert "Output field contract is owned by the caller" in system_prompt
    user_prompt = first_messages[1]["content"]
    assert "# Deterministic extraction failed" in user_prompt
    assert failure.reason in user_prompt
    assert "R01" in user_prompt
    assert client.calls[0]["tools"][0]["function"]["name"] == "apply_config_override"

    feedback = tool_messages(client.calls[1])
    assert len(feedback) == 1
    failed = json.loads(feedback[0]["content"])
    assert failed["ok"] is False
    assert failed["error"]
    assert "ctx" in failed
    assert failed["hint"]

    # The loop stops immediately after the second override succeeds.
    assert not tool_messages(client.calls[1])[-1]["content"].startswith('{"ok": true')


def test_repair_config_wide_accepts_json_encoded_id_rename():
    raw = wide_workbook_bytes()
    spec = WideSpec(
        sheet="需求",
        header_row=1,
        var_pattern=r"^20\d{2}-\d{2}-\d{2}$",
        description="Synthetic daily demand matrix with a stale id column name.",
        fields=[
            FieldBinding(key="partNo", column="零件编号", required=True),
            FieldBinding(key="description", column="说明", required=False),
        ],
    )
    bad = compile_config("weekly-demand", spec)
    with pytest.raises(ExtractionFailure) as failure_info:
        extract_wide(raw, bad)

    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {
                        "reason": "id header changed to 零件号",
                        "id_rename": '{"零件编号": "零件号"}',
                    },
                )
            )
        ]
    )
    result = asyncio.run(repair_config(raw, bad, failure_info.value, client=client, max_rounds=2))

    assert result.override == WideConfigOverride(reason="id header changed to 零件号", id_rename={"零件编号": "零件号"})
    assert isinstance(result.config, type(bad))
    assert result.config.id_map == {"零件号": "partNo", "说明": "description"}
    assert result.config.primary_id == "零件号"
    assert result.config == apply_wide_override(bad, result.override)
    assert result.meta == 3
    assert result.rows == extract_wide(raw, result.config).rows
    assert len(result.rows) == 2
    assert result.rows[0]["partNo"] == "DEMO-P001"
    assert result.rows[0]["description"] == "前轴衬套"
    assert result.rows[0]["data"][0] == {"date": "2026-01-05", "qty": 10}


def test_repair_config_wide_accepts_json_encoded_block_and_header_rows():
    wb = Workbook()
    ws = wb.active
    ws.title = "车型需求"
    ws["A1"] = "车型A"
    ws.merge_cells("A1:D1")
    ws.append(["零件号", "说明", "2026-03-01", "2026-03-02"])
    ws.append(["P1", "件A", 10, 20])
    ws.append(["P2", "件B", 5, None])
    raw = to_bytes(wb)

    bad_spec = WideSpec(
        sheet="车型需求",
        header_row=1,
        description="Synthetic vehicle demand matrix with a grouped header.",
        var_pattern=r"^2026-\d{2}-\d{2}$",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="description", column="说明", required=False),
        ],
    )
    bad = compile_config("car-demand", bad_spec)
    failure = ExtractionFailure(
        "Header row 1 is missing configured id columns: ['零件号', '说明']",
        ctx={"missing": ["零件号", "说明"], "actual_columns": ["车型A"]},
    )

    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {
                        "reason": "grouped header adds a row above the ids",
                        "header_row": 2,
                        "header_rows": 2,
                        "block": '{"车型": 1, "date": 2}',
                    },
                )
            )
        ]
    )
    result = asyncio.run(repair_config(raw, bad, failure, client=client, max_rounds=1))

    assert result.override == WideConfigOverride(
        reason="grouped header adds a row above the ids",
        header_row=2,
        header_rows=2,
        block={"车型": 1, "date": 2},
    )
    assert result.config.excel_config.header_config.rows == 2
    assert result.config.excel_config.header_config.row == 2
    assert result.config.excel_config.header_config.block == {"车型": 1, "date": 2}
    assert result.rows == extract_wide(raw, result.config).rows
    assert result.rows[0] == {
        "partNo": "P1",
        "description": "件A",
        "data": [
            {"date": "2026-03-01", "qty": 10},
            {"date": "2026-03-02", "qty": 20},
        ],
    }


def test_extract_with_repair_only_calls_llm_after_deterministic_failure():
    raw = long_workbook_bytes()
    good = compile_config("monthly-issue", long_spec())

    class NeverCalled:
        def __init__(self):
            self.calls = 0

        async def complete(self, messages, tools=None):
            self.calls += 1
            raise AssertionError("deterministic success must not call the model")

    untouched = NeverCalled()
    direct = asyncio.run(extract_with_repair(raw, good, client=untouched))
    assert untouched.calls == 0
    assert direct.via == "python"
    assert direct.override is None
    assert direct.rows == extract_long(raw, good).rows
    assert direct.meta == extract_long(raw, good).meta

    bad = _long_bad_config()
    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "move header to row 2", "header_row": 2},
                )
            )
        ]
    )
    repaired = asyncio.run(extract_with_repair(raw, bad, client=client, max_rounds=1))
    assert repaired.via == "llm_repair"
    assert repaired.override == LongConfigOverride(reason="move header to row 2", header_row=2)
    assert repaired.model_dump(mode="json")["override"]["header_row"] == 2
    assert apply_long_override(bad, repaired.override).header_row == 2
    assert repaired.rows == direct.rows
    assert repaired.meta["date_report"]["parsed_rows"] == 4
    assert len(client.calls) == 1

    # A corrupt workbook is a read error, not a config-drift failure to repair.
    corrupt_client = NeverCalled()
    with pytest.raises(WorkbookReadError):
        asyncio.run(extract_with_repair(b"not an xlsx", bad, client=corrupt_client))
    assert corrupt_client.calls == 0


def test_extract_with_repair_wide_returns_dynamic_column_meta():
    raw = wide_workbook_bytes()
    good = compile_config("weekly-demand", wide_spec())
    bad = apply_wide_override(
        good,
        WideConfigOverride(reason="simulate stale date regex", var_pattern=r"^NEVER$"),
    )

    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "restore the ISO date regex", "var_pattern": r"^20\d{2}-\d{2}-\d{2}$"},
                )
            )
        ]
    )
    result = asyncio.run(extract_with_repair(raw, bad, client=client, max_rounds=1))
    assert result.via == "llm_repair"
    assert result.override == WideConfigOverride(
        reason="restore the ISO date regex", var_pattern=r"^20\d{2}-\d{2}-\d{2}$"
    )
    assert result.model_dump(mode="json")["override"]["var_pattern"] == r"^20\d{2}-\d{2}-\d{2}$"
    assert result.rows == extract_wide(raw, good).rows
    assert result.meta == {"dynamic_columns": 3}


def test_repair_config_rejects_invalid_inputs_and_empty_failures():
    raw = long_workbook_bytes()
    config = compile_config("monthly-issue", long_spec())
    client = ScriptedChatClient()

    with pytest.raises(TypeError, match="ChatClient"):
        asyncio.run(repair_config(raw, config, "bad header", client=object()))
    with pytest.raises(TypeError, match="LongExcelConfig or WideExcelConfig"):
        asyncio.run(repair_config(raw, object(), "bad header", client=client))
    with pytest.raises(TypeError, match="failure must be"):
        asyncio.run(repair_config(raw, config, 123, client=client))
    with pytest.raises(ValueError, match="failure reason"):
        asyncio.run(repair_config(raw, config, "   ", client=client))
    with pytest.raises(ValueError, match="failure reason"):
        asyncio.run(repair_config(raw, config, ExtractionFailure("  ", ctx={"x": 1}), client=client))
    with pytest.raises(ValueError, match="max_rounds"):
        asyncio.run(repair_config(raw, config, "bad header", client=client, max_rounds=0))
    with pytest.raises(ValueError, match="max_tool_calls"):
        asyncio.run(repair_config(raw, config, "bad header", client=client, max_rounds=2, max_tool_calls=0))
    with pytest.raises(ValueError, match="timeout"):
        asyncio.run(repair_config(raw, config, "bad header", client=client, timeout=0))
    assert client.calls == []

    corrupt_client = ScriptedChatClient()
    with pytest.raises(WorkbookReadError, match="repair skeleton"):
        asyncio.run(repair_config(b"not an xlsx", config, "bad header", client=corrupt_client))
    assert corrupt_client.calls == []


def test_repair_config_reports_invalid_blank_and_noop_overrides_as_attempts():
    raw = long_workbook_bytes()
    config = compile_config("monthly-issue", long_spec())
    client = ScriptedChatClient(
        [
            tool_response(call("apply_config_override", {"reason": "bad row", "header_row": 0})),
            tool_response(call("apply_config_override", {"reason": "   ", "header_row": 2})),
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "unexpected field", "header_row": 2, "unknown": 1},
                )
            ),
            tool_response(call("apply_config_override", {"reason": "no change", "header_row": 2})),
        ]
    )
    with pytest.raises(LLMRepairError, match="no validated result after 4 turns") as exc_info:
        asyncio.run(
            repair_config(
                raw,
                config,
                "simulated failure",
                client=client,
                max_rounds=4,
                max_tool_calls=4,
            )
        )
    attempts = exc_info.value.attempts
    assert len(attempts) == 4
    assert [item["tool"] for item in attempts] == ["apply_config_override"] * 4
    assert all(item["ok"] is False for item in attempts)
    assert "header_row" in attempts[0]["error"]
    assert "reason" in attempts[1]["error"]
    assert "Extra inputs" in attempts[2]["error"]
    assert "must change at least one effective field" in attempts[3]["error"]
    assert len(client.calls) == 4


def test_extract_with_repair_skips_model_for_nonrepairable_duplicate_ids():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["零件号", "说明", "2026-01-05"])
    ws.append(["P1", "件A", 1])
    ws.append(["P1", "件A", 2])
    raw = to_bytes(wb)
    config = compile_config("dup-wide", wide_spec())

    with pytest.raises(ExtractionFailure) as exc_info:
        extract_wide(raw, config)
    failure = exc_info.value
    assert failure.repairable is False
    assert "Duplicate id values" in failure.reason
    assert ExtractionFailure("ordinary failure").repairable is True

    client = ScriptedChatClient()
    with pytest.raises(ExtractionFailure) as repaired_exc:
        asyncio.run(extract_with_repair(raw, config, client=client))
    assert repaired_exc.value.repairable is False
    assert "Duplicate id values" in repaired_exc.value.reason
    assert client.calls == []

    with pytest.raises(ExtractionFailure) as direct_exc:
        asyncio.run(repair_config(raw, config, failure, client=client))
    assert direct_exc.value is failure
    assert client.calls == []


def test_repair_config_wraps_client_errors_and_timeouts():
    raw = long_workbook_bytes()
    config = compile_config("monthly-issue", long_spec())

    failing = ScriptedChatClient([RuntimeError("gateway exploded")])
    with pytest.raises(LLMClientError, match="gateway exploded") as exc_info:
        asyncio.run(repair_config(raw, config, "bad header", client=failing))
    assert exc_info.value.attempts == []

    class SlowClient:
        async def complete(self, messages, tools=None):
            await asyncio.sleep(0.2)
            return ChatResponse(content="too late")

    with pytest.raises(LLMRepairError, match="timed out"):
        asyncio.run(repair_config(raw, config, "bad header", client=SlowClient(), timeout=0.01))


def test_repair_policy_controls_prompt_language_and_context():
    raw = long_workbook_bytes()
    bad = _long_bad_config()
    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "move header to row 2", "header_row": 2},
                )
            )
        ]
    )
    policy = RepairPolicy(
        prose_language="en",
        extra_instructions="Always mention hidden rows.",
        render_config=lambda config: "CUSTOM CONFIG",
        build_skeleton=lambda raw, config: "CUSTOM SKELETON",
        context_sections=(
            lambda config, failure: "# Memory\nRemember the template.",
            "# Static Note\nKeep row 2 as header.",
        ),
    )
    result = asyncio.run(repair_config(raw, bad, "simulated failure", client=client, policy=policy))
    assert result.rows == extract_long(raw, result.config).rows

    system_prompt = client.calls[0]["messages"][0]["content"]
    assert "Write user-facing summaries and explanations in English" in system_prompt
    assert "Always mention hidden rows." in system_prompt
    assert "CUSTOM CONFIG" in system_prompt
    assert "# Memory" in system_prompt
    assert "# Static Note" in system_prompt
    user_prompt = client.calls[0]["messages"][1]["content"]
    assert "CUSTOM SKELETON" in user_prompt


def test_repair_policy_validates_fields_and_rejects_unknown_types():
    with pytest.raises(ValueError, match="system_prompt"):
        RepairPolicy(system_prompt="  ")
    with pytest.raises(ValueError, match="prose_language"):
        RepairPolicy(prose_language="")
    with pytest.raises(TypeError, match="extra_instructions"):
        RepairPolicy(extra_instructions=1)  # type: ignore[arg-type]
    with pytest.raises(TypeError, match="render_config"):
        RepairPolicy(render_config=1)  # type: ignore[arg-type]
    with pytest.raises(TypeError, match="context_sections"):
        RepairPolicy(context_sections=(1,))  # type: ignore[arg-type]

    raw = long_workbook_bytes()
    config = compile_config("monthly-issue", long_spec())
    client = ScriptedChatClient()
    with pytest.raises(TypeError, match="policy"):
        asyncio.run(repair_config(raw, config, "bad header", client=client, policy=object()))
    assert client.calls == []


def test_repair_policy_can_mark_failures_non_repairable():
    raw = long_workbook_bytes()
    config = compile_config("monthly-issue", long_spec())
    client = ScriptedChatClient()
    policy = RepairPolicy(is_repairable=lambda failure: False)
    failure = ExtractionFailure("duplicate ids", ctx={"duplicate_id": {}})
    with pytest.raises(ExtractionFailure) as exc_info:
        asyncio.run(repair_config(raw, config, failure, client=client, policy=policy))
    assert exc_info.value is failure
    assert client.calls == []

    with pytest.raises(ExtractionFailure):
        asyncio.run(extract_with_repair(raw, _long_bad_config(), client=client, policy=policy))
    assert client.calls == []


def test_default_repair_prompt_mentions_tool_and_untrusted_cells():
    assert "apply_config_override" in DEFAULT_REPAIR_PROMPT
    assert "untrusted" in DEFAULT_REPAIR_PROMPT.lower()


def test_repair_wide_reuses_workbook_across_rounds(monkeypatch):
    import sheetlens.llm._repair as repair_module

    calls = []
    original_pyxl = repair_module.PyXL

    def counting_pyxl(*args, **kwargs):
        calls.append((args, kwargs))
        return original_pyxl(*args, **kwargs)

    monkeypatch.setattr(repair_module, "PyXL", counting_pyxl)

    raw = wide_workbook_bytes()
    good = compile_config("weekly-demand", wide_spec())
    bad = apply_wide_override(
        good,
        WideConfigOverride(reason="simulate stale date regex", var_pattern=r"^NEVER$"),
    )
    with pytest.raises(ExtractionFailure) as failure_info:
        extract_wide(raw, bad)

    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "still wrong regex", "var_pattern": r"^STILL_WRONG$"},
                )
            ),
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "restore ISO regex", "var_pattern": r"^20\d{2}-\d{2}-\d{2}$"},
                )
            ),
        ]
    )
    result = asyncio.run(repair_config(raw, bad, failure_info.value, client=client, max_rounds=3))
    assert len(result.rows) == 2
    assert len(calls) == 1


def test_long_skeleton_reports_narrow_table_shape_accurately():
    from sheetlens import LongExcelConfig
    from sheetlens.llm._repair import _build_skeleton

    wb = Workbook()
    ws = wb.active
    ws.append(["零件号", "日期", "数量"])
    ws.append(["P1", "2026-01-05", 10])
    cfg = LongExcelConfig(
        column_map={"零件号": "p", "日期": "d", "数量": "q"},
        date_column="日期",
        target_date_format="%Y-%m-%d",
    )
    skeleton = _build_skeleton(to_bytes(wb), cfg)
    assert "shape: rows=2, cols=3 (showing first 2x3)" in skeleton
    assert "R01 | 1=零件号 | 2=日期 | 3=数量" in skeleton


def test_repair_wide_closes_cached_workbook_on_pre_loop_error(monkeypatch):
    import sheetlens.llm._repair as repair_module

    closed: list[bool] = []
    original_pyxl = repair_module.PyXL

    def tracking_pyxl(*args, **kwargs):
        xl = original_pyxl(*args, **kwargs)
        orig_close = xl.wb.close

        def _close():
            closed.append(True)
            return orig_close()

        monkeypatch.setattr(xl.wb, "close", _close)
        return xl

    monkeypatch.setattr(repair_module, "PyXL", tracking_pyxl)
    raw = wide_workbook_bytes()
    bad = compile_config("weekly-demand", wide_spec())
    policy = RepairPolicy(render_config=lambda cfg: 123)  # type: ignore[return-value]
    with pytest.raises(TypeError, match="render_config must return a string"):
        asyncio.run(
            repair_config(
                raw,
                bad,
                "simulated failure",
                client=ScriptedChatClient(),
                policy=policy,
            )
        )
    assert closed == [True]


def test_repair_short_circuits_on_non_repairable_failure_during_replay():
    wb = Workbook()
    ws = wb.active
    ws.title = "需求"
    ws.append(["banner"])
    ws.append(["零件号", "说明", "2026-01-05"])
    ws.append(["P1", "件A", 1])
    ws.append(["P1", "件A", 2])
    raw = to_bytes(wb)

    # Initial config points to row 1 (missing id columns -> repairable),
    # but moving header to row 2 reveals duplicate ids (repairable=False).
    bad = compile_config("dup-after-fix", wide_spec(header_row=1))
    with pytest.raises(ExtractionFailure) as initial_exc:
        extract_wide(raw, bad)
    assert initial_exc.value.repairable is True

    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "banner on row 1", "header_row": 2, "header_rows": 2},
                )
            ),
            tool_response(
                call(
                    "apply_config_override",
                    {"reason": "should never be reached", "header_row": 3, "header_rows": 3},
                )
            ),
        ]
    )
    with pytest.raises(ExtractionFailure, match="Duplicate id values") as fatal_exc:
        asyncio.run(repair_config(raw, bad, initial_exc.value, client=client, max_rounds=3))
    assert fatal_exc.value.repairable is False
    assert len(client.calls) == 1


def test_repair_with_spec_aborts_immediately_on_workbook_read_error():
    from sheetlens import SheetRepairSpec
    from sheetlens.llm import repair_with_spec

    def _boom_try(raw_bytes: bytes, cfg):
        raise WorkbookReadError("corrupt sheet during replay")

    spec = SheetRepairSpec(
        override_schema=LongConfigOverride,
        apply_override=apply_long_override,
        try_path=_boom_try,
        render_config=lambda c: "cfg",
        system_prompt="fix config",
        build_skeleton=lambda r, c: "R01 | A",
    )
    cfg = compile_config("demo", long_spec())
    client = ScriptedChatClient(
        [
            tool_response(call("apply_config_override", {"reason": "try row 3", "header_row": 3})),
            tool_response(call("apply_config_override", {"reason": "never reached", "header_row": 4})),
        ]
    )
    with pytest.raises(WorkbookReadError, match="corrupt sheet during replay"):
        asyncio.run(repair_with_spec(b"", cfg, "initial failure", spec, client=client, max_rounds=3))
    assert len(client.calls) == 1

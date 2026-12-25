"""Tests for natural-language brief to validated spec generation."""

from __future__ import annotations

import asyncio
import json

import pytest
from openpyxl import Workbook
from pydantic import ValidationError

from sheetlens import (
    FieldBinding,
    WorkbookReadError,
    compile_config,
    extract_long,
    extract_wide,
)
from sheetlens.errors import LLMClientError, LLMGenerationError
from sheetlens.llm import ChatResponse, ConfigBrief, generate_spec
from tests.helpers import long_workbook_bytes, to_bytes, wide_workbook_bytes
from tests.llm_fakes import ScriptedChatClient, call, tool_messages, tool_response


def _wide_brief() -> ConfigBrief:
    return ConfigBrief(
        layout="wide",
        description="Synthetic weekly demand matrix.",
        sheet="需求",
        notes="Synthetic demand rows for testing.",
        fields=[
            FieldBinding(key="partNo", column="零件号", label="物料编号", required=True),
            FieldBinding(key="description", column="描述", label="说明", required=False),
        ],
    )


def test_generate_spec_wide_inspects_previews_and_validates_column_overrides():
    raw = wide_workbook_bytes()
    brief = _wide_brief()
    client = ScriptedChatClient(
        [
            tool_response(
                call("find_cells", {"sheet": "需求", "keywords": ["零件号", "描述", "说明"]}),
                call(
                    "read_rows",
                    {"sheet": "需求", "start_row": 1, "row_count": 3},
                ),
            ),
            tool_response(
                call(
                    "try_config",
                    {
                        "sheet": "需求",
                        "header_row": 2,
                        "var_pattern": r"^20\d{2}-\d{2}-\d{2}$",
                        "column_overrides": {"description": "说明"},
                    },
                )
            ),
            tool_response(
                call(
                    "try_config",
                    {
                        "sheet": "需求",
                        "header_row": 1,
                        "var_pattern": r"^20\d{2}-\d{2}-\d{2}$",
                        "column_overrides": {"description": "说明"},
                    },
                )
            ),
        ]
    )
    result = asyncio.run(generate_spec(raw, brief, client=client, label="weekly-demand"))
    assert result.spec.layout == "wide"
    assert result.spec.layout == "wide"
    assert result.spec.sheet == "需求"
    assert result.spec.header_row == 1
    assert result.spec.var_pattern == r"^20\d{2}-\d{2}-\d{2}$"
    assert [(f.key, f.column, f.label, f.required) for f in result.spec.fields] == [
        ("partNo", "零件号", "物料编号", True),
        ("description", "说明", "说明", False),
    ]
    assert result.spec.notes == "Synthetic demand rows for testing."
    assert result.preview.ok
    assert result.preview.total_rows == 2
    assert [item.model_dump() for item in result.adjusted_fields] == [
        {"key": "description", "requested": "描述", "actual": "说明"}
    ]

    dumped = result.model_dump(mode="json")
    assert dumped["spec"]["layout"] == "wide"
    assert dumped["preview"]["ok"] is True
    assert json.dumps(dumped, ensure_ascii=False)

    config = compile_config("weekly-demand", result.spec)
    extracted = extract_wide(raw, config)
    assert [row["partNo"] for row in extracted.rows] == ["DEMO-P001", "DEMO-P002"]
    assert extracted.rows[0]["data"][0] == {"date": "2026-01-05", "qty": 10}

    # The loop stops as soon as try_config succeeds.
    assert len(client.calls) == 3
    assert client.calls[0]["tools"] is not None
    assert {tool["function"]["name"] for tool in client.calls[0]["tools"]} == {
        "find_cells",
        "read_rows",
        "try_config",
    }
    first_prompt = json.loads(client.calls[0]["messages"][1]["content"])
    assert first_prompt["workbook_overview"]["layout"] == "wide"
    assert first_prompt["workbook_overview"]["sheets"][0]["name"] == "需求"
    assert first_prompt["workbook_overview"]["sheets"][0]["hidden_rows"] == 1
    assert first_prompt["brief"]["fields"][1]["column"] == "描述"

    first_tool_messages = tool_messages(client.calls[1])
    assert len(first_tool_messages) == 2
    assert "matches" in first_tool_messages[0]["content"]
    assert "rows" in first_tool_messages[1]["content"]
    assert "DEMO-P001" in first_tool_messages[1]["content"]

    second_tool_messages = tool_messages(client.calls[2])
    assert len(second_tool_messages) == 3
    failed_preview = json.loads(second_tool_messages[2]["content"])
    assert failed_preview["ok"] is False
    assert failed_preview["error"]
    assert failed_preview["preview"]["ok"] is False


def test_generate_spec_prose_language_and_extra_instructions():
    raw = long_workbook_bytes()
    brief = ConfigBrief(
        layout="long",
        description="Monthly issue ledger.",
        sheet="出库明细",
        fields=[
            FieldBinding(key="partNo", column="零件号", required=True),
            FieldBinding(key="date", column="日期", required=True),
            FieldBinding(key="qty", column="数量", required=True),
        ],
    )
    client = ScriptedChatClient(
        [tool_response(call("try_config", {"sheet": "出库明细", "header_row": 2, "date_format": "%Y-%m-%d"}))]
    )
    res = asyncio.run(
        generate_spec(
            raw,
            brief,
            client=client,
            prose_language="zh",
            extra_instructions="优先确认表头行。",
        )
    )
    assert res.preview.ok
    system_prompt = client.calls[0]["messages"][0]["content"]
    assert "中文" in system_prompt
    assert "优先确认表头行。" in system_prompt


def test_generate_spec_long_relaxes_json_encoded_structured_values():
    raw = long_workbook_bytes()
    brief = ConfigBrief(
        layout="long",
        description="Synthetic monthly material issue report.",
        sheet="出库明细",
        date_key="eventDate",
        date_format="%Y/%m/%d",
        fields=[
            FieldBinding(key="partNo", column="物料编号", label="物料编号", required=True),
            FieldBinding(key="eventDate", column="日期", label="日期", required=True),
            FieldBinding(key="qty", column="数量", label="数量", required=True),
        ],
    )
    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "try_config",
                    {
                        "header_row": 2,
                        "date_format": "%Y-%m-%d",
                        "column_overrides": '{"partNo": "零件号"}',
                        "notes": "Validated synthetic long report.",
                    },
                )
            )
        ]
    )
    result = asyncio.run(generate_spec(raw, brief, client=client, label="monthly-issue"))
    assert result.spec.layout == "long"
    assert result.spec.header_row == 2
    assert result.spec.sheet == "出库明细"
    assert result.spec.date_key == "eventDate"
    assert result.spec.date_format == "%Y-%m-%d"
    assert result.spec.notes == "Validated synthetic long report."
    assert [(f.key, f.column) for f in result.spec.fields] == [
        ("partNo", "零件号"),
        ("eventDate", "日期"),
        ("qty", "数量"),
    ]
    assert [item.model_dump() for item in result.adjusted_fields] == [
        {"key": "partNo", "requested": "物料编号", "actual": "零件号"}
    ]
    extracted = extract_long(raw, compile_config("monthly-issue", result.spec))
    assert len(extracted.rows) == 4
    assert extracted.rows[0] == {
        "partNo": "DEMO-P001",
        "eventDate": "2026-01-05",
        "qty": 120,
    }
    assert len(client.calls) == 1


def test_generate_spec_wide_supports_block_and_var_header_rows():
    wb = Workbook()
    ws = wb.active
    ws.title = "车型需求"
    ws["A1"] = "车型A"
    ws.merge_cells("A1:D1")
    ws.append(["零件号", "说明", "2026-03-01", "2026-03-02"])
    ws.append(["P1", "件A", 10, 20])
    ws.append(["P2", "件B", 5, None])
    raw = to_bytes(wb)
    brief = ConfigBrief(
        layout="wide",
        description="Synthetic vehicle demand matrix with a grouped header.",
        sheet="车型需求",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="carModel", column="车型"),
            FieldBinding(key="note", column="说明", required=False),
        ],
    )
    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "try_config",
                    {
                        "header_row": 2,
                        "data_start_row": 3,
                        "block": {"车型": 1, "date": 2},
                        "var_pattern": r"^2026-\d{2}-\d{2}$",
                    },
                )
            )
        ]
    )
    result = asyncio.run(generate_spec(raw, brief, client=client, label="car-demand"))
    assert result.preview.ok
    assert result.spec.header_row == 2
    assert result.spec.data_start_row == 3
    assert result.spec.block == {"车型": 1, "date": 2}
    assert result.adjusted_fields == []
    extracted = extract_wide(raw, compile_config("car-demand", result.spec))
    assert [row["partNo"] for row in extracted.rows] == ["P1", "P2"]
    assert extracted.rows[0] == {
        "partNo": "P1",
        "carModel": "车型A",
        "note": "件A",
        "data": [
            {"date": "2026-03-01", "qty": 10},
            {"date": "2026-03-02", "qty": 20},
        ],
    }


def test_config_brief_validation_and_early_errors():
    with pytest.raises(ValidationError, match="description"):
        ConfigBrief(
            layout="long",
            description="   ",
            fields=[FieldBinding(key="date", column="日期")],
        )
    with pytest.raises(ValidationError, match="date_key"):
        ConfigBrief(
            layout="long",
            description="x",
            date_key="missing",
            fields=[FieldBinding(key="date", column="日期")],
        )
    with pytest.raises(ValidationError, match="date_format"):
        ConfigBrief(
            layout="long",
            description="x",
            date_format="%Q",
            fields=[FieldBinding(key="date", column="日期")],
        )
    with pytest.raises(ValidationError, match="var_name/value_name"):
        ConfigBrief(
            layout="wide",
            description="x",
            fields=[FieldBinding(key="date", column="日期")],
        )
    with pytest.raises(ValidationError, match="primary_id"):
        ConfigBrief(
            layout="wide",
            description="x",
            primary_id="missing",
            fields=[FieldBinding(key="partNo", column="零件号")],
        )
    with pytest.raises(ValidationError, match="sheet"):
        ConfigBrief(
            layout="long",
            description="x",
            sheet=True,
            fields=[FieldBinding(key="date", column="日期")],
        )
    with pytest.raises(ValidationError, match="Extra inputs"):
        ConfigBrief.model_validate(
            {
                "layout": "long",
                "description": "x",
                "fields": [{"key": "date", "column": "日期"}],
                "unexpected": 1,
            }
        )

    valid = ConfigBrief(
        layout="long",
        description="x",
        fields=[FieldBinding(key="date", column="日期")],
    )
    raw = long_workbook_bytes()
    with pytest.raises(TypeError, match="ChatClient"):
        asyncio.run(generate_spec(raw, valid, client=object()))
    with pytest.raises(ValueError, match="label"):
        asyncio.run(generate_spec(raw, valid, client=ScriptedChatClient(), label="bad label!"))
    with pytest.raises(TypeError, match="ConfigBrief or mapping"):
        asyncio.run(generate_spec(raw, ["not", "a", "brief"], client=ScriptedChatClient()))
    no_calls = ScriptedChatClient()
    with pytest.raises(WorkbookReadError, match="inspection"):
        asyncio.run(generate_spec(b"not an xlsx", valid, client=no_calls))
    assert no_calls.calls == []


def test_generate_spec_rejects_undeclared_overrides_and_reports_attempts():
    raw = long_workbook_bytes()
    brief = ConfigBrief(
        layout="long",
        description="Synthetic report.",
        sheet="出库明细",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="date", column="日期"),
            FieldBinding(key="qty", column="数量"),
        ],
    )
    client = ScriptedChatClient(
        [
            tool_response(
                call(
                    "try_config",
                    {
                        "header_row": 2,
                        "column_overrides": {"invented": "备注"},
                    },
                )
            )
        ]
    )
    with pytest.raises(LLMGenerationError, match="validated result") as exc_info:
        asyncio.run(generate_spec(raw, brief, client=client, max_turns=1))
    attempts = exc_info.value.attempts
    assert len(attempts) == 1
    assert attempts[0]["tool"] == "try_config"
    assert attempts[0]["ok"] is False
    assert "undeclared" in attempts[0]["error"]
    assert len(client.calls) == 1


def test_generate_spec_requires_tool_success_and_bounds_tool_calls():
    raw = long_workbook_bytes()
    brief = ConfigBrief(
        layout="long",
        description="Synthetic report.",
        sheet="出库明细",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="date", column="日期"),
            FieldBinding(key="qty", column="数量"),
        ],
    )

    no_tool = ScriptedChatClient([ChatResponse(content="I think it worked.")])
    with pytest.raises(LLMGenerationError, match="without a validated result") as exc_info:
        asyncio.run(generate_spec(raw, brief, client=no_tool, max_turns=2))
    assert exc_info.value.attempts == []
    assert len(no_tool.calls) == 1

    bad_json = ScriptedChatClient([tool_response(call("try_config", "{not-json"))])
    with pytest.raises(LLMGenerationError, match="validated result") as exc_info2:
        asyncio.run(generate_spec(raw, brief, client=bad_json, max_turns=1))
    assert "not valid JSON" in exc_info2.value.attempts[0]["error"]

    too_many = ScriptedChatClient(
        [
            tool_response(
                call("read_rows", {"sheet": "出库明细"}),
                call("read_rows", {"sheet": "出库明细"}),
            )
        ]
    )
    with pytest.raises(LLMGenerationError, match="tool call limit") as exc_info3:
        asyncio.run(generate_spec(raw, brief, client=too_many, max_turns=2, max_tool_calls=1))
    assert len(exc_info3.value.attempts) == 1
    assert exc_info3.value.attempts[0]["tool"] == "read_rows"

    unknown = ScriptedChatClient(
        [
            tool_response(call("delete_everything", {})),
            ChatResponse(content="done"),
        ]
    )
    with pytest.raises(LLMGenerationError, match="without a validated result") as exc_info4:
        asyncio.run(generate_spec(raw, brief, client=unknown, max_turns=2))
    assert "unknown tool" in exc_info4.value.attempts[0]["error"]


def test_generate_spec_wraps_client_errors_and_timeout():
    raw = long_workbook_bytes()
    brief = ConfigBrief(
        layout="long",
        description="Synthetic report.",
        sheet="出库明细",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="date", column="日期"),
            FieldBinding(key="qty", column="数量"),
        ],
    )
    failing = ScriptedChatClient([RuntimeError("provider unavailable")])
    with pytest.raises(LLMClientError, match="provider unavailable") as exc_info:
        asyncio.run(generate_spec(raw, brief, client=failing))
    assert exc_info.value.attempts == []

    class SlowClient:
        async def complete(self, messages, tools=None):
            await asyncio.sleep(0.2)
            return ChatResponse(content="too late")

    with pytest.raises(LLMGenerationError, match="timed out") as exc_info2:
        asyncio.run(generate_spec(raw, brief, client=SlowClient(), timeout=0.01))
    assert exc_info2.value.attempts == []

    with pytest.raises(ValueError, match="timeout"):
        asyncio.run(generate_spec(raw, brief, client=ScriptedChatClient(), timeout=0))

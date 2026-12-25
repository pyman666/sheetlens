"""Tests for the minimal injectable LLM interface and streaming callback."""

from __future__ import annotations

import asyncio
import json

import pytest

from sheetlens import FieldBinding, compile_config
from sheetlens.errors import LLMClientError
from sheetlens.llm import ChatResponse, ConfigBrief, ToolCall, generate_spec, repair_config
from tests.helpers import long_spec, long_workbook_bytes
from tests.llm_fakes import ScriptedChatClient, call, tool_response


def _brief() -> ConfigBrief:
    return ConfigBrief(
        layout="long",
        description="Synthetic report.",
        sheet="出库明细",
        fields=[
            FieldBinding(key="partNo", column="零件号"),
            FieldBinding(key="date", column="日期"),
            FieldBinding(key="qty", column="数量"),
            FieldBinding(key="note", column="备注", required=False),
        ],
    )


def test_tool_call_and_chat_response_normalization():
    call_item = ToolCall(name="  try_config  ", arguments={"header_row": 2})
    assert call_item.name == "try_config"
    assert json.loads(call_item.arguments) == {"header_row": 2}
    assert call_item.id.startswith("call_")
    assert ToolCall(name="x", arguments=None).arguments == "{}"
    assert ToolCall(name="x", arguments="").arguments == "{}"
    assert ToolCall(name="x", arguments=[1, 2]).arguments == "[1, 2]"
    assert ToolCall(name="x", id="  ").id.startswith("call_")
    assert ToolCall(name="x", id="call_1").id == "call_1"
    assert ChatResponse(content=None).content == ""
    assert ChatResponse(content=3).content == "3"


def test_generate_spec_accepts_mapping_response_from_client():
    class MappingClient:
        def __init__(self):
            self.calls = 0

        async def complete(self, messages, tools=None):
            self.calls += 1
            return {
                "content": "",
                "tool_calls": [
                    {
                        "id": "call_1",
                        "name": "try_config",
                        "arguments": json.dumps({"header_row": 2}),
                    }
                ],
            }

    raw = long_workbook_bytes()
    client = MappingClient()
    result = asyncio.run(generate_spec(raw, _brief(), client=client, label="mapping"))
    assert result.preview.ok
    assert result.spec.header_row == 2
    assert client.calls == 1


def test_on_text_callback_is_forwarded_sync_and_async():
    raw = long_workbook_bytes()
    brief = _brief()

    class StreamingClient:
        def __init__(self):
            self.chunks = ["planning ", "header"]
            self.received = None

        async def complete(self, messages, tools=None, *, on_text=None):
            self.received = on_text
            if on_text is not None:
                for chunk in self.chunks:
                    await on_text(chunk)
            return tool_response(call("try_config", {"header_row": 2}))

    seen_sync: list[str] = []
    sync_client = StreamingClient()
    result = asyncio.run(
        generate_spec(
            raw,
            brief,
            client=sync_client,
            label="stream-sync",
            on_text=seen_sync.append,
        )
    )
    assert result.preview.ok
    assert seen_sync == ["planning ", "header"]
    assert callable(sync_client.received)

    seen_async: list[str] = []

    async def collect(text: str) -> None:
        await asyncio.sleep(0)
        seen_async.append(text)

    async_client = StreamingClient()
    result_async = asyncio.run(
        generate_spec(
            raw,
            brief,
            client=async_client,
            label="stream-async",
            on_text=collect,
        )
    )
    assert result_async.preview.ok
    assert seen_async == ["planning ", "header"]

    plain = ScriptedChatClient([tool_response(call("try_config", {"header_row": 2}))])
    plain_result = asyncio.run(generate_spec(raw, brief, client=plain, label="no-stream"))
    assert plain_result.preview.ok
    assert plain.calls[0]["on_text"] is None


def test_invalid_on_text_is_rejected_before_model_calls():
    raw = long_workbook_bytes()
    generate_client = ScriptedChatClient()
    with pytest.raises(TypeError, match="on_text"):
        asyncio.run(generate_spec(raw, _brief(), client=generate_client, on_text="nope"))
    assert generate_client.calls == []

    repair_client = ScriptedChatClient()
    config = compile_config("monthly-issue", long_spec())
    with pytest.raises(TypeError, match="on_text"):
        asyncio.run(
            repair_config(
                raw,
                config,
                "bad header",
                client=repair_client,
                on_text=123,
            )
        )
    assert repair_client.calls == []


def test_complete_must_be_async_and_return_a_valid_response():
    raw = long_workbook_bytes()
    brief = _brief()

    class SyncClient:
        def complete(self, messages, tools=None, *, on_text=None):
            return ChatResponse(content="done")

    with pytest.raises(LLMClientError, match="must be async"):
        asyncio.run(generate_spec(raw, brief, client=SyncClient()))

    class ExtraFieldClient:
        async def complete(self, messages, tools=None, *, on_text=None):
            return {"content": "done", "extra": 1}

    with pytest.raises(LLMClientError, match="invalid response"):
        asyncio.run(generate_spec(raw, brief, client=ExtraFieldClient()))

    class TimeoutClient:
        async def complete(self, messages, tools=None, *, on_text=None):
            raise TimeoutError("provider timed out")

    with pytest.raises(LLMClientError, match="timed out"):
        asyncio.run(generate_spec(raw, brief, client=TimeoutClient()))

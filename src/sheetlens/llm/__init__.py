"""Optional LLM helpers: injectable completion protocol, generation, repair, and assembly.

This package is never imported by the deterministic extraction path. The
library stores no API keys, base URLs, or model catalogs; callers inject a
client implementing :class:`ChatClient`. Provider SDK adaptation stays in the
caller's application.
"""

from __future__ import annotations

from ._assemble import SheetRepairResult, assemble_with_repair, repair_with_spec
from ._custom import extract_custom_with_plan
from ._generation import (
    ConfigBrief,
    FieldAdjustment,
    SpecGenerationResult,
    generate_spec,
)
from ._protocol import ChatClient, ChatResponse, ToolCall
from ._repair import (
    DEFAULT_REPAIR_PROMPT,
    ConfigRepairResult,
    RepairPolicy,
    extract_with_repair,
    repair_config,
)
from ._structured import complete_structured

__all__ = [
    "ChatClient",
    "ChatResponse",
    "ConfigBrief",
    "ConfigRepairResult",
    "DEFAULT_REPAIR_PROMPT",
    "FieldAdjustment",
    "RepairPolicy",
    "SheetRepairResult",
    "SpecGenerationResult",
    "ToolCall",
    "assemble_with_repair",
    "complete_structured",
    "extract_custom_with_plan",
    "extract_with_repair",
    "generate_spec",
    "repair_config",
    "repair_with_spec",
]

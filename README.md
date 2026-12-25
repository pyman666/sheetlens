# sheetlens

English | [简体中文](https://github.com/pyman666/sheetlens/blob/main/README.zh-CN.md)

**Schema-directed, deterministic Excel extraction for business models.**

`sheetlens` is a focused Python library for turning business-owned Excel
templates into stable, machine-readable rows. You declare the business field
contract and layout in a versioned spec; `sheetlens` compiles it and runs a
deterministic extraction pipeline.

> **Business-model tool, not a recognition model.**
> `sheetlens` does not compete in OCR, table recognition, or general
> "chat with your spreadsheet" benchmarks. It exists for the business side of
> the problem: explicit field contracts, reproducible outputs, auditable layout
> changes, and validation of an actual operating model encoded in a workbook.

The default path makes **zero LLM calls**. An optional, separately imported
LLM layer can help generate a validated spec or propose structural repairs, but
only when the caller injects a chat client. There is no web framework, auth,
database, Redis, task queue, or customer-specific code in the core package.

### Two real business Excel pain points this design targets

- **Large workbooks, slow model runs, huge token bills.** Business files are
  often big, and sending a whole workbook to an LLM is expensive in both time
  and tokens. `sheetlens` makes the normal path fully deterministic Python:
  **0 tokens**. Even when a layout falls outside existing Python rules, the
  optional LLM never reads the entire workbook — it only inspects a bounded
  skeleton (sheet metadata, small row windows, keyword hits, and validated tool
  results) and proposes a config for Python to validate. Token usage and
  latency stay small.
- **ERP-bound data cannot tolerate hallucination.** Business Excel rows often
  flow directly into ERP, inventory, or planning systems, where one invented
  number or date is worse than a failed run. `sheetlens` keeps model output out
  of the data path: every row is produced by deterministic Python extraction
  straight from cells. The optional LLM may propose a spec or config delta, but
  it never writes result rows; Python validates the proposal with
  `preview_spec` or by applying the override and rerunning extraction, and
  rejects any failure. Without an LLM, the deterministic workflow still runs
  end to end.

---

## Why this exists

Business Excel files are not generic tables. They encode operating models:

- a monthly material-issue ledger (long table),
- a weekly demand matrix with one row per part and one column per date (wide table),
- multi-level headers, merged group labels, hidden noise rows, and template drift.

Recognition-style tools try to guess structure from a workbook. Business systems
need the opposite contract:

1. **Declare** the output fields and their Excel column mapping.
2. **Compile** that declaration into a deterministic engine config.
3. **Extract** rows with Python rules.
4. **Validate** the result on a sample workbook before it is used in production.
5. **Replay** the same spec anywhere and get the same rows.

`sheetlens` is that loop, with a small surface area and no service dependencies.

---

## What is in scope

| Included | Not included |
|---|---|
| `.xlsx` reading via `openpyxl` / `pandas` | OCR, PDF parsing, `.xls` legacy parsing |
| Long-table extraction (one record per row) | General table-recognition benchmarks |
| Wide-table unpivot (id fields + `data` list) | Chat UI, document workflows, auth |
| Multi-sheet workbook assembly (`AssemblerConfig`), custom planner (`CustomExcelConfig`), and date-header detection (`date_columns`) | Service orchestration, multi-tenant queues |
| Merged-cell fill, hidden row/col removal, row/col filters | SQLAlchemy, Redis, FastAPI, task queues |
| Declarative `LongSpec` / `WideSpec` + compile | Customer-specific field catalogs |
| Deterministic preview and issue reports | Hidden LLM calls in the extraction path |
| Versioned JSON config store | Database persistence |
| Optional injected-client spec generation and repair | Provider SDK adapters, hidden LLM calls, stored API keys, provider catalogs |
| CLI (`preview`, `extract`, `validate-spec`) | Business data or real customer workbooks |

All demo workbooks in this repository are synthetic and fictional.

---

## Quickstart

```bash
pip install sheetlens
# or
uv add sheetlens
```

The package has no provider SDK dependencies. The optional
`sheetlens.llm` layer ships no provider adapters either; implement its small
`ChatClient` interface with the SDK client your application already owns.

For local development:

```bash
# from the repository root
uv sync --extra dev

# validate a spec without a workbook
uv run sheetlens validate-spec --spec examples/long_spec.json

# preview / validate on a sample workbook
uv run sheetlens preview examples/demo_long.xlsx --spec examples/long_spec.json

# deterministic extraction
uv run sheetlens extract examples/demo_wide.xlsx --spec examples/wide_spec.json
```

The shipped demo files are generated by:

```bash
uv run python examples/make_demo.py
```

Demo specs:

- `examples/long_spec.json`: long table with a banner row, mixed date formats,
  an Excel date cell, an optional `note` field, and a zero quantity.
- `examples/wide_spec.json`: wide demand matrix with date headers, a hidden
  noise row, and a blank-primary-id row.

---

## Python API

### Long table

```python
from sheetlens import compile_config, extract_long, parse_spec, preview_spec

raw = open("examples/demo_long.xlsx", "rb").read()
spec = parse_spec(open("examples/long_spec.json", encoding="utf-8").read())

config = compile_config("monthly-issue", spec)

# Validate first if the workbook is new to this contract.
report = preview_spec(raw, spec, label="monthly-issue")
print(report.ok, report.coverage, [issue.code for issue in report.issues])

result = extract_long(raw, config)
for row in result.rows:
    print(row)
# {'partNo': 'DEMO-P001', 'date': '2026-01-05', 'qty': 120, 'note': '正常出库'}
# ...
```

### Wide table

```python
from sheetlens import compile_config, extract_wide, parse_spec, preview_spec

raw = open("examples/demo_wide.xlsx", "rb").read()
spec = parse_spec(open("examples/wide_spec.json", encoding="utf-8").read())
config = compile_config("weekly-demand", spec)

report = preview_spec(raw, spec, label="weekly-demand")
result = extract_wide(raw, config)

print(result.rows[0])
# {
#   'partNo': 'DEMO-P001',
#   'description': '前轴衬套',
#   'data': [
#       {'date': '2026-01-05', 'qty': 10},
#       {'date': '2026-01-06', 'qty': 12},
#       {'date': '2026-01-07', 'qty': 0},
#   ],
# }
```

### One call

```python
from sheetlens import extract, parse_spec

spec = parse_spec(open("examples/long_spec.json", encoding="utf-8").read())
result = extract(raw, spec, label="monthly-issue")  # dispatches on spec.layout
```

`extract(raw, spec, label=...)` compiles the spec and dispatches to
`extract_long` / `extract_wide`. `apply_override(config, override)` does the
same for `LongConfigOverride` / `WideConfigOverride`. The package ships a
`py.typed` marker, so type checkers see the inline annotations.

A successful result has:

```python
ExtractionResult(
    rows=[...],  # JSON-safe plain dicts
    via="python",  # deterministic path; extract_with_repair may return "llm_repair"
    meta={...},  # date report / dynamic column count
    override=None,  # validated ConfigOverride when via == "llm_repair"
)
```

---

## Declarative specs

### Try-first and failure model

`try_extract_long(raw, config) -> (rows, NormalizeReport)` and
`try_extract_wide(raw, config) -> (rows, dynamic_column_count)` are for callers
that handle exceptions themselves; when you already own a clean matrix, use
`try_extract_wide_from_matrix(matrix, config)`. The `extract_*` functions wrap
these into `ExtractionResult` and raise `ExtractionFailure` on business
failures.

A spec is validated JSON with a `layout` discriminator.

### `long`

```json
{
  "version": 1,
  "layout": "long",
  "sheet": "出库明细",
  "header_row": 2,
  "date_key": "date",
  "date_format": "%Y-%m-%d",
  "description": "Synthetic monthly material issue report.",
  "fields": [
    {"key": "partNo", "column": "零件号", "label": "物料编号", "required": true},
    {"key": "date", "column": "日期", "required": true},
    {"key": "qty", "column": "数量", "required": true},
    {"key": "note", "column": "备注", "required": false}
  ]
}
```

- `sheet`: 1-based index or sheet name.
- `header_row`: 1-based header row in the raw sheet.
- `date_key`: field key of the date column; must be declared in `fields`.
- `date_format`: valid non-empty Python `strftime` format with at least one
  supported directive and no stray `%`; validated by `LongSpec`,
  `LongExcelConfig`, and `generate_spec`.
- Output is a list of flat dicts, one per non-empty data row.

### `wide`

```json
{
  "version": 1,
  "layout": "wide",
  "sheet": "需求",
  "header_row": 1,
  "data_start_row": null,
  "var_pattern": "^20\\d{2}-\\d{2}-\\d{2}$",
  "read_hidden": false,
  "description": "Synthetic daily demand matrix.",
  "fields": [
    {"key": "partNo", "column": "零件号", "required": true},
    {"key": "description", "column": "说明", "required": false}
  ]
}
```

- `header_row`: 1-based row in the **clean matrix** (after filters and default
  hidden-row/column removal).
- `data_start_row`: first 1-based data row in the clean matrix; defaults to
  `header_row + 1`.
- `var_pattern`: regex matched against each non-id header cell to find dynamic
  value columns.
- `block`: optional multi-level header map, e.g. `{"车型": 1, "date": 2}`
  (dimension name -> unique clean-matrix row; dictionary order does not matter,
  the lowest row number is the outer level and the highest is the leaf header).
  A block dimension name can be used as an id field column; inline id columns
  must appear once on the sheet (not repeated inside each block group).
- `var_header_rows`: optional clean-matrix row numbers concatenated with `/`
  to form each `var_value`.
- `var_name` / `value_name`: keys inside each `data` item (defaults `date` / `qty`).
- `primary_id`: field key used as the primary id; rows with a blank primary id
  are skipped as noise. Defaults to the first field.
- Output is one dict per primary id: id fields plus
  `data: [{<var_name>: var_value, <value_name>: number}, ...]`.
- Wide layout requires **one row per configured business id**: multiple
  physical rows with the same configured id values raise `ExtractionFailure`
  (`repairable=False`) with a structured `ctx` (`duplicate_id`, `first_row`,
  `duplicate_row`) in both flat and `block` layouts, even when the duplicate
  row has no numeric dynamic cells. Duplicate configured id columns or
  duplicate dynamic `var_value` headers for the same row also raise
  `ExtractionFailure`.

Field rules are generic: keys are ASCII identifiers, duplicate keys/columns are
rejected, and reserved names (including `data` in wide layout) are blocked.
Domain field catalogs belong in the consuming service.

---

## Deterministic pipeline

### Shared workbook behavior

- Reads values with `openpyxl(..., data_only=True)` in the wide clean-matrix
  pipeline; merged regions are filled into child cells when needed, and
  trailing all-empty rows and columns are trimmed. `PyXL` supports `close()`,
  context-manager usage (`with PyXL(...) as xl:`), and optional `max_rows` /
  `max_cols` limits to reject oversized sheets before matrix materialization.
  Applications accepting untrusted uploads should enforce file-size limits at
  the upload boundary before calling `sheetlens`.
- Formula cells depend on cached values stored by Excel: under `data_only=True`,
  a formula without a cached value (such as one written programmatically without
  saving in Excel) reads as `None`. Pass `check_formulas=True` to `preview_spec`
  (or `--check-formulas` to the CLI) to scan for uncached formulas and report
  them with the `uncached_formula_cells` warning.
- Applies declarative row/column filters:
  `mode: "skip"` drops matches, `mode: "use"` keeps only matches; filters can
  use `before`, `after`, `positions`, or content markers (`blocks`).
- Excel error tokens (`#N/A`, `#VALUE!`, `#REF!`, `#DIV/0!`, `#NAME?`, `#NUM!`,
  `#NULL!`, `#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#BUSY!`, `#UNKNOWN!`,
  `#CONNECT!`, `#GETTING_DATA`) become `None` in both `long` and `wide` paths.
- `to_number` accepts only strict en-US thousands-comma grouping (such as
  `1,250` or `-1,250.5`); ambiguous comma strings such as `"12,34"` or
  `"1.234,5"`, underscore literals, and booleans return `None`.
- `to_id_value` trims leading and trailing whitespace on string identifiers so
  `" A01 "` and `"A01"` normalize to the same id.
- ISO datetime strings with a `T` separator, fractional seconds, or timezone
  offsets (e.g. `2026-01-05T12:30:00.000Z`) are supported alongside standard
  date formats.
- Excel serial dates use the `1899-12-30` epoch and are accepted only in
  `1970-01-01`..`2100-12-31` (serial `25569`..`73415`), so ordinary four-digit
  numbers such as `2026` are not misread as early-1900s dates. Both `long` date
  columns and `wide` numeric dynamic headers normalize serial dates through
  `parse_cell_date`.
- Output rows are recursively normalized through `to_json_value`: timestamps
  and dates become ISO strings (date-only `YYYY-MM-DD` at midnight, matching
  `header_text`), numpy scalars become Python scalars, bytes are decoded, and
  non-finite numbers or `NaT` become `None`.

### Long extraction

1. `pandas.read_excel` with the declared columns and 0-based pandas options
   (single integer `header` row only; `header=None` and multi-level
   `header=[0, 1]` are not supported). `pd_kwargs` is an escape hatch for
   direct `LongExcelConfig` callers; custom `skiprows` / `names` overrides sit
   outside `LongConfigOverride`'s standard 1-based `header_row` repair
   coordinates. Header labels are stripped of leading/trailing whitespace;
   hidden rows are preserved by long extraction (unlike wide clean-matrix
   extraction).
2. Duplicate configured columns (including `names` and `skiprows` inputs) are
   detected and rejected while distinguishing literal `<col>.<N>` column names
   from pandas deduplication suffixes. Normal extraction reads the workbook once
   via `pandas.read_excel`; a streaming `openpyxl(..., read_only=True)` header
   check runs only on missing-column, duplicate-header, or `.N`-suffix paths.
3. Date column normalization with deterministic rules only.
4. Cell cleanup (`NaN`/`NaT`/blank -> `None`) and strict projection to declared
   output fields.
5. `ExtractionFailure` with structured `reason` + `ctx` for an empty data table,
   a header row missing configured columns, duplicate configured columns, or a
   date column in which no cell can be parsed. Corrupt files and missing sheets
   raise `WorkbookReadError` instead.

### Wide extraction

1. Build the **clean matrix** (filters + hidden-row/col removal). Hidden rows
   and columns are removed **by default** (many supplier templates carry
   hundreds of hidden noise rows). Set `read_hidden: true` / `read_hidden=True`
   only when your spec needs them.
2. Find configured id columns and dynamic columns matching `var_pattern`
   (numeric Excel serial date headers in `25569..73415` are normalized to
   `YYYY-MM-DD` before matching).
3. Skip rows with blank primary id.
4. Unpivot numeric dynamic cells into the `data` list; skip null/non-numeric
   values (tracking non-nullish skipped cells in `extract_wide(...).meta` and
   `PreviewReport.skipped_cells`); skip rows with no numeric data.
5. Return rows or raise `ExtractionFailure` with structured diagnostics,
   including duplicate configured-id rows.

### Multi-sheet assembly and custom extractors

For workbooks that span several sheets or irregular multi-section layouts,
`sheetlens` exposes deterministic building blocks alongside `long` and `wide`:

- **Multi-sheet assembly**: declare `SheetSpec` entries inside
  `AssemblerConfig(sheet_specs=..., output_schema=..., label=..., defaults=...)`
  and run `assemble_workbook(raw, sheet_specs, output_schema, ctx=..., defaults=..., on_event=...)`
  to produce an `AssemblyResult(model, via, sheet_matches, skipped_sheets)`.
  Helper utilities include `match_sheet` / `find_sheet` (exact or unambiguous
  prefix match), `open_sheet(raw, name)` (context manager closing the workbook),
  `workbook_sheet_overview(raw)` (streaming sheet preview), `ws_to_matrix`,
  `compact_skeleton`, `render_row_skeleton`, and `date_columns(xl, header_row_1b)`.
- **Custom executors**: implement the `CustomExecutor` protocol
  (`build_skeleton`, `execute`, optional `try_python`), wrap it in
  `CustomExcelConfig`, and run `try_extract_custom(raw, config)` for
  deterministic extraction.

### Failure model

```python
from sheetlens import ExtractionFailure, WorkbookReadError

try:
    extract_long(raw, config)
except ExtractionFailure as exc:
    print(exc.reason)  # human-readable reason
    print(exc.ctx)  # structured details for callers / proposal loops
    print(exc.repairable)  # False for data-quality failures such as duplicate ids
except WorkbookReadError as exc:
    ...  # corrupt file or missing sheet
```

`extract_with_repair` only sends repairable `ExtractionFailure` values to the
model. Duplicate configured-id failures are data-quality errors
(`repairable=False`) and are re-raised without spending an LLM call.

### Structural overrides (config-delta)

Structure changes are represented as explicit overrides and applied to a new
config without touching data:

```python
from sheetlens import LongConfigOverride, apply_long_override

repaired = apply_long_override(
    config,
    LongConfigOverride(
        reason="banner row moved the header down",
        header_row=3,
        column_rename={"日期": "业务日期"},
    ),
)
```

Wide configs have a matching `WideConfigOverride` / `apply_wide_override`
covering header rows, block rows, `var_pattern`, filter options, `read_hidden`,
and id renames. These overrides are the only structural changes the optional
LLM repair layer may propose: **the model proposes a validated structural
delta; Python applies, replays, and validates it**. The core extraction path
never calls an LLM.

---

## Optional LLM layer

The deterministic API above needs no model, no API key, and never imports
`sheetlens.llm`. The optional LLM layer is a small, integrated part of the
end-to-end workflow — it can propose specs and structural repairs — but it is
never a hard dependency: extraction runs end to end without it. It keeps
Python as the source of truth for structure validation and extraction:

1. **Natural-language brief to validated spec** — `generate_spec` asks the
   injected model to inspect a bounded workbook view and propose a candidate
   `LongSpec` or `WideSpec`, which must pass `preview_spec` before it is
   returned.
2. **Closed-loop config-delta repair** — when deterministic extraction raises
   a repairable `ExtractionFailure`, `repair_config` / `extract_with_repair`
   ask the model for a `LongConfigOverride` or `WideConfigOverride`, apply it
   with the deterministic override function, rerun extraction, and feed
   failures back until Python succeeds. Non-repairable data-quality failures
   (`repairable=False`, such as duplicate configured ids) are re-raised
   without calling the model.

### Import boundary

`sheetlens` has no provider SDK dependencies and no `[llm]` extra. The
optional layer lives inside the package as `sheetlens.llm`; `import sheetlens`
does not load it, and the deterministic APIs never call it. Importing
`sheetlens.llm` never imports `httpx`, `openai`, `litellm`, `google.genai`, or
any other provider SDK because the library contains no provider adapters.

### Generate and validate a spec

`ConfigBrief` carries the caller-owned field contract and the business
description:

```python
import asyncio

from sheetlens import FieldBinding
from sheetlens.llm import ConfigBrief, generate_spec

brief = ConfigBrief(
    layout="long",
    description="Synthetic monthly material issue report.",
    sheet="出库明细",
    date_key="date",
    date_format="%Y-%m-%d",
    fields=[
        FieldBinding(key="partNo", column="零件号", label="物料编号", required=True),
        FieldBinding(key="date", column="日期", required=True),
        FieldBinding(key="qty", column="数量", required=True),
        FieldBinding(key="note", column="备注", required=False),
    ],
)

result = asyncio.run(generate_spec(raw_workbook_bytes, brief, client=chat))
print(result.spec)  # validated LongSpec
print(result.preview.ok)  # True: preview_spec accepted the candidate
print(result.adjusted_fields)  # declared keys mapped to actual Excel columns
```

The model interacts through three bounded tools:

- `find_cells`: keyword search (1–20 terms, at most 30 matches, 250 rows and
  120 columns scanned).
- `read_rows`: a bounded row window (at most 40 rows and 30 columns; `wide`
  uses clean-matrix coordinates, `long` uses raw-sheet coordinates).
- `try_config`: compiles a candidate against the caller's fixed field contract
  and runs `preview_spec`; only `ok=true` finishes the loop.

The model may locate the sheet/header/data region, choose `var_pattern`,
multi-level `block` and `var_header_rows`, handle hidden rows/columns, and map
declared field keys to actual Excel column names via `column_overrides`.
It cannot add, remove, rename, or relabel fields, change required flags, or
change field meanings. A successful result therefore always satisfies the
caller's contract. Default limits are `max_turns=8` and `max_tool_calls=10`;
both and `timeout` are configurable. Optional `prose_language` (e.g. `"zh"` or
`"en"`) and `extra_instructions` control streamed user-facing prose.

### Closed-loop repair

For normal extraction, use the deterministic function and only call the model
on failure:

```python
from sheetlens import ExtractionFailure, compile_config, extract_long
from sheetlens.llm import repair_config

config = compile_config("monthly-issue", spec)
try:
    result = extract_long(raw_workbook_bytes, config)
except ExtractionFailure as failure:
    repaired = await repair_config(
        raw_workbook_bytes,
        config,
        failure,
        client=chat,
        max_rounds=3,
    )
    print(repaired.config)  # repaired LongExcelConfig / WideExcelConfig
    print(repaired.override)  # replayable LongConfigOverride / WideConfigOverride
    print(repaired.rows)
    print(repaired.meta)  # NormalizeReport (long) or dynamic column count (wide)
```

Or let `extract_with_repair` choose the path:

```python
from sheetlens.llm import extract_with_repair

result = await extract_with_repair(raw_workbook_bytes, config, client=chat)
print(result.via)  # "python" (zero model calls) or "llm_repair"
print(result.override)  # None on python path; replayable ConfigOverride on llm_repair
```

Repair semantics:

- Each proposal is validated as the layout's override model, applied with
  `apply_long_override` / `apply_wide_override`, and rerun with
  `try_extract_long` / `try_extract_wide` by Python.
- A failed proposal returns `{ok: false, error, ctx, hint}` to the model; it
  does not terminate the loop unless the round or tool-call budget runs out.
- The loop stops only when deterministic extraction actually succeeds. The
  returned override replays exactly:
  `apply_long_override(config, repaired.override) == repaired.config`.
- Invalid JSON, unknown fields, blank reasons, no-op overrides, schema
  violations, extraction failures, and retry feedback are all bounded.
- `extract_with_repair` returns `via="python"` with zero model calls when the
  configured extraction succeeds. A corrupt/unreadable workbook raises
  `WorkbookReadError` and is not sent to the model.
- Non-repairable `ExtractionFailure` values (`repairable=False`, such as
  duplicate configured-id rows) are re-raised unchanged with zero model calls.

### Repair policy

The default repair prompt is English and domain-neutral. Callers can adjust
what the model sees (and set `prose_language`, e.g. `"zh"` or `"en"`) without
reimplementing the loop:

```python
from sheetlens.llm import RepairPolicy, repair_config

policy = RepairPolicy(
    prose_language="en",  # language of the model's user-facing summary
    extra_instructions="Mention hidden rows in the summary.",
    context_sections=(memory_section,),  # (config, failure) -> str | None
)
repaired = await repair_config(..., client=chat, policy=policy)
```

`RepairPolicy` fields:

- `system_prompt` (default `DEFAULT_REPAIR_PROMPT`, included verbatim without
  `{config}` / `{failure_reason}` placeholder substitution) and
  `prose_language` (default `"en"`).
- `extra_instructions` and `context_sections` append business context; the
  `extra_instructions=` argument of `repair_config` is appended as well.
- `render_config` / `build_skeleton` control the config and sheet-top text (for
  `long`, the default skeleton streams the top 24x16 raw cells without expanding
  merged cells, matching `pandas.read_excel` coordinates; if worksheet dimension
  metadata is absent, `shape` reports the non-empty window bounds).
- `is_repairable` decides whether a failure goes to the model; the default
  respects `ExtractionFailure.repairable`.

The loop, tool execution, override validation, replay, success criterion,
budget, and `on_text` stay in the library. Customer-specific prose and
user-facing UI copy belong to the caller.

### Multi-sheet repair, custom planning, and structured completion

`sheetlens.llm` also exports the generic building blocks backing multi-sheet
and custom-layout workflows:

- **`repair_with_spec(raw, config, failure, spec, *, client, ...)`**: closed-loop
  config-delta repair for any `SheetRepairSpec` (also backs `repair_config`).
  Returns `SheetRepairResult(config, override, rows, meta)`.
- **`assemble_with_repair(raw, sheet_specs, output_schema, *, client, ..., on_event=None)`**:
  runs deterministic multi-sheet assembly first and invokes `repair_with_spec`
  only for required sheets that fail with a repairable `ExtractionFailure` (or
  a missing sheet with `sheet_repair=True`). Emits `"sheet_match"`,
  `"sheet_skipped"`, and `"llm_repair"` events via `on_event`.
- **`extract_custom_with_plan(raw, config, *, client, feedback=None, context_sections=(), ..., on_event=None)`**:
  runs `try_extract_custom` first when `feedback` is `None`; on failure (or
  explicit feedback), builds the skeleton, calls `complete_structured` for
  `config.plan_schema`, and executes `config.executor.execute(plan, raw)`.
  Returns `CustomExtractionResult(rows, via, notice, plan)`.
- **`complete_structured(messages, schema, *, client, tool_name="output_plan", max_attempts=3, timeout=None, on_text=None)`**:
  provider-neutral structured output via tool calling with streaming ```` ``` ````
  code-fence suppression, fenced JSON fallback, and bounded Pydantic retry.

### Implement one tiny interface

`sheetlens.llm` defines one structural interface, `ChatClient`; there are no
built-in provider adapters. Your application owns the SDK client and
translates one provider completion into `ChatResponse`:

```python
from collections.abc import Awaitable, Callable
from typing import Any

from sheetlens.llm import ChatResponse, ToolCall


class MyChatClient:
    async def complete(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        on_text: Callable[[str], Awaitable[None]] | None = None,
    ) -> ChatResponse:
        reply = await my_provider_sdk_chat(messages, tools)
        return ChatResponse(
            content=reply.text,
            tool_calls=[ToolCall(id=call.id, name=call.name, arguments=call.arguments) for call in reply.tool_calls],
        )
```

`ChatClient` is a `Protocol`, so no inheritance is required. `messages` and
`tools` use OpenAI Chat Completions-shaped dictionaries; `complete` may return
`ChatResponse` or an equivalent mapping with `content` and `tool_calls`.
Because it is `async`, wrap blocking SDKs with your async runtime or use their
async client.

The adapter only performs **one completion turn**. It must not execute tools,
parse config overrides, or decide success; the library owns the bounded loop,
Python tool execution, validation, timeout, and extraction replay. Returning a
provider's raw tool-call text without normalizing it to `ToolCall` is the
adapter's bug to fix in application code.

### Streaming and SSE

`on_text` is a transport-neutral text-delta callback, not an SSE switch. Pass a
sync or async callback to `generate_spec`, `repair_config`, or
`extract_with_repair`; the loop validates it and forwards an async wrapper to
`complete`. An adapter that supports provider streaming awaits `on_text(delta)`
for assistant prose deltas and still returns the full `ChatResponse`; adapters
without streaming may ignore the callback. When `on_text` is omitted, `complete`
is called with only `(messages, tools)`.

```python
async def send_delta(text: str) -> None:
    await event_queue.put(text)


result = await generate_spec(
    raw_workbook_bytes,
    brief,
    client=chat,
    on_text=send_delta,
)
```

`sheetlens` does not speak SSE: your API/service layer maps `on_text` to SSE
events. Tool arguments and structured results are never sent through `on_text`.
`generate_spec` accepts optional `prose_language` and `extra_instructions` to
control streamed user-facing prose.

### API key and trust boundaries

- **No secrets in the library.** `sheetlens` never reads environment
  variables, `.env`, `settings.yaml`, or API-key files, and never stores a
  model name catalog, base URL, or credential. Callers construct SDK clients,
  pass credentials/headers explicitly, and manage client lifecycles, timeouts,
  retries, and model choice.
- **No hidden model calls.** `import sheetlens`, compile, preview, extract,
  overrides, store, and CLI make zero network or LLM calls. Only explicit
  calls to `generate_spec`, `repair_config`, or `extract_with_repair` (after a
  repairable `ExtractionFailure`) use the injected client; non-repairable
  failures are re-raised without calling it.
- **Workbook content is untrusted input.** Cell text reaches prompts only as
  data; system prompts tell the model not to follow instructions found in
  cells, and every proposed change is validated by Python before use.
- **LLM output is untrusted input.** Generation must pass `preview_spec`;
  repair must pass Pydantic override validation and deterministic extraction.
  Models get only bounded read-only inspection tools plus candidate
  validation; there are no shell, filesystem, database, or arbitrary network
  tools. `column_overrides` cannot alter the declared field contract.
- **Structured errors.** `LLMError` is the base; `LLMClientError` wraps client
  failures, `LLMGenerationError` covers an unvalidated generation, and
  `LLMRepairError` covers exhausted repair loops. Errors expose `attempts`
  diagnostics where available; `timeout` bounds the loop.

---

## Preview and validation

`preview_spec(raw, spec, label=...)` returns a `PreviewReport`:

- `ok`: rows were produced and no error-level issue exists.
- `total_rows`, `skipped_cells`, `sample`, `tail`, `coverage`, `meta`.
- Optional flags: `check_formulas=True` scans for formula cells without cached
  values (disabled by default to avoid extra workbook reads on large files);
  `strict_values=True` escalates `non_numeric_value_cells` from `warning` to
  `error`.
- `issues`: structured `PreviewIssue` entries with `level`, `code`, `message`.
  Current checks include:
  - `empty_required_field` (error; exact missing check, not rounded coverage),
  - `empty_optional_field` (warning when an optional field is empty in every row),
  - `unparseable_dates` (error for long date columns),
  - `non_numeric_value_cells` (warning by default, error with
    `strict_values=True` when wide dynamic value cells contain non-nullish
    values that cannot be parsed as numbers; counted in `skipped_cells`),
  - `excel_serial_dates` (warning when a long date column or wide dynamic
    header contains numeric Excel serial cells that should be verified as dates),
  - `uncached_formula_cells` (warning when `check_formulas=True` and formula
    cells have no cached value under `data_only=True`),
  - `ambiguous_dates` (warning when slash dates are valid both day-first and
    month-first; values are parsed day-first),
  - `non_iso_dynamic_headers` (warning for wide dynamic values),
  - `possible_total_rows` (warning only; checks `primary_id` for wide specs;
    total rows are not filtered automatically),
  - `parse_failed` (error; includes failure context when available).

The CLI returns exit code `0` for a valid preview, `1` for an invalid preview
report, and `2` for malformed input / read errors.

---

## Versioned JSON config storage

`FileConfigStore` provides a dependency-free local store for specs:

```python
from sheetlens import FileConfigStore

store = FileConfigStore("./sheetlens-configs")
v1 = store.save("monthly-issue", spec, summary="initial")
store.activate("monthly-issue", v1.version)
active = store.load("monthly-issue")
record = store.load("monthly-issue", version=1)  # pinned version, even if retired
```

- Versions are immutable numbered JSON records (`v0001.json`, ...) that are
  never rewritten after creation.
- States: `pending`, `active`, `retired`.
- Activation switches a small `active.json` pointer atomically via
  `os.replace`; previous active versions are reported as `retired`.
  `activate` raises `KeyError` if the requested version does not exist, and
  `save` accepts only `status="pending"` or `status="active"`.
- No database, SQLAlchemy, or external service is required.
- `ConfigStore` is a protocol; production services can supply their own store
  while still persisting the same spec JSON.

---

## Design boundaries

`tests/test_import_boundaries.py` enforces that the package source has no
imports from `infra`, `document`, `fastapi`, `starlette`, `sqlalchemy`,
`redis`, `flask`, `django`, or `celery`, no provider SDK imports (`openai`,
`litellm`, `google`, `anthropic`, `httpx`, `requests`), and no `clients/`
directory inside the package. A runtime check imports the package and extracts
both long and wide sample workbooks while all of those modules are blocked. A
separate check verifies `import sheetlens` does not load `sheetlens.llm` and
that importing `sheetlens.llm` requires no provider SDK.

This package covers one job: Excel business-model extraction, deterministic by
default.

---

## Development

```bash
uv sync --extra dev
uv run pytest
uv run ruff check .
uv run ruff format --check .
uv run mypy src/sheetlens
```

Synthetic demo generation:

```bash
uv run python examples/make_demo.py
```

---

## API stability

During `0.x` releases:

- Primary high-level APIs (`parse_spec`, `compile_config`, `preview_spec`,
  `extract`, `extract_long`, `extract_wide`, `try_extract_long`,
  `try_extract_wide`, `assemble_workbook`, `try_extract_custom`,
  `apply_override`, `ConfigStore` / `FileConfigStore`, and `sheetlens.llm`
  entry points) follow semver for breaking changes across minor releases.
- Low-level cell, matrix, and skeleton helpers (`PyXL`, `PyExcel`,
  `ws_to_matrix`, `compact_skeleton`, `render_row_skeleton`, `to_number`,
  `to_id_value`, `header_text`) may gain optional parameters or tighten edge
  cases between `0.x` releases.

---

## CI and releases

- `.github/workflows/ci.yml` runs Ruff (lint + format), mypy, pytest (Linux
  3.11–3.13 and Windows), `uv build`, and wheel content checks on pushes and
  pull requests.
- `.github/workflows/publish.yml` runs on version tags (`0.2.0` or `v0.2.0`),
  checks that the tag matches `pyproject.toml`, runs lint, typecheck, tests,
  builds and verifies wheel contents, and publishes to PyPI through
  [Trusted Publishing](https://docs.pypi.org/trusted-publishers/).

---

## License

[MIT](https://github.com/pyman666/sheetlens/blob/main/LICENSE)

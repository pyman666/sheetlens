# sheetlens

English | [简体中文](https://github.com/pyman666/sheetlens/blob/main/README.zh-CN.md)

**Turn messy business Excel templates into clean, ERP-ready JSON rows — pure Python by default (0 tokens, 0 hallucination), with optional LLM config repair when templates drift.**

If your backend ingests `.xlsx` files sent by suppliers, customers, or operations teams (material-issue ledgers, weekly/daily demand matrices, production plans, multi-sheet workbooks) and needs clean records for an ERP, inventory system, or database, `sheetlens` is built for that job.

---

## What it is — and what it is not

- **Not OCR or a table-recognition model.** Your input is already an `.xlsx` file, not a scanned PDF or image. You do not need a vision model guessing cells, and this library does not chase "chat with your spreadsheet" benchmarks.
- **Not another pandas.** `pandas.read_excel` is great when a sheet is already a clean table. Real business workbooks are rarely clean: banner rows above the header, merged group headers, hundreds of hidden noise rows, wide matrices with dozens of date columns, mixed date/number formats, and templates that quietly shift next month when someone inserts a row or renames a column. `sheetlens` sits on top of `openpyxl` and `pandas` to turn that mess into reusable JSON configs, pre-flight validation, and clean row extraction.
- **Not an AI wrapper framework.** The core package ships with zero LLM SDKs, no web framework, no database, and no task queue. Everything runs end to end without an LLM.

---

## Three real business Excel pain points this solves

1. **Workbooks are too big to feed to an LLM.**
   Supply-chain, finance, and planning workbooks routinely have thousands of rows, dozens of columns, hidden rows, and formulas. Dumping an entire workbook into a model context is slow and easily truncated.
2. **ERP-bound data has zero tolerance for hallucination.**
   A typo in a chat summary is harmless; an invented part number, shifted date, or wrong quantity pushed into an ERP or inventory system causes real incidents. In `sheetlens`, **every output row is extracted deterministically from cells by Python**. Even when you enable the optional LLM layer, the model may **only propose config changes — never write or edit data rows**, and Python validates every proposal by re-running extraction.
3. **Calling a model on every file burns tokens for nothing.**
   The same supplier or customer sends the same template every week or month, and 99% of the time the layout has not changed. The default path makes **0 LLM calls and uses 0 tokens**. Only when a new template arrives — or a layout drifts and Python extraction fails — can an optional LLM inspect a **small header skeleton** to generate or repair the config, keeping token usage and latency minimal.

---

## What it extracts

Two common business layouts work out of the box (plus multi-sheet assembly and custom executors):

**1. Long tables (ledgers / line items):** one record per row. Skips banner rows, normalizes mixed date formats (`2026-01-05`, `2026/01/06`, `20260107`, Excel date cells), and cleans blanks and Excel error tokens (`#N/A`, `#REF!`, etc.).

```json
{"partNo": "DEMO-P001", "date": "2026-01-05", "qty": 120, "note": "正常出库"}
```

**2. Wide tables (demand / schedule matrices):** ID columns on the left, dynamic date/period columns across the top. Drops hidden noise rows by default, fills merged headers, skips blank-ID rows, and unpivots numeric cells into structured items:

```json
{
  "partNo": "DEMO-P001",
  "description": "前轴衬套",
  "data": [
    {"date": "2026-01-05", "qty": 10},
    {"date": "2026-01-06", "qty": 12},
    {"date": "2026-01-07", "qty": 0}
  ]
}
```

---

## Install and quickstart

Requires Python 3.11+. Core dependencies: `numpy`, `openpyxl`, `pandas`, `pydantic`.

```bash
pip install sheetlens
# or
uv add sheetlens
```

### Python

Define a small JSON spec (which sheet, which header row, which output fields map to which Excel columns), validate it on a sample workbook, then extract:

```python
from sheetlens import extract, parse_spec, preview_spec

raw = open("examples/demo_long.xlsx", "rb").read()
spec = parse_spec(open("examples/long_spec.json", encoding="utf-8").read())

# 1. Check the spec against a sample workbook first (pure Python, 0 LLM calls)
report = preview_spec(raw, spec, label="monthly-issue")
print(report.ok, report.coverage, [i.code for i in report.issues])

# 2. Extract rows (dispatches to long or wide based on spec.layout)
result = extract(raw, spec, label="monthly-issue")
for row in result.rows:
    print(row)
# {'partNo': 'DEMO-P001', 'date': '2026-01-05', 'qty': 120, 'note': '正常出库'}
```

If you want to compile once and reuse the config object, call `compile_config` with `extract_long` / `extract_wide`:

```python
from sheetlens import compile_config, extract_wide, parse_spec

raw = open("examples/demo_wide.xlsx", "rb").read()
spec = parse_spec(open("examples/wide_spec.json", encoding="utf-8").read())
config = compile_config("weekly-demand", spec)

result = extract_wide(raw, config)
print(result.rows[0])
```

`result` is a Pydantic `ExtractionResult`:

- `rows`: JSON-safe plain `dict` list (use `result.model_dump(mode="json")` for JSON output);
- `via`: `"python"` (default) or `"llm_repair"` (when repaired via `extract_with_repair`);
- `meta`: `date_report` for long tables, or dynamic column count and skipped non-numeric cell count for wide tables;
- `override`: validated `ConfigOverride` when `via == "llm_repair"`, ready to persist and replay.

### CLI

Synthetic demo workbooks and specs ship in `examples/` (regenerate with `uv run python examples/make_demo.py`; no real business data is included):

```bash
# Validate a spec without a workbook
sheetlens validate-spec --spec examples/long_spec.json

# Preview on a sample workbook (exit code: 0 ok, 1 preview errors, 2 read/input error)
sheetlens preview examples/demo_long.xlsx --spec examples/long_spec.json

# Extract JSON (also supports --output out.json and --spec - for stdin)
sheetlens extract examples/demo_wide.xlsx --spec examples/wide_spec.json
```

`preview` also accepts `--check-formulas` (flag formula cells with no cached value) and `--strict-values` (treat non-numeric wide dynamic cells as errors instead of warnings).

---

## Writing specs

A spec is validated JSON with a `layout` field. Field definitions are completely generic — `sheetlens` contains no domain-specific field catalog.

### Long table (`layout: "long"`)

```json
{
  "version": 1,
  "layout": "long",
  "sheet": "出库明细",
  "header_row": 2,
  "date_key": "date",
  "date_format": "%Y-%m-%d",
  "fields": [
    {"key": "partNo", "column": "零件号", "label": "物料编号", "required": true},
    {"key": "date", "column": "日期", "required": true},
    {"key": "qty", "column": "数量", "required": true},
    {"key": "note", "column": "备注", "required": false}
  ]
}
```

- `sheet`: sheet name or 1-based index (default `1`).
- `header_row`: 1-based header row in the raw sheet.
- `date_key` / `date_format`: output key of the date column and target `strftime` format (defaults `"date"` / `"%Y-%m-%d"`). Handles Excel date cells, serial dates in 1970–2100 (so ordinary numbers like `2026` are not misread as dates), ISO timestamps, and common slash/dot/compact/Chinese date strings.
- `fields`: output `key` (ASCII identifier), Excel `column` header, optional `label`, and `required`.

### Wide table (`layout: "wide"`)

```json
{
  "version": 1,
  "layout": "wide",
  "sheet": "需求",
  "header_row": 1,
  "data_start_row": null,
  "var_pattern": "^20\\d{2}-\\d{2}-\\d{2}$",
  "read_hidden": false,
  "fields": [
    {"key": "partNo", "column": "零件号", "required": true},
    {"key": "description", "column": "说明", "required": false}
  ]
}
```

- **Hidden rows and columns are dropped by default** (`read_hidden: false`): supplier templates often carry hundreds of hidden scratch rows. `header_row`, `data_start_row`, and `block` use 1-based coordinates in the cleaned matrix.
- `var_pattern`: regex matching dynamic value column headers (e.g. dates). Numeric Excel serial date headers are normalized to `YYYY-MM-DD` before matching.
- `var_name` / `value_name`: keys inside each `data` entry (defaults `date` / `qty`).
- `primary_id`: field `key` used as the primary ID (defaults to the first field); rows with a blank primary ID are skipped.
- **Multi-level headers:** supports `block` (e.g. `{"车型": 1, "date": 2}`, where the highest row number is the leaf header and group dimensions can be bound as ID fields) and `var_header_rows` (joins multiple header rows with `/` into `var_value`).

### Practical edge cases handled out of the box

- **Formula cells:** values are read with `data_only=True` and rely on Excel's cached values. Programmatically generated formulas with no cached value read as `None`; pass `check_formulas=True` to `preview_spec` to detect them.
- **Duplicate IDs fail fast:** wide extraction requires one row per configured business ID. Duplicate ID rows raise `ExtractionFailure(repairable=False)` as a data-quality error and are never sent to LLM repair.
- **Numbers and Excel errors:** error tokens (`#N/A`, `#VALUE!`, `#REF!`, `#DIV/0!`, `#SPILL!`, etc.) become `None`. Number parsing accepts standard en-US thousands commas (e.g. `1,250.5`) and rejects ambiguous strings (e.g. `"12,34"`) as well as `NaN` / `Inf`.
- **Total / subtotal rows:** `preview_spec` emits a `possible_total_rows` warning without dropping rows behind your back; filter them explicitly with `FilterConfig` / `FilterBlock` when needed.

---

## Pre-flight checks and template drift

### 1. Preview before production (`preview_spec`)

`preview_spec(raw, spec, label=...)` returns a `PreviewReport` with `ok`, `total_rows`, `skipped_cells`, first-5 `sample`, last-2 `tail`, per-field non-empty `coverage`, and structured `issues`:

- **Errors** (set `ok=False`): `empty_required_field`, `unparseable_dates`, `parse_failed`, and `non_numeric_value_cells` when `strict_values=True`.
- **Warnings** (advisory): `empty_optional_field`, `non_numeric_value_cells`, `excel_serial_dates`, `uncached_formula_cells`, `ambiguous_dates` (slash dates valid both day-first and month-first; parsed day-first), `non_iso_dynamic_headers`, `possible_total_rows`.

### 2. Patch layout drift without editing code (`ConfigOverride`)

When a customer inserts a banner row above the header or renames `"日期"` to `"业务日期"`, apply a replayable override instead of rewriting extraction logic:

```python
from sheetlens import LongConfigOverride, apply_override

repaired = apply_override(
    config,
    LongConfigOverride(
        reason="banner row moved header down and date column was renamed",
        header_row=3,
        column_rename={"日期": "业务日期"},
    ),
)
```

Wide tables have a matching `WideConfigOverride` (`header_row`, `header_rows`, `block`, `var_pattern`, `var_header_rows`, `read_hidden`, `id_rename`, and row/column filter adjustments). Blank reasons, no-op overrides, unknown source columns, and colliding renames are rejected.

### 3. Clear failure types

- `WorkbookReadError`: corrupt file, unreadable `.xlsx`, or missing sheet.
- `ExtractionFailure`: workbook is readable, but the current config could not extract valid rows (exposes `reason`, structured `ctx`, and `repairable`). Callers handling exceptions directly can also use `try_extract_long` / `try_extract_wide`.

---

## Optional LLM layer (`sheetlens.llm`)

You do not need an LLM to use `sheetlens`. `import sheetlens` does not load `sheetlens.llm`, and the deterministic path never touches a network or model.

When you want to automate initial spec authoring or recover from template drift, import `sheetlens.llm` explicitly:

- **Zero provider SDK lock-in:** no `openai`, `litellm`, `anthropic`, `google-genai`, or `httpx` dependencies, and no env-var lookups, API keys, or model catalogs inside the library.
- **One tiny adapter:** implement the `ChatClient` protocol (`async def complete(messages, tools=None, *, on_text=None) -> ChatResponse`) using whatever SDK client your application already owns. `sheetlens` owns the bounded loop, tool execution, validation, retry feedback, and timeout.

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
        reply = await my_sdk_chat(messages, tools)
        return ChatResponse(
            content=reply.text,
            tool_calls=[
                ToolCall(id=c.id, name=c.name, arguments=c.arguments)
                for c in reply.tool_calls
            ],
        )
```

### Generate a validated spec from a field list (`generate_spec`)

Your application defines the fixed output fields in `ConfigBrief`. The model uses three bounded tools (`find_cells`, `read_rows`, `try_config`) to inspect a small slice of the sheet and test candidates. It can locate the sheet/header, set `var_pattern` or `block`, and map your keys to actual Excel column names — it **cannot add, remove, rename, or alter your field contract**, and a result is only returned once `preview_spec` passes:

```python
import asyncio
from sheetlens import FieldBinding
from sheetlens.llm import ConfigBrief, generate_spec

brief = ConfigBrief(
    layout="long",
    description="Monthly material issue ledger.",
    sheet="出库明细",
    fields=[
        FieldBinding(key="partNo", column="零件号", required=True),
        FieldBinding(key="date", column="日期", required=True),
        FieldBinding(key="qty", column="数量", required=True),
        FieldBinding(key="note", column="备注", required=False),
    ],
)

gen = asyncio.run(generate_spec(raw, brief, client=MyChatClient()))
print(gen.spec)             # validated LongSpec
print(gen.adjusted_fields)  # declared keys mapped to actual Excel columns
```

### Run pure Python first, repair only on failure (`extract_with_repair`)

```python
from sheetlens.llm import extract_with_repair

result = await extract_with_repair(raw, config, client=MyChatClient())
print(result.via)       # "python" (0 LLM calls) or "llm_repair"
print(result.override)  # replayable ConfigOverride when repaired
```

How it works:
1. Runs deterministic Python extraction first. If it succeeds, returns `via="python"` with **0 LLM calls**.
2. Re-raises `WorkbookReadError` and non-repairable `ExtractionFailure` (e.g. duplicate IDs) immediately without calling the model.
3. On a repairable layout failure, sends only a bounded sheet skeleton and failure context to the model. The model proposes a `LongConfigOverride` / `WideConfigOverride`; Python applies it and re-runs extraction, feeding errors back until extraction succeeds or the round/timeout budget is exhausted (also available directly via `repair_config` / `repair_with_spec`).

### Streaming and policy customization

- **Streaming text:** pass a sync or async `on_text` callback to `generate_spec`, `repair_config`, or `extract_with_repair` to receive assistant prose deltas (which your service layer can forward to SSE or logs). `sheetlens` itself does not implement SSE or HTTP transport.
- **Prompt and language control:** customize output language (`prose_language="en"` / `"zh"`), `extra_instructions`, or `RepairPolicy` (`context_sections`, `render_config`, `build_skeleton`, `is_repairable`) without reimplementing the loop.
- **Trust boundaries:** workbook cells are passed only as untrusted data with prompts instructing the model to ignore instructions inside cells. Models have only bounded read-only inspection and config-validation tools — no shell, filesystem, database, or network access.

---

## Beyond single sheets

### Multi-sheet assembly and custom layouts

For workbooks spanning multiple sheets or irregular multi-section layouts, `sheetlens` exposes deterministic building blocks alongside `long` and `wide`:

- **Multi-sheet assembly:** define `SheetSpec` entries inside `AssemblerConfig` and call `assemble_workbook(...)` to build a validated Pydantic `output_schema` (or use `sheetlens.llm.assemble_with_repair` to repair only required sheets that fail). Helpers include `match_sheet`, `find_sheet`, `open_sheet`, `workbook_sheet_overview`, `ws_to_matrix`, `compact_skeleton`, `render_row_skeleton`, and `date_columns`.
- **Custom executors:** implement the `CustomExecutor` protocol in `CustomExcelConfig` and run `try_extract_custom`; optionally pair with `sheetlens.llm.extract_custom_with_plan` (backed by provider-neutral `complete_structured`) to generate a structured plan executed by Python.
- **Low-level matrix tools:** use `PyXL` (context manager with optional `max_rows` / `max_cols` bounds), `PyExcel`, `ExcelConfig`, `FilterConfig`, and `FilterBlock` directly when you need fine-grained matrix cleanup.

### Local versioned config store

`FileConfigStore` persists specs locally with zero external dependencies:

```python
from sheetlens import FileConfigStore

store = FileConfigStore("./sheetlens-configs")
v1 = store.save("monthly-issue", spec, summary="initial")
store.activate("monthly-issue", v1.version)

active = store.load("monthly-issue")
pinned = store.load("monthly-issue", version=1)
```

Each version is written as an immutable numbered JSON file (`v0001.json`, ...); activation atomically swaps `active.json` via `os.replace`, marking prior active versions `retired` while keeping them readable. Implement the `ConfigStore` protocol to back specs with your own database.

---

## Scope

| Included | Not included |
|---|---|
| `.xlsx` extraction (long, wide unpivot, multi-sheet assembly, custom executors) | OCR, PDF parsing, legacy `.xls` |
| Merged-cell fill, hidden row/col removal, filters, date/number cleanup | General table-recognition benchmarks or chat UI |
| Spec validation, preview reports, replayable overrides, local versioned store | Web frameworks, auth, databases, Redis, task queues |
| Thin `ChatClient` protocol and optional spec generation / closed-loop repair | Bundled LLM SDK adapters or API-key management |
| CLI (`validate-spec`, `preview`, `extract`) | Customer-specific field catalogs or real business data |

---

## Development

```bash
uv sync --extra dev
uv run pytest
uv run ruff check .
uv run ruff format --check .
uv run mypy src/sheetlens
uv build
```

---

## License

[MIT](https://github.com/pyman666/sheetlens/blob/main/LICENSE)

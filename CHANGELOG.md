# Changelog

All notable changes to `sheetlens` are documented in this file.

## 0.2.1

### Added

- `ExtractionResult.override` returns the validated `ConfigOverride` produced by `extract_with_repair` when `via == "llm_repair"`.
- Optional `max_rows` / `max_cols` bounds on `PyXL` to reject oversized sheets before matrix materialization.
- `RepairPolicy.context_sections` accepts plain strings alongside dynamic callables.
- Early repair-wiring invariant validation in `SheetSpec.__post_init__`.

### Fixed

- Wide multi-level `block` headers now resolve the leaf row by highest row number regardless of dictionary key order and reject duplicate block row numbers.
- `repair_with_spec` aborts immediately on `WorkbookReadError` during replay instead of feeding read errors back to the model.
- Consistent whitespace-trimmed Excel error token clearing across `long` and `wide` matrices.
- `PyXL.row_fill_rgb_1b` avoids materializing empty column-B cells on sparse sheets, and worksheet trimming uses public `cell.value` with shape guards.
- Fixed relative `LICENSE` link and install instructions on PyPI README, and added `Changelog` project URL.

## 0.2.0

### Added

- Multi-sheet deterministic assembly (`AssemblerConfig`, `SheetSpec`, `SheetRepairSpec`, `AssemblyResult`, `assemble_workbook`, `match_sheet`, `find_sheet`, `open_sheet`, `workbook_sheet_overview`, `ws_to_matrix`, `compact_skeleton`, `render_row_skeleton`, `date_columns`).
- Custom sheet extraction contract (`CustomExcelConfig`, `CustomExecutor`, `CustomExtractionResult`, `try_extract_custom`).
- High-level dispatch helpers (`extract`, `apply_override`).
- Optional provider-neutral `sheetlens.llm` subpackage (`ChatClient` protocol, `generate_spec`, `repair_config`, `extract_with_repair`, `repair_with_spec`, `assemble_with_repair`, `extract_custom_with_plan`, `complete_structured`) with zero provider SDK dependencies.
- `py.typed` PEP 561 marker and `mypy` type checking in CI.
- CLI `--version`, `--check-formulas`, and `--strict-values` flags.
- `PyXL.close()` and context-manager support, with automatic trimming of trailing empty rows and columns.
- `PreviewReport.skipped_cells` tracking and optional uncached formula detection.

### Fixed

- Strict en-US thousands-comma validation in `to_number` (rejects European decimal-comma strings such as `"12,34"` and `"1.234,5"`, and underscore literals).
- Excel serial date normalization in wide dynamic headers via `parse_cell_date`.
- Consistent nullification of modern Excel error tokens (`#SPILL!`, `#CALC!`, `#FIELD!`, `#BLOCKED!`, `#BUSY!`, `#UNKNOWN!`, `#CONNECT!`, `#GETTING_DATA`) across `long` and `wide` paths.
- Whitespace trimming in `to_id_value` and row-level duplicate id detection in wide layout even when duplicate rows have empty dynamic cells.
- Bounded row/hidden-index rendering in `render_row_skeleton` and sheet cap in `workbook_sheet_overview`.
- Runtime status validation in `FileConfigStore.save` and bounded header resolution for callable `skiprows`.
- Short-circuiting non-repairable `ExtractionFailure` during LLM repair replay.

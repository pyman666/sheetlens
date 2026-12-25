"""sheetlens: schema-directed, deterministic Excel extraction."""

from __future__ import annotations

from .api import apply_override, extract
from .assembler import (
    AssemblerConfig,
    AssemblyResult,
    SheetMatch,
    SheetRepairSpec,
    SheetSpec,
    assemble_workbook,
    compact_skeleton,
    find_sheet,
    match_sheet,
    open_sheet,
    render_row_skeleton,
    workbook_sheet_overview,
    ws_to_matrix,
)
from .cells import clean_cell, header_text, is_nullish, to_id_value, to_json_value, to_number
from .core import ExcelConfig, FilterBlock, FilterConfig, HeaderConfig, PyExcel, PyXL
from .custom import CustomExcelConfig, CustomExecutor, CustomExtractionResult, try_extract_custom
from .dates import NormalizeReport, ParsedCell, date_columns, normalize_column, parse_cell_date
from .errors import (
    ExcelExtractError,
    ExtractionError,
    ExtractionFailure,
    LLMClientError,
    LLMError,
    LLMGenerationError,
    LLMRepairError,
    WorkbookReadError,
)
from .long import (
    LongConfigOverride,
    LongExcelConfig,
    apply_long_override,
    extract_long,
    try_extract_long,
)
from .models import ExtractionResult
from .overrides import ConfigOverride
from .preview import PreviewIssue, PreviewReport, preview_spec
from .spec import (
    FieldBinding,
    LongSpec,
    WideSpec,
    check_label,
    compile_config,
    parse_spec,
    validate_fields,
)
from .store import ConfigRecord, ConfigStore, FileConfigStore
from .wide import (
    WideConfigOverride,
    WideExcelConfig,
    apply_wide_override,
    build_clean_matrix,
    extract_wide,
    try_extract_wide,
    try_extract_wide_from_matrix,
)

__version__ = "0.2.0"

__all__ = [
    "AssemblerConfig",
    "AssemblyResult",
    "ConfigOverride",
    "ConfigRecord",
    "ConfigStore",
    "CustomExcelConfig",
    "CustomExecutor",
    "CustomExtractionResult",
    "ExcelConfig",
    "ExcelExtractError",
    "ExtractionError",
    "ExtractionFailure",
    "ExtractionResult",
    "FieldBinding",
    "FileConfigStore",
    "FilterBlock",
    "FilterConfig",
    "HeaderConfig",
    "LLMClientError",
    "LLMError",
    "LLMGenerationError",
    "LLMRepairError",
    "LongConfigOverride",
    "LongExcelConfig",
    "LongSpec",
    "NormalizeReport",
    "ParsedCell",
    "PreviewIssue",
    "PreviewReport",
    "PyExcel",
    "PyXL",
    "SheetMatch",
    "SheetRepairSpec",
    "SheetSpec",
    "WideConfigOverride",
    "WideExcelConfig",
    "WideSpec",
    "WorkbookReadError",
    "__version__",
    "apply_long_override",
    "apply_override",
    "apply_wide_override",
    "assemble_workbook",
    "build_clean_matrix",
    "check_label",
    "clean_cell",
    "compact_skeleton",
    "compile_config",
    "date_columns",
    "extract",
    "extract_long",
    "extract_wide",
    "find_sheet",
    "header_text",
    "is_nullish",
    "match_sheet",
    "normalize_column",
    "open_sheet",
    "parse_cell_date",
    "parse_spec",
    "preview_spec",
    "render_row_skeleton",
    "to_id_value",
    "to_json_value",
    "to_number",
    "try_extract_custom",
    "try_extract_long",
    "try_extract_wide",
    "try_extract_wide_from_matrix",
    "validate_fields",
    "workbook_sheet_overview",
    "ws_to_matrix",
]

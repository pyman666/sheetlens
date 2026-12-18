"""sheetlens: schema-directed, deterministic Excel extraction."""

from __future__ import annotations

from .cells import clean_cell, header_text, is_nullish, to_id_value, to_number
from .core import ExcelConfig, FilterBlock, FilterConfig, HeaderConfig, PyExcel, PyXL
from .dates import NormalizeReport, normalize_column, parse_cell_date
from .errors import ConfigError, ExcelExtractError, ExtractionError, ExtractionFailure, WorkbookReadError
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
)

__version__ = "0.1.0"

__all__ = [
    "ConfigError",
    "ConfigOverride",
    "ConfigRecord",
    "ConfigStore",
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
    "LongConfigOverride",
    "LongExcelConfig",
    "LongSpec",
    "NormalizeReport",
    "PreviewIssue",
    "PreviewReport",
    "PyExcel",
    "PyXL",
    "WideConfigOverride",
    "WideExcelConfig",
    "WideSpec",
    "WorkbookReadError",
    "__version__",
    "apply_long_override",
    "apply_wide_override",
    "build_clean_matrix",
    "check_label",
    "clean_cell",
    "compile_config",
    "extract_long",
    "extract_wide",
    "header_text",
    "is_nullish",
    "normalize_column",
    "parse_cell_date",
    "parse_spec",
    "preview_spec",
    "to_id_value",
    "to_number",
    "try_extract_long",
    "try_extract_wide",
    "validate_fields",
]

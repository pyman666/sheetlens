"""Versioned declarative specs that compile to deterministic engine configs."""

from __future__ import annotations

import re
from datetime import datetime
from typing import Annotated, Any, Literal

from pydantic import BaseModel, ConfigDict, Field, TypeAdapter, field_validator, model_validator

from .core import ExcelConfig, HeaderConfig
from .long import LongExcelConfig
from .wide import WideExcelConfig

Layout = Literal["long", "wide"]

_KEY_PATTERN = re.compile(r"^[A-Za-z_][A-Za-z0-9_]{0,63}$")
_LABEL_PATTERN = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_.-]{0,63}$")
_RESERVED_KEYS = {
    "data",
    "model_config",
    "model_fields",
    "model_computed_fields",
    "model_extra",
    "model_fields_set",
    "schema",
    "model_json_schema",
    "model_validate",
    "model_dump",
    "model_copy",
    "copy",
    "dict",
    "json",
    "construct",
    "validate",
    "fields",
}
_MAX_FIELDS = 64
_PositiveInt = Annotated[int, Field(strict=True, ge=1)]
_DataStartRow = Annotated[int, Field(strict=True, ge=2)]


def check_label(label: str) -> str:
    """Validate a config label used for diagnostics and generated config names."""
    value = label.strip()
    if not _LABEL_PATTERN.fullmatch(value):
        raise ValueError(
            "label must start with an alphanumeric character, contain only letters, digits, '.', '_' or '-', "
            "and be at most 64 characters"
        )
    return value


class FieldBinding(BaseModel):
    """Maps one output field to one Excel column."""

    model_config = ConfigDict(extra="forbid")

    key: str = Field(..., min_length=1, max_length=64, description="Output JSON field key")
    column: str = Field(..., min_length=1, max_length=128, description="Excel column header")
    label: str | None = Field(None, max_length=64, description="Optional display label")
    required: bool = Field(
        True, strict=True, description="Whether an empty value is a preview error"
    )

    @field_validator("key", "column", "label", mode="before")
    @classmethod
    def strip_text(cls, value: Any) -> Any:
        if isinstance(value, str):
            value = value.strip()
        return value


def validate_fields(
    layout: Layout,
    fields: list[FieldBinding],
    *,
    var_name: str | None = None,
    value_name: str | None = None,
) -> None:
    """Validate field bindings without any domain-specific field catalog."""
    if len(fields) > _MAX_FIELDS:
        raise ValueError(f"At most {_MAX_FIELDS} fields are supported")
    keys = [field.key for field in fields]
    columns = [field.column.casefold() for field in fields]
    if len(keys) != len(set(keys)):
        raise ValueError("Output field keys must be unique")
    if len(columns) != len(set(columns)):
        raise ValueError("Excel column names must be unique")

    for field in fields:
        if not _KEY_PATTERN.fullmatch(field.key):
            raise ValueError(
                f"Field key {field.key!r} must start with a letter or underscore and contain only ASCII "
                "letters, digits, and underscores (max 64 chars)"
            )
        if field.key in _RESERVED_KEYS:
            raise ValueError(f"Field key {field.key!r} is reserved")
        if layout == "wide" and field.key == "data":
            raise ValueError("Field key 'data' is reserved in wide layout")
        if layout == "wide" and field.key in {var_name, value_name}:
            # Nested data keys do not collide structurally, but reject them to keep
            # the output model unambiguous for downstream business contracts.
            raise ValueError(f"Wide id field key {field.key!r} must differ from var_name/value_name")


class _SpecBase(BaseModel):
    model_config = ConfigDict(extra="forbid")

    version: Literal[1] = 1
    sheet: Annotated[int, Field(strict=True)] | str = Field(
        1, description="Sheet name or 1-based sheet index"
    )
    fields: list[FieldBinding] = Field(..., min_length=1, max_length=_MAX_FIELDS)
    description: str = Field("", max_length=1000, description="Business meaning of the report")
    notes: str = Field("", max_length=1000, description="Optional notes for config repair")

    @model_validator(mode="after")
    def validate_common(self):
        if isinstance(self.sheet, bool):
            raise ValueError("sheet must be a 1-based positive integer or a non-empty sheet name")
        if isinstance(self.sheet, int) and self.sheet < 1:
            raise ValueError("sheet index must be a 1-based positive integer")
        if isinstance(self.sheet, str) and not self.sheet.strip():
            raise ValueError("sheet name must not be empty")
        validate_fields(
            self.layout,  # type: ignore[attr-defined]
            self.fields,
            var_name=getattr(self, "var_name", None),
            value_name=getattr(self, "value_name", None),
        )
        return self


class LongSpec(_SpecBase):
    """Declarative spec for a long table (one record per row)."""

    layout: Literal["long"] = "long"
    header_row: _PositiveInt = Field(1, description="1-based header row in the raw sheet")
    date_key: str = Field("date", description="Field key of the date column")
    date_format: str = Field("%Y-%m-%d", min_length=2, max_length=32)

    @model_validator(mode="after")
    def validate_long(self):
        if self.date_key not in {field.key for field in self.fields}:
            raise ValueError(f"date_key={self.date_key!r} must match one of the declared field keys")
        directives = re.findall(r"%([A-Za-z%])", self.date_format)
        allowed = set("aAbBcdHIjmMpSUwWxXyYZfzGVu%")
        if not directives or any(directive not in allowed for directive in directives):
            raise ValueError("date_format must be a valid strftime format")
        try:
            datetime.now().strftime(self.date_format)
        except (ValueError, TypeError) as exc:
            raise ValueError(f"Invalid date_format: {exc}") from exc
        return self


class WideSpec(_SpecBase):
    """Declarative spec for a wide table (id row + dynamic date columns)."""

    layout: Literal["wide"] = "wide"
    header_row: _PositiveInt = Field(1, description="1-based header row in the clean matrix")
    data_start_row: _DataStartRow | None = Field(
        None, description="1-based first data row in the clean matrix"
    )
    var_pattern: str = Field(..., min_length=1, max_length=256)
    var_name: str = Field("date", min_length=1, max_length=64)
    value_name: str = Field("qty", min_length=1, max_length=64)
    read_hidden: bool = Field(False, strict=True)
    primary_id: str | None = Field(None, description="Field key used as primary id; defaults to first field")
    block: dict[str, _PositiveInt] | None = Field(
        None, description="Multi-level header: dimension name -> 1-based clean-matrix row"
    )
    var_header_rows: list[_PositiveInt] | None = Field(
        None, description="1-based clean-matrix rows concatenated to form var_value"
    )

    @model_validator(mode="after")
    def validate_wide(self):
        if not self.var_pattern.strip():
            raise ValueError("var_pattern must not be blank")
        if not self.var_name.strip() or not self.value_name.strip():
            raise ValueError("var_name and value_name must not be blank")
        if self.var_name == self.value_name:
            raise ValueError("var_name and value_name must differ")
        if self.data_start_row is not None and self.data_start_row <= self.header_row:
            raise ValueError("data_start_row must be greater than header_row")
        try:
            re.compile(self.var_pattern)
        except re.error as exc:
            raise ValueError(f"var_pattern is not a valid regex: {exc}") from exc
        keys = {field.key for field in self.fields}
        if self.primary_id is not None and self.primary_id not in keys:
            raise ValueError(f"primary_id={self.primary_id!r} must match one of the declared field keys")
        data_start = self.data_start_row or self.header_row + 1
        if self.block:
            for name, row in self.block.items():
                if not name.strip():
                    raise ValueError("block dimension names must not be empty")
                if not 1 <= row < data_start:
                    raise ValueError(
                        f"block row for {name!r} must be inside the header region 1..{data_start - 1}"
                    )
            primary_key = self.primary_id or self.fields[0].key
            primary_column = {field.key: field.column for field in self.fields}[primary_key]
            if primary_column in self.block:
                raise ValueError(
                    f"primary_id column {primary_column!r} cannot come from a block dimension"
                )
        if self.var_header_rows is not None:
            if not self.var_header_rows:
                raise ValueError("var_header_rows must be None or a non-empty list")
            for row in self.var_header_rows:
                if not 1 <= row < data_start:
                    raise ValueError(
                        f"var_header_rows entries must be within 1..{data_start - 1}, got {row}"
                    )
        return self


ConfigSpec = Annotated[LongSpec | WideSpec, Field(discriminator="layout")]
_SPEC_ADAPTER = TypeAdapter(ConfigSpec)


def parse_spec(value: str | dict | BaseModel) -> LongSpec | WideSpec:
    """Parse and validate a spec from JSON text, a dict, or a Pydantic model."""
    if isinstance(value, BaseModel):
        value = value.model_dump()
    if isinstance(value, str):
        return _SPEC_ADAPTER.validate_json(value)
    return _SPEC_ADAPTER.validate_python(value)


def compile_config(label: str, spec: LongSpec | WideSpec) -> LongExcelConfig | WideExcelConfig:
    """Compile a validated declarative spec into an engine config."""
    label = check_label(label)
    fields = {field.key: field.column for field in spec.fields}
    notes = spec.notes.strip()
    mapping_text = ", ".join(f"{key} <- {column}" for key, column in fields.items())
    description = spec.description.strip() or f"sheetlens config {label}: {mapping_text}"
    repair_prompt = (
        "The caller supplied this field contract; output field names and meanings must not change. "
        f"Report description: {description}. Field mapping: {mapping_text}. Notes: {notes or 'none'}"
    )

    if isinstance(spec, LongSpec):
        column_map = {binding.column: binding.key for binding in spec.fields}
        date_column = fields[spec.date_key]
        sheet_name = spec.sheet - 1 if isinstance(spec.sheet, int) else spec.sheet
        return LongExcelConfig(
            label=label,
            column_map=column_map,
            date_column=date_column,
            target_date_format=spec.date_format,
            repair_prompt=repair_prompt,
            pd_kwargs={"sheet_name": sheet_name, "header": spec.header_row - 1},
        )

    id_map = {binding.column: binding.key for binding in spec.fields}
    primary_key = spec.primary_id or spec.fields[0].key
    primary_column = fields[primary_key]
    data_start = spec.data_start_row or spec.header_row + 1
    header_config_kwargs: dict[str, Any] = {
        "rows": data_start - 1,
        "row": spec.header_row,
    }
    if spec.block is not None:
        header_config_kwargs["block"] = spec.block
    return WideExcelConfig(
        label=label,
        id_map=id_map,
        excel_config=ExcelConfig(header_config=HeaderConfig(**header_config_kwargs)),
        var_pattern=spec.var_pattern,
        var_name=spec.var_name,
        value_name=spec.value_name,
        var_header_rows=spec.var_header_rows,
        primary_id=primary_column,
        description=description,
        repair_prompt=repair_prompt,
        sheet=spec.sheet,
        read_hidden=spec.read_hidden,
    )

"""High-level entry points that dispatch on the spec or config layout."""

from __future__ import annotations

from .long import LongExcelConfig, apply_long_override, extract_long
from .models import ExtractionResult
from .overrides import ConfigOverride
from .spec import LongSpec, WideSpec, compile_config
from .wide import WideExcelConfig, apply_wide_override, extract_wide


def extract(raw: bytes, spec: LongSpec | WideSpec, *, label: str = "extract") -> ExtractionResult:
    """Compile a declarative spec and run deterministic extraction.

    Convenience wrapper around :func:`compile_config` plus
    :func:`extract_long` / :func:`extract_wide`. Use the explicit functions
    when you also need the compiled config or layout-specific metadata.
    """
    config = compile_config(label, spec)
    if isinstance(config, WideExcelConfig):
        return extract_wide(raw, config)
    return extract_long(raw, config)


def apply_override(
    config: LongExcelConfig | WideExcelConfig,
    override: ConfigOverride,
) -> LongExcelConfig | WideExcelConfig:
    """Apply a layout-specific structural override and return a new config.

    Dispatches to :func:`apply_long_override` / :func:`apply_wide_override`;
    the input config is never mutated.
    """
    if isinstance(config, LongExcelConfig):
        return apply_long_override(config, override)
    if isinstance(config, WideExcelConfig):
        return apply_wide_override(config, override)
    raise TypeError(f"config must be LongExcelConfig or WideExcelConfig, got {type(config).__name__}")

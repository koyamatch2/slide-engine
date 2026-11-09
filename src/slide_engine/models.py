"""Data contract layer defining Pydantic V2 schemas and strict boundary validation.

Enforces text truncation limits, resource ceilings, and dynamically discovers
template schemas and specifications from plugin render modules.
"""

from __future__ import annotations

import glob
import importlib
import os
import re
import types
from collections.abc import Sequence
from dataclasses import dataclass
from typing import Annotated, Any, Final, Literal, Union, get_args, get_origin

from pydantic import BaseModel, ConfigDict, Field, StringConstraints, model_validator

# Maximum limits to prevent denial of service and memory exhaustion
MAX_SLIDES_PER_DECK = 100
MAX_SHORT_TEXT_LEN = 1000
MAX_SAFE_TEXT_LEN = 1000
LONG_TEXT_PASSTHROUGH_LEN: Final[int] = 300

# String type constraints
ShortText = Annotated[str, StringConstraints(strip_whitespace=True, max_length=MAX_SHORT_TEXT_LEN)]
SafeText = Annotated[str, StringConstraints(strip_whitespace=True, max_length=MAX_SAFE_TEXT_LEN)]
ThemeName = Annotated[
    str,
    StringConstraints(
        strip_whitespace=True,
        min_length=1,
        max_length=MAX_SHORT_TEXT_LEN,
        pattern=r"^[a-zA-Z0-9_-]+$",
    ),
]


class BasePayload(BaseModel):
    """Base model enforcing strict configuration for all template payloads."""

    model_config = ConfigDict(
        extra="forbid",
        frozen=True,
        validate_assignment=True,
        allow_inf_nan=False,
    )


# ----------------------------------------------------------------------
# Field Metadata & Extraction Helpers
# ----------------------------------------------------------------------


@dataclass(frozen=True)
class FieldMeta:
    """Field metadata resolved from Pydantic models for build-time calculations."""

    field_path: str
    description: str = ""
    quota: tuple[int, int] | None = None
    ratio_quota: float | None = None
    rule_group: str | None = None

    def format_description(self, **kwargs: Any) -> str:
        """Format description substituting dynamic placeholders safely."""
        if not self.description:
            return ""

        class _SafeDict(dict[str, Any]):
            def __missing__(self, key: str) -> str:
                return f"{{{key}}}"

        try:
            return self.description.format_map(_SafeDict(**kwargs))
        except Exception:
            return self.description


def unwrap_model_type(annotation: Any) -> type[BasePayload] | None:
    """Extract a BasePayload subclass from an annotation if present."""
    if annotation is None:
        return None
    if isinstance(annotation, type) and issubclass(annotation, BasePayload):
        return annotation

    origin = get_origin(annotation)
    args = get_args(annotation)

    # Handle Annotated[T, ...]
    if origin is Annotated and args:
        return unwrap_model_type(args[0])

    # Handle Union[T, None] or types.UnionType (T | None)
    if origin in (Union, types.UnionType):
        for arg in args:
            if arg is not type(None):
                unwrapped = unwrap_model_type(arg)
                if unwrapped is not None:
                    return unwrapped

    # Handle list[T], Sequence[T], tuple[T, ...], set[T], etc.
    if origin in (list, Sequence, tuple, set) and args:
        return unwrap_model_type(args[0])

    return None


def _parse_field_extras(
    raw_extra: Any,
) -> tuple[tuple[int, int] | None, float | None, str | None]:
    """Parse quota, ratio_quota, and rule_group from field's json_schema_extra."""
    if not isinstance(raw_extra, dict):
        return None, None, None

    quota: tuple[int, int] | None = None
    raw_quota = raw_extra.get("quota")
    if isinstance(raw_quota, (tuple, list)) and len(raw_quota) == 2:
        try:
            quota = (int(raw_quota[0]), int(raw_quota[1]))
        except (TypeError, ValueError):
            quota = None

    ratio_quota: float | None = None
    raw_ratio = raw_extra.get("ratio_quota")
    if raw_ratio is not None:
        try:
            ratio_quota = float(raw_ratio)
        except (TypeError, ValueError):
            ratio_quota = None

    raw_group = raw_extra.get("rule_group")
    rule_group: str | None = str(raw_group) if raw_group is not None else None

    return quota, ratio_quota, rule_group


def _register_sub_model_metas(
    results: dict[str, FieldMeta],
    sub_metas: dict[str, FieldMeta],
    prefix: str,
    name: str,
    canonical_segment: str,
    meta: FieldMeta,
) -> None:
    """Register child model metadata along with optional raw field aliases."""
    child_prefix = f"{prefix}.{canonical_segment}" if prefix else canonical_segment
    for path, child_meta in sub_metas.items():
        results[path] = child_meta
        if canonical_segment != name:
            raw_segment = f"{prefix}.{name}" if prefix else name
            suffix = path[len(child_prefix) :]
            alias_path = f"{raw_segment}{suffix}"
            results.setdefault(alias_path, child_meta)

    results.setdefault(child_prefix, meta)
    if canonical_segment != name:
        raw_prefix = f"{prefix}.{name}" if prefix else name
        results.setdefault(raw_prefix, meta)


def extract_field_metadata(
    model_cls: type[BasePayload],
    prefix: str = "",
) -> dict[str, FieldMeta]:
    """Recursively extract field metadata from a BasePayload subclass.

    Traverses Pydantic model fields, unwraps nested models or containers, and
    builds a mapping of canonical field paths to FieldMeta objects. Supports
    'rule_group' consolidation, 'quota' limits, and 'ratio_quota' ratios.

    Args:
        model_cls: BasePayload subclass to inspect.
        prefix: Current field path prefix (for recursion).

    Returns:
        Mapping of field paths to FieldMeta instances.
    """
    results: dict[str, FieldMeta] = {}

    for name, field_info in model_cls.model_fields.items():
        description = field_info.description or ""
        quota, ratio_quota, rule_group = _parse_field_extras(field_info.json_schema_extra)
        canonical_segment = rule_group or name
        canonical_path = f"{prefix}.{canonical_segment}" if prefix else canonical_segment

        field_meta = FieldMeta(
            field_path=canonical_path,
            description=description,
            quota=quota,
            ratio_quota=ratio_quota,
            rule_group=rule_group,
        )

        sub_model = unwrap_model_type(field_info.annotation)
        if sub_model is not None:
            sub_metas = extract_field_metadata(sub_model, prefix=canonical_path)
            _register_sub_model_metas(
                results,
                sub_metas,
                prefix=prefix,
                name=name,
                canonical_segment=canonical_segment,
                meta=field_meta,
            )
        else:
            results[canonical_path] = field_meta
            if canonical_segment != name:
                raw_path = f"{prefix}.{name}" if prefix else name
                results.setdefault(raw_path, field_meta)

    return results


# ----------------------------------------------------------------------
# Template Specification Structure
# ----------------------------------------------------------------------


class TemplateSpec(BasePayload):
    """Metadata specification for each template plugin."""

    payload_type: type[BasePayload]
    supports_split: bool
    description: str
    sample_payload: dict[str, Any]
    split_sample_payload: dict[str, Any] | None = None
    invalid_sample_payloads: list[dict[str, Any]] = Field(default_factory=list)
    renders_header: bool = True
    layout_type: Literal["cover", "agenda", "body", "blank"] = "body"
    secondary_mode_label: str | None = None
    summary_ja: str | None = None

    @property
    def has_secondary_layout(self) -> bool:
        """Whether this template has a split or high-density secondary layout mode."""
        return self.supports_split or self.split_sample_payload is not None

    @property
    def effective_split_payload(self) -> dict[str, Any]:
        """Return split-optimized payload, or default sample_payload if none specified."""
        return self.split_sample_payload if self.split_sample_payload is not None else self.sample_payload


# ----------------------------------------------------------------------
# Slide and Deck Definitions
# ----------------------------------------------------------------------


def _validate_single_pane(template_id: str, payload_data: Any, is_right: bool = False) -> BasePayload:
    """Validate a single template payload against the registry.

    Args:
        template_id: Template identifier (e.g., 'CORE-10').
        payload_data: Raw payload data (dict or model).
        is_right: Whether this is validating the right-hand split pane.

    Returns:
        Validated BasePayload instance.
    """
    spec = TEMPLATE_REGISTRY.get(template_id)
    if not spec:
        raise ValueError(f"Unknown template_id: '{template_id}'.")

    if is_right and not spec.supports_split:
        raise ValueError(f"Template '{template_id}' does not support horizontal split.")

    if isinstance(payload_data, spec.payload_type):
        return payload_data
    return spec.payload_type.model_validate(payload_data)


class SlideDefinition(BaseModel):
    """Complete specification for a single presentation slide."""

    model_config = ConfigDict(extra="forbid", frozen=True)

    template_id: str
    title: ShortText = Field(
        default="",
        description="スライドメインタイトル (20pt, 1〜2行、端的な結論)",
    )
    subtitle: ShortText | None = Field(
        default=None,
        description="カテゴリ・トラッカー表示 (10pt, 英大文字推奨)",
    )
    lead_text: SafeText | None = Field(
        default=None,
        description="要約・示唆リード文 (10.5pt, 1行厳守)",
    )
    payload: BasePayload

    # Horizontal split layout options
    right_template_id: str | None = None
    right_payload: BasePayload | None = None
    split_ratio: float = Field(default=0.5, ge=0.25, le=0.75)

    @model_validator(mode="before")
    @classmethod
    def prepare_panes(cls, data: Any) -> Any:
        """Validate and construct pane payloads before model instantiation."""
        if not isinstance(data, dict):
            return data

        data_dict = dict(data)
        tid = data_dict.get("template_id")
        if not isinstance(tid, str):
            return data_dict

        # 1. Validate primary payload
        raw_payload = data_dict.get("payload")
        data_dict["payload"] = _validate_single_pane(tid, raw_payload, is_right=False)

        # 2. Handle split pane
        raw_right_payload = data_dict.get("right_payload")
        right_tid = data_dict.get("right_template_id")

        if raw_right_payload is None and right_tid is None:
            return data_dict
        if raw_right_payload is None or right_tid is None:
            raise ValueError(
                "Both 'right_template_id' and 'right_payload' must be provided together for split layout."
            )

        data_dict["right_template_id"] = right_tid
        data_dict["right_payload"] = _validate_single_pane(right_tid, raw_right_payload, is_right=True)
        return data_dict

    @model_validator(mode="after")
    def validate_split_constraints(self) -> SlideDefinition:
        """Validate split layout rules and structural constraints."""
        if self.right_payload is None:
            return self

        left_spec = TEMPLATE_REGISTRY.get(self.template_id)
        if left_spec and not left_spec.supports_split:
            raise ValueError(f"Primary template '{self.template_id}' does not support horizontal split.")

        if not self.right_template_id:
            raise ValueError("right_template_id must be specified when right_payload is present.")

        return self


class PresentationDeck(BaseModel):
    """Root model for an entire presentation deck."""

    model_config = ConfigDict(extra="forbid", frozen=True)

    theme_name: ThemeName = Field(default="corporate_blue")
    slides: list[SlideDefinition] = Field(min_length=1, max_length=MAX_SLIDES_PER_DECK)


# ----------------------------------------------------------------------
# Dynamic Discovery and Module Initialization (At Bottom to Avoid Cycles)
# ----------------------------------------------------------------------

_LOADED_TEMPLATE_MODULES: dict[str, Any] = {}


def get_loaded_template_modules() -> dict[str, Any]:
    """Return cached dictionary of loaded template modules."""
    return _LOADED_TEMPLATE_MODULES


def natural_sort_key(s: Any) -> tuple[tuple[int, int, str], ...]:
    """Return natural sort key handling mixed alphanumeric segments safely (e.g., CORE-2 < CORE-10 < CORE-100)."""
    chunks: list[tuple[int, int, str]] = []
    for part in re.split(r"(\d+)", str(s)):
        if not part:
            continue
        if part.isdigit():
            chunks.append((0, int(part), ""))
        else:
            chunks.append((1, 0, part.lower()))
    return tuple(chunks)


def discover_template_specs() -> dict[str, TemplateSpec]:
    """Dynamically discover and register TemplateSpec instances from render_core_*.py modules.

    Scans the package directory for 'render_core_*.py' files and retrieves their
    top-level 'SPEC' attribute conforming to TemplateSpec.

    Returns:
        Mapping of template_id (e.g. 'CORE-10') to TemplateSpec.

    Raises:
        RuntimeError: If any template module fails to import.
        ValueError: If any template module does not export a valid TemplateSpec.
    """
    registry: dict[str, TemplateSpec] = {}
    current_dir = os.path.dirname(os.path.abspath(__file__))
    pattern = os.path.join(current_dir, "render_core_*.py")

    for file_path in sorted(glob.glob(pattern), key=natural_sort_key):
        module_name = os.path.splitext(os.path.basename(file_path))[0]
        suffix = module_name.replace("render_core_", "")
        template_id = f"CORE-{suffix.upper()}"

        try:
            mod = importlib.import_module(f"slide_engine.{module_name}")
        except Exception as exc:
            raise RuntimeError(f"Failed to import template module '{module_name}': {exc}") from exc

        spec = getattr(mod, "SPEC", None)
        if not isinstance(spec, TemplateSpec):
            raise ValueError(f"Module '{module_name}' must export a valid 'SPEC: TemplateSpec' attribute.")

        _LOADED_TEMPLATE_MODULES[template_id] = mod
        registry[template_id] = spec

    return registry


# Initial discovery of all available template specifications
TEMPLATE_REGISTRY: dict[str, TemplateSpec] = discover_template_specs()

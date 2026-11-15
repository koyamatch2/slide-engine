"""Data contract layer defining Pydantic V2 schemas, boundary types, and plugin specifications."""

from __future__ import annotations

import importlib
from collections.abc import Mapping, Sequence
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Annotated, Any, Final, Literal, Self

from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    SerializeAsAny,
    StringConstraints,
    ValidationError,
    ValidationInfo,
    field_validator,
    model_validator,
)

from slide_engine.core_base import natural_sort_key

__all__ = [
    "MAX_SLIDES_PER_DECK",
    "MAX_TEXT_LEN",
    "BasePayload",
    "FiniteFloat",
    "FrozenSample",
    "PresentationDeck",
    "SafeText",
    "SlideDefinition",
    "SlideLayoutType",
    "StrictModel",
    "TemplateSpec",
    "ThemeName",
    "get_template_registry",
    "thaw_data",
]

MAX_SLIDES_PER_DECK: Final[int] = 100
MAX_TEXT_LEN: Final[int] = 1000


def _normalize_line_breaks(value: Any) -> Any:
    return " ".join(value.splitlines()).strip() if isinstance(value, str) else value


def _reject_bool_float(value: Any) -> Any:
    if isinstance(value, bool):
        raise ValueError("Boolean value is not valid for a numeric float field.")
    return value


type SafeText = Annotated[
    str,
    BeforeValidator(_normalize_line_breaks),
    StringConstraints(min_length=1, max_length=MAX_TEXT_LEN),
]
type FiniteFloat = Annotated[float, BeforeValidator(_reject_bool_float)]
type _SummaryJa = Annotated[
    SafeText,
    StringConstraints(min_length=5, pattern=r"[\u3040-\u30ff\u4e00-\u9fff]"),
]
type ThemeName = Annotated[SafeText, StringConstraints(pattern=r"^[a-zA-Z0-9_-]+$")]
type SlideLayoutType = Literal["cover", "agenda", "body"]


def _freeze_value(value: Any) -> Any:
    """Recursively convert mappings and sequences into standard read-only containers."""
    if isinstance(value, Mapping):
        return MappingProxyType({k: _freeze_value(v) for k, v in value.items()})
    if isinstance(value, (list, tuple)):
        return tuple(_freeze_value(v) for v in value)
    return value


def thaw_data(value: Any) -> Any:
    """Recursively convert read-only mappings and sequences into mutable dicts and lists."""
    if isinstance(value, Mapping):
        return {k: thaw_data(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [thaw_data(v) for v in value]
    return value


type FrozenSample = Annotated[Mapping[str, Any], AfterValidator(_freeze_value)]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""


def _assert_safe_text_schema(node: Any) -> None:
    """Verify payload schema enforces SafeText (minLength=1, maxLength=MAX_TEXT_LEN) and strict objects."""
    if isinstance(node, Mapping):
        if (
            node.get("type") == "string"
            and "enum" not in node
            and "const" not in node
            and (node.get("minLength") != 1 or node.get("maxLength") != MAX_TEXT_LEN)
        ):
            raise ValueError(
                f"Non-Literal string fields must use SafeText (minLength=1, maxLength={MAX_TEXT_LEN})."
            )
        if node.get("type") == "object" and node.get("additionalProperties") is not False:
            raise ValueError("Object schemas must forbid extra properties (use StrictModel).")
        for v in node.values():
            _assert_safe_text_schema(v)
    elif isinstance(node, list):
        for item in node:
            _assert_safe_text_schema(item)


class TemplateSpec(StrictModel):
    """Declarative specification and verification metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: SafeText
    summary_ja: _SummaryJa
    sample_payload: FrozenSample
    supports_split: bool = True
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    secondary_sample_payload: FrozenSample | None = None
    secondary_mode_label: SafeText | None = None
    invalid_sample_payloads: Annotated[Sequence[FrozenSample], AfterValidator(tuple)] = ()

    @model_validator(mode="after")
    def _validate_spec_contracts(self) -> Self:
        """Enforce plugin governance contracts at TemplateSpec definition time."""
        if not self.payload_type.model_fields:
            raise ValueError("payload_type must be a concrete BasePayload subclass with fields.")
        if self.secondary_sample_payload == self.sample_payload:
            raise ValueError("secondary_sample_payload must differ from sample_payload.")
        _assert_safe_text_schema(self.payload_type.model_json_schema())
        for sample in (self.sample_payload, self.secondary_sample_payload):
            if sample is not None:
                self.payload_type.model_validate(sample)
        for idx, inv in enumerate(self.invalid_sample_payloads):
            try:
                self.payload_type.model_validate(inv)
            except ValidationError as exc:
                if len(exc.errors()) != 1:
                    raise ValueError(
                        f"invalid_sample_payloads[{idx}] must violate 1 constraint, got {len(exc.errors())}."
                    ) from exc
            else:
                raise ValueError(f"invalid_sample_payloads[{idx}] unexpectedly passed validation.")
        return self


class SlideDefinition(StrictModel):
    """Complete specification for a single presentation slide."""

    template_id: SafeText
    title: SafeText | None = Field(
        default=None,
        description="スライドメインタイトル (20pt, 1〜2行、端的な結論)",
    )
    subtitle: SafeText | None = Field(
        default=None,
        description="カテゴリ・トラッカー表示 (10pt, 英大文字推奨)",
    )
    lead_text: SafeText | None = Field(
        default=None,
        description="要約・示唆リード文 (10.5pt, 1行厳守)",
    )
    payload: SerializeAsAny[BasePayload]
    right_template_id: SafeText | None = None
    right_payload: SerializeAsAny[BasePayload] | None = None
    split_ratio: FiniteFloat = Field(default=0.5, ge=0.5, le=0.5)

    @field_validator("payload", "right_payload", mode="before")
    @classmethod
    def _coerce_pane_payload(cls, value: Any, info: ValidationInfo) -> Any:
        """Validate pane template_id and coerce payload to the registered schema."""
        if value is None:
            return None
        tid_key = "template_id" if info.field_name == "payload" else "right_template_id"
        if not isinstance(tid := info.data.get(tid_key), str):
            return BasePayload()
        if (spec := get_template_registry().get(tid)) is None:
            raise ValueError(f"Unknown template_id: '{tid}'.")
        return (
            value
            if isinstance(value, spec.payload_type)
            else spec.payload_type.model_validate(value)
        )

    @model_validator(mode="after")
    def _validate_slide_layout(self) -> Self:
        """Enforce header suppression, paired split fields, and split capability."""
        registry = get_template_registry()
        if not registry[self.template_id].renders_header and any(
            v is not None for v in (self.title, self.subtitle, self.lead_text)
        ):
            raise ValueError(
                f"Template '{self.template_id}' does not render standard headers "
                "(title, subtitle, and lead_text must be omitted)."
            )
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError(
                "Both 'right_template_id' and 'right_payload' must be provided together for split layout."
            )
        if self.right_template_id is not None:
            for tid in (self.template_id, self.right_template_id):
                if not registry[tid].supports_split:
                    raise ValueError(f"Template '{tid}' does not support horizontal split.")
        return self


class PresentationDeck(StrictModel):
    """Root model for an entire presentation deck."""

    theme_name: ThemeName = Field(default="corporate_blue")
    slides: list[SlideDefinition] = Field(min_length=1, max_length=MAX_SLIDES_PER_DECK)


@cache
def get_template_registry() -> Mapping[str, TemplateSpec]:
    """Lazily discover and return an immutable mapping of all template plugin specifications."""
    registry: dict[str, TemplateSpec] = {}
    for file_path in sorted(
        Path(__file__).resolve().parent.glob("render_core_*.py"),
        key=natural_sort_key,
    ):
        module_name = file_path.stem
        suffix = module_name.removeprefix("render_core_")
        if not (suffix.isascii() and suffix.isdigit()) or int(suffix) <= 0:
            raise ValueError(f"Invalid or forbidden template module number in '{module_name}'.")
        try:
            mod = importlib.import_module(f"slide_engine.{module_name}")
        except Exception as exc:
            raise RuntimeError(f"Failed to import template module '{module_name}': {exc}") from exc
        spec = getattr(mod, "SPEC", None)
        if not isinstance(spec, TemplateSpec):
            raise ValueError(
                f"Module '{module_name}' must export a valid 'SPEC: TemplateSpec' attribute."
            )
        if spec.payload_type.__module__ != mod.__name__:
            raise ValueError(
                f"Module '{module_name}' SPEC.payload_type must be defined in '{mod.__name__}'."
            )
        registry[f"CORE-{suffix}"] = spec
    if not registry:
        raise RuntimeError("No template plugins discovered.")
    return MappingProxyType(registry)

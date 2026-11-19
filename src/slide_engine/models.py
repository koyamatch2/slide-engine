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
    ValidationInfo,
    ValidatorFunctionWrapHandler,
    field_validator,
    model_validator,
)
from pydantic import FiniteFloat as _PydanticFiniteFloat

from slide_engine.core_base import natural_sort_key

__all__ = [
    "MAX_SLIDES_PER_DECK",
    "MAX_TEXT_LEN",
    "BasePayload",
    "FiniteFloat",
    "ImmutableSeq",
    "PresentationDeck",
    "SafeText",
    "SecondaryVariant",
    "SlideDefinition",
    "SlideLayoutType",
    "StrictModel",
    "TemplateId",
    "TemplateSpec",
    "ThemeName",
    "get_template_registry",
]

MAX_SLIDES_PER_DECK: Final[int] = 100
MAX_TEXT_LEN: Final[int] = 1000


def _normalize_line_breaks(value: Any) -> Any:
    return " ".join(value.splitlines()).strip() if isinstance(value, str) else value


def _validate_template_id(value: str) -> str:
    if value not in get_template_registry():
        raise ValueError(f"Unknown template_id: '{value}'.")
    return value


type ImmutableSeq[T] = Annotated[Sequence[T], AfterValidator(tuple)]
type SafeText = Annotated[
    str,
    BeforeValidator(_normalize_line_breaks),
    StringConstraints(min_length=1, max_length=MAX_TEXT_LEN),
]
type FiniteFloat = Annotated[_PydanticFiniteFloat, Field(strict=True)]
type ThemeName = Annotated[SafeText, StringConstraints(pattern=r"^[a-zA-Z0-9_-]+$")]
type SlideLayoutType = Literal["cover", "agenda", "body"]
type SecondaryVariant = Literal["none", "split", "dense"]
type TemplateId = Annotated[SafeText, AfterValidator(_validate_template_id)]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields, coercion, and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False, strict=True)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""


class TemplateSpec(StrictModel):
    """Declarative specification and verification metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: SafeText
    summary_ja: SafeText
    sample_payload: Mapping[str, Any]
    supports_split: bool = True
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    secondary_sample_payload: Mapping[str, Any] | None = None
    secondary_mode_label: SafeText | None = None
    extra_sample_payloads: ImmutableSeq[Mapping[str, Any]] = ()
    invalid_sample_payloads: ImmutableSeq[Mapping[str, Any]] = ()

    @property
    def secondary_variant(self) -> SecondaryVariant:
        """Classify this template's secondary layout mode ('split', 'dense', or 'none')."""
        if self.supports_split:
            return "split"
        return "dense" if self.secondary_sample_payload is not None else "none"

    @property
    def effective_secondary_payload(self) -> Mapping[str, Any]:
        """Return secondary sample payload when present, falling back to sample_payload."""
        return (
            self.secondary_sample_payload
            if self.secondary_sample_payload is not None
            else self.sample_payload
        )

    @model_validator(mode="after")
    def _validate_spec_contracts(self) -> Self:
        """Enforce lightweight structural consistency on declared plugin metadata."""
        if not self.payload_type.model_fields:
            raise ValueError("payload_type must be a concrete BasePayload subclass with fields.")
        if self.secondary_sample_payload == self.sample_payload:
            raise ValueError("secondary_sample_payload must differ from sample_payload.")
        if (self.secondary_variant == "dense") != (self.secondary_mode_label is not None):
            raise ValueError(
                "secondary_mode_label must be set if and only if secondary_variant is 'dense'."
            )
        return self


class SlideDefinition(StrictModel):
    """Complete specification for a single presentation slide."""

    template_id: TemplateId
    title: SafeText | None = Field(
        default=None, description="スライドメインタイトル (20pt, 1〜2行、端的な結論)"
    )
    subtitle: SafeText | None = Field(
        default=None, description="カテゴリ・トラッカー表示 (10pt, 英大文字推奨)"
    )
    lead_text: SafeText | None = Field(
        default=None, description="要約・示唆リード文 (10.5pt, 1行厳守)"
    )
    payload: SerializeAsAny[BasePayload]
    right_template_id: TemplateId | None = None
    right_payload: SerializeAsAny[BasePayload] | None = None

    @field_validator("payload", "right_payload", mode="wrap")
    @classmethod
    def _coerce_pane_payload(
        cls, value: Any, handler: ValidatorFunctionWrapHandler, info: ValidationInfo
    ) -> Any:
        """Validate pane payload against its registered schema while forwarding context."""
        if value is None:
            return handler(None)
        tid_key = "template_id" if info.field_name == "payload" else "right_template_id"
        if (tid := info.data.get(tid_key)) is None or (
            spec := get_template_registry().get(tid)
        ) is None:
            return value
        if isinstance(value, spec.payload_type):
            return value
        return spec.payload_type.model_validate(value, context=info.context)

    @model_validator(mode="after")
    def _validate_slide_layout(self) -> Self:
        """Enforce header suppression, paired split fields, and split capability."""
        registry = get_template_registry()
        if not registry[self.template_id].renders_header and any(
            v is not None for v in (self.title, self.subtitle, self.lead_text)
        ):
            raise ValueError(f"Template '{self.template_id}' forbids title/subtitle/lead_text.")
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError("'right_template_id' and 'right_payload' must be paired.")
        if self.right_template_id is not None:
            for tid in (self.template_id, self.right_template_id):
                if not registry[tid].supports_split:
                    raise ValueError(f"Template '{tid}' does not support horizontal split.")
        return self


class PresentationDeck(StrictModel):
    """Root model for an entire presentation deck."""

    theme_name: ThemeName = Field(default="corporate_blue")
    slides: ImmutableSeq[SlideDefinition] = Field(min_length=1, max_length=MAX_SLIDES_PER_DECK)


@cache
def get_template_registry() -> Mapping[str, TemplateSpec]:
    """Lazily discover, verify, and return an immutable mapping of template specifications."""
    registry: dict[str, TemplateSpec] = {}
    for file_path in sorted(
        Path(__file__).resolve().parent.glob("render_core_*.py"), key=natural_sort_key
    ):
        suffix = file_path.stem.removeprefix("render_core_")
        if not (suffix.isascii() and suffix.isdigit()) or int(suffix) <= 0:
            raise ValueError(
                f"Invalid template module filename '{file_path.name}': expected positive numeric suffix."
            )
        mod_name = f"slide_engine.{file_path.stem}"
        try:
            mod = importlib.import_module(mod_name)
        except Exception as exc:
            raise RuntimeError(f"Failed to import template module '{mod_name}': {exc}") from exc
        spec = vars(mod).get("SPEC")
        if not isinstance(spec, TemplateSpec):
            raise ValueError(f"Module '{mod_name}' must export 'SPEC' as a TemplateSpec instance.")
        if spec.payload_type.__module__ != mod.__name__:
            raise ValueError(
                f"Template '{mod_name}' SPEC.payload_type must be defined inside '{mod_name}'."
            )
        registry[f"CORE-{suffix}"] = spec
    if not registry:
        raise RuntimeError("No template plugins (render_core_*.py) discovered.")
    return MappingProxyType(registry)

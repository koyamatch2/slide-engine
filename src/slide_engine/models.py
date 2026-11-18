"""Data contract layer defining Pydantic V2 schemas, boundary types, and plugin specifications."""

from __future__ import annotations

import importlib
from collections.abc import Mapping, Sequence
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Annotated, Any, Final, Literal, Self, override

from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    PositiveInt,
    SerializeAsAny,
    StringConstraints,
    ValidationError,
    ValidationInfo,
    ValidatorFunctionWrapHandler,
    field_validator,
    model_validator,
)
from pydantic import FiniteFloat as _PydanticFiniteFloat
from pydantic.json_schema import GenerateJsonSchema, JsonSchemaValue
from pydantic_core import core_schema

from slide_engine.core_base import natural_sort_key

__all__ = [
    "MAX_SLIDES_PER_DECK",
    "MAX_TEXT_LEN",
    "BasePayload",
    "FieldExtras",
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
_QUOTA_PAIR_LEN: Final[int] = 2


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
type _SummaryJa = Annotated[
    SafeText,
    StringConstraints(min_length=5, pattern=r"[\u3040-\u30ff\u4e00-\u9fff]"),
]
type ThemeName = Annotated[SafeText, StringConstraints(pattern=r"^[a-zA-Z0-9_-]+$")]
type SlideLayoutType = Literal["cover", "agenda", "body"]
type SecondaryVariant = Literal["none", "split", "dense"]
type TemplateId = Annotated[SafeText, AfterValidator(_validate_template_id)]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields, coercion, and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False, strict=True)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""


class FieldExtras(StrictModel):
    """Validated json_schema_extra metadata contract for template payload fields."""

    quota: ImmutableSeq[PositiveInt] | None = Field(
        default=None, min_length=_QUOTA_PAIR_LEN, max_length=_QUOTA_PAIR_LEN
    )
    rule_group: SafeText | None = None

    @field_validator("quota", mode="after")
    @classmethod
    def _validate_quota_bounds(cls, value: Sequence[int] | None) -> Sequence[int] | None:
        """Require quota bounds 1 <= rec <= max."""
        if value is not None and value[0] < value[1]:
            raise ValueError(f"Invalid 'quota' bounds {value!r}: require 1 <= rec <= max.")
        return value

    @classmethod
    def validate_model(cls, model_cls: type[BaseModel]) -> None:
        """Validate all json_schema_extra declarations across a model and its nested sub-models."""
        model_cls.model_json_schema(schema_generator=_FieldExtrasSchemaValidator)


class _FieldExtrasSchemaValidator(GenerateJsonSchema):
    """Traverse Pydantic field schemas solely to validate json_schema_extra via FieldExtras."""

    @override
    def model_field_schema(self, schema: core_schema.ModelField) -> JsonSchemaValue:
        extra = schema.get("metadata", {}).get("pydantic_js_extra")
        if extra is not None:
            FieldExtras.model_validate(extra)
        return super().model_field_schema(schema)


def _assert_invalid_samples(
    payload_type: type[BasePayload], samples: Sequence[Mapping[str, Any]]
) -> None:
    """Verify every declared invalid sample raises ValidationError with exactly one violation."""
    for idx, inv in enumerate(samples):
        try:
            payload_type.model_validate(inv)
        except ValidationError as exc:
            if len(exc.errors()) != 1:
                raise ValueError(
                    f"invalid_sample_payloads[{idx}] must violate 1 constraint, got {len(exc.errors())}."
                ) from exc
        else:
            raise ValueError(f"invalid_sample_payloads[{idx}] unexpectedly passed validation.")


class TemplateSpec(StrictModel):
    """Declarative specification and verification metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: SafeText
    summary_ja: _SummaryJa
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
        """Enforce plugin sample consistency, field extras, and single-violation invalid samples."""
        if not self.payload_type.model_fields:
            raise ValueError("payload_type must be a concrete BasePayload subclass with fields.")
        if self.secondary_sample_payload == self.sample_payload:
            raise ValueError("secondary_sample_payload must differ from sample_payload.")
        if self.secondary_variant == "dense" and not self.secondary_mode_label:
            raise ValueError(
                "Non-split templates with secondary_sample_payload require secondary_mode_label."
            )
        FieldExtras.validate_model(self.payload_type)
        for sample in (
            self.sample_payload,
            self.secondary_sample_payload,
            *self.extra_sample_payloads,
        ):
            if sample is not None:
                self.payload_type.model_validate(sample)
        _assert_invalid_samples(self.payload_type, self.invalid_sample_payloads)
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

"""Data contract layer defining Pydantic V2 schemas, boundary types, and plugin specifications."""

from __future__ import annotations

import importlib
import re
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

__all__ = [
    "MAX_SLIDES_PER_DECK",
    "MAX_TEXT_LEN",
    "SPLIT_RATIO_WEIGHTS",
    "BasePayload",
    "FiniteFloat",
    "ImmutableSeq",
    "PresentationDeck",
    "SafeText",
    "SlideDefinition",
    "SlideLayoutType",
    "SplitRatio",
    "StrictModel",
    "TemplateId",
    "TemplateSpec",
    "get_template_registry",
    "natural_sort_key",
]

_DIGITS_RE: Final[re.Pattern[str]] = re.compile(r"(\d+)")


def natural_sort_key(value: object) -> tuple[tuple[int, int, str], ...]:
    """Return natural sort key ordering numeric segments numerically (e.g., CORE-2 < CORE-10)."""
    return tuple(
        (0, int(part), "") if part.isdigit() else (1, 0, part.lower())
        for part in _DIGITS_RE.split(str(value))
        if part
    )


MAX_SLIDES_PER_DECK: Final[int] = 100
MAX_TEXT_LEN: Final[int] = 1000


def _normalize_line_breaks(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    parts = [stripped for line in value.splitlines() if (stripped := line.strip())]
    if not parts:
        return ""
    merged = [parts[0]]
    for part in parts[1:]:
        if merged[-1][-1].isascii() and part[0].isascii():
            merged.append(" ")
        merged.append(part)
    return "".join(merged)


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
type SlideLayoutType = Literal["cover", "body"]
type SplitRatio = Literal["50:50", "60:40", "40:60"]
type TemplateId = Annotated[SafeText, AfterValidator(_validate_template_id)]

SPLIT_RATIO_WEIGHTS: Final[Mapping[SplitRatio, tuple[int, int]]] = MappingProxyType(
    {"50:50": (1, 1), "60:40": (3, 2), "40:60": (2, 3)}
)


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields, coercion, and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False, strict=True)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""

    def validate_split_payload(self) -> None:
        """Enforce optional split-pane constraints when rendered in a horizontal split."""


def _validate_unique_payloads(payloads: Sequence[Mapping[str, Any]], label: str) -> None:
    """Reject duplicate mapping entries inside a template payload collection."""
    seen: list[Mapping[str, Any]] = []
    for idx, payload in enumerate(payloads):
        if any(payload == prev for prev in seen):
            raise ValueError(f"{label}[{idx}] duplicates an earlier entry.")
        seen.append(payload)


def _validate_variant_payloads(
    variants: Sequence[Mapping[str, Any]],
    sample: Mapping[str, Any],
    secondary: Mapping[str, Any] | None,
) -> None:
    """Reject variant payloads that duplicate sample, secondary, or earlier variant payloads."""
    _validate_unique_payloads(variants, "variant_payloads")
    for idx, variant in enumerate(variants):
        if variant == sample or (secondary is not None and variant == secondary):
            raise ValueError(
                f"variant_payloads[{idx}] must differ from sample_payload and secondary_sample_payload."
            )


class TemplateSpec(StrictModel):
    """Declarative specification and verification metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: SafeText
    summary_ja: SafeText
    sample_payload: Mapping[str, Any]
    supports_split: bool = True
    supports_narrow_pane: bool = False
    supports_takeaway: bool = False
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    secondary_sample_payload: Mapping[str, Any] | None = None
    prompt_rules: ImmutableSeq[SafeText] = ()
    variant_payloads: ImmutableSeq[Mapping[str, Any]] = ()
    invalid_payloads: ImmutableSeq[Mapping[str, Any]] = ()
    invalid_split_payloads: ImmutableSeq[Mapping[str, Any]] = ()
    sample_footnote: SafeText | None = None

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
        if not self.supports_split and self.secondary_sample_payload is not None:
            raise ValueError("secondary_sample_payload requires supports_split=True.")
        if self.supports_narrow_pane and not self.supports_split:
            raise ValueError("supports_narrow_pane requires supports_split=True.")
        if self.supports_takeaway and not self.renders_header:
            raise ValueError("supports_takeaway requires renders_header=True.")
        if not self.renders_header and self.sample_footnote is not None:
            raise ValueError("sample_footnote requires renders_header=True.")
        if not self.supports_split and self.invalid_split_payloads:
            raise ValueError("invalid_split_payloads requires supports_split=True.")
        _validate_variant_payloads(
            self.variant_payloads, self.sample_payload, self.secondary_sample_payload
        )
        _validate_unique_payloads(self.invalid_payloads, "invalid_payloads")
        _validate_unique_payloads(self.invalid_split_payloads, "invalid_split_payloads")
        return self


class SlideDefinition(StrictModel):
    """Complete specification for a single presentation slide."""

    template_id: TemplateId
    title: SafeText | None = Field(
        default=None,
        description="スライド主題タイトル (1行厳守、簡潔なトピック)",
    )
    lead: SafeText | None = Field(
        default=None,
        description="スライド結論・リード文 (2行以内、So What＋定量根拠)",
    )
    footnote: SafeText | None = Field(default=None, description="出典・注釈フッター (1行厳守)")
    takeaway: SafeText | None = Field(
        default=None,
        description="下段示唆・次アクション帯 (2行以内・leadの言い換え禁止)",
    )
    payload: SerializeAsAny[BasePayload]
    right_template_id: TemplateId | None = None
    right_payload: SerializeAsAny[BasePayload] | None = None
    split_ratio: SplitRatio | None = None

    @property
    def effective_split_ratio(self) -> SplitRatio:
        """Return explicit split_ratio or default '50:50' for split slides."""
        return "50:50" if self.split_ratio is None else self.split_ratio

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
        """Enforce header requirements/suppression, paired split fields, and split ratio contracts."""
        registry = get_template_registry()
        renders_header = registry[self.template_id].renders_header
        if not renders_header and any(
            v is not None for v in (self.title, self.lead, self.footnote, self.takeaway)
        ):
            raise ValueError(f"Template '{self.template_id}' forbids title/lead/footnote/takeaway.")
        if renders_header and (self.title is None or self.lead is None):
            raise ValueError(f"Template '{self.template_id}' requires both 'title' and 'lead'.")
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError("'right_template_id' and 'right_payload' must be paired.")
        if self.right_template_id is None or self.right_payload is None:
            if self.split_ratio is not None:
                raise ValueError("Single-pane slide forbids 'split_ratio'.")
            return self
        for tid in (self.template_id, self.right_template_id):
            if not registry[tid].supports_split:
                raise ValueError(f"Template '{tid}' does not support horizontal split.")
        ratio = self.effective_split_ratio
        narrow_tid = {"60:40": self.right_template_id, "40:60": self.template_id}.get(ratio)
        if narrow_tid is not None and not registry[narrow_tid].supports_narrow_pane:
            raise ValueError(f"Template '{narrow_tid}' does not support narrow 40% pane ({ratio}).")
        self.payload.validate_split_payload()
        self.right_payload.validate_split_payload()
        return self

    @model_validator(mode="after")
    def _validate_takeaway_support(self) -> Self:
        """Ensure optional takeaway band is only used with takeaway-capable templates."""
        if self.takeaway is None:
            return self
        registry = get_template_registry()
        for tid in (self.template_id, self.right_template_id):
            if tid is not None and not registry[tid].supports_takeaway:
                raise ValueError(f"Template '{tid}' does not support 'takeaway' band.")
        return self


class PresentationDeck(StrictModel):
    """Root model for an entire presentation deck."""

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

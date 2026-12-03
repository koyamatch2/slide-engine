"""Plugin data contract layer defining Pydantic V2 schemas, boundary types, and template specs."""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from types import MappingProxyType
from typing import Annotated, Any, Final, Literal, Self

from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    StringConstraints,
    model_validator,
)
from pydantic import FiniteFloat as _PydanticFiniteFloat

__all__ = [
    "ASCII_PRINTABLE_PATTERN",
    "MAX_TEXT_LEN",
    "BasePayload",
    "FiniteFloat",
    "ImmutableSeq",
    "SafeText",
    "SlideLayoutType",
    "StrictIntLiteral",
    "StrictModel",
    "TemplateSpec",
    "natural_sort_key",
]

ASCII_PRINTABLE_PATTERN: Final[str] = r"^[\x20-\x7e]+$"
_DIGITS_RE: Final[re.Pattern[str]] = re.compile(r"(\d+)")
_TAB_RUN_RE: Final[re.Pattern[str]] = re.compile(r"\t+")
_INVALID_XML_CHAR_RE: Final[re.Pattern[str]] = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]"
)


def natural_sort_key(value: object) -> tuple[tuple[int, int, str], ...]:
    """Return natural sort key ordering numeric segments numerically (e.g., CORE-2 < CORE-10)."""
    return tuple(
        (0, int(part), "") if part.isdigit() else (1, 0, part.lower())
        for part in _DIGITS_RE.split(str(value))
        if part
    )


MAX_TEXT_LEN: Final[int] = 1000


def _normalize_line_breaks(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    if _INVALID_XML_CHAR_RE.search(value):
        raise ValueError("Text contains characters forbidden in XML 1.0.")
    parts = [
        stripped for line in value.splitlines() if (stripped := _TAB_RUN_RE.sub(" ", line).strip())
    ]
    if not parts:
        return ""
    merged = [parts[0]]
    for part in parts[1:]:
        if merged[-1][-1].isascii() and part[0].isascii():
            merged.append(" ")
        merged.append(part)
    return "".join(merged)


def _reject_bool(value: Any) -> Any:
    if isinstance(value, bool):
        raise ValueError("Boolean is not allowed for numeric literal field.")
    return value


def _coerce_strict_int_to_float(value: Any) -> Any:
    if type(value) is not int:
        return value
    try:
        return float(value)
    except OverflowError as exc:
        raise ValueError("Integer exceeds finite float range.") from exc


def _freeze_value(value: Any) -> Any:
    if isinstance(value, Mapping):
        return MappingProxyType({k: _freeze_value(v) for k, v in value.items()})
    if isinstance(value, (list, tuple)):
        return tuple(_freeze_value(v) for v in value)
    return value


type FrozenMapping = Annotated[Mapping[str, Any], AfterValidator(_freeze_value)]
type ImmutableSeq[T] = Annotated[Sequence[T], AfterValidator(tuple)]
type SafeText = Annotated[
    str,
    BeforeValidator(_normalize_line_breaks),
    StringConstraints(min_length=1, max_length=MAX_TEXT_LEN),
]
type FiniteFloat = Annotated[
    _PydanticFiniteFloat,
    Field(strict=True),
    BeforeValidator(_coerce_strict_int_to_float),
]
type StrictIntLiteral[T] = Annotated[T, BeforeValidator(_reject_bool)]
type SlideLayoutType = Literal["cover", "body"]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields, coercion, and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False, strict=True)

    @model_validator(mode="before")
    @classmethod
    def _accept_mapping_proxy(cls, value: Any) -> Any:
        return dict(value) if isinstance(value, MappingProxyType) else value


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""

    def validate_split_payload(self) -> None:
        """Enforce optional split-pane constraints when rendered in a horizontal split."""


class TemplateSpec(StrictModel):
    """Declarative specification and sample metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: SafeText
    summary_ja: SafeText
    sample_payload: FrozenMapping
    supports_split: bool = True
    supports_narrow_pane: bool = False
    supports_takeaway: bool = False
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    secondary_sample_payload: FrozenMapping | None = None
    prompt_rules: ImmutableSeq[SafeText] = ()
    variant_payloads: ImmutableSeq[FrozenMapping] = ()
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
        """Enforce structural consistency on declared plugin metadata."""
        if not self.payload_type.model_fields:
            raise ValueError("payload_type must be a concrete BasePayload subclass with fields.")
        if self.secondary_sample_payload == self.sample_payload:
            raise ValueError("secondary_sample_payload must differ from sample_payload.")
        if not self.supports_split and self.secondary_sample_payload is not None:
            raise ValueError("secondary_sample_payload requires supports_split=True.")
        if self.supports_split and not self.renders_header:
            raise ValueError("supports_split requires renders_header=True.")
        if self.supports_narrow_pane and not self.supports_split:
            raise ValueError("supports_narrow_pane requires supports_split=True.")
        if self.supports_takeaway and not self.renders_header:
            raise ValueError("supports_takeaway requires renders_header=True.")
        if not self.renders_header and self.sample_footnote is not None:
            raise ValueError("sample_footnote requires renders_header=True.")
        if self.layout_type == "cover" and self.renders_header:
            raise ValueError("layout_type='cover' requires renders_header=False.")
        return self

    def validate_samples(self) -> None:
        """Validate declared sample, split-sample, and variant payloads (build-time/test gate)."""
        primary = self.payload_type.model_validate(self.sample_payload)
        if self.supports_split:
            secondary = (
                self.payload_type.model_validate(self.secondary_sample_payload)
                if self.secondary_sample_payload is not None
                else primary
            )
            secondary.validate_split_payload()
        for variant in self.variant_payloads:
            self.payload_type.model_validate(variant)

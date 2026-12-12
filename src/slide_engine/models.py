"""Plugin data contract layer defining Pydantic V2 schemas, boundary types, and template specs."""

from __future__ import annotations

import re
from collections.abc import Sequence
from typing import Annotated, Any, Final, Literal, Self

from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    StringConstraints,
    WithJsonSchema,
    model_validator,
)
from pydantic import FiniteFloat as _PydanticFiniteFloat

__all__ = [
    "ASCII_PRINTABLE_PATTERN",
    "MAX_NOTES_LEN",
    "MAX_TEXT_LEN",
    "UNIT_TEXT_PATTERN",
    "AsciiText",
    "BasePayload",
    "FiniteFloat",
    "ImmutableSeq",
    "NotesText",
    "SafeText",
    "SlideLayoutType",
    "StrictIntLiteral",
    "StrictModel",
    "TemplateSpec",
    "UnitText",
]

ASCII_PRINTABLE_PATTERN: Final[str] = r"^[\x20-\x7e]+$"
UNIT_TEXT_PATTERN: Final[str] = r"^[^()（）]+$"
_TAB_RUN_RE: Final[re.Pattern[str]] = re.compile(r"\t+")
_INVISIBLE_CHAR_RE: Final[re.Pattern[str]] = re.compile(r"[\u00ad\u200b\u2060\ufeff]")
_INVALID_XML_CHAR_RE: Final[re.Pattern[str]] = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]"
)


MAX_TEXT_LEN: Final[int] = 1000
MAX_NOTES_LEN: Final[int] = 4000
_MAX_RAW_LEN_MULTIPLIER: Final[int] = 2
_NO_SPACE_AFTER_ASCII: Final[str] = "(-/["
_NO_SPACE_BEFORE_ASCII: Final[str] = "),.;:!?%]"


def _clean_text_lines(value: str, *, max_raw_len: int, keep_blank_lines: bool = False) -> list[str]:
    if len(value) > max_raw_len:
        raise ValueError(f"Raw text exceeds maximum allowed length of {max_raw_len} characters.")
    if _INVALID_XML_CHAR_RE.search(value):
        raise ValueError("Text contains characters forbidden in XML 1.0.")
    lines: list[str] = []
    for line in value.splitlines():
        cleaned = _TAB_RUN_RE.sub(" ", _INVISIBLE_CHAR_RE.sub("", line)).strip()
        if cleaned:
            lines.append(cleaned)
        elif keep_blank_lines and lines and lines[-1]:
            lines.append("")
    if lines and not lines[-1]:
        lines.pop()
    return lines


def _normalize_line_breaks(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    parts = _clean_text_lines(value, max_raw_len=MAX_TEXT_LEN * _MAX_RAW_LEN_MULTIPLIER)
    if not parts:
        return ""
    merged = [parts[0]]
    for part in parts[1:]:
        prev_ch, next_ch = merged[-1][-1], part[0]
        if (
            prev_ch.isascii()
            and next_ch.isascii()
            and prev_ch not in _NO_SPACE_AFTER_ASCII
            and next_ch not in _NO_SPACE_BEFORE_ASCII
        ):
            merged.append(" ")
        merged.append(part)
    return "".join(merged)


def _normalize_notes(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    return "\n".join(
        _clean_text_lines(
            value, max_raw_len=MAX_NOTES_LEN * _MAX_RAW_LEN_MULTIPLIER, keep_blank_lines=True
        )
    )


def _require_list_or_tuple(value: Any) -> Any:
    if not isinstance(value, (list, tuple)):
        raise ValueError("Expected a list or tuple.")
    return value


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


type ImmutableSeq[T] = Annotated[
    Sequence[T],
    BeforeValidator(_require_list_or_tuple),
    AfterValidator(tuple),
]
type SafeText = Annotated[
    str,
    BeforeValidator(_normalize_line_breaks),
    StringConstraints(min_length=1, max_length=MAX_TEXT_LEN),
]
type NotesText = Annotated[
    str,
    BeforeValidator(_normalize_notes),
    StringConstraints(min_length=1, max_length=MAX_NOTES_LEN),
]
type AsciiText = Annotated[
    SafeText,
    StringConstraints(pattern=ASCII_PRINTABLE_PATTERN),
    WithJsonSchema(
        {
            "type": "string",
            "minLength": 1,
            "maxLength": MAX_TEXT_LEN,
            "pattern": ASCII_PRINTABLE_PATTERN,
        }
    ),
]
type UnitText = Annotated[
    SafeText,
    StringConstraints(pattern=UNIT_TEXT_PATTERN),
    WithJsonSchema(
        {
            "type": "string",
            "minLength": 1,
            "maxLength": MAX_TEXT_LEN,
            "pattern": UNIT_TEXT_PATTERN,
        }
    ),
]
type FiniteFloat = Annotated[
    _PydanticFiniteFloat,
    Field(strict=True),
    BeforeValidator(_coerce_strict_int_to_float),
]
# Pydantic V2 strict=True still allows bool for int Literals because bool subclasses int (True == 1).
type StrictIntLiteral[T: int] = Annotated[T, BeforeValidator(_reject_bool)]
type SlideLayoutType = Literal["cover", "section", "body"]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields, coercion, and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False, strict=True)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""

    def validate_split_payload(self) -> None:
        """Enforce optional split-pane constraints when rendered in a horizontal split."""

    def lint_payload(self, *, is_split: bool = False) -> tuple[str, ...]:
        """Return non-fatal aesthetic/density lint messages for pre-flight auditing."""
        _ = is_split
        return ()


class TemplateSpec(StrictModel):
    """Declarative specification for a template plugin."""

    payload_type: type[BasePayload]
    description: SafeText
    summary_ja: SafeText
    supports_split: bool = False
    supports_narrow_pane: bool = False
    supports_takeaway: bool = False
    uses_chart_rules: bool = False
    layout_type: SlideLayoutType = "body"
    prompt_rules: ImmutableSeq[SafeText] = ()

    @property
    def renders_header(self) -> bool:
        """Return whether this template renders the standard header chrome."""
        return self.layout_type == "body"

    @model_validator(mode="after")
    def _validate_spec_contracts(self) -> Self:
        """Enforce structural consistency on declared plugin metadata."""
        if self.payload_type is BasePayload or not self.payload_type.model_fields:
            raise ValueError("payload_type must be a concrete BasePayload subclass with fields.")
        if self.supports_split and not self.renders_header:
            raise ValueError("supports_split requires layout_type='body'.")
        if self.supports_narrow_pane and not self.supports_split:
            raise ValueError("supports_narrow_pane requires supports_split=True.")
        if self.supports_takeaway and not self.renders_header:
            raise ValueError("supports_takeaway requires layout_type='body'.")
        if self.uses_chart_rules and not self.renders_header:
            raise ValueError("uses_chart_rules requires layout_type='body'.")
        return self

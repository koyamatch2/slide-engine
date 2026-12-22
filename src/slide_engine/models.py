"""Plugin data contract layer defining Pydantic V2 schemas, boundary types, and template specs."""

from __future__ import annotations

import re
import unicodedata
from collections.abc import Sequence
from dataclasses import dataclass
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
    "AsciiText",
    "BasePayload",
    "FiniteFloat",
    "ImmutableSeq",
    "NonNegativeFiniteFloat",
    "NotesText",
    "Quota",
    "SafeText",
    "SlideLayoutType",
    "StrictIntLiteral",
    "StrictModel",
    "TemplateSpec",
    "UnitText",
    "clean_text_lines",
    "normalize_key",
    "validate_unit_text",
    "validate_xml_text",
]

ASCII_PRINTABLE_PATTERN: Final[str] = r"^[\x20-\x7e]+$"
_UNIT_FORBIDDEN_CHARS: Final[str] = "()（）"
_UNIT_TEXT_PATTERN: Final[str] = f"^[^{_UNIT_FORBIDDEN_CHARS}]+$"
_UNIT_FORBIDDEN_SET: Final[frozenset[str]] = frozenset(_UNIT_FORBIDDEN_CHARS)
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


def validate_xml_text(text: str) -> None:
    """Fail fast when text is not str or contains characters forbidden in XML 1.0."""
    if not isinstance(text, str):
        raise ValueError(f"Expected str, got {type(text).__name__}.")
    if _INVALID_XML_CHAR_RE.search(text):
        raise ValueError("Text contains characters forbidden in XML 1.0.")


def clean_text_lines(
    value: str,
    *,
    max_raw_len: int | None = None,
    keep_blank_lines: bool = False,
) -> tuple[str, ...]:
    """Validate XML 1.0 safety and normalize invisible chars, tabs, and blank lines into clean lines."""
    if not isinstance(value, str):
        raise ValueError(f"Expected str, got {type(value).__name__}.")
    if not isinstance(keep_blank_lines, bool):
        raise ValueError(f"keep_blank_lines must be a bool, got {keep_blank_lines!r}.")
    if max_raw_len is not None:
        if isinstance(max_raw_len, bool) or not isinstance(max_raw_len, int) or max_raw_len < 1:
            raise ValueError(f"max_raw_len must be an int >= 1, got {max_raw_len!r}.")
        if len(value) > max_raw_len:
            raise ValueError(
                f"Raw text exceeds maximum allowed length of {max_raw_len} characters."
            )
    validate_xml_text(value)
    lines: list[str] = []
    for line in value.splitlines():
        cleaned = _TAB_RUN_RE.sub(" ", _INVISIBLE_CHAR_RE.sub("", line)).strip()
        if cleaned:
            lines.append(cleaned)
        elif keep_blank_lines and lines and lines[-1]:
            lines.append("")
    if lines and not lines[-1]:
        lines.pop()
    return tuple(lines)


def _normalize_line_breaks(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    parts = clean_text_lines(value, max_raw_len=MAX_TEXT_LEN * _MAX_RAW_LEN_MULTIPLIER)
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
        clean_text_lines(
            value, max_raw_len=MAX_NOTES_LEN * _MAX_RAW_LEN_MULTIPLIER, keep_blank_lines=True
        )
    )


def validate_unit_text(value: str) -> str:
    """Validate non-empty single-line XML-safe unit string without parentheses."""
    if not isinstance(value, str):
        raise ValueError("Unit text must be a non-empty string.")
    lines = clean_text_lines(value)
    if not lines:
        raise ValueError("Unit text must be a non-empty string.")
    if len(lines) > 1 or "\n" in value or "\r" in value:
        raise ValueError("Unit text must be a single-line string.")
    if any(ch in _UNIT_FORBIDDEN_SET for ch in value):
        raise ValueError("Unit text must not contain parentheses '()' or '（）'.")
    return value


def normalize_key(text: str) -> str:
    """Normalize text for duplicate/equality checks using NFKC, stripping, and casefolding."""
    return unicodedata.normalize("NFKC", text).strip().casefold()


def _require_list_or_tuple(value: Any) -> Any:
    if not isinstance(value, (list, tuple)):
        raise ValueError("Expected a list or tuple.")
    return value


def _reject_bool(value: Any) -> Any:
    if isinstance(value, bool):
        raise ValueError("Boolean is not allowed for numeric literal field.")
    return value


@dataclass(frozen=True, slots=True)
class Quota:
    """Build-time minimum character-capacity metadata for annotated payload fields."""

    min_chars: int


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
    AfterValidator(validate_unit_text),
    WithJsonSchema(
        {
            "type": "string",
            "minLength": 1,
            "maxLength": MAX_TEXT_LEN,
            "pattern": _UNIT_TEXT_PATTERN,
        }
    ),
]
type FiniteFloat = Annotated[_PydanticFiniteFloat, Field(strict=True)]
type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]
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

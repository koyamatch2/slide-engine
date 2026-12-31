"""Plugin data contract layer defining Pydantic V2 schemas, boundary types, and template specs."""

from __future__ import annotations

import re
import unicodedata
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from itertools import groupby, pairwise
from typing import Annotated, Final, Literal, Self

from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    StrictInt,
    StringConstraints,
    TypeAdapter,
    model_validator,
    validate_call,
)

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
    "validate_xml_text",
]

ASCII_PRINTABLE_PATTERN: Final[str] = r"^[\x20-\x7e]+$"
_XML_LINE_BREAKS: Final[str] = r"\r\n\x85\u2028\u2029"
_UNIT_TEXT_PATTERN: Final[str] = rf"^[^()（）{_XML_LINE_BREAKS}]+$"
_LINE_BREAK_RE: Final[re.Pattern[str]] = re.compile(rf"[{_XML_LINE_BREAKS}]")
_TAB_RUN_RE: Final[re.Pattern[str]] = re.compile(r"\t+")
_INVISIBLE_TRANS: Final[dict[int, int | None]] = str.maketrans("", "", "\u00ad\u200b\u2060\ufeff")
_INVALID_XML_CHAR_RE: Final[re.Pattern[str]] = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]"
)
_STRICT_CALL_CONFIG: Final[ConfigDict] = ConfigDict(strict=True)
_VALIDATE_STRICT_INT: Final[Callable[[object], int]] = TypeAdapter(StrictInt).validate_python

MAX_TEXT_LEN: Final[int] = 1000
MAX_NOTES_LEN: Final[int] = 4000
_MAX_RAW_LEN_MULTIPLIER: Final[int] = 2
_NO_SPACE_AFTER_ASCII: Final[str] = "(-/["
_NO_SPACE_BEFORE_ASCII: Final[str] = "),.;:!?%]"


def _check_xml_chars(text: str) -> None:
    if _INVALID_XML_CHAR_RE.search(text):
        raise ValueError("Text contains characters forbidden in XML 1.0.")


def _sanitize_inline(text: str) -> str:
    _check_xml_chars(text)
    return _TAB_RUN_RE.sub(" ", text.translate(_INVISIBLE_TRANS))


@validate_call(config=_STRICT_CALL_CONFIG)
def validate_xml_text(text: str) -> None:
    """Fail fast when text is not str or contains characters forbidden in XML 1.0."""
    _check_xml_chars(text)


def _format_notes_paragraphs(cleaned: str) -> str:
    return "\n\n".join(
        "\n".join(grp)
        for has_text, grp in groupby((line.strip() for line in cleaned.splitlines()), key=bool)
        if has_text
    )


@validate_call(config=_STRICT_CALL_CONFIG)
def clean_text_lines(value: str, *, keep_blank_lines: bool = False) -> tuple[str, ...]:
    """Validate XML 1.0 safety and normalize invisible chars, tabs, and blank lines into clean lines."""
    cleaned = _sanitize_inline(value)
    if keep_blank_lines:
        return tuple(_format_notes_paragraphs(cleaned).splitlines())
    return tuple(s for line in cleaned.splitlines() if (s := line.strip()))


def _needs_ascii_space(prev_ch: str, next_ch: str) -> bool:
    return (
        prev_ch.isascii()
        and next_ch.isascii()
        and prev_ch not in _NO_SPACE_AFTER_ASCII
        and next_ch not in _NO_SPACE_BEFORE_ASCII
    )


def _format_single_line(cleaned: str) -> str:
    parts = [s for line in cleaned.splitlines() if (s := line.strip())]
    if not parts:
        return ""
    return parts[0] + "".join(
        f" {b}" if _needs_ascii_space(a[-1], b[0]) else b for a, b in pairwise(parts)
    )


def _format_unit_line(cleaned: str) -> str:
    if _LINE_BREAK_RE.search(cleaned):
        raise ValueError("Unit text must be a single-line string.")
    return cleaned.strip()


def _text_validator(
    formatter: Callable[[str], str], *, max_len: int = MAX_TEXT_LEN
) -> BeforeValidator:
    raw_cap = max_len * _MAX_RAW_LEN_MULTIPLIER

    def _validate(value: object) -> object:
        if not isinstance(value, str):
            return value
        if len(value) > raw_cap:
            raise ValueError(f"Raw text exceeds maximum allowed length of {raw_cap} characters.")
        return formatter(_sanitize_inline(value))

    return BeforeValidator(_validate)


def _text_constraints(
    *, max_len: int = MAX_TEXT_LEN, pattern: str | None = None
) -> StringConstraints:
    return StringConstraints(strict=True, min_length=1, max_length=max_len, pattern=pattern)


@validate_call(config=_STRICT_CALL_CONFIG)
def normalize_key(text: str) -> str:
    """Normalize text for duplicate/equality checks using NFKC, stripping, and casefolding."""
    return unicodedata.normalize("NFKC", text).strip().casefold()


@dataclass(frozen=True, slots=True)
class Quota:
    """Build-time minimum character-capacity metadata for annotated payload fields."""

    min_chars: int

    def __post_init__(self) -> None:
        if (
            isinstance(self.min_chars, bool)
            or not isinstance(self.min_chars, int)
            or self.min_chars < 1
        ):
            raise ValueError(f"Quota.min_chars must be an int >= 1, got {self.min_chars!r}.")


type ImmutableSeq[T] = Annotated[Sequence[T], AfterValidator(tuple)]
type SafeText = Annotated[str, _text_constraints(), _text_validator(_format_single_line)]
type NotesText = Annotated[
    str,
    _text_constraints(max_len=MAX_NOTES_LEN),
    _text_validator(_format_notes_paragraphs, max_len=MAX_NOTES_LEN),
]
type AsciiText = Annotated[
    str,
    _text_constraints(pattern=ASCII_PRINTABLE_PATTERN),
    _text_validator(_format_single_line),
]
type UnitText = Annotated[
    str,
    _text_constraints(pattern=_UNIT_TEXT_PATTERN),
    _text_validator(_format_unit_line),
]
type FiniteFloat = Annotated[float, Field(strict=True, allow_inf_nan=False)]
type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]
# Pydantic V2 strict=True still allows bool for int Literals because bool subclasses int (True == 1).
type StrictIntLiteral[T: int] = Annotated[T, BeforeValidator(_VALIDATE_STRICT_INT)]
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
        if self.supports_narrow_pane and not self.supports_split:
            raise ValueError("supports_narrow_pane requires supports_split=True.")
        if not self.renders_header:
            for flag, enabled in (
                ("supports_split", self.supports_split),
                ("supports_takeaway", self.supports_takeaway),
                ("uses_chart_rules", self.uses_chart_rules),
            ):
                if enabled:
                    raise ValueError(f"{flag} requires layout_type='body'.")
        return self

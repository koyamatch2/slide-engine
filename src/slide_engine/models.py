"""Plugin data contract layer defining Pydantic V2 schemas, boundary types, and template specs."""

from __future__ import annotations

import re
import unicodedata
from collections.abc import Sequence
from dataclasses import dataclass
from itertools import groupby, pairwise
from typing import Annotated, Any, Final, Literal, Self

from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    StringConstraints,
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
_UNIT_FORBIDDEN_CHARS: Final[str] = "()（）"
_UNIT_TEXT_PATTERN: Final[str] = f"^[^{_UNIT_FORBIDDEN_CHARS}]+$"
_TAB_RUN_RE: Final[re.Pattern[str]] = re.compile(r"\t+")
_INVISIBLE_TRANS: Final[dict[int, int | None]] = str.maketrans("", "", "\u00ad\u200b\u2060\ufeff")
_INVALID_XML_CHAR_RE: Final[re.Pattern[str]] = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]"
)
_STRICT_CALL_CONFIG: Final[ConfigDict] = ConfigDict(strict=True)


MAX_TEXT_LEN: Final[int] = 1000
MAX_NOTES_LEN: Final[int] = 4000
_MAX_RAW_LEN_MULTIPLIER: Final[int] = 2
_NO_SPACE_AFTER_ASCII: Final[str] = "(-/["
_NO_SPACE_BEFORE_ASCII: Final[str] = "),.;:!?%]"


@validate_call(config=_STRICT_CALL_CONFIG)
def validate_xml_text(text: str) -> None:
    """Fail fast when text is not str or contains characters forbidden in XML 1.0."""
    if _INVALID_XML_CHAR_RE.search(text):
        raise ValueError("Text contains characters forbidden in XML 1.0.")


def _check_raw_str(value: str, max_len: int) -> str:
    raw_cap = max_len * _MAX_RAW_LEN_MULTIPLIER
    if len(value) > raw_cap:
        raise ValueError(f"Raw text exceeds maximum allowed length of {raw_cap} characters.")
    validate_xml_text(value)
    return value


def _clean_lines(value: str, *, keep_blank_lines: bool) -> tuple[str, ...]:
    cleaned = _TAB_RUN_RE.sub(" ", value.translate(_INVISIBLE_TRANS))
    if not keep_blank_lines:
        return tuple(s for line in cleaned.splitlines() if (s := line.strip()))
    blocks = [
        tuple(grp)
        for has_text, grp in groupby((line.strip() for line in cleaned.splitlines()), key=bool)
        if has_text
    ]
    if not blocks:
        return ()
    result: list[str] = list(blocks[0])
    for blk in blocks[1:]:
        result.append("")
        result.extend(blk)
    return tuple(result)


@validate_call(config=_STRICT_CALL_CONFIG)
def clean_text_lines(value: str, *, keep_blank_lines: bool = False) -> tuple[str, ...]:
    """Validate XML 1.0 safety and normalize invisible chars, tabs, and blank lines into clean lines."""
    validate_xml_text(value)
    return _clean_lines(value, keep_blank_lines=keep_blank_lines)


def _needs_ascii_space(prev_ch: str, next_ch: str) -> bool:
    return (
        prev_ch.isascii()
        and next_ch.isascii()
        and prev_ch not in _NO_SPACE_AFTER_ASCII
        and next_ch not in _NO_SPACE_BEFORE_ASCII
    )


def _normalize_single_line(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    parts = _clean_lines(_check_raw_str(value, MAX_TEXT_LEN), keep_blank_lines=False)
    if not parts:
        return ""
    return parts[0] + "".join(
        f" {b}" if _needs_ascii_space(a[-1], b[0]) else b for a, b in pairwise(parts)
    )


def _normalize_notes(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    return "\n".join(_clean_lines(_check_raw_str(value, MAX_NOTES_LEN), keep_blank_lines=True))


def _normalize_unit(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    _check_raw_str(value, MAX_TEXT_LEN)
    if value.splitlines() != value.splitlines(keepends=True):
        raise ValueError("Unit text must be a single-line string.")
    parts = _clean_lines(value, keep_blank_lines=False)
    return parts[0] if parts else ""


@validate_call(config=_STRICT_CALL_CONFIG)
def normalize_key(text: str) -> str:
    """Normalize text for duplicate/equality checks using NFKC, stripping, and casefolding."""
    return unicodedata.normalize("NFKC", text).strip().casefold()


def _require_strict_int(value: Any) -> Any:
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValueError("Expected strict integer (bool and float are not allowed).")
    return value


@dataclass(frozen=True, slots=True)
class Quota:
    """Build-time minimum character-capacity metadata for annotated payload fields."""

    min_chars: int


type ImmutableSeq[T] = Annotated[Sequence[T], AfterValidator(tuple)]
type SafeText = Annotated[
    str,
    StringConstraints(strict=True, min_length=1, max_length=MAX_TEXT_LEN),
    BeforeValidator(_normalize_single_line),
]
type NotesText = Annotated[
    str,
    StringConstraints(strict=True, min_length=1, max_length=MAX_NOTES_LEN),
    BeforeValidator(_normalize_notes),
]
type AsciiText = Annotated[
    str,
    StringConstraints(
        strict=True,
        min_length=1,
        max_length=MAX_TEXT_LEN,
        pattern=ASCII_PRINTABLE_PATTERN,
    ),
    BeforeValidator(_normalize_single_line),
]
type UnitText = Annotated[
    str,
    StringConstraints(
        strict=True,
        min_length=1,
        max_length=MAX_TEXT_LEN,
        pattern=_UNIT_TEXT_PATTERN,
    ),
    BeforeValidator(_normalize_unit),
]
type FiniteFloat = Annotated[float, Field(strict=True, allow_inf_nan=False)]
type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]
# Pydantic V2 strict=True still allows bool for int Literals because bool subclasses int (True == 1).
type StrictIntLiteral[T: int] = Annotated[T, BeforeValidator(_require_strict_int)]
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

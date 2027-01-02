"""Plugin data contract layer defining Pydantic V2 schemas, boundary types, and template specs."""

import inspect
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
    "normalize_key",
    "normalize_notes_lines",
    "validate_xml_text",
]

ASCII_PRINTABLE_PATTERN: Final[str] = r"^[\x20-\x7e]+$"
_XML_LINE_BREAKS: Final[str] = r"\r\n\u0085\u2028\u2029"
_UNIT_TEXT_PATTERN: Final[str] = rf"^[^()（）{_XML_LINE_BREAKS}]+$"
_TAB_RUN_RE: Final[re.Pattern[str]] = re.compile(r"\t+")
_INVISIBLE_TRANS: Final[dict[int, int | None]] = str.maketrans("", "", "\u00ad\u200b\u2060\ufeff")
_INVALID_XML_CHAR_RE: Final[re.Pattern[str]] = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x84\x86-\x9f"
    r"\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069"
    r"\ud800-\udfff\ufffe\uffff]"
)
_VALIDATE_STRICT_INT: Final[Callable[[object], int]] = TypeAdapter(StrictInt).validate_python

MAX_TEXT_LEN: Final[int] = 1000
MAX_NOTES_LEN: Final[int] = 4000
_MAX_RAW_LEN_MULTIPLIER: Final[int] = 2
_WIDE_EAW: Final[frozenset[str]] = frozenset({"W", "F"})


def validate_xml_text(text: str) -> None:
    """Fail fast when text is not str or contains XML 1.0 forbidden or unsafe control chars."""
    if not isinstance(text, str):
        raise ValueError(f"Expected str, got {type(text).__name__}.")
    if _INVALID_XML_CHAR_RE.search(text):
        raise ValueError(
            "Text contains characters forbidden in XML 1.0 or unsafe control characters."
        )


def _sanitize_inline(text: str) -> str:
    validate_xml_text(text)
    return _TAB_RUN_RE.sub(" ", text.translate(_INVISIBLE_TRANS))


def normalize_notes_lines(value: str) -> tuple[str, ...]:
    """Validate XML safety and normalize speaker notes into lines with single blank separators."""
    lines: list[str] = []
    for has_text, grp in groupby(
        (line.strip() for line in _sanitize_inline(value).splitlines()), key=bool
    ):
        if has_text:
            if lines:
                lines.append("")
            lines.extend(grp)
    return tuple(lines)


def _format_single_line(cleaned: str) -> str:
    parts = [s for line in cleaned.splitlines() if (s := line.strip())]
    if not parts:
        return ""
    result = [parts[0]]
    for prev, nxt in pairwise(parts):
        if (
            unicodedata.east_asian_width(prev[-1]) not in _WIDE_EAW
            and unicodedata.east_asian_width(nxt[0]) not in _WIDE_EAW
        ):
            result.append(" ")
        result.append(nxt)
    return "".join(result)


def _text_validator(
    formatter: Callable[[str], str],
    *,
    max_len: int = MAX_TEXT_LEN,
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
    *,
    max_len: int = MAX_TEXT_LEN,
    pattern: str | None = None,
    strip_whitespace: bool = False,
) -> StringConstraints:
    return StringConstraints(
        strict=True,
        min_length=1,
        max_length=max_len,
        pattern=pattern,
        strip_whitespace=strip_whitespace,
    )


def normalize_key(text: str) -> str:
    """Normalize text for duplicate/equality checks via invisible stripping, NFKC, whitespace collapse, and casefold."""
    if not isinstance(text, str):
        raise ValueError(f"Expected str, got {type(text).__name__}.")
    raw = text.translate(_INVISIBLE_TRANS)
    return " ".join(unicodedata.normalize("NFKC", raw).split()).casefold()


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
    _text_validator(lambda s: "\n".join(normalize_notes_lines(s)), max_len=MAX_NOTES_LEN),
]
type AsciiText = Annotated[
    str,
    _text_constraints(pattern=ASCII_PRINTABLE_PATTERN, strip_whitespace=True),
]
type UnitText = Annotated[
    str,
    _text_constraints(pattern=_UNIT_TEXT_PATTERN),
    _text_validator(lambda s: s.strip(" ")),
]
type FiniteFloat = Annotated[float, Field(strict=True, allow_inf_nan=False)]
type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]
# Pydantic V2 strict=True still allows bool for int Literals because bool subclasses int (True == 1).
type StrictIntLiteral[T: int] = Annotated[T, BeforeValidator(_VALIDATE_STRICT_INT)]
type SlideLayoutType = Literal["cover", "section", "body"]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields, type coercion, and non-finite floats."""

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
        if (
            self.payload_type is BasePayload
            or inspect.isabstract(self.payload_type)
            or not self.payload_type.model_fields
        ):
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
                    raise ValueError(f"{flag} requires renders_header=True.")
        return self

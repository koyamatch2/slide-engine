"""Plugin data contract layer defining Pydantic V2 schemas, boundary types, and template specs."""

from __future__ import annotations

import re
from collections.abc import Iterable, Sequence
from pathlib import Path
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
    "discover_core_files",
    "natural_sort_key",
]

ASCII_PRINTABLE_PATTERN: Final[str] = r"^[\x20-\x7e]+$"
UNIT_TEXT_PATTERN: Final[str] = r"^[^()（）]+$"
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


def discover_core_files(paths: Iterable[Path], *, prefix: str) -> dict[str, Path]:
    """Sort numbered template files, validate positive numeric IDs, and reject numeric duplicates."""
    seen_nums: dict[int, str] = {}
    discovered: dict[str, Path] = {}
    for file_path in sorted(paths, key=lambda p: (natural_sort_key(p), p.name)):
        suffix = file_path.stem.removeprefix(prefix)
        if (
            not file_path.stem.startswith(prefix)
            or not (suffix.isascii() and suffix.isdigit())
            or (num_id := int(suffix)) <= 0
        ):
            raise ValueError(
                f"Invalid filename '{file_path.name}': expected '{prefix}<id>' with positive numeric ID."
            )
        if prev_name := seen_nums.get(num_id):
            raise ValueError(
                f"Duplicate numeric ID {num_id}: '{prev_name}' and '{file_path.name}'."
            )
        seen_nums[num_id] = file_path.name
        discovered[f"CORE-{suffix}"] = file_path
    return discovered


MAX_TEXT_LEN: Final[int] = 1000
MAX_NOTES_LEN: Final[int] = 4000


def _clean_text_lines(value: str) -> list[str]:
    if _INVALID_XML_CHAR_RE.search(value):
        raise ValueError("Text contains characters forbidden in XML 1.0.")
    return [
        stripped for line in value.splitlines() if (stripped := _TAB_RUN_RE.sub(" ", line).strip())
    ]


def _normalize_line_breaks(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    parts = _clean_text_lines(value)
    if not parts:
        return ""
    merged = [parts[0]]
    for part in parts[1:]:
        if merged[-1][-1].isascii() and part[0].isascii():
            merged.append(" ")
        merged.append(part)
    return "".join(merged)


def _normalize_notes(value: Any) -> Any:
    if not isinstance(value, str):
        return value
    return "\n".join(_clean_text_lines(value))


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


type ImmutableSeq[T] = Annotated[Sequence[T], AfterValidator(tuple)]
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
type StrictIntLiteral[T] = Annotated[T, BeforeValidator(_reject_bool)]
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
    supports_split: bool = True
    supports_narrow_pane: bool = False
    supports_takeaway: bool = False
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    prompt_rules: ImmutableSeq[SafeText] = ()

    @model_validator(mode="after")
    def _validate_spec_contracts(self) -> Self:
        """Enforce structural consistency on declared plugin metadata."""
        if not self.payload_type.model_fields:
            raise ValueError("payload_type must be a concrete BasePayload subclass with fields.")
        if self.supports_split and not self.renders_header:
            raise ValueError("supports_split requires renders_header=True.")
        if self.supports_narrow_pane and not self.supports_split:
            raise ValueError("supports_narrow_pane requires supports_split=True.")
        if self.supports_takeaway and not self.renders_header:
            raise ValueError("supports_takeaway requires renders_header=True.")
        if (self.layout_type == "body") != self.renders_header:
            raise ValueError(
                f"layout_type={self.layout_type!r} requires "
                f"renders_header={self.layout_type == 'body'}."
            )
        return self

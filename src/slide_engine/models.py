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
    ConfigDict,
    Field,
    SerializeAsAny,
    StringConstraints,
    ValidationError,
    ValidationInfo,
    field_validator,
    model_validator,
)

from slide_engine.core_base import natural_sort_key

MAX_SLIDES_PER_DECK: Final[int] = 100
MAX_TEXT_LEN: Final[int] = 1000
_MIN_SUMMARY_JA_LEN: Final[int] = 5

type SafeText = Annotated[str, StringConstraints(strip_whitespace=True, max_length=MAX_TEXT_LEN)]
type ThemeName = Annotated[
    str,
    StringConstraints(
        strip_whitespace=True,
        min_length=1,
        max_length=MAX_TEXT_LEN,
        pattern=r"^[a-zA-Z0-9_-]+$",
    ),
]
type SlideLayoutType = Literal["cover", "agenda", "body"]


def _freeze_value(value: Any) -> Any:
    """Recursively convert mappings and sequences into standard read-only containers."""
    match value:
        case Mapping():
            return MappingProxyType({k: _freeze_value(v) for k, v in value.items()})
        case list() | tuple():
            return tuple(_freeze_value(item) for item in value)
        case _:
            return value


type FrozenSample = Annotated[Mapping[str, Any], AfterValidator(_freeze_value)]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""


def _assert_schema_strings_use_safe_text(node: Any, ctx: str) -> None:
    """Verify every non-Literal string schema node enforces SafeText (maxLength == MAX_TEXT_LEN)."""
    if isinstance(node, Mapping):
        if node.get("type") == "string" and "enum" not in node and "const" not in node:
            if node.get("maxLength") != MAX_TEXT_LEN:
                raise ValueError(
                    f"String field at '{ctx}' must use SafeText (maxLength={MAX_TEXT_LEN}), "
                    f"got maxLength={node.get('maxLength')!r}."
                )
        for k, v in node.items():
            _assert_schema_strings_use_safe_text(v, f"{ctx}.{k}")
    elif isinstance(node, Sequence) and not isinstance(node, (str, bytes)):
        for idx, item in enumerate(node):
            _assert_schema_strings_use_safe_text(item, f"{ctx}[{idx}]")


def _validate_spec_samples(spec: TemplateSpec) -> None:
    """Verify sample payloads pass schema validation and invalid samples fail with a single error."""
    spec.payload_type.model_validate(spec.sample_payload)
    if spec.secondary_sample_payload is not None:
        spec.payload_type.model_validate(spec.secondary_sample_payload)
    for idx, inv in enumerate(spec.invalid_sample_payloads):
        try:
            spec.payload_type.model_validate(inv)
        except ValidationError as exc:
            if len(exc.errors()) != 1:
                raise ValueError(
                    f"invalid_sample_payloads[{idx}] must violate exactly 1 constraint, "
                    f"got {len(exc.errors())}."
                ) from exc
        else:
            raise ValueError(f"invalid_sample_payloads[{idx}] unexpectedly passed validation.")


class TemplateSpec(StrictModel):
    """Declarative specification and verification metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: str
    summary_ja: str
    sample_payload: FrozenSample
    supports_split: bool = True
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    secondary_sample_payload: FrozenSample | None = None
    secondary_mode_label: str | None = None
    invalid_sample_payloads: Annotated[Sequence[FrozenSample], AfterValidator(tuple)] = ()

    @model_validator(mode="after")
    def _validate_spec_contracts(self) -> Self:
        """Enforce plugin governance contracts at TemplateSpec definition time."""
        if self.payload_type is BasePayload or not issubclass(self.payload_type, BasePayload):
            raise ValueError("payload_type must be a concrete BasePayload subclass.")
        ja_text = self.summary_ja.strip()
        if len(ja_text) < _MIN_SUMMARY_JA_LEN or not any(
            "\u3040" <= ch <= "\u30ff" or "\u4e00" <= ch <= "\u9fff" for ch in ja_text
        ):
            raise ValueError("summary_ja must contain a descriptive Japanese summary.")
        _assert_schema_strings_use_safe_text(
            self.payload_type.model_json_schema(), self.payload_type.__name__
        )
        _validate_spec_samples(self)
        return self


_SPLIT_PAIRING_ERROR: Final[str] = (
    "Both 'right_template_id' and 'right_payload' must be provided together for split layout."
)


def _resolve_pane(template_id: str, raw_payload: Any) -> BasePayload:
    """Validate a pane's template ID and coerce its payload to the registered schema."""
    spec = get_template_registry().get(template_id)
    if spec is None:
        raise ValueError(f"Unknown template_id: '{template_id}'.")
    if isinstance(raw_payload, spec.payload_type):
        return raw_payload
    return spec.payload_type.model_validate(raw_payload)


def _coerce_pane_field(tid_key: str, value: Any, info: ValidationInfo) -> Any:
    """Coerce pane payload when its template_id is valid, preserving upstream field error locs."""
    if value is None:
        return None
    tid = info.data.get(tid_key)
    if not isinstance(tid, str):
        # Upstream tid_key failed validation (absent from info.data) or right_template_id is None
        # (caught uniformly by _validate_split_layout); return placeholder to avoid secondary errors.
        return BasePayload()
    return _resolve_pane(tid, value)


class SlideDefinition(StrictModel):
    """Complete specification for a single presentation slide."""

    template_id: SafeText
    title: SafeText = Field(
        default="",
        description="スライドメインタイトル (20pt, 1〜2行、端的な結論)",
    )
    subtitle: SafeText | None = Field(
        default=None,
        description="カテゴリ・トラッカー表示 (10pt, 英大文字推奨)",
    )
    lead_text: SafeText | None = Field(
        default=None,
        description="要約・示唆リード文 (10.5pt, 1行厳守)",
    )
    payload: SerializeAsAny[BasePayload]
    right_template_id: SafeText | None = None
    right_payload: SerializeAsAny[BasePayload] | None = None
    split_ratio: float = Field(default=0.5, ge=0.25, le=0.75)

    @field_validator("payload", mode="before")
    @classmethod
    def _validate_left_payload(cls, value: Any, info: ValidationInfo) -> Any:
        """Resolve primary payload with field-scoped error locations."""
        return _coerce_pane_field("template_id", value, info)

    @field_validator("right_payload", mode="before")
    @classmethod
    def _validate_right_payload(cls, value: Any, info: ValidationInfo) -> Any:
        """Resolve optional secondary payload with field-scoped error locations."""
        return _coerce_pane_field("right_template_id", value, info)

    @model_validator(mode="after")
    def _validate_split_layout(self) -> Self:
        """Enforce paired split fields and verify split capability across both panes."""
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError(_SPLIT_PAIRING_ERROR)
        if self.right_template_id is not None:
            registry = get_template_registry()
            for pane_tid in (self.template_id, self.right_template_id):
                if not registry[pane_tid].supports_split:
                    raise ValueError(f"Template '{pane_tid}' does not support horizontal split.")
        return self


class PresentationDeck(StrictModel):
    """Root model for an entire presentation deck."""

    theme_name: ThemeName = Field(default="corporate_blue")
    slides: list[SlideDefinition] = Field(min_length=1, max_length=MAX_SLIDES_PER_DECK)


@cache
def get_template_registry() -> Mapping[str, TemplateSpec]:
    """Lazily discover and return an immutable mapping of all template plugin specifications."""
    registry: dict[str, TemplateSpec] = {}
    for file_path in sorted(
        Path(__file__).resolve().parent.glob("render_core_*.py"),
        key=natural_sort_key,
    ):
        module_name = file_path.stem
        suffix = module_name.removeprefix("render_core_").upper()
        if not suffix.isdigit() or int(suffix) <= 0:
            raise ValueError(f"Invalid or forbidden template module number in '{module_name}'.")
        template_id = f"CORE-{suffix}"
        try:
            mod = importlib.import_module(f"slide_engine.{module_name}")
        except Exception as exc:
            raise RuntimeError(f"Failed to import template module '{module_name}': {exc}") from exc
        spec = getattr(mod, "SPEC", None)
        if not isinstance(spec, TemplateSpec):
            raise ValueError(
                f"Module '{module_name}' must export a valid 'SPEC: TemplateSpec' attribute."
            )
        if spec.payload_type is BasePayload or spec.payload_type.__module__ != mod.__name__:
            raise ValueError(
                f"Module '{module_name}' SPEC.payload_type must be a concrete BasePayload defined in '{mod.__name__}'."
            )
        registry[template_id] = spec
    return MappingProxyType(registry)

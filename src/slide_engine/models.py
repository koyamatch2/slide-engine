"""Data contract layer defining Pydantic V2 schemas, boundary types, and plugin specifications."""

from __future__ import annotations

import copy
import importlib
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Annotated, Any, Final, Literal, NoReturn

from pydantic import (
    BaseModel,
    ConfigDict,
    Field,
    SerializeAsAny,
    StringConstraints,
    ValidationInfo,
    field_validator,
    model_validator,
)

from slide_engine.core_base import natural_sort_key

MAX_SLIDES_PER_DECK: Final[int] = 100
MAX_TEXT_LEN: Final[int] = 1000

SafeText = Annotated[str, StringConstraints(strip_whitespace=True, max_length=MAX_TEXT_LEN)]
ThemeName = Annotated[
    str,
    StringConstraints(
        strip_whitespace=True,
        min_length=1,
        max_length=MAX_TEXT_LEN,
        pattern=r"^[a-zA-Z0-9_-]+$",
    ),
]
SlideLayoutType = Literal["cover", "agenda", "body"]


def _reject_mutation(*_args: object, **_kwargs: object) -> NoReturn:
    """Raise TypeError when attempting to mutate frozen specification data."""
    raise TypeError("TemplateSpec sample payloads are immutable.")


class _FrozenList(list[Any]):
    """Read-only list subclass preserving list compatibility while blocking mutation."""

    __setitem__ = __delitem__ = append = clear = extend = _reject_mutation
    insert = pop = remove = reverse = sort = __iadd__ = __imul__ = _reject_mutation

    def __deepcopy__(self, memo: dict[int, Any]) -> list[Any]:
        return [copy.deepcopy(item, memo) for item in self]


class _FrozenDict(dict[str, Any]):
    """Read-only dict subclass preserving dict compatibility while blocking mutation."""

    __setitem__ = __delitem__ = clear = pop = popitem = _reject_mutation
    setdefault = update = __ior__ = _reject_mutation

    def __deepcopy__(self, memo: dict[int, Any]) -> dict[str, Any]:
        return {k: copy.deepcopy(v, memo) for k, v in self.items()}


def _freeze_value(value: Any) -> Any:
    """Recursively convert dicts and lists into read-only containers."""
    if isinstance(value, dict):
        return _FrozenDict({k: _freeze_value(v) for k, v in value.items()})
    if isinstance(value, (list, tuple)):
        return _FrozenList(_freeze_value(item) for item in value)
    return value


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""


@dataclass(frozen=True, kw_only=True)
class TemplateSpec:
    """Declarative specification and verification metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: str
    summary_ja: str
    sample_payload: dict[str, Any]
    supports_split: bool = True
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    secondary_sample_payload: dict[str, Any] | None = None
    secondary_mode_label: str | None = None
    invalid_sample_payloads: Sequence[dict[str, Any]] = ()

    def __post_init__(self) -> None:
        if not issubclass(self.payload_type, BasePayload):
            raise TypeError("payload_type must be a BasePayload subclass.")
        object.__setattr__(self, "sample_payload", _freeze_value(self.sample_payload))
        if self.secondary_sample_payload is not None:
            object.__setattr__(
                self, "secondary_sample_payload", _freeze_value(self.secondary_sample_payload)
            )
        object.__setattr__(
            self,
            "invalid_sample_payloads",
            tuple(_freeze_value(item) for item in self.invalid_sample_payloads),
        )


def _resolve_pane(template_id: str, raw_payload: Any, *, require_split: bool) -> BasePayload:
    """Validate a pane's template ID and coerce its payload to the registered schema."""
    spec = get_template_registry().get(template_id)
    if spec is None:
        raise ValueError(f"Unknown template_id: '{template_id}'.")
    if require_split and not spec.supports_split:
        raise ValueError(f"Template '{template_id}' does not support horizontal split.")
    if isinstance(raw_payload, spec.payload_type):
        return raw_payload
    return spec.payload_type.model_validate(raw_payload)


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
        """Resolve primary payload with field-scoped error locations after template_id validation."""
        tid = info.data.get("template_id")
        if not isinstance(tid, str):
            return BasePayload()
        return _resolve_pane(tid, value, require_split=False)

    @field_validator("right_payload", mode="before")
    @classmethod
    def _validate_right_payload(cls, value: Any, info: ValidationInfo) -> Any:
        """Resolve optional secondary payload with field-scoped error locations."""
        if value is None:
            return None
        if "right_template_id" not in info.data:
            return BasePayload()
        right_tid = info.data["right_template_id"]
        if right_tid is None:
            raise ValueError(
                "Both 'right_template_id' and 'right_payload' must be provided together for split layout."
            )
        return _resolve_pane(right_tid, value, require_split=True)

    @model_validator(mode="after")
    def _validate_split_pairing(self) -> SlideDefinition:
        """Enforce paired split fields and verify primary template split support."""
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError(
                "Both 'right_template_id' and 'right_payload' must be provided together for split layout."
            )
        if self.right_template_id is not None:
            spec = get_template_registry()[self.template_id]
            if not spec.supports_split:
                raise ValueError(
                    f"Template '{self.template_id}' does not support horizontal split."
                )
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
        template_id = f"CORE-{module_name.removeprefix('render_core_').upper()}"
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

"""Data contract layer defining Pydantic V2 schemas, boundary types, and plugin specifications."""

from __future__ import annotations

import importlib
import types
from collections.abc import Iterable, Iterator, Mapping, Sequence
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Annotated, Any, Final, Literal, Self, TypeAliasType, Union, get_args, get_origin

from annotated_types import MaxLen, MinLen
from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    ConfigDict,
    Field,
    SerializeAsAny,
    StringConstraints,
    ValidationError,
    ValidationInfo,
    field_validator,
    model_validator,
)
from pydantic.fields import FieldInfo

from slide_engine.core_base import natural_sort_key

__all__ = [
    "MAX_SLIDES_PER_DECK",
    "MAX_TEXT_LEN",
    "BasePayload",
    "FiniteFloat",
    "FrozenSample",
    "PresentationDeck",
    "SafeText",
    "SlideDefinition",
    "SlideLayoutType",
    "StrictModel",
    "TemplateSpec",
    "ThemeName",
    "extract_literal_choices",
    "get_template_registry",
    "iter_annotation_targets",
    "iter_type_nodes",
    "thaw_data",
    "unwrap_model_type",
]

MAX_SLIDES_PER_DECK: Final[int] = 100
MAX_TEXT_LEN: Final[int] = 1000


def _normalize_line_breaks(value: Any) -> Any:
    return " ".join(value.splitlines()).strip() if isinstance(value, str) else value


def _reject_bool_float(value: Any) -> Any:
    if isinstance(value, bool):
        raise ValueError("Boolean value is not valid for a numeric float field.")
    return value


type SafeText = Annotated[
    str,
    BeforeValidator(_normalize_line_breaks),
    StringConstraints(min_length=1, max_length=MAX_TEXT_LEN),
]
type FiniteFloat = Annotated[float, BeforeValidator(_reject_bool_float)]
type _SummaryJa = Annotated[
    SafeText,
    StringConstraints(min_length=5, pattern=r"[\u3040-\u30ff\u4e00-\u9fff]"),
]
type ThemeName = Annotated[SafeText, StringConstraints(pattern=r"^[a-zA-Z0-9_-]+$")]
type SlideLayoutType = Literal["cover", "agenda", "body"]


def _repack_containers(value: Any, *, freeze: bool) -> Any:
    if isinstance(value, Mapping):
        cls = MappingProxyType if freeze else dict
        return cls({k: _repack_containers(v, freeze=freeze) for k, v in value.items()})
    if isinstance(value, (list, tuple)):
        seq_cls = tuple if freeze else list
        return seq_cls(_repack_containers(v, freeze=freeze) for v in value)
    return value


def _freeze_value(value: Any) -> Any:
    """Recursively convert mappings and sequences into standard read-only containers."""
    return _repack_containers(value, freeze=True)


def thaw_data(value: Any) -> Any:
    """Recursively convert read-only mappings and sequences into mutable dicts and lists."""
    return _repack_containers(value, freeze=False)


type FrozenSample = Annotated[Mapping[str, Any], AfterValidator(_freeze_value)]


class StrictModel(BaseModel):
    """Immutable strict base model forbidding extra fields and non-finite floats."""

    model_config = ConfigDict(extra="forbid", frozen=True, allow_inf_nan=False)


class BasePayload(StrictModel):
    """Base contract for all template plugin payload schemas."""


_UNION_ORIGINS: Final[tuple[Any, ...]] = (types.UnionType, Union)
_CONTAINER_ORIGINS: Final[tuple[Any, ...]] = (list, Sequence, tuple, set, dict, Mapping)


def iter_type_nodes(annotation: Any) -> Iterator[Any]:
    """Traverse PEP 695 TypeAliasType, Annotated, unions, and containers, yielding nodes."""
    if isinstance(annotation, TypeAliasType):
        yield from iter_type_nodes(annotation.__value__)
    elif (origin := get_origin(annotation)) is Annotated:
        yield annotation
        yield from iter_type_nodes(get_args(annotation)[0])
    elif origin in (*_UNION_ORIGINS, *_CONTAINER_ORIGINS):
        for arg in get_args(annotation):
            if arg is not type(None) and arg is not Ellipsis:
                yield from iter_type_nodes(arg)
    else:
        yield annotation


def iter_annotation_targets(annotation: Any) -> Iterator[Any]:
    """Yield unwrapped type targets across PEP 695 TypeAliasType, Annotated, unions, and containers."""
    return (n for n in iter_type_nodes(annotation) if get_origin(n) is not Annotated)


def unwrap_model_type(annotation: Any) -> type[BasePayload] | None:
    """Extract a BasePayload subclass from an annotation if present."""
    return next(
        (
            t
            for t in iter_annotation_targets(annotation)
            if isinstance(t, type) and issubclass(t, BasePayload)
        ),
        None,
    )


def extract_literal_choices(annotation: Any) -> tuple[Any, ...]:
    """Extract all Literal choice values from an annotation."""
    return tuple(
        val
        for target in iter_annotation_targets(annotation)
        if get_origin(target) is Literal
        for val in get_args(target)
    )


def _flatten_metadata(items: Iterable[Any]) -> tuple[Any, ...]:
    expanded: list[Any] = []
    for item in items:
        if isinstance(item, FieldInfo):
            expanded.extend(item.metadata)
        else:
            expanded.append(item)
    return tuple(expanded)


def _collect_length_bounds(meta: Sequence[Any]) -> tuple[list[int], list[int]]:
    mins: list[int] = []
    maxs: list[int] = []
    for item in meta:
        if isinstance(item, MinLen):
            mins.append(item.min_length)
        elif isinstance(item, MaxLen):
            maxs.append(item.max_length)
        elif isinstance(item, StringConstraints):
            if item.min_length is not None:
                mins.append(item.min_length)
            if item.max_length is not None:
                maxs.append(item.max_length)
    return mins, maxs


def _validate_safetext_branch(meta: Sequence[Any], field_label: str) -> None:
    has_normalizer = any(
        isinstance(m, BeforeValidator) and m.func is _normalize_line_breaks for m in meta
    )
    if not has_normalizer:
        raise ValueError(f"{field_label}: non-Literal string fields must use SafeText.")
    mins, maxs = _collect_length_bounds(meta)
    eff_min = max(mins, default=0)
    eff_max = min(maxs, default=None)
    if not (1 <= eff_min <= MAX_TEXT_LEN) or eff_max != MAX_TEXT_LEN:
        raise ValueError(
            f"{field_label}: SafeText requires 1 <= min_length <= {MAX_TEXT_LEN} "
            f"and max_length == {MAX_TEXT_LEN}."
        )


def _validate_leaf_annotation(
    ann: Any, branch_meta: tuple[Any, ...], field_label: str, visited: set[type[BaseModel]]
) -> None:
    if ann is str:
        _validate_safetext_branch(branch_meta, field_label)
    elif isinstance(ann, type) and issubclass(ann, BaseModel):
        if not issubclass(ann, StrictModel):
            raise ValueError(
                f"{field_label}: nested model {ann.__name__} must subclass StrictModel."
            )
        _assert_payload_type_contracts(ann, visited)


def _validate_annotation_branch(
    ann: Any, branch_meta: tuple[Any, ...], field_label: str, visited: set[type[BaseModel]]
) -> None:
    if isinstance(ann, TypeAliasType):
        _validate_annotation_branch(ann.__value__, branch_meta, field_label, visited)
        return
    origin = get_origin(ann)
    if origin is Annotated:
        args = get_args(ann)
        combined = (*branch_meta, *_flatten_metadata(args[1:]))
        _validate_annotation_branch(args[0], combined, field_label, visited)
        return
    if origin in (*_UNION_ORIGINS, *_CONTAINER_ORIGINS):
        child_meta = branch_meta if origin in _UNION_ORIGINS else ()
        for arg in get_args(ann):
            if arg is not type(None) and arg is not Ellipsis:
                _validate_annotation_branch(arg, child_meta, field_label, visited)
        return
    _validate_leaf_annotation(ann, branch_meta, field_label, visited)


def _assert_payload_type_contracts(
    model_cls: type[BaseModel], visited: set[type[BaseModel]] | None = None
) -> None:
    """Verify StrictModel inheritance and SafeText origin/bounds across reachable fields."""
    seen = set() if visited is None else visited
    if model_cls in seen:
        return
    if not issubclass(model_cls, StrictModel):
        raise ValueError(f"Model '{model_cls.__name__}' must subclass StrictModel.")
    seen.add(model_cls)
    for name, field_info in model_cls.model_fields.items():
        _validate_annotation_branch(
            field_info.annotation,
            _flatten_metadata(field_info.metadata),
            f"{model_cls.__name__}.{name}",
            seen,
        )


def _assert_invalid_samples(
    payload_type: type[BasePayload], samples: Sequence[FrozenSample]
) -> None:
    """Verify every declared invalid sample raises ValidationError with exactly one violation."""
    for idx, inv in enumerate(samples):
        try:
            payload_type.model_validate(inv)
        except ValidationError as exc:
            if len(exc.errors()) != 1:
                raise ValueError(
                    f"invalid_sample_payloads[{idx}] must violate 1 constraint, got {len(exc.errors())}."
                ) from exc
        else:
            raise ValueError(f"invalid_sample_payloads[{idx}] unexpectedly passed validation.")


class TemplateSpec(StrictModel):
    """Declarative specification and verification metadata for a template plugin."""

    payload_type: type[BasePayload]
    description: SafeText
    summary_ja: _SummaryJa
    sample_payload: FrozenSample
    supports_split: bool = True
    renders_header: bool = True
    layout_type: SlideLayoutType = "body"
    secondary_sample_payload: FrozenSample | None = None
    secondary_mode_label: SafeText | None = None
    invalid_sample_payloads: Annotated[Sequence[FrozenSample], AfterValidator(tuple)] = ()

    @model_validator(mode="after")
    def _validate_spec_contracts(self) -> Self:
        """Enforce plugin governance contracts at TemplateSpec definition time."""
        if not self.payload_type.model_fields:
            raise ValueError("payload_type must be a concrete BasePayload subclass with fields.")
        if self.secondary_sample_payload == self.sample_payload:
            raise ValueError("secondary_sample_payload must differ from sample_payload.")
        if (
            not self.supports_split
            and self.secondary_sample_payload is not None
            and not self.secondary_mode_label
        ):
            raise ValueError(
                "Non-split templates with secondary_sample_payload require secondary_mode_label."
            )
        _assert_payload_type_contracts(self.payload_type)
        for sample in (self.sample_payload, self.secondary_sample_payload):
            if sample is not None:
                self.payload_type.model_validate(sample)
        _assert_invalid_samples(self.payload_type, self.invalid_sample_payloads)
        return self


class SlideDefinition(StrictModel):
    """Complete specification for a single presentation slide."""

    template_id: SafeText
    title: SafeText | None = Field(
        default=None, description="スライドメインタイトル (20pt, 1〜2行、端的な結論)"
    )
    subtitle: SafeText | None = Field(
        default=None, description="カテゴリ・トラッカー表示 (10pt, 英大文字推奨)"
    )
    lead_text: SafeText | None = Field(
        default=None, description="要約・示唆リード文 (10.5pt, 1行厳守)"
    )
    payload: SerializeAsAny[BasePayload]
    right_template_id: SafeText | None = None
    right_payload: SerializeAsAny[BasePayload] | None = None

    @field_validator("payload", "right_payload", mode="before")
    @classmethod
    def _coerce_pane_payload(cls, value: Any, info: ValidationInfo) -> Any:
        """Validate pane template_id and coerce payload to the registered schema."""
        if value is None:
            return None
        tid_key = "template_id" if info.field_name == "payload" else "right_template_id"
        if not isinstance(tid := info.data.get(tid_key), str):
            raise ValueError(f"Missing or invalid string '{tid_key}' for '{info.field_name}'.")
        if (spec := get_template_registry().get(tid)) is None:
            raise ValueError(f"Unknown template_id: '{tid}'.")
        return (
            value
            if isinstance(value, spec.payload_type)
            else spec.payload_type.model_validate(value)
        )

    @model_validator(mode="after")
    def _validate_slide_layout(self) -> Self:
        """Enforce header suppression, paired split fields, and split capability."""
        registry = get_template_registry()
        if not registry[self.template_id].renders_header and any(
            v is not None for v in (self.title, self.subtitle, self.lead_text)
        ):
            raise ValueError(f"Template '{self.template_id}' forbids title/subtitle/lead_text.")
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError("'right_template_id' and 'right_payload' must be paired.")
        if self.right_template_id is not None:
            for tid in (self.template_id, self.right_template_id):
                if not registry[tid].supports_split:
                    raise ValueError(f"Template '{tid}' does not support horizontal split.")
        return self


class PresentationDeck(StrictModel):
    """Root model for an entire presentation deck."""

    theme_name: ThemeName = Field(default="corporate_blue")
    slides: list[SlideDefinition] = Field(min_length=1, max_length=MAX_SLIDES_PER_DECK)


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

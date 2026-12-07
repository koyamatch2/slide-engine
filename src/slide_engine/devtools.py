"""Development tool for reverse-calculating field rules and synchronizing derived artifacts."""

from __future__ import annotations

import io
import json
import math
import re
import sys
import types
import unicodedata
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import asdict, dataclass, replace
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import (
    Annotated,
    Any,
    Final,
    Literal,
    TypeAliasType,
    Union,
    get_args,
    get_origin,
)

from pydantic import BaseModel, ValidationError

from slide_engine.controller import (
    SPLIT_RATIO_WEIGHTS,
    CliUsageError,
    PresentationDeck,
    SlideDefinition,
    SplitRatio,
    StrictArgumentParser,
    build_dynamic_dispatch_table,
    format_deck_load_error,
    format_engine_error,
    generate_presentation,
    get_template_registry,
    load_deck_bounded,
    render_standard_frame,
)
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    SlideMaster,
    add_clean_slide,
    create_presentation,
    observe_layout,
)
from slide_engine.core_charts import CHART_PROMPT_RULES
from slide_engine.models import (
    ASCII_PRINTABLE_PATTERN,
    MAX_TEXT_LEN,
    BasePayload,
    TemplateSpec,
    discover_core_files,
    natural_sort_key,
)

__all__ = [
    "FieldCapacity",
    "FieldLimit",
    "LayoutMode",
    "TemplateSamples",
    "audit_deck",
    "collect_all_rules",
    "extract_template_samples",
    "load_template_samples",
    "main",
    "modes_for_spec",
    "pane_box",
    "slide_pane_modes",
    "text_width_em",
]

_FIELD_MARKER_RE: Final[re.Pattern[str]] = re.compile(
    r"__FIELD:([0-9A-F]+)(?::[0-9A-F]+)?__", re.IGNORECASE
)
_SPEC_SUMMARY_START: Final[str] = "<!-- BEGIN_SPEC_SUMMARY -->"
_SPEC_SUMMARY_END: Final[str] = "<!-- END_SPEC_SUMMARY -->"
_CATALOG_START: Final[str] = "<!-- BEGIN_TEMPLATE_CATALOG -->"
_CATALOG_END: Final[str] = "<!-- END_TEMPLATE_CATALOG -->"
_HEIGHT_TOL_PT: Final[float] = 1e-6
_WIDTH_TOL: Final[float] = 1e-6
_HEADING_SAFETY: Final[float] = 0.90
_BODY_SAFETY: Final[float] = 0.80
_SEED_ROTATE_STEP: Final[int] = 7
_MIN_WRAP_DEDUCT_CAPACITY: Final[int] = 2
_WIDE_EAW_CLASSES: Final[frozenset[str]] = frozenset({"W", "F", "A"})
_ZERO_WIDTH_CATEGORIES: Final[frozenset[str]] = frozenset({"Mn", "Me", "Cf"})

_JA_SEED: Final[str] = (
    "DX2026統合データ基盤刷新と段階的移行計画の策定により、KPI+15%の業務効率化と"
    "全社横断的なデータガバナンス体制を確立する。クラウドネイティブ構成の導入で運用負荷を圧縮し、"
    "ミッションクリティカルな要件にも耐えうる高可用性と堅牢なセキュリティ統制を両立させる。"
)
_ASCII_SEED: Final[str] = "1234567890+-%.,ABCDEFGHJK"


def _resolve_repo_root() -> Path:
    for base in (Path.cwd().resolve(), Path(__file__).resolve().parent.parent.parent):
        for candidate in (base, *base.parents):
            if (candidate / "pyproject.toml").is_file():
                return candidate
    raise FileNotFoundError("Repository root containing 'pyproject.toml' not found.")


type LayoutMode = Literal["single", "split_wide", "split_half", "split_narrow"]
type WidthUnit = Literal["em", "char"]

_MODE_SPLITS: Final[Mapping[LayoutMode, tuple[tuple[int, int], int] | None]] = MappingProxyType(
    {
        "single": None,
        "split_wide": (SPLIT_RATIO_WEIGHTS["60:40"], 0),
        "split_half": (SPLIT_RATIO_WEIGHTS["50:50"], 1),
        "split_narrow": (SPLIT_RATIO_WEIGHTS["60:40"], 1),
    }
)
_SPLIT_PANE_MODES: Final[Mapping[SplitRatio, tuple[LayoutMode, LayoutMode]]] = MappingProxyType(
    {
        "50:50": ("split_half", "split_half"),
        "60:40": ("split_wide", "split_narrow"),
        "40:60": ("split_narrow", "split_wide"),
    }
)


def slide_pane_modes(slide: SlideDefinition) -> tuple[LayoutMode, LayoutMode | None]:
    """Resolve effective LayoutMode for left and optional right panes of a SlideDefinition."""
    if slide.right_template_id is None:
        return ("single", None)
    return _SPLIT_PANE_MODES[slide.split_ratio or "50:50"]


def modes_for_spec(spec: TemplateSpec) -> tuple[LayoutMode, ...]:
    """Return supported reverse-calculation layout modes for a template specification."""
    if not spec.supports_split:
        return ("single",)
    if spec.supports_narrow_pane:
        return ("single", "split_wide", "split_half", "split_narrow")
    return ("single", "split_wide", "split_half")


@dataclass(frozen=True, slots=True, kw_only=True)
class _FieldMeta:
    """Field metadata extracted from Pydantic models for build-time calculations."""

    description: str = ""
    quota: int | None = None
    is_text: bool = False
    ascii_only: bool = False


@dataclass(frozen=True, slots=True, kw_only=True)
class FieldLimit:
    """Calculated character limits and typography metadata for a payload field."""

    field_path: str
    template_id: str
    layout_mode: LayoutMode
    font_pt: float
    max_chars: int
    rec_chars: int
    is_heading: bool
    unit: WidthUnit = "em"
    notes: str = ""


@dataclass(frozen=True, slots=True, kw_only=True)
class FieldCapacity:
    """Capacity and fill-ratio feedback for a single text field from pre-flight auditing."""

    slide_index: int
    pane: Literal["frame", "left", "right"]
    template_id: str
    layout_mode: LayoutMode
    field_path: str
    unit: WidthUnit
    used: float
    rec_chars: int
    headroom: float
    fill_ratio: float
    status: Literal["ok", "over"]


def text_width_em(text: str) -> float:
    """Measure effective text width in full-width em units (NFC; W/F/A=1.0, Mn/Me/Cf=0.0, others=0.6)."""
    if not isinstance(text, str):
        raise ValueError(f"Expected str, got {type(text).__name__}.")
    normalized = unicodedata.normalize("NFC", text)
    return sum(
        0.0
        if unicodedata.category(ch) in _ZERO_WIDTH_CATEGORIES
        else (
            1.0
            if unicodedata.east_asian_width(ch) in _WIDE_EAW_CLASSES
            else SlideMaster.FONT_WIDTH_RATIO_SECONDARY
        )
        for ch in normalized
    )


def _measure_text(text: str, unit: WidthUnit = "em") -> float:
    return float(len(text)) if unit == "char" else text_width_em(text)


def _exceeds_limit(used: float, rec_chars: int) -> bool:
    return used > rec_chars + _WIDTH_TOL


@dataclass(frozen=True, slots=True)
class _PaneTarget:
    """Resolved target metadata and bounding box for auditing one slide pane."""

    slide_index: int
    pane: Literal["left", "right"]
    template_id: str
    layout_mode: LayoutMode
    box: BoundingBox


def _unwrap_field_type(ann: Any) -> tuple[Any, bool]:
    ascii_flag = False
    while True:
        origin = get_origin(ann)
        if isinstance(ann, TypeAliasType):
            ann = ann.__value__
        elif isinstance(origin, TypeAliasType):
            ann = origin.__value__[get_args(ann)]
        elif origin is Annotated:
            args = get_args(ann)
            ascii_flag |= any(
                getattr(m, "pattern", None) == ASCII_PRINTABLE_PATTERN for m in args[1:]
            )
            ann = args[0]
        elif origin in (Union, types.UnionType):
            non_none = [a for a in get_args(ann) if a is not type(None)]
            if len(non_none) != 1:
                return ann, ascii_flag
            ann = non_none[0]
        elif origin in (list, tuple, Sequence):
            ann = get_args(ann)[0]
        else:
            return ann, ascii_flag


@cache
def _extract_field_metadata(
    model_cls: type[BaseModel], prefix: str = ""
) -> Mapping[str, _FieldMeta]:
    """Extract immutable field metadata and quota constraints directly from model_fields."""
    results: dict[str, _FieldMeta] = {}
    pfx = f"{prefix}." if prefix else ""
    for name, finfo in model_cls.model_fields.items():
        path = f"{pfx}{name}"
        extra = finfo.json_schema_extra if isinstance(finfo.json_schema_extra, dict) else {}
        leaf, ann_ascii = _unwrap_field_type(finfo.annotation)
        if isinstance(leaf, type) and issubclass(leaf, BaseModel):
            if "quota" in extra:
                raise ValueError(f"Sub-model field '{path}' cannot declare 'quota'.")
            results.update(_extract_field_metadata(leaf, path))
            continue
        is_text = leaf is str
        if not is_text and "quota" in extra:
            raise ValueError(f"Non-text field '{path}' cannot declare 'quota'.")
        raw_q = extra.get("quota")
        if raw_q is not None and (
            isinstance(raw_q, bool) or not isinstance(raw_q, int) or raw_q < 1
        ):
            raise ValueError(f"Invalid quota for '{path}': {raw_q!r} (require int >= 1).")
        has_ascii = ann_ascii or any(
            getattr(m, "pattern", None) == ASCII_PRINTABLE_PATTERN for m in finfo.metadata
        )
        results[path] = _FieldMeta(
            description=str(finfo.description or ""),
            quota=raw_q,
            is_text=is_text,
            ascii_only=has_ascii,
        )
    return MappingProxyType(results)


def _walk_payload_strings(
    data: Any,
    metas: Mapping[str, _FieldMeta],
    fn: Callable[[str, str, str], str],
    schema_path: str = "",
    indexed_path: str = "",
) -> Any:
    """Recursively traverse payload models/mappings/sequences and transform text leaves."""
    match data:
        case str():
            return fn(schema_path, indexed_path, data) if metas[schema_path].is_text else data
        case BaseModel():
            s_pfx = f"{schema_path}." if schema_path else ""
            i_pfx = f"{indexed_path}." if indexed_path else ""
            updates = {
                f: _walk_payload_strings(getattr(data, f), metas, fn, f"{s_pfx}{f}", f"{i_pfx}{f}")
                for f in type(data).model_fields
            }
            return data.model_copy(update=updates)
        case Mapping():
            s_pfx = f"{schema_path}." if schema_path else ""
            i_pfx = f"{indexed_path}." if indexed_path else ""
            return {
                k: _walk_payload_strings(v, metas, fn, f"{s_pfx}{k}", f"{i_pfx}{k}")
                for k, v in data.items()
            }
        case list() | tuple():
            items = (
                _walk_payload_strings(item, metas, fn, schema_path, f"{indexed_path}[{idx}]")
                for idx, item in enumerate(data)
            )
            return tuple(items) if isinstance(data, tuple) else list(items)
        case _:
            return data


def _encode_marker(field_path: str, disambiguator: str = "") -> str:
    suffix = f":{disambiguator.encode('utf-8').hex().upper()}" if disambiguator else ""
    return f"__FIELD:{field_path.encode('utf-8').hex().upper()}{suffix}__"


def _compute_body_budget(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> float:
    last_idx = len(specs) - 1
    fixed_h_pt = sum(
        (
            s.effective_max_lines * s.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
            if s.effective_max_lines is not None
            else 0.0
        )
        + (s.effective_space_after_pt(is_last=idx == last_idx) or 0.0)
        for idx, s in enumerate(specs)
    )
    if fixed_h_pt > box.height.pt + _HEIGHT_TOL_PT:
        raise ValueError(
            f"Fixed-line height ({fixed_h_pt:.1f}pt) exceeds box height ({box.height.pt:.1f}pt)."
        )
    body_count = sum(1 for s in specs if s.effective_max_lines is None)
    return max(0.0, box.height.pt - fixed_h_pt) / body_count if body_count else 0.0


def _compute_spec_max_chars(
    box: BoundingBox, spec: ParagraphSpec, body_h_pt: float, *, ascii_only: bool = False
) -> int:
    char_w = spec.font_pt * SlideMaster.FONT_WIDTH_RATIO_SECONDARY if ascii_only else spec.font_pt
    eff_w = box.width.pt - (SlideMaster.BULLET_HANGING_INDENT_PT if spec.is_bullet else 0.0)
    if (chars_per_line := math.floor(eff_w / char_w)) < 1:
        raise ValueError(f"Box width ({eff_w:.1f}pt) cannot fit 1 char at {spec.font_pt}pt.")
    line_h = spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
    if spec.effective_max_lines is not None:
        max_lines = spec.effective_max_lines
    elif (max_lines := math.floor(body_h_pt / line_h)) < 1:
        raise ValueError(
            f"Remaining body height ({body_h_pt:.1f}pt) cannot fit 1 line ({line_h:.1f}pt)."
        )
    wrap_loss = (
        (max_lines - 1)
        if not spec.is_heading and chars_per_line >= _MIN_WRAP_DEDUCT_CAPACITY
        else 0
    )
    capacity = chars_per_line * max_lines - wrap_loss
    if spec.bold_lead_in and not spec.bold and capacity >= _MIN_WRAP_DEDUCT_CAPACITY:
        capacity -= 1
    return capacity


def _extract_marker_limits(
    markers: Sequence[str],
    decor_len: int,
    max_chars: int,
    safety_factor: float,
    metas: Mapping[str, _FieldMeta],
) -> list[tuple[str, int, int]]:
    spare = max_chars - decor_len - len(markers)
    if spare < 0:
        raise ValueError(
            f"Decor ({decor_len} chars) leaves insufficient room for {len(markers)} marker(s)."
        )
    quotas = [metas[k].quota for k in markers]
    main_indices = [idx for idx, cap in enumerate(quotas) if cap is None]
    if not main_indices:
        raise ValueError(f"Paragraph markers {markers!r} cannot all declare 'quota'.")
    allocs = [1] * len(quotas)
    for idx, cap in enumerate(quotas):
        if cap is not None:
            grant = min(cap - 1, spare)
            allocs[idx] += grant
            spare -= grant
    for idx in main_indices:
        allocs[idx] += spare // len(main_indices)
    results: list[tuple[str, int, int]] = []
    for marker, m_max, quota in zip(markers, allocs, quotas, strict=True):
        if quota is not None and m_max < quota:
            raise ValueError(f"Field '{marker}' physical capacity ({m_max}) below quota ({quota}).")
        if (safe_rec := math.floor(m_max * safety_factor)) < 1:
            raise ValueError(
                f"Field '{marker}' capacity ({m_max} chars) too small for safety {safety_factor:.2f}."
            )
        results.append((marker, m_max, safe_rec))
    return results


def _calculate_stack_limits(
    box: BoundingBox,
    specs: Sequence[ParagraphSpec],
    template_id: str,
    layout_mode: LayoutMode,
    metas: Mapping[str, _FieldMeta],
) -> list[FieldLimit]:
    active = [s for s in specs if s.has_content]
    body_h_pt = _compute_body_budget(box, active)
    results: list[FieldLimit] = []
    for spec in active:
        raw_text = spec.text or ""
        if not (
            markers := [
                bytes.fromhex(t).decode("utf-8") for t in _FIELD_MARKER_RE.findall(raw_text)
            ]
        ):
            continue
        decor = _FIELD_MARKER_RE.sub("", raw_text)
        has_ascii = any(metas[m].ascii_only for m in markers)
        is_ascii = decor.isascii() and all(metas[m].ascii_only for m in markers)
        if has_ascii and not is_ascii:
            raise ValueError(
                f"ASCII-only marker(s) in {markers!r} cannot be mixed with non-ASCII decor or fields."
            )
        unit: WidthUnit = "char" if is_ascii else "em"
        max_c = _compute_spec_max_chars(box, spec, body_h_pt, ascii_only=is_ascii)
        safety = _HEADING_SAFETY if spec.is_heading else _BODY_SAFETY
        decor_units = math.ceil(_measure_text(decor, unit) - _WIDTH_TOL) if decor else 0
        for path, m_max, m_rec in _extract_marker_limits(
            markers, decor_units, max_c, safety, metas
        ):
            results.append(
                FieldLimit(
                    field_path=path,
                    template_id=template_id,
                    layout_mode=layout_mode,
                    font_pt=spec.font_pt,
                    max_chars=m_max,
                    rec_chars=m_rec,
                    is_heading=spec.is_heading,
                    unit=unit,
                    notes=metas[path].description or path,
                )
            )
    return results


def _observe_and_calculate(
    render_call: Callable[[], object],
    template_id: str,
    layout_mode: LayoutMode,
    metas: Mapping[str, _FieldMeta],
) -> list[FieldLimit]:
    raw_limits: list[FieldLimit] = []
    with observe_layout(
        lambda b, s: raw_limits.extend(
            _calculate_stack_limits(b, s, template_id, layout_mode, metas)
        )
    ):
        render_call()
    grouped: dict[str, FieldLimit] = {}
    for lim in raw_limits:
        if (prev := grouped.get(lim.field_path)) is None:
            grouped[lim.field_path] = lim
            continue
        if prev.unit != lim.unit:
            raise ValueError(
                f"Inconsistent width units for '{lim.field_path}': '{prev.unit}' != '{lim.unit}'."
            )
        base = min(prev, lim, key=lambda x: (x.rec_chars, x.max_chars))
        grouped[lim.field_path] = replace(
            base,
            max_chars=min(prev.max_chars, lim.max_chars),
            rec_chars=min(prev.rec_chars, lim.rec_chars),
        )
    return sorted(grouped.values(), key=lambda lim: lim.field_path)


@dataclass(frozen=True, slots=True)
class TemplateSamples:
    """Validated external JSON sample deck and canonical reference payloads for a template."""

    deck: PresentationDeck
    primary_payload: BasePayload
    secondary_payload: BasePayload | None = None
    variants: tuple[BasePayload, ...] = ()

    @property
    def primary_slide(self) -> SlideDefinition:
        """Return primary single-pane sample slide (deck.slides[0])."""
        return self.deck.slides[0]

    @property
    def effective_secondary_payload(self) -> BasePayload:
        """Return split-pane reference payload when present, falling back to primary_payload."""
        return (
            self.secondary_payload if self.secondary_payload is not None else self.primary_payload
        )


def _first_split_payload(tid: str, slides: Sequence[SlideDefinition]) -> BasePayload | None:
    for s in slides:
        if s.right_template_id is None:
            continue
        if s.right_template_id == tid and s.right_payload is not None:
            return s.right_payload
        if s.template_id == tid:
            return s.payload
    return None


def _render_candidate_limits(
    tid: str, spec: TemplateSpec, payload: BasePayload, mode: LayoutMode, prs: Any
) -> list[FieldLimit]:
    """Render a marker-substituted candidate payload and observe its field limits."""
    metas = _extract_field_metadata(spec.payload_type)
    marked = _walk_payload_strings(payload, metas, lambda p, ip, _v: _encode_marker(p, ip))
    slide = add_clean_slide(prs)
    render_fn = build_dynamic_dispatch_table()[tid]
    return _observe_and_calculate(
        lambda: render_fn(slide, marked, pane_box(spec, mode)), tid, mode, metas
    )


def _assert_envelope_covers(
    base_by_path: Mapping[str, FieldLimit],
    cand_limits: Sequence[FieldLimit],
    ctx: str,
) -> None:
    """Fail fast if any candidate payload yields tighter limits than the baseline sample."""
    for lim in cand_limits:
        base = base_by_path[lim.field_path]
        if lim.max_chars < base.max_chars or lim.rec_chars < base.rec_chars:
            raise ValueError(
                f"{ctx} yields tighter limit for '{lim.field_path}': "
                f"({lim.max_chars}, {lim.rec_chars}) < baseline ({base.max_chars}, {base.rec_chars})."
            )


def _append_tail_seq(seq: Sequence[Any]) -> list[Any]:
    """Append a uniquely named cloned tail element while clearing any single-highlight flag."""
    tail = seq[-1]
    if isinstance(tail, str):
        cloned: Any = f"{tail}_{len(seq)}"
    elif isinstance(tail, dict):
        cloned = dict(tail)
        if "is_highlighted" in cloned:
            cloned["is_highlighted"] = False
        if isinstance(cloned.get("name"), str):
            cloned["name"] = f"{cloned['name']}_{len(seq)}"
    else:
        cloned = tail
    return [*seq, cloned]


def _expand_matching_leaf_lengths(data: Any, target_len: int) -> Any:
    """Append one cloned tail element to leaf (primitive) sequences matching target_len."""
    if isinstance(data, dict):
        return {k: _expand_matching_leaf_lengths(v, target_len) for k, v in data.items()}
    if isinstance(data, (list, tuple)):
        if data and not isinstance(data[0], (dict, list, tuple)):
            if len(data) != target_len:
                return data
            grown = _append_tail_seq(data)
            return tuple(grown) if isinstance(data, tuple) else grown
        recursed = [_expand_matching_leaf_lengths(v, target_len) for v in data]
        return tuple(recursed) if isinstance(data, tuple) else recursed
    return data


def _try_validate_candidate(
    model_cls: type[BasePayload], raw: dict[str, Any], mode: LayoutMode
) -> BasePayload | None:
    """Validate a synthetic expanded payload candidate for the target layout mode."""
    try:
        cand = model_cls.model_validate(raw)
        if mode != "single":
            cand.validate_split_payload()
    except (ValidationError, ValueError):
        return None
    return cand


def _field_max_length(finfo: Any) -> int | None:
    """Extract numeric MaxLen metadata from a Pydantic FieldInfo if declared."""
    for meta in finfo.metadata:
        if isinstance(max_len := getattr(meta, "max_length", None), int):
            return max_len
    return None


def _expand_submodel_field(
    base_cls: type[BasePayload],
    raw_base: dict[str, Any],
    name: str,
    models: Sequence[BaseModel],
    mode: LayoutMode,
) -> Iterator[tuple[str, BasePayload]]:
    """Expand the fullest under-capacity tuple field across one or more sub-models."""
    for sub_name, sub_info in type(models[0]).model_fields.items():
        if (sub_max := _field_max_length(sub_info)) is None:
            continue
        hits = [
            (i, len(sv))
            for i, m in enumerate(models)
            if isinstance(sv := getattr(m, sub_name), tuple) and sv
        ]
        if not hits:
            continue
        idx, length = max(hits, key=lambda pair: pair[1])
        if length >= sub_max:
            continue
        parent = raw_base[name]
        if isinstance(parent, dict):
            updated: Any = {**parent, sub_name: _append_tail_seq(parent[sub_name])}
        else:
            items = list(parent)
            items[idx] = {**items[idx], sub_name: _append_tail_seq(items[idx][sub_name])}
            updated = items
        if (
            cand := _try_validate_candidate(base_cls, {**raw_base, name: updated}, mode)
        ) is not None:
            yield f"{name}.{sub_name}", cand


def _iter_expanded_payloads(
    base: BasePayload, mode: LayoutMode
) -> Iterator[tuple[str, BasePayload]]:
    """Yield synthetic payloads with one added item in any under-capacity sequence field."""
    base_cls = type(base)
    raw_base = base.model_dump()
    for name, finfo in base_cls.model_fields.items():
        val = getattr(base, name)
        if isinstance(val, BaseModel):
            yield from _expand_submodel_field(base_cls, raw_base, name, (val,), mode)
            continue
        if not (isinstance(val, tuple) and val):
            continue
        max_len = _field_max_length(finfo)
        if max_len is not None and len(val) < max_len:
            cand = _try_validate_candidate(
                base_cls, {**raw_base, name: _append_tail_seq(raw_base[name])}, mode
            )
            if cand is None:
                cand = _try_validate_candidate(
                    base_cls, _expand_matching_leaf_lengths(raw_base, len(val)), mode
                )
            if cand is not None:
                yield name, cand
        if isinstance(val[0], BaseModel):
            yield from _expand_submodel_field(base_cls, raw_base, name, val, mode)


def _validate_sample_worst_case(tid: str, spec: TemplateSpec, sample_set: TemplateSamples) -> None:
    """Verify baseline sample covers all variants and synthetic max-capacity expansions."""
    prs = create_presentation()
    for mode in modes_for_spec(spec):
        base_payload = _sample_for_mode(sample_set, mode)
        base_limits = _calculate_field_limits(tid, base_payload, mode, spec=spec, prs=prs)
        base_by_path = {lim.field_path: lim for lim in base_limits}
        others: list[BasePayload] = list(sample_set.variants)
        if sample_set.secondary_payload is not None:
            others.append(
                sample_set.secondary_payload if mode == "single" else sample_set.primary_payload
            )
        for v_idx, variant in enumerate(others):
            if mode != "single":
                try:
                    variant.validate_split_payload()
                except ValueError:
                    continue
            cand_limits = _render_candidate_limits(tid, spec, variant, mode, prs)
            _assert_envelope_covers(base_by_path, cand_limits, f"{tid} ({mode}) variant[{v_idx}]")
        for exp_path, cand in _iter_expanded_payloads(base_payload, mode):
            cand_limits = _render_candidate_limits(tid, spec, cand, mode, prs)
            _assert_envelope_covers(
                base_by_path, cand_limits, f"{tid} ({mode}) expanded '{exp_path}'"
            )


def extract_template_samples(
    tid: str, spec: TemplateSpec, deck: PresentationDeck
) -> TemplateSamples:
    """Validate and partition a per-template sample PresentationDeck into canonical roles."""
    if any(tid not in (s.template_id, s.right_template_id) for s in deck.slides):
        raise ValueError(f"Every slide in sample deck for '{tid}' must include '{tid}'.")
    primary = deck.slides[0]
    if primary.template_id != tid or primary.right_template_id is not None:
        raise ValueError(f"Primary sample slide[0] for '{tid}' must be single-pane '{tid}'.")
    has_split = any(s.right_template_id is not None for s in deck.slides[1:])
    if not spec.supports_split and has_split:
        raise ValueError(f"Template '{tid}' forbids split sample slides.")
    secondary = _first_split_payload(tid, deck.slides[1:])
    if secondary is not None:
        if secondary == primary.payload:
            raise ValueError(f"Split sample payload for '{tid}' must differ from primary payload.")
    elif spec.supports_split:
        primary.payload.validate_split_payload()
    extra_payloads: list[BasePayload] = []
    for s in deck.slides[1:]:
        if s.template_id == tid:
            extra_payloads.append(s.payload)
        if s.right_template_id == tid and s.right_payload is not None:
            extra_payloads.append(s.right_payload)
    variants = tuple(p for p in extra_payloads if p not in (primary.payload, secondary))
    sample_set = TemplateSamples(
        deck=deck,
        primary_payload=primary.payload,
        secondary_payload=secondary,
        variants=variants,
    )
    _validate_sample_worst_case(tid, spec, sample_set)
    return sample_set


_DERIVED_SAMPLE_DECK_NAME: Final[str] = "sample_deck.json"


@cache
def _load_default_samples() -> Mapping[str, TemplateSamples]:
    return _load_samples_from_dir(_resolve_repo_root() / "examples")


def _load_samples_from_dir(samples_dir: Path) -> Mapping[str, TemplateSamples]:
    if not samples_dir.is_dir():
        raise FileNotFoundError(f"Template samples directory not found: {samples_dir}")
    registry = get_template_registry()
    paths_by_tid = discover_core_files(
        (p for p in samples_dir.glob("*.json") if p.name != _DERIVED_SAMPLE_DECK_NAME),
        prefix="core_",
    )
    if set(paths_by_tid) != set(registry):
        missing = sorted(set(registry) - set(paths_by_tid), key=natural_sort_key)
        extra = sorted(set(paths_by_tid) - set(registry), key=natural_sort_key)
        raise ValueError(f"Sample JSON bijection mismatch: missing={missing}, extra={extra}.")
    return MappingProxyType(
        {
            tid: extract_template_samples(
                tid,
                registry[tid],
                PresentationDeck.model_validate_json(paths_by_tid[tid].read_bytes()),
            )
            for tid in sorted(registry, key=natural_sort_key)
        }
    )


def load_template_samples(samples_dir: Path | None = None) -> Mapping[str, TemplateSamples]:
    """Load and validate external per-template sample decks via production JSON parsing."""
    return _load_default_samples() if samples_dir is None else _load_samples_from_dir(samples_dir)


def _sample_for_mode(sample_set: TemplateSamples, mode: LayoutMode) -> BasePayload:
    return (
        sample_set.primary_payload if mode == "single" else sample_set.effective_secondary_payload
    )


def pane_box(
    spec: TemplateSpec, layout_mode: LayoutMode, *, with_takeaway: bool = False
) -> BoundingBox:
    """Return the canonical bounding box for a template and layout mode."""
    base_box = (
        SlideMaster.TAKEAWAY_CONTENT_BOX
        if with_takeaway
        else (SlideMaster.CONTENT_BOX if spec.renders_header else SlideMaster.FULL_CONTENT_BOX)
    )
    if (split_cfg := _MODE_SPLITS[layout_mode]) is None:
        return base_box
    return base_box.split_horizontal_weights(split_cfg[0], SlideMaster.SPLIT_GAP)[split_cfg[1]]


def _calculate_field_limits(
    template_id: str,
    raw_payload: BasePayload | Mapping[str, Any],
    layout_mode: LayoutMode = "single",
    *,
    with_takeaway: bool = False,
    spec: TemplateSpec | None = None,
    prs: Any = None,
) -> tuple[FieldLimit, ...]:
    """Reverse-calculate field limits by observing a template render for the given layout mode."""
    resolved_spec = get_template_registry()[template_id] if spec is None else spec
    if layout_mode not in modes_for_spec(resolved_spec):
        raise ValueError(f"Template '{template_id}' does not support layout mode '{layout_mode}'.")
    if with_takeaway and not resolved_spec.supports_takeaway:
        raise ValueError(f"Template '{template_id}' does not support takeaway band.")
    box = pane_box(resolved_spec, layout_mode, with_takeaway=with_takeaway)
    base_obj = (
        raw_payload
        if isinstance(raw_payload, resolved_spec.payload_type)
        else resolved_spec.payload_type.model_validate(raw_payload)
    )
    if layout_mode != "single":
        base_obj.validate_split_payload()
    metas = _extract_field_metadata(resolved_spec.payload_type)
    expected_paths = {path for path, meta in metas.items() if meta.is_text}
    payload_obj = _walk_payload_strings(base_obj, metas, lambda p, ip, _v: _encode_marker(p, ip))
    slide = add_clean_slide(create_presentation() if prs is None else prs)
    render_fn = build_dynamic_dispatch_table()[template_id]
    limits = _observe_and_calculate(
        lambda: render_fn(slide, payload_obj, box), template_id, layout_mode, metas
    )
    if (captured := {lim.field_path for lim in limits}) != expected_paths:
        raise RuntimeError(
            f"Template '{template_id}' ({layout_mode}) marker mismatch: "
            f"missing={sorted(expected_paths - captured)}, unexpected={sorted(captured - expected_paths)}."
        )
    lim_by_path = {lim.field_path: lim for lim in limits}

    def _check_len(p: str, _ip: str, v: str) -> str:
        lim = lim_by_path[p]
        used = _measure_text(v, lim.unit)
        if _exceeds_limit(used, lim.rec_chars):
            raise ValueError(
                f"Sample '{template_id}' ({layout_mode}) '{p}' exceeds limit: {used:.1f} > {lim.rec_chars}."
            )
        return v

    _walk_payload_strings(base_obj, metas, _check_len)
    return tuple(limits)


def _observe_header_limits(prs: Any) -> dict[str, FieldLimit]:
    """Observe fixed common header/footer/takeaway frame limits on a scratch slide."""
    header_slide = add_clean_slide(prs)
    limits = _observe_and_calculate(
        lambda: render_standard_frame(
            header_slide,
            _encode_marker("title"),
            _encode_marker("lead"),
            _encode_marker("footnote"),
            takeaway=_encode_marker("takeaway"),
        ),
        "CORE-COMMON",
        "single",
        _extract_field_metadata(SlideDefinition),
    )
    return {lim.field_path: lim for lim in limits}


@cache
def collect_all_rules() -> tuple[FieldLimit, ...]:
    """Run reverse calculations and return limits ordered by CORE-COMMON, ID, mode, and path."""
    registry = get_template_registry()
    samples = load_template_samples()
    prs = create_presentation()
    all_limits = list(_observe_header_limits(prs).values())
    for tid in sorted(registry, key=natural_sort_key):
        spec = registry[tid]
        sample_set = samples[tid]
        for mode in modes_for_spec(spec):
            sample = _sample_for_mode(sample_set, mode)
            base_limits = _calculate_field_limits(tid, sample, mode, prs=prs)
            if spec.supports_takeaway:
                tk_limits = _calculate_field_limits(tid, sample, mode, with_takeaway=True, prs=prs)
                if [(x.field_path, x.max_chars, x.rec_chars) for x in tk_limits] != [
                    (x.field_path, x.max_chars, x.rec_chars) for x in base_limits
                ]:
                    raise ValueError(f"Template '{tid}' ({mode}) limits changed under takeaway.")
            all_limits.extend(base_limits)
    return tuple(all_limits)


def _make_capacity(
    slide_index: int,
    pane: Literal["frame", "left", "right"],
    raw_used: float,
    lim: FieldLimit,
) -> FieldCapacity:
    """Build a structured FieldCapacity from an observed FieldLimit without exposing max_chars."""
    return FieldCapacity(
        slide_index=slide_index,
        pane=pane,
        template_id=lim.template_id,
        layout_mode=lim.layout_mode,
        field_path=lim.field_path,
        unit=lim.unit,
        used=round(raw_used, 1),
        rec_chars=lim.rec_chars,
        headroom=round(lim.rec_chars - raw_used, 1) + 0.0,
        fill_ratio=round(raw_used / lim.rec_chars, 2),
        status="over" if _exceeds_limit(raw_used, lim.rec_chars) else "ok",
    )


def _audit_pane(target: _PaneTarget, payload: BasePayload, prs: Any) -> list[FieldCapacity]:
    """Audit a single rendered pane against its actual layout geometry using indexed markers."""
    spec = get_template_registry()[target.template_id]
    metas = _extract_field_metadata(spec.payload_type)
    leaf_values: dict[str, str] = {}
    indexed_metas: dict[str, _FieldMeta] = {}

    def _mark(s_path: str, i_path: str, val: str) -> str:
        leaf_values[i_path] = val
        indexed_metas[i_path] = metas[s_path]
        return _encode_marker(i_path)

    marked = _walk_payload_strings(payload, metas, _mark)
    slide = add_clean_slide(prs)
    render_fn = build_dynamic_dispatch_table()[target.template_id]
    observed = {
        lim.field_path: lim
        for lim in _observe_and_calculate(
            lambda: render_fn(slide, marked, target.box),
            target.template_id,
            target.layout_mode,
            indexed_metas,
        )
    }
    return [
        _make_capacity(
            target.slide_index,
            target.pane,
            _measure_text(text, lim.unit),
            lim,
        )
        for path, text in leaf_values.items()
        if (lim := observed.get(path)) is not None
    ]


def audit_deck(deck: PresentationDeck) -> tuple[FieldCapacity, ...]:
    """Audit every slide of a validated PresentationDeck against actual rendered capacities."""
    registry = get_template_registry()
    prs = create_presentation()
    hdr = _observe_header_limits(prs)
    fields: list[FieldCapacity] = []
    for idx, slide_def in enumerate(deck.slides):
        for fld, lim in hdr.items():
            if isinstance(val := getattr(slide_def, fld), str):
                fields.append(_make_capacity(idx, "frame", _measure_text(val, lim.unit), lim))
        left_mode, right_mode = slide_pane_modes(slide_def)
        has_tk = slide_def.takeaway is not None
        left_target = _PaneTarget(
            idx,
            "left",
            slide_def.template_id,
            left_mode,
            pane_box(registry[slide_def.template_id], left_mode, with_takeaway=has_tk),
        )
        fields.extend(_audit_pane(left_target, slide_def.payload, prs))
        if (
            slide_def.right_template_id is not None
            and slide_def.right_payload is not None
            and right_mode is not None
        ):
            right_target = _PaneTarget(
                idx,
                "right",
                slide_def.right_template_id,
                right_mode,
                pane_box(registry[slide_def.right_template_id], right_mode, with_takeaway=has_tk),
            )
            fields.extend(_audit_pane(right_target, slide_def.right_payload, prs))
    return tuple(fields)


def _catalog_rows(registry: Mapping[str, TemplateSpec]) -> list[str]:
    return [
        f"| `{tid}` | {registry[tid].description} | "
        f"{'対応 (40%可)' if registry[tid].supports_narrow_pane else ('対応' if registry[tid].supports_split else '不可')} | "
        f"{'対応' if registry[tid].supports_takeaway else '不可'} | "
        f"{registry[tid].summary_ja} |"
        for tid in sorted(registry, key=natural_sort_key)
    ]


def _replace_marked_block(text: str, start: str, end: str, body: str) -> str:
    pre, sep1, rest = text.partition(start)
    _, sep2, post = rest.partition(end)
    if not (sep1 and sep2):
        raise ValueError(f"Markdown markers '{start}' .. '{end}' not found.")
    return f"{pre}{start}\n{body}\n{end}{post}"


def _spec_summary_line(hdr: Mapping[str, FieldLimit]) -> str:
    t_lim, l_lim, f_lim, tk_lim = hdr["title"], hdr["lead"], hdr["footnote"], hdr["takeaway"]
    hierarchy = " → ".join(
        f"{pt:g}"
        for pt in (
            SlideMaster.FONT_PT_SLIDE_TITLE,
            SlideMaster.FONT_PT_LEAD,
            SlideMaster.FONT_PT_CARD_TITLE,
            SlideMaster.FONT_PT_BODY,
            SlideMaster.FONT_PT_LABEL,
            SlideMaster.FONT_PT_CAPTION,
        )
    )
    return (
        f"*(※現行凍結仕様：上余白 `{SlideMaster.MARGIN_TOP.inches:.3f}in`・"
        f"下余白 `{SlideMaster.MARGIN_BOTTOM.inches:.3f}in`・"
        f"実効ボディ高 `{SlideMaster.CONTENT_BOX.height.inches:.3f}in`"
        f"（`takeaway` 併用時は `{SlideMaster.TAKEAWAY_CONTENT_BOX.height.inches:.3f}in`）、"
        f"共通タイトル `{t_lim.font_pt:g}pt`（1行厳守・上限{t_lim.rec_chars}字・必須）／"
        f"リード `{l_lim.font_pt:g}pt`（2行以内・上限{l_lim.rec_chars}字・必須）／"
        f"下段帯 `takeaway` `{tk_lim.font_pt:g}pt`（2行以内・上限{tk_lim.rec_chars}字・任意／対応テンプレート限定）／"
        f"フッター・ページ番号 `{f_lim.font_pt:g}pt`、"
        f"フォント階層 `{hierarchy}pt`（表紙タイトル `{SlideMaster.FONT_PT_COVER_TITLE:g}pt`・"
        f"KPI数値 `{SlideMaster.FONT_PT_COVER_TITLE:g}pt`/`{SlideMaster.FONT_PT_KPI_SPLIT:g}pt`）、"
        f"和欧フォント分離（和文 `{SlideMaster.FONT_FAMILY_PRIMARY}` / 欧文 `{SlideMaster.FONT_FAMILY_SECONDARY}`）、"
        "16:9 白紙プレゼンテーション固定生成。)*"
    )


def _sync_readme(
    markdown_text: str, registry: Mapping[str, TemplateSpec], hdr: Mapping[str, FieldLimit]
) -> str:
    catalog_body = "\n".join(
        [
            f"登録テンプレート数: **{len(registry)}種**（`src/slide_engine/render_core_*.py` から自動同期）\n",
            "| ID | テンプレート名 | 左右分割 | 下段帯 | 用途・構造制約 |",
            "| :--- | :--- | :---: | :---: | :--- |",
            *_catalog_rows(registry),
        ]
    )
    synced = _replace_marked_block(
        markdown_text, _SPEC_SUMMARY_START, _SPEC_SUMMARY_END, _spec_summary_line(hdr)
    )
    return _replace_marked_block(synced, _CATALOG_START, _CATALOG_END, catalog_body)


def _generate_rules_markdown(
    registry: Mapping[str, TemplateSpec],
    all_limits: Sequence[FieldLimit],
    hdr: Mapping[str, FieldLimit],
) -> str:
    t_lim, l_lim, f_lim, tk_lim = hdr["title"], hdr["lead"], hdr["footnote"], hdr["takeaway"]
    body_box = SlideMaster.CONTENT_BOX
    ordered = sorted(registry, key=natural_sort_key)
    no_hdr = [f"`{t}`" for t in ordered if not registry[t].renders_header]
    no_hdr_note = (
        f"（{', '.join(no_hdr)} 等のヘッダー非対応テンプレートでは指定禁止）" if no_hdr else ""
    )
    narrow_tids = [f"`{t}`" for t in ordered if registry[t].supports_narrow_pane]
    narrow_note = f"（{', '.join(narrow_tids)} 等）" if narrow_tids else ""
    takeaway_tids = [f"`{t}`" for t in ordered if registry[t].supports_takeaway]
    takeaway_note = (
        f"{', '.join(takeaway_tids)} に対応" if takeaway_tids else "対応テンプレートなし"
    )
    prompt_entries = [(t, registry[t]) for t in ordered if registry[t].prompt_rules]
    prompt_lines = (
        [
            "7. **テンプレート別・追加執筆規律:**",
            *(
                line
                for tid, spec in prompt_entries
                for line in (
                    f"   - **`{tid}`（{spec.description}）:**",
                    *(f"     - {rule}" for rule in spec.prompt_rules),
                )
            ),
        ]
        if prompt_entries
        else []
    )
    layout_labels: dict[LayoutMode, str] = {
        "single": "単体全幅 (100%)",
        "split_wide": "左右分割・広 (60%)",
        "split_half": "左右分割・均等 (50%)",
        "split_narrow": "左右分割・狭 (40%)",
    }
    lines = [
        "# Slide Engine - AI 執筆プロンプト・文字数ルール定義書 (AI_SLIDE_RULES.md)\n",
        "本ドキュメントは、生成AI（LLM）が Slide Engine 向けにスライド構成およびテキスト本文を生成する際の**絶対遵守ルール定義書**である。",
        "開発ツール（`src/slide_engine/devtools.py`）により、テンプレートの幾何寸法および固定フォントサイズから数学的に自動逆算された単一情報源（SSOT）である。",
        "\n---\n",
        "## 1. 執筆基本原則（LLM Prompting Guidelines）\n",
        f"1. **スライド共通フレーム（title, lead, footnote, takeaway）の厳格遵守{no_hdr_note}:**",
        f"   - **`title`（スライド主題タイトル / {t_lim.font_pt:g}pt・必須）:** 上限 **{t_lim.rec_chars}** 字（**1行厳守**）。スライドの主題・論点を端的な体言止めまたは短い名詞句で1行以内に提示せよ（`lead` との主語・表現重複禁止）。",
        f"   - **`lead`（スライド結論・リード文 / {l_lim.font_pt:g}pt・必須）:** 上限 **{l_lim.rec_chars}** 字（**2行以内**）。So What（結論）＋定量根拠を2行以内で明確に提示せよ。",
        f"   - **`footnote`（出典・注釈フッター / {f_lim.font_pt:g}pt・任意）:** 上限 **{f_lim.rec_chars}** 字（**1行厳守**）。下端固定フッター領域に描画されるため、出典・前提条件・注記を1行以内で簡潔に記載せよ。",
        f"   - **`takeaway`（下段示唆・次アクション帯 / {tk_lim.font_pt:g}pt・任意 / {takeaway_note}）:** 上限 **{tk_lim.rec_chars}** 字（**2行以内**）。上部 `lead` の単なる言い換えは禁止とし、図表から導かれる次アクション・示唆・意思決定事項を「要点見出し：具体的行動」形式で記載せよ（左右分割時は両ペインとも対応時のみ使用可）。",
        "   - **`split_ratio`（左右分割比率・左右分割時のみ任意）:** 単体スライドでは指定禁止（省略必須）。左右分割時（`right_template_id`・`right_payload` 併用時）のみ `50:50`（既定）／`60:40`／`40:60` を指定可（40% 狭幅ペインは狭幅対応テンプレートのみ）。",
        "2. **上限文字数（厳守）とホワイトスペース確保:**",
        (
            f"   各フィールドには見出し安全率{_HEADING_SAFETY:.0%}、"
            f"本文/セル安全率{_BODY_SAFETY:.0%}を適用した枠溢れ防止の厳守上限文字数が定義されている。"
            "上限値（`rec_chars`）は全角換算（`em`：全角・`→※①` 等 = 1.0、半角英数記号 = 0.6、ASCII 専用項目は半角文字数 `char`）で計測される。"
            "テキストは必ずこの上限文字数以内に収め、可読性と余白（ホワイトスペース）確保のため原則として上限の 7〜8 割程度を目安に簡潔に要約・執筆せよ。"
            f"標準フレーム（ヘッダー・フッター）配置時の実効ボディ領域（幅 {body_box.width.inches:.3f} in × 高 {body_box.height.inches:.3f} in、`takeaway` 併用時は高 {SlideMaster.TAKEAWAY_CONTENT_BOX.height.inches:.3f} in）に基づき安全に逆算されている。"
        ),
        "3. **体言止めと箇条書き・リードイン強調の徹底:**",
        (
            "   日本語スライドでは冗長な助詞や語尾（「〜であります」「〜について検討する」等）を省き、"
            "端的な体言止めや短い名詞句で執筆せよ。箇条書き・比較本文は原則「要点見出し：具体的事実・根拠」（全角コロン `：` 区切り）で執筆し、冒頭キーワードの自動太字強調を活用せよ（比率・時刻等は半角コロン `3:1` を用い、全角 `：` は見出し区切り専用とせよ）。"
            "1箇条書きは原則 45〜50 字以内とし、"
            f"狭幅対応テンプレート{narrow_note}は左右分割の右ペイン配置を推奨する。"
        ),
        "4. **固定タイポグラフィとデザイン統一:**",
        "   全社標準デザインに基づき、フォントサイズは全カード・全スライドで完全に固定されている。文字数に応じてフォントが縮小することはないため、文字数の調整によって美観を担保せよ。また、すべての文字列フィールドは単一行として扱われ、埋め込み改行コード（`\\n`）はエンジンにより自動除去（正規化）されるため、文字列内に改行を含めず箇条書きや段落分割には配列要素を使用せよ。",
        "5. **文字数超過時のフェイルセーフ運用:**",
        f"   {MAX_TEXT_LEN:,}文字以内の超過であればエンジン側でエラー停止せず素通し出力されるが、テキスト枠の溢れを防ぐため原則として上限文字数以内を維持すること。",
        "6. **チャート・定量データの共通規律:**",
        *(f"   - {rule}" for rule in CHART_PROMPT_RULES),
        *prompt_lines,
        "\n---\n",
        f"## 2. テンプレート一覧カタログ（厳選{len(registry)}種）\n",
        "| ID | テンプレート名 | 左右分割 | 下段帯 | 概要・用途 |",
        "| :--- | :--- | :---: | :---: | :--- |",
        *_catalog_rows(registry),
        "\n---\n",
        "## 3. フィールド別上限文字数一覧（逆算マスターテーブル）\n",
        "| テンプレート | フィールド名 | 配置モード | 上限文字数 | フォント | 種別 | 説明・執筆ガイド |",
        "| :--- | :--- | :--- | :---: | :---: | :---: | :--- |",
        *[
            f"| `{lim.template_id}` | `{lim.field_path}` | "
            f"{'ヘッダー対応スライド共通' if lim.template_id == 'CORE-COMMON' else layout_labels[lim.layout_mode]} | "
            f"**{lim.rec_chars}** {'半角字' if lim.unit == 'char' else '字'} | {lim.font_pt:.1f} pt | "
            f"{'見出し' if lim.is_heading else '本文/セル'} | {lim.notes} |"
            for lim in all_limits
        ],
        "",
    ]
    return "\n".join(lines)


def _build_sample_deck(
    registry: Mapping[str, TemplateSpec], samples: Mapping[str, TemplateSamples]
) -> PresentationDeck:
    ordered = sorted(registry, key=natural_sort_key)
    return PresentationDeck(slides=[s for tid in ordered for s in samples[tid].deck.slides])


def _validate_deck_limits(
    deck: PresentationDeck,
    registry: Mapping[str, TemplateSpec],
    hdr: Mapping[str, FieldLimit],
    limits_map: Mapping[tuple[str, LayoutMode, str], FieldLimit],
) -> None:
    for idx, slide in enumerate(deck.slides, start=1):
        ctx = f"Sample slide[{idx}]"
        for fld, lim in hdr.items():
            if isinstance(val := getattr(slide, fld), str) and _exceeds_limit(
                used := _measure_text(val, lim.unit), lim.rec_chars
            ):
                raise ValueError(
                    f"{ctx} ({slide.template_id}) '{fld}' exceeds limit: {used:.1f} > {lim.rec_chars}."
                )
        left_mode, right_mode = slide_pane_modes(slide)
        panes: list[tuple[str, LayoutMode, BasePayload]] = [
            (slide.template_id, left_mode, slide.payload)
        ]
        if slide.right_template_id is not None and slide.right_payload is not None and right_mode:
            panes.append((slide.right_template_id, right_mode, slide.right_payload))
        for tid, mode, payload in panes:
            metas = _extract_field_metadata(registry[tid].payload_type)

            def _check(
                p: str, _ip: str, v: str, t: str = tid, m: LayoutMode = mode, c: str = ctx
            ) -> str:
                lim = limits_map[(t, m, p)]
                if _exceeds_limit(used := _measure_text(v, lim.unit), lim.rec_chars):
                    raise ValueError(
                        f"{c} ({t}:{m}) '{p}' exceeds limit: {used:.1f} > {lim.rec_chars}."
                    )
                return v

            _walk_payload_strings(payload, metas, _check)


def _pad_em_width(prefix: str, rec_chars: int, *, occurrence: int = 0) -> str:
    offset = (occurrence * _SEED_ROTATE_STEP) % len(_JA_SEED)
    rotated = f"{_JA_SEED[offset:]}{_JA_SEED[:offset]}"
    chars: list[str] = []
    used = 0.0
    for ch in prefix:
        ch_w = text_width_em(ch)
        if used + ch_w > rec_chars + _WIDTH_TOL:
            return "".join(chars)
        chars.append(ch)
        used += ch_w
    idx = 0
    while True:
        ch = rotated[idx % len(rotated)]
        ch_w = text_width_em(ch)
        if used + ch_w > rec_chars + _WIDTH_TOL:
            break
        chars.append(ch)
        used += ch_w
        idx += 1
    return "".join(chars)


def _fill_to_limit(rec_chars: int, *, ascii_only: bool = False, occurrence: int = 0) -> str:
    if not ascii_only:
        return _pad_em_width("", rec_chars, occurrence=occurrence)
    offset = (occurrence * _SEED_ROTATE_STEP) % len(_ASCII_SEED)
    rotated = f"{_ASCII_SEED[offset:]}{_ASCII_SEED[:offset]}"
    return (rotated * ((rec_chars // len(rotated)) + 1))[:rec_chars]


def _slide_template_tag(slide: SlideDefinition) -> str:
    if slide.right_template_id is not None:
        return f"[{slide.template_id}×{slide.right_template_id} {slide.split_ratio or '50:50'}] "
    return f"[{slide.template_id}] "


def _fill_payload_to_limits(
    tid: str,
    spec: TemplateSpec,
    raw_payload: BasePayload,
    mode: LayoutMode,
    limits_map: Mapping[tuple[str, LayoutMode, str], FieldLimit],
    *,
    stamp_prefix: str = "",
) -> Any:
    metas = _extract_field_metadata(spec.payload_type)
    occ = 0
    stamped = False

    def _fill(cpath: str, _ip: str, _val: str) -> str:
        nonlocal occ, stamped
        current_occ = occ
        occ += 1
        lim = limits_map[(tid, mode, cpath)]
        rec = lim.rec_chars
        if stamp_prefix and not stamped and lim.unit == "em" and rec > _measure_text(stamp_prefix):
            stamped = True
            return _pad_em_width(stamp_prefix, rec, occurrence=current_occ)
        return _fill_to_limit(rec, ascii_only=lim.unit == "char", occurrence=current_occ)

    return _walk_payload_strings(raw_payload, metas, _fill)


def _build_visual_audit_deck() -> PresentationDeck:
    registry = get_template_registry()
    samples = load_template_samples()
    limits_map = {(r.template_id, r.layout_mode, r.field_path): r for r in collect_all_rules()}
    sample_deck = _build_sample_deck(registry, samples)
    hdr_chars = {
        key: limits_map[("CORE-COMMON", "single", key)].rec_chars
        for key in ("title", "lead", "footnote", "takeaway")
    }
    lead_audit = _fill_to_limit(hdr_chars["lead"])
    tk_audit = _pad_em_width("次アクション：", hdr_chars["takeaway"])
    audit_slides: list[SlideDefinition] = []
    for s in sample_deck.slides:
        left_mode, right_mode = slide_pane_modes(s)
        tag = _slide_template_tag(s)
        renders_header = registry[s.template_id].renders_header
        updates: dict[str, Any] = {
            "payload": _fill_payload_to_limits(
                s.template_id,
                registry[s.template_id],
                s.payload,
                left_mode,
                limits_map,
                stamp_prefix="" if renders_header else tag,
            )
        }
        if s.right_template_id is not None and s.right_payload is not None and right_mode:
            updates["right_payload"] = _fill_payload_to_limits(
                s.right_template_id,
                registry[s.right_template_id],
                s.right_payload,
                right_mode,
                limits_map,
            )
        if renders_header:
            updates["title"] = _pad_em_width(tag, hdr_chars["title"])
            updates["lead"] = lead_audit
            if s.footnote is not None:
                updates["footnote"] = _pad_em_width(tag, hdr_chars["footnote"])
            if s.takeaway is not None:
                updates["takeaway"] = tk_audit
        audit_slides.append(s.model_copy(update=updates))
    return PresentationDeck(slides=audit_slides)


_WRITING_PRINCIPLES: Final[tuple[str, ...]] = (
    "各フィールドの rec_chars 以内に収め、可読性と余白確保のため原則 7〜8 割程度を目安に要約する（rec_chars は全角換算: 半角英数記号は約 0.6 字、`→※①` 等は全角扱い、ASCII 専用項目は半角文字数）。",
    "日本語スライドでは冗長な助詞・語尾を省き、端的な体言止めまたは短い名詞句で執筆する。",
    "箇条書き・比較本文・takeaway は原則「要点見出し：具体的事実・根拠」（全角コロン `：` 区切り）で冒頭太字強調を活用する（比率・時刻は半角 `:` を使用）。",
    "すべての文字列フィールドは単一行扱い（埋め込み改行 `\\n` は自動除去）のため、段落分割や箇条書きには配列要素を使用する。",
    "ヘッダー非対応テンプレート（renders_header=false）では title/lead/footnote/takeaway の指定禁止。単体スライドでは split_ratio の指定禁止。左右分割時は right_template_id と right_payload を必ずペア指定し、40% 狭幅ペインは supports_narrow_pane=true のテンプレートのみ配置する。",
)


def _strip_schema_key(node: Any, forbidden_key: str) -> Any:
    """Recursively remove internal non-standard JSON Schema keys (e.g., build-time 'quota')."""
    if isinstance(node, dict):
        return {
            k: _strip_schema_key(v, forbidden_key) for k, v in node.items() if k != forbidden_key
        }
    if isinstance(node, list):
        return [_strip_schema_key(v, forbidden_key) for v in node]
    return node


def _build_deck_schema(ordered_tids: Sequence[str]) -> dict[str, Any]:
    """Build self-contained outer PresentationDeck/SlideDefinition JSON Schema."""
    schema = PresentationDeck.model_json_schema()
    defs = schema.get("$defs")
    if isinstance(defs, dict):
        defs["TemplateId"] = {"type": "string", "enum": list(ordered_tids)}
        defs["BasePayload"] = {
            "type": "object",
            "description": "テンプレート固有ペイロード (templates[template_id].payload_schema 準拠)",
        }
    return schema


def _limit_entry(lim: FieldLimit) -> dict[str, Any]:
    return {
        "rec_chars": lim.rec_chars,
        "unit": lim.unit,
        "font_pt": lim.font_pt,
        "is_heading": lim.is_heading,
        "notes": lim.notes,
    }


def _generate_rules_json(
    registry: Mapping[str, TemplateSpec],
    all_limits: Sequence[FieldLimit],
    hdr: Mapping[str, FieldLimit],
) -> str:
    """Build machine-readable progressive-disclosure rules and per-template JSON Schemas."""
    ordered = sorted(registry, key=natural_sort_key)
    limits_by_tid: dict[str, dict[str, dict[str, dict[str, Any]]]] = {
        tid: {mode: {} for mode in modes_for_spec(registry[tid])} for tid in ordered
    }
    for lim in all_limits:
        if lim.template_id == "CORE-COMMON":
            continue
        limits_by_tid[lim.template_id][lim.layout_mode][lim.field_path] = _limit_entry(lim)
    document: dict[str, Any] = {
        "schema_version": 2,
        "width_model": {
            "full_width_em": 1.0,
            "half_width_em": SlideMaster.FONT_WIDTH_RATIO_SECONDARY,
            "full_width_eaw": ["A", "F", "W"],
            "zero_width_categories": sorted(_ZERO_WIDTH_CATEGORIES),
            "normalization": "NFC",
            "ascii_only_unit": "char",
        },
        "safety_factors": {"heading": _HEADING_SAFETY, "body": _BODY_SAFETY},
        "max_text_len": MAX_TEXT_LEN,
        "split_ratios": list(SPLIT_RATIO_WEIGHTS),
        "writing_principles": list(_WRITING_PRINCIPLES),
        "chart_prompt_rules": list(CHART_PROMPT_RULES),
        "common_frame": {fld: _limit_entry(lim) for fld, lim in sorted(hdr.items())},
        "deck_schema": _build_deck_schema(ordered),
        "catalog": [
            {
                "template_id": tid,
                "description": registry[tid].description,
                "summary_ja": registry[tid].summary_ja,
                "layout_type": registry[tid].layout_type,
                "renders_header": registry[tid].renders_header,
                "supports_split": registry[tid].supports_split,
                "supports_narrow_pane": registry[tid].supports_narrow_pane,
                "supports_takeaway": registry[tid].supports_takeaway,
                "layout_modes": list(modes_for_spec(registry[tid])),
            }
            for tid in ordered
        ],
        "templates": {
            tid: {
                "prompt_rules": list(registry[tid].prompt_rules),
                "limits": limits_by_tid[tid],
                "payload_schema": _strip_schema_key(
                    registry[tid].payload_type.model_json_schema(), "quota"
                ),
            }
            for tid in ordered
        },
    }
    return json.dumps(document, ensure_ascii=False, indent=2) + "\n"


def _expected_text_artifacts(repo_root: Path) -> dict[Path, str | None]:
    registry = get_template_registry()
    samples = load_template_samples()
    all_limits = collect_all_rules()
    hdr = {lim.field_path: lim for lim in all_limits if lim.template_id == "CORE-COMMON"}
    limits_map = {(r.template_id, r.layout_mode, r.field_path): r for r in all_limits}
    sample_deck = _build_sample_deck(registry, samples)
    _validate_deck_limits(sample_deck, registry, hdr, limits_map)
    readme_path = repo_root / "README.md"
    return {
        repo_root / "artifacts" / "AI_SLIDE_RULES.md": _generate_rules_markdown(
            registry, all_limits, hdr
        ),
        repo_root / "artifacts" / "ai_slide_rules.json": _generate_rules_json(
            registry, all_limits, hdr
        ),
        repo_root / "examples" / "sample_deck.json": (
            json.dumps(
                sample_deck.model_dump(mode="json", exclude_none=True),
                ensure_ascii=False,
                indent=2,
            )
            + "\n"
        ),
        readme_path: (
            _sync_readme(readme_path.read_text(encoding="utf-8"), registry, hdr)
            if readme_path.is_file()
            else None
        ),
    }


def _emit_audit_json(payload: dict[str, Any]) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def _run_audit_cli(audit_target: str, *, over_only: bool = False) -> int:
    """Run non-destructive pre-flight layout audit on a deck JSON file or '-' (STDIN)."""
    source = sys.stdin.buffer if audit_target == "-" else Path(audit_target)
    try:
        deck = load_deck_bounded(source)
    except Exception as exc:
        code, payload = format_deck_load_error(exc)
        _emit_audit_json(payload)
        return code

    try:
        fields = audit_deck(deck)
    except Exception as exc:
        code, payload = format_engine_error(exc)
        _emit_audit_json(payload)
        return code

    over_count = sum(1 for f in fields if f.status == "over")
    reported = [f for f in fields if f.status == "over"] if over_only else list(fields)
    _emit_audit_json(
        {
            "event": "deck_audit_report",
            "status": "ok" if over_count == 0 else "over_budget",
            "total_slides": len(deck.slides),
            "over_budget_count": over_count,
            "fields": [asdict(f) for f in reported],
        }
    )
    return 0 if over_count == 0 else 1


def main() -> int:
    """Execute devtools CLI: synchronize, check drift, or run pre-flight deck audit."""
    parser = StrictArgumentParser(
        description="Slide Engine Devtools - Artifact sync & pre-flight layout audit CLI"
    )
    group = parser.add_mutually_exclusive_group()
    group.add_argument(
        "--check",
        action="store_true",
        help="Verify zero-drift across derived files without modifying disk (exit 1 on drift)",
    )
    group.add_argument(
        "--audit",
        metavar="PATH",
        help="Run pre-flight layout capacity audit on a deck JSON file (or '-' for STDIN)",
    )
    parser.add_argument(
        "--over-only",
        action="store_true",
        help="With --audit, emit only over-budget fields to reduce JSON size",
    )
    try:
        args = parser.parse_args()
    except CliUsageError as exc:
        _emit_audit_json({"event": "cli_usage_error", "message": str(exc)})
        return 1
    if args.audit is not None:
        return _run_audit_cli(args.audit, over_only=args.over_only)
    if args.over_only:
        _emit_audit_json({"event": "cli_usage_error", "message": "--over-only requires --audit."})
        return 1

    repo_root = _resolve_repo_root()
    expected = _expected_text_artifacts(repo_root)

    if args.check:
        drifted = [
            p.relative_to(repo_root).as_posix()
            for p, text in expected.items()
            if text is None or not p.is_file() or p.read_text(encoding="utf-8") != text
        ]
        if drifted:
            sys.stderr.write(
                "Out-of-sync derived files detected (run 'python -m slide_engine.devtools'): "
                f"{', '.join(drifted)}\n"
            )
            return 1
        prs, _ = generate_presentation(_build_visual_audit_deck())
        prs.save(io.BytesIO())
        print("[OK] All derived files are synchronized (zero drift).")
        return 0

    print(">>> Slide Engine Devtools: Running reverse calculations and synchronizing artifacts...")
    for file_path, content in expected.items():
        if content is None:
            raise FileNotFoundError(f"Required tracked file missing: {file_path}")
        file_path.parent.mkdir(parents=True, exist_ok=True)
        file_path.write_text(content, encoding="utf-8", newline="\n")
        print(f"[OK] Synchronized: {file_path.resolve()}")
    prs, summary = generate_presentation(_build_visual_audit_deck())
    deck_path = repo_root / "artifacts" / "visual_check_deck.pptx"
    deck_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(deck_path))
    print(
        f"[OK] Generated visual check deck: {deck_path.resolve()} "
        f"({summary['rendered_slides']} slides, {summary['duration_ms']}ms)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

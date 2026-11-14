"""Development tool for automated rule generation, sample synchronization, and visual deck creation.

Build-time utility that hooks into template rendering pipelines, captures bounding boxes
and fixed typography parameters, calculates safe character counts, and synchronizes:
1. artifacts/AI_SLIDE_RULES.md (Deterministic system prompt rules for LLM prompting)
2. examples/sample_deck.json (Deterministic E2E sample deck from template SSOT specs)
3. README.md (Template catalog table between BEGIN/END_TEMPLATE_CATALOG markers)
4. artifacts/visual_check_deck.pptx (Visual audit deck with exact recommended text lengths)
"""

from __future__ import annotations

import argparse
import json
import math
import re
import subprocess
import sys
import types
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import dataclass, replace
from functools import cache
from pathlib import Path
from typing import Annotated, Any, Final, Literal, TypeAliasType, get_args, get_origin

from pydantic import BaseModel, Field, StrictFloat, StrictInt, TypeAdapter, ValidationError

from slide_engine.controller import (
    add_clean_slide,
    build_dynamic_dispatch_table,
    create_presentation,
    generate_presentation,
    render_standard_header,
)
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    SlideMaster,
    natural_sort_key,
    observe_layout,
)
from slide_engine.models import (
    BasePayload,
    PresentationDeck,
    SlideDefinition,
    TemplateSpec,
    get_template_registry,
)

FIELD_MARKER_REGEX = re.compile(r"__FIELD:([a-zA-Z0-9_.\[\]]+?)__", re.IGNORECASE)
REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent.parent
CATALOG_START_MARKER: Final[str] = "<!-- BEGIN_TEMPLATE_CATALOG -->"
CATALOG_END_MARKER: Final[str] = "<!-- END_TEMPLATE_CATALOG -->"

SAMPLE_JAPANESE_SEED = (
    "次世代エンタープライズ統合データ基盤刷新計画の策定と段階的移行アプローチに関する戦略的提言。"
    "全社横断的なデータガバナンスとリアルタイム分析パイプラインの構築を通じて、意思決定の迅速化と"
    "業務プロセスの抜本的効率化を強力に牽引する。クラウドネイティブアーキテクチャの導入により運用コストを"
    "削減し、ミッションクリティカルな要件にも耐えうる高可用性と堅牢なセキュリティ統制を両立させる。"
)

_QUOTA_ADAPTER: Final[TypeAdapter[tuple[StrictInt, StrictInt]]] = TypeAdapter(
    tuple[StrictInt, StrictInt]
)
_RATIO_QUOTA_ADAPTER: Final[TypeAdapter[StrictFloat | StrictInt]] = TypeAdapter(
    Annotated[StrictFloat | StrictInt, Field(gt=0.0, le=1.0)]
)


class _SafeFormatDict(dict[str, Any]):
    """Format mapping that leaves unresolved '{key}' placeholders intact."""

    def __missing__(self, key: str) -> str:
        return f"{{{key}}}"


@dataclass(frozen=True, slots=True)
class FieldMeta:
    """Field metadata resolved from Pydantic models for build-time calculations."""

    field_path: str
    description: str = ""
    quota: tuple[int, int] | None = None
    ratio_quota: float | None = None
    rule_group: str | None = None
    is_literal: bool = False

    def format_description(self, **kwargs: Any) -> str:
        """Format description substituting dynamic placeholders safely."""
        return self.description.format_map(_SafeFormatDict(kwargs))


def iter_annotation_targets(annotation: Any) -> Iterator[Any]:
    """Yield unwrapped type targets across PEP 695 TypeAliasType, Annotated, unions, and containers."""
    if isinstance(annotation, TypeAliasType):
        yield from iter_annotation_targets(annotation.__value__)
        return
    origin = get_origin(annotation)
    args = get_args(annotation)
    if origin is Annotated and args:
        yield from iter_annotation_targets(args[0])
        return
    if origin in (types.UnionType, list, Sequence, tuple, set) and args:
        for arg in args:
            if arg is not type(None):
                yield from iter_annotation_targets(arg)
        return
    yield annotation


def unwrap_model_type(annotation: Any) -> type[BasePayload] | None:
    """Extract a BasePayload subclass from an annotation if present."""
    for target in iter_annotation_targets(annotation):
        if isinstance(target, type) and issubclass(target, BasePayload):
            return target
    return None


def _is_literal_annotation(annotation: Any) -> bool:
    """Return True if annotation is or contains a Literal type."""
    return any(get_origin(target) is Literal for target in iter_annotation_targets(annotation))


_ALLOWED_EXTRA_KEYS: Final[frozenset[str]] = frozenset({"quota", "ratio_quota", "rule_group"})


def _validate_quota_value(raw_quota: Any) -> tuple[int, int] | None:
    """Validate quota tuple (max_chars, rec_chars) with 1 <= rec_chars <= max_chars."""
    if raw_quota is None:
        return None
    try:
        max_c, rec_c = _QUOTA_ADAPTER.validate_python(raw_quota)
    except ValidationError as exc:
        raise ValueError(f"Invalid 'quota' metadata {raw_quota!r}: must be (int, int).") from exc
    if rec_c <= 0 or max_c < rec_c:
        raise ValueError(
            f"Invalid 'quota' bounds ({max_c}, {rec_c}): require 1 <= rec_chars <= max_chars."
        )
    return max_c, rec_c


def _validate_ratio_quota_value(raw_ratio: Any) -> float | None:
    """Validate ratio_quota float in (0.0, 1.0]."""
    if raw_ratio is None:
        return None
    try:
        return float(_RATIO_QUOTA_ADAPTER.validate_python(raw_ratio))
    except ValidationError as exc:
        raise ValueError(
            f"Invalid 'ratio_quota' metadata {raw_ratio!r}: must be in (0.0, 1.0]."
        ) from exc


def _parse_field_extras(
    raw_extra: Any,
) -> tuple[tuple[int, int] | None, float | None, str | None]:
    """Validate and extract quota, ratio_quota, and rule_group; fail closed on invalid extras."""
    if raw_extra is None:
        return None, None, None
    if not isinstance(raw_extra, Mapping):
        raise ValueError(f"json_schema_extra must be a mapping, got {type(raw_extra).__name__}.")
    unknown_keys = set(raw_extra.keys()) - _ALLOWED_EXTRA_KEYS
    if unknown_keys:
        raise ValueError(f"Unknown json_schema_extra keys: {sorted(unknown_keys)}.")
    quota = _validate_quota_value(raw_extra.get("quota"))
    ratio_quota = _validate_ratio_quota_value(raw_extra.get("ratio_quota"))
    rule_group = raw_extra.get("rule_group")
    if rule_group is not None and (not isinstance(rule_group, str) or not rule_group.strip()):
        raise ValueError(f"Invalid 'rule_group' metadata: {rule_group!r}.")
    return quota, ratio_quota, rule_group


@cache
def extract_field_metadata(
    model_cls: type[BaseModel],
    prefix: str = "",
) -> dict[str, FieldMeta]:
    """Recursively extract field metadata and rule_group aliases from a Pydantic model."""
    results: dict[str, FieldMeta] = {}
    pfx = f"{prefix}." if prefix else ""
    for name, field_info in model_cls.model_fields.items():
        quota, ratio_quota, rule_group = _parse_field_extras(field_info.json_schema_extra)
        canonical_path = f"{pfx}{rule_group or name}"
        raw_path = f"{pfx}{name}"
        meta = FieldMeta(
            field_path=canonical_path,
            description=field_info.description or "",
            quota=quota,
            ratio_quota=ratio_quota,
            rule_group=rule_group,
            is_literal=_is_literal_annotation(field_info.annotation),
        )
        if (sub_model := unwrap_model_type(field_info.annotation)) is not None:
            for path, child_meta in extract_field_metadata(sub_model, canonical_path).items():
                results[path] = child_meta
                results.setdefault(f"{raw_path}{path[len(canonical_path) :]}", child_meta)
        results.setdefault(canonical_path, meta)
        results.setdefault(raw_path, meta)
    return results


type LayoutMode = Literal["single", "secondary"]
type SecondaryVariant = Literal["none", "split", "dense"]


@dataclass(frozen=True, slots=True)
class FieldLimit:
    """Calculated character limits and styling metadata for a payload field."""

    field_path: str
    template_id: str
    layout_mode: LayoutMode
    font_pt: float
    max_chars: int
    rec_chars: int
    is_heading: bool
    notes: str = ""


# ----------------------------------------------------------------------
# 1. Generic Marked Payload Construction (SSOT & Zero-Touch)
# ----------------------------------------------------------------------


def _transform_payload_strings(
    data: Any,
    metas: Mapping[str, FieldMeta],
    transform_fn: Callable[[str, str], str],
    path: str = "",
) -> Any:
    """Recursively traverse payload data and apply transform_fn to non-Literal string leaves."""
    match data:
        case str():
            meta = metas.get(path)
            if meta is not None and meta.is_literal:
                return data
            canonical_path = meta.field_path if meta is not None else path
            return transform_fn(canonical_path, data)
        case Mapping():
            return {
                k: _transform_payload_strings(
                    v,
                    metas,
                    transform_fn,
                    f"{path}.{k}" if path else k,
                )
                for k, v in data.items()
            }
        case list() | tuple():
            return [_transform_payload_strings(item, metas, transform_fn, path) for item in data]
        case _:
            return data


def resolve_secondary_variant(spec: TemplateSpec) -> SecondaryVariant:
    """Classify a template's secondary layout mode ('split', 'dense', or 'none')."""
    if spec.supports_split:
        return "split"
    if spec.secondary_sample_payload is not None:
        return "dense"
    return "none"


def has_secondary_layout(spec: TemplateSpec) -> bool:
    """Return True if spec supports horizontal split or defines a secondary dense sample."""
    return resolve_secondary_variant(spec) != "none"


def effective_secondary_payload(spec: TemplateSpec) -> Mapping[str, Any]:
    """Return secondary sample payload when present, falling back to sample_payload."""
    return (
        spec.secondary_sample_payload
        if spec.secondary_sample_payload is not None
        else spec.sample_payload
    )


def create_marked_payload(template_id: str, is_secondary: bool = False) -> dict[str, Any]:
    """Create marked dummy payload conforming to representative element count specs."""
    spec = get_template_registry().get(template_id)
    if spec is None:
        raise ValueError(f"Unknown template ID: '{template_id}'.")

    base_sample = effective_secondary_payload(spec) if is_secondary else spec.sample_payload
    metas = extract_field_metadata(spec.payload_type)
    marked = _transform_payload_strings(
        base_sample,
        metas=metas,
        transform_fn=lambda cpath, val: (
            f"__FIELD:{cpath}__" if cpath and not val.startswith("__FIELD:") else val
        ),
    )
    if not isinstance(marked, dict):
        raise TypeError(f"Payload for template '{template_id}' must be a dictionary.")
    return marked


# ----------------------------------------------------------------------
# 2. Rendering Interception and Reverse Calculation
# ----------------------------------------------------------------------


def _extract_description_kwargs(payload: BasePayload) -> dict[str, Any]:
    """Extract formatting variables from payload for dynamic description templating."""
    kwargs: dict[str, Any] = {}
    known_aliases = {
        "headers": "num_cols",
        "rows": "num_rows",
        "categories": "num_cats",
        "series": "num_series",
    }
    for field_name in payload.__class__.model_fields:
        val = getattr(payload, field_name, None)
        if val is not None and isinstance(val, (list, tuple)):
            count = len(val)
            kwargs[f"num_{field_name}"] = count
            if field_name in known_aliases:
                kwargs[known_aliases[field_name]] = count
    return kwargs


def _compute_body_budget(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> tuple[float, float]:
    """Return (body_h_pt, fixed_h_pt) for variable-height and fixed-line paragraphs."""
    fixed_h_pt = sum(
        spec.effective_max_lines * spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
        + (spec.space_after_pt or 0.0)
        for spec in specs
        if spec.effective_max_lines is not None
    )
    body_count = sum(1 for spec in specs if spec.effective_max_lines is None)
    body_h_pt = max(0.0, box.height.pt - fixed_h_pt) / body_count if body_count else 0.0
    return body_h_pt, fixed_h_pt


def _compute_spec_limits(
    box: BoundingBox,
    spec: ParagraphSpec,
    body_h_pt: float,
    fixed_h_pt: float = 0.0,
) -> tuple[int, int]:
    """Compute (max_chars, rec_chars) for a single paragraph specification."""
    char_width_pt = (
        spec.font_pt * SlideMaster.FONT_WIDTH_RATIO_SECONDARY
        if spec.font_family == SlideMaster.FONT_FAMILY_SECONDARY
        else spec.font_pt
    )
    chars_per_line = max(1, math.floor(box.width.pt / char_width_pt))
    line_height = spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER

    if spec.effective_max_lines is not None:
        space_after = spec.space_after_pt or 0.0
        other_fixed_h = max(
            0.0, fixed_h_pt - (spec.effective_max_lines * line_height + space_after)
        )
        avail_h_pt = max(0.0, box.height.pt - other_fixed_h - space_after)
        max_lines = min(spec.effective_max_lines, max(1, math.floor(avail_h_pt / line_height)))
    else:
        max_lines = max(1, math.floor(body_h_pt / line_height))

    max_chars = chars_per_line * max_lines
    safety_factor = 0.90 if spec.effective_is_heading else 0.80
    return max_chars, max(1, math.floor(max_chars * safety_factor))


def _resolve_marker_names(
    raw_markers: Sequence[str],
    metas: Mapping[str, FieldMeta],
) -> list[str]:
    """Normalize extracted marker names case-insensitively against registered FieldMeta keys."""
    lower_index = {key.lower(): key for key in metas}
    resolved: list[str] = []
    for raw in raw_markers:
        if raw in metas:
            resolved.append(raw)
        else:
            resolved.append(lower_index.get(raw.lower(), raw))
    return resolved


def _resolve_marker_cap(
    meta: FieldMeta | None,
    avail: int,
    *,
    is_rec: bool,
) -> int | None:
    """Compute desired upper cap for a marker from quota and/or ratio_quota, or None if main."""
    if meta is None:
        return None
    bounds: list[int] = []
    if meta.quota is not None:
        bounds.append(meta.quota[1] if is_rec else meta.quota[0])
    if meta.ratio_quota is not None:
        bounds.append(max(1, math.floor(avail * meta.ratio_quota)))
    return min(bounds) if bounds else None


def _allocate_marker_budget(avail: int, caps: Sequence[int | None]) -> list[int]:
    """Allocate character budget across constrained and main markers while guaranteeing >= 1 each."""
    n = len(caps)
    allocs = [1] * n
    spare = max(0, avail - n)

    for idx, cap in enumerate(caps):
        if cap is not None:
            grant = min(max(0, cap - 1), spare)
            allocs[idx] += grant
            spare -= grant

    main_indices = [idx for idx, cap in enumerate(caps) if cap is None]
    if main_indices:
        share = spare // len(main_indices)
        for idx in main_indices:
            allocs[idx] += share
    return allocs


def _extract_marker_limits(
    text: str,
    max_chars: int,
    rec_chars: int,
    metas: dict[str, FieldMeta],
) -> list[tuple[str, int, int]]:
    """Extract field markers and distribute character capacity across quota and main fields."""
    raw_markers = FIELD_MARKER_REGEX.findall(text)
    if not raw_markers:
        return []
    markers = _resolve_marker_names(raw_markers, metas)

    decor_len = len(FIELD_MARKER_REGEX.sub("", text))
    avail_max = max(len(markers), max_chars - decor_len)
    avail_rec = max(len(markers), rec_chars - decor_len)

    max_caps = [_resolve_marker_cap(metas.get(m), avail_max, is_rec=False) for m in markers]
    rec_caps = [_resolve_marker_cap(metas.get(m), avail_rec, is_rec=True) for m in markers]
    max_allocs = _allocate_marker_budget(avail_max, max_caps)
    rec_allocs = _allocate_marker_budget(avail_rec, rec_caps)

    return [
        (m, m_max, min(m_max, m_rec))
        for m, m_max, m_rec in zip(markers, max_allocs, rec_allocs, strict=True)
    ]


def calculate_stack_limits(
    box: BoundingBox,
    specs: Sequence[ParagraphSpec],
    template_id: str,
    layout_mode: LayoutMode,
    metas: dict[str, FieldMeta],
    format_kwargs: dict[str, Any],
) -> list[FieldLimit]:
    """Calculate character limits for each marked field in a paragraph stack."""
    active_specs = [s for s in specs if s.text and s.text.strip()]
    body_h_pt, fixed_h_pt = _compute_body_budget(box, active_specs)
    results: list[FieldLimit] = []
    for spec in active_specs:
        assert spec.text is not None
        max_c, rec_c = _compute_spec_limits(box, spec, body_h_pt, fixed_h_pt)
        for m_path, m_max, m_rec in _extract_marker_limits(spec.text, max_c, rec_c, metas):
            meta = metas.get(m_path)
            results.append(
                FieldLimit(
                    field_path=m_path,
                    template_id=template_id,
                    layout_mode=layout_mode,
                    font_pt=spec.font_pt,
                    max_chars=m_max,
                    rec_chars=m_rec,
                    is_heading=spec.effective_is_heading,
                    notes=meta.format_description(**format_kwargs) if meta else m_path,
                )
            )
    return results


# ----------------------------------------------------------------------
# 3. Template Reverse Calculation Execution Runner
# ----------------------------------------------------------------------


def _create_dummy_slide(prs: Any | None = None) -> Any:
    """Create an in-memory blank slide, reusing an existing Presentation when supplied."""
    target_prs = prs if prs is not None else create_presentation()
    return add_clean_slide(target_prs, "blank")


def _observe_and_calculate(
    render_call: Callable[[], object],
    template_id: str,
    layout_mode: LayoutMode,
    metas: dict[str, FieldMeta],
    format_kwargs: dict[str, Any],
) -> list[FieldLimit]:
    """Execute render_call under layout observation and aggregate conservative field limits."""
    raw_limits: list[FieldLimit] = []

    def _hook(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        raw_limits.extend(
            calculate_stack_limits(box, specs, template_id, layout_mode, metas, format_kwargs)
        )

    with observe_layout(_hook):
        render_call()

    grouped: dict[tuple[str, str, str], FieldLimit] = {}
    for lim in raw_limits:
        key = (lim.template_id, lim.layout_mode, lim.field_path)
        if (prev := grouped.get(key)) is None:
            grouped[key] = lim
        else:
            grouped[key] = replace(
                lim,
                max_chars=min(prev.max_chars, lim.max_chars),
                rec_chars=min(prev.rec_chars, lim.rec_chars),
            )
    return list(grouped.values())


def calculate_header_limits(prs: Any | None = None) -> list[FieldLimit]:
    """Calculate reverse character limits for standard slide header and lead text."""
    slide = _create_dummy_slide(prs)
    limits = _observe_and_calculate(
        lambda: render_standard_header(
            slide,
            title="__FIELD:title__",
            subtitle="__FIELD:subtitle__",
            lead_text="__FIELD:lead_text__",
        ),
        template_id="CORE-COMMON",
        layout_mode="single",
        metas=extract_field_metadata(SlideDefinition),
        format_kwargs={},
    )
    return sorted(limits, key=lambda lim: lim.field_path)


def _resolve_probe_box(spec: TemplateSpec, layout_mode: LayoutMode) -> BoundingBox:
    """Resolve effective body bounding box for single, split, or dense layout probing."""
    base_box = (
        SlideMaster.get_body_box_with_lead(has_lead_text=True)[1]
        if spec.renders_header
        else SlideMaster.CONTENT_BOX
    )
    if layout_mode == "secondary" and resolve_secondary_variant(spec) == "split":
        return base_box.split_horizontal(0.5)[0]
    return base_box


def _collect_injected_marker_paths(data: Any) -> set[str]:
    """Recursively collect canonical field paths from injected __FIELD:<path>__ markers."""
    paths: set[str] = set()
    match data:
        case str() if data.startswith("__FIELD:") and data.endswith("__"):
            paths.add(data[8:-2])
        case Mapping():
            for v in data.values():
                paths.update(_collect_injected_marker_paths(v))
        case list() | tuple():
            for item in data:
                paths.update(_collect_injected_marker_paths(item))
    return paths


def run_template_reverse_calculation(
    template_id: str,
    spec: TemplateSpec,
    is_secondary: bool,
    dispatch_table: Mapping[str, Any],
    prs: Any | None = None,
) -> list[FieldLimit]:
    """Execute dummy rendering and calculate reverse character limits for a template."""
    if is_secondary and resolve_secondary_variant(spec) == "none":
        return []
    renderer = dispatch_table.get(template_id)
    if renderer is None:
        raise ValueError(f"No renderer found for template '{template_id}'.")

    layout_mode: LayoutMode = "secondary" if is_secondary else "single"
    box = _resolve_probe_box(spec, layout_mode)
    marked_dict = create_marked_payload(template_id, is_secondary)
    expected_paths = _collect_injected_marker_paths(marked_dict)
    payload_obj = spec.payload_type.model_validate(marked_dict)
    slide = _create_dummy_slide(prs)
    limits = _observe_and_calculate(
        lambda: renderer(slide, payload_obj, box),
        template_id=template_id,
        layout_mode=layout_mode,
        metas=extract_field_metadata(spec.payload_type),
        format_kwargs=_extract_description_kwargs(payload_obj),
    )
    captured_paths = {lim.field_path for lim in limits}
    if captured_paths != expected_paths:
        missing = sorted(expected_paths - captured_paths)
        raise RuntimeError(
            f"Template '{template_id}' ({layout_mode}) failed to notify layout observer "
            f"for field marker(s): {missing}."
        )
    return limits


def collect_all_rules(
    registry: Mapping[str, TemplateSpec],
) -> list[FieldLimit]:
    """Run reverse calculations for all registered templates across single and split layouts."""
    dispatch_table = build_dynamic_dispatch_table()
    scratch_prs = create_presentation()
    all_limits = calculate_header_limits(scratch_prs)

    for tid in sorted(registry.keys(), key=natural_sort_key):
        spec = registry[tid]
        all_limits.extend(
            run_template_reverse_calculation(tid, spec, False, dispatch_table, scratch_prs)
        )
        if has_secondary_layout(spec):
            all_limits.extend(
                run_template_reverse_calculation(tid, spec, True, dispatch_table, scratch_prs)
            )

    return all_limits


# ----------------------------------------------------------------------
# 4. Deterministic Markdown Rule Specification Generator
# ----------------------------------------------------------------------


def _resolve_layout_label(
    lim: FieldLimit,
    registry: Mapping[str, TemplateSpec],
) -> str:
    """Resolve display label for a FieldLimit's template and layout mode."""
    if lim.template_id == "CORE-COMMON":
        return "全スライド共通"
    if lim.layout_mode == "single":
        return "単体全幅 (100%)"
    spec = registry.get(lim.template_id)
    if spec is not None and spec.secondary_mode_label:
        return spec.secondary_mode_label
    if spec is not None and resolve_secondary_variant(spec) == "dense":
        return "高密度"
    return "左右分割 (50%)"


def _format_markdown_row(lim: FieldLimit, registry: Mapping[str, TemplateSpec]) -> str:
    """Format a single FieldLimit into a clean Markdown table row."""
    layout_label = _resolve_layout_label(lim, registry)
    heading_str = "見出し" if lim.is_heading else "本文/セル"
    return (
        f"| `{lim.template_id}` | `{lim.field_path}` | {layout_label} | "
        f"**{lim.rec_chars}** 字 | {lim.max_chars} 字 | {lim.font_pt:.1f} pt | "
        f"{heading_str} | {lim.notes} |"
    )


def _format_catalog_table_rows(registry: Mapping[str, TemplateSpec]) -> list[str]:
    """Format deterministic Markdown table rows summarizing all registered templates."""
    rows: list[str] = []
    for tid in sorted(registry.keys(), key=natural_sort_key):
        spec = registry[tid]
        split_mark = "対応" if spec.supports_split else "不可"
        doc_summary = spec.summary_ja.strip().splitlines()[0].strip()
        rows.append(f"| `{tid}` | {spec.description} | {split_mark} | {doc_summary} |")
    return rows


def generate_catalog_markdown_block(registry: Mapping[str, TemplateSpec]) -> str:
    """Generate marker-delimited Markdown template catalog block for README synchronization."""
    lines = [
        CATALOG_START_MARKER,
        f"登録テンプレート数: **{len(registry)}種**（`src/slide_engine/render_core_*.py` から自動同期）",
        "",
        "| ID | テンプレート名 | 左右分割 | 用途・構造制約 |",
        "| :--- | :--- | :---: | :--- |",
        *_format_catalog_table_rows(registry),
        CATALOG_END_MARKER,
    ]
    return "\n".join(lines)


def sync_markdown_catalog(markdown_text: str, registry: Mapping[str, TemplateSpec]) -> str:
    """Replace marker-delimited catalog region in markdown_text with synchronized table."""
    start_idx = markdown_text.find(CATALOG_START_MARKER)
    end_idx = markdown_text.find(CATALOG_END_MARKER)
    if start_idx == -1 or end_idx == -1 or end_idx < start_idx:
        raise ValueError(
            f"Markdown catalog markers '{CATALOG_START_MARKER}' .. '{CATALOG_END_MARKER}' not found."
        )
    end_pos = end_idx + len(CATALOG_END_MARKER)
    return (
        f"{markdown_text[:start_idx]}"
        f"{generate_catalog_markdown_block(registry)}"
        f"{markdown_text[end_pos:]}"
    )


def generate_rules_markdown(
    registry: Mapping[str, TemplateSpec],
    all_limits: list[FieldLimit],
) -> str:
    """Generate deterministic, timestamp-independent AI_SLIDE_RULES.md content."""
    # Resolve dynamic limits for header guidance
    header_map = {lim.field_path: lim for lim in all_limits if lim.template_id == "CORE-COMMON"}
    t_lim = header_map["title"]
    s_lim = header_map["subtitle"]
    l_lim = header_map["lead_text"]
    t_cpl = t_lim.max_chars // 2

    _, body_box_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)
    body_h_in = body_box_lead.height.inches

    lines: list[str] = [
        "# Slide Engine - AI 執筆プロンプト・文字数ルール定義書 (AI_SLIDE_RULES.md)",
        "",
        "本ドキュメントは、生成AI（LLM）が Slide Engine 向けにスライド構成およびテキスト本文を生成する際の**絶対遵守ルール定義書**である。",
        "開発ツール（`src/slide_engine/devtools.py`）により、テンプレートの幾何寸法および固定フォントサイズから数学的に自動逆算された単一情報源（SSOT）である。",
        "",
        "---",
        "",
        "## 1. 執筆基本原則（LLM Prompting Guidelines）",
        "",
        "1. **スライド共通ヘッダー（title, subtitle, lead_text）の厳格遵守:**",
        f"   - **`title`（スライドメインタイトル / {t_lim.font_pt:.0f}pt）:** 推奨 **{t_lim.rec_chars}** 字（上限 {t_lim.max_chars} 字 / 最大2行）。1行あたり約{t_cpl}字を目安に、スライドのコアメッセージや結論を端的に提示せよ。",
        f"   - **`subtitle`（カテゴリ・トラッカー / {s_lim.font_pt:.0f}pt）:** 推奨 **{s_lim.rec_chars}** 字（上限 {s_lim.max_chars} 字 / 1行）。英大文字や章・アジェンダ名を簡潔に表記せよ。",
        f"   - **`lead_text`（要約リード文 / {l_lim.font_pt:.1f}pt）:** 推奨 **{l_lim.rec_chars}** 字（上限 {l_lim.max_chars} 字 / **1行厳守**）。背景カードの縦幅制約から2行以上の折り返しは枠溢れを起こすため、エグゼクティブサマリーとして必ず1行に凝縮せよ。",
        "2. **推奨文字数（Recommended Chars）の遵守:**",
        f"   各フィールドには見出し安全率90%、本文/セル安全率80%を適用した推奨文字数が定義されている。テキストはこの文字数以内に収まるよう簡潔に要約・執筆せよ。リード文（`lead_text`）配置時の実効ボディ高（{body_h_in:.3f} in）に基づき安全に逆算されている。",
        "3. **体言止めと箇条書きの徹底:**",
        "   日本語スライドでは冗長な助詞や語尾（「〜であります」「〜について検討する」等）を省き、端的な体言止めや短い名詞句で執筆せよ。",
        "4. **固定タイポグラフィとデザイン統一:**",
        "   全社標準デザインに基づき、フォントサイズは全カード・全スライドで完全に固定されている。文字数に応じてフォントが縮小することはないため、文字数の調整によって美観を担保せよ。",
        "5. **文字数超過時のフェイルセーフ運用:**",
        "   1,000文字以内の超過であればエンジン側でエラー停止せず素通し出力されるが、テキスト枠の溢れを防ぐため原則として推奨文字数以内を維持すること。",
        "",
        "---",
        "",
        f"## 2. テンプレート一覧カタログ（厳選{len(registry)}種）",
        "",
        "| ID | テンプレート名 | 左右分割 | 概要・用途 |",
        "| :--- | :--- | :---: | :--- |",
        *_format_catalog_table_rows(registry),
    ]

    lines.extend(
        [
            "",
            "---",
            "",
            "## 3. フィールド別推奨文字数・物理上限一覧（逆算マスターテーブル）",
            "",
            "| テンプレート | フィールド名 | 配置モード | 推奨文字数 | 物理上限 | フォント | 種別 | 説明・執筆ガイド |",
            "| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :--- |",
        ]
    )

    sorted_limits = sorted(
        all_limits,
        key=lambda lim: (
            lim.template_id != "CORE-COMMON",
            natural_sort_key(lim.template_id),
            lim.layout_mode != "single",
            lim.field_path,
        ),
    )

    for lim in sorted_limits:
        lines.append(_format_markdown_row(lim, registry))

    lines.append("")
    return "\n".join(lines)


# ----------------------------------------------------------------------
# 5. Visual Audit Deck Generator (visual_check_deck.pptx)
# ----------------------------------------------------------------------


def generate_exact_japanese_text(target_len: int) -> str:
    """Generate Japanese business dummy text of exactly target_len characters."""
    if target_len <= 0:
        return ""
    repeats = (target_len // len(SAMPLE_JAPANESE_SEED)) + 1
    return (SAMPLE_JAPANESE_SEED * repeats)[:target_len]


def _build_audit_payload(
    tid: str,
    spec: TemplateSpec,
    layout_mode: LayoutMode,
    limits_map: Mapping[tuple[str, LayoutMode, str], int],
) -> Any:
    """Populate representative sample payload with exact recommended Japanese text lengths."""
    raw_sample = (
        effective_secondary_payload(spec) if layout_mode == "secondary" else spec.sample_payload
    )
    return _transform_payload_strings(
        raw_sample,
        metas=extract_field_metadata(spec.payload_type),
        transform_fn=lambda cpath, val: (
            generate_exact_japanese_text(rec_chars)
            if (rec_chars := limits_map.get((tid, layout_mode, cpath))) and rec_chars > 0
            else val
        ),
    )


def _build_single_and_dense_audit_slides(
    ordered_tids: Sequence[str],
    registry: Mapping[str, TemplateSpec],
    limits_map: Mapping[tuple[str, LayoutMode, str], int],
) -> list[SlideDefinition]:
    """Build single full-width slides and non-split dense secondary verification slides."""
    slides: list[SlideDefinition] = []
    for tid in ordered_tids:
        spec = registry[tid]
        single_payload = _build_audit_payload(tid, spec, "single", limits_map)
        if spec.renders_header:
            title = f"{spec.description} 単体検証"
            lead_text: str | None = (
                f"{spec.description} の固定フォントおよび共通余白の視覚的境界検証。"
            )
        else:
            title = str(single_payload.get("title", f"{spec.description} 検証"))
            lead_text = None

        slides.append(
            SlideDefinition(
                template_id=tid,
                title=title,
                lead_text=lead_text,
                payload=single_payload,
            )
        )

        if resolve_secondary_variant(spec) == "dense":
            mode_label = spec.secondary_mode_label or "高密度"
            slides.append(
                SlideDefinition(
                    template_id=tid,
                    title=f"{spec.description} 検証 ({mode_label})",
                    lead_text=f"{spec.description} ({mode_label}) の視覚的境界検証。",
                    payload=_build_audit_payload(tid, spec, "secondary", limits_map),
                )
            )
    return slides


def _build_split_audit_slides(
    ordered_tids: Sequence[str],
    registry: Mapping[str, TemplateSpec],
    limits_map: Mapping[tuple[str, LayoutMode, str], int],
) -> list[SlideDefinition]:
    """Build paired horizontal split verification slides across all split-capable templates."""
    split_tids = [
        tid for tid in ordered_tids if resolve_secondary_variant(registry[tid]) == "split"
    ]
    slides: list[SlideDefinition] = []
    for i in range(0, len(split_tids), 2):
        left_tid = split_tids[i]
        right_tid = split_tids[i + 1] if i + 1 < len(split_tids) else split_tids[0]
        left_spec, right_spec = registry[left_tid], registry[right_tid]
        slides.append(
            SlideDefinition(
                template_id=left_tid,
                title=(
                    f"左右分割配置検証: {left_tid} ({left_spec.description}) + "
                    f"{right_tid} ({right_spec.description})"
                ),
                lead_text=f"{left_tid} と {right_tid} の左右分割ペインにおける高密度フォントおよび境界検証。",
                payload=_build_audit_payload(left_tid, left_spec, "secondary", limits_map),
                right_template_id=right_tid,
                right_payload=_build_audit_payload(right_tid, right_spec, "secondary", limits_map),
                split_ratio=0.5,
            )
        )
    return slides


def build_visual_audit_deck(
    limits: list[FieldLimit],
    registry: Mapping[str, TemplateSpec] | None = None,
) -> PresentationDeck:
    """Construct full visual audit presentation deck containing all verification slides."""
    target_registry = registry if registry is not None else get_template_registry()
    limits_map = {
        (lim.template_id, lim.layout_mode, lim.field_path): lim.rec_chars for lim in limits
    }
    ordered_tids = sorted(target_registry.keys(), key=natural_sort_key)
    slides = [
        *_build_single_and_dense_audit_slides(ordered_tids, target_registry, limits_map),
        *_build_split_audit_slides(ordered_tids, target_registry, limits_map),
    ]
    return PresentationDeck(theme_name="corporate_blue", slides=slides)


# ----------------------------------------------------------------------
# 6. Deterministic Sample Deck Generator (examples/sample_deck.json)
# ----------------------------------------------------------------------


def _thaw_sample(value: Any) -> Any:
    """Recursively convert read-only mappings and tuples into JSON-ready dicts and lists."""
    match value:
        case Mapping():
            return {k: _thaw_sample(v) for k, v in value.items()}
        case list() | tuple():
            return [_thaw_sample(item) for item in value]
        case _:
            return value


def _build_single_sample_slide(tid: str, spec: TemplateSpec) -> SlideDefinition:
    """Build standard single-pane sample slide from a template's SSOT sample_payload."""
    raw_single = _thaw_sample(spec.sample_payload)
    if not spec.renders_header:
        title = str(raw_single.get("title", spec.description))
        return SlideDefinition(template_id=tid, title=title, payload=raw_single)
    summary_line = spec.summary_ja.strip().splitlines()[0].strip()
    lead_text = summary_line if spec.layout_type == "body" else None
    return SlideDefinition(
        template_id=tid,
        title=f"{spec.description} — 標準サンプル",
        subtitle=spec.description.upper(),
        lead_text=lead_text,
        payload=raw_single,
    )


def _build_single_and_dense_sample_slides(
    ordered_tids: Sequence[str],
    registry: Mapping[str, TemplateSpec],
) -> list[SlideDefinition]:
    """Build standard and dense sample slides across all registered templates."""
    slides: list[SlideDefinition] = []
    for tid in ordered_tids:
        spec = registry[tid]
        slides.append(_build_single_sample_slide(tid, spec))
        if resolve_secondary_variant(spec) == "dense":
            mode_label = spec.secondary_mode_label or "高密度"
            slides.append(
                SlideDefinition(
                    template_id=tid,
                    title=f"{spec.description} — {mode_label}",
                    subtitle=spec.description.upper(),
                    payload=_thaw_sample(effective_secondary_payload(spec)),
                )
            )
    return slides


def _build_split_sample_slides(
    ordered_tids: Sequence[str],
    registry: Mapping[str, TemplateSpec],
) -> list[SlideDefinition]:
    """Build paired horizontal split sample slides across all split-capable templates."""
    split_tids = [
        tid for tid in ordered_tids if resolve_secondary_variant(registry[tid]) == "split"
    ]
    slides: list[SlideDefinition] = []
    for i in range(0, len(split_tids), 2):
        left_tid = split_tids[i]
        right_tid = split_tids[i + 1] if i + 1 < len(split_tids) else split_tids[0]
        left_spec, right_spec = registry[left_tid], registry[right_tid]
        slides.append(
            SlideDefinition(
                template_id=left_tid,
                title=f"左右分割サンプル: {left_spec.description} × {right_spec.description}",
                subtitle="SPLIT LAYOUT",
                lead_text=(
                    f"左ペインに {left_tid}（{left_spec.description}）、"
                    f"右ペインに {right_tid}（{right_spec.description}）を並列配置。"
                ),
                payload=_thaw_sample(effective_secondary_payload(left_spec)),
                right_template_id=right_tid,
                right_payload=_thaw_sample(effective_secondary_payload(right_spec)),
                split_ratio=0.5,
            )
        )
    return slides


def build_sample_deck(
    registry: Mapping[str, TemplateSpec] | None = None,
) -> PresentationDeck:
    """Construct deterministic E2E sample deck directly from registered TemplateSpec SSOTs."""
    target_registry = registry if registry is not None else get_template_registry()
    ordered_tids = sorted(target_registry.keys(), key=natural_sort_key)
    slides = [
        *_build_single_and_dense_sample_slides(ordered_tids, target_registry),
        *_build_split_sample_slides(ordered_tids, target_registry),
    ]
    return PresentationDeck(theme_name="corporate_blue", slides=slides)


def generate_sample_deck_json(
    registry: Mapping[str, TemplateSpec] | None = None,
) -> str:
    """Serialize build_sample_deck into clean, deterministic, UTF-8 JSON text."""
    deck = build_sample_deck(registry)
    raw_deck = deck.model_dump(mode="json", exclude_none=True)
    for slide_dict in raw_deck["slides"]:
        if "right_template_id" not in slide_dict:
            slide_dict.pop("split_ratio", None)
    return json.dumps(raw_deck, ensure_ascii=False, indent=2) + "\n"


# ----------------------------------------------------------------------
# 7. Artifact Synchronization, Drift Verification, and CLI Entry Point
# ----------------------------------------------------------------------


def _compute_expected_text_artifacts(
    repo_root: Path,
    registry: Mapping[str, TemplateSpec],
    limits: list[FieldLimit],
) -> dict[Path, str]:
    """Compute expected UTF-8 contents for all tracked derived files."""
    expected: dict[Path, str] = {
        repo_root / "artifacts" / "AI_SLIDE_RULES.md": generate_rules_markdown(registry, limits),
        repo_root / "examples" / "sample_deck.json": generate_sample_deck_json(registry),
    }
    readme_path = repo_root / "README.md"
    if readme_path.is_file():
        readme_raw = readme_path.read_text(encoding="utf-8")
        if CATALOG_START_MARKER in readme_raw and CATALOG_END_MARKER in readme_raw:
            expected[readme_path] = sync_markdown_catalog(readme_raw, registry)
    return expected


def check_artifacts_sync(
    repo_root: Path = REPO_ROOT,
    registry: Mapping[str, TemplateSpec] | None = None,
) -> list[str]:
    """Return relative POSIX paths of tracked derived files that are missing or out of sync."""
    target_registry = registry if registry is not None else get_template_registry()
    limits = collect_all_rules(target_registry)
    expected_files = _compute_expected_text_artifacts(repo_root, target_registry, limits)
    drifted: list[str] = []
    for file_path, expected_text in expected_files.items():
        if not file_path.is_file() or file_path.read_text(encoding="utf-8") != expected_text:
            drifted.append(file_path.relative_to(repo_root).as_posix())
    return drifted


def sync_all_artifacts(
    repo_root: Path = REPO_ROOT,
    *,
    write_pptx: bool = True,
    registry: Mapping[str, TemplateSpec] | None = None,
) -> dict[str, Path]:
    """Synchronize all build-time rules, sample JSON, README catalog, and optional visual PPTX."""
    target_registry = registry if registry is not None else get_template_registry()
    limits = collect_all_rules(target_registry)
    expected_files = _compute_expected_text_artifacts(repo_root, target_registry, limits)

    written: dict[str, Path] = {}
    for file_path, content in expected_files.items():
        file_path.parent.mkdir(parents=True, exist_ok=True)
        file_path.write_text(content, encoding="utf-8", newline="\n")
        rel_key = file_path.relative_to(repo_root).as_posix()
        written[rel_key] = file_path
        print(f"[OK] Synchronized: {file_path.resolve()}")

    if write_pptx:
        deck = build_visual_audit_deck(limits, registry=target_registry)
        prs, summary = generate_presentation(deck)
        deck_path = repo_root / "artifacts" / "visual_check_deck.pptx"
        deck_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(deck_path))
        written["artifacts/visual_check_deck.pptx"] = deck_path
        print(
            f"[OK] Generated visual check deck: {deck_path.resolve()} "
            f"({summary['rendered_slides']} slides, {summary['duration_ms']}ms)"
        )
    return written


def install_git_hooks(repo_root: Path = REPO_ROOT) -> Path:
    """Configure local Git repository core.hooksPath to .githooks and ensure executable bit."""
    hook_path = repo_root / ".githooks" / "pre-commit"
    if not hook_path.is_file():
        raise FileNotFoundError(f"Pre-commit hook script not found at '{hook_path}'.")
    hook_path.chmod(0o755)
    subprocess.run(
        ["git", "config", "core.hooksPath", ".githooks"],
        cwd=repo_root,
        check=True,
        capture_output=True,
        text=True,
    )
    print(f"[OK] Configured git core.hooksPath -> .githooks ({hook_path.resolve()})")
    return hook_path


def _build_cli_parser() -> argparse.ArgumentParser:
    """Build argument parser for slide_engine.devtools CLI."""
    parser = argparse.ArgumentParser(
        description="Slide Engine Devtools - Automated artifact & rule synchronization CLI",
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="Verify zero-drift across derived files without modifying disk (exit 1 on drift)",
    )
    parser.add_argument(
        "--no-pptx",
        action="store_true",
        help="Skip generating artifacts/visual_check_deck.pptx",
    )
    parser.add_argument(
        "--install-hooks",
        action="store_true",
        help="Configure local Git core.hooksPath to .githooks for automatic pre-commit sync",
    )
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    """Execute devtools CLI: synchronize or check rules, sample deck, README catalog, and hooks."""
    raw_args = list(sys.argv[1:] if argv is None else argv)
    args = _build_cli_parser().parse_args(raw_args)

    if args.install_hooks:
        install_git_hooks(REPO_ROOT)
        if raw_args == ["--install-hooks"]:
            return 0

    if args.check:
        drifted = check_artifacts_sync(REPO_ROOT)
        if drifted:
            sys.stderr.write(
                "Out-of-sync derived files detected (run 'python -m slide_engine.devtools'): "
                + ", ".join(drifted)
                + "\n"
            )
            return 1
        print("[OK] All derived files are synchronized (zero drift).")
        return 0

    print(">>> Slide Engine Devtools: Running reverse calculations and synchronizing artifacts...")
    sync_all_artifacts(REPO_ROOT, write_pptx=not args.no_pptx)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

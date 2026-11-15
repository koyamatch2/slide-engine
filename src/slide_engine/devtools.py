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
from typing import (
    TYPE_CHECKING,
    Annotated,
    Any,
    Final,
    Literal,
    TypeAliasType,
    Union,
    get_args,
    get_origin,
)

from pydantic import BaseModel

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
    thaw_data,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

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
SAMPLE_ASCII_SEED: Final[str] = "123,456.78%+90.12%-34.56%"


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
    ascii_only: bool = False

    def format_description(self, **kwargs: Any) -> str:
        """Format description substituting dynamic placeholders safely."""
        return self.description.format_map(_SafeFormatDict(kwargs))


def _iter_type_nodes(annotation: Any) -> Iterator[Any]:
    """Traverse PEP 695 TypeAliasType, Annotated, unions, and containers, yielding nodes."""
    if isinstance(annotation, TypeAliasType):
        yield from _iter_type_nodes(annotation.__value__)
    elif (origin := get_origin(annotation)) is Annotated and (args := get_args(annotation)):
        yield annotation
        yield from _iter_type_nodes(args[0])
    elif origin in (types.UnionType, Union, list, Sequence, tuple, set):
        for arg in get_args(annotation):
            if arg is not type(None):
                yield from _iter_type_nodes(arg)
    else:
        yield annotation


_ALLOWED_EXTRA_KEYS: Final[frozenset[str]] = frozenset({"quota", "ratio_quota", "rule_group"})


def _parse_field_extras(
    raw_extra: Any,
) -> tuple[tuple[int, int] | None, float | None, str | None]:
    """Validate and extract quota, ratio_quota, and rule_group; fail closed on invalid extras."""
    if raw_extra is None:
        return None, None, None
    if not isinstance(raw_extra, Mapping):
        raise ValueError(f"json_schema_extra must be a mapping, got {type(raw_extra).__name__}.")
    if unknown_keys := (set(raw_extra.keys()) - _ALLOWED_EXTRA_KEYS):
        raise ValueError(f"Unknown json_schema_extra keys: {sorted(unknown_keys)}.")
    quota: tuple[int, int] | None = None
    if (q := raw_extra.get("quota")) is not None:
        match q:
            case [max_c, rec_c] if type(max_c) is int and type(rec_c) is int:
                if rec_c <= 0 or max_c < rec_c:
                    raise ValueError(f"Invalid 'quota' bounds {q!r}: require 1 <= rec <= max.")
                quota = (max_c, rec_c)
            case _:
                raise ValueError(f"Invalid 'quota' metadata {q!r}: must be (int, int).")
    ratio_quota: float | None = None
    if (r := raw_extra.get("ratio_quota")) is not None:
        if type(r) not in (int, float) or not (0.0 < float(r) <= 1.0):
            raise ValueError(f"Invalid 'ratio_quota' metadata {r!r}: must be in (0.0, 1.0].")
        ratio_quota = float(r)
    rule_group = raw_extra.get("rule_group")
    if rule_group is not None and (not isinstance(rule_group, str) or not rule_group.strip()):
        raise ValueError(f"Invalid 'rule_group' metadata: {rule_group!r}.")
    return quota, ratio_quota, rule_group


@cache
def extract_field_metadata(model_cls: type[BaseModel], prefix: str = "") -> dict[str, FieldMeta]:
    """Recursively extract field metadata and rule_group aliases from a Pydantic model."""
    results: dict[str, FieldMeta] = {}
    pfx = f"{prefix}." if prefix else ""
    for name, field_info in model_cls.model_fields.items():
        quota, ratio_quota, rule_group = _parse_field_extras(field_info.json_schema_extra)
        canonical_path, raw_path = f"{pfx}{rule_group or name}", f"{pfx}{name}"
        nodes = tuple(_iter_type_nodes(field_info.annotation))
        targets = [n for n in nodes if get_origin(n) is not Annotated]
        constraints = [
            *field_info.metadata,
            *(m for n in nodes if get_origin(n) is Annotated for m in get_args(n)[1:]),
        ]
        meta = FieldMeta(
            field_path=canonical_path,
            description=field_info.description or "",
            quota=quota,
            ratio_quota=ratio_quota,
            rule_group=rule_group,
            is_literal=any(get_origin(t) is Literal for t in targets),
            ascii_only=any(
                getattr(m, "ascii_only", False) is True
                or (
                    (p := getattr(m, "pattern", None)) is not None and re.fullmatch(p, "あ") is None
                )
                for m in constraints
            ),
        )
        sub_model = next(
            (t for t in targets if isinstance(t, type) and issubclass(t, BasePayload)), None
        )
        if sub_model is not None:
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
    ascii_only: bool = False


# ----------------------------------------------------------------------
# 1. Generic Marked Payload Construction (SSOT & Zero-Touch)
# ----------------------------------------------------------------------


def transform_payload_strings(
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
            return transform_fn(meta.field_path if meta is not None else path, data)
        case Mapping():
            return {
                k: transform_payload_strings(v, metas, transform_fn, f"{path}.{k}" if path else k)
                for k, v in data.items()
            }
        case list() | tuple():
            return [transform_payload_strings(item, metas, transform_fn, path) for item in data]
        case _:
            return data


def resolve_secondary_variant(spec: TemplateSpec) -> SecondaryVariant:
    """Classify a template's secondary layout mode ('split', 'dense', or 'none')."""
    if spec.supports_split:
        return "split"
    return "dense" if spec.secondary_sample_payload is not None else "none"


def effective_secondary_payload(spec: TemplateSpec) -> Mapping[str, Any]:
    """Return secondary sample payload when present, falling back to sample_payload."""
    return (
        spec.secondary_sample_payload
        if spec.secondary_sample_payload is not None
        else spec.sample_payload
    )


def create_marked_payload(template_id: str, is_secondary: bool) -> dict[str, Any]:
    """Create marked dummy payload conforming to representative element count specs."""
    if (spec := get_template_registry().get(template_id)) is None:
        raise ValueError(f"Unknown template ID: '{template_id}'.")
    base_sample = effective_secondary_payload(spec) if is_secondary else spec.sample_payload
    marked = transform_payload_strings(
        base_sample,
        extract_field_metadata(spec.payload_type),
        lambda cpath, val: (
            f"__FIELD:{cpath}__" if cpath and not val.startswith("__FIELD:") else val
        ),
    )
    if not isinstance(marked, dict):
        raise TypeError(f"Payload for template '{template_id}' must be a dictionary.")
    return marked


# ----------------------------------------------------------------------
# 2. Rendering Interception and Reverse Calculation
# ----------------------------------------------------------------------


_DESC_ALIASES: Final[dict[str, str]] = {
    "headers": "num_cols",
    "rows": "num_rows",
    "categories": "num_cats",
    "series": "num_series",
}


def _extract_description_kwargs(payload: BasePayload) -> dict[str, Any]:
    """Extract formatting variables from payload for dynamic description templating."""
    kwargs: dict[str, Any] = {}
    for field_name in payload.__class__.model_fields:
        if isinstance(val := getattr(payload, field_name, None), (list, tuple)):
            kwargs[f"num_{field_name}"] = len(val)
            if alias := _DESC_ALIASES.get(field_name):
                kwargs[alias] = len(val)
    return kwargs


def _compute_body_budget(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> float:
    """Validate fixed-line height budget and return per-paragraph variable height in pt."""
    fixed_h_pt = sum(
        spec.effective_max_lines * spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
        + (spec.space_after_pt or 0.0)
        for spec in specs
        if spec.effective_max_lines is not None
    )
    if fixed_h_pt > box.height.pt + 1e-6:
        raise ValueError(
            f"Fixed-line height ({fixed_h_pt:.1f}pt) exceeds box height ({box.height.pt:.1f}pt)."
        )
    body_count = sum(1 for spec in specs if spec.effective_max_lines is None)
    return max(0.0, box.height.pt - fixed_h_pt) / body_count if body_count else 0.0


def _compute_spec_limits(
    box: BoundingBox, spec: ParagraphSpec, body_h_pt: float
) -> tuple[int, int]:
    """Compute (max_chars, rec_chars) for a single paragraph spec or fail fast on overflow."""
    char_width_pt = (
        spec.font_pt * SlideMaster.FONT_WIDTH_RATIO_SECONDARY
        if spec.font_family == SlideMaster.FONT_FAMILY_SECONDARY
        else spec.font_pt
    )
    eff_w_pt = box.width.pt - (spec.hanging_indent_pt or 0.0)
    if (chars_per_line := math.floor(eff_w_pt / char_width_pt)) < 1:
        raise ValueError(f"Box width ({eff_w_pt:.1f}pt) cannot fit 1 char at {spec.font_pt}pt.")
    line_height = spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
    if spec.effective_max_lines is not None:
        max_lines = spec.effective_max_lines
    elif (max_lines := math.floor(body_h_pt / line_height)) < 1:
        raise ValueError(
            f"Remaining body height ({body_h_pt:.1f}pt) cannot fit 1 line ({line_height:.1f}pt)."
        )
    max_chars = chars_per_line * max_lines
    safety_factor = 0.90 if spec.effective_is_heading else 0.80
    if (rec_chars := math.floor(max_chars * safety_factor)) < 1:
        raise ValueError(
            f"Box capacity ({max_chars} chars) is too small for safety factor {safety_factor:.2f}."
        )
    return max_chars, rec_chars


def _resolve_marker_cap(meta: FieldMeta | None, avail: int, *, is_rec: bool) -> int | None:
    """Compute desired upper cap for a marker from quota and/or ratio_quota, or None if main."""
    if meta is None:
        return None
    bounds = [meta.quota[1] if is_rec else meta.quota[0]] if meta.quota is not None else []
    if meta.ratio_quota is not None:
        if (ratio_cap := math.floor(avail * meta.ratio_quota)) < 1:
            raise ValueError(
                f"Marker '{meta.field_path}' ratio_quota ({meta.ratio_quota}) yields 0 chars from {avail}."
            )
        bounds.append(ratio_cap)
    return min(bounds) if bounds else None


def _allocate_marker_budget(avail: int, caps: Sequence[int | None]) -> list[int]:
    """Allocate character budget across constrained and main markers while guaranteeing >= 1 each."""
    n = len(caps)
    allocs, spare = [1] * n, max(0, avail - n)
    for idx, cap in enumerate(caps):
        if cap is not None:
            grant = min(max(0, cap - 1), spare)
            allocs[idx] += grant
            spare -= grant
    if main_indices := [idx for idx, cap in enumerate(caps) if cap is None]:
        share = spare // len(main_indices)
        for idx in main_indices:
            allocs[idx] += share
    return allocs


def _extract_marker_limits(
    text: str, max_chars: int, rec_chars: int, metas: dict[str, FieldMeta]
) -> list[tuple[str, int, int]]:
    """Extract field markers and distribute character capacity across quota and main fields."""
    if not (raw_markers := FIELD_MARKER_REGEX.findall(text)):
        return []
    lower_index = {key.lower(): key for key in metas}
    markers = [raw if raw in metas else lower_index.get(raw.lower(), raw) for raw in raw_markers]
    decor_len = len(FIELD_MARKER_REGEX.sub("", text))
    avail_max, avail_rec = max_chars - decor_len, rec_chars - decor_len
    if avail_max < len(markers) or avail_rec < len(markers):
        raise ValueError(
            f"Decor ({decor_len} chars) leaves insufficient room for {len(markers)} marker(s)."
        )
    max_allocs = _allocate_marker_budget(
        avail_max, [_resolve_marker_cap(metas.get(m), avail_max, is_rec=False) for m in markers]
    )
    rec_allocs = _allocate_marker_budget(
        avail_rec, [_resolve_marker_cap(metas.get(m), avail_rec, is_rec=True) for m in markers]
    )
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
    body_h_pt = _compute_body_budget(box, active_specs)
    results: list[FieldLimit] = []
    for spec in active_specs:
        assert spec.text is not None
        max_c, rec_c = _compute_spec_limits(box, spec, body_h_pt)
        for m_path, m_max, m_rec in _extract_marker_limits(spec.text, max_c, rec_c, metas):
            meta = metas.get(m_path)
            notes = meta.format_description(**format_kwargs) if meta else m_path
            ascii_flag = spec.font_family == SlideMaster.FONT_FAMILY_SECONDARY or bool(
                meta and meta.ascii_only
            )
            results.append(
                FieldLimit(
                    m_path,
                    template_id,
                    layout_mode,
                    spec.font_pt,
                    m_max,
                    m_rec,
                    spec.effective_is_heading,
                    notes,
                    ascii_flag,
                )
            )
    return results


# ----------------------------------------------------------------------
# 3. Template Reverse Calculation Execution Runner
# ----------------------------------------------------------------------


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
        prev = grouped.get(key)
        grouped[key] = (
            lim
            if prev is None
            else replace(
                lim,
                max_chars=min(prev.max_chars, lim.max_chars),
                rec_chars=min(prev.rec_chars, lim.rec_chars),
                ascii_only=prev.ascii_only or lim.ascii_only,
            )
        )
    return list(grouped.values())


def calculate_header_limits(prs: PresentationType) -> list[FieldLimit]:
    """Calculate reverse character limits for standard slide header and lead text."""
    slide = add_clean_slide(prs)
    limits = _observe_and_calculate(
        lambda: render_standard_header(
            slide, "__FIELD:title__", "__FIELD:subtitle__", "__FIELD:lead_text__"
        ),
        "CORE-COMMON",
        "single",
        extract_field_metadata(SlideDefinition),
        {},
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
        return base_box.split_horizontal()[0]
    return base_box


def run_template_reverse_calculation(
    template_id: str,
    spec: TemplateSpec,
    is_secondary: bool,
    dispatch_table: Mapping[str, Any],
    prs: PresentationType,
) -> list[FieldLimit]:
    """Execute dummy rendering and calculate reverse character limits for a template."""
    if is_secondary and resolve_secondary_variant(spec) == "none":
        return []
    if (renderer := dispatch_table.get(template_id)) is None:
        raise ValueError(f"No renderer found for template '{template_id}'.")

    layout_mode: LayoutMode = "secondary" if is_secondary else "single"
    box = _resolve_probe_box(spec, layout_mode)
    marked_dict = create_marked_payload(template_id, is_secondary)
    metas = extract_field_metadata(spec.payload_type)
    expected_paths: set[str] = set()

    def _record_marker(_path: str, val: str) -> str:
        if val.startswith("__FIELD:") and val.endswith("__"):
            expected_paths.add(val.removeprefix("__FIELD:").removesuffix("__"))
        return val

    transform_payload_strings(marked_dict, metas, _record_marker)
    payload_obj = spec.payload_type.model_validate(marked_dict)
    slide = add_clean_slide(prs)
    limits = _observe_and_calculate(
        lambda: renderer(slide, payload_obj, box),
        template_id,
        layout_mode,
        metas,
        _extract_description_kwargs(payload_obj),
    )
    if (captured_paths := {lim.field_path for lim in limits}) != expected_paths:
        missing = sorted(expected_paths - captured_paths)
        raise RuntimeError(
            f"Template '{template_id}' ({layout_mode}) failed to notify layout observer "
            f"for field marker(s): {missing}."
        )
    return limits


def collect_all_rules(registry: Mapping[str, TemplateSpec]) -> list[FieldLimit]:
    """Run reverse calculations for all registered templates across single and split layouts."""
    dispatch_table, scratch_prs = build_dynamic_dispatch_table(), create_presentation()
    all_limits = calculate_header_limits(scratch_prs)
    for tid in sorted(registry.keys(), key=natural_sort_key):
        spec = registry[tid]
        modes = (False, True) if resolve_secondary_variant(spec) != "none" else (False,)
        for is_sec in modes:
            all_limits.extend(
                run_template_reverse_calculation(tid, spec, is_sec, dispatch_table, scratch_prs)
            )
    return all_limits


# ----------------------------------------------------------------------
# 4. Deterministic Markdown Rule Specification Generator
# ----------------------------------------------------------------------


def _resolve_layout_label(lim: FieldLimit, registry: Mapping[str, TemplateSpec]) -> str:
    """Resolve display label for a FieldLimit's template and layout mode."""
    if lim.template_id == "CORE-COMMON":
        return "全スライド共通"
    if lim.layout_mode == "single":
        return "単体全幅 (100%)"
    spec = registry.get(lim.template_id)
    if spec is not None and spec.secondary_mode_label:
        return spec.secondary_mode_label
    return (
        "高密度"
        if spec is not None and resolve_secondary_variant(spec) == "dense"
        else "左右分割 (50%)"
    )


def _format_catalog_table_rows(registry: Mapping[str, TemplateSpec]) -> list[str]:
    """Format deterministic Markdown table rows summarizing all registered templates."""
    rows: list[str] = []
    for tid in sorted(registry.keys(), key=natural_sort_key):
        spec = registry[tid]
        doc_summary = spec.summary_ja.strip().splitlines()[0].strip()
        rows.append(
            f"| `{tid}` | {spec.description} | {'対応' if spec.supports_split else '不可'} | {doc_summary} |"
        )
    return rows


def sync_markdown_catalog(markdown_text: str, registry: Mapping[str, TemplateSpec]) -> str:
    """Replace marker-delimited catalog region in markdown_text with synchronized table."""
    start_idx = markdown_text.find(CATALOG_START_MARKER)
    end_idx = markdown_text.find(CATALOG_END_MARKER)
    if start_idx == -1 or end_idx == -1 or end_idx < start_idx:
        raise ValueError(
            f"Markdown catalog markers '{CATALOG_START_MARKER}' .. '{CATALOG_END_MARKER}' not found."
        )
    catalog_block = "\n".join(
        [
            CATALOG_START_MARKER,
            f"登録テンプレート数: **{len(registry)}種**（`src/slide_engine/render_core_*.py` から自動同期）\n",
            "| ID | テンプレート名 | 左右分割 | 用途・構造制約 |",
            "| :--- | :--- | :---: | :--- |",
            *_format_catalog_table_rows(registry),
            CATALOG_END_MARKER,
        ]
    )
    end_pos = end_idx + len(CATALOG_END_MARKER)
    return f"{markdown_text[:start_idx]}{catalog_block}{markdown_text[end_pos:]}"


def generate_rules_markdown(
    registry: Mapping[str, TemplateSpec], all_limits: list[FieldLimit]
) -> str:
    """Generate deterministic, timestamp-independent AI_SLIDE_RULES.md content."""
    header_map = {lim.field_path: lim for lim in all_limits if lim.template_id == "CORE-COMMON"}
    t_lim, s_lim, l_lim = header_map["title"], header_map["subtitle"], header_map["lead_text"]
    body_h_in = SlideMaster.get_body_box_with_lead(has_lead_text=True)[1].height.inches

    lines: list[str] = [
        "# Slide Engine - AI 執筆プロンプト・文字数ルール定義書 (AI_SLIDE_RULES.md)\n",
        "本ドキュメントは、生成AI（LLM）が Slide Engine 向けにスライド構成およびテキスト本文を生成する際の**絶対遵守ルール定義書**である。",
        "開発ツール（`src/slide_engine/devtools.py`）により、テンプレートの幾何寸法および固定フォントサイズから数学的に自動逆算された単一情報源（SSOT）である。",
        "\n---\n",
        "## 1. 執筆基本原則（LLM Prompting Guidelines）\n",
        "1. **スライド共通ヘッダー（title, subtitle, lead_text）の厳格遵守:**",
        f"   - **`title`（スライドメインタイトル / {t_lim.font_pt:.0f}pt）:** 推奨 **{t_lim.rec_chars}** 字（上限 {t_lim.max_chars} 字 / 最大2行）。1行あたり約{t_lim.max_chars // 2}字を目安に、スライドのコアメッセージや結論を端的に提示せよ。",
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
        "\n---\n",
        f"## 2. テンプレート一覧カタログ（厳選{len(registry)}種）\n",
        "| ID | テンプレート名 | 左右分割 | 概要・用途 |",
        "| :--- | :--- | :---: | :--- |",
        *_format_catalog_table_rows(registry),
        "\n---\n",
        "## 3. フィールド別推奨文字数・物理上限一覧（逆算マスターテーブル）\n",
        "| テンプレート | フィールド名 | 配置モード | 推奨文字数 | 物理上限 | フォント | 種別 | 説明・執筆ガイド |",
        "| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :--- |",
    ]
    sorted_limits = sorted(
        all_limits,
        key=lambda lim: (
            lim.template_id != "CORE-COMMON",
            natural_sort_key(lim.template_id),
            lim.layout_mode != "single",
            lim.field_path,
        ),
    )
    rows = [
        f"| `{lim.template_id}` | `{lim.field_path}` | {_resolve_layout_label(lim, registry)} | "
        f"**{lim.rec_chars}** 字 | {lim.max_chars} 字 | {lim.font_pt:.1f} pt | "
        f"{'見出し' if lim.is_heading else '本文/セル'} | {lim.notes} |"
        for lim in sorted_limits
    ]
    return "\n".join([*lines, *rows, ""])


# ----------------------------------------------------------------------
# 5. Unified Sample & Visual Audit Deck Builders
# ----------------------------------------------------------------------


def generate_exact_japanese_text(target_len: int, *, ascii_only: bool) -> str:
    """Generate Japanese or ASCII dummy text of exactly target_len characters."""
    if target_len <= 0:
        return ""
    seed = SAMPLE_ASCII_SEED if ascii_only else SAMPLE_JAPANESE_SEED
    return (seed * ((target_len // len(seed)) + 1))[:target_len]


def _build_deck_from_resolver(
    registry: Mapping[str, TemplateSpec],
    payload_fn: Callable[[str, TemplateSpec, LayoutMode], Any],
    single_suffix: str,
) -> PresentationDeck:
    """Construct complete single, dense, and paired split verification slides from payload_fn."""
    ordered_tids = sorted(registry.keys(), key=natural_sort_key)
    slides: list[SlideDefinition] = []
    for tid in ordered_tids:
        spec = registry[tid]
        modes: list[tuple[LayoutMode, str, str]] = [
            ("single", single_suffix, spec.summary_ja.strip().splitlines()[0].strip())
        ]
        if resolve_secondary_variant(spec) == "dense":
            lbl = spec.secondary_mode_label or "高密度"
            modes.append(("secondary", lbl, f"{spec.description} ({lbl}) の視覚的境界検証。"))
        has_hdr = spec.renders_header
        is_body_hdr = has_hdr and spec.layout_type == "body"
        for mode, label, lead in modes:
            slides.append(
                SlideDefinition(
                    template_id=tid,
                    title=f"{spec.description} — {label}" if has_hdr else None,
                    subtitle=spec.description.upper() if has_hdr else None,
                    lead_text=lead if is_body_hdr else None,
                    payload=payload_fn(tid, spec, mode),
                )
            )

    split_tids = [
        tid for tid in ordered_tids if resolve_secondary_variant(registry[tid]) == "split"
    ]
    for i in range(0, len(split_tids), 2):
        left_tid = split_tids[i]
        right_tid = split_tids[i + 1] if i + 1 < len(split_tids) else split_tids[0]
        left_spec, right_spec = registry[left_tid], registry[right_tid]
        slides.append(
            SlideDefinition(
                template_id=left_tid,
                title=f"左右分割: {left_spec.description} × {right_spec.description}",
                subtitle="SPLIT LAYOUT",
                lead_text=f"左ペインに {left_tid}（{left_spec.description}）、右ペインに {right_tid}（{right_spec.description}）を並列配置。",
                payload=payload_fn(left_tid, left_spec, "secondary"),
                right_template_id=right_tid,
                right_payload=payload_fn(right_tid, right_spec, "secondary"),
                split_ratio=0.5,
            )
        )
    return PresentationDeck(theme_name="corporate_blue", slides=slides)


def build_visual_audit_deck(limits: list[FieldLimit]) -> PresentationDeck:
    """Construct full visual audit presentation deck containing all verification slides."""
    limits_map = {(lim.template_id, lim.layout_mode, lim.field_path): lim for lim in limits}

    def _audit_payload(tid: str, spec: TemplateSpec, mode: LayoutMode) -> Any:
        raw_sample = (
            effective_secondary_payload(spec) if mode == "secondary" else spec.sample_payload
        )
        return transform_payload_strings(
            raw_sample,
            extract_field_metadata(spec.payload_type),
            lambda cpath, val: (
                generate_exact_japanese_text(lim.rec_chars, ascii_only=lim.ascii_only)
                if (lim := limits_map.get((tid, mode, cpath))) and lim.rec_chars > 0
                else val
            ),
        )

    return _build_deck_from_resolver(get_template_registry(), _audit_payload, "単体境界検証")


def build_sample_deck(registry: Mapping[str, TemplateSpec]) -> PresentationDeck:
    """Construct deterministic E2E sample deck directly from registered TemplateSpec SSOTs."""
    return _build_deck_from_resolver(
        registry,
        lambda _tid, spec, mode: thaw_data(
            effective_secondary_payload(spec) if mode == "secondary" else spec.sample_payload
        ),
        "標準サンプル",
    )


# ----------------------------------------------------------------------
# 7. Artifact Synchronization, Drift Verification, and CLI Entry Point
# ----------------------------------------------------------------------


def _compute_expected_text_artifacts() -> tuple[list[FieldLimit], dict[Path, str]]:
    """Collect rules and compute expected UTF-8 contents for all tracked derived files."""
    registry = get_template_registry()
    limits = collect_all_rules(registry)
    raw_deck = build_sample_deck(registry).model_dump(mode="json", exclude_none=True)
    for slide_dict in raw_deck["slides"]:
        if "right_template_id" not in slide_dict:
            slide_dict.pop("split_ratio", None)
    expected: dict[Path, str] = {
        REPO_ROOT / "artifacts" / "AI_SLIDE_RULES.md": generate_rules_markdown(registry, limits),
        REPO_ROOT / "examples" / "sample_deck.json": json.dumps(
            raw_deck, ensure_ascii=False, indent=2
        )
        + "\n",
    }
    readme_path = REPO_ROOT / "README.md"
    if readme_path.is_file():
        readme_raw = readme_path.read_text(encoding="utf-8")
        if CATALOG_START_MARKER in readme_raw and CATALOG_END_MARKER in readme_raw:
            expected[readme_path] = sync_markdown_catalog(readme_raw, registry)
    return limits, expected


def check_artifacts_sync() -> list[str]:
    """Return relative POSIX paths of tracked derived files that are missing or out of sync."""
    _, expected_files = _compute_expected_text_artifacts()
    return [
        file_path.relative_to(REPO_ROOT).as_posix()
        for file_path, expected_text in expected_files.items()
        if not file_path.is_file() or file_path.read_text(encoding="utf-8") != expected_text
    ]


def sync_all_artifacts(*, write_pptx: bool) -> dict[str, Path]:
    """Synchronize all build-time rules, sample JSON, README catalog, and optional visual PPTX."""
    limits, expected_files = _compute_expected_text_artifacts()
    written: dict[str, Path] = {}
    for file_path, content in expected_files.items():
        file_path.parent.mkdir(parents=True, exist_ok=True)
        file_path.write_text(content, encoding="utf-8", newline="\n")
        written[file_path.relative_to(REPO_ROOT).as_posix()] = file_path
        print(f"[OK] Synchronized: {file_path.resolve()}")

    if write_pptx:
        prs, summary = generate_presentation(build_visual_audit_deck(limits))
        deck_path = REPO_ROOT / "artifacts" / "visual_check_deck.pptx"
        deck_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(deck_path))
        written["artifacts/visual_check_deck.pptx"] = deck_path
        print(
            f"[OK] Generated visual check deck: {deck_path.resolve()} "
            f"({summary['rendered_slides']} slides, {summary['duration_ms']}ms)"
        )
    return written


def install_git_hooks() -> Path:
    """Configure local Git repository core.hooksPath to .githooks and ensure executable bit."""
    hook_path = REPO_ROOT / ".githooks" / "pre-commit"
    if not hook_path.is_file():
        raise FileNotFoundError(f"Pre-commit hook script not found at '{hook_path}'.")
    hook_path.chmod(0o755)
    cmd = ["git", "config", "core.hooksPath", ".githooks"]
    subprocess.run(cmd, cwd=REPO_ROOT, check=True, capture_output=True, text=True)
    print(f"[OK] Configured git core.hooksPath -> .githooks ({hook_path.resolve()})")
    return hook_path


def main(argv: Sequence[str] | None = None) -> int:
    """Execute devtools CLI: synchronize or check rules, sample deck, README catalog, and hooks."""
    parser = argparse.ArgumentParser(
        description="Slide Engine Devtools - Automated artifact & rule synchronization CLI"
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="Verify zero-drift across derived files without modifying disk (exit 1 on drift)",
    )
    parser.add_argument(
        "--no-pptx", action="store_true", help="Skip generating artifacts/visual_check_deck.pptx"
    )
    parser.add_argument(
        "--install-hooks",
        action="store_true",
        help="Configure local Git core.hooksPath to .githooks for automatic pre-commit sync",
    )
    raw_args = list(sys.argv[1:] if argv is None else argv)
    args = parser.parse_args(raw_args)

    if args.install_hooks:
        install_git_hooks()
        if raw_args == ["--install-hooks"]:
            return 0
    if args.check:
        if drifted := check_artifacts_sync():
            msg = "Out-of-sync derived files detected (run 'python -m slide_engine.devtools'): "
            sys.stderr.write(f"{msg}{', '.join(drifted)}\n")
            return 1
        print("[OK] All derived files are synchronized (zero drift).")
        return 0
    print(">>> Slide Engine Devtools: Running reverse calculations and synchronizing artifacts...")
    sync_all_artifacts(write_pptx=not args.no_pptx)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

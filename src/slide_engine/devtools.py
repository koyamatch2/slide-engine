"""Development tool for automated rule generation and visual verification deck creation.

Build-time utility that hooks into template rendering pipelines, captures bounding boxes
and fixed typography parameters, calculates safe character counts, and exports:
1. artifacts/AI_SLIDE_RULES.md (Deterministic system prompt rules for LLM prompting)
2. artifacts/visual_check_deck.pptx (Visual audit deck with exact recommended text lengths)
"""

from __future__ import annotations

import math
import re
import types
from collections.abc import Generator, Sequence
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Annotated, Any, Literal, Union, get_args, get_origin

from pptx import Presentation

from slide_engine.controller import build_dynamic_dispatch_table, generate_presentation
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    SlideMaster,
    observe_layout,
)
from slide_engine.models import (
    TEMPLATE_REGISTRY,
    BasePayload,
    FieldMeta,
    PresentationDeck,
    SlideDefinition,
    TemplateSpec,
    extract_field_metadata,
    natural_sort_key,
    unwrap_model_type,
)

FIELD_MARKER_REGEX = re.compile(r"__FIELD:([a-zA-Z0-9_.\[\]]+)__")

SAMPLE_JAPANESE_SEED = (
    "次世代エンタープライズ統合データ基盤刷新計画の策定と段階的移行アプローチに関する戦略的提言。"
    "全社横断的なデータガバナンスとリアルタイム分析パイプラインの構築を通じて、意思決定の迅速化と"
    "業務プロセスの抜本的効率化を強力に牽引する。クラウドネイティブアーキテクチャの導入により運用コストを"
    "削減し、ミッションクリティカルな要件にも耐えうる高可用性と堅牢なセキュリティ統制を両立させる。"
)


@dataclass(frozen=True)
class FieldLimit:
    """Calculated character limits and styling metadata for a payload field."""

    field_path: str
    template_id: str
    layout_mode: str  # "single" or "split"
    font_pt: float
    max_chars: int
    rec_chars: int
    is_heading: bool
    notes: str = ""


# ----------------------------------------------------------------------
# 1. Generic Marked Payload Construction (SSOT & Zero-Touch)
# ----------------------------------------------------------------------


def _annotation_has_literal(annotation: Any) -> bool:
    """Return True if the annotation is or contains a Literal type."""
    if annotation is None:
        return False
    origin = get_origin(annotation)
    if origin is Literal:
        return True
    args = get_args(annotation)
    if origin is Annotated and args:
        return _annotation_has_literal(args[0])
    if origin in (Union, types.UnionType) and args:
        return any(_annotation_has_literal(a) for a in args)
    return False


def _resolve_sub_model_cls(annotation: Any) -> type[BasePayload] | None:
    """Extract a BasePayload subclass from an annotation if present."""
    return unwrap_model_type(annotation)


def _find_field_info(model_cls: type[BasePayload], seg: str) -> Any:
    """Find FieldInfo matching field name or rule_group in a Pydantic model."""
    for fname, finfo in model_cls.model_fields.items():
        raw_extra = finfo.json_schema_extra
        rule_group = raw_extra.get("rule_group") if isinstance(raw_extra, dict) else None
        if seg in (fname, rule_group):
            return finfo
    return None


def _is_literal_field(model_cls: type[BasePayload], field_path: str) -> bool:
    """Check if the target field path in model_cls resolves to a Literal type."""
    current_cls: type[BasePayload] | None = model_cls
    segments = field_path.split(".")
    for idx, seg in enumerate(segments):
        if current_cls is None or not issubclass(current_cls, BasePayload):
            return False
        matched_info = _find_field_info(current_cls, seg)
        if matched_info is None:
            return False

        if idx == len(segments) - 1:
            return _annotation_has_literal(matched_info.annotation)

        current_cls = _resolve_sub_model_cls(matched_info.annotation)
    return False


def _inject_field_markers(
    data: Any,
    model_cls: type[BasePayload],
    metas: dict[str, FieldMeta],
    path: str = "",
) -> Any:
    """Recursively inject __FIELD:<canonical_path>__ markers into payload string fields."""
    if isinstance(data, str):
        if data.startswith("__FIELD:"):
            return data
        if _is_literal_field(model_cls, path):
            return data
        canonical_path = metas[path].field_path if path in metas else path
        return f"__FIELD:{canonical_path}__" if canonical_path else data

    if isinstance(data, dict):
        return {
            k: _inject_field_markers(
                v,
                model_cls,
                metas,
                f"{path}.{k}" if path else k,
            )
            for k, v in data.items()
        }

    if isinstance(data, list):
        return [
            _inject_field_markers(item, model_cls, metas, path)
            for item in data
        ]

    return data


def create_marked_payload(template_id: str, is_split: bool) -> dict[str, Any]:
    """Create marked dummy payload conforming to representative element count specs."""
    spec = TEMPLATE_REGISTRY.get(template_id)
    if spec is None:
        raise ValueError(f"Unknown template ID: '{template_id}'.")

    base_sample = spec.effective_split_payload if is_split else spec.sample_payload
    metas = extract_field_metadata(spec.payload_type)
    marked = _inject_field_markers(
        base_sample,
        model_cls=spec.payload_type,
        metas=metas,
        path="",
    )
    if not isinstance(marked, dict):
        raise TypeError(f"Payload for template '{template_id}' must be a dictionary.")
    return marked


# ----------------------------------------------------------------------
# 2. Rendering Interception and Reverse Calculation
# ----------------------------------------------------------------------

CapturedStack = tuple[BoundingBox, list[ParagraphSpec]]


@contextmanager
def capture_paragraph_stacks() -> Generator[list[CapturedStack], None, None]:
    """Intercept layout notifications via observe_layout to capture bounding boxes and specs."""
    stacks: list[CapturedStack] = []

    def _hook(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        stacks.append((box, list(specs)))

    with observe_layout(_hook):
        yield stacks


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
        if val is not None and hasattr(val, "__len__") and not isinstance(val, (str, bytes, dict)):
            key = known_aliases.get(field_name, f"num_{field_name}")
            kwargs[key] = len(val)
            kwargs.setdefault(f"num_{field_name}", len(val))
    return kwargs


def _compute_body_budget(box: BoundingBox, specs: list[ParagraphSpec]) -> tuple[float, int]:
    """Calculate remaining height budget and paragraph count for body text."""
    fixed_h_pt = sum(
        (spec.effective_max_lines or 1) * spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
        + (spec.space_after_pt or 0.0)
        for spec in specs
        if spec.effective_max_lines is not None
    )
    body_count = sum(1 for spec in specs if spec.effective_max_lines is None)
    rem_h_pt = max(0.0, box.height.pt - fixed_h_pt)
    body_h_pt = rem_h_pt / body_count if body_count > 0 else 0.0
    return body_h_pt, body_count


def _compute_spec_limits(
    box: BoundingBox, spec: ParagraphSpec, body_h_pt: float
) -> tuple[int, int]:
    """Compute (max_chars, rec_chars) for a single paragraph specification."""
    # Secondary font (Arial) is primarily used for numbers and Latin characters (~0.60 em width)
    if spec.font_family == SlideMaster.FONT_FAMILY_SECONDARY:
        char_width_pt = spec.font_pt * SlideMaster.FONT_WIDTH_RATIO_SECONDARY
    else:
        char_width_pt = spec.font_pt
    chars_per_line = max(1, math.floor(box.width.pt / char_width_pt))
    if spec.effective_is_heading:
        max_chars = chars_per_line * (spec.effective_max_lines or 1)
        rec_chars = max(1, math.floor(max_chars * 0.90))
    else:
        if spec.effective_max_lines is not None:
            max_lines = spec.effective_max_lines
            max_chars = chars_per_line * max_lines
            rec_chars = max(1, math.floor(max_chars * 0.80))
        else:
            line_height = spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
            max_lines = max(1, math.floor(body_h_pt / line_height))
            max_chars = chars_per_line * max_lines
            rec_chars = max(1, math.floor(max_chars * 0.80))
    return max_chars, rec_chars


def _distribute_ratio_markers(
    markers: list[str],
    ratio_markers: list[str],
    avail_max: int,
    avail_rec: int,
    metas: dict[str, FieldMeta],
) -> list[tuple[str, int, int]]:
    """Distribute character budget among ratio quota markers and remainder."""
    allocated_max = 0
    allocated_rec = 0
    ratio_allocs: dict[str, tuple[int, int]] = {}
    for m in ratio_markers:
        meta = metas[m]
        ratio = meta.ratio_quota or 0.0
        r_max = max(1, math.floor(avail_max * ratio))
        r_rec = max(1, math.floor(avail_rec * ratio))
        if meta.quota:
            q_max, q_rec = meta.quota
            r_max = min(q_max, r_max)
            r_rec = min(q_rec, r_rec)
        ratio_allocs[m] = (r_max, r_rec)
        allocated_max += r_max
        allocated_rec += r_rec

    non_ratio = [m for m in markers if m not in ratio_allocs]
    rem_rec = max(len(non_ratio), avail_rec - allocated_rec)
    rem_max = max(len(non_ratio), avail_max - allocated_max)

    main_rec = max(1, math.floor(rem_rec / len(non_ratio))) if non_ratio else 0
    main_max = max(1, math.floor(rem_max / len(non_ratio))) if non_ratio else 0

    results: list[tuple[str, int, int]] = []
    for m in markers:
        if m in ratio_allocs:
            results.append((m, ratio_allocs[m][0], ratio_allocs[m][1]))
        else:
            results.append((m, main_max, main_rec))
    return results


def _distribute_quota_markers(
    markers: list[str],
    quota_markers: list[str],
    main_markers: list[str],
    avail_max: int,
    avail_rec: int,
    metas: dict[str, FieldMeta],
) -> list[tuple[str, int, int]]:
    """Distribute character budget among fixed quota markers and remainder."""
    quota_allocs: dict[str, tuple[int, int]] = {}
    for m in quota_markers:
        quota = metas[m].quota
        q_max, q_rec = quota if quota is not None else (avail_max, avail_rec)
        safe_q_max = min(q_max, max(1, avail_max - len(main_markers)))
        safe_q_rec = min(q_rec, max(1, avail_rec - len(main_markers)))
        quota_allocs[m] = (safe_q_max, safe_q_rec)

    allocated_max = sum(quota_allocs[m][0] for m in quota_markers)
    allocated_rec = sum(quota_allocs[m][1] for m in quota_markers)

    rem_rec = max(len(main_markers), avail_rec - allocated_rec)
    rem_max = max(len(main_markers), avail_max - allocated_max)

    main_rec = max(1, math.floor(rem_rec / len(main_markers)))
    main_max = max(1, math.floor(rem_max / len(main_markers)))

    results: list[tuple[str, int, int]] = []
    for m in markers:
        if m in quota_allocs:
            results.append((m, quota_allocs[m][0], quota_allocs[m][1]))
        else:
            results.append((m, main_max, main_rec))
    return results


def _distribute_marker_chars(
    markers: list[str],
    avail_max: int,
    avail_rec: int,
    metas: dict[str, FieldMeta],
) -> list[tuple[str, int, int]]:
    """Distribute available character capacity among markers in a combined template string."""
    ratio_markers = [
        m for m in markers if m in metas and metas[m].ratio_quota is not None
    ]
    if ratio_markers:
        return _distribute_ratio_markers(markers, ratio_markers, avail_max, avail_rec, metas)

    quota_markers = [
        m for m in markers if m in metas and metas[m].quota is not None
    ]
    main_markers = [m for m in markers if m not in quota_markers]

    if quota_markers and main_markers:
        return _distribute_quota_markers(
            markers, quota_markers, main_markers, avail_max, avail_rec, metas
        )

    if quota_markers and not main_markers:
        results: list[tuple[str, int, int]] = []
        for m in markers:
            q = metas[m].quota
            q_max, q_rec = q if q is not None else (avail_max, avail_rec)
            results.append((m, min(avail_max, q_max), min(avail_rec, q_rec)))
        return results

    rec_each = max(1, math.floor(avail_rec / len(markers)))
    max_each = max(1, math.floor(avail_max / len(markers)))
    return [(m, max_each, rec_each) for m in markers]


def _extract_marker_limits(
    text: str,
    max_chars: int,
    rec_chars: int,
    metas: dict[str, FieldMeta],
) -> list[tuple[str, int, int]]:
    """Extract field markers and determine character distribution."""
    markers = FIELD_MARKER_REGEX.findall(text)
    if not markers:
        return []

    clean_text = FIELD_MARKER_REGEX.sub("", text)
    decor_len = len(clean_text)

    avail_rec = max(len(markers), rec_chars - decor_len)
    avail_max = max(len(markers), max_chars - decor_len)

    if len(markers) == 1:
        m = markers[0]
        meta = metas.get(m)
        if meta and meta.quota is not None:
            q_max, q_rec = meta.quota
            return [(m, min(avail_max, q_max), min(avail_rec, q_rec))]
        return [(m, avail_max, avail_rec)]

    return _distribute_marker_chars(markers, avail_max, avail_rec, metas)


def _process_single_spec(
    box: BoundingBox,
    spec: ParagraphSpec,
    body_h_pt: float,
    template_id: str,
    layout_mode: str,
    metas: dict[str, FieldMeta],
    format_kwargs: dict[str, Any],
) -> list[FieldLimit]:
    """Process a single paragraph spec and extract field limits."""
    if not spec.text:
        return []

    max_c, rec_c = _compute_spec_limits(box, spec, body_h_pt)
    marker_allocations = _extract_marker_limits(spec.text, max_c, rec_c, metas)

    limits: list[FieldLimit] = []
    for m_path, m_max, m_rec in marker_allocations:
        meta = metas.get(m_path)
        notes = meta.format_description(**format_kwargs) if meta else m_path
        limits.append(
            FieldLimit(
                field_path=m_path,
                template_id=template_id,
                layout_mode=layout_mode,
                font_pt=spec.font_pt,
                max_chars=m_max,
                rec_chars=m_rec,
                is_heading=spec.effective_is_heading,
                notes=notes,
            )
        )
    return limits


def calculate_stack_limits(
    box: BoundingBox,
    specs: list[ParagraphSpec],
    template_id: str,
    layout_mode: str,
    metas: dict[str, FieldMeta],
    format_kwargs: dict[str, Any],
) -> list[FieldLimit]:
    """Calculate character limits for each marked field in a paragraph stack."""
    body_h_pt, _ = _compute_body_budget(box, specs)
    results: list[FieldLimit] = []
    for spec in specs:
        spec_limits = _process_single_spec(
            box, spec, body_h_pt, template_id, layout_mode, metas, format_kwargs
        )
        results.extend(spec_limits)
    return results


# ----------------------------------------------------------------------
# 3. Template Reverse Calculation Execution Runner
# ----------------------------------------------------------------------


def _aggregate_field_limits(raw_limits: list[FieldLimit]) -> list[FieldLimit]:
    """Aggregate multiple occurrences of the same field path by choosing the most restrictive limits."""
    grouped: dict[tuple[str, str, str], FieldLimit] = {}
    for lim in raw_limits:
        key = (lim.template_id, lim.layout_mode, lim.field_path)
        if key not in grouped:
            grouped[key] = lim
        else:
            prev = grouped[key]
            # Use minimum character count for conservative safety
            min_rec = min(prev.rec_chars, lim.rec_chars)
            min_max = min(prev.max_chars, lim.max_chars)
            grouped[key] = FieldLimit(
                field_path=lim.field_path,
                template_id=lim.template_id,
                layout_mode=lim.layout_mode,
                font_pt=lim.font_pt,
                max_chars=min_max,
                rec_chars=min_rec,
                is_heading=lim.is_heading,
                notes=lim.notes,
            )
    return list(grouped.values())


def calculate_header_limits() -> list[FieldLimit]:
    """Calculate reverse character limits for standard slide header and lead text."""
    # Header zone geometry (matches SlideMaster margin horizontal span)
    header_width_pt = SlideMaster.CONTENT_BOX.width.pt
    header_height_pt = SlideMaster.HEADER_HEIGHT.pt

    # 1. Subtitle (10pt, 1 line)
    sub_pt = SlideMaster.FONT_PT_SUBTITLE
    sub_chars_per_line = max(1, math.floor(header_width_pt / sub_pt))
    sub_max = sub_chars_per_line
    sub_rec = max(1, math.floor(sub_max * 0.90))

    # 2. Main title (20pt, up to 2 lines within remaining header height)
    title_pt = SlideMaster.FONT_PT_SLIDE_TITLE
    title_chars_per_line = max(1, math.floor(header_width_pt / title_pt))
    sub_occupied_h = sub_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER + 2.0  # space_after_pt=2.0
    title_avail_h = max(0.0, header_height_pt - sub_occupied_h)
    title_line_h = title_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
    title_max_lines = max(1, math.floor(title_avail_h / title_line_h))
    title_max = title_chars_per_line * title_max_lines
    title_rec = max(1, math.floor(title_max * 0.90))

    # 3. Lead text (10.5pt, strictly 1 line within inset lead card)
    lead_box, _ = SlideMaster.get_body_box_with_lead(has_lead_text=True)
    if lead_box is None:
        raise RuntimeError("Failed to resolve lead text bounding box.")
    inner_lead_box = lead_box.inset(
        SlideMaster.CARD_PADDING_X,
        SlideMaster.CARD_PADDING_Y,
    )
    lead_pt = SlideMaster.FONT_PT_LEAD
    lead_chars_per_line = max(1, math.floor(inner_lead_box.width.pt / lead_pt))
    lead_line_h = lead_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
    lead_max_lines = max(1, math.floor(inner_lead_box.height.pt / lead_line_h))
    lead_max = lead_chars_per_line * lead_max_lines
    lead_rec = max(1, math.floor(lead_max * 0.80))

    return [
        FieldLimit(
            field_path="lead_text",
            template_id="CORE-COMMON",
            layout_mode="single",
            font_pt=lead_pt,
            max_chars=lead_max,
            rec_chars=lead_rec,
            is_heading=False,
            notes="要約・示唆リード文 (10.5pt, 1行厳守)",
        ),
        FieldLimit(
            field_path="subtitle",
            template_id="CORE-COMMON",
            layout_mode="single",
            font_pt=sub_pt,
            max_chars=sub_max,
            rec_chars=sub_rec,
            is_heading=True,
            notes="カテゴリ・トラッカー表示 (10pt, 英大文字推奨)",
        ),
        FieldLimit(
            field_path="title",
            template_id="CORE-COMMON",
            layout_mode="single",
            font_pt=title_pt,
            max_chars=title_max,
            rec_chars=title_rec,
            is_heading=True,
            notes="スライドメインタイトル (20pt, 1〜2行、端的な結論)",
        ),
    ]


def run_template_reverse_calculation(
    template_id: str,
    spec: TemplateSpec,
    is_split: bool,
    dispatch_table: dict[str, Any],
) -> list[FieldLimit]:
    """Execute dummy rendering and calculate reverse character limits for a template."""
    if is_split and not spec.has_secondary_layout:
        return []

    layout_mode = "split" if is_split else "single"
    # Base bounding box respects effective body height with lead text for header-rendering slides
    if spec.renders_header:
        _, standard_body_box = SlideMaster.get_body_box_with_lead(has_lead_text=True)
    else:
        standard_body_box = SlideMaster.CONTENT_BOX

    box = (
        SlideMaster.split_horizontal(standard_body_box, 0.5)[0]
        if (is_split and spec.supports_split)
        else standard_body_box
    )

    raw_payload = create_marked_payload(template_id, is_split)
    payload_obj = spec.payload_type.model_validate(raw_payload)
    renderer = dispatch_table.get(template_id)
    if renderer is None:
        raise ValueError(f"No renderer found for template '{template_id}'.")

    dummy_prs = Presentation()
    blank_layout = dummy_prs.slide_layouts[6]
    dummy_slide = dummy_prs.slides.add_slide(blank_layout)

    with capture_paragraph_stacks() as captured_stacks:
        renderer(dummy_slide, payload_obj, box)

    metas = extract_field_metadata(spec.payload_type)
    format_kwargs = _extract_description_kwargs(payload_obj)

    extracted_limits: list[FieldLimit] = []
    for s_box, specs in captured_stacks:
        s_limits = calculate_stack_limits(
            s_box, specs, template_id, layout_mode, metas, format_kwargs
        )
        extracted_limits.extend(s_limits)

    return _aggregate_field_limits(extracted_limits)


def collect_all_rules(
    registry: dict[str, TemplateSpec],
) -> list[FieldLimit]:
    """Run reverse calculations for all registered templates across single and split layouts."""
    dispatch_table = build_dynamic_dispatch_table()
    all_limits: list[FieldLimit] = []

    # 1. Slide-wide common header limits
    all_limits.extend(calculate_header_limits())

    # 2. Template-specific field limits
    for tid in sorted(registry.keys(), key=natural_sort_key):
        spec = registry[tid]
        # Single layout
        single_limits = run_template_reverse_calculation(
            tid, spec, is_split=False, dispatch_table=dispatch_table
        )
        all_limits.extend(single_limits)

        # Split / High-density layout
        if spec.has_secondary_layout:
            split_limits = run_template_reverse_calculation(
                tid, spec, is_split=True, dispatch_table=dispatch_table
            )
            all_limits.extend(split_limits)

    return all_limits


# ----------------------------------------------------------------------
# 4. Deterministic Markdown Rule Specification Generator
# ----------------------------------------------------------------------


def _format_markdown_row(lim: FieldLimit, registry: dict[str, TemplateSpec]) -> str:
    """Format a single FieldLimit into a clean Markdown table row."""
    if lim.layout_mode == "split":
        spec = registry.get(lim.template_id)
        layout_label = (
            spec.secondary_mode_label
            if spec and spec.secondary_mode_label
            else "左右分割 (50%)"
        )
    else:
        layout_label = "全スライド共通" if lim.template_id == "CORE-COMMON" else "単体全幅 (100%)"

    heading_str = "見出し" if lim.is_heading else "本文/セル"
    return (
        f"| `{lim.template_id}` | `{lim.field_path}` | {layout_label} | "
        f"**{lim.rec_chars}** 字 | {lim.max_chars} 字 | {lim.font_pt:.1f} pt | "
        f"{heading_str} | {lim.notes} |"
    )


def generate_rules_markdown(
    registry: dict[str, TemplateSpec],
    all_limits: list[FieldLimit],
) -> str:
    """Generate deterministic, timestamp-independent AI_SLIDE_RULES.md content."""
    # Resolve dynamic limits for header guidance
    header_map = {lim.field_path: lim for lim in all_limits if lim.template_id == "CORE-COMMON"}
    t_lim = header_map.get("title")
    s_lim = header_map.get("subtitle")
    l_lim = header_map.get("lead_text")

    t_rec = t_lim.rec_chars if t_lim else 75
    t_max = t_lim.max_chars if t_lim else 84
    t_pt = t_lim.font_pt if t_lim else SlideMaster.FONT_PT_SLIDE_TITLE
    t_cpl = t_max // 2

    s_rec = s_lim.rec_chars if s_lim else 75
    s_max = s_lim.max_chars if s_lim else 84
    s_pt = s_lim.font_pt if s_lim else SlideMaster.FONT_PT_SUBTITLE

    l_rec = l_lim.rec_chars if l_lim else 61
    l_max = l_lim.max_chars if l_lim else 77
    l_pt = l_lim.font_pt if l_lim else SlideMaster.FONT_PT_LEAD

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
        f"   - **`title`（スライドメインタイトル / {t_pt:.0f}pt）:** 推奨 **{t_rec}** 字（上限 {t_max} 字 / 最大2行）。1行あたり約{t_cpl}字を目安に、スライドのコアメッセージや結論を端的に提示せよ。",
        f"   - **`subtitle`（カテゴリ・トラッカー / {s_pt:.0f}pt）:** 推奨 **{s_rec}** 字（上限 {s_max} 字 / 1行）。英大文字や章・アジェンダ名を簡潔に表記せよ。",
        f"   - **`lead_text`（要約リード文 / {l_pt:.1f}pt）:** 推奨 **{l_rec}** 字（上限 {l_max} 字 / **1行厳守**）。背景カードの縦幅制約から2行以上の折り返しは枠溢れを起こすため、エグゼクティブサマリーとして必ず1行に凝縮せよ。",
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
    ]

    for tid in sorted(registry.keys(), key=natural_sort_key):
        spec = registry[tid]
        split_mark = "対応" if spec.supports_split else "不可"
        raw_doc = spec.summary_ja or spec.payload_type.__doc__ or spec.description
        doc_summary = raw_doc.strip().split("\n")[0].strip()
        lines.append(f"| `{tid}` | {spec.description} | {split_mark} | {doc_summary} |")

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

    # Sort deterministically: CORE-COMMON first, then natural_sort_key(template_id), layout_mode, field_path
    def _limit_sort_key(lim: FieldLimit) -> tuple[int, Any, bool, str]:
        order = 0 if lim.template_id == "CORE-COMMON" else 1
        return (order, natural_sort_key(lim.template_id), lim.layout_mode != "single", lim.field_path)

    sorted_limits = sorted(all_limits, key=_limit_sort_key)

    for lim in sorted_limits:
        lines.append(_format_markdown_row(lim, registry))

    lines.append("")
    return "\n".join(lines)


# ----------------------------------------------------------------------
# 5. Visual Audit Deck Generator (visual_check_deck.pptx)
# ----------------------------------------------------------------------


def generate_exact_japanese_text(target_len: int, prefix: str = "") -> str:
    """Generate Japanese business dummy text of exactly target_len characters."""
    if target_len <= 0:
        return ""
    if len(prefix) >= target_len:
        return prefix[:target_len]

    needed = target_len - len(prefix)
    repeated = SAMPLE_JAPANESE_SEED * ((needed // len(SAMPLE_JAPANESE_SEED)) + 2)
    return f"{prefix}{repeated[:needed]}"


def _populate_recommended_payload(
    data: Any,
    template_id: str,
    layout_mode: str,
    model_cls: type[BasePayload],
    metas: dict[str, FieldMeta],
    limits_map: dict[tuple[str, str, str], int],
    path: str = "",
) -> Any:
    """Recursively populate payload string fields with exact recommended Japanese characters."""
    if isinstance(data, str):
        if _is_literal_field(model_cls, path):
            return data
        canonical_path = metas[path].field_path if path in metas else path
        rec_chars = limits_map.get((template_id, layout_mode, canonical_path))
        if rec_chars is not None and rec_chars > 0:
            return generate_exact_japanese_text(rec_chars)
        return data

    if isinstance(data, dict):
        return {
            k: _populate_recommended_payload(
                v,
                template_id,
                layout_mode,
                model_cls,
                metas,
                limits_map,
                f"{path}.{k}" if path else k,
            )
            for k, v in data.items()
        }

    if isinstance(data, list):
        return [
            _populate_recommended_payload(
                item,
                template_id,
                layout_mode,
                model_cls,
                metas,
                limits_map,
                path,
            )
            for item in data
        ]

    return data


def build_visual_audit_deck(
    limits: list[FieldLimit],
    registry: dict[str, TemplateSpec] | None = None,
) -> PresentationDeck:
    """Construct full visual audit presentation deck containing all verification slides."""
    target_registry = registry if registry is not None else TEMPLATE_REGISTRY
    limits_map = {
        (lim.template_id, lim.layout_mode, lim.field_path): lim.rec_chars
        for lim in limits
    }
    slides: list[SlideDefinition] = []

    # 1. Single layout slides (and secondary non-split high-density layouts)
    for tid in sorted(target_registry.keys(), key=natural_sort_key):
        spec = target_registry[tid]
        metas = extract_field_metadata(spec.payload_type)

        single_payload = _populate_recommended_payload(
            spec.sample_payload,
            tid,
            "single",
            spec.payload_type,
            metas,
            limits_map,
        )
        if spec.layout_type == "cover":
            title = str(single_payload.get("title", f"{spec.description} 検証"))
            lead_text = None
        else:
            title = f"{spec.description} 単体検証"
            lead_text = f"{spec.description} の固定フォントおよび共通余白の視覚的境界検証。"

        slides.append(
            SlideDefinition(
                template_id=tid,
                title=title,
                lead_text=lead_text,
                payload=single_payload,
            )
        )

        if spec.has_secondary_layout and not spec.supports_split:
            dense_payload = _populate_recommended_payload(
                spec.effective_split_payload,
                tid,
                "split",
                spec.payload_type,
                metas,
                limits_map,
            )
            mode_label = spec.secondary_mode_label or "高密度"
            slides.append(
                SlideDefinition(
                    template_id=tid,
                    title=f"{spec.description} 検証 ({mode_label})",
                    lead_text=f"{spec.description} ({mode_label}) の視覚的境界検証。",
                    payload=dense_payload,
                )
            )

    # 2. Paired split layout slides (pairing split-capable templates)
    split_tids = [
        tid for tid in sorted(target_registry.keys(), key=natural_sort_key) if target_registry[tid].supports_split
    ]
    for i in range(0, len(split_tids), 2):
        left_tid = split_tids[i]
        right_tid = split_tids[i + 1] if i + 1 < len(split_tids) else split_tids[0]
        left_spec = target_registry[left_tid]
        right_spec = target_registry[right_tid]

        left_metas = extract_field_metadata(left_spec.payload_type)
        right_metas = extract_field_metadata(right_spec.payload_type)

        left_payload = _populate_recommended_payload(
            left_spec.effective_split_payload,
            left_tid,
            "split",
            left_spec.payload_type,
            left_metas,
            limits_map,
        )
        right_payload = _populate_recommended_payload(
            right_spec.effective_split_payload,
            right_tid,
            "split",
            right_spec.payload_type,
            right_metas,
            limits_map,
        )

        slides.append(
            SlideDefinition(
                template_id=left_tid,
                title=f"左右分割配置検証: {left_tid} ({left_spec.description}) + {right_tid} ({right_spec.description})",
                lead_text=f"{left_tid} と {right_tid} の左右分割ペインにおける高密度フォントおよび境界検証。",
                payload=left_payload,
                right_template_id=right_tid,
                right_payload=right_payload,
                split_ratio=0.5,
            )
        )

    return PresentationDeck(theme_name="corporate_blue", slides=slides)


# ----------------------------------------------------------------------
# 6. Main Entry Point
# ----------------------------------------------------------------------


def main() -> None:
    """Execute devtools: recalculate rules, write AI_SLIDE_RULES.md, and visual_check_deck.pptx."""
    print(">>> Slide Engine Devtools: Running reverse calculations across all templates...")
    limits = collect_all_rules(TEMPLATE_REGISTRY)

    artifacts_dir = Path("artifacts")
    artifacts_dir.mkdir(exist_ok=True)

    # 1. Output AI_SLIDE_RULES.md
    rules_md_path = artifacts_dir / "AI_SLIDE_RULES.md"
    rules_content = generate_rules_markdown(TEMPLATE_REGISTRY, limits)
    rules_md_path.write_text(rules_content, encoding="utf-8")
    print(f"[OK] Generated deterministic rules: {rules_md_path.resolve()}")

    # 2. Output visual_check_deck.pptx
    deck = build_visual_audit_deck(limits)
    prs, summary = generate_presentation(deck)
    deck_path = artifacts_dir / "visual_check_deck.pptx"
    prs.save(str(deck_path))
    print(
        f"[OK] Generated visual check deck: {deck_path.resolve()} "
        f"({summary['rendered_slides']} slides, {summary['duration_ms']}ms)"
    )


if __name__ == "__main__":
    main()

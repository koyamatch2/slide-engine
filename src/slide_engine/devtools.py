"""Development tool for automated rule generation and visual verification deck creation.

Build-time utility that hooks into template rendering pipelines, captures bounding boxes
and fixed typography parameters, calculates safe character counts, and exports:
1. artifacts/AI_SLIDE_RULES.md (Deterministic system prompt rules for LLM prompting)
2. artifacts/visual_check_deck.pptx (Visual audit deck with exact recommended text lengths)
"""

from __future__ import annotations

import functools
import math
import re
import types
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Annotated, Any, Literal, Union, get_args, get_origin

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
)

FIELD_MARKER_REGEX = re.compile(r"__FIELD:([a-zA-Z0-9_.\[\]]+)__")

SAMPLE_JAPANESE_SEED = (
    "次世代エンタープライズ統合データ基盤刷新計画の策定と段階的移行アプローチに関する戦略的提言。"
    "全社横断的なデータガバナンスとリアルタイム分析パイプラインの構築を通じて、意思決定の迅速化と"
    "業務プロセスの抜本的効率化を強力に牽引する。クラウドネイティブアーキテクチャの導入により運用コストを"
    "削減し、ミッションクリティカルな要件にも耐えうる高可用性と堅牢なセキュリティ統制を両立させる。"
)


@dataclass(frozen=True)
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
        return re.sub(
            r"\{([a-zA-Z0-9_]+)\}",
            lambda m: str(kwargs.get(m.group(1), m.group(0))),
            self.description,
        )


def unwrap_model_type(annotation: Any) -> type[BasePayload] | None:
    """Extract a BasePayload subclass from an annotation if present."""
    if isinstance(annotation, type) and issubclass(annotation, BasePayload):
        return annotation
    origin = get_origin(annotation)
    args = get_args(annotation)
    if origin is Annotated and args:
        return unwrap_model_type(args[0])
    if origin in (Union, types.UnionType, list, Sequence, tuple, set) and args:
        for arg in args:
            if arg is not type(None) and (unwrapped := unwrap_model_type(arg)) is not None:
                return unwrapped
    return None


def _is_literal_annotation(annotation: Any) -> bool:
    """Return True if annotation is or contains a Literal type."""
    origin = get_origin(annotation)
    if origin is Literal:
        return True
    args = get_args(annotation)
    if origin is Annotated and args:
        return _is_literal_annotation(args[0])
    if origin in (Union, types.UnionType, list, Sequence, tuple, set) and args:
        return any(_is_literal_annotation(a) for a in args if a is not type(None))
    return False


def _parse_field_extras(
    raw_extra: Any,
) -> tuple[tuple[int, int] | None, float | None, str | None]:
    """Parse quota, ratio_quota, and rule_group from field's json_schema_extra."""
    if not isinstance(raw_extra, dict):
        return None, None, None
    q = raw_extra.get("quota")
    quota = (
        (q[0], q[1])
        if (
            isinstance(q, (tuple, list))
            and len(q) == 2
            and isinstance(q[0], int)
            and not isinstance(q[0], bool)
            and isinstance(q[1], int)
            and not isinstance(q[1], bool)
        )
        else None
    )
    rq = raw_extra.get("ratio_quota")
    ratio_quota = float(rq) if isinstance(rq, (int, float)) and not isinstance(rq, bool) else None
    g = raw_extra.get("rule_group")
    return quota, ratio_quota, (g if isinstance(g, str) else None)


@functools.lru_cache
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


LayoutMode = Literal["single", "secondary"]


@dataclass(frozen=True)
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
    metas: dict[str, FieldMeta],
    transform_fn: Callable[[str, str], str],
    path: str = "",
) -> Any:
    """Recursively traverse payload data and apply transform_fn to non-Literal string leaves."""
    if isinstance(data, str):
        meta = metas.get(path)
        if meta is not None and meta.is_literal:
            return data
        canonical_path = meta.field_path if meta is not None else path
        return transform_fn(canonical_path, data)

    if isinstance(data, dict):
        return {
            k: _transform_payload_strings(
                v,
                metas,
                transform_fn,
                f"{path}.{k}" if path else k,
            )
            for k, v in data.items()
        }

    if isinstance(data, list):
        return [_transform_payload_strings(item, metas, transform_fn, path) for item in data]

    return data


def has_secondary_layout(spec: TemplateSpec) -> bool:
    """Return True if spec supports horizontal split or defines a secondary dense sample."""
    return spec.supports_split or spec.secondary_sample_payload is not None


def effective_secondary_payload(spec: TemplateSpec) -> dict[str, Any]:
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
    markers = [m if m in metas else (m.lower() if m.lower() in metas else m) for m in raw_markers]

    decor_len = len(FIELD_MARKER_REGEX.sub("", text))
    avail_max = max(len(markers), max_chars - decor_len)
    avail_rec = max(len(markers), rec_chars - decor_len)

    main_count = sum(1 for m in markers if m not in metas or metas[m].quota is None)
    quota_allocs: dict[str, tuple[int, int]] = {}
    for m in markers:
        if (meta := metas.get(m)) is not None and meta.quota is not None:
            q_max, q_rec = meta.quota
            quota_allocs[m] = (
                min(q_max, max(1, avail_max - main_count)),
                min(q_rec, max(1, avail_rec - main_count)),
            )

    if main_count:
        alloc_max = sum(quota_allocs[m][0] for m in markers if m in quota_allocs)
        alloc_rec = sum(quota_allocs[m][1] for m in markers if m in quota_allocs)
        main_alloc = (
            max(1, max(main_count, avail_max - alloc_max) // main_count),
            max(1, max(main_count, avail_rec - alloc_rec) // main_count),
        )
    else:
        main_alloc = (0, 0)

    return [(m, *(quota_allocs.get(m) or main_alloc)) for m in markers]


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


def run_template_reverse_calculation(
    template_id: str,
    spec: TemplateSpec,
    is_secondary: bool,
    dispatch_table: Mapping[str, Any],
    prs: Any | None = None,
) -> list[FieldLimit]:
    """Execute dummy rendering and calculate reverse character limits for a template."""
    if is_secondary and not has_secondary_layout(spec):
        return []
    renderer = dispatch_table.get(template_id)
    if renderer is None:
        raise ValueError(f"No renderer found for template '{template_id}'.")

    _, body_box = (
        SlideMaster.get_body_box_with_lead(has_lead_text=True)
        if spec.renders_header
        else (None, SlideMaster.CONTENT_BOX)
    )
    box = body_box.split_horizontal(0.5)[0] if is_secondary and spec.supports_split else body_box

    payload_obj = spec.payload_type.model_validate(create_marked_payload(template_id, is_secondary))
    slide = _create_dummy_slide(prs)
    return _observe_and_calculate(
        lambda: renderer(slide, payload_obj, box),
        template_id=template_id,
        layout_mode="secondary" if is_secondary else "single",
        metas=extract_field_metadata(spec.payload_type),
        format_kwargs=_extract_description_kwargs(payload_obj),
    )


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


def _format_markdown_row(lim: FieldLimit, registry: Mapping[str, TemplateSpec]) -> str:
    """Format a single FieldLimit into a clean Markdown table row."""
    if lim.layout_mode == "secondary":
        spec = registry.get(lim.template_id)
        layout_label = (
            spec.secondary_mode_label if spec and spec.secondary_mode_label else "左右分割 (50%)"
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
    ]

    for tid in sorted(registry.keys(), key=natural_sort_key):
        spec = registry[tid]
        split_mark = "対応" if spec.supports_split else "不可"
        doc_summary = spec.summary_ja.strip().splitlines()[0].strip()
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
    slides: list[SlideDefinition] = []

    for tid in ordered_tids:
        spec = target_registry[tid]
        single_payload = _build_audit_payload(tid, spec, "single", limits_map)
        if not spec.renders_header:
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

        if has_secondary_layout(spec) and not spec.supports_split:
            mode_label = spec.secondary_mode_label or "高密度"
            slides.append(
                SlideDefinition(
                    template_id=tid,
                    title=f"{spec.description} 検証 ({mode_label})",
                    lead_text=f"{spec.description} ({mode_label}) の視覚的境界検証。",
                    payload=_build_audit_payload(tid, spec, "secondary", limits_map),
                )
            )

    split_tids = [tid for tid in ordered_tids if target_registry[tid].supports_split]
    for i in range(0, len(split_tids), 2):
        left_tid = split_tids[i]
        right_tid = split_tids[i + 1] if i + 1 < len(split_tids) else split_tids[0]
        left_spec, right_spec = target_registry[left_tid], target_registry[right_tid]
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

    return PresentationDeck(theme_name="corporate_blue", slides=slides)


# ----------------------------------------------------------------------
# 6. Main Entry Point
# ----------------------------------------------------------------------


def main() -> None:
    """Execute devtools: recalculate rules, write AI_SLIDE_RULES.md, and visual_check_deck.pptx."""
    print(">>> Slide Engine Devtools: Running reverse calculations across all templates...")
    registry = get_template_registry()
    limits = collect_all_rules(registry)

    artifacts_dir = Path("artifacts")
    artifacts_dir.mkdir(exist_ok=True)

    # 1. Output AI_SLIDE_RULES.md
    rules_md_path = artifacts_dir / "AI_SLIDE_RULES.md"
    rules_content = generate_rules_markdown(registry, limits)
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

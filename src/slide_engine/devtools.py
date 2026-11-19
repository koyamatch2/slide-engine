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
import sys
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, replace
from functools import cache
from itertools import batched
from pathlib import Path
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, override

from pydantic import BaseModel, Field, PositiveInt, field_validator
from pydantic.json_schema import GenerateJsonSchema, JsonSchemaValue
from pydantic_core import core_schema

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
    ImmutableSeq,
    PresentationDeck,
    SafeText,
    SlideDefinition,
    StrictModel,
    TemplateSpec,
    get_template_registry,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = [
    "FieldLimit",
    "FieldMeta",
    "LayoutMode",
    "build_visual_audit_deck",
    "collect_all_rules",
    "extract_field_metadata",
    "main",
    "transform_payload_strings",
]

_FIELD_MARKER_REGEX: Final[re.Pattern[str]] = re.compile(r"__FIELD:([0-9A-F]+)__")
_DESC_PLACEHOLDER_RE: Final[re.Pattern[str]] = re.compile(r"\{([a-zA-Z_][a-zA-Z0-9_]*)\}")
_REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent.parent
_CATALOG_START_MARKER: Final[str] = "<!-- BEGIN_TEMPLATE_CATALOG -->"
_CATALOG_END_MARKER: Final[str] = "<!-- END_TEMPLATE_CATALOG -->"
_HEIGHT_TOL_PT: Final[float] = 1e-6
_HEADING_SAFETY_FACTOR: Final[float] = 0.90
_BODY_SAFETY_FACTOR: Final[float] = 0.80
_SPLIT_PAIR_SIZE: Final[int] = 2
_QUOTA_PAIR_LEN: Final[int] = 2

_SAMPLE_JAPANESE_SEED: Final[str] = (
    "次世代エンタープライズ統合データ基盤刷新計画の策定と段階的移行アプローチに関する戦略的提言。"
    "全社横断的なデータガバナンスとリアルタイム分析パイプラインの構築を通じて、意思決定の迅速化と"
    "業務プロセスの抜本的効率化を強力に牽引する。クラウドネイティブアーキテクチャの導入により運用コストを"
    "削減し、ミッションクリティカルな要件にも耐えうる高可用性と堅牢なセキュリティ統制を両立させる。"
)
_SAMPLE_ASCII_SEED: Final[str] = "123,456.78%+90.12%-34.56%"


@dataclass(frozen=True, slots=True, kw_only=True)
class FieldMeta:
    """Field metadata resolved from Pydantic models for build-time calculations."""

    field_path: str
    description: str = ""
    quota: tuple[int, int] | None = None
    is_literal: bool = False


def _unwrap_optional_anyof(node: Mapping[str, Any]) -> Mapping[str, Any] | None:
    """Return the single non-null branch of an Optional anyOf JSON schema node, if any."""
    if "anyOf" not in node:
        return None
    non_null = [b for b in node["anyOf"] if b.get("type") != "null"]
    return non_null[0] if len(non_null) == 1 and isinstance(non_null[0], Mapping) else None


def _resolve_schema_leaf(node: Mapping[str, Any], defs: Mapping[str, Any]) -> Mapping[str, Any]:
    """Unwrap $ref, array items, and Optional anyOf wrappers to the underlying schema node."""
    current = node
    while True:
        if "$ref" in current:
            current = defs[str(current["$ref"]).removeprefix("#/$defs/")]
        elif isinstance(items := current.get("items"), Mapping):
            current = items
        elif (inner := _unwrap_optional_anyof(current)) is not None:
            current = inner
        else:
            return current


def _merge_field_meta(results: dict[str, FieldMeta], key: str, meta: FieldMeta) -> None:
    """Insert FieldMeta into results while rejecting incompatible rule_group collisions."""
    if (existing := results.get(key)) is not None and existing != meta:
        raise ValueError(f"Conflicting rule_group metadata for '{key}': {existing!r} vs {meta!r}.")
    results[key] = meta


def _collect_schema_metadata(
    props: Mapping[str, Any],
    defs: Mapping[str, Any],
    canon_prefix: str = "",
    raw_prefix: str = "",
) -> dict[str, FieldMeta]:
    """Recursively extract FieldMeta entries from Pydantic-generated JSON schema properties."""
    results: dict[str, FieldMeta] = {}
    c_pfx = f"{canon_prefix}." if canon_prefix else ""
    r_pfx = f"{raw_prefix}." if raw_prefix else ""
    for name, prop in props.items():
        if not isinstance(prop, Mapping):
            continue
        rule_group = prop.get("rule_group")
        canonical_path = f"{c_pfx}{rule_group or name}"
        raw_path = f"{r_pfx}{name}"
        resolved = _resolve_schema_leaf(prop, defs)
        if isinstance(sub_props := resolved.get("properties"), Mapping):
            if "quota" in prop:
                raise ValueError(f"Sub-model field '{raw_path}' cannot declare 'quota'.")
            for k, child_meta in _collect_schema_metadata(
                sub_props, defs, canonical_path, raw_path
            ).items():
                _merge_field_meta(results, k, child_meta)
            continue
        raw_quota: Any = prop.get("quota")
        quota = (int(raw_quota[0]), int(raw_quota[1])) if raw_quota is not None else None
        meta = FieldMeta(
            field_path=canonical_path,
            description=str(prop.get("description") or ""),
            quota=quota,
            is_literal="enum" in resolved,
        )
        _merge_field_meta(results, canonical_path, meta)
        _merge_field_meta(results, raw_path, meta)
    return results


class _FieldExtras(StrictModel):
    """Validated json_schema_extra metadata contract for template payload fields."""

    quota: ImmutableSeq[PositiveInt] | None = Field(
        default=None, min_length=_QUOTA_PAIR_LEN, max_length=_QUOTA_PAIR_LEN
    )
    rule_group: SafeText | None = None

    @field_validator("quota", mode="after")
    @classmethod
    def _validate_quota_bounds(cls, value: Sequence[int] | None) -> Sequence[int] | None:
        """Require quota bounds 1 <= rec <= max."""
        if value is not None and value[0] < value[1]:
            raise ValueError(f"Invalid 'quota' bounds {value!r}: require 1 <= rec <= max.")
        return value


class _FieldExtrasSchemaValidator(GenerateJsonSchema):
    """Traverse Pydantic field schemas to validate json_schema_extra via _FieldExtras."""

    @override
    def model_field_schema(self, schema: core_schema.ModelField) -> JsonSchemaValue:
        extra = schema.get("metadata", {}).get("pydantic_js_extra")
        if extra is not None:
            _FieldExtras.model_validate(extra)
        return super().model_field_schema(schema)


@cache
def extract_field_metadata(model_cls: type[BaseModel]) -> Mapping[str, FieldMeta]:
    """Validate field extras and extract immutable metadata and rule_group aliases."""
    schema = model_cls.model_json_schema(schema_generator=_FieldExtrasSchemaValidator)
    results = _collect_schema_metadata(schema.get("properties", {}), schema.get("$defs", {}))
    return MappingProxyType(results)


type LayoutMode = Literal["single", "secondary"]


@dataclass(frozen=True, slots=True, kw_only=True)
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
    """Recursively traverse payload dicts or models and transform non-Literal string leaves."""
    prefix = f"{path}." if path else ""
    match data:
        case str():
            meta = metas[path]
            return data if meta.is_literal else transform_fn(meta.field_path, data)
        case BaseModel():
            updates = {
                fname: transform_payload_strings(
                    getattr(data, fname), metas, transform_fn, f"{prefix}{fname}"
                )
                for fname in type(data).model_fields
            }
            return data.model_copy(update=updates)
        case Mapping():
            return {
                k: transform_payload_strings(v, metas, transform_fn, f"{prefix}{k}")
                for k, v in data.items()
            }
        case list() | tuple():
            items = (transform_payload_strings(item, metas, transform_fn, path) for item in data)
            return tuple(items) if isinstance(data, tuple) else list(items)
        case _:
            return data


def _encode_marker(field_path: str) -> str:
    """Encode a canonical field path as a case-invariant hex marker token."""
    return f"__FIELD:{field_path.encode('utf-8').hex().upper()}__"


def _decode_marker(token: str) -> str:
    """Decode a hex marker token back to its canonical field path."""
    return bytes.fromhex(token).decode("utf-8")


# ----------------------------------------------------------------------
# 2. Rendering Interception and Reverse Calculation
# ----------------------------------------------------------------------


def _extract_description_kwargs(payload: BasePayload) -> dict[str, Any]:
    """Extract formatting variables (num_<field_name>) for dynamic description templating."""
    return {
        f"num_{field_name}": len(val)
        for field_name in payload.__class__.model_fields
        if isinstance(val := getattr(payload, field_name, None), list | tuple)
    }


def _format_description(description: str, format_kwargs: Mapping[str, Any]) -> str:
    """Substitute known payload placeholders without failing on unrelated braces."""
    if not format_kwargs:
        return description
    return _DESC_PLACEHOLDER_RE.sub(
        lambda m: str(format_kwargs[key]) if (key := m.group(1)) in format_kwargs else m.group(0),
        description,
    )


def _compute_body_budget(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> float:
    """Validate fixed-line height budget and return per-paragraph variable height in pt."""
    fixed_h_pt = sum(
        spec.effective_max_lines * spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
        + (spec.space_after_pt or 0.0)
        for spec in specs
        if spec.effective_max_lines is not None
    )
    if fixed_h_pt > box.height.pt + _HEIGHT_TOL_PT:
        raise ValueError(
            f"Fixed-line height ({fixed_h_pt:.1f}pt) exceeds box height ({box.height.pt:.1f}pt)."
        )
    body_count = sum(1 for spec in specs if spec.effective_max_lines is None)
    return max(0.0, box.height.pt - fixed_h_pt) / body_count if body_count else 0.0


def _compute_spec_max_chars(box: BoundingBox, spec: ParagraphSpec, body_h_pt: float) -> int:
    """Compute physical max_chars for a single paragraph spec or fail fast on overflow."""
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
    return chars_per_line * max_lines


def _allocate_marker_budget(avail: int, caps: Sequence[int | None]) -> list[int]:
    """Allocate character budget across constrained and main markers while guaranteeing >= 1 each."""
    n = len(caps)
    allocs = [1] * n
    spare = avail - n
    for idx, cap in enumerate(caps):
        if cap is not None:
            grant = min(cap - 1, spare)
            allocs[idx] += grant
            spare -= grant
    if main_indices := [idx for idx, cap in enumerate(caps) if cap is None]:
        share = spare // len(main_indices)
        for idx in main_indices:
            allocs[idx] += share
    return allocs


@dataclass(frozen=True, slots=True)
class _MarkerLimit:
    """Allocated character bounds for a single field marker."""

    field_path: str
    max_chars: int
    rec_chars: int


def _extract_marker_limits(
    text: str, max_chars: int, safety_factor: float, metas: Mapping[str, FieldMeta]
) -> list[_MarkerLimit]:
    """Extract field markers, allocate net physical capacity, and apply safety margin."""
    if not (raw_tokens := _FIELD_MARKER_REGEX.findall(text)):
        return []
    markers = [_decode_marker(tok) for tok in raw_tokens]
    decor_len = len(_FIELD_MARKER_REGEX.sub("", text))
    avail_max = max_chars - decor_len
    if avail_max < len(markers):
        raise ValueError(
            f"Decor ({decor_len} chars) leaves insufficient room for {len(markers)} marker(s)."
        )
    quotas = [m.quota if (m := metas.get(k)) else None for k in markers]
    max_allocs = _allocate_marker_budget(avail_max, [q[0] if q else None for q in quotas])
    results: list[_MarkerLimit] = []
    for marker, m_max, quota in zip(markers, max_allocs, quotas, strict=True):
        if (safe_rec := math.floor(m_max * safety_factor)) < 1:
            raise ValueError(
                f"Field '{marker}' capacity ({m_max} chars) is too small for safety factor {safety_factor:.2f}."
            )
        m_rec = min(quota[1], safe_rec) if quota is not None else safe_rec
        results.append(_MarkerLimit(marker, m_max, m_rec))
    return results


def _calculate_stack_limits(
    box: BoundingBox,
    specs: Sequence[ParagraphSpec],
    template_id: str,
    layout_mode: LayoutMode,
    metas: Mapping[str, FieldMeta],
    format_kwargs: dict[str, Any],
) -> list[FieldLimit]:
    """Calculate character limits for each marked field in a paragraph stack."""
    active_specs = [s for s in specs if s.has_content]
    body_h_pt = _compute_body_budget(box, active_specs)
    results: list[FieldLimit] = []
    for spec in active_specs:
        max_c = _compute_spec_max_chars(box, spec, body_h_pt)
        safety = _HEADING_SAFETY_FACTOR if spec.is_heading else _BODY_SAFETY_FACTOR
        for m_lim in _extract_marker_limits(spec.text or "", max_c, safety, metas):
            meta = metas.get(m_lim.field_path)
            notes = (
                m_lim.field_path
                if meta is None
                else _format_description(meta.description, format_kwargs)
            )
            results.append(
                FieldLimit(
                    field_path=m_lim.field_path,
                    template_id=template_id,
                    layout_mode=layout_mode,
                    font_pt=spec.font_pt,
                    max_chars=m_lim.max_chars,
                    rec_chars=m_lim.rec_chars,
                    is_heading=spec.is_heading,
                    notes=notes,
                    ascii_only=spec.font_family == SlideMaster.FONT_FAMILY_SECONDARY,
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
    metas: Mapping[str, FieldMeta],
    format_kwargs: dict[str, Any],
) -> list[FieldLimit]:
    """Execute render_call under layout observation and aggregate conservative field limits."""
    raw_limits: list[FieldLimit] = []

    def _hook(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        raw_limits.extend(
            _calculate_stack_limits(box, specs, template_id, layout_mode, metas, format_kwargs)
        )

    with observe_layout(_hook):
        render_call()

    grouped: dict[str, FieldLimit] = {}
    for lim in raw_limits:
        prev = grouped.get(lim.field_path)
        grouped[lim.field_path] = (
            lim
            if prev is None
            else replace(
                lim,
                max_chars=min(prev.max_chars, lim.max_chars),
                rec_chars=min(prev.rec_chars, lim.rec_chars),
                ascii_only=prev.ascii_only or lim.ascii_only,
            )
        )
    return sorted(grouped.values(), key=lambda lim: lim.field_path)


def _calculate_header_limits(prs: PresentationType) -> list[FieldLimit]:
    """Calculate reverse character limits for standard slide header and lead text."""
    slide = add_clean_slide(prs)
    return _observe_and_calculate(
        lambda: render_standard_header(
            slide,
            _encode_marker("title"),
            _encode_marker("subtitle"),
            _encode_marker("lead_text"),
        ),
        "CORE-COMMON",
        "single",
        extract_field_metadata(SlideDefinition),
        {},
    )


def _resolve_probe_box(spec: TemplateSpec, layout_mode: LayoutMode) -> BoundingBox:
    """Resolve effective body bounding box for single, split, or dense layout probing."""
    base_box = (
        SlideMaster.get_body_box_with_lead(has_lead_text=True)[1]
        if spec.renders_header
        else SlideMaster.CONTENT_BOX
    )
    if layout_mode == "secondary" and spec.secondary_variant == "split":
        return base_box.split_horizontal()[0]
    return base_box


def _run_template_reverse_calculation(
    template_id: str,
    spec: TemplateSpec,
    layout_mode: LayoutMode,
    dispatch_table: Mapping[str, Any],
    prs: PresentationType,
) -> list[FieldLimit]:
    """Execute dummy rendering and calculate reverse character limits for a template."""
    renderer = dispatch_table[template_id]
    box = _resolve_probe_box(spec, layout_mode)
    base_sample = (
        spec.effective_secondary_payload if layout_mode == "secondary" else spec.sample_payload
    )
    base_obj = spec.payload_type.model_validate(base_sample)
    metas = extract_field_metadata(spec.payload_type)
    expected_paths: set[str] = set()

    def _mark_leaf(cpath: str, _val: str) -> str:
        expected_paths.add(cpath)
        return _encode_marker(cpath)

    payload_obj = transform_payload_strings(base_obj, metas, _mark_leaf)
    slide = add_clean_slide(prs)
    limits = _observe_and_calculate(
        lambda: renderer(slide, payload_obj, box),
        template_id,
        layout_mode,
        metas,
        _extract_description_kwargs(base_obj),
    )
    if (captured_paths := {lim.field_path for lim in limits}) != expected_paths:
        missing = sorted(expected_paths - captured_paths)
        raise RuntimeError(
            f"Template '{template_id}' ({layout_mode}) failed to notify layout observer "
            f"for field marker(s): {missing}."
        )
    return limits


@cache
def collect_all_rules() -> tuple[FieldLimit, ...]:
    """Run reverse calculations and return limits in canonical order.

    Ordered by CORE-COMMON first, then template ID in natural order, layout mode
    ('single' before 'secondary'), and field_path.
    """
    registry = get_template_registry()
    dispatch_table = build_dynamic_dispatch_table()
    scratch_prs = create_presentation()
    all_limits = _calculate_header_limits(scratch_prs)
    for tid in sorted(registry, key=natural_sort_key):
        spec = registry[tid]
        modes: tuple[LayoutMode, ...] = (
            ("single",) if spec.secondary_variant == "none" else ("single", "secondary")
        )
        for layout_mode in modes:
            all_limits.extend(
                _run_template_reverse_calculation(
                    tid, spec, layout_mode, dispatch_table, scratch_prs
                )
            )
    return tuple(all_limits)


# ----------------------------------------------------------------------
# 4. Deterministic Markdown Rule Specification Generator
# ----------------------------------------------------------------------


def _resolve_layout_label(lim: FieldLimit, registry: Mapping[str, TemplateSpec]) -> str:
    """Resolve display label for a FieldLimit's template and layout mode."""
    if lim.template_id == "CORE-COMMON":
        return "全スライド共通"
    if lim.layout_mode == "single":
        return "単体全幅 (100%)"
    spec = registry[lim.template_id]
    return spec.secondary_mode_label or "左右分割 (50%)"


def _format_catalog_table_rows(registry: Mapping[str, TemplateSpec]) -> list[str]:
    """Format deterministic Markdown table rows summarizing all registered templates."""
    rows: list[str] = []
    for tid in sorted(registry, key=natural_sort_key):
        spec = registry[tid]
        rows.append(
            f"| `{tid}` | {spec.description} | {'対応' if spec.supports_split else '不可'} | {spec.summary_ja} |"
        )
    return rows


def _sync_markdown_catalog(markdown_text: str, registry: Mapping[str, TemplateSpec]) -> str:
    """Replace marker-delimited catalog region in markdown_text with synchronized table."""
    start_idx = markdown_text.find(_CATALOG_START_MARKER)
    end_idx = markdown_text.find(_CATALOG_END_MARKER)
    if start_idx == -1 or end_idx < start_idx:
        raise ValueError(
            f"Markdown catalog markers '{_CATALOG_START_MARKER}' .. '{_CATALOG_END_MARKER}' not found."
        )
    catalog_block = "\n".join(
        [
            _CATALOG_START_MARKER,
            f"登録テンプレート数: **{len(registry)}種**（`src/slide_engine/render_core_*.py` から自動同期）\n",
            "| ID | テンプレート名 | 左右分割 | 用途・構造制約 |",
            "| :--- | :--- | :---: | :--- |",
            *_format_catalog_table_rows(registry),
            _CATALOG_END_MARKER,
        ]
    )
    end_pos = end_idx + len(_CATALOG_END_MARKER)
    return f"{markdown_text[:start_idx]}{catalog_block}{markdown_text[end_pos:]}"


def _generate_rules_markdown(
    registry: Mapping[str, TemplateSpec], all_limits: Sequence[FieldLimit]
) -> str:
    """Generate deterministic, timestamp-independent AI_SLIDE_RULES.md content."""
    header_map = {lim.field_path: lim for lim in all_limits if lim.template_id == "CORE-COMMON"}
    t_lim = header_map["title"]
    s_lim = header_map["subtitle"]
    l_lim = header_map["lead_text"]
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
    rows = [
        f"| `{lim.template_id}` | `{lim.field_path}` | {_resolve_layout_label(lim, registry)} | "
        f"**{lim.rec_chars}** 字 | {lim.max_chars} 字 | {lim.font_pt:.1f} pt | "
        f"{'見出し' if lim.is_heading else '本文/セル'} | {lim.notes} |"
        for lim in all_limits
    ]
    return "\n".join([*lines, *rows, ""])


# ----------------------------------------------------------------------
# 5. Unified Sample & Visual Audit Deck Builders
# ----------------------------------------------------------------------


def _generate_exact_sample_text(target_len: int, *, ascii_only: bool) -> str:
    """Generate Japanese or ASCII dummy text of exactly target_len characters."""
    seed = _SAMPLE_ASCII_SEED if ascii_only else _SAMPLE_JAPANESE_SEED
    return (seed * ((target_len // len(seed)) + 1))[:target_len]


def _build_deck_from_resolver(
    registry: Mapping[str, TemplateSpec],
    payload_fn: Callable[[str, TemplateSpec, LayoutMode], Any],
    single_suffix: str,
) -> PresentationDeck:
    """Construct complete single, dense, and paired split verification slides from payload_fn."""
    ordered_tids = sorted(registry, key=natural_sort_key)
    slides: list[SlideDefinition] = []
    for tid in ordered_tids:
        spec = registry[tid]
        modes: list[tuple[LayoutMode, str | None, str]] = [
            ("single", single_suffix, spec.summary_ja)
        ]
        if spec.secondary_variant == "dense":
            lbl = spec.secondary_mode_label
            modes.append(("secondary", lbl, f"{spec.description} ({lbl}) の視覚的境界検証。"))
        has_hdr = spec.renders_header
        for mode, label, lead in modes:
            slides.append(
                SlideDefinition(
                    template_id=tid,
                    title=f"{spec.description} — {label}" if has_hdr else None,
                    subtitle=spec.description.upper() if has_hdr else None,
                    lead_text=lead if has_hdr else None,
                    payload=payload_fn(tid, spec, mode),
                )
            )

    split_tids = [tid for tid in ordered_tids if registry[tid].secondary_variant == "split"]
    for pair in batched(split_tids, _SPLIT_PAIR_SIZE):
        left_tid, right_tid = pair if len(pair) == _SPLIT_PAIR_SIZE else (pair[0], split_tids[0])
        left_spec = registry[left_tid]
        right_spec = registry[right_tid]
        slides.append(
            SlideDefinition(
                template_id=left_tid,
                title=f"左右分割: {left_spec.description} × {right_spec.description}",
                subtitle="SPLIT LAYOUT",
                lead_text=f"左ペインに {left_tid}（{left_spec.description}）、右ペインに {right_tid}（{right_spec.description}）を並列配置。",
                payload=payload_fn(left_tid, left_spec, "secondary"),
                right_template_id=right_tid,
                right_payload=payload_fn(right_tid, right_spec, "secondary"),
            )
        )
    return PresentationDeck(theme_name="corporate_blue", slides=slides)


def build_visual_audit_deck() -> PresentationDeck:
    """Construct full visual audit presentation deck containing all verification slides."""
    limits_map = {(r.template_id, r.layout_mode, r.field_path): r for r in collect_all_rules()}

    def _audit_payload(tid: str, spec: TemplateSpec, mode: LayoutMode) -> Any:
        raw_sample = (
            spec.effective_secondary_payload if mode == "secondary" else spec.sample_payload
        )

        def _fill(cpath: str, _val: str) -> str:
            lim = limits_map[(tid, mode, cpath)]
            return _generate_exact_sample_text(lim.rec_chars, ascii_only=lim.ascii_only)

        return transform_payload_strings(
            raw_sample,
            extract_field_metadata(spec.payload_type),
            _fill,
        )

    return _build_deck_from_resolver(get_template_registry(), _audit_payload, "単体境界検証")


def _build_sample_deck(registry: Mapping[str, TemplateSpec]) -> PresentationDeck:
    """Construct deterministic E2E sample deck directly from registered TemplateSpec SSOTs."""
    return _build_deck_from_resolver(
        registry,
        lambda _tid, spec, mode: (
            spec.effective_secondary_payload if mode == "secondary" else spec.sample_payload
        ),
        "標準サンプル",
    )


# ----------------------------------------------------------------------
# 6. Artifact Synchronization, Drift Verification, and CLI Entry Point
# ----------------------------------------------------------------------


def _compute_expected_text_artifacts() -> dict[Path, str]:
    """Compute expected UTF-8 contents for all tracked derived files."""
    registry = get_template_registry()
    limits = collect_all_rules()
    raw_deck = _build_sample_deck(registry).model_dump(mode="json", exclude_none=True)
    expected: dict[Path, str] = {
        _REPO_ROOT / "artifacts" / "AI_SLIDE_RULES.md": _generate_rules_markdown(registry, limits),
        _REPO_ROOT / "examples" / "sample_deck.json": json.dumps(
            raw_deck, ensure_ascii=False, indent=2
        )
        + "\n",
    }
    readme_path = _REPO_ROOT / "README.md"
    if readme_path.is_file():
        expected[readme_path] = _sync_markdown_catalog(
            readme_path.read_text(encoding="utf-8"), registry
        )
    return expected


def _check_artifacts_sync() -> list[str]:
    """Return relative POSIX paths of tracked derived files that are missing or out of sync."""
    return [
        file_path.relative_to(_REPO_ROOT).as_posix()
        for file_path, expected_text in _compute_expected_text_artifacts().items()
        if not file_path.is_file() or file_path.read_text(encoding="utf-8") != expected_text
    ]


def _sync_all_artifacts(*, write_pptx: bool) -> dict[str, Path]:
    """Synchronize all build-time rules, sample JSON, README catalog, and optional visual PPTX."""
    written: dict[str, Path] = {}
    for file_path, content in _compute_expected_text_artifacts().items():
        file_path.parent.mkdir(parents=True, exist_ok=True)
        file_path.write_text(content, encoding="utf-8", newline="\n")
        written[file_path.relative_to(_REPO_ROOT).as_posix()] = file_path
        print(f"[OK] Synchronized: {file_path.resolve()}")

    if write_pptx:
        prs, summary = generate_presentation(build_visual_audit_deck())
        deck_path = _REPO_ROOT / "artifacts" / "visual_check_deck.pptx"
        deck_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(deck_path))
        written["artifacts/visual_check_deck.pptx"] = deck_path
        print(
            f"[OK] Generated visual check deck: {deck_path.resolve()} "
            f"({summary['rendered_slides']} slides, {summary['duration_ms']}ms)"
        )
    return written


def main(argv: Sequence[str] | None = None) -> int:
    """Execute devtools CLI: synchronize or check rules, sample deck, and README catalog."""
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
    args = parser.parse_args(argv)

    if args.check:
        if drifted := _check_artifacts_sync():
            msg = "Out-of-sync derived files detected (run 'python -m slide_engine.devtools'): "
            sys.stderr.write(f"{msg}{', '.join(drifted)}\n")
            return 1
        print("[OK] All derived files are synchronized (zero drift).")
        return 0
    print(">>> Slide Engine Devtools: Running reverse calculations and synchronizing artifacts...")
    _sync_all_artifacts(write_pptx=not args.no_pptx)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

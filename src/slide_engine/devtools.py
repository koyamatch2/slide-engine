"""Development tool for reverse-calculating field rules and synchronizing derived artifacts."""

from __future__ import annotations

import io
import json
import re
import sys
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import asdict, dataclass
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import Any, Final, Literal, get_args

from pydantic import BaseModel, ValidationError

from slide_engine.audit import (
    BODY_SAFETY,
    HEADING_SAFETY,
    WIDE_EAW_CLASSES,
    ZERO_WIDTH_CATEGORIES,
    DeckAuditResult,
    FieldCapacity,
    FieldLimit,
    LayoutMode,
    audit_deck,
    calculate_template_limits,
    exceeds_limit,
    extract_field_metadata,
    measure_text,
    modes_for_spec,
    observe_header_limits,
    slide_pane_modes,
    text_width_em,
    walk_payload_strings,
)
from slide_engine.controller import (
    SPLIT_RATIO_WEIGHTS,
    CliUsageError,
    PresentationDeck,
    SlideDefinition,
    StrictArgumentParser,
    discover_core_files,
    format_deck_load_error,
    format_engine_error,
    generate_presentation,
    get_template_registry,
    load_deck_bounded,
    natural_sort_key,
)
from slide_engine.core_base import (
    BoundingBox,
    SlideMaster,
    create_presentation,
)
from slide_engine.core_charts import (
    CHART_BASELINE_COLOR,
    ComboDataLabelMode,
    DataLabelMode,
    DecimalPlaces,
)
from slide_engine.models import (
    MAX_NOTES_LEN,
    MAX_TEXT_LEN,
    BasePayload,
    TemplateSpec,
)

__all__ = [
    "TemplateSamples",
    "collect_all_rules",
    "load_template_samples",
    "main",
]

_SPEC_SUMMARY_START: Final[str] = "<!-- BEGIN_SPEC_SUMMARY -->"
_SPEC_SUMMARY_END: Final[str] = "<!-- END_SPEC_SUMMARY -->"
_CATALOG_START: Final[str] = "<!-- BEGIN_TEMPLATE_CATALOG -->"
_CATALOG_END: Final[str] = "<!-- END_TEMPLATE_CATALOG -->"
_SEED_ROTATE_STEP: Final[int] = 11
_FIELD_INDEX_RE: Final[re.Pattern[str]] = re.compile(r"\[\d+\]")

_JA_SEED: Final[str] = (
    "DX2026統合データ基盤刷新と段階的移行計画の策定により、KPI+15%の業務効率化と"
    "全社横断的なデータガバナンス体制を確立する。クラウドネイティブ構成の導入で運用負荷を圧縮し、"
    "ミッションクリティカルな要件にも耐えうる高可用性と堅牢なセキュリティ統制を両立させる。"
)
_ASCII_SEED: Final[str] = "1234567890+-%.,ABCDEFGHJK"


def _resolve_repo_root() -> Path:
    for base in (Path(__file__).resolve().parent.parent.parent, Path.cwd().resolve()):
        for candidate in (base, *base.parents):
            if (candidate / "pyproject.toml").is_file():
                return candidate
    raise FileNotFoundError("Repository root containing 'pyproject.toml' not found.")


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
        base_limits = _calculate_field_limits(tid, base_payload, mode, prs=prs)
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
            cand_limits = calculate_template_limits(
                tid, variant, mode, require_all_fields=False, prs=prs
            )
            _assert_envelope_covers(base_by_path, cand_limits, f"{tid} ({mode}) variant[{v_idx}]")
        for exp_path, cand in _iter_expanded_payloads(base_payload, mode):
            cand_limits = calculate_template_limits(
                tid, cand, mode, require_all_fields=False, prs=prs
            )
            _assert_envelope_covers(
                base_by_path, cand_limits, f"{tid} ({mode}) expanded '{exp_path}'"
            )


def _assert_sample_deck_clean_lint(tid: str, deck: PresentationDeck) -> None:
    """Fail fast if any pane belonging to tid in a sample deck violates Tier 2 lint rules."""
    for s_idx, s in enumerate(deck.slides, start=1):
        l_mode, r_mode = slide_pane_modes(s)
        if s.template_id == tid and (issues := s.payload.lint_payload(is_split=l_mode != "single")):
            raise ValueError(f"Sample '{tid}' slide[{s_idx}] left lint failure: {issues[0]}")
        if (
            s.right_template_id == tid
            and s.right_payload is not None
            and r_mode is not None
            and (issues := s.right_payload.lint_payload(is_split=r_mode != "single"))
        ):
            raise ValueError(f"Sample '{tid}' slide[{s_idx}] right lint failure: {issues[0]}")


def _extract_template_samples(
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
    _assert_sample_deck_clean_lint(tid, deck)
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
            tid: _extract_template_samples(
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


def _calculate_field_limits(
    template_id: str,
    raw_payload: BasePayload | Mapping[str, Any],
    layout_mode: LayoutMode = "single",
    *,
    with_takeaway: bool = False,
    prs: Any = None,
) -> tuple[FieldLimit, ...]:
    """Reverse-calculate field limits and enforce sample length ceilings."""
    resolved_spec = get_template_registry()[template_id]
    base_obj = (
        raw_payload
        if isinstance(raw_payload, resolved_spec.payload_type)
        else resolved_spec.payload_type.model_validate(raw_payload)
    )
    if issues := base_obj.lint_payload(is_split=layout_mode != "single"):
        raise ValueError(f"Sample '{template_id}' ({layout_mode}) lint failure: {issues[0]}")
    limits = calculate_template_limits(
        template_id,
        base_obj,
        layout_mode,
        with_takeaway=with_takeaway,
        prs=prs,
    )
    metas = extract_field_metadata(resolved_spec.payload_type)
    lim_by_path = {lim.field_path: lim for lim in limits}

    def _check_len(p: str, _ip: str, v: str) -> str:
        lim = lim_by_path[p]
        used = measure_text(v, lim.unit)
        if exceeds_limit(used, lim.rec_chars):
            raise ValueError(
                f"Sample '{template_id}' ({layout_mode}) '{p}' exceeds limit: {used:.1f} > {lim.rec_chars}."
            )
        return v

    walk_payload_strings(base_obj, metas, _check_len)
    return limits


@cache
def collect_all_rules() -> tuple[FieldLimit, ...]:
    """Run reverse calculations and return limits ordered by CORE-COMMON, ID, mode, and path."""
    registry = get_template_registry()
    samples = load_template_samples()
    prs = create_presentation()
    all_limits = list(observe_header_limits(prs).values())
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


def _escape_md_cell(text: str) -> str:
    return text.replace("|", "\\|").replace("\r\n", " ").replace("\n", " ").replace("\r", " ")


def _catalog_rows(registry: Mapping[str, TemplateSpec]) -> list[str]:
    return [
        f"| `{tid}` | {_escape_md_cell(registry[tid].description)} | "
        f"{'対応 (40%可)' if registry[tid].supports_narrow_pane else ('対応' if registry[tid].supports_split else '不可')} | "
        f"{'対応' if registry[tid].supports_takeaway else '不可'} | "
        f"{_escape_md_cell(registry[tid].summary_ja)} |"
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
        f"フッター・ページ番号 `{f_lim.font_pt:g}pt`／発表者ノート `notes`（任意・最大{MAX_NOTES_LEN:,}字・複数段落可）、"
        f"フォント階層 `{hierarchy}pt`（表紙タイトル `{SlideMaster.FONT_PT_COVER_TITLE:g}pt`・"
        f"表紙サブ `{SlideMaster.FONT_PT_COVER_SUB:g}pt`・"
        f"KPI数値/中扉タイトル `{SlideMaster.FONT_PT_COVER_TITLE:g}pt`/`{SlideMaster.FONT_PT_KPI_SPLIT:g}pt`）、"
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
    section_tids = [f"`{t}`" for t in ordered if registry[t].layout_type == "section"]
    section_note = f"（{', '.join(section_tids)}）" if section_tids else ""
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
    split_ratio_spec = "／".join(
        f"`{ratio}`（既定）" if i == 0 else f"`{ratio}`"
        for i, ratio in enumerate(SPLIT_RATIO_WEIGHTS)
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
        f"   - **`notes`（発表者ノート / 任意・全テンプレート対応・最大 {MAX_NOTES_LEN:,} 字・改行可）:** スライド面には描画されず PowerPoint の発表者ノート領域へ出力される。スライド面は上限文字数の 7〜8 割で結論を鋭く言い切り、口頭スクリプト・算定前提・補足数値は `notes` に全量格納せよ（改行で段落分割、「見出し：本文」形式で冒頭太字強調）。",
        f"   - **`split_ratio`（左右分割比率・左右分割時のみ任意）:** 単体スライドでは指定禁止（省略必須）。左右分割時（`right_template_id`・`right_payload` 併用時）のみ {split_ratio_spec} を指定可（40% 狭幅ペインは狭幅対応テンプレートのみ）。",
        f"   - **デッキ章構造（Deck Grammar：`cover` → `section` → `body`）:** 長尺提案書では表紙（`layout_type='cover'`）の後に全体目次・章扉{section_note}（`layout_type='section'`）で章の骨格を与え、各章の本編スライド群（`layout_type='body'`）を配置せよ。",
        "2. **上限文字数（厳守）とホワイトスペース確保:**",
        (
            f"   各フィールドには見出し安全率{HEADING_SAFETY:.0%}、"
            f"本文/セル安全率{BODY_SAFETY:.0%}を適用した枠溢れ防止の厳守上限文字数が定義されている。"
            f"上限値（`rec_chars`）は全角換算（`em`：全角・`→※①` 等 = 1.0、半角英数記号 = {SlideMaster.FONT_WIDTH_RATIO_SECONDARY:g}、ASCII 専用項目は半角文字数 `char`）で計測される。"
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
        "   全社標準デザインに基づき、フォントサイズは全カード・全スライドで完全に固定されている。文字数に応じてフォントが縮小することはないため、文字数の調整によって美観を担保せよ。また、スライド面上のすべての文字列フィールドは単一行として扱われ、埋め込み改行コード（`\\n`）はエンジンにより自動除去（正規化）されるため、スライド面テキスト内に改行を含めず箇条書きや段落分割には配列要素を使用せよ（複数段落を保持できるのは `notes` のみ）。",
        "5. **文字数超過時のフェイルセーフ運用:**",
        f"   スライド面テキストは {MAX_TEXT_LEN:,}文字以内の超過であればエンジン側でエラー停止せず素通し出力されるが、テキスト枠の溢れを防ぐため原則として上限文字数以内を維持すること（なお発表者ノート `notes` はスライド面監査の対象外だが、最大 {MAX_NOTES_LEN:,} 文字を超過すると検証エラーとなる）。",
        "6. **チャート・定量データの共通規律:**",
        *(f"   - {rule}" for rule in _CHART_PROMPT_RULES),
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
            f"{'見出し' if lim.is_heading else '本文/セル'} | {_escape_md_cell(lim.notes)} |"
            for lim in all_limits
        ],
        "",
    ]
    return "\n".join(lines)


def _build_sample_deck(
    registry: Mapping[str, TemplateSpec], samples: Mapping[str, TemplateSamples]
) -> PresentationDeck:
    ordered = sorted(registry, key=natural_sort_key)
    return PresentationDeck(slides=tuple(s for tid in ordered for s in samples[tid].deck.slides))


def _validate_deck_limits(
    deck: PresentationDeck,
    registry: Mapping[str, TemplateSpec],
    hdr: Mapping[str, FieldLimit],
    limits_map: Mapping[tuple[str, LayoutMode, str], FieldLimit],
) -> None:
    for idx, slide in enumerate(deck.slides, start=1):
        ctx = f"Sample slide[{idx}]"
        for fld, lim in hdr.items():
            if isinstance(val := getattr(slide, fld), str) and exceeds_limit(
                used := measure_text(val, lim.unit), lim.rec_chars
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
            if issues := payload.lint_payload(is_split=mode != "single"):
                raise ValueError(f"{ctx} ({tid}:{mode}) lint failure: {issues[0]}")
            metas = extract_field_metadata(registry[tid].payload_type)

            def _check(
                p: str, _ip: str, v: str, t: str = tid, m: LayoutMode = mode, c: str = ctx
            ) -> str:
                lim = limits_map[(t, m, p)]
                if exceeds_limit(used := measure_text(v, lim.unit), lim.rec_chars):
                    raise ValueError(
                        f"{c} ({t}:{m}) '{p}' exceeds limit: {used:.1f} > {lim.rec_chars}."
                    )
                return v

            walk_payload_strings(payload, metas, _check)


def _pad_em_width(prefix: str, rec_chars: int, *, occurrence: int = 0) -> str:
    offset = (occurrence * _SEED_ROTATE_STEP) % len(_JA_SEED)
    rotated = f"{_JA_SEED[offset:]}{_JA_SEED[:offset]}"
    chars: list[str] = []
    used = 0.0
    for ch in prefix:
        ch_w = text_width_em(ch)
        if exceeds_limit(used + ch_w, rec_chars):
            return "".join(chars)
        chars.append(ch)
        used += ch_w
    idx = 0
    while True:
        ch = rotated[idx % len(rotated)]
        ch_w = text_width_em(ch)
        if exceeds_limit(used + ch_w, rec_chars):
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
    metas = extract_field_metadata(spec.payload_type)
    occ = 0
    stamped = False

    def _fill(cpath: str, _ip: str, _val: str) -> str:
        nonlocal occ, stamped
        current_occ = occ
        occ += 1
        lim = limits_map[(tid, mode, cpath)]
        rec = lim.rec_chars
        if stamp_prefix and not stamped and lim.unit == "em" and rec > measure_text(stamp_prefix):
            stamped = True
            return _pad_em_width(stamp_prefix, rec, occurrence=current_occ)
        return _fill_to_limit(rec, ascii_only=lim.unit == "char", occurrence=current_occ)

    return walk_payload_strings(raw_payload, metas, _fill)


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
    return PresentationDeck(slides=tuple(audit_slides))


def _fmt_literals(tp: Any) -> str:
    return " / ".join(f"`{v}`" for v in get_args(tp.__value__))


_CHART_PROMPT_RULES: Final[tuple[str, ...]] = (
    "**異単位混載の禁止（単一軸チャート）:** 売上高（億円）と利益率（%）など単位・桁数が異なる系列を単一軸チャートへ混載することは軸スケールが破綻するため厳禁とする（2軸複合グラフで左右軸を分離するか、左右分割等で別チャートに分離せよ）。",
    "**系列名・カテゴリ名の重複禁止:** 同一チャート内の系列名（凡例）およびカテゴリ名は重複させず、すべて一意の名称を付与せよ。",
    (
        "**単位スケーリング・括弧禁止・小数桁の統一:** `0.004` のような微小値が生じる場合は `百万円`・`万円` 等へ単位を繰り下げて有効桁数を確保せよ。"
        "また `%`・`pt` 等の百分率単位は割合小数（例: `0.125`）ではなく百分率実数（例: `12.5`）で渡せ（100%積み上げ棒を除く）。"
        "なお単位指定（単一軸は `unit`、2軸複合は `unit` / `secondary_unit`）はエンジンが自動で `(単位: ...)` や `(左軸: ...)` / `(右軸: ...)` 形式で括弧囲みするため、値自体に `()` / `（）` を含めないこと（例: `%, 連結` や `ms・p95`）。"
        f"また、小数データを含むチャートでは固定小数桁数（単一軸は `decimal_places`、2軸複合は `line_decimal_places`、標準 {_fmt_literals(DecimalPlaces)}、テンプレート別制限は各テンプレート規律を参照）を明示指定し、データラベルの小数桁位置を揃えよ。"
    ),
    f"**データラベル表示モードの必須指定とテンプレート固有制約の遵守:** 単一軸チャートでは `data_label_mode`（{_fmt_literals(DataLabelMode)}）を、2軸複合グラフでは `data_label_mode`（{_fmt_literals(ComboDataLabelMode)}）を必須指定とする（なお `endpoints` は `highlight_series_index` 指定時は強調系列のみ、未指定時は全系列の起点・終点を表示する）。複数系列・分割時の表示可否や点数上限・構成比正規化等の固有制約は、各テンプレートの追加執筆規律に従うこと。",
    "**系列ハイライトと配色整合:** 単一軸チャートでの強調色（単一系列ハイライト `highlight_series_index`、`highlight_category_index` と排他）は 1 系列の推移・格差を主役にする場合のみ使用し、原則先頭系列（index 0）に配置せよ（2 系列以上に言及する場合はハイライトを指定せずグラデーション配色を用いよ。なお 2軸複合グラフでは折れ線系列に強調色が固定適用される）。",
    "**並列チャート配置時の凡例整合:** `50:50` 等の左右分割で 2 つのチャートを並列配置する際は、プロットエリアの上端高さを揃えるため、可能な限り凡例の有無（両方複数系列、または両方単一系列）を一致させよ。",
    "**横軸ラベルの短縮表記:** 縦棒・折れ線・構成比など横軸カテゴリを持つチャートでは、`FY26`・`Q4`・`12月` 等の短縮形で統一せよ。",
)

_WRITING_PRINCIPLES: Final[tuple[str, ...]] = (
    f"各フィールドの rec_chars 以内に収め、可読性と余白確保のため原則 7〜8 割程度を目安に要約する（rec_chars は全角換算: 半角英数記号は約 {SlideMaster.FONT_WIDTH_RATIO_SECONDARY:g} 字、`→※①` 等は全角扱い、ASCII 専用項目は半角文字数）。",
    "日本語スライドでは冗長な助詞・語尾を省き、端的な体言止めまたは短い名詞句で執筆する（1箇条書きは原則 45〜50 字以内）。",
    "箇条書き・比較本文・takeaway は原則「要点見出し：具体的事実・根拠」（全角コロン `：` 区切り）で冒頭太字強調を活用する（比率・時刻は半角 `:` を使用）。",
    f"スライド面の文字列フィールドは単一行扱い（埋め込み改行 `\\n` は自動除去）のため段落分割や箇条書きには配列要素を使用する。一方、`SlideDefinition.notes`（発表者ノート、任意・最大 {MAX_NOTES_LEN:,} 字）は複数段落（`\\n`）を保持するため、スライド面を短文化しつつ口頭スクリプト・前提条件・詳細数値を全量格納する。",
    "デッキは `layout_type` の章構造（`cover` 表紙 → `section` 全体目次・中扉 → `body` 本編）で組み立てる。ヘッダー非対応テンプレート（renders_header=false）では title/lead/footnote/takeaway の指定禁止（`notes` は全テンプレートで指定可）。`takeaway` は対応テンプレート限定（左右分割時は両ペインとも対応時のみ使用可）。単体スライドでは split_ratio の指定禁止。左右分割時は right_template_id と right_payload を必ずペア指定し、40% 狭幅ペインは supports_narrow_pane=true のテンプレートのみ配置する。",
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


def _schema_has_ref(node: Any, ref: str) -> bool:
    if isinstance(node, dict):
        return node.get("$ref") == ref or any(_schema_has_ref(v, ref) for v in node.values())
    if isinstance(node, list):
        return any(_schema_has_ref(v, ref) for v in node)
    return False


def _build_deck_schema(ordered_tids: Sequence[str]) -> dict[str, Any]:
    """Build self-contained outer PresentationDeck/SlideDefinition JSON Schema."""
    schema = PresentationDeck.model_json_schema()
    defs = schema.get("$defs")
    if not isinstance(defs, dict):
        raise RuntimeError("PresentationDeck JSON Schema missing '$defs' object.")
    slide_def = defs.get("SlideDefinition")
    slide_props = slide_def.get("properties") if isinstance(slide_def, dict) else None
    if not isinstance(slide_props, dict):
        raise RuntimeError("PresentationDeck JSON Schema missing 'SlideDefinition.properties'.")
    for def_name, prop_names in (
        ("TemplateId", ("template_id", "right_template_id")),
        ("BasePayload", ("payload", "right_payload")),
    ):
        ref = f"#/$defs/{def_name}"
        if def_name not in defs or not all(
            _schema_has_ref(slide_props.get(p), ref) for p in prop_names
        ):
            raise RuntimeError(f"PresentationDeck JSON Schema missing expected '{ref}' reference.")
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


def _guide_frame_geometry(box: BoundingBox) -> dict[str, int]:
    """Return canonical visual-guide frame coordinates (excluding caption) in EMUs."""
    frame_box, _ = box.split_vertical_bottom(
        SlideMaster.GUIDE_CAPTION_HEIGHT, SlideMaster.FOOTNOTE_GAP
    )
    return {
        "left": int(frame_box.left),
        "top": int(frame_box.top),
        "width": int(frame_box.width),
        "height": int(frame_box.height),
    }


def _build_design_tokens() -> dict[str, Any]:
    """Build universal SlideMaster, chart, and guide-frame design tokens for Layer 3 tools."""
    guide_frames: dict[str, dict[str, dict[str, int]]] = {}
    for variant, base_box in (
        ("standard", SlideMaster.CONTENT_BOX),
        ("with_takeaway", SlideMaster.TAKEAWAY_CONTENT_BOX),
    ):
        split_wide_left, _ = base_box.split_horizontal_weights(
            SPLIT_RATIO_WEIGHTS["60:40"], SlideMaster.SPLIT_GAP
        )
        _, split_wide_right = base_box.split_horizontal_weights(
            SPLIT_RATIO_WEIGHTS["40:60"], SlideMaster.SPLIT_GAP
        )
        split_half_left, split_half_right = base_box.split_horizontal_weights(
            SPLIT_RATIO_WEIGHTS["50:50"], SlideMaster.SPLIT_GAP
        )
        guide_frames[variant] = {
            "single": _guide_frame_geometry(base_box),
            "split_wide_left": _guide_frame_geometry(split_wide_left),
            "split_wide_right": _guide_frame_geometry(split_wide_right),
            "split_half_left": _guide_frame_geometry(split_half_left),
            "split_half_right": _guide_frame_geometry(split_half_right),
        }
    return {
        "fonts": {
            "ea": SlideMaster.FONT_FAMILY_PRIMARY,
            "latin": SlideMaster.FONT_FAMILY_SECONDARY,
            "caption_pt": SlideMaster.FONT_PT_CAPTION,
            "label_pt": SlideMaster.FONT_PT_LABEL,
        },
        "colors": {key: str(color).upper() for key, color in SlideMaster.COLORS.items()},
        "chart": {
            "baseline_color": str(CHART_BASELINE_COLOR).upper(),
            "baseline_width_pt": SlideMaster.BORDER_WIDTH_THIN_PT,
            "gridline_width_pt": SlideMaster.BORDER_WIDTH_HAIRLINE_PT,
        },
        "guide_frames_emu": guide_frames,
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
            "full_width_eaw": sorted(WIDE_EAW_CLASSES),
            "zero_width_categories": sorted(ZERO_WIDTH_CATEGORIES),
            "normalization": "NFC",
            "ascii_only_unit": "char",
        },
        "safety_factors": {"heading": HEADING_SAFETY, "body": BODY_SAFETY},
        "max_text_len": MAX_TEXT_LEN,
        "max_notes_len": MAX_NOTES_LEN,
        "split_ratios": list(SPLIT_RATIO_WEIGHTS),
        "design_tokens": _build_design_tokens(),
        "writing_principles": list(_WRITING_PRINCIPLES),
        "chart_prompt_rules": list(_CHART_PROMPT_RULES),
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
                "uses_chart_rules": registry[tid].uses_chart_rules,
                "layout_modes": list(modes_for_spec(registry[tid])),
            }
            for tid in ordered
        ],
        "templates": {
            tid: {
                "uses_chart_rules": registry[tid].uses_chart_rules,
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
        result = audit_deck(deck)
    except Exception as exc:
        code, payload = format_engine_error(exc)
        _emit_audit_json(payload)
        return code

    reported = (
        [f for f in result.fields if f.status == "over"] if over_only else list(result.fields)
    )
    _emit_audit_json(
        {
            "event": "deck_audit_report",
            "status": result.status,
            "total_slides": len(deck.slides),
            "over_budget_count": result.over_budget_count,
            "lint_issue_count": result.lint_issue_count,
            "fields": [asdict(f) for f in reported],
            "lint_issues": [asdict(issue) for issue in result.lint_issues],
        }
    )
    return 0 if result.is_ok else 1


def _fill_leaf_for_capacity(cap: FieldCapacity, *, occ: int, overflow: bool) -> str:
    base = _fill_to_limit(cap.rec_chars, ascii_only=cap.unit == "char", occurrence=occ)
    if not overflow:
        return base
    return f"{base}{'A' if cap.unit == 'char' else 'あ'}"


def _fill_deck_to_observed(
    deck: PresentationDeck, observed: DeckAuditResult, *, overflow: bool
) -> PresentationDeck:
    """Fill every observed text leaf to exact rec_chars or rec_chars + 1 minimal unit."""
    registry = get_template_registry()
    cap_map = {(f.slide_index, f.pane, f.field_path): f for f in observed.fields}
    occ = 0

    def _next_fill(cap: FieldCapacity) -> str:
        nonlocal occ
        cur = occ
        occ += 1
        return _fill_leaf_for_capacity(cap, occ=cur, overflow=overflow)

    def _fill_pane(
        slide_idx: int, pane: Literal["left", "right"], tid: str, payload: BasePayload
    ) -> Any:
        metas = extract_field_metadata(registry[tid].payload_type)

        def _replace(_s_path: str, i_path: str, val: str) -> str:
            cap = cap_map.get((slide_idx, pane, i_path))
            return _next_fill(cap) if cap is not None else val

        return walk_payload_strings(payload, metas, _replace)

    slides: list[SlideDefinition] = []
    for idx, s in enumerate(deck.slides):
        updates: dict[str, Any] = {
            "payload": _fill_pane(idx, "left", s.template_id, s.payload),
        }
        if s.right_template_id is not None and s.right_payload is not None:
            updates["right_payload"] = _fill_pane(
                idx, "right", s.right_template_id, s.right_payload
            )
        for fld in ("title", "lead", "footnote", "takeaway"):
            if (cap := cap_map.get((idx, "frame", fld))) is not None:
                updates[fld] = _next_fill(cap)
        slides.append(s.model_copy(update=updates))
    return PresentationDeck(slides=tuple(slides))


def _verify_audit_fixed_point(
    sample_deck: PresentationDeck,
    visual_deck: PresentationDeck,
    all_limits: Sequence[FieldLimit],
) -> None:
    """Enforce audit self-consistency: sample cleanliness, monotonicity, zero-FP, and zero-FN."""
    static_floor = {(r.template_id, r.layout_mode, r.field_path): r.rec_chars for r in all_limits}
    sample_audit = audit_deck(sample_deck)
    if not sample_audit.is_ok:
        raise ValueError(
            f"Canonical sample deck failed audit: over={sample_audit.over_budget_count}, "
            f"lint={sample_audit.lint_issue_count}."
        )
    for fc in sample_audit.fields:
        base_path = _FIELD_INDEX_RE.sub("", fc.field_path)
        floor = static_floor[(fc.template_id, fc.layout_mode, base_path)]
        if fc.rec_chars < floor:
            raise ValueError(
                f"Actual capacity below static floor for {fc.template_id} ({fc.layout_mode}) "
                f"'{fc.field_path}': {fc.rec_chars} < {floor}."
            )
    if not audit_deck(visual_deck).is_ok:
        raise ValueError("Visual check deck failed audit (false positive or lint issue).")
    exact_audit = audit_deck(_fill_deck_to_observed(sample_deck, sample_audit, overflow=False))
    if len(exact_audit.fields) != len(sample_audit.fields) or exact_audit.over_budget_count != 0:
        raise ValueError(
            f"Exact-fill fixed-point failed: over={exact_audit.over_budget_count}, "
            f"fields={len(exact_audit.fields)}/{len(sample_audit.fields)}."
        )
    over_audit = audit_deck(_fill_deck_to_observed(sample_deck, sample_audit, overflow=True))
    missed = [
        f for f in over_audit.fields if f.status != "over" or f.headroom >= 0 or f.fill_ratio <= 1.0
    ]
    if len(over_audit.fields) != len(sample_audit.fields) or missed:
        raise ValueError(
            f"Overflow +1 perturbation missed {len(missed)} field(s): "
            f"{[(f.template_id, f.field_path) for f in missed[:3]]}."
        )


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
        visual_deck = _build_visual_audit_deck()
        sample_deck = _build_sample_deck(get_template_registry(), load_template_samples())
        _verify_audit_fixed_point(sample_deck, visual_deck, collect_all_rules())
        prs, _ = generate_presentation(visual_deck)
        prs.save(io.BytesIO())
        print("[OK] All derived files are synchronized (zero drift & audit fixed-point verified).")
        return 0

    print(">>> Slide Engine Devtools: Running reverse calculations and synchronizing artifacts...")
    visual_deck = _build_visual_audit_deck()
    sample_deck = _build_sample_deck(get_template_registry(), load_template_samples())
    _verify_audit_fixed_point(sample_deck, visual_deck, collect_all_rules())
    for file_path, content in expected.items():
        if content is None:
            raise FileNotFoundError(f"Required tracked file missing: {file_path}")
        file_path.parent.mkdir(parents=True, exist_ok=True)
        file_path.write_text(content, encoding="utf-8", newline="\n")
        print(f"[OK] Synchronized: {file_path.resolve()}")
    prs, summary = generate_presentation(visual_deck)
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

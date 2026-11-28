"""Renderer for Waterfall Chart slide (CORE-80)."""

from __future__ import annotations

import math
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import dataclass
from decimal import Decimal
from enum import StrEnum
from types import MappingProxyType
from typing import TYPE_CHECKING, Final, Self

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, model_validator

from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
)
from slide_engine.models import (
    BasePayload,
    FiniteFloat,
    ImmutableSeq,
    SafeText,
    StrictModel,
    TemplateSpec,
)

if TYPE_CHECKING:
    from pptx.slide import Slide


_TOTAL_TOL: Final[float] = 1e-6
_MAX_DECIMALS: Final[int] = 2
MAX_STEPS: Final[int] = 8
MAX_SPLIT_STEPS: Final[int] = 6


class WaterfallStep(StrictModel):
    """Single step in a Waterfall Chart."""

    label: SafeText = Field(description="ステップ名・項目ラベル")
    value: FiniteFloat = Field(description="増減数値または合計値")
    is_total: bool = Field(
        default=False, description="合計バーフラグ（Trueの場合はゼロ起点の合計バー）"
    )


@dataclass(frozen=True, slots=True)
class _StepSpan:
    """Logical value span for a single waterfall step."""

    index: int
    step: WaterfallStep
    prev_total: float
    start_val: float
    end_val: float


def _iter_step_spans(steps: Sequence[WaterfallStep]) -> Iterator[_StepSpan]:
    """Yield resolved value spans along a waterfall step sequence."""
    current = 0.0
    for idx, step in enumerate(steps):
        prev = current
        start = 0.0 if step.is_total else current
        end = step.value if step.is_total else current + step.value
        current = end
        yield _StepSpan(idx, step, prev, start, end)


class Core80Payload(BasePayload):
    """Payload for Waterfall Chart slide (CORE-80)."""

    unit: SafeText | None = Field(default=None, description="チャート共通単位表記")
    steps: ImmutableSeq[WaterfallStep] = Field(
        min_length=2,
        max_length=MAX_STEPS,
        description="ウォーターフォールステップリスト (単体2〜8ステップ・分割時2〜6ステップ)",
    )
    invert_polarity: bool = Field(
        default=False,
        description="増減の極性色を反転する (True: コスト削減ブリッジ向けに増加=赤/減少=青緑)",
    )

    def validate_split_payload(self) -> None:
        """Restrict waterfall step count in split panes to preserve bar and value readability."""
        if len(self.steps) > MAX_SPLIT_STEPS:
            raise ValueError(
                f"Split-pane waterfall allows at most {MAX_SPLIT_STEPS} steps, "
                f"got {len(self.steps)}."
            )

    @model_validator(mode="after")
    def validate_waterfall_totals(self) -> Self:
        """Ensure non-initial total steps match the cumulative sum of preceding steps."""
        for span in _iter_step_spans(self.steps):
            if (
                span.index > 0
                and span.step.is_total
                and not math.isclose(span.step.value, span.prev_total, abs_tol=_TOTAL_TOL)
            ):
                raise ValueError(
                    f"Total step '{span.step.label}' ({span.step.value:g}) "
                    f"!= cumulative sum ({span.prev_total:g})."
                )
        return self


SPEC = TemplateSpec(
    payload_type=Core80Payload,
    supports_takeaway=True,
    description="Waterfall Chart",
    summary_ja="累積・増減ステップチャート (単体2〜8段階・分割時2〜6段階、幾何トポロジー完全接続・コスト削減向け極性反転・左右分割対応)",
    sample_payload={
        "unit": "百万円",
        "steps": [
            {"label": "期首営業利益", "value": 1200.0, "is_total": True},
            {"label": "一時構造改革", "value": -1800.0, "is_total": False},
            {"label": "原材料高騰", "value": -450.0, "is_total": False},
            {"label": "既存事業伸長", "value": 1400.0, "is_total": False},
            {"label": "新規クラウド", "value": 950.0, "is_total": False},
            {"label": "為替変動影響", "value": -250.0, "is_total": False},
            {"label": "業務効率化", "value": 400.0, "is_total": False},
            {"label": "当期着地予測", "value": 1450.0, "is_total": True},
        ],
    },
    secondary_sample_payload={
        "unit": "百万円",
        "invert_polarity": True,
        "steps": [
            {"label": "現行年間コスト", "value": 850.0, "is_total": True},
            {"label": "拠点統廃合", "value": -120.0, "is_total": False},
            {"label": "クラウド最適化", "value": -140.0, "is_total": False},
            {"label": "業務自動化", "value": -90.0, "is_total": False},
            {"label": "セキュリティ強化", "value": 50.0, "is_total": False},
            {"label": "改革後コスト", "value": 550.0, "is_total": True},
        ],
    },
    variant_payloads=(
        {
            "unit": "億円",
            "steps": [
                {"label": "期首利益", "value": 10.0, "is_total": True},
                {"label": "単価改善", "value": 2.35, "is_total": False},
                {"label": "為替影響", "value": 0.0, "is_total": False},
                {"label": "期末着地", "value": 12.35, "is_total": True},
            ],
        },
        {
            "unit": "億円",
            "steps": [
                {"label": "期首利益", "value": 100.0, "is_total": True},
                {"label": "大型減損", "value": -95.0, "is_total": False},
                {"label": "事業伸長", "value": 20.0, "is_total": False},
                {"label": "期末着地", "value": 25.0, "is_total": True},
            ],
        },
    ),
    prompt_rules=(
        "**数値単位の正規化と桁数抑制:** 各ステップの数値は適切な `unit`（`億円`・`百万円`・`千件`・`%` 等）で正規化し、表示ラベルが分割列で折り返し・溢れを起こさないよう原則整数部 4〜5 桁以内（最大 6 桁以内）のコンパクトな値に収めよ。",
    ),
    invalid_payloads=(
        {
            "unit": "億円",
            "steps": [
                {"label": "期首利益", "value": 10.0, "is_total": True},
                {"label": "単価改善", "value": 2.0, "is_total": False},
                {"label": "誤合計", "value": 15.0, "is_total": True},
            ],
        },
    ),
    invalid_split_payloads=(
        {
            "unit": "億円",
            "steps": [
                {"label": "期首利益", "value": 10.0, "is_total": True},
                {"label": "要因A", "value": 1.0, "is_total": False},
                {"label": "要因B", "value": 1.0, "is_total": False},
                {"label": "要因C", "value": 1.0, "is_total": False},
                {"label": "要因D", "value": 1.0, "is_total": False},
                {"label": "要因E", "value": 1.0, "is_total": False},
                {"label": "期末着地", "value": 15.0, "is_total": True},
            ],
        },
    ),
)

UNIT_W: Final[Length] = Inches(2.200)
MAX_GAP_X_RATIO: Final[float] = 0.03
SWATCH_SIZE: Final[Length] = Inches(0.110)
SWATCH_GAP_X: Final[Length] = Inches(0.050)
LEGEND_ITEM_GAP_X: Final[Length] = Inches(0.140)
LEGEND_SHORT_LABEL_W: Final[Length] = Inches(0.600)
LEGEND_DELTA_LABEL_W: Final[Length] = Inches(1.000)
LEGEND_INVERTED_LABEL_W: Final[Length] = Inches(1.500)

VAL_H: Final[Length] = Inches(0.350)
LABEL_H: Final[Length] = Inches(0.450)
MIN_BAR_H: Final[Length] = Inches(0.040)
MAX_BAR_W: Final[Length] = Inches(1.350)
CHART_GAP_Y: Final[Length] = Inches(0.080)
CONNECTOR_THICKNESS: Final[Length] = Inches(0.020)
_HALF_DIVISOR: Final[int] = 2


class _StepKind(StrEnum):
    """Visual polarity classification for waterfall steps."""

    TOTAL = "total"
    POSITIVE = "positive"
    NEGATIVE = "negative"
    NEUTRAL = "neutral"


STEP_BAR_COLORS: Final[Mapping[_StepKind, ColorKey]] = MappingProxyType(
    {
        _StepKind.TOTAL: "primary",
        _StepKind.POSITIVE: "status_positive",
        _StepKind.NEGATIVE: "status_negative",
        _StepKind.NEUTRAL: "text_muted",
    }
)
INVERTED_STEP_BAR_COLORS: Final[Mapping[_StepKind, ColorKey]] = MappingProxyType(
    {
        _StepKind.TOTAL: "primary",
        _StepKind.POSITIVE: "status_negative",
        _StepKind.NEGATIVE: "status_positive",
        _StepKind.NEUTRAL: "text_muted",
    }
)
_LEGEND_ITEMS: Final[Mapping[bool, tuple[tuple[ColorKey, str, Length], ...]]] = MappingProxyType(
    {
        False: (
            ("primary", "合計", LEGEND_SHORT_LABEL_W),
            ("status_positive", "増加 (+)", LEGEND_DELTA_LABEL_W),
            ("status_negative", "減少 (-)", LEGEND_DELTA_LABEL_W),
        ),
        True: (
            ("primary", "合計", LEGEND_SHORT_LABEL_W),
            ("status_positive", "減少 (- 好転)", LEGEND_INVERTED_LABEL_W),
            ("status_negative", "増加 (+ 悪化)", LEGEND_INVERTED_LABEL_W),
        ),
    }
)


@dataclass(frozen=True, slots=True)
class _NormalizedStep:
    """Pre-classified waterfall step with resolved value span and visual polarity."""

    label: str
    kind: _StepKind
    start_val: float
    end_val: float
    is_upward: bool
    bar_color: ColorKey
    value_text: str


def _classify_step_kind(step: WaterfallStep) -> _StepKind:
    """Classify a waterfall step into total, neutral zero, positive delta, or negative delta."""
    if step.is_total:
        return _StepKind.TOTAL
    if abs(step.value) <= _TOTAL_TOL:
        return _StepKind.NEUTRAL
    return _StepKind.POSITIVE if step.value > 0 else _StepKind.NEGATIVE


def _clamp(
    value: int | float | Length, *, min_val: int | float | Length, max_val: int | float | Length
) -> Length:
    return Length(min(max(int(value), int(min_val)), int(max_val)))


def _decimal_places(value: float) -> int:
    exp = Decimal(str(float(value))).normalize().as_tuple().exponent
    return max(0, -exp) if isinstance(exp, int) else 0


def _resolve_decimal_places(steps: Sequence[WaterfallStep]) -> int:
    """Resolve unified fractional decimal places (0-2) across all waterfall steps."""
    return min(
        _MAX_DECIMALS,
        max(
            _decimal_places(0.0 if abs(step.value) <= _TOTAL_TOL else step.value) for step in steps
        ),
    )


def _format_step_value(value: float, kind: _StepKind, decimals: int) -> str:
    """Format step value as comma-grouped fixed-decimal string."""
    clean_val = 0.0 if abs(value) <= _TOTAL_TOL else value
    num = f"{clean_val:,.{decimals}f}"
    return f"+{num}" if kind is _StepKind.POSITIVE else num


def _normalize_steps(
    steps: Sequence[WaterfallStep], *, invert_polarity: bool = False
) -> tuple[list[_NormalizedStep], float, float]:
    """Normalize steps into classified spans and compute min/max scaling bounds."""
    max_v = 0.0
    min_v = 0.0
    decimals = _resolve_decimal_places(steps)
    bar_colors = INVERTED_STEP_BAR_COLORS if invert_polarity else STEP_BAR_COLORS
    normalized: list[_NormalizedStep] = []
    for span in _iter_step_spans(steps):
        kind = _classify_step_kind(span.step)
        max_v = max(max_v, span.start_val, span.end_val)
        min_v = min(min_v, span.start_val, span.end_val)
        normalized.append(
            _NormalizedStep(
                label=span.step.label,
                kind=kind,
                start_val=span.start_val,
                end_val=span.end_val,
                is_upward=span.step.value >= 0,
                bar_color=bar_colors[kind],
                value_text=_format_step_value(span.step.value, kind, decimals),
            )
        )
    return normalized, max_v, min_v


def _value_to_y(
    val: float,
    max_v: float,
    scale: float,
    origin_y: Length,
    bounds: tuple[Length, Length],
) -> Length:
    """Project a logical step value onto clamped vertical chart coordinates."""
    lo, hi = bounds
    return _clamp(
        origin_y + int(round((max_v - val) * scale)),
        min_val=lo,
        max_val=hi,
    )


@dataclass(frozen=True, slots=True)
class _StepGeometry:
    """Resolved vertical coordinates for a waterfall bar and its right connector."""

    bar_top: Length
    bar_h: Length
    conn_y: Length


def _resolve_step_geometry(
    step: _NormalizedStep,
    scale: float,
    max_v: float,
    origin_y: Length,
    bounds: tuple[Length, Length],
) -> _StepGeometry:
    """Resolve bar and connector geometry from logical spans without cumulative pixel drift."""
    lo, hi = bounds
    start_y = _value_to_y(step.start_val, max_v, scale, origin_y, bounds)
    end_y = _value_to_y(step.end_val, max_v, scale, origin_y, bounds)
    if step.kind is _StepKind.NEUTRAL:
        bar_h = MIN_BAR_H
        anchor_top = int(start_y) - int(bar_h) // _HALF_DIVISOR
    else:
        bar_h = Length(max(int(MIN_BAR_H), abs(int(end_y - start_y))))
        anchor_top = int(start_y - bar_h) if step.is_upward else int(start_y)
    bar_top = _clamp(anchor_top, min_val=lo, max_val=hi - bar_h)
    conn_y = _clamp(end_y, min_val=lo, max_val=hi - CONNECTOR_THICKNESS)
    return _StepGeometry(bar_top, bar_h, conn_y)


def _render_unit_textbox(slide: Slide, row_box: BoundingBox, unit: str) -> None:
    """Render right-aligned unit annotation inside row_box."""
    ShapeBuilder.add_textbox(
        slide,
        row_box.align_right(UNIT_W),
        ParagraphSpec(
            f"(単位: {unit})",
            SlideMaster.FONT_PT_CAPTION,
            "text_muted",
            alignment=PP_ALIGN.RIGHT,
            max_lines=1,
        ),
    )


def _render_polarity_legend(slide: Slide, row_box: BoundingBox, *, invert_polarity: bool) -> None:
    """Render flush-left polarity legend items inside row_box."""
    x_cur = int(row_box.left)
    swatch_top = Length(
        int(row_box.top) + (int(row_box.height) - int(SWATCH_SIZE)) // _HALF_DIVISOR
    )
    for color_key, label_text, label_w in _LEGEND_ITEMS[invert_polarity]:
        swatch_box = BoundingBox(Length(x_cur), swatch_top, SWATCH_SIZE, SWATCH_SIZE)
        ShapeBuilder.add_rect(slide, swatch_box, color_key)
        lbl_left = Length(x_cur + int(SWATCH_SIZE) + int(SWATCH_GAP_X))
        lbl_box = BoundingBox(lbl_left, row_box.top, label_w, row_box.height)
        ShapeBuilder.add_textbox(
            slide,
            lbl_box,
            ParagraphSpec(
                label_text,
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                alignment=PP_ALIGN.LEFT,
                max_lines=1,
            ),
        )
        x_cur = int(lbl_box.right) + int(LEGEND_ITEM_GAP_X)


def _render_chart_header(
    slide: Slide,
    box: BoundingBox,
    unit: str | None,
    *,
    invert_polarity: bool,
) -> BoundingBox:
    """Render polarity legend and optional unit label (stacked vertically in split panes)."""
    is_split = box.width < SlideMaster.CONTENT_BOX.width
    if is_split and unit:
        unit_row, rest = box.split_vertical_top(
            SlideMaster.UNIT_HEADER_HEIGHT, SlideMaster.UNIT_HEADER_GAP
        )
        _render_unit_textbox(slide, unit_row, unit)
        legend_row, remaining = rest.split_vertical_top(
            SlideMaster.UNIT_HEADER_HEIGHT, SlideMaster.UNIT_HEADER_GAP
        )
    else:
        legend_row, remaining = box.split_vertical_top(
            SlideMaster.UNIT_HEADER_HEIGHT, SlideMaster.UNIT_HEADER_GAP
        )
        if unit:
            _render_unit_textbox(slide, legend_row, unit)
    _render_polarity_legend(slide, legend_row, invert_polarity=invert_polarity)
    return remaining


def _resolve_active_box(plot_box: BoundingBox, step_count: int, gap_x: Length) -> BoundingBox:
    """Cap bar width at MAX_BAR_W and horizontally center the active chart area."""
    max_total_w = int(MAX_BAR_W) * step_count + int(gap_x) * (step_count - 1)
    if max_total_w >= int(plot_box.width):
        return plot_box
    pad_x = (int(plot_box.width) - max_total_w) // _HALF_DIVISOR
    return BoundingBox(
        Length(int(plot_box.left) + pad_x),
        plot_box.top,
        Length(max_total_w),
        plot_box.height,
    )


def _subtract_intervals(
    span_start: int, span_end: int, exclusions: Sequence[tuple[int, int]]
) -> list[tuple[int, int]]:
    """Return sorted non-empty sub-intervals of [span_start, span_end] minus exclusions."""
    if not exclusions:
        return [(span_start, span_end)] if span_end > span_start else []
    merged: list[tuple[int, int]] = []
    for lo, hi in sorted(exclusions):
        clipped_lo = max(span_start, lo)
        clipped_hi = min(span_end, hi)
        if clipped_lo >= clipped_hi:
            continue
        if merged and clipped_lo <= merged[-1][1]:
            merged[-1] = (merged[-1][0], max(merged[-1][1], clipped_hi))
        else:
            merged.append((clipped_lo, clipped_hi))
    segments: list[tuple[int, int]] = []
    cursor = span_start
    for lo, hi in merged:
        if lo > cursor:
            segments.append((cursor, lo))
        cursor = max(cursor, hi)
    if cursor < span_end:
        segments.append((cursor, span_end))
    return segments


def _draw_zero_line(
    slide: Slide,
    active_box: BoundingBox,
    zero_y: Length,
    obstacles: Sequence[BoundingBox],
) -> None:
    """Draw continuous full-width zero reference line avoiding overlapping shapes."""
    rule_h = SlideMaster.RULE_THICKNESS
    band_top = int(zero_y)
    band_bottom = band_top + int(rule_h)
    exclusions = [
        (int(obs.left), int(obs.right))
        for obs in obstacles
        if int(obs.top) < band_bottom and int(obs.bottom) > band_top
    ]
    for seg_left, seg_right in _subtract_intervals(
        int(active_box.left), int(active_box.right), exclusions
    ):
        seg_box = BoundingBox(Length(seg_left), zero_y, Length(seg_right - seg_left), rule_h)
        ShapeBuilder.add_rect(slide, seg_box, "text_muted")


def render_core_80(slide: Slide, payload: Core80Payload, box: BoundingBox) -> None:
    """Render dynamic waterfall chart with polarity legend, unit header, and zero reference."""
    steps, max_v, min_v = _normalize_steps(payload.steps, invert_polarity=payload.invert_polarity)
    plot_box = _render_chart_header(
        slide, box, payload.unit, invert_polarity=payload.invert_polarity
    )

    reserve_bottom_val = min_v < 0.0 or any(not step.is_upward for step in steps)
    lbl_top = Length(plot_box.bottom - LABEL_H)
    chart_top = Length(plot_box.top + VAL_H)
    chart_bottom = Length(lbl_top - CHART_GAP_Y - SlideMaster.RULE_THICKNESS)
    plot_bottom = Length(chart_bottom - VAL_H) if reserve_bottom_val else chart_bottom
    usable_h = Length(plot_bottom - chart_top)

    val_range = max_v - min_v
    scale = float(usable_h / val_range) if val_range > 0.0 else 0.0
    origin_y = chart_top if val_range > 0.0 else Length(chart_top + int(usable_h / _HALF_DIVISOR))
    bounds = (chart_top, plot_bottom)
    zero_y = _clamp(
        _value_to_y(0.0, max_v, scale, origin_y, bounds),
        min_val=chart_top,
        max_val=plot_bottom,
    )

    gap_x = _clamp(SlideMaster.GRID_GAP, min_val=0, max_val=plot_box.width * MAX_GAP_X_RATIO)
    active_box = _resolve_active_box(plot_box, len(steps), gap_x)
    cols = active_box.sub_grid(1, len(steps), gap_x)
    obstacles: list[BoundingBox] = []

    for idx, (col, step) in enumerate(zip(cols, steps, strict=True)):
        geom = _resolve_step_geometry(step, scale, max_v, origin_y, bounds)
        bar_box = BoundingBox(col.left, geom.bar_top, col.width, geom.bar_h)
        ShapeBuilder.add_rect(slide, bar_box, step.bar_color)
        obstacles.append(bar_box)

        val_y = bar_box.bottom if not step.is_upward else Length(bar_box.top - VAL_H)
        val_box = BoundingBox(col.left, val_y, col.width, VAL_H)
        val_spec = ParagraphSpec(
            step.value_text,
            SlideMaster.FONT_PT_LABEL,
            step.bar_color,
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=1,
        )
        ShapeBuilder.add_textbox(slide, val_box, val_spec)
        obstacles.append(val_box)

        lbl_spec = ParagraphSpec(
            step.label,
            SlideMaster.FONT_PT_CAPTION,
            "text_dark",
            bold=False,
            alignment=PP_ALIGN.CENTER,
            max_lines=2,
        )
        ShapeBuilder.add_textbox(
            slide, BoundingBox(col.left, lbl_top, col.width, LABEL_H), lbl_spec
        )
        if idx < len(cols) - 1:
            conn_box = BoundingBox(col.right, geom.conn_y, gap_x, CONNECTOR_THICKNESS)
            ShapeBuilder.add_rect(slide, conn_box, "border")
            obstacles.append(conn_box)

    _draw_zero_line(slide, active_box, zero_y, obstacles)

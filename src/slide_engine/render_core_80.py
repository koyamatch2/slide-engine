"""Renderer for Waterfall Chart slide (CORE-80)."""

from __future__ import annotations

import math
from collections.abc import Iterator, Mapping, Sequence
from dataclasses import dataclass
from enum import StrEnum
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, model_validator

from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, FiniteFloat, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


_TOTAL_TOL: Final[float] = 1e-6


class WaterfallStep(BasePayload):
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

    unit: SafeText | None = Field(
        default=None, description="チャート共通単位表記", json_schema_extra={"quota": [6, 4]}
    )
    steps: ImmutableSeq[WaterfallStep] = Field(
        min_length=2, max_length=8, description="ウォーターフォールステップリスト (2〜8ステップ)"
    )
    invert_polarity: bool = Field(
        default=False,
        description="増減の極性色を反転する (True: コスト削減ブリッジ向けに増加=赤/減少=青緑)",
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


_BASE_STEPS: list[dict[str, Any]] = [
    {"label": "前期売上高", "value": 500.0, "is_total": True},
    {"label": "既存事業伸長", "value": 120.0, "is_total": False},
    {"label": "新規クラウド", "value": 85.0, "is_total": False},
]

SPEC = TemplateSpec(
    payload_type=Core80Payload,
    supports_split=False,
    description="Waterfall Chart",
    summary_ja="累積・増減ステップチャート (2〜8段階、幾何トポロジー完全接続・コスト削減向け極性反転対応)",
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
    extra_sample_payloads=[
        {
            "unit": "億円",
            "steps": [
                *_BASE_STEPS,
                {"label": "当期着地予測", "value": 705.0, "is_total": True},
            ],
        },
        {
            "unit": "百万円",
            "invert_polarity": True,
            "steps": [
                {"label": "前期運用費", "value": 500.0, "is_total": True},
                {"label": "クラウド移行", "value": -140.0, "is_total": False},
                {"label": "保守自動化", "value": -60.0, "is_total": False},
                {"label": "機能拡張費", "value": 30.0, "is_total": False},
                {"label": "当期運用費", "value": 330.0, "is_total": True},
            ],
        },
    ],
    invalid_sample_payloads=[
        {
            "unit": "億円",
            "steps": [
                *_BASE_STEPS,
                {"label": "当期着地予測", "value": 999.0, "is_total": True},
            ],
        },
    ],
)

UNIT_H: Final[Length] = Inches(0.240)
UNIT_GAP_Y: Final[Length] = Inches(0.040)
VAL_H: Final[Length] = Inches(0.350)
LABEL_H: Final[Length] = Inches(0.450)
MIN_BAR_H: Final[Length] = Inches(0.040)
CHART_GAP_Y: Final[Length] = Inches(0.080)
CONNECTOR_THICKNESS: Final[Length] = Inches(0.020)


class _StepKind(StrEnum):
    """Visual polarity classification for waterfall steps."""

    TOTAL = "total"
    POSITIVE = "positive"
    NEGATIVE = "negative"


STEP_BAR_COLORS: Final[Mapping[_StepKind, ColorKey]] = MappingProxyType(
    {
        _StepKind.TOTAL: "primary",
        _StepKind.POSITIVE: "status_positive",
        _StepKind.NEGATIVE: "status_negative",
    }
)
INVERTED_STEP_BAR_COLORS: Final[Mapping[_StepKind, ColorKey]] = MappingProxyType(
    {
        _StepKind.TOTAL: "primary",
        _StepKind.POSITIVE: "status_negative",
        _StepKind.NEGATIVE: "status_positive",
    }
)


@dataclass(frozen=True, slots=True)
class _NormalizedStep:
    """Pre-classified waterfall step with resolved value span and visual polarity."""

    label: str
    start_val: float
    end_val: float
    is_upward: bool
    bar_color: ColorKey
    value_text: str


def _classify_step_kind(step: WaterfallStep) -> _StepKind:
    """Classify a waterfall step into total, positive delta, or negative delta."""
    if step.is_total:
        return _StepKind.TOTAL
    return _StepKind.POSITIVE if step.value >= 0 else _StepKind.NEGATIVE


def _format_step_value(value: float, kind: _StepKind) -> str:
    """Format step value as signed comma-grouped string without precision loss."""
    if value.is_integer():
        num = f"{int(value):,}"
    else:
        raw = f"{value:g}"
        int_part, sep, frac_part = raw.partition(".")
        sign = "-" if int_part.startswith("-") else ""
        digits = int_part.removeprefix("-")
        num = f"{sign}{int(digits):,}.{frac_part}" if sep and digits.isdigit() else raw
    return f"+{num}" if (kind is _StepKind.POSITIVE and value > 0) else num


def _normalize_steps(
    steps: Sequence[WaterfallStep], *, invert_polarity: bool = False
) -> tuple[list[_NormalizedStep], float, float]:
    """Normalize steps into classified spans and compute min/max scaling bounds."""
    max_v = 0.0
    min_v = 0.0
    bar_colors = INVERTED_STEP_BAR_COLORS if invert_polarity else STEP_BAR_COLORS
    normalized: list[_NormalizedStep] = []
    for span in _iter_step_spans(steps):
        kind = _classify_step_kind(span.step)
        max_v = max(max_v, span.start_val, span.end_val)
        min_v = min(min_v, span.start_val, span.end_val)
        normalized.append(
            _NormalizedStep(
                label=span.step.label,
                start_val=span.start_val,
                end_val=span.end_val,
                is_upward=span.step.value >= 0,
                bar_color=bar_colors[kind],
                value_text=_format_step_value(span.step.value, kind),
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
    return clamp_length(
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
    bar_h = Length(max(int(MIN_BAR_H), abs(int(end_y - start_y))))
    anchor_top = int(start_y - bar_h) if step.is_upward else int(start_y)
    bar_top = clamp_length(anchor_top, min_val=lo, max_val=hi - bar_h)
    conn_y = clamp_length(end_y, min_val=lo, max_val=hi - CONNECTOR_THICKNESS)
    return _StepGeometry(bar_top, bar_h, conn_y)


def _draw_gap_lines(
    slide: Slide,
    col_right: Length,
    gap_x: Length,
    conn_y: Length,
    zero_y: Length | None,
) -> None:
    ShapeBuilder.add_rect(
        slide, BoundingBox(col_right, conn_y, gap_x, CONNECTOR_THICKNESS), "border"
    )
    if zero_y is None:
        return
    rule_h = SlideMaster.RULE_THICKNESS
    if zero_y + rule_h <= conn_y or conn_y + CONNECTOR_THICKNESS <= zero_y:
        ShapeBuilder.add_rect(slide, BoundingBox(col_right, zero_y, gap_x, rule_h), "text_muted")


def render_core_80(slide: Slide, payload: Core80Payload, box: BoundingBox) -> None:
    """Render dynamic waterfall chart with baseline, optional unit header, and zero reference."""
    steps, max_v, min_v = _normalize_steps(payload.steps, invert_polarity=payload.invert_polarity)
    if payload.unit:
        unit_box, plot_box = box.split_vertical_top(UNIT_H, UNIT_GAP_Y)
        ShapeBuilder.add_styled_textbox(
            slide,
            unit_box,
            ParagraphSpec(
                f"(単位: {payload.unit})",
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                alignment=PP_ALIGN.RIGHT,
                max_lines=1,
            ),
        )
    else:
        plot_box = box

    lbl_top = Length(plot_box.bottom - LABEL_H)
    chart_top = Length(plot_box.top + VAL_H)
    chart_bottom = Length(lbl_top - CHART_GAP_Y - SlideMaster.RULE_THICKNESS)
    plot_bottom = Length(chart_bottom - VAL_H) if min_v < 0.0 else chart_bottom
    usable_h = Length(plot_bottom - chart_top)

    ShapeBuilder.add_rect(
        slide,
        BoundingBox(plot_box.left, chart_bottom, plot_box.width, SlideMaster.RULE_THICKNESS),
        "text_muted",
    )

    val_range = max_v - min_v
    scale = float(usable_h / val_range) if val_range > 0.0 else 0.0
    origin_y = chart_top if val_range > 0.0 else Length(chart_top + int(usable_h / 2))
    bounds = (chart_top, plot_bottom)
    zero_y = (
        clamp_length(
            _value_to_y(0.0, max_v, scale, origin_y, bounds),
            min_val=chart_top,
            max_val=Length(plot_bottom - SlideMaster.RULE_THICKNESS),
        )
        if min_v < 0.0 < max_v
        else None
    )

    gap_x = clamp_length(SlideMaster.GRID_GAP, max_val=plot_box.width * SlideMaster.MAX_GAP_X_RATIO)
    cols = plot_box.sub_grid(1, len(steps), gap_x)

    for idx, (col, step) in enumerate(zip(cols, steps, strict=True)):
        geom = _resolve_step_geometry(step, scale, max_v, origin_y, bounds)
        bar_box = BoundingBox(col.left, geom.bar_top, col.width, geom.bar_h)
        ShapeBuilder.add_rect(slide, bar_box, step.bar_color)

        val_y = (
            bar_box.bottom
            if not step.is_upward and bar_box.bottom + VAL_H <= chart_bottom
            else Length(bar_box.top - VAL_H)
        )
        labels: tuple[tuple[Length, Length, str, ColorKey, int], ...] = (
            (val_y, VAL_H, step.value_text, step.bar_color, 1),
            (lbl_top, LABEL_H, step.label, "text_dark", 2),
        )
        for lbl_y, lbl_h, text, color, max_lines in labels:
            spec = ParagraphSpec(
                text,
                SlideMaster.FONT_PT_CAPTION,
                color,
                bold=True,
                alignment=PP_ALIGN.CENTER,
                max_lines=max_lines,
            )
            ShapeBuilder.add_styled_textbox(
                slide, BoundingBox(col.left, lbl_y, col.width, lbl_h), spec
            )
        if idx < len(cols) - 1:
            _draw_gap_lines(slide, col.right, gap_x, geom.conn_y, zero_y)

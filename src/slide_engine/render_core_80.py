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
    summary_ja="累積・増減ステップチャート (2〜8段階、幾何トポロジー完全接続)",
    sample_payload={
        "unit": "億円",
        "steps": [
            *_BASE_STEPS,
            {"label": "為替変動影響", "value": -25.0, "is_total": False},
            {"label": "当期着地予測", "value": 680.0, "is_total": True},
        ],
    },
    secondary_sample_payload={
        "unit": "億円",
        "steps": [
            *_BASE_STEPS,
            {"label": "原材料高騰", "value": -45.0, "is_total": False},
            {"label": "為替変動影響", "value": -25.0, "is_total": False},
            {"label": "人件費見直し", "value": -30.0, "is_total": False},
            {"label": "業務効率化", "value": 40.0, "is_total": False},
            {"label": "当期着地予測", "value": 645.0, "is_total": True},
        ],
    },
    secondary_mode_label="高密度 (8ステップ)",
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
        _StepKind.POSITIVE: "secondary",
        _StepKind.NEGATIVE: "accent",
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


def _format_step_value(value: float, kind: _StepKind, unit: str | None) -> str:
    """Format step value as signed string with unit without precision loss."""
    num = f"{int(value)}" if value.is_integer() else f"{value:g}"
    val_str = f"{num}{unit}" if unit else num
    return f"+{val_str}" if (kind is _StepKind.POSITIVE and value > 0) else val_str


def _normalize_steps(
    steps: Sequence[WaterfallStep], unit: str | None
) -> tuple[list[_NormalizedStep], float, float]:
    """Normalize steps into classified spans and compute min/max scaling bounds."""
    max_v = 0.0
    min_v = 0.0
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
                bar_color=STEP_BAR_COLORS[kind],
                value_text=_format_step_value(span.step.value, kind, unit),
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


@dataclass(frozen=True, slots=True)
class _StepLabelSpec:
    """Placement and typography parameters for a waterfall step label."""

    top: Length
    height: Length
    text: str
    color: ColorKey
    font_family: str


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


def render_core_80(slide: Slide, payload: Core80Payload, box: BoundingBox) -> None:
    """Render dynamic waterfall chart using relative shape coordinates."""
    steps, max_v, min_v = _normalize_steps(payload.steps, payload.unit)
    lbl_top = Length(box.bottom - LABEL_H)
    chart_top = Length(box.top + VAL_H)
    chart_bottom = Length(lbl_top - VAL_H - CHART_GAP_Y)
    usable_h = Length(chart_bottom - chart_top)

    val_range = max_v - min_v
    scale = float(usable_h / val_range) if val_range > 0.0 else 0.0
    origin_y = chart_top if val_range > 0.0 else Length(chart_top + int(usable_h / 2))

    gap_x = clamp_length(SlideMaster.GRID_GAP, max_val=box.width * SlideMaster.MAX_GAP_X_RATIO)
    cols = box.sub_grid(1, len(steps), gap_x)

    for idx, (col, step) in enumerate(zip(cols, steps, strict=True)):
        geom = _resolve_step_geometry(step, scale, max_v, origin_y, (chart_top, chart_bottom))
        bar_box = BoundingBox(col.left, geom.bar_top, col.width, geom.bar_h)
        ShapeBuilder.add_card(slide, bar_box, step.bar_color)

        val_y = (
            clamp_length(bar_box.top - VAL_H, min_val=box.top)
            if step.is_upward
            else clamp_length(bar_box.bottom, max_val=lbl_top - VAL_H)
        )
        labels = (
            _StepLabelSpec(
                val_y, VAL_H, step.value_text, "primary", SlideMaster.FONT_FAMILY_SECONDARY
            ),
            _StepLabelSpec(
                lbl_top, LABEL_H, step.label, "text_dark", SlideMaster.FONT_FAMILY_PRIMARY
            ),
        )
        for lbl in labels:
            spec = ParagraphSpec(
                lbl.text,
                SlideMaster.FONT_PT_CAPTION,
                lbl.color,
                bold=True,
                alignment=PP_ALIGN.CENTER,
                font_family=lbl.font_family,
                max_lines=1,
                is_heading=False,
            )
            ShapeBuilder.add_styled_textbox(
                slide, BoundingBox(col.left, lbl.top, col.width, lbl.height), spec
            )
        if idx < len(cols) - 1:
            ShapeBuilder.add_card(
                slide,
                BoundingBox(col.right, geom.conn_y, gap_x, CONNECTOR_THICKNESS),
                "border",
            )

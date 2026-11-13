"""Renderer for Waterfall Chart slide (CORE-80)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import BoundingBox, ColorKey, ShapeBuilder, SlideMaster, clamp_length
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class WaterfallStep(BasePayload):
    """Single step in a Waterfall Chart."""

    label: SafeText = Field(description="ステップ名・項目ラベル")
    value: float = Field(description="増減数値または合計値")
    is_total: bool = Field(
        default=False, description="合計バーフラグ（Trueの場合はゼロ起点の合計バー）"
    )


class Core80Payload(BasePayload):
    """Payload for Waterfall Chart slide (CORE-80)."""

    unit: SafeText | None = Field(
        default=None, description="チャート共通単位表記", json_schema_extra={"quota": [6, 4]}
    )
    steps: list[WaterfallStep] = Field(
        min_length=2, max_length=8, description="ウォーターフォールステップリスト (2〜8ステップ)"
    )


_BASE_STEPS: list[dict[str, Any]] = [
    {"label": "前期売上高", "value": 500.0, "is_total": True},
    {"label": "既存事業伸長", "value": 120.0, "is_total": False},
    {"label": "新規クラウド", "value": 85.0, "is_total": False},
]

SPEC = TemplateSpec(
    payload_type=Core80Payload,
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
)

VAL_H = Inches(0.350)
LABEL_H = Inches(0.450)
MIN_BAR_H = Inches(0.040)
CHART_GAP_Y = Inches(0.080)
MAX_GAP_X_RATIO = 0.03
CONNECTOR_THICKNESS = Inches(0.020)


def _calculate_spans(
    steps: list[WaterfallStep],
) -> tuple[list[tuple[float, float, WaterfallStep]], float, float]:
    """Calculate start/end values and min/max boundaries for scaling."""
    current, max_v, min_v = 0.0, 0.0, 0.0
    spans: list[tuple[float, float, WaterfallStep]] = []
    for step in steps:
        s_val = 0.0 if step.is_total else current
        e_val = step.value if step.is_total else current + step.value
        current = e_val
        spans.append((s_val, e_val, step))
        max_v, min_v = max(max_v, s_val, e_val), min(min_v, s_val, e_val)
    return spans, max_v, min_v


def _format_step_value(step: WaterfallStep, unit: str | None) -> str:
    """Format step value as signed string with unit without precision loss."""
    num = f"{int(step.value)}" if step.value.is_integer() else f"{step.value:g}"
    val_str = f"{num}{unit}" if unit else num
    return f"+{val_str}" if (not step.is_total and step.value > 0) else val_str


def _resolve_step_geometry(
    step: WaterfallStep,
    e_val: float,
    scale: float,
    max_v: float,
    chart_top: Length,
    chart_bottom: Length,
    y_zero: Length,
    prev_end_y: Length,
) -> tuple[Length, Length, Length]:
    """Resolve (bar_top, bar_h, curr_end_y) preserving vertical chaining topology."""
    if step.is_total:
        target_y = clamp_length(
            chart_top + int(round((max_v - e_val) * scale)), min_val=chart_top, max_val=chart_bottom
        )
        raw_h, base_y, is_up = abs(int(target_y - y_zero)), y_zero, e_val >= 0
    else:
        raw_h, base_y, is_up = abs(int(round(step.value * scale))), prev_end_y, step.value >= 0

    bar_h = Length(max(int(MIN_BAR_H), raw_h))
    if is_up:
        bar_top = Length(max(int(chart_top), int(base_y - bar_h)))
        return bar_top, bar_h, bar_top
    bar_top = Length(min(int(chart_bottom - bar_h), int(base_y)))
    return bar_top, bar_h, Length(bar_top + bar_h)


def render_core_80(slide: Slide, payload: Core80Payload, box: BoundingBox) -> None:
    """Render dynamic waterfall chart using relative shape coordinates."""
    spans, max_v, min_v = _calculate_spans(payload.steps)
    lbl_top = Length(box.bottom - LABEL_H)
    chart_top = Length(box.top + VAL_H)
    chart_bottom = Length(lbl_top - VAL_H - CHART_GAP_Y)
    usable_h = Length(chart_bottom - chart_top)

    val_range = max_v - min_v
    if val_range > 0.0:
        scale = float(usable_h / val_range)
        y_zero = Length(chart_top + int(round(max_v * scale)))
    else:
        scale = 1.0
        y_zero = Length(chart_top + int(usable_h / 2))

    gap_x = clamp_length(SlideMaster.GRID_GAP, max_val=box.width * MAX_GAP_X_RATIO)
    cols = box.sub_grid(1, len(payload.steps), gap_x)
    prev_end_y = y_zero

    for idx, (col, (s_val, e_val, step)) in enumerate(zip(cols, spans, strict=True)):
        bar_top, bar_h, curr_end_y = _resolve_step_geometry(
            step, e_val, scale, max_v, chart_top, chart_bottom, y_zero, prev_end_y
        )
        bar_box = BoundingBox(col.left, bar_top, col.width, bar_h)
        bg_key: ColorKey = (
            "primary" if step.is_total else ("secondary" if step.value >= 0 else "accent")
        )
        ShapeBuilder.add_card(slide, bar_box, bg_key, border_width_pt=0.0)

        is_pos = (step.value >= 0) if step.is_total else (e_val >= s_val)
        val_y = (
            clamp_length(bar_box.top - VAL_H, min_val=box.top)
            if is_pos
            else clamp_length(bar_box.bottom, max_val=lbl_top - VAL_H)
        )
        ShapeBuilder.add_styled_textbox(
            slide,
            BoundingBox(col.left, val_y, col.width, VAL_H),
            _format_step_value(step, payload.unit),
            font_pt=SlideMaster.FONT_PT_CAPTION,
            color_key="primary",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            font_family=SlideMaster.FONT_FAMILY_SECONDARY,
        )
        ShapeBuilder.add_styled_textbox(
            slide,
            BoundingBox(col.left, lbl_top, col.width, LABEL_H),
            step.label,
            font_pt=SlideMaster.FONT_PT_CAPTION,
            color_key="text_dark",
            bold=True,
            alignment=PP_ALIGN.CENTER,
        )
        if idx < len(cols) - 1:
            conn_box = BoundingBox(col.right, curr_end_y, gap_x, CONNECTOR_THICKNESS)
            ShapeBuilder.add_card(slide, conn_box, "border", border_width_pt=0.0)
        prev_end_y = curr_end_y

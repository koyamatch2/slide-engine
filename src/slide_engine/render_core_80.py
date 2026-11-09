"""Renderer for Waterfall Chart slide (CORE-80).

Renders a coordinate-based waterfall chart using standard shapes,
bypassing the limitations of native OpenXML waterfall support.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import BoundingBox, ShapeBuilder, SlideMaster, clamp_length
from slide_engine.models import BasePayload, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class WaterfallStep(BasePayload):
    """Single step in a Waterfall Chart."""

    label: ShortText = Field(description="ステップ名・項目ラベル")
    value: float = Field(description="増減数値または合計値")
    is_total: bool = Field(
        default=False,
        description="合計バーフラグ（Trueの場合はゼロ起点の合計バー）",
    )


class Core80Payload(BasePayload):
    """Payload for Waterfall Chart slide (CORE-80)."""

    unit: ShortText | None = Field(
        default=None,
        description="チャート共通単位表記",
        json_schema_extra=dict[str, Any](quota=(6, 4)),
    )
    steps: list[WaterfallStep] = Field(
        min_length=2,
        max_length=8,
        description="ウォーターフォールステップリスト (2〜8ステップ)",
    )


_SAMPLE_CORE80: dict[str, Any] = {
    "unit": "億円",
    "steps": [
        {"label": "前期売上高", "value": 500.0, "is_total": True},
        {"label": "国内既存事業伸長", "value": 120.0, "is_total": False},
        {"label": "新規クラウド事業", "value": 85.0, "is_total": False},
        {"label": "為替変動影響", "value": -25.0, "is_total": False},
        {"label": "当期売上高着地予測", "value": 680.0, "is_total": True},
    ],
}

_SAMPLE_CORE80_SPLIT: dict[str, Any] = {
    "unit": "億円",
    "steps": [
        {"label": "前期売上高", "value": 500.0, "is_total": True},
        {"label": "国内既存事業伸長", "value": 120.0, "is_total": False},
        {"label": "新規クラウド事業", "value": 85.0, "is_total": False},
        {"label": "原材料調達コスト高騰", "value": -45.0, "is_total": False},
        {"label": "為替変動影響", "value": -25.0, "is_total": False},
        {"label": "構造改革人件費見直し", "value": -30.0, "is_total": False},
        {"label": "業務効率化推進効果", "value": 40.0, "is_total": False},
        {"label": "当期売上高着地予測", "value": 645.0, "is_total": True},
    ],
}

_INVALID_SAMPLES_CORE80: list[dict[str, Any]] = [
    {"steps": [{"label": "S", "value": 10.0}]},  # Violates min_length=2
    {
        "steps": [
            {"label": f"Step {i}", "value": 10.0}
            for i in range(1, 10)  # Violates max_length=8
        ]
    },
]

SPEC = TemplateSpec(
    payload_type=Core80Payload,
    supports_split=True,
    description="Waterfall Chart",
    summary_ja="累積・増減ステップチャート (2〜8段階、幾何トポロジー完全接続)",
    sample_payload=_SAMPLE_CORE80,
    split_sample_payload=_SAMPLE_CORE80_SPLIT,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE80,
)

# Local Geometry Constants (No Magic Numbers)
GAP_X = SlideMaster.GRID_GAP
VAL_H = Inches(0.350)
LABEL_H = Inches(0.450)
MIN_BAR_H = Inches(0.040)
CHART_GAP_Y = Inches(0.080)
MIN_USABLE_H = Inches(1.000)
MIN_AVAIL_BAR_SPACE = Inches(0.500)
MAX_GAP_X_RATIO = 0.03
CONNECTOR_THICKNESS = Inches(0.020)


def _calculate_spans(
    steps: list[WaterfallStep],
) -> tuple[list[tuple[float, float, WaterfallStep]], float, float]:
    """Calculate start/end values and min/max boundaries for scaling.

    Returns:
        tuple: (list of (start_val, end_val, step_obj), max_value, min_value)
    """
    current = 0.0
    spans: list[tuple[float, float, WaterfallStep]] = []
    max_v = 0.0
    min_v = 0.0

    for step in steps:
        if step.is_total:
            s_val = 0.0
            e_val = step.value
            current = step.value
        else:
            s_val = current
            e_val = current + step.value
            current = e_val

        spans.append((s_val, e_val, step))
        max_v = max(max_v, s_val, e_val)
        min_v = min(min_v, s_val, e_val)

    return spans, max_v, min_v


def _format_step_value(step: WaterfallStep, unit: str | None) -> str:
    """Format step value as signed string with unit without precision loss."""
    formatted_num = f"{int(step.value)}" if step.value.is_integer() else f"{step.value:g}"
    val_str = f"{formatted_num}{unit}" if unit else formatted_num
    if not step.is_total and step.value > 0:
        return f"+{val_str}"
    return val_str


def _resolve_value_label_top(
    bar_box: BoundingBox,
    is_positive: bool,
    lbl_top: Length,
    box_top: Length,
) -> Length:
    """Calculate clamped Y coordinate for value label above or below the bar.

    Geometric Invariant:
        For negative steps (is_positive=False), the label is placed directly below the bar at
        bar_box.bottom. Under standard container geometry where (chart_area_bottom - chart_area_top >= MIN_USABLE_H),
        chart_area_bottom is derived with an explicit reserve margin of (VAL_H + CHART_GAP_Y) above lbl_top,
        so bar_box.bottom is mathematically guaranteed to satisfy bar_box.bottom <= lbl_top - VAL_H - CHART_GAP_Y.
        Therefore, the value label will never overlap the interior of the bar or collide with category labels at lbl_top.
        In degenerate layouts where container height is extremely constrained and usable_h is clamped by MIN_USABLE_H,
        the defensive clamp max_val=lbl_top - VAL_H ensures that the value label never overflows the container boundary.
    """
    if is_positive:
        return clamp_length(bar_box.top - VAL_H, min_val=box_top)
    return clamp_length(bar_box.bottom, max_val=lbl_top - VAL_H)


def _render_step(
    slide: Slide,
    step: WaterfallStep,
    unit: str | None,
    bar_box: BoundingBox,
    is_positive: bool,
    lbl_top: Length,
    box_top: Length,
) -> None:
    """Render physical bar and value/category labels for a single waterfall step."""
    if step.is_total:
        bg_col = SlideMaster.COLORS["primary"]
    elif step.value >= 0:
        bg_col = SlideMaster.COLORS["secondary"]
    else:
        bg_col = SlideMaster.COLORS["accent"]

    ShapeBuilder.add_card(slide, bar_box, bg_color=bg_col, border_width_pt=0.0)

    val_y = _resolve_value_label_top(bar_box, is_positive, lbl_top, box_top)
    val_box = BoundingBox(bar_box.left, val_y, bar_box.width, VAL_H)
    ShapeBuilder.add_styled_textbox(
        slide,
        val_box,
        _format_step_value(step, unit),
        font_pt=SlideMaster.FONT_PT_CAPTION,
        color_key="primary",
        bold=True,
        alignment=PP_ALIGN.CENTER,
        font_family=SlideMaster.FONT_FAMILY_SECONDARY,
    )

    lbl_box = BoundingBox(bar_box.left, lbl_top, bar_box.width, LABEL_H)
    ShapeBuilder.add_styled_textbox(
        slide,
        lbl_box,
        step.label,
        font_pt=SlideMaster.FONT_PT_CAPTION,
        color_key="text_dark",
        bold=True,
        alignment=PP_ALIGN.CENTER,
    )


def _render_connector(slide: Slide, curr_x: Length, bar_w: Length, gap_x: Length, conn_y: Length) -> None:
    """Render horizontal connector line to the next waterfall bar."""
    conn_box = BoundingBox(
        left=Length(curr_x + bar_w),
        top=conn_y,
        width=gap_x,
        height=CONNECTOR_THICKNESS,
    )
    ShapeBuilder.add_card(slide, conn_box, bg_color=SlideMaster.COLORS["border"], border_width_pt=0.0)


def _resolve_step_geometry(
    step: WaterfallStep,
    e_val: float,
    scale: float,
    max_v: float,
    chart_area_top: Length,
    chart_area_bottom: Length,
    y_zero: Length,
    prev_end_y: Length,
) -> tuple[Length, Length, Length]:
    """Resolve (bar_top, bar_h, curr_end_y) preserving vertical chaining topology."""
    if step.is_total:
        target_end_y = Length(chart_area_top + int(round((max_v - e_val) * scale)))
        target_end_y = clamp_length(target_end_y, min_val=chart_area_top, max_val=chart_area_bottom)
        raw_h = abs(int(target_end_y - y_zero))
        bar_h = Length(max(int(MIN_BAR_H), raw_h))
        if e_val >= 0:
            bar_top = Length(max(int(chart_area_top), int(y_zero - bar_h)))
            curr_end_y = bar_top
        else:
            bar_top = Length(min(int(chart_area_bottom - bar_h), int(y_zero)))
            curr_end_y = Length(bar_top + bar_h)
        return bar_top, bar_h, curr_end_y

    delta_px = int(round(step.value * scale))
    if step.value >= 0:
        bar_h = Length(max(int(MIN_BAR_H), abs(delta_px)))
        bar_top = Length(max(int(chart_area_top), int(prev_end_y - bar_h)))
        curr_end_y = bar_top
    else:
        bar_h = Length(max(int(MIN_BAR_H), abs(delta_px)))
        bar_top = Length(min(int(chart_area_bottom - bar_h), int(prev_end_y)))
        curr_end_y = Length(bar_top + bar_h)

    return bar_top, bar_h, curr_end_y


def render_core_80(slide: Slide, payload: Core80Payload, box: BoundingBox) -> None:
    """Render dynamic waterfall chart using relative shape coordinates.

    Args:
        slide: Target slide.
        payload: Core80Payload instance.
        box: Content BoundingBox.
    """
    spans, max_v, min_v = _calculate_spans(payload.steps)

    lbl_top = Length(box.bottom - LABEL_H)
    chart_area_top = Length(box.top + VAL_H)
    # Reserve VAL_H and CHART_GAP_Y at the bottom margin so that negative step value labels
    # placed at bar_box.bottom never overlap the bar interior or collide with lbl_top.
    chart_area_bottom = Length(lbl_top - VAL_H - CHART_GAP_Y)
    usable_h = clamp_length(chart_area_bottom - chart_area_top, min_val=MIN_USABLE_H)

    val_range = max_v - min_v
    if val_range > 0.0:
        scale = float(usable_h / val_range)
        y_zero = Length(chart_area_top + int(round(max_v * scale)))
    else:
        scale = 1.0
        y_zero = Length(chart_area_top + int(usable_h / 2))

    num_steps = len(payload.steps)
    gap_x = clamp_length(GAP_X, max_val=box.width * MAX_GAP_X_RATIO)
    total_gap = Length(int(gap_x * (num_steps - 1)))
    avail_bar_space = clamp_length(box.width - total_gap, min_val=MIN_AVAIL_BAR_SPACE)
    bar_w = Length(int(avail_bar_space / num_steps))

    curr_x = box.left
    prev_end_y = y_zero
    for idx, (_s_val, e_val, step) in enumerate(spans):
        bar_top, bar_h, curr_end_y = _resolve_step_geometry(
            step, e_val, scale, max_v,
            chart_area_top, chart_area_bottom, y_zero, prev_end_y,
        )

        bar_box = BoundingBox(curr_x, bar_top, bar_w, bar_h)
        is_pos = (step.value >= 0) if step.is_total else (e_val >= _s_val)
        _render_step(slide, step, payload.unit, bar_box, is_pos, lbl_top, box.top)

        if idx < num_steps - 1:
            _render_connector(slide, curr_x, bar_w, gap_x, curr_end_y)

        prev_end_y = curr_end_y
        curr_x = Length(curr_x + bar_w + gap_x)

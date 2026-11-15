"""Renderer for Waterfall Chart slide (CORE-80)."""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Self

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
from slide_engine.models import BasePayload, FiniteFloat, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class WaterfallStep(BasePayload):
    """Single step in a Waterfall Chart."""

    label: SafeText = Field(description="ステップ名・項目ラベル")
    value: FiniteFloat = Field(description="増減数値または合計値")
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

    @model_validator(mode="after")
    def validate_waterfall_totals(self) -> Self:
        """Ensure non-initial total steps match the cumulative sum of preceding steps."""
        running = 0.0
        for idx, step in enumerate(self.steps):
            if idx > 0 and step.is_total and not math.isclose(step.value, running, abs_tol=1e-6):
                raise ValueError(
                    f"Total step '{step.label}' ({step.value:g}) != cumulative sum ({running:g})."
                )
            running = step.value if step.is_total else running + step.value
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

VAL_H = Inches(0.350)
LABEL_H = Inches(0.450)
MIN_BAR_H = Inches(0.040)
CHART_GAP_Y = Inches(0.080)
MAX_GAP_X_RATIO = 0.03
CONNECTOR_THICKNESS = Inches(0.020)


@dataclass(frozen=True, slots=True)
class _NormalizedStep:
    """Pre-classified waterfall step with resolved value span and visual polarity."""

    label: str
    start_val: float
    end_val: float
    is_upward: bool
    bar_color: ColorKey
    value_text: str


def _normalize_steps(
    steps: list[WaterfallStep], unit: str | None
) -> tuple[list[_NormalizedStep], float, float]:
    """Normalize steps into classified spans and compute min/max scaling bounds."""
    current, max_v, min_v = 0.0, 0.0, 0.0
    normalized: list[_NormalizedStep] = []
    for step in steps:
        val = step.value
        s_val, e_val = (0.0, val) if step.is_total else (current, current + val)
        current = e_val
        max_v, min_v = max(max_v, s_val, e_val), min(min_v, s_val, e_val)
        color: ColorKey = "primary" if step.is_total else ("secondary" if val >= 0 else "accent")
        num = f"{int(val)}" if val.is_integer() else f"{val:g}"
        prefix = "+" if not step.is_total and val > 0 else ""
        val_text = f"{prefix}{num}{unit or ''}"
        normalized.append(_NormalizedStep(step.label, s_val, e_val, val >= 0, color, val_text))
    return normalized, max_v, min_v


def _resolve_step_geometry(
    step: _NormalizedStep,
    scale: float,
    max_v: float,
    origin_y: Length,
    bounds: tuple[Length, Length],
) -> tuple[Length, Length, Length]:
    """Resolve (bar_top, bar_h, conn_y) from logical value spans without cumulative pixel drift."""
    lo, hi = bounds
    start_y, end_y = (
        clamp_length(origin_y + int(round((max_v - v) * scale)), min_val=lo, max_val=hi)
        for v in (step.start_val, step.end_val)
    )
    bar_h = Length(max(int(MIN_BAR_H), abs(int(end_y - start_y))))
    anchor_top = int(start_y - bar_h) if step.is_upward else int(start_y)
    bar_top = clamp_length(anchor_top, min_val=lo, max_val=hi - bar_h)
    conn_y = clamp_length(end_y, min_val=lo, max_val=hi - CONNECTOR_THICKNESS)
    return bar_top, bar_h, conn_y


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

    gap_x = clamp_length(SlideMaster.GRID_GAP, max_val=box.width * MAX_GAP_X_RATIO)
    cols = box.sub_grid(1, len(steps), gap_x)

    for idx, (col, step) in enumerate(zip(cols, steps, strict=True)):
        bar_top, bar_h, conn_y = _resolve_step_geometry(
            step, scale, max_v, origin_y, (chart_top, chart_bottom)
        )
        bar_box = BoundingBox(col.left, bar_top, col.width, bar_h)
        ShapeBuilder.add_card(slide, bar_box, step.bar_color, border_width_pt=0.0)

        val_y = (
            clamp_length(bar_box.top - VAL_H, min_val=box.top)
            if step.is_upward
            else clamp_length(bar_box.bottom, max_val=lbl_top - VAL_H)
        )
        labels: tuple[tuple[Length, Length, str, ColorKey, str], ...] = (
            (val_y, VAL_H, step.value_text, "primary", SlideMaster.FONT_FAMILY_SECONDARY),
            (lbl_top, LABEL_H, step.label, "text_dark", SlideMaster.FONT_FAMILY_PRIMARY),
        )
        for top, height, text, color, family in labels:
            spec = ParagraphSpec(
                text,
                SlideMaster.FONT_PT_CAPTION,
                color,
                bold=True,
                alignment=PP_ALIGN.CENTER,
                font_family=family,
                max_lines=1,
                is_heading=False,
            )
            ShapeBuilder.add_styled_textbox(
                slide, BoundingBox(col.left, top, col.width, height), spec
            )
        if idx < len(cols) - 1:
            ShapeBuilder.add_card(
                slide,
                BoundingBox(col.right, conn_y, gap_x, CONNECTOR_THICKNESS),
                "border",
                border_width_pt=0.0,
            )

"""Renderer for KPI Summary Cards slide (CORE-60).

Renders high-impact metric cards with primary numbers, units,
descriptive labels, and positive/negative trend badges. Automatically
switches to a 2x2 or vertical stack layout inside narrow split panes.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.util import Inches
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
)
from slide_engine.models import BasePayload, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class KpiMetric(BasePayload):
    """Metric item for KPI summary card."""

    value: ShortText = Field(
        description="KPI実績数値 (ビッグナンバー)",
        json_schema_extra=dict[str, Any](is_heading=True),
    )
    unit: ShortText | None = Field(
        default=None,
        description="数値単位表記 (億円, %等)",
        json_schema_extra=dict[str, Any](is_heading=True),
    )
    label: ShortText = Field(description="KPI指標名ラベル")
    trend: ShortText | None = Field(
        default=None,
        description="トレンド比較ラベル (前年比等)",
    )
    is_positive: bool | None = Field(
        default=None,
        description="トレンド極性（True: 好転/青, False: 悪化/オレンジ, None: 中立/灰）",
    )


class Core60Payload(BasePayload):
    """Payload for KPI Summary Cards slide (CORE-60)."""

    metrics: list[KpiMetric] = Field(
        min_length=2,
        max_length=4,
        description="KPIカードリスト (2〜4枚)",
    )


_SAMPLE_CORE60: dict[str, Any] = {
    "metrics": [
        {
            "label": f"重要業績評価指標 {i}",
            "value": f"{i * 128.5}",
            "unit": "億円",
            "trend": f"前年同期比 +{i * 6.4}% 達成",
            "is_positive": True,
        }
        for i in range(1, 4)
    ]
}

_SAMPLE_CORE60_SPLIT: dict[str, Any] = {
    "metrics": [
        {
            "label": f"指標 {i}",
            "value": f"{i * 100}",
            "unit": "百万円",
            "trend": f"+{i * 5}%",
            "is_positive": True,
        }
        for i in range(1, 5)
    ]
}

_INVALID_SAMPLES_CORE60: list[dict[str, Any]] = [
    {"metrics": [{"label": "A", "value": "1"}]},  # Violates min_length=2
    {
        "metrics": [
            {"label": f"指標 {i}", "value": f"{i}00"}
            for i in range(1, 6)  # Violates max_length=4
        ]
    },
]

SPEC = TemplateSpec(
    payload_type=Core60Payload,
    supports_split=True,
    description="KPI Summary Cards",
    summary_ja="重要指標ビッグナンバー並列カード (2〜4枚)",
    sample_payload=_SAMPLE_CORE60,
    split_sample_payload=_SAMPLE_CORE60_SPLIT,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE60,
)

MIN_KPI_COL_WIDTH = Inches(1.850)


def _resolve_trend_color(is_positive: bool | None) -> ColorKey:
    """Resolve trend badge color key based on polarity."""
    if is_positive is True:
        return "secondary"
    if is_positive is False:
        return "accent"
    return "text_muted"


def _render_kpi_card(
    slide: Slide,
    metric: KpiMetric,
    card_box: BoundingBox,
    val_font_pt: float,
) -> None:
    """Render an individual KPI card using standard paragraph stack."""
    ShapeBuilder.add_card(
        slide,
        card_box,
        bg_color=SlideMaster.COLORS["bg_white"],
        border_color=SlideMaster.COLORS["border"],
        border_width_pt=1.0,
    )

    inner_box = card_box.inset(
        SlideMaster.CARD_PADDING_X,
        SlideMaster.CARD_PADDING_Y,
        max_ratio_x=0.08,
        max_ratio_y=0.10,
    )

    specs: list[ParagraphSpec] = [
        ParagraphSpec(
            text=metric.label,
            font_pt=SlideMaster.FONT_PT_CAPTION,
            color_key="text_muted",
            bold=True,
            space_after_pt=2.0,
        ),
        ParagraphSpec(
            text=metric.value,
            font_pt=val_font_pt,
            color_key="primary",
            bold=True,
            font_family=SlideMaster.FONT_FAMILY_SECONDARY,
            space_after_pt=2.0,
            is_heading=True,
        ),
    ]

    if metric.unit:
        specs.append(
            ParagraphSpec(
                text=metric.unit,
                font_pt=SlideMaster.FONT_PT_BODY,
                color_key="text_muted",
                bold=True,
                space_after_pt=4.0,
                is_heading=True,
            )
        )

    if metric.trend:
        specs.append(
            ParagraphSpec(
                text=metric.trend,
                font_pt=SlideMaster.FONT_PT_BODY,
                color_key=_resolve_trend_color(metric.is_positive),
                max_lines=1,
            )
        )

    ShapeBuilder.add_styled_paragraph_stack(slide, inner_box, specs)


def render_core_60(slide: Slide, payload: Core60Payload, box: BoundingBox) -> None:
    """Render KPI cards dynamically using single-row or grid layout.

    Args:
        slide: Target slide.
        payload: Core60Payload instance.
        box: Content BoundingBox.
    """
    is_split = box.width < SlideMaster.CONTENT_BOX.width
    val_font_pt = (
        SlideMaster.FONT_PT_KPI_SPLIT
        if is_split
        else SlideMaster.FONT_PT_KPI_VALUE
    )

    grid = box.adaptive_grid(
        num_items=len(payload.metrics),
        min_col_width=MIN_KPI_COL_WIDTH,
        gap_x=SlideMaster.GRID_GAP,
        gap_y=SlideMaster.GRID_GAP,
        balance_rows=True,
    )

    for metric, card_box in zip(payload.metrics, grid, strict=False):
        _render_kpi_card(slide, metric, card_box, val_font_pt)

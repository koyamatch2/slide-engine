"""Renderer for Native Chart slide (CORE-30).

Renders native OpenXML charts (column, bar, line, pie) directly onto the slide
canvas, ensuring embedded Excel sheet data integrity and client-side editability.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Literal

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, model_validator

from slide_engine.core_base import BoundingBox, ColorKey, ShapeBuilder, SlideMaster
from slide_engine.models import BasePayload, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ChartSeries(BasePayload):
    """Data series for native charts."""

    name: ShortText = Field(description="凡例・系列名 ({num_series}系列)")
    values: list[float] = Field(
        min_length=1,
        max_length=20,
        description="系列データ数値リスト",
    )


class Core30Payload(BasePayload):
    """Payload for Native OpenXML Chart slide (CORE-30)."""

    chart_type: Literal["column", "bar", "line", "pie"] = Field(
        description="チャート種別 (column, bar, line, pie)",
    )
    categories: list[ShortText] = Field(
        min_length=1,
        max_length=20,
        description="X軸カテゴリラベル ({num_cats}項目)",
    )
    series: list[ChartSeries] = Field(
        min_length=1,
        max_length=6,
        description="データ系列リスト",
    )

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Core30Payload:
        """Validate series lengths match categories, and enforce single series for pie charts."""
        expected_len = len(self.categories)
        for s in self.series:
            if len(s.values) != expected_len:
                msg = (
                    f"Series '{s.name}' length ({len(s.values)}) does not match "
                    f"categories length ({expected_len})."
                )
                raise ValueError(msg)
        if self.chart_type == "pie" and len(self.series) != 1:
            msg = f"Pie chart ('{self.chart_type}') requires exactly 1 series, got {len(self.series)}."
            raise ValueError(msg)
        return self


_SAMPLE_CORE30: dict[str, Any] = {
    "chart_type": "column",
    "categories": [f"Q{q}" for q in range(1, 5)],
    "series": [
        {"name": f"事業部 {s}", "values": [float(s * 10 + q) for q in range(1, 5)]}
        for s in range(1, 3)
    ],
}

_SAMPLE_CORE30_SPLIT: dict[str, Any] = {
    "chart_type": "column",
    "categories": [f"Q{q}" for q in range(1, 9)],
    "series": [
        {"name": f"事業部 {s}", "values": [float(s * 10 + q) for q in range(1, 9)]}
        for s in range(1, 4)
    ],
}

_INVALID_SAMPLES_CORE30: list[dict[str, Any]] = [
    {
        "chart_type": "column",
        "categories": ["Q1", "Q2", "Q3"],
        "series": [{"name": "Revenue", "values": [10.0, 20.0]}],
    },
    {
        "chart_type": "pie",
        "categories": ["A", "B", "C"],
        "series": [
            {"name": "Series 1", "values": [10.0, 20.0, 30.0]},
            {"name": "Series 2", "values": [40.0, 50.0, 60.0]},
        ],
    },
    {
        "chart_type": "column",
        "categories": [],
        "series": [{"name": "系列 1", "values": [10.0]}],
    },  # Violates min_length=1 for categories
    {
        "chart_type": "column",
        "categories": ["Q1"],
        "series": [
            {"name": f"系列 {s}", "values": [10.0]}
            for s in range(1, 8)
        ],
    },  # Violates max_length=6 for series
]

SPEC = TemplateSpec(
    payload_type=Core30Payload,
    supports_split=True,
    description="Native Chart",
    summary_ja="OpenXML 縦棒・横棒・折れ線・円グラフ (円グラフは単一系列のみ)",
    sample_payload=_SAMPLE_CORE30,
    split_sample_payload=_SAMPLE_CORE30_SPLIT,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE30,
)


CHART_TYPE_MAP: dict[str, XL_CHART_TYPE] = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
}


def render_core_30(slide: Slide, payload: Core30Payload, box: BoundingBox) -> None:
    """Render a native OpenXML chart within the bounding box.

    Args:
        slide: Target slide.
        payload: Core30Payload instance.
        box: Content BoundingBox.
    """
    series_items = [(s.name, s.values) for s in payload.series]
    chart_data = ShapeBuilder.build_chart_data(payload.categories, series_items)

    xl_chart_type = CHART_TYPE_MAP.get(payload.chart_type, XL_CHART_TYPE.COLUMN_CLUSTERED)

    color_keys: list[ColorKey] = ["primary", "secondary", "accent", "border", "text_muted", "fallback_bg"]
    series_colors = [SlideMaster.COLORS[k] for k in color_keys]

    ShapeBuilder.add_styled_chart(
        slide=slide,
        chart_type=xl_chart_type,
        box=box,
        chart_data=chart_data,
        font_family=SlideMaster.FONT_FAMILY_PRIMARY,
        series_colors=series_colors,
    )

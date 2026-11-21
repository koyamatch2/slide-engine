"""Renderer for Native Chart slide (CORE-30)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, model_validator

from slide_engine.core_base import BoundingBox, ColorKey, ShapeBuilder
from slide_engine.models import BasePayload, FiniteFloat, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ChartSeries(BasePayload):
    """Data series for native charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=1, max_length=6, description="系列データ数値リスト"
    )


type ChartType = Literal["column", "bar", "stacked_column", "stacked_bar", "line", "pie"]


class Core30Payload(BasePayload):
    """Payload for Native OpenXML Chart slide (CORE-30)."""

    chart_type: ChartType = Field(
        description="チャート種別 (column, bar, stacked_column, stacked_bar, line, pie)"
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=6, description="X軸カテゴリラベル"
    )
    series: ImmutableSeq[ChartSeries] = Field(
        min_length=1, max_length=4, description="データ系列リスト"
    )

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Self:
        """Validate series lengths match categories, and enforce single series for pie charts."""
        expected_len = len(self.categories)
        for s in self.series:
            if len(s.values) != expected_len:
                raise ValueError(
                    f"Series '{s.name}' length ({len(s.values)}) != categories ({expected_len})."
                )
        if self.chart_type == "pie" and len(self.series) != 1:
            raise ValueError(f"Pie chart requires 1 series, got {len(self.series)}.")
        return self


SAMPLE_SERIES_MULTIPLIER: Final[int] = 10


def _chart_sample(num_q: int, num_s: int) -> dict[str, Any]:
    return {
        "chart_type": "column",
        "categories": [f"Q{q}" for q in range(1, num_q + 1)],
        "series": [
            {
                "name": f"事業部 {s}",
                "values": [float(s * SAMPLE_SERIES_MULTIPLIER + q) for q in range(1, num_q + 1)],
            }
            for s in range(1, num_s + 1)
        ],
    }


SPEC = TemplateSpec(
    payload_type=Core30Payload,
    description="Native Chart",
    summary_ja="OpenXML 縦棒・横棒・積み上げ棒・折れ線・円グラフ (1〜6カテゴリ・1〜4系列、円グラフは単一系列のみ)",
    sample_payload=_chart_sample(6, 4),
    extra_sample_payloads=[
        {**_chart_sample(4, 1), "chart_type": "pie"},
        {**_chart_sample(4, 2), "chart_type": "line"},
        {**_chart_sample(4, 3), "chart_type": "stacked_column"},
        {**_chart_sample(4, 3), "chart_type": "stacked_bar"},
    ],
    invalid_sample_payloads=[
        {
            "chart_type": "column",
            "categories": ["Q1", "Q2", "Q3"],
            "series": [{"name": "Revenue", "values": [10.0, 20.0]}],
        },
        {
            "chart_type": "pie",
            "categories": ["A", "B"],
            "series": [{"name": "S1", "values": [1.0, 2.0]}, {"name": "S2", "values": [3.0, 4.0]}],
        },
    ],
)

CHART_TYPE_MAP: Final[Mapping[ChartType, XL_CHART_TYPE]] = MappingProxyType(
    {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
        "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "pie": XL_CHART_TYPE.PIE,
    }
)
SERIES_COLOR_KEYS: Final[tuple[ColorKey, ...]] = (
    "primary",
    "secondary",
    "accent",
    "secondary_light",
    "text_muted",
    "border",
)


def render_core_30(slide: Slide, payload: Core30Payload, box: BoundingBox) -> None:
    """Render a native OpenXML chart within the bounding box."""
    ShapeBuilder.add_chart(
        slide=slide,
        chart_type=CHART_TYPE_MAP[payload.chart_type],
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        series_colors=SERIES_COLOR_KEYS,
    )

"""Renderer for Native Chart slide (CORE-30)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, Self

from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
    ChartStyle,
    ColorKey,
    DataLabelMode,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
)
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
    unit: SafeText | None = Field(
        default=None,
        description="チャート共通単位表記 (億円, %等)",
        json_schema_extra={"quota": [8, 6]},
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=6, description="X軸カテゴリラベル"
    )
    series: ImmutableSeq[ChartSeries] = Field(
        min_length=1, max_length=4, description="データ系列リスト"
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する系列インデックス (0始まり・円グラフでは指定不可)",
    )
    data_label_mode: DataLabelMode = Field(
        default="all",
        description="データラベル表示モード (all: 全系列, highlight_only: 強調系列のみ, none: 非表示)",
    )

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Self:
        """Validate series lengths, pie single-series rule, and highlight series index."""
        expected_len = len(self.categories)
        for s in self.series:
            if len(s.values) != expected_len:
                raise ValueError(
                    f"Series '{s.name}' length ({len(s.values)}) != categories ({expected_len})."
                )
        if self.chart_type == "pie" and len(self.series) != 1:
            raise ValueError(f"Pie chart requires 1 series, got {len(self.series)}.")
        if self.highlight_series_index is not None:
            if self.chart_type == "pie":
                raise ValueError("highlight_series_index is not supported for pie charts.")
            if self.highlight_series_index >= len(self.series):
                raise ValueError(
                    f"highlight_series_index ({self.highlight_series_index}) out of bounds."
                )
        if self.data_label_mode == "highlight_only" and self.highlight_series_index is None:
            raise ValueError("data_label_mode='highlight_only' requires highlight_series_index.")
        return self


SAMPLE_SERIES_MULTIPLIER: Final[int] = 10


def _chart_sample(num_q: int, num_s: int) -> dict[str, Any]:
    return {
        "chart_type": "column",
        "unit": "億円",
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
    summary_ja="OpenXML 縦棒・横棒・積み上げ棒・折れ線・円グラフ (1〜6カテゴリ・1〜4系列、円グラフは単一系列のみ)・データラベル制御 (all/highlight_only/none)",
    sample_payload=_chart_sample(6, 4),
    extra_sample_payloads=[
        {**_chart_sample(4, 1), "chart_type": "pie", "unit": "%"},
        {
            **_chart_sample(4, 2),
            "chart_type": "line",
            "highlight_series_index": 1,
            "data_label_mode": "highlight_only",
        },
        {
            **_chart_sample(4, 3),
            "chart_type": "stacked_column",
            "highlight_series_index": 2,
            "data_label_mode": "highlight_only",
        },
        {
            **_chart_sample(4, 3),
            "chart_type": "stacked_bar",
            "highlight_series_index": 0,
            "data_label_mode": "none",
        },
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
        {
            "chart_type": "pie",
            "categories": ["A", "B"],
            "series": [{"name": "S1", "values": [1.0, 2.0]}],
            "highlight_series_index": 0,
        },
        {
            "chart_type": "column",
            "categories": ["Q1", "Q2"],
            "series": [
                {"name": "S1", "values": [1.0, 2.0]},
                {"name": "S2", "values": [3.0, 4.0]},
            ],
            "highlight_series_index": 2,
        },
        {
            "chart_type": "column",
            "categories": ["Q1", "Q2"],
            "series": [
                {"name": "S1", "values": [1.0, 2.0]},
                {"name": "S2", "values": [3.0, 4.0]},
            ],
            "data_label_mode": "highlight_only",
        },
    ],
)

UNIT_HEIGHT: Final[Length] = Inches(0.240)
UNIT_GAP: Final[Length] = Inches(0.040)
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
    "secondary_light",
    "text_muted",
    "border",
    "highlight_bg",
)


def render_core_30(slide: Slide, payload: Core30Payload, box: BoundingBox) -> None:
    """Render a native OpenXML chart with optional unit label and highlighted series."""
    if payload.unit:
        unit_box, chart_box = box.split_vertical_top(UNIT_HEIGHT, UNIT_GAP)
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
        chart_box = box

    if payload.highlight_series_index is not None:
        series_colors: tuple[ColorKey, ...] = tuple(
            "accent" if idx == payload.highlight_series_index else key
            for idx, key in enumerate(SERIES_COLOR_KEYS)
        )
    else:
        series_colors = SERIES_COLOR_KEYS

    ShapeBuilder.add_chart(
        slide=slide,
        chart_type=CHART_TYPE_MAP[payload.chart_type],
        box=chart_box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=ChartStyle(
            series_colors=series_colors,
            data_label_mode=payload.data_label_mode,
            highlight_series_index=payload.highlight_series_index,
        ),
    )

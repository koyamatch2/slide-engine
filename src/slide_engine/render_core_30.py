"""Renderer for Native Chart slide (CORE-30)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
    ChartStyle,
    ColorKey,
    DataLabelMode,
    ShapeBuilder,
)
from slide_engine.models import BasePayload, FiniteFloat, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


MAX_CATEGORIES: Final[int] = 6


class ChartSeries(BasePayload):
    """Data series for native charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=1, max_length=MAX_CATEGORIES, description="系列データ数値リスト"
    )


type ChartType = Literal["column", "bar", "stacked_column", "stacked_bar", "line"]


class Core30Payload(BasePayload):
    """Payload for Native OpenXML Chart slide (CORE-30)."""

    chart_type: ChartType = Field(
        description="チャート種別 (column, bar, stacked_column, stacked_bar, line)"
    )
    unit: SafeText | None = Field(
        default=None,
        description="チャート共通単位表記 (億円, %等)",
        json_schema_extra={"quota": [8, 6]},
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=MAX_CATEGORIES, description="X軸カテゴリラベル"
    )
    series: ImmutableSeq[ChartSeries] = Field(
        min_length=1, max_length=4, description="データ系列リスト"
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する系列インデックス (0始まり)",
    )
    data_label_mode: DataLabelMode = Field(
        default="all",
        description="データラベル表示モード (all: 全系列, highlight_only: 強調系列のみ, none: 非表示)",
    )

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Self:
        """Validate series lengths, highlight series index, and data label mode."""
        expected_len = len(self.categories)
        for s in self.series:
            if len(s.values) != expected_len:
                raise ValueError(
                    f"Series '{s.name}' length ({len(s.values)}) != categories ({expected_len})."
                )
        if self.highlight_series_index is not None and self.highlight_series_index >= len(
            self.series
        ):
            raise ValueError(
                f"highlight_series_index ({self.highlight_series_index}) out of bounds."
            )
        if self.data_label_mode == "highlight_only" and self.highlight_series_index is None:
            raise ValueError("data_label_mode='highlight_only' requires highlight_series_index.")
        return self


SAMPLE_SERIES_MULTIPLIER: Final[int] = 1000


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
    summary_ja="OpenXML 縦棒・横棒・積み上げ棒・折れ線グラフ (1〜6カテゴリ・1〜4系列)・データラベル制御 (all/highlight_only/none)",
    sample_payload=_chart_sample(6, 4),
    secondary_sample_payload={
        **_chart_sample(4, 3),
        "chart_type": "line",
        "series": [
            {"name": "事業部 1", "values": [-12.5, 4.5, 18.2, 26.8]},
            {"name": "事業部 2", "values": [-4.0, 8.5, 12.0, 19.5]},
            {"name": "事業部 3", "values": [2.5, 6.0, 9.5, 14.0]},
        ],
        "highlight_series_index": 0,
        "data_label_mode": "highlight_only",
    },
)

CHART_TYPE_MAP: Final[Mapping[ChartType, XL_CHART_TYPE]] = MappingProxyType(
    {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "stacked_column": XL_CHART_TYPE.COLUMN_STACKED,
        "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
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
MUTED_SERIES_COLOR_KEYS: Final[tuple[ColorKey, ...]] = (
    "chart_muted_1",
    "chart_muted_2",
    "chart_muted_3",
)


def render_core_30(slide: Slide, payload: Core30Payload, box: BoundingBox) -> None:
    """Render a native OpenXML chart with optional unit label and highlighted series."""
    chart_box = ShapeBuilder.add_unit_header(slide, box, payload.unit)

    if payload.highlight_series_index is not None:
        muted_iter = iter(MUTED_SERIES_COLOR_KEYS)
        series_colors: tuple[ColorKey, ...] = tuple(
            "accent" if idx == payload.highlight_series_index else next(muted_iter)
            for idx in range(len(payload.series))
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

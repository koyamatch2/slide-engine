"""Renderer for Native Comparison & Trend Chart slide (CORE-30)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
    ChartStyle,
    DataLabelMode,
    ShapeBuilder,
    validate_chart_inputs,
)
from slide_engine.models import (
    BasePayload,
    FiniteFloat,
    ImmutableSeq,
    SafeText,
    StrictModel,
    TemplateSpec,
)

if TYPE_CHECKING:
    from pptx.slide import Slide


MAX_CATEGORIES: Final[int] = 12
MAX_BAR_CATEGORIES: Final[int] = 6
MAX_SERIES: Final[int] = 4
SINGLE_SERIES_COUNT: Final[int] = 1
MAX_ALL_LABELS_POINTS: Final[int] = 12


class ChartSeries(StrictModel):
    """Data series for native charts."""

    name: SafeText = Field(
        description="凡例・系列名 (上限は最大4系列基準のため、1〜2系列時は拡張可)"
    )
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=1, max_length=MAX_CATEGORIES, description="系列データ数値リスト"
    )


type ChartType = Literal["column", "bar", "line"]


class Core30Payload(BasePayload):
    """Payload for Native Comparison & Trend Chart slide (CORE-30)."""

    chart_type: ChartType = Field(
        description="チャート種別 (column: 縦棒, bar: 横棒, line: 折れ線)"
    )
    unit: SafeText | None = Field(
        default=None,
        description="チャート共通単位表記 (億円, %等)",
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=1,
        max_length=MAX_CATEGORIES,
        description="X軸カテゴリラベル (column/line: 1〜12, bar: 1〜6。上限は最大12カテゴリ基準のため、3〜6カテゴリ時は幅比に応じ拡張可)",
    )
    series: ImmutableSeq[ChartSeries] = Field(
        min_length=1, max_length=MAX_SERIES, description="データ系列リスト (1〜4系列)"
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する系列インデックス (0始まり・highlight_category_indexと排他)",
    )
    highlight_category_index: NonNegativeInt | None = Field(
        default=None,
        description="単一系列の縦棒・横棒で強調表示するカテゴリインデックス (0始まり・highlight_series_indexと排他)",
    )
    data_label_mode: DataLabelMode = Field(
        default="all",
        description="データラベル表示モード (all: 全表示 (複数系列時は総データ点数12以下のみ可), highlight_only: 強調対象のみ, none: 非表示。複数系列や7カテゴリ以上ではhighlight_only/none推奨)",
    )

    def build_chart_style(self) -> ChartStyle:
        """Construct validated ChartStyle tokens for this payload."""
        return ChartStyle(
            data_label_mode=self.data_label_mode,
            highlight_series_index=self.highlight_series_index,
            highlight_category_index=self.highlight_category_index,
            unit=self.unit,
        )

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Self:
        """Validate template-specific bounds and shared chart contracts."""
        cat_count = len(self.categories)
        if self.chart_type == "bar" and cat_count > MAX_BAR_CATEGORIES:
            raise ValueError(
                f"Horizontal bar chart allows at most {MAX_BAR_CATEGORIES} categories, got {cat_count}."
            )
        total_points = cat_count * len(self.series)
        if (
            self.data_label_mode == "all"
            and len(self.series) > SINGLE_SERIES_COUNT
            and total_points > MAX_ALL_LABELS_POINTS
        ):
            raise ValueError(
                f"data_label_mode='all' on multi-series charts allows at most {MAX_ALL_LABELS_POINTS} total points, got {total_points}."
            )
        validate_chart_inputs(
            CHART_TYPE_MAP[self.chart_type],
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
        )
        return self


_PRIMARY_SAMPLE: dict[str, Any] = {
    "chart_type": "column",
    "unit": "億円",
    "categories": [f"{m}月" for m in range(1, MAX_CATEGORIES + 1)],
    "series": [
        {
            "name": "主力製品",
            "values": [12.4, 13.1, 14.5, 13.8, 15.2, 16.0, 16.8, 15.9, 17.4, 18.2, 19.1, 20.5],
        },
        {
            "name": "クラウド",
            "values": [5.2, 5.8, 6.4, 7.1, 7.9, 8.6, 9.4, 10.2, 11.1, 12.0, 13.2, 14.5],
        },
        {
            "name": "保守運用",
            "values": [8.1, 8.0, 8.2, 7.9, 8.1, 8.3, 8.0, 7.8, 8.2, 8.1, 8.4, 8.5],
        },
        {
            "name": "新規事業",
            "values": [1.2, 1.5, 1.8, 2.1, 2.4, 2.9, 3.3, 3.8, 4.2, 4.8, 5.5, 6.2],
        },
    ],
    "highlight_series_index": 0,
    "data_label_mode": "none",
}

_SECONDARY_SAMPLE: dict[str, Any] = {
    "chart_type": "line",
    "unit": "%",
    "categories": [str(m) for m in range(1, MAX_CATEGORIES + 1)],
    "series": [
        {
            "name": "自社",
            "values": [-4.2, -1.5, 2.0, 5.4, 7.8, 9.5, 11.2, 12.0, 13.8, 15.6, 16.9, 18.5],
        },
        {
            "name": "A社",
            "values": [3.0, 3.5, 4.1, 4.0, 4.8, 5.2, 6.0, 6.5, 7.1, 7.4, 8.0, 8.6],
        },
        {
            "name": "B社",
            "values": [1.5, 2.0, 2.8, 2.5, 3.2, 3.9, 4.5, 5.1, 5.8, 5.4, 4.9, 5.5],
        },
        {
            "name": "C社",
            "values": [-2.0, -0.8, 0.5, 1.2, 1.8, 2.1, 2.4, 2.9, 3.1, 3.5, 3.8, 4.0],
        },
    ],
    "highlight_series_index": 0,
    "data_label_mode": "highlight_only",
}

_VARIANT_BAR_HIGHLIGHT_ONLY: dict[str, Any] = {
    "chart_type": "bar",
    "unit": "%",
    "categories": ["A案", "B案", "C案", "D案", "E案"],
    "series": [{"name": "増減率", "values": [-3.5, 1.2, 4.8, 8.4, 12.6]}],
    "highlight_category_index": 0,
    "data_label_mode": "highlight_only",
}

_VARIANT_SPARSE_COLUMN: dict[str, Any] = {
    "chart_type": "column",
    "unit": "件",
    "categories": ["Q1", "Q2", "Q3", "Q4"],
    "series": [{"name": "導入数", "values": [120, 185, 240, 310]}],
    "highlight_category_index": 3,
    "data_label_mode": "all",
}

SPEC = TemplateSpec(
    payload_type=Core30Payload,
    supports_takeaway=True,
    description="Native Comparison & Trend Chart",
    summary_ja="OpenXML 縦棒・横棒・折れ線グラフ (縦棒/折れ線1〜12カテゴリ・横棒1〜6カテゴリ・1〜4系列・系列または単一系列カテゴリ強調)",
    sample_payload=_PRIMARY_SAMPLE,
    secondary_sample_payload=_SECONDARY_SAMPLE,
    prompt_rules=(
        "**系列ハイライトとメッセージ整合:** 強調色（単一系列ハイライト）は 1 系列の推移・格差を語る場合のみ使用し、比較しやすいよう強調対象は原則先頭系列（index 0）に配置せよ。リード文で 2 系列以上に言及する場合はハイライトを指定せず、グラデーション配色を用いよ。",
    ),
    variant_payloads=(_VARIANT_BAR_HIGHLIGHT_ONLY, _VARIANT_SPARSE_COLUMN),
    invalid_payloads=(
        {
            **_VARIANT_BAR_HIGHLIGHT_ONLY,
            "categories": [f"項目{i}" for i in range(1, MAX_BAR_CATEGORIES + 2)],
            "series": [
                {"name": "増減率", "values": [float(i) for i in range(MAX_BAR_CATEGORIES + 1)]}
            ],
        },
        {**_PRIMARY_SAMPLE, "data_label_mode": "all"},
        {
            **_VARIANT_SPARSE_COLUMN,
            "series": [{"name": "導入数", "values": [120, 185, 240]}],
        },
    ),
)

CHART_TYPE_MAP: Final[Mapping[ChartType, XL_CHART_TYPE]] = MappingProxyType(
    {
        "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
    }
)


def render_core_30(slide: Slide, payload: Core30Payload, box: BoundingBox) -> None:
    """Render a native OpenXML comparison or trend chart with optional unit header."""
    ShapeBuilder.add_chart(
        slide=slide,
        chart_type=CHART_TYPE_MAP[payload.chart_type],
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=payload.build_chart_style(),
    )

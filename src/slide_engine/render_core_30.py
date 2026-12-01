"""Renderer for Native Clustered Column Chart slide (CORE-30)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import (
    MAX_CHART_SERIES,
    BoundingBox,
    ChartStyle,
    DataLabelMode,
    DecimalPlaces,
    ShapeBuilder,
    validate_chart_inputs,
)
from slide_engine.models import (
    BasePayload,
    FiniteFloat,
    ImmutableSeq,
    SafeText,
    StrictIntLiteral,
    StrictModel,
    TemplateSpec,
)

if TYPE_CHECKING:
    from pptx.slide import Slide


MIN_CATEGORIES: Final[int] = 2
MAX_CATEGORIES: Final[int] = 12
MAX_SPLIT_CATEGORIES: Final[int] = 8
MAX_ALL_LABELS_POINTS: Final[int] = 12
MAX_SPLIT_ALL_LABELS_POINTS: Final[int] = 8


class ChartSeries(StrictModel):
    """Data series for native clustered column charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=MIN_CATEGORIES, max_length=MAX_CATEGORIES, description="系列データ数値リスト"
    )


class Core30Payload(BasePayload):
    """Payload for Native Clustered Column Chart slide (CORE-30)."""

    unit: SafeText | None = Field(
        default=None,
        description="チャート共通単位表記 (億円, 件等)",
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="X軸カテゴリラベル (単体2〜12・分割時2〜8)",
    )
    series: ImmutableSeq[ChartSeries] = Field(
        min_length=1,
        max_length=MAX_CHART_SERIES,
        description=f"データ系列リスト (1〜{MAX_CHART_SERIES}系列)",
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する系列インデックス (0始まり・highlight_category_indexと排他)",
    )
    highlight_category_index: NonNegativeInt | None = Field(
        default=None,
        description="単一系列で強調表示するカテゴリインデックス (0始まり・highlight_series_indexと排他)",
    )
    data_label_mode: DataLabelMode = Field(
        description=(
            f"データラベル表示モード (all: 全表示 [複数系列時は単体{MAX_ALL_LABELS_POINTS}点以下・"
            f"分割{MAX_SPLIT_ALL_LABELS_POINTS}点以下のみ可], highlight_only: 強調対象のみ, none: 非表示)"
        ),
    )
    decimal_places: StrictIntLiteral[DecimalPlaces] | None = Field(
        default=None,
        description="データラベルの固定小数桁数 (0: 整数, 1: 小数第1位, 2: 小数第2位, 省略時は可変表記)",
    )

    def build_chart_style(self) -> ChartStyle:
        """Construct validated ChartStyle tokens for this payload."""
        return ChartStyle(
            data_label_mode=self.data_label_mode,
            highlight_series_index=self.highlight_series_index,
            highlight_category_index=self.highlight_category_index,
            decimal_places=self.decimal_places,
            unit=self.unit,
        )

    def _validate_label_density(self, max_points: int) -> None:
        total_points = len(self.categories) * len(self.series)
        if self.data_label_mode == "all" and len(self.series) > 1 and total_points > max_points:
            raise ValueError(
                f"data_label_mode='all' on multi-series charts allows at most "
                f"{max_points} total points, got {total_points}."
            )

    def validate_split_payload(self) -> None:
        """Restrict category count and multi-series label density in split panes."""
        if len(self.categories) > MAX_SPLIT_CATEGORIES:
            raise ValueError(
                f"Split-pane chart allows at most {MAX_SPLIT_CATEGORIES} categories, "
                f"got {len(self.categories)}."
            )
        self._validate_label_density(MAX_SPLIT_ALL_LABELS_POINTS)

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Self:
        """Validate template-specific bounds and shared chart contracts."""
        validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
        )
        self._validate_label_density(MAX_ALL_LABELS_POINTS)
        return self


_PRIMARY_SAMPLE: dict[str, Any] = {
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
    "decimal_places": 1,
}

_SECONDARY_SAMPLE: dict[str, Any] = {
    "unit": "億円",
    "categories": ["19年", "20年", "21年", "22年", "23年", "24年", "25年", "26年"],
    "series": [
        {
            "name": "首都圏",
            "values": [32.0, 34.5, 37.2, 40.8, 44.1, 48.0, 52.6, 58.2],
        },
        {
            "name": "関西圏",
            "values": [18.5, 19.8, 21.0, 22.8, 24.5, 27.1, 30.0, 33.1],
        },
        {
            "name": "中部圏",
            "values": [10.2, 11.0, 11.8, 12.9, 14.2, 15.8, 17.6, 19.6],
        },
        {
            "name": "九州他",
            "values": [7.5, 8.0, 8.6, 9.4, 10.3, 11.5, 12.9, 14.5],
        },
    ],
    "highlight_series_index": 0,
    "data_label_mode": "highlight_only",
    "decimal_places": 1,
}

_VARIANT_SPARSE_COLUMN: dict[str, Any] = {
    "unit": "億円",
    "categories": ["Q1", "Q2", "Q3", "Q4"],
    "series": [{"name": "営業損益", "values": [-1.8, 0.9, 2.4, 4.6]}],
    "highlight_category_index": 0,
    "data_label_mode": "highlight_only",
    "decimal_places": 1,
}

_VARIANT_GRADIENT_COLUMN: dict[str, Any] = {
    "unit": "億円",
    "categories": ["FY24", "FY25", "FY26"],
    "series": [
        {"name": "クラウド", "values": [28.0, 36.5, 48.2]},
        {"name": "AI支援", "values": [14.2, 19.8, 27.6]},
        {"name": "データ連携", "values": [18.5, 22.0, 26.4]},
        {"name": "保守運用", "values": [35.3, 29.7, 22.8]},
    ],
    "data_label_mode": "all",
    "decimal_places": 1,
}

_VARIANT_SINGLE_HIGHLIGHT_ALL: dict[str, Any] = {
    "unit": "億円",
    "categories": ["Q1", "Q2", "Q3", "Q4"],
    "series": [{"name": "新規ARR", "values": [3.0, 4.5, 5.8, 7.0]}],
    "highlight_category_index": 3,
    "data_label_mode": "all",
    "decimal_places": 1,
}

SPEC = TemplateSpec(
    payload_type=Core30Payload,
    supports_takeaway=True,
    description="Native Clustered Column Chart",
    summary_ja="OpenXML 集合縦棒グラフ (単体2〜12カテゴリ・分割時2〜8カテゴリ・1〜4系列・系列または単一系列カテゴリ強調)",
    sample_payload=_PRIMARY_SAMPLE,
    secondary_sample_payload=_SECONDARY_SAMPLE,
    prompt_rules=(
        "**系列ハイライトとメッセージ整合:** 強調色（単一系列ハイライト）は 1 系列の推移・格差を語る場合のみ使用し、比較しやすいよう強調対象は原則先頭系列（index 0）に配置せよ。リード文で 2 系列以上に言及する場合はハイライトを指定せず、グラデーション配色を用いよ。",
        (
            "**データラベル密度制御:** 複数系列で `data_label_mode='all'` を指定できるのは"
            f"総データ点数（カテゴリ数×系列数）が単体 {MAX_ALL_LABELS_POINTS} 点以下・"
            f"分割 {MAX_SPLIT_ALL_LABELS_POINTS} 点以下の場合のみ（超過時は `highlight_only` または `none` を選択せよ）。"
        ),
        "**チャート種別の選択とX軸短縮表記:** 長い項目名の比較は横棒グラフ、連続推移のトレンド強調は折れ線グラフを選択し、X軸ラベルは `FY26`・`Q4`・`12月` 等の短縮形で統一せよ。",
    ),
    variant_payloads=(
        _VARIANT_SPARSE_COLUMN,
        _VARIANT_GRADIENT_COLUMN,
        _VARIANT_SINGLE_HIGHLIGHT_ALL,
    ),
)


def render_core_30(slide: Slide, payload: Core30Payload, box: BoundingBox) -> None:
    """Render a native OpenXML clustered column chart with optional unit header."""
    ShapeBuilder.add_chart(
        slide=slide,
        chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=payload.build_chart_style(),
    )

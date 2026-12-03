"""Renderer for Native Clustered Horizontal Bar Chart slide (CORE-31)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final, Literal, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import BoundingBox
from slide_engine.core_charts import (
    ChartStyle,
    DecimalPlaces,
    add_chart,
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
MAX_CATEGORIES: Final[int] = 6
MAX_SPLIT_CATEGORIES: Final[int] = 5
MAX_SERIES: Final[int] = 2
MAX_SPLIT_ALL_LABELS_POINTS: Final[int] = 8

type HorizontalBarDataLabelMode = Literal["all", "highlight_only"]


class BarChartSeries(StrictModel):
    """Data series for native clustered horizontal bar charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=MIN_CATEGORIES, max_length=MAX_CATEGORIES, description="系列データ数値リスト"
    )


class Core31Payload(BasePayload):
    """Payload for Native Clustered Horizontal Bar Chart slide (CORE-31)."""

    unit: SafeText | None = Field(
        default=None,
        description="チャート共通単位表記 (%, 億円, 点等)",
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="Y軸項目ラベル (単体2〜6項目・分割時2〜5項目・上から順に表示)",
    )
    series: ImmutableSeq[BarChartSeries] = Field(
        min_length=1,
        max_length=MAX_SERIES,
        description=f"データ系列リスト (1〜{MAX_SERIES}系列)",
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する系列インデックス (0始まり・複数系列時のみ・highlight_category_indexと排他)",
    )
    highlight_category_index: NonNegativeInt | None = Field(
        default=None,
        description="単一系列で強調表示するカテゴリインデックス (0始まり・highlight_series_indexと排他)",
    )
    data_label_mode: HorizontalBarDataLabelMode = Field(
        description=(
            f"データラベル表示モード (all: 全表示 [分割時の複数系列は{MAX_SPLIT_ALL_LABELS_POINTS}点以下のみ可], "
            "highlight_only: 強調対象のみ)"
        ),
    )
    decimal_places: StrictIntLiteral[DecimalPlaces] | None = Field(
        default=None,
        description="データラベルの固定小数桁数 (0: 整数, 1: 小数第1位, 2: 小数第2位, 省略時は最大小数第2位まで自動桁揃え)",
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

    def validate_split_payload(self) -> None:
        """Restrict category count and multi-series label density in split panes."""
        if len(self.categories) > MAX_SPLIT_CATEGORIES:
            raise ValueError(
                f"Split-pane horizontal bar chart allows at most {MAX_SPLIT_CATEGORIES} categories, "
                f"got {len(self.categories)}."
            )
        total_points = len(self.categories) * len(self.series)
        if (
            self.data_label_mode == "all"
            and len(self.series) > 1
            and total_points > MAX_SPLIT_ALL_LABELS_POINTS
        ):
            raise ValueError(
                f"data_label_mode='all' on split-pane multi-series charts allows at most "
                f"{MAX_SPLIT_ALL_LABELS_POINTS} total points, got {total_points}."
            )

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Self:
        """Validate template-specific bounds and shared chart contracts."""
        validate_chart_inputs(
            XL_CHART_TYPE.BAR_CLUSTERED,
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
        )
        return self


_PRIMARY_SAMPLE: dict[str, Any] = {
    "unit": "%",
    "categories": [
        "エンタープライズ直販",
        "パートナー代理店経由",
        "インサイドセールス",
        "デジタルマーケ施策",
        "既存顧客クロスセル",
        "OEM・アライアンス",
    ],
    "series": [
        {"name": "FY26実績", "values": [32.5, 24.0, 18.5, 12.0, 8.0, 5.0]},
        {"name": "FY25実績", "values": [28.0, 23.5, 19.0, 14.5, 9.5, 5.5]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "all",
    "decimal_places": 1,
}

_SECONDARY_SAMPLE: dict[str, Any] = {
    "unit": "%",
    "categories": [
        "クラウド基盤",
        "AI業務支援",
        "データ連携",
        "セキュリティ",
        "保守・運用",
    ],
    "series": [
        {"name": "自社", "values": [44.0, 38.5, 31.2, 27.4, 19.8]},
        {"name": "競合平均", "values": [28.0, 25.0, 23.1, 21.8, 24.1]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "highlight_only",
    "decimal_places": 1,
}

_VARIANT_SINGLE_BAR: dict[str, Any] = {
    "unit": "%",
    "categories": ["A案", "B案", "C案", "D案", "E案"],
    "series": [{"name": "増減率", "values": [12.6, 8.4, 4.8, 1.2, -3.5]}],
    "highlight_category_index": 4,
    "data_label_mode": "all",
    "decimal_places": 1,
}

_VARIANT_DUAL_BAR: dict[str, Any] = {
    "unit": "億円",
    "categories": ["首都圏", "関西圏", "中部圏", "九州・他"],
    "series": [
        {"name": "FY26", "values": [58.2, 33.1, 19.6, 14.5]},
        {"name": "FY25", "values": [49.0, 29.4, 17.2, 12.8]},
    ],
    "data_label_mode": "all",
    "decimal_places": 1,
}

SPEC = TemplateSpec(
    payload_type=Core31Payload,
    supports_takeaway=True,
    description="Native Clustered Horizontal Bar Chart",
    summary_ja=(
        f"OpenXML 集合横棒グラフ (単体{MIN_CATEGORIES}〜{MAX_CATEGORIES}カテゴリ / "
        f"分割時{MIN_CATEGORIES}〜{MAX_SPLIT_CATEGORIES}カテゴリ・1〜{MAX_SERIES}系列・"
        "長項目ラベルのランキング/比較・系列または単一系列カテゴリ強調)"
    ),
    sample_payload=_PRIMARY_SAMPLE,
    secondary_sample_payload=_SECONDARY_SAMPLE,
    prompt_rules=(
        "**ランキング整列・単一系列時の指標名明記:** 時系列以外の項目比較（部門・競合・施策別等）は原則として数値の降順（上から大→小）に並べ替え、1 系列の特定項目を強調する場合は `highlight_category_index` を指定せよ。また単一系列では凡例が非表示となるため、指標名はタイトルまたはリード文に明記せよ。",
        (
            "**データラベル密度制御:** 左右分割時の複数系列で `data_label_mode='all'` を指定できるのは"
            f"総データ点数（カテゴリ数×系列数）が {MAX_SPLIT_ALL_LABELS_POINTS} 点以下の場合のみ"
            "（超過時は `highlight_only` を選択せよ）。"
        ),
        "**単位・精度の整合:** `unit` は原則明示し、省略する場合はタイトルに単位を含めること。また `decimal_places` はリード文の数値表記と有効数字を一致させ、不要な過剰精度を避けること。",
    ),
    variant_payloads=(_VARIANT_SINGLE_BAR, _VARIANT_DUAL_BAR),
)


def render_core_31(slide: Slide, payload: Core31Payload, box: BoundingBox) -> None:
    """Render a native OpenXML clustered horizontal bar chart with optional unit header."""
    add_chart(
        slide=slide,
        chart_type=XL_CHART_TYPE.BAR_CLUSTERED,
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=payload.build_chart_style(),
    )

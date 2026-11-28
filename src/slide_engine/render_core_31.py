"""Renderer for Native Clustered Horizontal Bar Chart slide (CORE-31)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final, Self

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


MAX_CATEGORIES: Final[int] = 6
MAX_SERIES: Final[int] = 3
SINGLE_SERIES_COUNT: Final[int] = 1
MAX_ALL_LABELS_POINTS: Final[int] = 12


class BarChartSeries(StrictModel):
    """Data series for native clustered horizontal bar charts."""

    name: SafeText = Field(
        description="凡例・系列名 (上限は最大3系列基準のため、1〜2系列時は拡張可)"
    )
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=1, max_length=MAX_CATEGORIES, description="系列データ数値リスト"
    )


class Core31Payload(BasePayload):
    """Payload for Native Clustered Horizontal Bar Chart slide (CORE-31)."""

    unit: SafeText | None = Field(
        default=None,
        description="チャート共通単位表記 (%, 億円, 点等)",
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=1,
        max_length=MAX_CATEGORIES,
        description="Y軸項目ラベル (1〜6項目・上から順に表示)",
    )
    series: ImmutableSeq[BarChartSeries] = Field(
        min_length=1, max_length=MAX_SERIES, description="データ系列リスト (1〜3系列)"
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
        default="all",
        description="データラベル表示モード (all: 全表示 [複数系列時は総データ点数12以下のみ可], highlight_only: 強調対象のみ, none: 非表示)",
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
        total_points = len(self.categories) * len(self.series)
        if (
            self.data_label_mode == "all"
            and len(self.series) > SINGLE_SERIES_COUNT
            and total_points > MAX_ALL_LABELS_POINTS
        ):
            raise ValueError(
                f"data_label_mode='all' on multi-series charts allows at most "
                f"{MAX_ALL_LABELS_POINTS} total points, got {total_points}."
            )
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
        {"name": "FY26実績", "values": [42.5, 31.0, 24.8, 18.2, 12.4, 8.6]},
        {"name": "FY25実績", "values": [38.2, 29.5, 22.1, 15.8, 10.2, 7.4]},
        {"name": "業界平均", "values": [28.0, 24.0, 19.5, 16.0, 11.0, 6.5]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "none",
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
        {"name": "競合A社", "values": [31.5, 29.0, 25.4, 24.1, 22.0]},
        {"name": "競合B社", "values": [24.5, 21.0, 20.8, 19.5, 26.2]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "highlight_only",
}

_VARIANT_SINGLE_BAR: dict[str, Any] = {
    "unit": "%",
    "categories": ["A案", "B案", "C案", "D案", "E案"],
    "series": [{"name": "増減率", "values": [-3.5, 1.2, 4.8, 8.4, 12.6]}],
    "highlight_category_index": 0,
    "data_label_mode": "highlight_only",
}

_VARIANT_DUAL_BAR: dict[str, Any] = {
    "unit": "億円",
    "categories": ["首都圏", "関西圏", "中部圏", "九州・他"],
    "series": [
        {"name": "FY26", "values": [58.2, 33.1, 19.6, 14.5]},
        {"name": "FY25", "values": [49.0, 29.4, 17.2, 12.8]},
    ],
    "data_label_mode": "all",
}

SPEC = TemplateSpec(
    payload_type=Core31Payload,
    supports_takeaway=True,
    description="Native Clustered Horizontal Bar Chart",
    summary_ja="OpenXML 集合横棒グラフ (1〜6カテゴリ・1〜3系列・長項目ラベルのランキング/比較・系列または単一系列カテゴリ強調)",
    sample_payload=_PRIMARY_SAMPLE,
    secondary_sample_payload=_SECONDARY_SAMPLE,
    prompt_rules=(
        "**ランキング整列とハイライト整合:** 時系列以外の項目比較（部門・競合・施策別等）は原則として数値の降順（上から大→小）に並べ替え、1 系列の特定項目を強調する場合は `highlight_category_index`、複数系列で 1 系列を主役にする場合は先頭系列（index 0）に `highlight_series_index` を指定せよ。",
        "**異単位混載の禁止:** 単位・桁数が異なる系列の同一チャート混載は厳禁とする（左右分割で別チャートに分離するか、2軸複合グラフが必要な場合は `CORE-50` ガイド枠へ誘導せよ）。",
    ),
    variant_payloads=(_VARIANT_SINGLE_BAR, _VARIANT_DUAL_BAR),
    invalid_payloads=(
        {**_PRIMARY_SAMPLE, "data_label_mode": "all"},
        {
            **_VARIANT_SINGLE_BAR,
            "series": [{"name": "増減率", "values": [-3.5, 1.2]}],
        },
        {**_VARIANT_SINGLE_BAR, "highlight_series_index": 0},
    ),
)


def render_core_31(slide: Slide, payload: Core31Payload, box: BoundingBox) -> None:
    """Render a native OpenXML clustered horizontal bar chart with optional unit header."""
    ShapeBuilder.add_chart(
        slide=slide,
        chart_type=XL_CHART_TYPE.BAR_CLUSTERED,
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=payload.build_chart_style(),
    )

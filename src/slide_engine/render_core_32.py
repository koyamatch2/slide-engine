"""Renderer for Native Line Trend Chart slide (CORE-32)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import BoundingBox
from slide_engine.core_charts import (
    MAX_CHART_SERIES,
    ChartStyle,
    DataLabelMode,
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
MAX_CATEGORIES: Final[int] = 12
MAX_SPLIT_CATEGORIES: Final[int] = 8


class LineChartSeries(StrictModel):
    """Data series for native line trend charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=MIN_CATEGORIES, max_length=MAX_CATEGORIES, description="系列データ数値リスト"
    )


class Core32Payload(BasePayload):
    """Payload for Native Line Trend Chart slide (CORE-32)."""

    subtitle: SafeText | None = Field(
        default=None,
        description="チャート上部の小見出し (左右並列比較時の識別ラベル: 稼働率推移・応答時間推移等)",
    )
    unit: SafeText | None = Field(
        default=None,
        description="チャート共通単位表記 (%, 億円, ms等)",
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="X軸時系列ラベル (単体2〜12・分割時2〜8)",
    )
    series: ImmutableSeq[LineChartSeries] = Field(
        min_length=1,
        max_length=MAX_CHART_SERIES,
        description=f"データ系列リスト (1〜{MAX_CHART_SERIES}系列)",
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する系列インデックス (0始まり・複数系列時のみ)",
    )
    data_label_mode: DataLabelMode = Field(
        description=(
            "データラベル表示モード (all: 全表示 [単一系列のみ可・複数系列時は禁止], "
            "highlight_only: 強調系列のみ, endpoints: 起点・終点のみ (交差回避・推移要約に最適), none: 非表示)"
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
            decimal_places=self.decimal_places,
            unit=self.unit,
            subtitle=self.subtitle,
        )

    def validate_split_payload(self) -> None:
        """Restrict category count in split panes."""
        if len(self.categories) > MAX_SPLIT_CATEGORIES:
            raise ValueError(
                f"Split-pane line chart allows at most {MAX_SPLIT_CATEGORIES} categories, "
                f"got {len(self.categories)}."
            )

    @model_validator(mode="after")
    def validate_chart_integrity(self) -> Self:
        """Validate template-specific bounds and shared chart contracts."""
        validate_chart_inputs(
            XL_CHART_TYPE.LINE_MARKERS,
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
        )
        if self.data_label_mode == "all" and len(self.series) > 1:
            raise ValueError(
                "Multi-series line charts forbid data_label_mode='all'; use 'highlight_only' or 'none'."
            )
        return self


_PRIMARY_SAMPLE: dict[str, Any] = {
    "subtitle": "月次営業利益率推移",
    "unit": "%",
    "categories": [f"{m}月" for m in range(1, MAX_CATEGORIES + 1)],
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
    "data_label_mode": "none",
}

_SECONDARY_SAMPLE: dict[str, Any] = {
    "subtitle": "年次営業利益率推移",
    "unit": "%",
    "categories": ["19年", "20年", "21年", "22年", "23年", "24年", "25年", "26年"],
    "series": [
        {"name": "自社", "values": [2.4, 4.1, 6.3, 8.8, 11.2, 13.5, 16.0, 18.5]},
        {"name": "A社", "values": [4.0, 4.5, 5.0, 5.4, 6.1, 7.0, 7.8, 8.6]},
        {"name": "B社", "values": [2.2, 2.6, 3.0, 3.5, 4.1, 4.8, 5.2, 5.5]},
        {"name": "C社", "values": [-1.2, -0.5, 0.8, 1.6, 2.3, 3.0, 3.6, 4.0]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "highlight_only",
    "decimal_places": 1,
}

_VARIANT_SINGLE_LINE: dict[str, Any] = {
    "unit": "%",
    "categories": ["7月", "8月", "9月", "10月", "11月", "12月"],
    "series": [{"name": "解約率", "values": [3.2, 2.9, 2.5, 2.1, 1.8, 1.4]}],
    "data_label_mode": "all",
    "decimal_places": 1,
}

_VARIANT_MULTI_LINE: dict[str, Any] = {
    "unit": "ms",
    "categories": ["Q1", "Q2", "Q3", "Q4"],
    "series": [
        {"name": "自社API", "values": [48.0, 42.0, 35.0, 28.0]},
        {"name": "A社API", "values": [62.0, 60.0, 58.0, 55.0]},
        {"name": "B社API", "values": [75.0, 71.0, 69.0, 66.0]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "highlight_only",
    "decimal_places": 0,
}

_VARIANT_DENSE_HIGHLIGHT_LINE: dict[str, Any] = {
    "unit": "%",
    "categories": [f"{m}月" for m in range(1, MAX_CATEGORIES + 1)],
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
    "decimal_places": 1,
}

_VARIANT_ENDPOINTS_LINE: dict[str, Any] = {
    "unit": "%",
    "categories": [f"{m}月" for m in range(1, MAX_CATEGORIES + 1)],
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
    "data_label_mode": "endpoints",
    "decimal_places": 1,
}

SPEC = TemplateSpec(
    payload_type=Core32Payload,
    supports_takeaway=True,
    description="Native Line Trend Chart",
    summary_ja="OpenXML マーカー付き折れ線グラフ (単体2〜12カテゴリ・分割時2〜8カテゴリ・1〜4系列・時系列推移/トレンド比較・系列強調)",
    sample_payload=_PRIMARY_SAMPLE,
    secondary_sample_payload=_SECONDARY_SAMPLE,
    prompt_rules=(
        "**複数系列・交差時のラベル密度制御:** 複数系列の折れ線では `data_label_mode='all'` を禁止している。他系列と交差・近接する（下側から追い抜く等）場合は中間点のラベル衝突を防ぐため `endpoints`（起点・終点のみ）または `none` を優先し、`highlight_only` は交差しない強調系列に限定せよ。`none` 使用時は起点・終点や主要変化の数値を `lead` または `takeaway` に明記せよ。",
        "**並列チャート配置時の小見出し明示:** 左右分割で折れ線グラフを並列比較する際は、各ペインに `subtitle` を指定して指標の識別を即座に行えるようにせよ。",
        "**非ゼロ起点軸の注記と期間数に応じた配置選択:** 最小値と最大値の幅が狭くY軸が非ゼロ起点になる場合（例: 99.1%〜99.9%）は、誤読防止のため `footnote` に非ゼロ起点である旨を明記し、`lead` の数値精度を `decimal_places` と一致させよ。また、2〜3期間の少数時点を比較する場合は単体全幅（100%）での折れ線は間のびしやすいため、左右分割ペインへの配置または縦棒グラフを優先せよ。",
    ),
    variant_payloads=(
        _VARIANT_SINGLE_LINE,
        _VARIANT_MULTI_LINE,
        _VARIANT_DENSE_HIGHLIGHT_LINE,
        _VARIANT_ENDPOINTS_LINE,
    ),
)


def render_core_32(slide: Slide, payload: Core32Payload, box: BoundingBox) -> None:
    """Render a native OpenXML line trend chart with markers and optional unit header."""
    add_chart(
        slide=slide,
        chart_type=XL_CHART_TYPE.LINE_MARKERS,
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=payload.build_chart_style(),
    )

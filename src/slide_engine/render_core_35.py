"""Renderer for 100% Stacked Composition Chart slide (CORE-35)."""

from __future__ import annotations

import math
from collections.abc import Mapping
from decimal import Decimal
from fractions import Fraction
from types import MappingProxyType
from typing import TYPE_CHECKING, Annotated, Any, Final, Literal, Self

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


MIN_CATEGORIES: Final[int] = 2
MAX_CATEGORIES: Final[int] = 6
MIN_SERIES: Final[int] = 2
MAX_SERIES: Final[int] = 4
_TOTAL_EPSILON: Final[float] = 1e-9

type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]


class CompositionSeries(StrictModel):
    """Non-negative data series for 100% stacked composition charts."""

    name: SafeText = Field(description="凡例・構成要素名 (上限は最大4系列基準・2〜3系列時は拡張可)")
    values: ImmutableSeq[NonNegativeFiniteFloat] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="カテゴリ別の非負数値リスト (実数・構成比いずれも可、描画時に100%正規化)",
    )


type CompositionChartType = Literal["stacked_column_100", "stacked_bar_100"]
type PercentDecimals = Literal[0, 1]


class Core35Payload(BasePayload):
    """Payload for 100% Stacked Composition Chart slide (CORE-35)."""

    chart_type: CompositionChartType = Field(
        description="構成比チャート種別 (stacked_column_100: 100%縦積み棒, stacked_bar_100: 100%横帯グラフ)"
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="比較軸カテゴリラベル (2〜6項目: 年度・事業部・競合等。上限は最大6項目基準・少数時は拡張可)",
    )
    series: ImmutableSeq[CompositionSeries] = Field(
        min_length=MIN_SERIES,
        max_length=MAX_SERIES,
        description="構成要素系列リスト (2〜4系列)",
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する注力構成要素の系列インデックス (0始まり・両端のみ可・中段不可)",
    )
    data_label_mode: DataLabelMode = Field(
        default="all",
        description="データラベル表示モード (all: 全セグメント, highlight_only: 強調系列のみ, none: 非表示)",
    )
    decimal_places: PercentDecimals = Field(
        default=0,
        description="パーセント表示の小数桁数 (0: '0%', 1: '0.0%')",
    )

    def build_chart_style(self) -> ChartStyle:
        """Construct validated ChartStyle tokens for this payload."""
        return ChartStyle(
            data_label_mode=self.data_label_mode,
            highlight_series_index=self.highlight_series_index,
            percent_decimals=self.decimal_places,
        )

    @model_validator(mode="after")
    def validate_composition_integrity(self) -> Self:
        """Validate shared chart contracts, positive category totals, and edge-only highlight."""
        cat_count = len(self.categories)
        validate_chart_inputs(
            CHART_TYPE_MAP[self.chart_type],
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
        )
        for cat_idx in range(cat_count):
            col_total = sum(s.values[cat_idx] for s in self.series)
            if col_total <= _TOTAL_EPSILON or not math.isfinite(col_total):
                raise ValueError(
                    f"Category '{self.categories[cat_idx]}' total ({col_total:g}) must be > 0."
                )
        if self.highlight_series_index is not None and self.highlight_series_index not in (
            0,
            len(self.series) - 1,
        ):
            raise ValueError(
                f"highlight_series_index ({self.highlight_series_index}) must be 0 or "
                f"{len(self.series) - 1} (baseline-aligned edge series only)."
            )
        return self


_PRIMARY_SAMPLE: dict[str, Any] = {
    "chart_type": "stacked_column_100",
    "categories": ["FY21", "FY22", "FY23", "FY24", "FY25", "FY26"],
    "series": [
        {"name": "クラウド", "values": [12.0, 18.0, 26.0, 35.0, 44.0, 52.0]},
        {"name": "ライセンス", "values": [50.0, 46.0, 42.0, 36.0, 31.0, 26.0]},
        {"name": "保守・運用", "values": [28.0, 26.0, 23.0, 21.0, 18.0, 15.0]},
        {"name": "その他", "values": [10.0, 10.0, 9.0, 8.0, 7.0, 7.0]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "all",
    "decimal_places": 0,
}

_VARIANT_STACKED_BAR_ZERO: dict[str, Any] = {
    "chart_type": "stacked_bar_100",
    "categories": ["第一", "第二", "第三"],
    "series": [
        {"name": "クラウド", "values": [45.6, 58.2, 39.1]},
        {"name": "社内人件", "values": [33.8, 41.8, 30.9]},
        {"name": "外部委託", "values": [20.6, 0.0, 30.0]},
    ],
    "highlight_series_index": 2,
    "data_label_mode": "all",
    "decimal_places": 1,
}

_VARIANT_COLUMN_GRADIENT_NONE: dict[str, Any] = {
    "chart_type": "stacked_column_100",
    "categories": ["大企業", "中堅"],
    "series": [
        {"name": "新規獲得", "values": [38.0, 18.0]},
        {"name": "既存更新", "values": [72.0, 52.0]},
    ],
    "data_label_mode": "none",
    "decimal_places": 0,
}

SPEC = TemplateSpec(
    payload_type=Core35Payload,
    supports_takeaway=True,
    description="100% Stacked Composition Chart",
    summary_ja="100%積み上げ縦棒・横帯グラフ (2〜6カテゴリ × 2〜4系列・構成比自動正規化・両端系列強調・母数注記必須)",
    sample_payload=_PRIMARY_SAMPLE,
    sample_footnote="出典: 社内データ基盤統括部（総売上 億円：FY21 80・22 90・23 100・24 115・25 130・26 150）",
    prompt_rules=(
        "**母数（総数・実数）の明記:** 構成比グラフ単独では分母の増減が隠蔽されるため、原則 `footnote` に各カテゴリの母数（総数・実数）を明記せよ（単体全幅かつ短名時のみカテゴリラベルへ `FY22 (80億)` 形式で1行併記可）。総額推移と構成比の両方が主役の場合は、実数グラフまたは左右分割を選択せよ。",
        "**系列ハイライトとメッセージ整合:** 強調色（単一系列ハイライト）は 1 系列の推移・格差を語る場合のみ使用し、比較しやすいよう強調対象は原則先頭系列（最下段または最左端・両端のみ可）に配置せよ。リード文で 2 系列以上に言及する場合はハイライトを指定せず、グラデーション配色を用いよ。",
        "**極小セグメントの衝突回避:** 5% 未満の極小セグメントが含まれる場合は「その他」へ統合するか、強調系列のみのラベル表示（`highlight_only`）を選択せよ（0% セグメントのラベルは描画時に自動非表示となる）。",
    ),
    variant_payloads=(_VARIANT_STACKED_BAR_ZERO, _VARIANT_COLUMN_GRADIENT_NONE),
    invalid_payloads=(
        {
            **_VARIANT_COLUMN_GRADIENT_NONE,
            "series": [
                {"name": "新規獲得", "values": [0.0, 18.0]},
                {"name": "既存更新", "values": [0.0, 52.0]},
            ],
        },
        {**_PRIMARY_SAMPLE, "highlight_series_index": 1},
    ),
)

CHART_TYPE_MAP: Final[Mapping[CompositionChartType, XL_CHART_TYPE]] = MappingProxyType(
    {
        "stacked_column_100": XL_CHART_TYPE.COLUMN_STACKED_100,
        "stacked_bar_100": XL_CHART_TYPE.BAR_STACKED_100,
    }
)


_PERCENT_SCALES: Final[Mapping[PercentDecimals, int]] = MappingProxyType({0: 100, 1: 1000})


def _normalize_to_ratios(
    series: ImmutableSeq[CompositionSeries],
    category_count: int,
    decimal_places: PercentDecimals,
) -> list[tuple[str, list[float]]]:
    """Normalize each category column to sum to 1.0 using the largest remainder method."""
    scale = _PERCENT_SCALES[decimal_places]
    col_ratios: list[list[float]] = []
    for cat_idx in range(category_count):
        vals = [Fraction(Decimal(str(float(s.values[cat_idx])))) for s in series]
        total = sum(vals, Fraction(0))
        exact = [(v * scale) / total for v in vals]
        units = [math.floor(v) for v in exact]
        deficit = scale - sum(units)
        ranked = sorted(range(len(series)), key=lambda i: (-(exact[i] - units[i]), -exact[i], i))
        for i in ranked[:deficit]:
            units[i] += 1
        col_ratios.append([u / scale for u in units])
    return [
        (s.name, [col_ratios[cat_idx][s_idx] for cat_idx in range(category_count)])
        for s_idx, s in enumerate(series)
    ]


def render_core_35(slide: Slide, payload: Core35Payload, box: BoundingBox) -> None:
    """Render a 100% stacked composition chart with normalized percentage labels."""
    normalized_series = _normalize_to_ratios(
        payload.series, len(payload.categories), payload.decimal_places
    )
    ShapeBuilder.add_chart(
        slide=slide,
        chart_type=CHART_TYPE_MAP[payload.chart_type],
        box=box,
        categories=payload.categories,
        series=normalized_series,
        style=payload.build_chart_style(),
    )

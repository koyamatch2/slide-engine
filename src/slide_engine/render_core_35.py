"""Renderer for 100% Stacked Composition Chart slide (CORE-35)."""

from __future__ import annotations

import math
from collections.abc import Mapping
from decimal import Decimal
from fractions import Fraction
from types import MappingProxyType
from typing import TYPE_CHECKING, Annotated, Any, Final, Literal, Self, get_args

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import (
    MAX_CHART_SERIES,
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
    StrictIntLiteral,
    StrictModel,
    TemplateSpec,
)

if TYPE_CHECKING:
    from pptx.slide import Slide


MIN_CATEGORIES: Final[int] = 2
MAX_CATEGORIES: Final[int] = 6
MAX_SPLIT_CATEGORIES: Final[int] = 4
MIN_SERIES: Final[int] = 2

type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]


class CompositionSeries(StrictModel):
    """Non-negative data series for 100% stacked composition charts."""

    name: SafeText = Field(description="凡例・構成要素名")
    values: ImmutableSeq[NonNegativeFiniteFloat] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="カテゴリ別の非負数値リスト (実数・構成比いずれも可、描画時に100%正規化)",
    )


type PercentDecimals = Literal[0, 1]


class Core35Payload(BasePayload):
    """Payload for 100% Stacked Composition Chart slide (CORE-35)."""

    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="比較軸カテゴリラベル (単体2〜6・分割時2〜4: 年度・事業部・競合等)",
    )
    series: ImmutableSeq[CompositionSeries] = Field(
        min_length=MIN_SERIES,
        max_length=MAX_CHART_SERIES,
        description=f"構成要素系列リスト ({MIN_SERIES}〜{MAX_CHART_SERIES}系列)",
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する注力構成要素の系列インデックス (0始まり・両端のみ可・中段不可)",
    )
    data_label_mode: DataLabelMode = Field(
        description="データラベル表示モード (all: 全セグメント [分割時はdecimal_places=0必須], highlight_only: 強調系列のみ, none: 非表示)",
    )
    decimal_places: StrictIntLiteral[PercentDecimals] = Field(
        default=0,
        description="パーセント表示の小数桁数 (0: '0%', 1: '0.0%' [分割時はdata_label_mode='all'併用不可])",
    )

    def build_chart_style(self) -> ChartStyle:
        """Construct validated ChartStyle tokens for this payload."""
        return ChartStyle(
            data_label_mode=self.data_label_mode,
            highlight_series_index=self.highlight_series_index,
            decimal_places=self.decimal_places,
        )

    def validate_split_payload(self) -> None:
        """Restrict category count and 1-decimal dense labels in split panes."""
        if len(self.categories) > MAX_SPLIT_CATEGORIES:
            raise ValueError(
                f"Split-pane 100% stacked composition chart allows at most {MAX_SPLIT_CATEGORIES} "
                f"categories, got {len(self.categories)}."
            )
        if self.data_label_mode == "all" and self.decimal_places == 1:
            raise ValueError(
                "Split-pane 100% stacked composition chart with data_label_mode='all' "
                "requires decimal_places=0 to prevent label collisions."
            )

    @model_validator(mode="after")
    def validate_composition_integrity(self) -> Self:
        """Validate shared chart contracts, positive category totals, and edge-only highlight."""
        validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_STACKED_100,
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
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

_SECONDARY_SAMPLE: dict[str, Any] = {
    "categories": ["FY23", "FY24", "FY25", "FY26"],
    "series": [
        {"name": "クラウド", "values": [26.0, 35.0, 44.0, 52.0]},
        {"name": "ライセンス", "values": [42.0, 36.0, 31.0, 26.0]},
        {"name": "保守・運用", "values": [23.0, 21.0, 18.0, 15.0]},
        {"name": "その他", "values": [9.0, 8.0, 7.0, 7.0]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "all",
    "decimal_places": 0,
}

_VARIANT_ZERO_SEGMENT: dict[str, Any] = {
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
    summary_ja="100%積み上げ縦棒グラフ (単体2〜6・分割時2〜4カテゴリ × 2〜4系列・構成比自動正規化・両端系列強調・母数注記推奨)",
    sample_payload=_PRIMARY_SAMPLE,
    secondary_sample_payload=_SECONDARY_SAMPLE,
    sample_footnote="出典: 社内データ基盤統括部（総売上推移：FY21 80億〜FY26 150億）",
    prompt_rules=(
        "**母数（総数・実数）の明記:** 構成比グラフ単独では分母の増減が隠蔽されるため、原則 `footnote` に各カテゴリの母数（総数・実数）を明記せよ（単体全幅かつ短名時のみカテゴリラベルへ `FY22 (80億)` 形式で1行併記可）。総額推移と構成比の両方が主役の場合は、実数グラフまたは左右分割を選択せよ。",
        "**系列ハイライトとメッセージ整合:** 強調色（単一系列ハイライト）は 1 系列の推移・格差を語る場合のみ使用し、比較しやすいよう強調対象は原則先頭系列（最下段または最上段・両端のみ可）に配置せよ。リード文で 2 系列以上に言及する場合はハイライトを指定せず、グラデーション配色を用いよ。",
        (
            "**小数桁・極小セグメント・分割時の衝突回避:** `decimal_places` は "
            f"{' / '.join(f'`{d}`' for d in get_args(PercentDecimals.__value__))} のみ指定可（既定 `0`、`2` は不可）。"
            "5% 未満の極小セグメントが含まれる場合は「その他」へ統合するか、強調系列のみのラベル表示（`highlight_only`）を選択せよ（0% セグメントのラベルは描画時に自動非表示となる）。"
            f'左右分割時はカテゴリ最大 {MAX_SPLIT_CATEGORIES} 項目までとし、`data_label_mode="all"` と `decimal_places=1` の併用は禁止（`decimal_places=0` または `highlight_only` / `none` を選択せよ）。'
        ),
    ),
    variant_payloads=(_VARIANT_ZERO_SEGMENT, _VARIANT_COLUMN_GRADIENT_NONE),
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
    """Render a 100% stacked column composition chart with normalized percentage labels."""
    normalized_series = _normalize_to_ratios(
        payload.series, len(payload.categories), payload.decimal_places
    )
    ShapeBuilder.add_chart(
        slide=slide,
        chart_type=XL_CHART_TYPE.COLUMN_STACKED_100,
        box=box,
        categories=payload.categories,
        series=normalized_series,
        style=payload.build_chart_style(),
    )

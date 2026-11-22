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
    ColorKey,
    DataLabelMode,
    ShapeBuilder,
)
from slide_engine.models import BasePayload, FiniteFloat, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


MIN_CATEGORIES: Final[int] = 2
MAX_CATEGORIES: Final[int] = 6
MIN_SERIES: Final[int] = 2
MAX_SERIES: Final[int] = 4
_TOTAL_EPSILON: Final[float] = 1e-9

type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]


class CompositionSeries(BasePayload):
    """Non-negative data series for 100% stacked composition charts."""

    name: SafeText = Field(description="凡例・構成要素名")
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
        description="比較軸カテゴリラベル (2〜6項目: 年度・事業部・競合等。母数は原則footnoteへ記載、単体全幅・短名時のみ 'FY22 (80億)' 形式で1行併記可)",
    )
    series: ImmutableSeq[CompositionSeries] = Field(
        min_length=MIN_SERIES,
        max_length=MAX_SERIES,
        description="構成要素系列リスト (2〜4系列。5%未満の極小セグメントは「その他」へ統合するか data_label_mode='highlight_only' を選択)",
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する注力構成要素の系列インデックス (単一系列論点時のみ指定、原則0=最下段/最左端、両端のみ可・中段不可、2系列以上の論点時はNone)",
    )
    data_label_mode: DataLabelMode = Field(
        default="all",
        description="データラベル表示モード (all: 全セグメント, highlight_only: 強調系列のみ, none: 非表示)",
    )
    decimal_places: PercentDecimals = Field(
        default=0,
        description="パーセント表示の小数桁数 (0: '0%', 1: '0.0%')",
    )

    @model_validator(mode="after")
    def validate_composition_integrity(self) -> Self:
        """Validate series lengths, positive category totals, highlight index, and label mode."""
        cat_count = len(self.categories)
        for s in self.series:
            if len(s.values) != cat_count:
                raise ValueError(
                    f"Series '{s.name}' length ({len(s.values)}) != categories ({cat_count})."
                )
        for cat_idx in range(cat_count):
            col_total = sum(s.values[cat_idx] for s in self.series)
            if col_total <= _TOTAL_EPSILON or not math.isfinite(col_total):
                raise ValueError(
                    f"Category '{self.categories[cat_idx]}' total ({col_total:g}) must be > 0."
                )
        if self.highlight_series_index is not None:
            if self.highlight_series_index >= len(self.series):
                raise ValueError(
                    f"highlight_series_index ({self.highlight_series_index}) out of bounds."
                )
            if self.highlight_series_index not in (0, len(self.series) - 1):
                raise ValueError(
                    f"highlight_series_index ({self.highlight_series_index}) must be 0 or "
                    f"{len(self.series) - 1} (baseline-aligned edge series only)."
                )
        if self.data_label_mode == "highlight_only" and self.highlight_series_index is None:
            raise ValueError("data_label_mode='highlight_only' requires highlight_series_index.")
        return self


_PRIMARY_SAMPLE: dict[str, Any] = {
    "chart_type": "stacked_column_100",
    "categories": ["FY23", "FY24", "FY25", "FY26"],
    "series": [
        {"name": "クラウド", "values": [18.0, 26.0, 35.0, 45.0]},
        {"name": "ライセンス", "values": [52.0, 49.0, 45.0, 38.0]},
        {"name": "保守・運用", "values": [30.0, 25.0, 20.0, 17.0]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "all",
    "decimal_places": 0,
}

_SECONDARY_SAMPLE: dict[str, Any] = {
    "chart_type": "stacked_bar_100",
    "categories": ["全社計", "第一事業部", "第二事業部", "第三事業部"],
    "series": [
        {"name": "クラウド", "values": [45.0, 58.2, 39.1, 28.4]},
        {"name": "ライセンス", "values": [38.0, 26.3, 39.0, 41.6]},
        {"name": "保守・運用", "values": [17.0, 15.5, 21.9, 30.0]},
    ],
    "highlight_series_index": 0,
    "data_label_mode": "all",
    "decimal_places": 1,
}

SPEC = TemplateSpec(
    payload_type=Core35Payload,
    description="100% Stacked Composition Chart",
    summary_ja="100%積み上げ縦棒・横帯グラフ (2〜6カテゴリ × 2〜4系列・構成比自動正規化・両端系列強調・母数注記必須)",
    sample_payload=_PRIMARY_SAMPLE,
    secondary_sample_payload=_SECONDARY_SAMPLE,
)

CHART_TYPE_MAP: Final[Mapping[CompositionChartType, XL_CHART_TYPE]] = MappingProxyType(
    {
        "stacked_column_100": XL_CHART_TYPE.COLUMN_STACKED_100,
        "stacked_bar_100": XL_CHART_TYPE.BAR_STACKED_100,
    }
)
SERIES_COLOR_KEYS: Final[tuple[ColorKey, ...]] = (
    "primary",
    "secondary",
    "secondary_light",
    "secondary_pale",
)
MUTED_SERIES_COLOR_KEYS: Final[tuple[ColorKey, ...]] = (
    "chart_muted_1",
    "chart_muted_2",
    "chart_muted_3",
)


def _resolve_series_colors(payload: Core35Payload) -> tuple[ColorKey, ...]:
    """Resolve color palette tokens for composition segments."""
    if payload.highlight_series_index is not None:
        muted_iter = iter(MUTED_SERIES_COLOR_KEYS)
        return tuple(
            "accent" if idx == payload.highlight_series_index else next(muted_iter)
            for idx in range(len(payload.series))
        )
    return SERIES_COLOR_KEYS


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
        style=ChartStyle(
            series_colors=_resolve_series_colors(payload),
            data_label_mode=payload.data_label_mode,
            highlight_series_index=payload.highlight_series_index,
            percent_decimals=payload.decimal_places,
        ),
    )

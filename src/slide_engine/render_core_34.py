"""Renderer for Native Stacked Column Chart slide (CORE-34)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Annotated, Final, Literal, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import BoundingBox
from slide_engine.core_charts import (
    MAX_CHART_SERIES,
    ChartStyle,
    DecimalPlaces,
    add_chart,
    resolve_label_decimals,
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
    UnitText,
)

if TYPE_CHECKING:
    from pptx.slide import Slide


MIN_CATEGORIES: Final[int] = 2
MAX_CATEGORIES: Final[int] = 6
MAX_SPLIT_CATEGORIES: Final[int] = 4
MIN_SERIES: Final[int] = 2
MAX_SPLIT_ALL_LABELS_POINTS: Final[int] = 12
MAX_SPLIT_ALL_LABELS_DECIMALS: Final[int] = 1

type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]
type StackedColumnDataLabelMode = Literal["all", "highlight_only", "none"]


class StackedColumnSeries(StrictModel):
    """Non-negative data series for native stacked column charts."""

    name: SafeText = Field(description="凡例・積み上げ内訳名")
    values: ImmutableSeq[NonNegativeFiniteFloat] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="カテゴリ別の非負実数リスト (0以上)",
    )


class Core34Payload(BasePayload):
    """Payload for Native Stacked Column Chart slide (CORE-34)."""

    subtitle: SafeText | None = Field(
        default=None,
        description="チャート上部の小見出し (左右並列比較時の識別ラベル: 国内拠点・海外拠点等)",
    )
    unit: UnitText = Field(
        description="チャート共通単位表記 (億円, 件等・必須・括弧不可)",
    )
    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description=f"X軸カテゴリラベル (単体{MIN_CATEGORIES}〜{MAX_CATEGORIES}・分割時{MIN_CATEGORIES}〜{MAX_SPLIT_CATEGORIES})",
    )
    series: ImmutableSeq[StackedColumnSeries] = Field(
        min_length=MIN_SERIES,
        max_length=MAX_CHART_SERIES,
        description=f"積み上げ内訳系列リスト ({MIN_SERIES}〜{MAX_CHART_SERIES}系列・全値0以上)",
    )
    highlight_series_index: NonNegativeInt | None = Field(
        default=None,
        description="強調表示する主役系列インデックス (0始まり・0基準線に接地する先頭系列 index 0 のみ推奨)",
    )
    data_label_mode: StackedColumnDataLabelMode = Field(
        description=(
            f"データラベル表示モード (all: 全セグメント [分割時は{MAX_SPLIT_ALL_LABELS_POINTS}点以下かつ"
            "decimal_places<=1推奨], highlight_only: 強調系列のみ, none: 非表示 [値軸＋補助線のみ])"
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
                f"Split-pane stacked column chart allows at most {MAX_SPLIT_CATEGORIES} "
                f"categories, got {len(self.categories)}."
            )

    def lint_payload(self, *, is_split: bool = False) -> tuple[str, ...]:
        """Warn on non-bottom highlight or dense split-pane all-labels."""
        issues: list[str] = []
        total_points = len(self.categories) * len(self.series)
        if (
            is_split
            and self.data_label_mode == "all"
            and total_points > MAX_SPLIT_ALL_LABELS_POINTS
        ):
            issues.append(
                f"Split-pane stacked column chart with data_label_mode='all' recommends at most "
                f"{MAX_SPLIT_ALL_LABELS_POINTS} total points, got {total_points}."
            )
        effective_decimals = resolve_label_decimals(
            [v for s in self.series for v in s.values],
            self.decimal_places,
        )
        if (
            is_split
            and self.data_label_mode == "all"
            and effective_decimals > MAX_SPLIT_ALL_LABELS_DECIMALS
        ):
            issues.append(
                f"Split-pane stacked column chart with data_label_mode='all' recommends "
                f"effective decimal places <= {MAX_SPLIT_ALL_LABELS_DECIMALS}, got {effective_decimals}."
            )
        if self.highlight_series_index is not None and self.highlight_series_index != 0:
            issues.append(
                f"highlight_series_index ({self.highlight_series_index}) should be 0 "
                "(zero-baseline bottom series only)."
            )
        return tuple(issues)

    @model_validator(mode="after")
    def validate_stacked_integrity(self) -> Self:
        """Validate template-specific bounds and shared stacked chart contracts."""
        validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_STACKED,
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
        )
        return self


SPEC: Final[TemplateSpec] = TemplateSpec(
    payload_type=Core34Payload,
    supports_split=True,
    supports_takeaway=True,
    uses_chart_rules=True,
    description="Native Stacked Column Chart",
    summary_ja=(
        f"OpenXML 実数積み上げ縦棒グラフ (単体{MIN_CATEGORIES}〜{MAX_CATEGORIES}・"
        f"分割時{MIN_CATEGORIES}〜{MAX_SPLIT_CATEGORIES}カテゴリ × {MIN_SERIES}〜{MAX_CHART_SERIES}系列・"
        "総額推移＋内訳実数寄与・先頭系列強調)"
    ),
    prompt_rules=(
        "**他チャートとの使い分け:** 総額の規模推移と内訳の絶対額寄与を同時に示す場合に使用せよ（純粋な構成比変化のみが主役なら 100%積み上げ縦棒、内訳同士の厳密な並列比較が主役なら集合縦棒を選択せよ）。",
        "**全系列の非負制約と先頭系列限定の強調:** 全データは非負（`0`以上）に限定され、かつ少なくとも1カテゴリは正の合計が必要である（負値・赤字やマイナス寄与を含む場合は集合縦棒を選択せよ）。実数積み上げでは各期で合計高が変動し上段系列に共通基準線がないため、主役系列は0基準線から直読できるよう必ず先頭（最下段: `index 0`）に配置し、強調（`highlight_series_index`）は `0` のみとせよ。",
        (
            "**総額スケールの読解・極小セグメント回避・分割時のラベル密度:** 実数積み上げ縦棒では総額規模を示すため、全モードで左値軸と補助線が常時表示される（各期の合計額を厳密に言及する場合は `lead` / `footnote` へ明記せよ）。"
            "`0` セグメントのデータラベルは境界干渉を防ぐため自動非表示となるが、最大列合計の約 5〜7% 未満の極小非ゼロ値ではラベルが上下境界と干渉しやすいため、「その他」への統合または `highlight_only` / `none` の選択を検討せよ。"
            f"左右分割時は `data_label_mode='all'` を {MAX_SPLIT_ALL_LABELS_POINTS} 点以下かつ `decimal_places <= {MAX_SPLIT_ALL_LABELS_DECIMALS}` に抑え、超過時は `highlight_only` または `none` を選択せよ。"
        ),
    ),
)


def render_core_34(slide: Slide, payload: Core34Payload, box: BoundingBox) -> None:
    """Render a native OpenXML stacked column chart showing absolute totals and breakdown."""
    add_chart(
        slide=slide,
        chart_type=XL_CHART_TYPE.COLUMN_STACKED,
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=payload.build_chart_style(),
    )

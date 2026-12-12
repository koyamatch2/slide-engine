"""Renderer for 100% Stacked Composition Chart slide (CORE-35)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Annotated, Final, Literal, Self

from pptx.enum.chart import XL_CHART_TYPE
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import BoundingBox
from slide_engine.core_charts import (
    MAX_CHART_SERIES,
    ChartStyle,
    DataLabelMode,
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

    subtitle: SafeText | None = Field(
        default=None,
        description="チャート上部の小見出し (左右並列比較時の識別ラベル: 国内市場・海外市場等)",
    )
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
        description="データラベル表示モード (all: 全セグメント [分割時はdecimal_places=0必須], highlight_only: 強調系列のみ [0%〜100%値軸・グリッド自動表示], none: 非表示 [0%〜100%値軸・グリッド自動表示])",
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
            subtitle=self.subtitle,
        )

    def validate_split_payload(self) -> None:
        """Restrict category count in split panes."""
        if len(self.categories) > MAX_SPLIT_CATEGORIES:
            raise ValueError(
                f"Split-pane 100% stacked composition chart allows at most {MAX_SPLIT_CATEGORIES} "
                f"categories, got {len(self.categories)}."
            )

    def lint_payload(self, *, is_split: bool = False) -> tuple[str, ...]:
        """Warn on middle-series highlight or dense 1-decimal split-pane all-labels."""
        issues: list[str] = []
        if is_split and self.data_label_mode == "all" and self.decimal_places == 1:
            issues.append(
                "Split-pane 100% stacked composition chart with data_label_mode='all' "
                "recommends decimal_places=0 to prevent label collisions."
            )
        if self.highlight_series_index is not None and self.highlight_series_index not in (
            0,
            len(self.series) - 1,
        ):
            issues.append(
                f"highlight_series_index ({self.highlight_series_index}) should be 0 or "
                f"{len(self.series) - 1} (baseline-aligned edge series only)."
            )
        return tuple(issues)

    @model_validator(mode="after")
    def validate_composition_integrity(self) -> Self:
        """Validate shared chart contracts and positive category totals."""
        validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_STACKED_100,
            self.categories,
            [(s.name, s.values) for s in self.series],
            self.build_chart_style(),
        )
        return self


SPEC = TemplateSpec(
    payload_type=Core35Payload,
    supports_split=True,
    supports_takeaway=True,
    uses_chart_rules=True,
    description="100% Stacked Composition Chart",
    summary_ja="100%積み上げ縦棒グラフ (単体2〜6・分割時2〜4カテゴリ × 2〜4系列・構成比自動正規化・両端系列強調・母数注記推奨)",
    prompt_rules=(
        "**母数（総数・実数）の明記:** 構成比グラフ単独では分母の増減が隠蔽されるため、原則 `footnote` に各カテゴリの母数（総数・実数）を明記せよ（単体全幅かつ短名時のみカテゴリラベルへ `FY22 (80億)` 形式で1行併記可）。総額推移と構成比の両方が主役の場合は、実数グラフまたは左右分割を選択せよ。",
        "**両端系列限定の強調:** 強調対象（`highlight_series_index`）は比較しやすいよう両端系列（先頭 `0` または末尾）のみ指定可（中段系列は不可）。",
        (
            "**小数桁・極小セグメント・並列比較・分割時の制約:** `decimal_places` は "
            "`0` / `1` のみ指定可（既定 `0`、`2` は不可）。"
            "`5%` 未満の極小セグメントはバー枠からのはみ出しを防ぐためラベル自動非表示となる（構成比を明示したい場合は「その他」へ統合するか `lead` / `footnote` に記載せよ）。また `takeaway` 帯併用時はプロット高が圧縮されるため `7%` 未満の極小セグメントを避けよ。端数処理により表示合計が 100% にならない場合がある。"
            "`data_label_mode='none'`（値軸のみ）で特定系列の数値に言及する場合は、0%基準線から直読できるよう主役系列を先頭（下段）に配置せよ。"
            "左右分割時の `data_label_mode='all'` と `decimal_places=1` の併用は禁止（`decimal_places=0` または `highlight_only` / `none` を選択せよ）。"
            "左右分割で複数チャートを並列比較する際は各ペインに `subtitle`（例: `国内市場`・`海外市場`）を付与して比較対象を識別し、2〜3 カテゴリ比較は極太化を避けるため左右分割ペインでの活用を推奨する。"
        ),
    ),
)


def render_core_35(slide: Slide, payload: Core35Payload, box: BoundingBox) -> None:
    """Render a 100% stacked column composition chart with normalized percentage labels."""
    add_chart(
        slide=slide,
        chart_type=XL_CHART_TYPE.COLUMN_STACKED_100,
        box=box,
        categories=payload.categories,
        series=[(s.name, s.values) for s in payload.series],
        style=payload.build_chart_style(),
    )

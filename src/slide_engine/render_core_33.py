"""Renderer for Native Dual-Axis Combo Chart slide (CORE-33)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Final, Self

from pydantic import Field, model_validator

from slide_engine.core_base import BoundingBox
from slide_engine.core_charts import (
    MAX_COMBO_BAR_SERIES,
    ComboBarLabelMode,
    ComboChartStyle,
    ComboLineLabelMode,
    DecimalPlaces,
    add_combo_chart,
    validate_combo_chart_inputs,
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


class ComboSeries(StrictModel):
    """Data series for native dual-axis bar+line combo charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=MIN_CATEGORIES, max_length=MAX_CATEGORIES, description="系列データ数値リスト"
    )


class Core33Payload(BasePayload):
    """Payload for Native Dual-Axis Combo Chart slide (CORE-33)."""

    subtitle: SafeText | None = Field(
        default=None,
        description="チャート上部の小見出し (左右並列比較時の識別ラベル: 国内事業・海外事業等)",
    )
    unit: SafeText = Field(description="左軸（縦棒）の単位表記 (億円, 件等)")
    secondary_unit: SafeText = Field(description="右軸（折れ線）の単位表記 (%, pt等)")
    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description=f"X軸カテゴリラベル (単体{MIN_CATEGORIES}〜{MAX_CATEGORIES}・分割時{MIN_CATEGORIES}〜{MAX_SPLIT_CATEGORIES})",
    )
    bar_series: ImmutableSeq[ComboSeries] = Field(
        min_length=1,
        max_length=MAX_COMBO_BAR_SERIES,
        description=f"左軸・集合縦棒データ系列リスト (1〜{MAX_COMBO_BAR_SERIES}系列)",
    )
    line_series: ImmutableSeq[ComboSeries] = Field(
        min_length=1,
        max_length=1,
        description="右軸・折れ線データ系列リスト (1系列固定)",
    )
    bar_data_label_mode: ComboBarLabelMode = Field(
        description=(
            "棒グラフのデータラベル表示モード (all: 全表示 [分割時は棒1系列のみ可・"
            "line_data_label_mode='all'との併用不可], none: 非表示)"
        ),
    )
    line_data_label_mode: ComboLineLabelMode = Field(
        description=(
            "折れ線グラフのデータラベル表示モード (all: 全表示 [bar_data_label_mode='all'との併用不可], "
            "endpoints: 起点・終点のみ, none: 非表示)"
        ),
    )
    bar_decimal_places: StrictIntLiteral[DecimalPlaces] | None = Field(
        default=None,
        description="棒グラフ・左軸の固定小数桁数 (0: 整数, 1: 小数第1位, 2: 小数第2位, 省略時は自動)",
    )
    line_decimal_places: StrictIntLiteral[DecimalPlaces] | None = Field(
        default=None,
        description="折れ線・右軸の固定小数桁数 (0: 整数, 1: 小数第1位, 2: 小数第2位, 省略時は自動)",
    )

    def build_combo_style(self) -> ComboChartStyle:
        """Construct validated ComboChartStyle tokens for this payload."""
        return ComboChartStyle(
            unit=self.unit,
            secondary_unit=self.secondary_unit,
            bar_data_label_mode=self.bar_data_label_mode,
            line_data_label_mode=self.line_data_label_mode,
            bar_decimal_places=self.bar_decimal_places,
            line_decimal_places=self.line_decimal_places,
            subtitle=self.subtitle,
        )

    def validate_split_payload(self) -> None:
        """Restrict category count and multi-bar label density in split panes."""
        if len(self.categories) > MAX_SPLIT_CATEGORIES:
            raise ValueError(
                f"Split-pane combo chart allows at most {MAX_SPLIT_CATEGORIES} categories, "
                f"got {len(self.categories)}."
            )
        if self.bar_data_label_mode == "all" and len(self.bar_series) > 1:
            raise ValueError(
                "Split-pane combo chart forbids bar_data_label_mode='all' with multiple bar series."
            )

    @model_validator(mode="after")
    def validate_combo_integrity(self) -> Self:
        """Validate template-specific bounds and shared dual-axis combo chart contracts."""
        validate_combo_chart_inputs(
            self.categories,
            [(s.name, s.values) for s in self.bar_series],
            [(s.name, s.values) for s in self.line_series],
            self.build_combo_style(),
        )
        return self


SPEC = TemplateSpec(
    payload_type=Core33Payload,
    supports_split=True,
    supports_narrow_pane=False,
    supports_takeaway=True,
    description="Native Dual-Axis Combo Chart",
    summary_ja=(
        f"OpenXML 2軸複合グラフ (集合縦棒1〜{MAX_COMBO_BAR_SERIES}系列×折れ線1系列・"
        f"単体{MIN_CATEGORIES}〜{MAX_CATEGORIES} / 分割時{MIN_CATEGORIES}〜{MAX_SPLIT_CATEGORIES}カテゴリ・左右異単位並列)"
    ),
    prompt_rules=(
        "**棒・線ラベルの同時全表示禁止:** 棒グラフと折れ線グラフが同一プロット内で重なるため、`bar_data_label_mode='all'` と `line_data_label_mode='all'` の同時指定は禁止している。通常は棒を `none` にして折れ線を `endpoints` または `all` にし、棒の数値を主役にする場合は棒 `all` × 折れ線 `endpoints` または `none` を選択せよ（左右分割時の棒 2 系列は `bar_data_label_mode='none'` 必須）。",
        "**左右単位ヘッダーと対応軸の明示:** `unit`（左軸・棒）と `secondary_unit`（右軸・折れ線）は双方とも必須かつ括弧なしで簡潔に記載せよ（例: `億円`, `%`）。左右軸は誤読防止のため常時表示される。",
        "**並列配置と分割制約:** 40% 狭幅ペインへの配置は禁止している（単体全幅・`50:50`・`60%` 広幅ペインのみ）。左右分割で 2 つの複合グラフを並べる際は各ペインに `subtitle` を付与して比較対象を識別せよ。",
    ),
)


def render_core_33(slide: Slide, payload: Core33Payload, box: BoundingBox) -> None:
    """Render a native OpenXML dual-axis column+line combo chart."""
    add_combo_chart(
        slide=slide,
        box=box,
        categories=payload.categories,
        bar_series=[(s.name, s.values) for s in payload.bar_series],
        line_series=[(s.name, s.values) for s in payload.line_series],
        style=payload.build_combo_style(),
    )

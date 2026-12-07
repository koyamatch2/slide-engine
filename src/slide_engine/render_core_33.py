"""Renderer for Native Dual-Axis Combo Chart slide (CORE-33)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Annotated, Final, Self

from pydantic import Field, model_validator

from slide_engine.core_base import BoundingBox
from slide_engine.core_charts import (
    MAX_COMBO_BAR_SERIES,
    ComboChartStyle,
    ComboDataLabelMode,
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
    UnitText,
)

if TYPE_CHECKING:
    from pptx.slide import Slide


MIN_CATEGORIES: Final[int] = 3
MAX_CATEGORIES: Final[int] = 8
MAX_SPLIT_CATEGORIES: Final[int] = 5

type NonNegativeFiniteFloat = Annotated[FiniteFloat, Field(ge=0.0)]


class ComboBarSeries(StrictModel):
    """Non-negative bar data series for native dual-axis combo charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[NonNegativeFiniteFloat] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="左軸・非負の棒グラフ数値リスト (0以上)",
    )


class ComboLineSeries(StrictModel):
    """Line data series for native dual-axis combo charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[FiniteFloat] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="右軸・折れ線グラフ数値リスト (負値許容)",
    )


class Core33Payload(BasePayload):
    """Payload for Native Dual-Axis Combo Chart slide (CORE-33)."""

    subtitle: SafeText | None = Field(
        default=None,
        description="チャート上部の小見出し (左右並列比較時の識別ラベル: 国内事業・海外事業等)",
    )
    unit: UnitText = Field(description="左軸（縦棒）の単位表記 (億円, 件等・括弧不可)")
    secondary_unit: UnitText = Field(description="右軸（折れ線）の単位表記 (%, pt等・括弧不可)")
    categories: ImmutableSeq[SafeText] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description=f"X軸時系列・順序尺度ラベル (単体{MIN_CATEGORIES}〜{MAX_CATEGORIES}・分割時{MIN_CATEGORIES}〜{MAX_SPLIT_CATEGORIES})",
    )
    bar_series: ImmutableSeq[ComboBarSeries] = Field(
        min_length=1,
        max_length=MAX_COMBO_BAR_SERIES,
        description=f"左軸・集合縦棒データ系列リスト (1〜{MAX_COMBO_BAR_SERIES}系列・全値0以上)",
    )
    line_series: ComboLineSeries = Field(
        description="右軸・折れ線データ系列 (1系列固定・負値許容)",
    )
    data_label_mode: ComboDataLabelMode = Field(
        description=(
            "データラベル表示モード (line_endpoints: 折れ線起点・終点のみ [中間期に負値がある場合は不可], "
            "line_all: 折れ線全点, bar_all: 棒全点 [棒1系列のみ可・折れ線負値時は不可], "
            "none: 非表示 [折れ線負値時は不可])"
        ),
    )
    bar_decimal_places: StrictIntLiteral[DecimalPlaces] | None = Field(
        default=None,
        description="棒グラフのデータラベル固定小数桁数 (0: 整数, 1: 小数第1位, 2: 小数第2位, 省略時は最大小数第2位まで自動桁揃え)",
    )
    line_decimal_places: StrictIntLiteral[DecimalPlaces] | None = Field(
        default=None,
        description="折れ線グラフのデータラベル固定小数桁数 (0: 整数, 1: 小数第1位, 2: 小数第2位, 省略時は最大小数第2位まで自動桁揃え)",
    )

    def build_combo_style(self) -> ComboChartStyle:
        """Construct validated ComboChartStyle tokens for this payload."""
        return ComboChartStyle(
            unit=self.unit,
            secondary_unit=self.secondary_unit,
            data_label_mode=self.data_label_mode,
            bar_decimal_places=self.bar_decimal_places,
            line_decimal_places=self.line_decimal_places,
            subtitle=self.subtitle,
        )

    def validate_split_payload(self) -> None:
        """Restrict category count in split panes."""
        if len(self.categories) > MAX_SPLIT_CATEGORIES:
            raise ValueError(
                f"Split-pane combo chart allows at most {MAX_SPLIT_CATEGORIES} categories, "
                f"got {len(self.categories)}."
            )

    @model_validator(mode="after")
    def validate_combo_integrity(self) -> Self:
        """Validate template-specific bounds and shared dual-axis combo chart contracts."""
        validate_combo_chart_inputs(
            self.categories,
            [(s.name, s.values) for s in self.bar_series],
            (self.line_series.name, self.line_series.values),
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
        "**X軸と2指標の適合条件:** X軸は時系列または順序尺度（期間・段階）に限定し、左軸（棒）と右軸（折れ線）には因果・比率関係（例: 売上×利益率、投資額×ROI）のある2指標のみを組み合わせよ。",
        "**非負・負値制約とラベル制御:** 左軸の棒系列は非負（`0`以上）に限定される。右軸の折れ線は負値を許容するが、負値点には必ずラベル表示が必要である（中間期＝起点・終点以外に負値を含む場合は `data_label_mode='line_all'` 必須、起点・終点のみ負値の場合は `line_all` または `line_endpoints` 必須とし、`none` / `bar_all` を禁止する）。",
        "**ラベルプリセットの使い分けと棒2系列制約:** `data_label_mode` は単一プリセット（`line_endpoints` / `line_all` / `bar_all` / `none`）で指定する。棒グラフが2系列の場合は全幅・分割を問わず `bar_all` を禁止している。通常は `line_endpoints` または `line_all` を用い、棒1系列の数値を主役にする場合のみ `bar_all` を選択せよ。",
        "**左右単位ヘッダーと対応軸の明示:** `unit`（左軸・棒）と `secondary_unit`（右軸・折れ線）は双方とも必須かつ括弧なしで簡潔に記載せよ（例: `億円`, `%`）。左右軸は誤読防止のため色分けして常時表示される。",
        "**並列配置は原則 60:40 解説並列を推奨:** 40% 狭幅ペインへの配置は禁止している（単体全幅・`50:50`・`60%` 広幅ペインのみ）。左右分割は原則 `60%` 複合グラフ × `40%` テキスト解説の構成を推奨し、`50:50` で2つの複合グラフを並列する際は左右4軸が無同期でスケールが異なるため絶対水準の直接比較を避け、各ペインに `subtitle` を付与して比較対象を識別せよ。",
    ),
)


def render_core_33(slide: Slide, payload: Core33Payload, box: BoundingBox) -> None:
    """Render a native OpenXML dual-axis column+line combo chart."""
    add_combo_chart(
        slide=slide,
        box=box,
        categories=payload.categories,
        bar_series=[(s.name, s.values) for s in payload.bar_series],
        line_series=(payload.line_series.name, payload.line_series.values),
        style=payload.build_combo_style(),
    )

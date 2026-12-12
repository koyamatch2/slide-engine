"""Renderer for Native Dual-Axis Combo Chart slide (CORE-33)."""

from __future__ import annotations

import unicodedata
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
    """Non-negative line data series for native dual-axis combo charts."""

    name: SafeText = Field(description="凡例・系列名")
    values: ImmutableSeq[NonNegativeFiniteFloat] = Field(
        min_length=MIN_CATEGORIES,
        max_length=MAX_CATEGORIES,
        description="右軸・非負の折れ線グラフ数値リスト (0以上)",
    )


class Core33Payload(BasePayload):
    """Payload for Native Dual-Axis Combo Chart slide (CORE-33)."""

    subtitle: SafeText | None = Field(
        default=None,
        description="チャート上部の小見出し (複数グラフ配置時の識別ラベル・単一グラフ時は原則省略)",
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
        description="右軸・折れ線データ系列 (1系列固定・全値0以上)",
    )
    data_label_mode: ComboDataLabelMode = Field(
        description=(
            "データラベル表示モード (line_endpoints: 折れ線起点・終点のみ [全構成可], "
            "line_all: 折れ線全点 [棒1系列のみ可])"
        ),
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

    def lint_payload(self, *, is_split: bool = False) -> tuple[str, ...]:
        """Warn on duplicate dual-axis units or multi-bar line_all label density."""
        _ = is_split
        issues: list[str] = []
        norm_left = unicodedata.normalize("NFKC", self.unit).strip().casefold()
        norm_right = unicodedata.normalize("NFKC", self.secondary_unit).strip().casefold()
        if norm_left == norm_right:
            issues.append(
                f"Combo chart unit and secondary_unit should differ, got {self.unit!r} and {self.secondary_unit!r}."
            )
        if len(self.bar_series) > 1 and self.data_label_mode == "line_all":
            issues.append(
                "Combo chart recommends data_label_mode='line_endpoints' when using multiple bar series."
            )
        return tuple(issues)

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
    uses_chart_rules=True,
    description="Native Dual-Axis Combo Chart",
    summary_ja=(
        f"OpenXML 2軸複合グラフ (集合縦棒1〜{MAX_COMBO_BAR_SERIES}系列×折れ線1系列・"
        f"単体{MIN_CATEGORIES}〜{MAX_CATEGORIES} / 分割時{MIN_CATEGORIES}〜{MAX_SPLIT_CATEGORIES}カテゴリ・左右異単位並列)"
    ),
    prompt_rules=(
        "**X軸と2指標の適合条件（右軸0起点・微小変動の2軸化回避）:** X軸は時系列または順序尺度（期間・段階）に限定し、左軸（棒）と右軸（折れ線）には因果・比率関係（例: 売上×利益率、投資額×ROI）のある2指標のみを組み合わせよ。なお左右とも 0 起点固定（4〜5分割同期）のため、95〜99% のような高水準・狭レンジ指標や変化幅がごく小さい指標は平坦に見え2軸化に適さない。有意な比率変動がある場合のみ2軸化せよ。",
        "**全系列の非負制約（負値推移の分離）:** 左軸の棒系列・右軸の折れ線系列ともに非負（`0`以上）に限定される。赤字から黒字への転換や負の成長率など負値を含む推移は、ゼロ線不在による誤読を防ぐため単一軸の折れ線グラフへ分離せよ。",
        "**ラベルプリセットの使い分けと小数桁規律:** 棒グラフの非ゼロ値は棒底辺内側（`INSIDE_BASE`）に自動表示され、`data_label_mode`（`line_endpoints` / `line_all`）は右軸折れ線のデータラベル表示を制御する（`bar_all`・`none` は廃止）。棒 > 0 の期で折れ線が右軸上端の約10%未満を通過すると底辺ラベルと干渉するため、非ゼロ棒上で極端に低い折れ線起点は避けよ。棒グラフが2系列の場合は折れ線ラベルとの干渉を防ぐため `line_endpoints` のみ許可し、`line_all` を禁止している。通常は `line_endpoints` を用い、棒1系列で折れ線の全期推移値を追わせる場合のみ `line_all` を選択せよ。また `line_decimal_places` は原則 `0` または `1` とし、小数第2位（`2`）は特殊指標に限定せよ。",
        "**完全線形従属データの2軸化禁止:** 固定分母の件数と比率（例: 対象40系統中の移行件数×移行率）のように両軸が定数倍で完全一致する実質同一指標の二重描画は禁止する。左右軸にはそれぞれ独立した情報価値を持つ因果・成果関係のある2指標を組み合わせよ。",
        "**集合縦棒2系列時の合算値訴求禁止:** 棒グラフ2系列（集合縦棒）は内訳同士の比較専用であり、合算値はグラフ上に描画されない。全社計などの合算値推移を主軸に語る場合は単一棒系列（1系列）として構成せよ。",
        "**左右異単位・小見出し規律:** `unit`（左軸・棒）と `secondary_unit`（右軸・折れ線）は双方とも必須・括弧なしで簡潔に記載し、必ず異なる単位を指定せよ（同一単位の2軸化は禁止・単一軸グラフを用いること）。`subtitle` は原則省略し、1スライド内に複数グラフを配置するなど識別が必要な場合のみ使用すること（解説要素や図解との左右並列などグラフが1つのみでタイトルと重複する場合は省略し、記載する場合も直下の単位行と重複するため `(左軸)` / `(右軸)` を含めないこと）。",
        "**並列配置は原則 60:40 解説並列（軽量構成のみ 50:50 可）に限定:** 40% 狭幅ペインへの配置は禁止している（単体全幅・`60%` 広幅ペイン・`50:50` のみ）。2軸複合グラフ同士の `50:50` 並列は4軸無同期による誤読を招くため原則禁止し、複数対象の比較は単一軸グラフまたは表へ分離せよ。左右分割は原則 `60%` 複合グラフ × `40%` テキスト解説（または非グラフ要素との並列）とし、`50:50` 解説並列は棒1系列かつ3〜4期の軽量な構成に限り使用せよ。",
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

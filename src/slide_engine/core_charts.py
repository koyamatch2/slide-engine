"""Native OpenXML chart styling, validation, and rendering subsystem."""

from __future__ import annotations

import math
import unicodedata
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from decimal import Decimal
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, get_args

from pptx.chart.plot import BarPlot
from pptx.chart.series import BarSeries, LineSeries
from pptx.enum.chart import (
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
    XL_TICK_LABEL_POSITION,
    XL_TICK_MARK,
)
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length

from slide_engine._ooxml import (
    OoxmlColor,
    build_chart_data,
    configure_d_lbl_xml,
    configure_font,
    disable_point_invert_if_negative,
    pin_category_axis_crosses_max,
    rgb_color,
    set_bar_plot_overlap,
    set_line_style,
    set_solid_fill,
    split_combo_bar_line_chart,
)
from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    has_layout_observers,
    notify_layout,
)

if TYPE_CHECKING:
    from pptx.chart.chart import Chart
    from pptx.slide import Slide

__all__ = [
    "CHART_PROMPT_RULES",
    "MAX_CHART_SERIES",
    "MAX_COMBO_BAR_SERIES",
    "ChartStyle",
    "ComboChartStyle",
    "ComboDataLabelMode",
    "DataLabelMode",
    "DecimalPlaces",
    "add_chart",
    "add_combo_chart",
    "validate_chart_inputs",
    "validate_combo_chart_inputs",
]

# ======================================================================
# Types & Prompt Rules
# ======================================================================

type DataLabelMode = Literal["all", "highlight_only", "endpoints", "none"]
type ComboDataLabelMode = Literal["line_all", "line_endpoints"]
type DecimalPlaces = Literal[0, 1, 2]

_DATA_LABEL_MODES: Final[tuple[str, ...]] = get_args(DataLabelMode.__value__)
_COMBO_DATA_LABEL_MODES: Final[tuple[str, ...]] = get_args(ComboDataLabelMode.__value__)
_DECIMAL_PLACES: Final[tuple[int, ...]] = get_args(DecimalPlaces.__value__)

_LABEL_MODES_DOC: Final[str] = " / ".join(f"`{m}`" for m in _DATA_LABEL_MODES)
_COMBO_LABEL_MODES_DOC: Final[str] = " / ".join(f"`{m}`" for m in _COMBO_DATA_LABEL_MODES)
_DECIMAL_PLACES_DOC: Final[str] = " / ".join(f"`{d}`" for d in _DECIMAL_PLACES)

CHART_PROMPT_RULES: Final[tuple[str, ...]] = (
    "**異単位混載の禁止（単一軸チャート）:** 売上高（億円）と利益率（%）など単位・桁数が異なる系列を単一軸チャートへ混載することは軸スケールが破綻するため厳禁とする（2軸複合グラフで左右軸を分離するか、左右分割等で別チャートに分離せよ）。",
    "**系列名・カテゴリ名の重複禁止:** 同一チャート内の系列名（凡例）およびカテゴリ名は重複させず、すべて一意の名称を付与せよ。",
    (
        "**単位スケーリング・括弧禁止・小数桁の統一:** `0.004` のような微小値が生じる場合は `百万円`・`万円` 等へ単位を繰り下げて有効桁数を確保せよ。"
        "また `%`・`pt` 等の百分率単位は割合小数（例: `0.125`）ではなく百分率実数（例: `12.5`）で渡せ（100%積み上げ棒を除く）。"
        "なお単位指定（単一軸は `unit`、2軸複合は `unit` / `secondary_unit`）はエンジンが自動で `(単位: ...)` や `(左軸: ...)` / `(右軸: ...)` 形式で括弧囲みするため、値自体に `()` / `（）` を含めないこと（例: `%, 連結` や `ms・p95`）。"
        f"また、小数データを含むチャートでは固定小数桁数（単一軸は `decimal_places`、2軸複合は `line_decimal_places`、標準 {_DECIMAL_PLACES_DOC}、テンプレート別制限は各テンプレート規律を参照）を明示指定し、データラベルの小数桁位置を揃えよ。"
    ),
    f"**データラベル表示モードの必須指定とテンプレート固有制約の遵守:** 単一軸チャートでは `data_label_mode`（{_LABEL_MODES_DOC}）を、2軸複合グラフでは `data_label_mode`（{_COMBO_LABEL_MODES_DOC}）を必須指定とする（なお `endpoints` は `highlight_series_index` 指定時は強調系列のみ、未指定時は全系列の起点・終点を表示する）。複数系列・分割時の表示可否や点数上限・構成比正規化等の固有制約は、各テンプレートの追加執筆規律に従うこと。",
    "**系列ハイライトと配色整合:** 単一軸チャートでの強調色（単一系列ハイライト `highlight_series_index`、`highlight_category_index` と排他）は 1 系列の推移・格差を主役にする場合のみ使用し、原則先頭系列（index 0）に配置せよ（2 系列以上に言及する場合はハイライトを指定せずグラデーション配色を用いよ。なお 2軸複合グラフでは折れ線系列に強調色が固定適用される）。",
    "**並列チャート配置時の凡例整合:** `50:50` 等の左右分割で 2 つのチャートを並列配置する際は、プロットエリアの上端高さを揃えるため、可能な限り凡例の有無（両方複数系列、または両方単一系列）を一致させよ。",
    "**横軸ラベルの短縮表記:** 縦棒・折れ線・構成比など横軸カテゴリを持つチャートでは、`FY26`・`Q4`・`12月` 等の短縮形で統一せよ。",
)

# ======================================================================
# Palette & Typography
# ======================================================================

_BORDER_WIDTH_HAIRLINE_PT: Final[float] = 0.5
_CHART_LINE_EMPHASIS_PT: Final[float] = 2.25
_CHART_BASELINE_COLOR: Final[OoxmlColor] = rgb_color(140, 150, 162)
_CHART_SERIES_COLORS: Final[tuple[OoxmlColor, ...]] = (
    SlideMaster.COLORS["primary"],
    SlideMaster.COLORS["secondary"],
    rgb_color(106, 146, 188),
    rgb_color(134, 168, 204),
)
_CHART_TWO_SERIES_COLORS: Final[tuple[OoxmlColor, ...]] = (
    SlideMaster.COLORS["primary"],
    _CHART_SERIES_COLORS[3],
)
_CHART_MUTED_SERIES_COLORS: Final[tuple[OoxmlColor, ...]] = (
    SlideMaster.COLORS["text_muted"],
    rgb_color(136, 146, 158),
    rgb_color(168, 176, 186),
)
MAX_CHART_SERIES: Final[int] = min(len(_CHART_SERIES_COLORS), len(_CHART_MUTED_SERIES_COLORS) + 1)
_DARK_CHART_COLORS: Final[frozenset[OoxmlColor]] = frozenset(
    SlideMaster.COLORS[k] for k in ("primary", "secondary", "accent", "text_muted")
)
_CHART_MARKER_SIZE_EMPHASIS: Final[int] = 7
_CHART_MARKER_SIZE_DEFAULT: Final[int] = 6
_CHART_MARKER_SIZE_MUTED: Final[int] = 5

# ======================================================================
# Single-Axis Profiles & Plot Geometry
# ======================================================================


@dataclass(frozen=True, slots=True)
class _ChartProfile:
    """Chart-type specific layout, axis, and highlight capabilities."""

    label_position: XL_LABEL_POSITION
    zero_baseline: bool = False
    horizontal_bar: bool = False
    is_line: bool = False
    is_stacked: bool = False
    is_stacked_100: bool = False
    supports_category_highlight: bool = False
    supports_endpoints: bool = False


_CHART_PROFILES: Final[Mapping[XL_CHART_TYPE, _ChartProfile]] = MappingProxyType(
    {
        XL_CHART_TYPE.COLUMN_CLUSTERED: _ChartProfile(
            XL_LABEL_POSITION.OUTSIDE_END,
            zero_baseline=True,
            supports_category_highlight=True,
        ),
        XL_CHART_TYPE.BAR_CLUSTERED: _ChartProfile(
            XL_LABEL_POSITION.OUTSIDE_END,
            zero_baseline=True,
            horizontal_bar=True,
            supports_category_highlight=True,
        ),
        XL_CHART_TYPE.LINE_MARKERS: _ChartProfile(
            XL_LABEL_POSITION.ABOVE,
            is_line=True,
            supports_endpoints=True,
        ),
        XL_CHART_TYPE.COLUMN_STACKED: _ChartProfile(
            XL_LABEL_POSITION.CENTER,
            zero_baseline=True,
            is_stacked=True,
        ),
        XL_CHART_TYPE.COLUMN_STACKED_100: _ChartProfile(
            XL_LABEL_POSITION.CENTER,
            is_stacked=True,
            is_stacked_100=True,
        ),
    }
)
_CHART_SINGLE_GAP_WIDTH: Final[int] = 140
_CHART_SPARSE_SINGLE_GAP_WIDTH: Final[int] = 250
_CHART_MULTI_GAP_WIDTH: Final[int] = 80
_CHART_SPARSE_STACKED_GAP_WIDTH: Final[int] = 200
_SINGLE_GAP_BY_CATS: Final[Mapping[int, int]] = MappingProxyType(
    {1: _CHART_SPARSE_SINGLE_GAP_WIDTH, 2: _CHART_SPARSE_SINGLE_GAP_WIDTH}
)
_STACKED_GAP_BY_CATS: Final[Mapping[int, int]] = MappingProxyType(
    {2: _CHART_SPARSE_STACKED_GAP_WIDTH, 3: _CHART_SINGLE_GAP_WIDTH}
)
_CHART_CLUSTER_OVERLAP: Final[int] = -15
_CHART_STACKED_OVERLAP: Final[int] = 100
_MIN_STACKED_SERIES: Final[int] = 2
_MIN_LINE_CATEGORIES: Final[int] = 2

# ======================================================================
# Number Formats & Axis Thresholds
# ======================================================================

_CHART_GENERAL_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {0: "#,##0", 1: "#,##0.0", 2: "#,##0.00"}
)
_CHART_INT_NUMBER_FORMAT: Final[str] = _CHART_GENERAL_FORMATS[0]
_CHART_AUTO_NUMBER_FORMAT: Final[str] = "General"
_CHART_PERCENT_AXIS_FORMAT: Final[str] = "0%"
_CHART_PERCENT_MAJOR_UNIT: Final[float] = 0.2
_CHART_AXIS_COMMA_THRESHOLD: Final[float] = 1000.0
_CHART_AXIS_MIN_INT_SPAN: Final[float] = 10.0
_CHART_AXIS_MIN_DEC1_SPAN: Final[float] = 0.5
_CHART_AXIS_MIN_DEC2_SPAN: Final[float] = 1.0
_MAX_AUTO_DECIMALS: Final[int] = max(_CHART_GENERAL_FORMATS)
_MAX_MAJOR_UNIT_DECIMALS: Final[int] = 4
_STACKED_LABEL_MIN_RATIO: Final[float] = 0.05
_STACKED_TOTAL_EPSILON: Final[float] = 1e-9
_POSITIVE_LABEL_CONDITION: Final[str] = ">0"
_NICE_STEP_REL_TOLERANCE: Final[Decimal] = Decimal("1e-12")


def _hide_unless(condition: str, fmt: str) -> str:
    return f'[{condition}]{fmt};""'


_CHART_PERCENT_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {
        0: _hide_unless(f">={_STACKED_LABEL_MIN_RATIO:g}", "0%"),
        1: _hide_unless(f">={_STACKED_LABEL_MIN_RATIO:g}", "0.0%"),
    }
)

# ======================================================================
# Combo-Specific Constants
# ======================================================================

_COMBO_BAR_COLORS: Final[tuple[OoxmlColor, ...]] = _CHART_TWO_SERIES_COLORS
MAX_COMBO_BAR_SERIES: Final[int] = len(_COMBO_BAR_COLORS)
_COMBO_LINE_COLOR: Final[OoxmlColor] = SlideMaster.COLORS["accent"]
_COMBO_NICE_STEPS: Final[tuple[Decimal, ...]] = (
    Decimal("1"),
    Decimal("2"),
    Decimal("2.5"),
    Decimal("5"),
    Decimal("10"),
)
_COMBO_TICK_DIVISIONS: Final[tuple[int, ...]] = (4, 5)
_COMBO_LINE_HEADROOM: Final[Decimal] = Decimal("1.08")
_COMBO_BAR_HEADROOM: Final[Decimal] = Decimal("1.20")
_COMBO_SINGLE_GAP_BY_CATS: Final[Mapping[int, int]] = MappingProxyType({3: 160, 4: 150})

# ======================================================================
# Layout Observation Ratios
# ======================================================================

_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_COMBO_CAT_WIDTH_RATIO: Final[float] = 0.72
_CHART_HBAR_CAT_WIDTH_RATIO: Final[float] = 0.25
_CHART_LEGEND_WIDTH_RATIO: Final[float] = 0.90
_CHART_LEGEND_ITEM_OVERHEAD: Final[Length] = Inches(0.320)
_CHART_SUBTITLE_UNIT_GAP: Final[Length] = Inches(0.080)
_UNIT_FORBIDDEN_PARENS: Final[frozenset[str]] = frozenset("()（）")


@dataclass(frozen=True, slots=True)
class _UnitHeaderSpec:
    """Visual styling specification for a chart unit header."""

    text: str
    align: PP_ALIGN
    color_key: ColorKey = "text_muted"
    bold: bool = False


def _norm_key(text: str) -> str:
    return unicodedata.normalize("NFKC", text).strip().casefold()


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _validate_optional_text(owner: str, field_name: str, value: str | None) -> None:
    if value is not None:
        _require(
            isinstance(value, str) and bool(value.strip()),
            f"{owner} {field_name} must be a non-empty string when specified, got {value!r}.",
        )


def _validate_unit_text(owner: str, field_name: str, value: str) -> None:
    _require(
        isinstance(value, str) and bool(value.strip()),
        f"{owner} {field_name} must be a non-empty string, got {value!r}.",
    )
    _require(
        not any(ch in _UNIT_FORBIDDEN_PARENS for ch in value),
        f"{owner} {field_name} must not contain parentheses '()' or '（）', got {value!r}.",
    )


def _validate_decimal_places(decimal_places: DecimalPlaces | None) -> None:
    _require(
        decimal_places is None
        or (not isinstance(decimal_places, bool) and decimal_places in _DECIMAL_PLACES),
        f"decimal_places must be None, {', '.join(str(d) for d in _DECIMAL_PLACES[:-1])}, or {_DECIMAL_PLACES[-1]}, got {decimal_places!r}.",
    )


def _chart_color(color: ColorKey | OoxmlColor) -> OoxmlColor:
    return SlideMaster.COLORS[color] if isinstance(color, str) else color


def _contrast_fg_key(color: OoxmlColor) -> ColorKey:
    return "text_light" if color in _DARK_CHART_COLORS else "text_dark"


def _chart_font(
    font: Any,
    color: ColorKey | OoxmlColor,
    *,
    size_pt: float = SlideMaster.FONT_PT_CAPTION,
    bold: bool = False,
) -> None:
    configure_font(
        font,
        size_pt,
        _chart_color(color),
        typefaces=SlideMaster.FONT_TYPEFACES,
        bold=bold,
    )


@dataclass(frozen=True, slots=True)
class ChartStyle:
    """Visual styling tokens for native OpenXML charts."""

    data_label_mode: DataLabelMode = "all"
    highlight_series_index: int | None = None
    highlight_category_index: int | None = None
    decimal_places: DecimalPlaces | None = None
    unit: str | None = None
    subtitle: str | None = None

    def __post_init__(self) -> None:
        _require(
            self.data_label_mode in _DATA_LABEL_MODES,
            f"data_label_mode must be one of {sorted(_DATA_LABEL_MODES)}, got {self.data_label_mode!r}.",
        )
        _validate_optional_text("ChartStyle", "subtitle", self.subtitle)
        if self.unit is not None:
            _validate_unit_text("ChartStyle", "unit", self.unit)
        _require(
            self.highlight_series_index is None or self.highlight_category_index is None,
            "Cannot specify both highlight_series_index and highlight_category_index.",
        )
        for idx in (self.highlight_series_index, self.highlight_category_index):
            if idx is not None:
                _require(
                    not isinstance(idx, bool) and isinstance(idx, int) and idx >= 0,
                    f"Highlight index must be an int >= 0, got {idx!r}.",
                )
        _require(
            self.data_label_mode != "highlight_only"
            or self.highlight_series_index is not None
            or self.highlight_category_index is not None,
            "data_label_mode='highlight_only' requires highlight_series_index or highlight_category_index.",
        )
        _validate_decimal_places(self.decimal_places)


@dataclass(frozen=True, slots=True)
class ComboChartStyle:
    """Visual styling tokens for native OpenXML dual-axis bar+line combo charts."""

    unit: str
    secondary_unit: str
    data_label_mode: ComboDataLabelMode = "line_endpoints"
    line_decimal_places: DecimalPlaces | None = None
    subtitle: str | None = None

    def __post_init__(self) -> None:
        _validate_unit_text("ComboChartStyle", "unit", self.unit)
        _validate_unit_text("ComboChartStyle", "secondary_unit", self.secondary_unit)
        _validate_optional_text("ComboChartStyle", "subtitle", self.subtitle)
        _require(
            self.data_label_mode in _COMBO_DATA_LABEL_MODES,
            f"data_label_mode must be one of {sorted(_COMBO_DATA_LABEL_MODES)}, got {self.data_label_mode!r}.",
        )
        _validate_decimal_places(self.line_decimal_places)


def _resolve_chart_series_colors(series_count: int, style: ChartStyle) -> tuple[OoxmlColor, ...]:
    """Resolve deterministic color palette tokens for chart series based on highlight mode."""
    if style.highlight_series_index is not None:
        muted = iter(_CHART_MUTED_SERIES_COLORS)
        return tuple(
            SlideMaster.COLORS["accent"] if idx == style.highlight_series_index else next(muted)
            for idx in range(series_count)
        )
    if style.highlight_category_index is not None:
        return (SlideMaster.COLORS["text_muted"],)
    if series_count == len(_CHART_TWO_SERIES_COLORS):
        return _CHART_TWO_SERIES_COLORS
    return _CHART_SERIES_COLORS[:series_count]


def _count_decimals(value: float) -> int:
    exp = Decimal(str(value)).normalize().as_tuple().exponent
    return max(0, -exp) if isinstance(exp, int) else 0


def _resolve_axis_number_format(label_decimals: int, eff_min: float, eff_max: float) -> str:
    """Resolve axis tick number format avoiding duplicate integer ticks and comma loss."""
    span = eff_max - eff_min
    if span >= _CHART_AXIS_MIN_INT_SPAN:
        return _CHART_INT_NUMBER_FORMAT
    if label_decimals == _MAX_AUTO_DECIMALS:
        return _CHART_GENERAL_FORMATS[_MAX_AUTO_DECIMALS if span < _CHART_AXIS_MIN_DEC2_SPAN else 1]
    if label_decimals == 1:
        return _CHART_GENERAL_FORMATS[_MAX_AUTO_DECIMALS if span < _CHART_AXIS_MIN_DEC1_SPAN else 1]
    if max(abs(eff_min), abs(eff_max)) >= _CHART_AXIS_COMMA_THRESHOLD:
        return _CHART_INT_NUMBER_FORMAT if span == 0.0 else _CHART_GENERAL_FORMATS[1]
    return _CHART_AUTO_NUMBER_FORMAT


def _resolve_label_decimals(
    all_vals: Sequence[float],
    decimal_places: DecimalPlaces | None,
) -> int:
    """Resolve deterministic decimal places for data labels."""
    if decimal_places is not None:
        return decimal_places
    max_dec = max((_count_decimals(v) for v in all_vals), default=0)
    return min(max_dec, _MAX_AUTO_DECIMALS)


def _resolve_value_axis_format(
    profile: _ChartProfile,
    label_decimals: int,
    *,
    min_val: float,
    max_val: float,
) -> str:
    """Resolve deterministic value-axis tick number format."""
    if profile.is_stacked_100:
        return _CHART_PERCENT_AXIS_FORMAT
    eff_min = min(min_val, 0.0) if profile.zero_baseline else min_val
    eff_max = max(max_val, 0.0) if profile.zero_baseline else max_val
    return _resolve_axis_number_format(label_decimals, eff_min, eff_max)


def _style_category_axis(
    cat_axis: Any,
    profile: _ChartProfile,
    *,
    min_val: float,
    max_val: float,
) -> None:
    """Style category axis ticks, baseline, negative-crossing gridlines, and order."""
    has_negative = min_val < 0.0
    has_positive = max_val > 0.0
    cat_axis.major_tick_mark = cat_axis.minor_tick_mark = XL_TICK_MARK.NONE
    _chart_font(cat_axis.tick_labels.font, "text_dark")
    set_line_style(
        cat_axis.format.line,
        _chart_color("text_muted" if has_negative else _CHART_BASELINE_COLOR),
        SlideMaster.BORDER_WIDTH_THIN_PT,
    )
    cat_axis.has_major_gridlines = profile.horizontal_bar and has_negative and has_positive
    if cat_axis.has_major_gridlines:
        set_line_style(
            cat_axis.major_gridlines.format.line,
            SlideMaster.COLORS["border"],
            _BORDER_WIDTH_HAIRLINE_PT,
        )
    if has_negative:
        cat_axis.tick_label_position = (
            XL_TICK_LABEL_POSITION.HIGH
            if profile.zero_baseline and max_val < 0.0
            else XL_TICK_LABEL_POSITION.LOW
        )
    if profile.horizontal_bar:
        cat_axis.reverse_order = True
        pin_category_axis_crosses_max(cat_axis)


def _style_value_axis_ticks_and_grid(
    val_axis: Any,
    axis_number_format: str,
    *,
    show_gridlines: bool,
    color_key: ColorKey = "text_muted",
) -> None:
    """Apply format, font color, hidden spine, and optional hairline major gridlines."""
    val_axis.visible = True
    val_axis.tick_labels.number_format = axis_number_format
    val_axis.major_tick_mark = val_axis.minor_tick_mark = XL_TICK_MARK.NONE
    _chart_font(val_axis.tick_labels.font, color_key)
    val_axis.format.line.fill.background()
    val_axis.has_major_gridlines = show_gridlines
    if show_gridlines:
        set_line_style(
            val_axis.major_gridlines.format.line,
            SlideMaster.COLORS["border"],
            _BORDER_WIDTH_HAIRLINE_PT,
        )


def _style_value_axis(
    val_axis: Any,
    profile: _ChartProfile,
    style: ChartStyle,
    *,
    min_val: float,
    max_val: float,
    axis_number_format: str,
) -> None:
    """Pin value axis bounds/crossing, hide when redundant, or style visible gridlines."""
    if profile.zero_baseline:
        if min_val >= 0.0:
            val_axis.minimum_scale = 0.0
        elif max_val <= 0.0:
            val_axis.maximum_scale = 0.0
    if (profile.is_stacked_100 and style.data_label_mode != "none") or (
        profile.zero_baseline and not profile.is_stacked and style.data_label_mode == "all"
    ):
        val_axis.tick_labels.number_format = axis_number_format
        val_axis.has_major_gridlines = False
        val_axis.visible = False
        return
    if profile.is_stacked_100:
        val_axis.minimum_scale = 0.0
        val_axis.maximum_scale = 1.0
        val_axis.major_unit = _CHART_PERCENT_MAJOR_UNIT
    _style_value_axis_ticks_and_grid(val_axis, axis_number_format, show_gridlines=True)


def _style_bar_plot_geometry(
    plot: BarPlot,
    series_count: int,
    *,
    single_gap_by_cats: Mapping[int, int] = _SINGLE_GAP_BY_CATS,
    is_stacked: bool = False,
) -> None:
    """Style bar plot gap width and cluster/stacked overlap based on category and series count."""
    cat_count = len(plot.categories)
    if is_stacked:
        plot.gap_width = _STACKED_GAP_BY_CATS.get(cat_count, _CHART_MULTI_GAP_WIDTH)
        set_bar_plot_overlap(plot, _CHART_STACKED_OVERLAP)
    elif series_count == 1:
        plot.gap_width = single_gap_by_cats.get(cat_count, _CHART_SINGLE_GAP_WIDTH)
    else:
        plot.gap_width = _CHART_MULTI_GAP_WIDTH
        set_bar_plot_overlap(plot, _CHART_CLUSTER_OVERLAP)


def _configure_top_legend(chart: Chart) -> None:
    """Configure non-overlapping top legend with standard caption typography."""
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    # False emits <c:overlay val="0"/> (do not overlap plot area).
    chart.legend.include_in_layout = False
    _chart_font(chart.legend.font, "text_dark")


def _style_line_series_appearance(
    series: Any,
    color: OoxmlColor,
    line_w: float,
    marker_size: int,
    *,
    marker_halo: bool = False,
) -> None:
    """Apply circle marker, solid fill/stroke, and straight-segment styling to a line series."""
    if isinstance(series, LineSeries):
        series.smooth = False
    series.marker.style = XL_MARKER_STYLE.CIRCLE
    series.marker.size = marker_size
    set_line_style(series.format.line, color, line_w)
    set_solid_fill(series.marker.format.fill, color)
    border_color = SlideMaster.COLORS["bg_white"] if marker_halo else color
    border_w = (
        SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
        if marker_halo
        else SlideMaster.BORDER_WIDTH_DEFAULT_PT
    )
    set_line_style(series.marker.format.line, border_color, border_w)


def _style_bar_series_fill(series: Any, color: OoxmlColor) -> None:
    if isinstance(series, BarSeries):
        series.invert_if_negative = False
    set_solid_fill(series.format.fill, color)


def _style_chart_series(
    chart: Chart,
    profile: _ChartProfile,
    style: ChartStyle,
    series_colors: tuple[OoxmlColor, ...],
) -> None:
    """Style chart series fills, line weights/markers, and stacked boundaries."""
    for idx, (series, color) in enumerate(zip(chart.series, series_colors, strict=True)):
        if profile.is_line:
            if style.highlight_series_index is None:
                line_w, marker_size = (
                    SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
                    _CHART_MARKER_SIZE_DEFAULT,
                )
            elif idx == style.highlight_series_index:
                line_w, marker_size = _CHART_LINE_EMPHASIS_PT, _CHART_MARKER_SIZE_EMPHASIS
            else:
                line_w, marker_size = SlideMaster.BORDER_WIDTH_DEFAULT_PT, _CHART_MARKER_SIZE_MUTED
            _style_line_series_appearance(series, color, line_w, marker_size)
            continue
        _style_bar_series_fill(series, color)
        if profile.is_stacked:
            set_line_style(
                series.format.line, SlideMaster.COLORS["bg_white"], _BORDER_WIDTH_HAIRLINE_PT
            )
        elif style.highlight_category_index is not None:
            pt = series.points[style.highlight_category_index]
            set_solid_fill(pt.format.fill, SlideMaster.COLORS["accent"])
            disable_point_invert_if_negative(series, style.highlight_category_index)


def _style_point_data_label(
    pt_dl: Any,
    label_pos: XL_LABEL_POSITION,
    number_format: str,
    fg_key: ColorKey,
    *,
    bold: bool = False,
    white_bg: bool = False,
) -> None:
    """Style a single chart data-point label with explicit format, value flag, and optional white fill."""
    pt_dl.position = label_pos
    configure_d_lbl_xml(
        pt_dl,
        number_format=number_format,
        white_color=SlideMaster.COLORS["bg_white"] if white_bg else None,
        show_val=True,
    )
    _chart_font(pt_dl.font, fg_key, size_pt=SlideMaster.FONT_PT_LABEL, bold=bold)


def _apply_series_data_labels(
    ser: Any,
    label_pos: XL_LABEL_POSITION,
    number_format: str,
    fg_key: ColorKey,
    *,
    bold: bool = False,
    white_bg: bool = False,
) -> None:
    """Enable and style series-level data labels with optional white knockout background."""
    dl = ser.data_labels
    dl.show_value = True
    dl.position = label_pos
    dl.number_format = number_format
    _chart_font(dl.font, fg_key, size_pt=SlideMaster.FONT_PT_LABEL, bold=bold)
    if white_bg:
        configure_d_lbl_xml(dl, white_color=SlideMaster.COLORS["bg_white"])


def _resolve_label_fg_key(
    series_color: OoxmlColor,
    *,
    is_stacked: bool,
    is_hl: bool,
    has_highlight: bool,
) -> ColorKey:
    """Resolve contrast-aware data label color token for a series."""
    if is_stacked:
        return _contrast_fg_key(series_color)
    if is_hl:
        return "accent"
    return "text_muted" if has_highlight else "text_dark"


def _apply_endpoint_labels(
    ser: Any,
    label_pos: XL_LABEL_POSITION,
    number_format: str,
    fg_key: ColorKey,
    *,
    bold: bool = False,
) -> None:
    """Show white-backed data labels on start and end points of a single series."""
    ser.data_labels.show_value = False
    ser.data_labels.number_format = number_format
    for pt_idx in (0, len(ser.points) - 1):
        pt_dl = ser.points[pt_idx].data_label
        _style_point_data_label(pt_dl, label_pos, number_format, fg_key, bold=bold, white_bg=True)


def _style_endpoint_labels(
    chart: Chart, style: ChartStyle, label_pos: XL_LABEL_POSITION, number_format: str
) -> None:
    """Show white-backed endpoint labels on the highlighted series, or all series if unhighlighted."""
    hl_ser = style.highlight_series_index
    targets = (hl_ser,) if hl_ser is not None else range(len(chart.series))
    for idx in targets:
        is_hl = idx == hl_ser
        fg_key: ColorKey = "accent" if is_hl else "text_dark"
        _apply_endpoint_labels(chart.series[idx], label_pos, number_format, fg_key, bold=is_hl)


def _style_chart_data_labels(
    chart: Chart,
    profile: _ChartProfile,
    style: ChartStyle,
    series_colors: tuple[OoxmlColor, ...],
    *,
    number_format: str,
) -> None:
    """Apply data label visibility, position, and contrast-aware font styling."""
    chart.plots[0].has_data_labels = False
    if style.data_label_mode == "none":
        return
    label_pos = profile.label_position
    if style.data_label_mode == "endpoints":
        _style_endpoint_labels(chart, style, label_pos, number_format)
        return
    hl_ser, hl_cat = style.highlight_series_index, style.highlight_category_index
    has_highlight = hl_ser is not None or hl_cat is not None
    if style.data_label_mode == "highlight_only" and hl_cat is not None:
        for ser in chart.series:
            ser.data_labels.show_value = False
            ser.data_labels.number_format = number_format
    else:
        target_indices = (
            (hl_ser,)
            if style.data_label_mode == "highlight_only" and hl_ser is not None
            else range(len(chart.series))
        )
        for idx in target_indices:
            is_hl = idx == hl_ser
            fg_key = _resolve_label_fg_key(
                series_colors[idx],
                is_stacked=profile.is_stacked,
                is_hl=is_hl,
                has_highlight=has_highlight,
            )
            _apply_series_data_labels(
                chart.series[idx],
                label_pos,
                number_format,
                fg_key,
                bold=is_hl,
                white_bg=profile.is_line,
            )
    if hl_cat is not None:
        for ser in chart.series:
            _style_point_data_label(
                ser.points[hl_cat].data_label, label_pos, number_format, "accent", bold=True
            )


def _resolve_chart_label_widths(
    box_width: Length,
    profile: _ChartProfile,
    category_count: int,
    series_count: int,
    *,
    cat_width_ratio: float = _CHART_CAT_WIDTH_RATIO,
) -> tuple[Length, Length | None]:
    """Compute and fail-fast validate approximate category and legend label widths."""
    cat_ratio = (
        _CHART_HBAR_CAT_WIDTH_RATIO if profile.horizontal_bar else cat_width_ratio / category_count
    )
    cat_w = round(box_width * cat_ratio)
    _require(
        cat_w >= 1,
        f"Insufficient chart width ({box_width}) for {category_count} category labels.",
    )
    ser_w: Length | None = None
    if series_count > 1:
        avail_w = round(box_width * _CHART_LEGEND_WIDTH_RATIO) - (
            series_count * _CHART_LEGEND_ITEM_OVERHEAD
        )
        ser_w_int = round(avail_w / series_count)
        _require(
            ser_w_int >= 1,
            f"Insufficient chart width ({box_width}) for {series_count} legend items.",
        )
        ser_w = Length(ser_w_int)
    return Length(cat_w), ser_w


def _notify_chart_labels(
    chart_box: BoundingBox,
    categories: Sequence[str],
    series_names: Sequence[str],
    cat_w: Length,
    ser_w: Length | None,
) -> None:
    """Notify active layout observers of approximate chart category and legend label bounding boxes."""
    if not has_layout_observers():
        return
    label_groups: list[tuple[Sequence[str], Length]] = [(categories, cat_w)]
    if ser_w is not None:
        label_groups.append((series_names, ser_w))
    for items, lbl_w in label_groups:
        lbl_box = BoundingBox(chart_box.left, chart_box.top, lbl_w, chart_box.height)
        for text in items:
            notify_layout(
                lbl_box,
                (ParagraphSpec(text, SlideMaster.FONT_PT_CAPTION, max_lines=1, is_heading=True),),
            )


def _validate_stacked_values(
    chart_type: XL_CHART_TYPE, series: Sequence[tuple[str, Sequence[float]]]
) -> None:
    _require(
        len(series) >= _MIN_STACKED_SERIES,
        f"{chart_type.name} requires at least {_MIN_STACKED_SERIES} series, got {len(series)}.",
    )
    _require(
        all(v >= 0.0 for _, values in series for v in values),
        f"{chart_type.name} values must be >= 0.",
    )
    _require(
        all(
            _STACKED_TOTAL_EPSILON < sum(col) < math.inf
            for col in zip(*(values for _, values in series), strict=True)
        ),
        f"Each {chart_type.name} category total must be finite and > 0.",
    )


def _normalize_stacked_100_series(
    series: Sequence[tuple[str, Sequence[float]]],
) -> list[tuple[str, list[float]]]:
    """Normalize each category column to exact unquantized ratios summing to 1.0."""
    col_ratios = [
        [v / total for v in col]
        for col in zip(*(values for _, values in series), strict=True)
        for total in (sum(col),)
    ]
    return [
        (name, [col_ratios[cat_idx][s_idx] for cat_idx in range(len(col_ratios))])
        for s_idx, (name, _) in enumerate(series)
    ]


def _validate_categories_and_series(
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float]]],
) -> None:
    """Validate non-empty category labels, series names, lengths, and finite values."""
    _require(bool(categories), "Chart categories cannot be empty.")
    _require(
        all(isinstance(c, str) and bool(c.strip()) for c in categories),
        "All chart categories must be non-empty strings.",
    )
    _require(
        all(isinstance(name, str) and bool(name.strip()) for name, _ in series),
        "All chart series names must be non-empty strings.",
    )
    _require(
        all(len(values) == len(categories) for _, values in series),
        "All chart series values must match categories length.",
    )
    _require(
        all(
            not isinstance(v, bool) and isinstance(v, (int, float)) and math.isfinite(v)
            for _, values in series
            for v in values
        ),
        "All chart series values must be finite numbers.",
    )
    _require(
        len({_norm_key(c) for c in categories}) == len(categories),
        "Chart categories must be unique.",
    )
    _require(
        len({_norm_key(name) for name, _ in series}) == len(series),
        "Chart series names must be unique.",
    )


def validate_chart_inputs(
    chart_type: XL_CHART_TYPE,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float]]],
    style: ChartStyle,
) -> None:
    """Validate chart dimensions, labels, finite values, and highlight indices fail-fast."""
    _require(
        chart_type in _CHART_PROFILES,
        f"Unsupported chart_type: {chart_type}.",
    )
    _require(
        1 <= len(series) <= MAX_CHART_SERIES,
        f"Chart series count must be between 1 and {MAX_CHART_SERIES}, got {len(series)}.",
    )
    _validate_categories_and_series(categories, series)
    all_vals = [v for _, values in series for v in values]
    _require(math.isfinite(max(all_vals) - min(all_vals)), "Chart value span must be finite.")
    profile = _CHART_PROFILES[chart_type]
    if profile.is_line:
        _require(
            len(categories) >= _MIN_LINE_CATEGORIES,
            f"{chart_type.name} requires at least {_MIN_LINE_CATEGORIES} categories, got {len(categories)}.",
        )
    if profile.is_stacked:
        _validate_stacked_values(chart_type, series)
    if profile.is_stacked_100:
        _require(
            style.unit is None,
            "COLUMN_STACKED_100 forbids ChartStyle.unit (values are normalized to '%').",
        )
        _require(
            style.decimal_places is None or style.decimal_places in _CHART_PERCENT_FORMATS,
            f"COLUMN_STACKED_100 decimal_places must be None, 0, or 1, got {style.decimal_places!r}.",
        )
    if style.highlight_series_index is not None:
        _require(len(series) > 1, "highlight_series_index requires multi-series chart.")
        _require(
            style.highlight_series_index < len(series),
            f"highlight_series_index ({style.highlight_series_index}) out of bounds for {len(series)} series.",
        )
    if style.highlight_category_index is not None:
        _require(len(series) == 1, "highlight_category_index requires single-series chart.")
        _require(
            profile.supports_category_highlight,
            f"highlight_category_index is only supported for clustered column/bar charts, got {chart_type}.",
        )
        _require(
            style.highlight_category_index < len(categories),
            f"highlight_category_index ({style.highlight_category_index}) out of bounds for {len(categories)} categories.",
        )
    if style.data_label_mode == "endpoints":
        _require(
            profile.supports_endpoints,
            f"data_label_mode='endpoints' is only supported for line charts, got {chart_type}.",
        )


def validate_combo_chart_inputs(
    categories: Sequence[str],
    bar_series: Sequence[tuple[str, Sequence[float]]],
    line_series: tuple[str, Sequence[float]],
    style: ComboChartStyle,
) -> None:
    """Validate dual-axis combo chart dimensions, series counts, and label constraints fail-fast."""
    _ = style
    _require(
        1 <= len(bar_series) <= MAX_COMBO_BAR_SERIES,
        f"Combo bar_series count must be between 1 and {MAX_COMBO_BAR_SERIES}, got {len(bar_series)}.",
    )
    _validate_categories_and_series(categories, (*bar_series, line_series))
    _require(
        len(categories) >= _MIN_LINE_CATEGORIES,
        f"Combo chart requires at least {_MIN_LINE_CATEGORIES} categories, got {len(categories)}.",
    )
    _require(
        all(v >= 0.0 for _, values in (*bar_series, line_series) for v in values),
        "Combo bar_series and line_series values must be >= 0.",
    )
    bar_max = max(v for _, values in bar_series for v in values)
    line_max = max(line_series[1])
    _compute_synced_combo_axes(bar_max, line_max)


def _render_chart_headers(
    slide: Slide,
    box: BoundingBox,
    *,
    subtitle: str | None,
    unit_specs: Sequence[_UnitHeaderSpec],
    has_legend: bool,
) -> BoundingBox:
    """Render optional subtitle and 1- or 2-column unit headers above a chart."""
    chart_box = box
    if subtitle:
        sub_gap = (
            _CHART_SUBTITLE_UNIT_GAP
            if unit_specs
            else (Length(0) if has_legend else SlideMaster.UNIT_HEADER_GAP)
        )
        sub_box, chart_box = chart_box.split_vertical_top(SlideMaster.UNIT_HEADER_HEIGHT, sub_gap)
        ShapeBuilder.add_textbox(
            slide,
            sub_box,
            ParagraphSpec(
                subtitle,
                SlideMaster.FONT_PT_BODY,
                "primary",
                bold=True,
                alignment=PP_ALIGN.LEFT,
                is_heading=True,
            ),
        )
    if unit_specs:
        unit_gap = Length(0) if has_legend else SlideMaster.UNIT_HEADER_GAP
        unit_row, chart_box = chart_box.split_vertical_top(SlideMaster.UNIT_HEADER_HEIGHT, unit_gap)
        pane_boxes = (
            (unit_row,)
            if len(unit_specs) == 1
            else unit_row.split_horizontal_weights((1,) * len(unit_specs), SlideMaster.GRID_GAP)
        )
        for pane_box, spec in zip(pane_boxes, unit_specs, strict=True):
            ShapeBuilder.add_textbox(
                slide,
                pane_box,
                ParagraphSpec(
                    spec.text,
                    SlideMaster.FONT_PT_CAPTION,
                    spec.color_key,
                    bold=spec.bold,
                    alignment=spec.align,
                    max_lines=1,
                ),
            )
    return chart_box


def _create_chart(
    slide: Slide, chart_type: XL_CHART_TYPE, box: BoundingBox, chart_data: Any
) -> Chart:
    frame: Any = slide.shapes.add_chart(
        chart_type, box.left, box.top, box.width, box.height, chart_data
    )
    chart: Chart = frame.chart
    chart.has_title = False
    _chart_font(chart.font, "text_dark")
    return chart


def add_chart(
    slide: Slide,
    chart_type: XL_CHART_TYPE,
    box: BoundingBox,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float]]],
    style: ChartStyle,
) -> None:
    """Add styled OpenXML chart and notify label observers."""
    validate_chart_inputs(chart_type, categories, series, style)
    series_colors = _resolve_chart_series_colors(len(series), style)
    profile = _CHART_PROFILES[chart_type]
    cat_w, ser_w = _resolve_chart_label_widths(box.width, profile, len(categories), len(series))
    all_vals = [v for _, values in series for v in values]
    min_val, max_val = min(all_vals), max(all_vals)
    axis_max_val = (
        max(sum(col) for col in zip(*(values for _, values in series), strict=True))
        if profile.is_stacked and not profile.is_stacked_100
        else max_val
    )
    unit_specs = (_UnitHeaderSpec(f"(単位: {style.unit})", PP_ALIGN.LEFT),) if style.unit else ()
    chart_box = _render_chart_headers(
        slide,
        box,
        subtitle=style.subtitle,
        unit_specs=unit_specs,
        has_legend=len(series) > 1,
    )
    label_decimals = _resolve_label_decimals(all_vals, style.decimal_places)
    number_format = (
        _CHART_PERCENT_FORMATS[0 if style.decimal_places is None else style.decimal_places]
        if profile.is_stacked_100
        else _CHART_GENERAL_FORMATS[label_decimals]
    )
    label_number_format = (
        _hide_unless(_POSITIVE_LABEL_CONDITION, number_format)
        if profile.is_stacked and not profile.is_stacked_100
        else number_format
    )
    axis_number_format = _resolve_value_axis_format(
        profile, label_decimals, min_val=min_val, max_val=axis_max_val
    )
    plot_series = _normalize_stacked_100_series(series) if profile.is_stacked_100 else series
    chart_data = build_chart_data(
        categories, [(name, values, number_format) for name, values in plot_series]
    )
    chart = _create_chart(slide, chart_type, chart_box, chart_data)
    _style_category_axis(chart.category_axis, profile, min_val=min_val, max_val=axis_max_val)
    _style_value_axis(
        chart.value_axis,
        profile,
        style,
        min_val=min_val,
        max_val=axis_max_val,
        axis_number_format=axis_number_format,
    )
    if isinstance(plot := chart.plots[0], BarPlot):
        _style_bar_plot_geometry(plot, len(chart.series), is_stacked=profile.is_stacked)
    if len(chart.series) > 1:
        _configure_top_legend(chart)
    else:
        chart.has_legend = False
    _style_chart_series(chart, profile, style, series_colors)
    _style_chart_data_labels(
        chart, profile, style, series_colors, number_format=label_number_format
    )
    _notify_chart_labels(chart_box, categories, [name for name, _ in series], cat_w, ser_w)


def _nice_axis_step(max_val: float, headroom: Decimal, divisions: int) -> tuple[float, float]:
    """Compute a deterministic nice (maximum_scale, major_unit) pair for non-negative values."""
    if max_val <= 0.0:
        return float(divisions), 1.0
    target_max = Decimal(str(max_val)) * headroom
    raw_step = target_max / divisions
    mag = Decimal(10) ** raw_step.adjusted()
    threshold = raw_step * (Decimal(1) - _NICE_STEP_REL_TOLERANCE)
    mult = next((m for m in _COMBO_NICE_STEPS if m * mag >= threshold), _COMBO_NICE_STEPS[-1])
    step_dec = mult * mag
    top_dec = step_dec * divisions
    clean_step, clean_top = float(step_dec), float(top_dec)
    _require(
        clean_step > 0.0
        and clean_top > 0.0
        and math.isfinite(clean_top)
        and clean_top / divisions > 0.0,
        f"Combo chart value ({max_val!r}) exceeds representable axis scale.",
    )
    return clean_top, clean_step


def _compute_synced_combo_axes(
    bar_max: float, line_max: float
) -> tuple[float, float, float, float]:
    """Select synchronized 4- or 5-division axis bounds balancing fill ratio and label headroom."""
    candidates: list[tuple[float, int, float, float, float, float]] = []
    for divisions in _COMBO_TICK_DIVISIONS:
        bar_top, bar_unit = _nice_axis_step(bar_max, _COMBO_BAR_HEADROOM, divisions)
        line_top, line_unit = _nice_axis_step(line_max, _COMBO_LINE_HEADROOM, divisions)
        fill = (bar_max / bar_top if bar_max > 0.0 else 1.0) + (
            line_max / line_top if line_max > 0.0 else 1.0
        )
        candidates.append((fill, divisions, bar_top, bar_unit, line_top, line_unit))
    best = max(candidates, key=lambda c: (c[0], c[1]))
    return best[2], best[3], best[4], best[5]


def _format_for_major_unit(major_unit: float) -> str:
    """Resolve axis tick number format from the decimal precision of major_unit."""
    decimals = _count_decimals(major_unit)
    if decimals <= _MAX_AUTO_DECIMALS:
        return _CHART_GENERAL_FORMATS[decimals]
    if decimals <= _MAX_MAJOR_UNIT_DECIMALS:
        return f"#,##0.{'0' * decimals}"
    return _CHART_AUTO_NUMBER_FORMAT


def _style_combo_axes(
    chart: Chart,
    val_axes: tuple[Any, Any],
    bar_bounds: tuple[float, float],
    axis_scales: tuple[float, float, float, float],
) -> None:
    """Style shared category axis and synchronized primary/secondary value axes of a combo chart."""
    bar_min, bar_max = bar_bounds
    bar_top, bar_unit, line_top, line_unit = axis_scales
    val_ax_1, val_ax_2 = val_axes

    col_profile = _CHART_PROFILES[XL_CHART_TYPE.COLUMN_CLUSTERED]
    _style_category_axis(chart.category_axis, col_profile, min_val=bar_min, max_val=bar_max)
    axis_specs: tuple[tuple[Any, float, float, bool, ColorKey], ...] = (
        (val_ax_1, bar_top, bar_unit, True, "primary"),
        (val_ax_2, line_top, line_unit, False, "accent"),
    )
    for val_ax, ax_top, ax_unit, show_grid, color_key in axis_specs:
        val_ax.minimum_scale = 0.0
        val_ax.maximum_scale = ax_top
        val_ax.major_unit = ax_unit
        _style_value_axis_ticks_and_grid(
            val_ax,
            _format_for_major_unit(ax_unit),
            show_gridlines=show_grid,
            color_key=color_key,
        )


def _style_combo_series_and_labels(
    chart: Chart,
    style: ComboChartStyle,
    *,
    bar_dl_fmt: str,
    line_dl_fmt: str,
) -> None:
    """Style bar/line series colors, markers, and independent data labels."""
    bar_plot, line_plot = chart.plots[0], chart.plots[1]
    bar_plot.has_data_labels = False
    line_plot.has_data_labels = False

    if isinstance(bar_plot, BarPlot):
        _style_bar_plot_geometry(
            bar_plot, len(bar_plot.series), single_gap_by_cats=_COMBO_SINGLE_GAP_BY_CATS
        )
    _configure_top_legend(chart)

    bar_cond_fmt = _hide_unless(_POSITIVE_LABEL_CONDITION, bar_dl_fmt)
    for ser, color in zip(bar_plot.series, _COMBO_BAR_COLORS[: len(bar_plot.series)], strict=True):
        _style_bar_series_fill(ser, color)
        _apply_series_data_labels(
            ser, XL_LABEL_POSITION.INSIDE_BASE, bar_cond_fmt, _contrast_fg_key(color)
        )

    line_ser = line_plot.series[0]
    _style_line_series_appearance(
        line_ser,
        _COMBO_LINE_COLOR,
        _CHART_LINE_EMPHASIS_PT,
        _CHART_MARKER_SIZE_EMPHASIS,
        marker_halo=True,
    )
    line_pos = _CHART_PROFILES[XL_CHART_TYPE.LINE_MARKERS].label_position
    if style.data_label_mode == "line_all":
        _apply_series_data_labels(
            line_ser, line_pos, line_dl_fmt, "accent", bold=True, white_bg=True
        )
    elif style.data_label_mode == "line_endpoints":
        _apply_endpoint_labels(line_ser, line_pos, line_dl_fmt, "accent", bold=True)


def add_combo_chart(
    slide: Slide,
    box: BoundingBox,
    categories: Sequence[str],
    bar_series: Sequence[tuple[str, Sequence[float]]],
    line_series: tuple[str, Sequence[float]],
    style: ComboChartStyle,
) -> None:
    """Add styled native OpenXML dual-axis bar+line combo chart and notify label observers."""
    validate_combo_chart_inputs(categories, bar_series, line_series, style)
    line_name, line_vals_seq = line_series
    series_names = [*(name for name, _ in bar_series), line_name]
    cat_w, ser_w = _resolve_chart_label_widths(
        box.width,
        _CHART_PROFILES[XL_CHART_TYPE.COLUMN_CLUSTERED],
        len(categories),
        len(series_names),
        cat_width_ratio=_CHART_COMBO_CAT_WIDTH_RATIO,
    )
    chart_box = _render_chart_headers(
        slide,
        box,
        subtitle=style.subtitle,
        unit_specs=(
            _UnitHeaderSpec(f"(左軸: {style.unit})", PP_ALIGN.LEFT, "primary", bold=True),
            _UnitHeaderSpec(f"(右軸: {style.secondary_unit})", PP_ALIGN.RIGHT, "accent", bold=True),
        ),
        has_legend=True,
    )

    bar_vals = [v for _, values in bar_series for v in values]
    line_vals = list(line_vals_seq)
    bar_min, bar_max = min(bar_vals), max(bar_vals)
    bar_dl_fmt = _CHART_GENERAL_FORMATS[_resolve_label_decimals(bar_vals, None)]
    line_dl_fmt = _CHART_GENERAL_FORMATS[
        _resolve_label_decimals(line_vals, style.line_decimal_places)
    ]
    axis_scales = _compute_synced_combo_axes(bar_max, max(line_vals))

    chart_data = build_chart_data(
        categories,
        [
            *((name, values, bar_dl_fmt) for name, values in bar_series),
            (line_name, line_vals_seq, line_dl_fmt),
        ],
    )
    chart = _create_chart(slide, XL_CHART_TYPE.COLUMN_CLUSTERED, chart_box, chart_data)
    val_axes = split_combo_bar_line_chart(chart, len(bar_series))
    _style_combo_axes(chart, val_axes, (bar_min, bar_max), axis_scales)
    _style_combo_series_and_labels(chart, style, bar_dl_fmt=bar_dl_fmt, line_dl_fmt=line_dl_fmt)
    _notify_chart_labels(chart_box, categories, series_names, cat_w, ser_w)

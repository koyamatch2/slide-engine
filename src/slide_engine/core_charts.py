"""Native OpenXML chart styling, validation, and rendering subsystem."""

from __future__ import annotations

import math
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from decimal import Decimal
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, get_args

from pptx.chart.plot import BarPlot
from pptx.chart.series import BarSeries
from pptx.enum.chart import (
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
    XL_TICK_LABEL_POSITION,
    XL_TICK_MARK,
)
from pptx.enum.text import PP_ALIGN
from pptx.util import Length

from slide_engine._ooxml import (
    OoxmlColor,
    apply_d_lbl_white_bg,
    build_chart_data,
    configure_font,
    configure_point_d_lbl_xml,
    disable_point_invert_if_negative,
    pin_value_axis_crosses_max,
    rgb_color,
    set_bar_plot_overlap,
    set_line_style,
    set_solid_fill,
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
    "MAX_CHART_SERIES",
    "ChartStyle",
    "DataLabelMode",
    "DecimalPlaces",
    "add_chart",
    "validate_chart_inputs",
]

type DataLabelMode = Literal["all", "highlight_only", "endpoints", "none"]
type DecimalPlaces = Literal[0, 1, 2]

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
# Chart Profiles & Plot Geometry
# ======================================================================


@dataclass(frozen=True, slots=True)
class _ChartProfile:
    """Chart-type specific layout, axis, and highlight capabilities."""

    label_position: XL_LABEL_POSITION
    zero_baseline: bool = False
    horizontal_bar: bool = False
    is_line: bool = False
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
        XL_CHART_TYPE.COLUMN_STACKED_100: _ChartProfile(
            XL_LABEL_POSITION.CENTER,
            is_stacked_100=True,
        ),
    }
)
_CHART_SINGLE_GAP_WIDTH: Final[int] = 140
_CHART_SPARSE_SINGLE_GAP_WIDTH: Final[int] = 250
_CHART_MULTI_GAP_WIDTH: Final[int] = 80
_CHART_SPARSE_STACKED_GAP_WIDTH: Final[int] = 200
_STACKED_GAP_BY_CATS: Final[Mapping[int, int]] = MappingProxyType(
    {2: _CHART_SPARSE_STACKED_GAP_WIDTH, 3: _CHART_SINGLE_GAP_WIDTH}
)
_CHART_SPARSE_MAX_CATS: Final[int] = 2
_CHART_CLUSTER_OVERLAP: Final[int] = -15

# ======================================================================
# Number Formats & Axis Thresholds
# ======================================================================

_CHART_INT_NUMBER_FORMAT: Final[str] = "#,##0"
_CHART_AUTO_NUMBER_FORMAT: Final[str] = "General"
_CHART_PERCENT_AXIS_FORMAT: Final[str] = "0%"
_CHART_PERCENT_MAJOR_UNIT: Final[float] = 0.2
_CHART_AXIS_COMMA_THRESHOLD: Final[float] = 1000.0
_CHART_AXIS_MIN_INT_SPAN: Final[float] = 10.0
_CHART_AXIS_MIN_DEC1_SPAN: Final[float] = 0.5
_CHART_AXIS_MAX_DEC1_SPAN: Final[float] = 5.0
_CHART_GENERAL_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {0: "#,##0", 1: "#,##0.0", 2: "#,##0.00"}
)
_MAX_AUTO_DECIMALS: Final[int] = max(_CHART_GENERAL_FORMATS)
_CHART_PERCENT_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {0: '[>=0.05]0%;""', 1: '[>=0.05]0.0%;""'}
)
_DATA_LABEL_MODES: Final[frozenset[str]] = frozenset(get_args(DataLabelMode.__value__))
_STACKED_TOTAL_EPSILON: Final[float] = 1e-9

# ======================================================================
# Layout Observation Ratios
# ======================================================================

_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_HBAR_CAT_WIDTH_RATIO: Final[float] = 0.25
_CHART_SER_WIDTH_RATIO: Final[float] = 0.80


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _chart_color(color: ColorKey | OoxmlColor) -> OoxmlColor:
    return SlideMaster.COLORS[color] if isinstance(color, str) else color


def _chart_font(font: Any, color: ColorKey | OoxmlColor, *, bold: bool = False) -> None:
    configure_font(
        font,
        SlideMaster.FONT_PT_CAPTION,
        _chart_color(color),
        typefaces=SlideMaster.FONT_TYPEFACES,
        bold=bold,
    )


def _label_font(font: Any, fg_key: ColorKey, *, bold: bool = False) -> None:
    configure_font(
        font,
        SlideMaster.FONT_PT_LABEL,
        SlideMaster.COLORS[fg_key],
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
        for field_name, val in (("unit", self.unit), ("subtitle", self.subtitle)):
            if val is not None:
                _require(
                    isinstance(val, str) and bool(val.strip()),
                    f"ChartStyle {field_name} must be a non-empty string when specified, got {val!r}.",
                )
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
        _require(
            self.decimal_places is None
            or (
                not isinstance(self.decimal_places, bool)
                and self.decimal_places in _CHART_GENERAL_FORMATS
            ),
            f"decimal_places must be None, 0, 1, or 2, got {self.decimal_places!r}.",
        )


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
    return _CHART_SERIES_COLORS[:series_count]


def _resolve_chart_number_formats(
    profile: _ChartProfile,
    all_vals: Sequence[float],
    style: ChartStyle,
    *,
    min_val: float,
    max_val: float,
) -> tuple[str, str]:
    """Resolve deterministic (data_label_format, axis_format) strings for a chart."""
    if profile.is_stacked_100:
        percent_decimals = 0 if style.decimal_places is None else style.decimal_places
        return _CHART_PERCENT_FORMATS[percent_decimals], _CHART_PERCENT_AXIS_FORMAT

    if style.decimal_places is not None:
        base_fmt = _CHART_GENERAL_FORMATS[style.decimal_places]
    elif all(float(v).is_integer() for v in all_vals):
        base_fmt = _CHART_INT_NUMBER_FORMAT
    else:
        exps = [
            -exp
            for v in all_vals
            if isinstance(exp := Decimal(str(v)).normalize().as_tuple().exponent, int)
        ]
        max_dec = max([0, *exps])
        base_fmt = _CHART_GENERAL_FORMATS[min(max_dec, _MAX_AUTO_DECIMALS)]

    if profile.zero_baseline:
        eff_min, eff_max = min(min_val, 0.0), max(max_val, 0.0)
    else:
        eff_min, eff_max = min_val, max_val
    span = eff_max - eff_min
    if (
        max(abs(eff_min), abs(eff_max)) >= _CHART_AXIS_COMMA_THRESHOLD
        and span >= _CHART_AXIS_MIN_INT_SPAN
    ):
        axis_fmt = _CHART_INT_NUMBER_FORMAT
    elif (
        base_fmt == _CHART_GENERAL_FORMATS[1]
        and _CHART_AXIS_MIN_DEC1_SPAN <= span < _CHART_AXIS_MAX_DEC1_SPAN
    ):
        axis_fmt = _CHART_GENERAL_FORMATS[1]
    else:
        axis_fmt = _CHART_AUTO_NUMBER_FORMAT
    return base_fmt, axis_fmt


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
    has_negative = min_val < 0.0
    has_positive = max_val > 0.0
    if profile.horizontal_bar:
        pin_value_axis_crosses_max(val_axis)
    if profile.zero_baseline:
        if has_positive and not has_negative:
            val_axis.minimum_scale = 0.0
        elif has_negative and not has_positive:
            val_axis.maximum_scale = 0.0
    val_axis.tick_labels.number_format = axis_number_format
    if (profile.is_stacked_100 and style.data_label_mode != "none") or (
        profile.zero_baseline and style.data_label_mode == "all"
    ):
        val_axis.has_major_gridlines = False
        val_axis.visible = False
        return
    if profile.is_stacked_100:
        val_axis.minimum_scale = 0.0
        val_axis.maximum_scale = 1.0
        val_axis.major_unit = _CHART_PERCENT_MAJOR_UNIT
    val_axis.major_tick_mark = val_axis.minor_tick_mark = XL_TICK_MARK.NONE
    _chart_font(val_axis.tick_labels.font, "text_muted")
    val_axis.format.line.fill.background()
    val_axis.has_major_gridlines = True
    set_line_style(
        val_axis.major_gridlines.format.line,
        SlideMaster.COLORS["border"],
        _BORDER_WIDTH_HAIRLINE_PT,
    )


def _style_chart_plot(chart: Chart, profile: _ChartProfile) -> None:
    """Style bar plot gap/overlap and top legend placement."""
    if isinstance(plot := chart.plots[0], BarPlot):
        is_sparse = len(plot.categories) <= _CHART_SPARSE_MAX_CATS
        if not profile.is_stacked_100:
            plot.gap_width = (
                (_CHART_SPARSE_SINGLE_GAP_WIDTH if is_sparse else _CHART_SINGLE_GAP_WIDTH)
                if len(chart.series) == 1
                else _CHART_MULTI_GAP_WIDTH
            )
            if len(chart.series) > 1:
                set_bar_plot_overlap(plot, _CHART_CLUSTER_OVERLAP)
        else:
            plot.gap_width = _STACKED_GAP_BY_CATS.get(len(plot.categories), _CHART_MULTI_GAP_WIDTH)
    chart.has_legend = len(chart.series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        # False emits <c:overlay val="0"/> (do not overlap plot area).
        chart.legend.include_in_layout = False
        _chart_font(chart.legend.font, "text_dark")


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
            series.marker.style = XL_MARKER_STYLE.CIRCLE
            series.marker.size = marker_size
            set_line_style(series.format.line, color, line_w)
            set_solid_fill(series.marker.format.fill, color)
            set_line_style(series.marker.format.line, color, SlideMaster.BORDER_WIDTH_DEFAULT_PT)
            continue
        if isinstance(series, BarSeries):
            series.invert_if_negative = False
        set_solid_fill(series.format.fill, color)
        if profile.is_stacked_100:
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
    configure_point_d_lbl_xml(
        pt_dl,
        number_format,
        white_color=SlideMaster.COLORS["bg_white"] if white_bg else None,
    )
    _label_font(pt_dl.font, fg_key, bold=bold)


def _style_endpoint_data_labels(
    chart: Chart,
    style: ChartStyle,
    label_pos: XL_LABEL_POSITION,
    *,
    number_format: str,
) -> None:
    """Show white-backed data labels on start and end points of targeted line series."""
    targets = (
        (style.highlight_series_index,)
        if style.highlight_series_index is not None
        else range(len(chart.series))
    )
    for idx in targets:
        ser = chart.series[idx]
        ser.data_labels.show_value = False
        ser.data_labels.number_format = number_format
        is_hl = idx == style.highlight_series_index
        fg_key: ColorKey = "accent" if is_hl else "text_dark"
        for pt_idx in (0, len(ser.points) - 1):
            _style_point_data_label(
                ser.points[pt_idx].data_label,
                label_pos,
                number_format,
                fg_key,
                bold=is_hl,
                white_bg=True,
            )


def _resolve_label_fg_key(
    series_color: OoxmlColor,
    *,
    is_stacked: bool,
    is_hl: bool,
    has_highlight: bool,
) -> ColorKey:
    """Resolve contrast-aware data label color token for a series."""
    if is_stacked:
        return "text_light" if series_color in _DARK_CHART_COLORS else "text_dark"
    if is_hl:
        return "accent"
    return "text_muted" if has_highlight else "text_dark"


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
        _style_endpoint_data_labels(chart, style, label_pos, number_format=number_format)
        return
    has_highlight = (
        style.highlight_series_index is not None or style.highlight_category_index is not None
    )
    target_indices: Sequence[int] = ()
    if style.data_label_mode == "highlight_only" and style.highlight_category_index is not None:
        ser_dls = chart.series[0].data_labels
        ser_dls.show_value = False
        ser_dls.number_format = number_format
    elif style.data_label_mode == "all":
        target_indices = range(len(chart.series))
    elif (hl_idx := style.highlight_series_index) is not None:
        target_indices = (hl_idx,)

    for idx in target_indices:
        is_hl = style.data_label_mode == "highlight_only" or idx == style.highlight_series_index
        fg_key = _resolve_label_fg_key(
            series_colors[idx],
            is_stacked=profile.is_stacked_100,
            is_hl=is_hl,
            has_highlight=has_highlight,
        )
        dl = chart.series[idx].data_labels
        dl.show_value = True
        dl.position = label_pos
        dl.number_format = number_format
        _label_font(dl.font, fg_key, bold=is_hl)
        if profile.is_line:
            apply_d_lbl_white_bg(dl, SlideMaster.COLORS["bg_white"])
    if style.highlight_category_index is not None:
        _style_point_data_label(
            chart.series[0].points[style.highlight_category_index].data_label,
            label_pos,
            number_format,
            "accent",
            bold=True,
        )


def _notify_chart_labels(
    chart_box: BoundingBox,
    profile: _ChartProfile,
    categories: Sequence[str],
    series_names: Sequence[str],
) -> None:
    """Notify active layout observers of approximate chart category and legend label bounding boxes.

    OpenXML auto-layout computes actual plot bounds at render time, so conservative width ratios
    approximate label bounds.
    """
    if not has_layout_observers():
        return
    cat_ratio = (
        _CHART_HBAR_CAT_WIDTH_RATIO
        if profile.horizontal_bar
        else _CHART_CAT_WIDTH_RATIO / len(categories)
    )
    cat_w = Length(round(chart_box.width * cat_ratio))
    label_groups: list[tuple[Sequence[str], Length]] = [(categories, cat_w)]
    if len(series_names) > 1:
        ser_w = Length(round((chart_box.width * _CHART_SER_WIDTH_RATIO) / len(series_names)))
        label_groups.append((series_names, ser_w))
    for items, lbl_w in label_groups:
        lbl_box = BoundingBox(chart_box.left, chart_box.top, lbl_w, chart_box.height)
        for text in items:
            notify_layout(
                lbl_box, (ParagraphSpec(text, SlideMaster.FONT_PT_CAPTION, is_heading=True),)
            )


def _validate_stacked_100(series: Sequence[tuple[str, Sequence[float]]]) -> None:
    _require(
        all(v >= 0.0 for _, values in series for v in values),
        "COLUMN_STACKED_100 values must be >= 0.",
    )
    _require(
        all(
            _STACKED_TOTAL_EPSILON < sum(col) < math.inf
            for col in zip(*(values for _, values in series), strict=True)
        ),
        "Each COLUMN_STACKED_100 category total must be finite and > 0.",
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
    _require(bool(categories), "Chart categories cannot be empty.")
    _require(
        all(isinstance(c, str) and bool(c.strip()) for c in categories),
        "All chart categories must be non-empty strings.",
    )
    _require(
        1 <= len(series) <= MAX_CHART_SERIES,
        f"Chart series count must be between 1 and {MAX_CHART_SERIES}, got {len(series)}.",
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
    profile = _CHART_PROFILES[chart_type]
    if profile.is_stacked_100:
        _require(
            style.unit is None,
            "COLUMN_STACKED_100 forbids ChartStyle.unit (values are normalized to '%').",
        )
        _require(
            style.decimal_places is None or style.decimal_places in _CHART_PERCENT_FORMATS,
            f"COLUMN_STACKED_100 decimal_places must be None, 0, or 1, got {style.decimal_places!r}.",
        )
        _validate_stacked_100(series)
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
        _require(
            len(categories) >= _CHART_SPARSE_MAX_CATS,
            f"data_label_mode='endpoints' requires at least {_CHART_SPARSE_MAX_CATS} categories.",
        )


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
    all_vals = [v for _, values in series for v in values]
    min_val, max_val = min(all_vals), max(all_vals)
    chart_box = box
    has_legend = len(series) > 1
    header_rows: list[tuple[Length, ParagraphSpec]] = []
    if style.subtitle:
        header_rows.append(
            (
                Length(0) if (not style.unit and has_legend) else SlideMaster.UNIT_HEADER_GAP,
                ParagraphSpec(
                    style.subtitle,
                    SlideMaster.FONT_PT_BODY,
                    "primary",
                    bold=True,
                    alignment=PP_ALIGN.LEFT,
                    is_heading=True,
                ),
            )
        )
    if style.unit:
        header_rows.append(
            (
                Length(0) if has_legend else SlideMaster.UNIT_HEADER_GAP,
                ParagraphSpec(
                    f"(単位: {style.unit})",
                    SlideMaster.FONT_PT_CAPTION,
                    "text_muted",
                    alignment=PP_ALIGN.RIGHT if profile.horizontal_bar else PP_ALIGN.LEFT,
                    max_lines=1,
                ),
            )
        )
    for gap, spec in header_rows:
        row_box, chart_box = chart_box.split_vertical_top(SlideMaster.UNIT_HEADER_HEIGHT, gap)
        ShapeBuilder.add_textbox(slide, row_box, spec)
    number_format, axis_number_format = _resolve_chart_number_formats(
        profile, all_vals, style, min_val=min_val, max_val=max_val
    )
    plot_series = _normalize_stacked_100_series(series) if profile.is_stacked_100 else series
    chart_data = build_chart_data(number_format, categories, plot_series)
    frame: Any = slide.shapes.add_chart(
        chart_type, chart_box.left, chart_box.top, chart_box.width, chart_box.height, chart_data
    )
    chart = frame.chart
    chart.has_title = False
    _chart_font(chart.font, "text_dark")
    _style_category_axis(chart.category_axis, profile, min_val=min_val, max_val=max_val)
    _style_value_axis(
        chart.value_axis,
        profile,
        style,
        min_val=min_val,
        max_val=max_val,
        axis_number_format=axis_number_format,
    )
    _style_chart_plot(chart, profile)
    _style_chart_series(chart, profile, style, series_colors)
    _style_chart_data_labels(chart, profile, style, series_colors, number_format=number_format)
    _notify_chart_labels(chart_box, profile, categories, [name for name, _ in series])

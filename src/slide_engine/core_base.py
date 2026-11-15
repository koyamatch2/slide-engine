"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives.

Acts as the Single Source of Truth (SSOT) for design tokens and coordinates, while
isolating python-pptx DOM manipulations behind self-validating, type-safe primitives.
Maintains zero internal module dependencies to preserve a strict DAG.
"""

from __future__ import annotations

import math
import re
from collections.abc import Callable, Generator, Mapping, Sequence
from contextlib import contextmanager, suppress
from contextvars import ContextVar
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, get_args

from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length, Pt

if TYPE_CHECKING:
    from pptx.chart.chart import Chart
    from pptx.presentation import Presentation as PresentationType
    from pptx.shapes.autoshape import Shape
    from pptx.shapes.graphfrm import GraphicFrame
    from pptx.slide import Slide
    from pptx.text.text import TextFrame

__all__ = [
    "BoundingBox",
    "ColorKey",
    "LayoutObserver",
    "ParagraphSpec",
    "ShapeBuilder",
    "SlideMaster",
    "clamp_length",
    "natural_sort_key",
    "observe_layout",
]

_MIN_INSET_W: Final[Length] = Inches(0.400)
_MIN_INSET_H: Final[Length] = Inches(0.300)
_MAX_BOX_SPAN_EMU: Final[int] = int(Inches(50.0))
_ADAPTIVE_MAX_GAP_X_RATIO: Final[float] = 0.03
_ADAPTIVE_MAX_GAP_Y_RATIO: Final[float] = 0.04
_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_SER_WIDTH_RATIO: Final[float] = 0.80
_DIGITS_RE: Final[re.Pattern[str]] = re.compile(r"(\d+)")


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _pos_int(value: object, name: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
        raise ValueError(f"{name} must be a positive int, got {value!r}.")
    return value


def _non_neg_float(value: object, name: str) -> float:
    if (
        isinstance(value, bool)
        or not isinstance(value, int | float)
        or not math.isfinite(value)
        or value < 0.0
    ):
        raise ValueError(f"{name} must be a finite non-negative float, got {value!r}.")
    return float(value)


def _pt(size: float) -> Length:
    """Convert a point size to EMU Length."""
    return Length(Pt(_non_neg_float(size, "Point size")))


def _emu(value: int | float | Length, *, min_val: int | None = None) -> int:
    """Convert an EMU/numeric value to int while rejecting bools, non-finite numbers, and underflows."""
    if isinstance(value, bool) or not isinstance(value, int | float) or not math.isfinite(value):
        raise ValueError(f"Expected finite numeric EMU value, got {value!r}.")
    ival = int(value)
    if min_val is not None and ival < min_val:
        raise ValueError(f"Expected EMU length >= {min_val}, got {value!r}.")
    return ival


def _resolve_color(key: ColorKey) -> RGBColor:
    """Resolve a ColorKey token via SlideMaster.COLORS with explicit ValueError on mismatch."""
    rgb = SlideMaster.COLORS.get(key)
    if rgb is None:
        raise ValueError(f"Unknown ColorKey: {key!r}.")
    return rgb


def clamp_length(
    value: int | float | Length,
    min_val: int | float | Length | None = None,
    max_val: int | float | Length | None = None,
) -> Length:
    """Clamp an EMU or numeric value within optional minimum and maximum bounds."""
    lo = -math.inf if min_val is None else _emu(min_val)
    hi = math.inf if max_val is None else _emu(max_val)
    _require(lo <= hi, f"clamp_length min_val ({min_val!r}) must not exceed max_val ({max_val!r}).")
    return Length(int(min(max(_emu(value), lo), hi)))


def natural_sort_key(value: object) -> tuple[tuple[int, int, str], ...]:
    """Return natural sort key ordering numeric segments numerically (e.g., CORE-2 < CORE-10)."""
    return tuple(
        (0, int(part), "") if part.isdigit() else (1, 0, part.lower())
        for part in _DIGITS_RE.split(str(value))
        if part
    )


@dataclass(frozen=True, slots=True)
class BoundingBox:
    """Immutable 2D rectangular bounding box on a slide canvas in EMU coordinates."""

    left: Length
    top: Length
    width: Length
    height: Length

    def __post_init__(self) -> None:
        for val, lo in ((self.left, 0), (self.top, 0), (self.width, 1), (self.height, 1)):
            if _emu(val, min_val=lo) > _MAX_BOX_SPAN_EMU:
                raise ValueError("BoundingBox coordinates out of physical bounds.")

    @property
    def right(self) -> Length:
        return Length(self.left + self.width)

    @property
    def bottom(self) -> Length:
        return Length(self.top + self.height)

    def inset(self, pad_x: Length, pad_y: Length, *, max_ratio_y: float = 1.0) -> BoundingBox:
        """Create an inner bounding box reduced by clamped padding while preserving containment."""
        px_in = _emu(pad_x, min_val=0)
        py_in = _emu(pad_y, min_val=0)
        ry = _non_neg_float(max_ratio_y, "max_ratio_y")
        _require(ry <= 1.0, "inset max_ratio_y must be in [0.0, 1.0].")
        w = int(self.width)
        h = int(self.height)
        px = min(px_in, (w - min(w, int(_MIN_INSET_W))) // 2)
        py = min(py_in, int(h * ry), (h - min(h, int(_MIN_INSET_H))) // 2)
        return BoundingBox(
            Length(self.left + px), Length(self.top + py), Length(w - px * 2), Length(h - py * 2)
        )

    def split_horizontal(
        self, ratio: float = 0.5, gap: Length | None = None
    ) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally into left and right panes by ratio and gap."""
        if (
            isinstance(ratio, bool)
            or not isinstance(ratio, int | float)
            or not math.isfinite(ratio)
            or not (0.0 < ratio < 1.0)
        ):
            raise ValueError(f"split_horizontal ratio must be in (0.0, 1.0), got {ratio!r}.")
        eff_gap = SlideMaster.SPLIT_GAP if gap is None else gap
        avail = int(self.width) - _emu(eff_gap, min_val=0)
        left_w = Length(int(avail * ratio))
        return self.split_horizontal_left(left_w, eff_gap)

    def split_horizontal_left(self, width: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally with a fixed-width left pane."""
        off = _emu(width, min_val=1) + _emu(gap, min_val=0)
        return (
            BoundingBox(self.left, self.top, width, self.height),
            BoundingBox(Length(self.left + off), self.top, Length(self.width - off), self.height),
        )

    def split_vertical_top(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split vertically with a fixed-height top pane."""
        off = _emu(height, min_val=1) + _emu(gap, min_val=0)
        return (
            BoundingBox(self.left, self.top, self.width, height),
            BoundingBox(self.left, Length(self.top + off), self.width, Length(self.height - off)),
        )

    def split_vertical_bottom(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split vertically with a fixed-height bottom pane."""
        return self.split_vertical_top(
            Length(self.height - _emu(height, min_val=1) - _emu(gap, min_val=0)), gap
        )

    def sub_grid(
        self, rows: int, cols: int, gap_x: Length, gap_y: Length | None = None
    ) -> list[BoundingBox]:
        """Compute sub-bounding boxes for a regular grid in row-major order."""
        r_cnt = _pos_int(rows, "rows")
        c_cnt = _pos_int(cols, "cols")
        gx = _emu(gap_x, min_val=0)
        gy = _emu(gap_x if gap_y is None else gap_y, min_val=0)
        cw = Length(int((self.width - gx * (c_cnt - 1)) / c_cnt))
        ch = Length(int((self.height - gy * (r_cnt - 1)) / r_cnt))
        _require(cw >= 1 and ch >= 1, "sub_grid cell dimensions must be positive.")
        return [
            BoundingBox(Length(self.left + c * (cw + gx)), Length(self.top + r * (ch + gy)), cw, ch)
            for r in range(r_cnt)
            for c in range(c_cnt)
        ]

    def adaptive_grid(
        self,
        num_items: int,
        min_col_width: Length,
        gap_x: Length,
        *,
        balance_rows: bool = True,
    ) -> list[BoundingBox]:
        """Compute adaptive sub-grid bounding boxes adapting columns and rows to available width."""
        n = _pos_int(num_items, "num_items")
        min_w = _emu(min_col_width, min_val=1)
        _emu(gap_x, min_val=0)
        max_cols = max(1, min(n, int(self.width / min_w)))
        rows = math.ceil(n / max_cols)
        cols = math.ceil(n / rows) if balance_rows else max_cols
        eff_gx = clamp_length(gap_x, max_val=self.width * _ADAPTIVE_MAX_GAP_X_RATIO)
        eff_gy = clamp_length(gap_x, max_val=self.height * _ADAPTIVE_MAX_GAP_Y_RATIO)
        return self.sub_grid(rows, cols, eff_gx, eff_gy)[:n]


type ColorKey = Literal[
    "primary",
    "secondary",
    "accent",
    "text_dark",
    "text_light",
    "text_muted",
    "bg_light",
    "bg_white",
    "border",
    "fallback_bg",
]


class SlideMaster:
    """Single Source of Truth (SSOT) for slide dimensions, spacing, colors, and typography."""

    SLIDE_WIDTH = Inches(13.333)
    SLIDE_HEIGHT = Inches(7.500)
    MARGIN_LEFT = Inches(0.800)
    MARGIN_RIGHT = Inches(0.800)
    MARGIN_TOP = Inches(0.600)
    MARGIN_BOTTOM = Inches(0.600)
    HEADER_HEIGHT = Inches(1.000)
    HEADER_BODY_GAP = Inches(0.200)

    CONTENT_BOX = BoundingBox(
        MARGIN_LEFT,
        Length(MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP),
        Length(SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT),
        Length(SLIDE_HEIGHT - MARGIN_BOTTOM - MARGIN_TOP - HEADER_HEIGHT - HEADER_BODY_GAP),
    )

    LEAD_TEXT_HEIGHT = Inches(0.600)
    LEAD_TEXT_GAP = Inches(0.250)
    GRID_GAP = Inches(0.200)
    CARD_PADDING_X = Inches(0.200)
    CARD_PADDING_Y = Inches(0.160)
    SPLIT_GAP = Inches(0.400)

    TABLE_CELL_MARGIN_X_PT: float = 3.0
    TABLE_CELL_MARGIN_Y_PT: float = 1.5

    COLORS: Final[Mapping[ColorKey, RGBColor]] = MappingProxyType(
        {
            "primary": RGBColor(16, 44, 87),
            "secondary": RGBColor(53, 95, 142),
            "accent": RGBColor(218, 98, 43),
            "text_dark": RGBColor(33, 37, 41),
            "text_light": RGBColor(248, 249, 250),
            "text_muted": RGBColor(108, 117, 125),
            "bg_light": RGBColor(245, 247, 250),
            "bg_white": RGBColor(255, 255, 255),
            "border": RGBColor(222, 226, 230),
            "fallback_bg": RGBColor(255, 243, 205),
        }
    )

    FONT_FAMILY_PRIMARY = "Meiryo UI"
    FONT_FAMILY_SECONDARY = "Arial"
    FONT_WIDTH_RATIO_SECONDARY: float = 0.60

    FONT_PT_COVER_TITLE: float = 28.0
    FONT_PT_COVER_SUB: float = 14.0
    FONT_PT_SLIDE_TITLE: float = 20.0
    FONT_PT_SUBTITLE: float = 10.0
    FONT_PT_LEAD: float = 10.5
    FONT_PT_CARD_TITLE: float = 12.0
    FONT_PT_BODY: float = 10.0
    FONT_PT_TABLE_HEADER: float = 10.0
    FONT_PT_TABLE_CELL: float = 9.5
    FONT_PT_TABLE_COMPACT: float = 8.5
    FONT_PT_CAPTION: float = 9.0
    FONT_PT_KPI_VALUE: float = 32.0
    FONT_PT_KPI_SPLIT: float = 24.0
    LINE_HEIGHT_MULTIPLIER: float = 1.3
    BULLET_HANGING_INDENT_PT: float = 14.0

    ALLOWED_FONT_PTS: Final[frozenset[float]] = frozenset(
        float(v) for k, v in locals().items() if k.startswith("FONT_PT_")
    )
    ALLOWED_FONT_FAMILIES: Final[frozenset[str]] = frozenset(
        str(v) for k, v in locals().items() if k.startswith("FONT_FAMILY_")
    )

    @classmethod
    def get_body_box_with_lead(cls, has_lead_text: bool) -> tuple[BoundingBox | None, BoundingBox]:
        """Compute bounding boxes for optional lead text and remaining body content."""
        if not has_lead_text:
            return None, cls.CONTENT_BOX
        return cls.CONTENT_BOX.split_vertical_top(cls.LEAD_TEXT_HEIGHT, cls.LEAD_TEXT_GAP)


if frozenset(SlideMaster.COLORS) != frozenset(get_args(ColorKey.__value__)):
    raise RuntimeError("SlideMaster.COLORS keys must stay synchronized with ColorKey Literal.")


@dataclass(frozen=True, slots=True)
class ParagraphSpec:
    """Specification for an individual paragraph inside a text stack."""

    text: str | None
    font_pt: float = SlideMaster.FONT_PT_BODY
    color_key: ColorKey = "text_dark"
    bold: bool = False
    alignment: PP_ALIGN | None = None
    font_family: str = SlideMaster.FONT_FAMILY_PRIMARY
    space_after_pt: float | None = None
    max_lines: int | None = None
    is_heading: bool | None = None
    hanging_indent_pt: float | None = None

    def __post_init__(self) -> None:
        if (
            isinstance(self.font_pt, bool)
            or not isinstance(self.font_pt, int | float)
            or not math.isfinite(self.font_pt)
            or float(self.font_pt) not in SlideMaster.ALLOWED_FONT_PTS
        ):
            raise ValueError(f"Forbidden font_pt={self.font_pt}; use SlideMaster.FONT_PT_*.")
        if self.font_family not in SlideMaster.ALLOWED_FONT_FAMILIES:
            raise ValueError(f"Forbidden font_family={self.font_family!r}.")
        _resolve_color(self.color_key)
        if self.space_after_pt is not None:
            _non_neg_float(self.space_after_pt, "space_after_pt")
        if self.max_lines is not None:
            _pos_int(self.max_lines, "max_lines")
        if self.hanging_indent_pt is not None:
            _non_neg_float(self.hanging_indent_pt, "hanging_indent_pt")

    @property
    def effective_is_heading(self) -> bool:
        """Resolve whether this paragraph acts as a heading (90% safety margin)."""
        return self.bold if self.is_heading is None else self.is_heading

    @property
    def effective_max_lines(self) -> int | None:
        """Resolve explicit line limit (1 for headings by default unless overridden)."""
        if self.max_lines is not None:
            return self.max_lines
        return 1 if self.effective_is_heading else None


type LayoutObserver = Callable[[BoundingBox, Sequence[ParagraphSpec]], None]


_LAYOUT_OBSERVERS: ContextVar[tuple[LayoutObserver, ...]] = ContextVar(
    "layout_observers", default=()
)


@contextmanager
def observe_layout(observer: LayoutObserver) -> Generator[None, None, None]:
    """Register a callable observer for paragraph stack layout notifications within this context."""
    _require(callable(observer), "Layout observer must be callable.")
    token = _LAYOUT_OBSERVERS.set((*_LAYOUT_OBSERVERS.get(), observer))
    try:
        yield
    finally:
        _LAYOUT_OBSERVERS.reset(token)


class ShapeBuilder:
    """Type-safe, self-validating primitives for OpenXML shapes, tables, and charts."""

    @staticmethod
    def clean_slide_canvas(slide: Slide) -> None:
        """Purge all slide-level shapes from the slide canvas while preserving master backgrounds."""
        for shape in list(slide.shapes):
            shape.element.getparent().remove(shape.element)

    @staticmethod
    def purge_existing_slides(prs: PresentationType) -> None:
        """Purge all pre-existing dummy slides from the master presentation."""
        for i in range(len(prs.slides) - 1, -1, -1):
            prs.part.drop_rel(prs.slides._sldIdLst[i].rId)
            del prs.slides._sldIdLst[i]

    @staticmethod
    def notify_paragraph_stack(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        """Notify registered layout observers of a paragraph stack and its bounding box."""
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, specs)

    @staticmethod
    def _write_paragraph(tf: TextFrame, spec: ParagraphSpec, *, reuse_first: bool) -> None:
        """Populate and style a single OpenXML paragraph from a validated ParagraphSpec."""
        p = tf.paragraphs[0] if reuse_first else tf.add_paragraph()
        p.text = "" if spec.text is None else spec.text
        p.font.name = spec.font_family
        p.font.size = _pt(spec.font_pt)
        p.line_spacing = _pt(spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER)
        p.font.bold = spec.bold
        p.font.color.rgb = _resolve_color(spec.color_key)
        if spec.alignment is not None:
            p.alignment = spec.alignment
        if spec.space_after_pt is not None:
            p.space_after = _pt(spec.space_after_pt)
        if spec.hanging_indent_pt:
            indent_emu = int(_pt(spec.hanging_indent_pt))
            p_pr = p._p.get_or_add_pPr()
            p_pr.set("marL", str(indent_emu))
            p_pr.set("indent", str(-indent_emu))

    @staticmethod
    def add_card(
        slide: Slide,
        box: BoundingBox,
        bg_color: ColorKey,
        border_color: ColorKey | None = None,
        border_width_pt: float = 1.0,
    ) -> Shape:
        """Add a rounded rectangular card shape accepting only SlideMaster ColorKey tokens."""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, box.left, box.top, box.width, box.height
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = _resolve_color(bg_color)
        if border_color is not None:
            width_pt = _non_neg_float(border_width_pt, "border_width_pt")
            _require(width_pt > 0.0, "border_width_pt must be > 0 when border_color is set.")
            shape.line.color.rgb = _resolve_color(border_color)
            shape.line.width = _pt(width_pt)
        else:
            shape.line.fill.background()
        return shape

    @classmethod
    def add_styled_paragraph_stack(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        vertical_anchor: MSO_ANCHOR | None = None,
    ) -> Shape:
        """Create a zero-margin textbox and render a vertical stack of styled paragraphs."""
        _require(bool(specs), "Paragraph stack specs cannot be empty.")
        cls.notify_paragraph_stack(box, specs)
        tb = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Length(0)
        if vertical_anchor is not None:
            tf.vertical_anchor = vertical_anchor
        for idx, spec in enumerate(s for s in specs if s.text and s.text.strip()):
            cls._write_paragraph(tf, spec, reuse_first=(idx == 0))
        return tb

    @classmethod
    def add_styled_textbox(cls, slide: Slide, box: BoundingBox, spec: ParagraphSpec) -> Shape:
        """Add a vertically centered single-paragraph styled textbox."""
        return cls.add_styled_paragraph_stack(
            slide, box, (spec,), vertical_anchor=MSO_ANCHOR.MIDDLE
        )

    @staticmethod
    def add_styled_card(
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        bg_color: ColorKey = "bg_light",
        border_color: ColorKey | None = "border",
        border_width_pt: float = 1.0,
    ) -> Shape:
        """Render a rounded card and populate an inset paragraph stack."""
        _require(bool(specs), "add_styled_card requires at least one ParagraphSpec.")
        inner = box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y)
        ShapeBuilder.add_card(slide, box, bg_color, border_color, border_width_pt)
        return ShapeBuilder.add_styled_paragraph_stack(slide, inner, specs)

    @classmethod
    def add_table(
        cls,
        slide: Slide,
        box: BoundingBox,
        cell_grid: Sequence[Sequence[tuple[ParagraphSpec, ColorKey]]],
    ) -> GraphicFrame:
        """Render a 2D grid of (ParagraphSpec, fill ColorKey) cells and notify observers."""
        _require(bool(cell_grid) and bool(cell_grid[0]), "Table cell_grid must be non-empty.")
        num_rows = len(cell_grid)
        num_cols = len(cell_grid[0])
        _require(
            all(len(row) == num_cols for row in cell_grid),
            "All table rows must have uniform column count.",
        )
        col_w = Length(int(box.width / num_cols))
        row_h = Length(int(box.height / num_rows))
        pad_x = _pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        pad_y = _pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        eff_w = Length(_emu(col_w - pad_x * 2, min_val=1))
        eff_h = Length(_emu(row_h - pad_y * 2, min_val=1))
        resolved = [[(spec, _resolve_color(bg)) for spec, bg in row] for row in cell_grid]
        frame = slide.shapes.add_table(num_rows, num_cols, box.left, box.top, box.width, box.height)
        for c in range(num_cols):
            frame.table.columns[c].width = col_w
        x0 = box.left + pad_x
        y0 = box.top + pad_y
        for r, row in enumerate(resolved):
            frame.table.rows[r].height = row_h
            for c, (spec, bg_rgb) in enumerate(row):
                cbox = BoundingBox(Length(x0 + c * col_w), Length(y0 + r * row_h), eff_w, eff_h)
                cls.notify_paragraph_stack(cbox, (spec,))
                cell = frame.table.cell(r, c)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg_rgb
                cell.margin_left = cell.margin_right = pad_x
                cell.margin_top = cell.margin_bottom = pad_y
                cell.text_frame.word_wrap = True
                cls._write_paragraph(cell.text_frame, spec, reuse_first=True)
        return frame

    @staticmethod
    def _validate_chart_inputs(
        chart_type: XL_CHART_TYPE,
        categories: Sequence[str],
        series: Sequence[tuple[str, Sequence[float]]],
        series_colors: Sequence[ColorKey],
    ) -> list[RGBColor]:
        _require(bool(categories), "Chart categories must be non-empty.")
        _require(bool(series), "Chart series must be non-empty.")
        _require(bool(series_colors), "Chart series_colors must be non-empty.")
        _require(
            chart_type != XL_CHART_TYPE.PIE or len(series) == 1,
            "Pie chart requires exactly 1 series.",
        )
        expected_len = len(categories)
        for name, values in series:
            _require(
                len(values) == expected_len,
                f"Chart series '{name}' length ({len(values)}) must match categories ({expected_len}).",
            )
            _require(
                all(
                    not isinstance(v, bool) and isinstance(v, int | float) and math.isfinite(v)
                    for v in values
                ),
                f"Chart series '{name}' must contain only finite numeric values.",
            )
        return [_resolve_color(k) for k in series_colors]

    @staticmethod
    def _style_chart(chart: Chart, chart_type: XL_CHART_TYPE, colors: Sequence[RGBColor]) -> None:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = SlideMaster.FONT_FAMILY_PRIMARY
        chart.legend.font.size = _pt(SlideMaster.FONT_PT_CAPTION)
        for axis_attr in ("category_axis", "value_axis"):
            with suppress(ValueError):
                tick_font = getattr(chart, axis_attr).tick_labels.font
                tick_font.name = SlideMaster.FONT_FAMILY_PRIMARY
                tick_font.size = _pt(SlideMaster.FONT_PT_TABLE_COMPACT)
        targets = chart.series[0].points if chart_type == XL_CHART_TYPE.PIE else chart.series
        for idx, target in enumerate(targets):
            target.format.fill.solid()
            target.format.fill.fore_color.rgb = colors[idx % len(colors)]

    @staticmethod
    def add_chart(
        slide: Slide,
        chart_type: XL_CHART_TYPE,
        box: BoundingBox,
        categories: Sequence[str],
        series: Sequence[tuple[str, Sequence[float]]],
        series_colors: Sequence[ColorKey],
    ) -> None:
        """Add styled OpenXML chart and notify label observers."""
        colors = ShapeBuilder._validate_chart_inputs(chart_type, categories, series, series_colors)
        chart_data = ChartData()
        chart_data.categories = list(categories)
        for name, values in series:
            chart_data.add_series(name, list(values))
        frame: Any = slide.shapes.add_chart(
            chart_type, box.left, box.top, box.width, box.height, chart_data
        )
        ShapeBuilder._style_chart(frame.chart, chart_type, colors)
        series_names = [name for name, _ in series]
        groups = (
            (categories, _CHART_CAT_WIDTH_RATIO, SlideMaster.FONT_PT_TABLE_COMPACT),
            (series_names, _CHART_SER_WIDTH_RATIO, SlideMaster.FONT_PT_CAPTION),
        )
        for items, ratio, pt in groups:
            lbl_w = Length(_emu((box.width * ratio) / len(items), min_val=1))
            lbl_box = BoundingBox(box.left, box.top, lbl_w, box.height)
            for text in items:
                ShapeBuilder.notify_paragraph_stack(lbl_box, (ParagraphSpec(text, pt, bold=True),))

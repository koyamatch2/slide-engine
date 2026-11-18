"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives.

Acts as the Single Source of Truth (SSOT) for design tokens and coordinates, while
isolating python-pptx DOM manipulations behind self-validating, type-safe primitives.
Maintains zero internal module dependencies to preserve a strict DAG.
"""

from __future__ import annotations

import math
import re
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import KW_ONLY, dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, TypeGuard, final

from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length, Pt

if TYPE_CHECKING:
    from pptx.chart.chart import Chart
    from pptx.presentation import Presentation as PresentationType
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


def _is_finite_num(value: object) -> TypeGuard[int | float]:
    """Return True if value is a finite int or float (excluding bool)."""
    return not isinstance(value, bool) and isinstance(value, int | float) and math.isfinite(value)


def _non_neg_float(value: object, name: str) -> float:
    if not _is_finite_num(value) or value < 0.0:
        raise ValueError(f"{name} must be a finite non-negative float, got {value!r}.")
    return float(value)


def _pt(size: float) -> Length:
    """Convert a point size to EMU Length."""
    return Length(Pt(size))


def _emu(value: int | float | Length, *, min_val: int | None = None) -> int:
    """Convert an EMU/numeric value to int while rejecting bools, non-finite numbers, and underflows."""
    if not _is_finite_num(value):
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

    def inset(self, pad_x: Length, pad_y: Length) -> BoundingBox:
        """Create an inner bounding box reduced by clamped padding while preserving containment."""
        px_in = _emu(pad_x, min_val=0)
        py_in = _emu(pad_y, min_val=0)
        w = int(self.width)
        h = int(self.height)
        px = min(px_in, (w - min(w, int(_MIN_INSET_W))) // 2)
        py = min(py_in, (h - min(h, int(_MIN_INSET_H))) // 2)
        return BoundingBox(
            Length(self.left + px), Length(self.top + py), Length(w - px * 2), Length(h - py * 2)
        )

    def split_horizontal(self) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally into equal left and right panes separated by SlideMaster.SPLIT_GAP."""
        avail = int(self.width) - int(SlideMaster.SPLIT_GAP)
        return self.split_horizontal_left(Length(avail // 2), SlideMaster.SPLIT_GAP)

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
        gx = _emu(gap_x, min_val=0)
        max_cols = max(1, min(n, int(self.width / min_w)))
        rows = math.ceil(n / max_cols)
        cols = math.ceil(n / rows) if balance_rows else max_cols
        eff_gx = clamp_length(gx, max_val=self.width * SlideMaster.MAX_GAP_X_RATIO)
        eff_gy = clamp_length(gx, max_val=self.height * SlideMaster.MAX_GAP_Y_RATIO)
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


@final
class SlideMaster:
    """Single Source of Truth (SSOT) for slide dimensions, spacing, colors, and typography."""

    SLIDE_WIDTH: Final[Length] = Inches(13.333)
    SLIDE_HEIGHT: Final[Length] = Inches(7.500)
    MARGIN_LEFT: Final[Length] = Inches(0.800)
    MARGIN_RIGHT: Final[Length] = Inches(0.800)
    MARGIN_TOP: Final[Length] = Inches(0.600)
    MARGIN_BOTTOM: Final[Length] = Inches(0.600)
    HEADER_HEIGHT: Final[Length] = Inches(1.000)
    HEADER_BODY_GAP: Final[Length] = Inches(0.200)

    CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        MARGIN_LEFT,
        Length(MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP),
        Length(SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT),
        Length(SLIDE_HEIGHT - MARGIN_BOTTOM - MARGIN_TOP - HEADER_HEIGHT - HEADER_BODY_GAP),
    )

    LEAD_TEXT_HEIGHT: Final[Length] = Inches(0.600)
    LEAD_TEXT_GAP: Final[Length] = Inches(0.250)
    GRID_GAP: Final[Length] = Inches(0.200)
    CARD_PADDING_X: Final[Length] = Inches(0.200)
    CARD_PADDING_Y: Final[Length] = Inches(0.160)
    SPLIT_GAP: Final[Length] = Inches(0.400)
    MAX_GAP_X_RATIO: Final[float] = 0.03
    MAX_GAP_Y_RATIO: Final[float] = 0.04

    TABLE_CELL_MARGIN_X_PT: Final[float] = 3.0
    TABLE_CELL_MARGIN_Y_PT: Final[float] = 1.5
    SPACE_AFTER_COMPACT_PT: Final[float] = 2.0
    SPACE_AFTER_BODY_PT: Final[float] = 3.0
    SPACE_AFTER_TITLE_PT: Final[float] = 4.0
    SPACE_AFTER_COVER_PT: Final[float] = 14.0
    BORDER_WIDTH_THIN_PT: Final[float] = 0.75
    BORDER_WIDTH_DEFAULT_PT: Final[float] = 1.0
    BORDER_WIDTH_HIGHLIGHT_PT: Final[float] = 1.5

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

    FONT_FAMILY_PRIMARY: Final[str] = "Meiryo UI"
    FONT_FAMILY_SECONDARY: Final[str] = "Arial"
    FONT_WIDTH_RATIO_SECONDARY: Final[float] = 0.60

    FONT_PT_COVER_TITLE: Final[float] = 28.0
    FONT_PT_COVER_SUB: Final[float] = 14.0
    FONT_PT_SLIDE_TITLE: Final[float] = 20.0
    FONT_PT_SUBTITLE: Final[float] = 10.0
    FONT_PT_LEAD: Final[float] = 10.5
    FONT_PT_CARD_TITLE: Final[float] = 12.0
    FONT_PT_BODY: Final[float] = 10.0
    FONT_PT_TABLE_HEADER: Final[float] = 10.0
    FONT_PT_TABLE_CELL: Final[float] = 9.5
    FONT_PT_TABLE_COMPACT: Final[float] = 8.5
    FONT_PT_CAPTION: Final[float] = 9.0
    FONT_PT_KPI_VALUE: Final[float] = 32.0
    FONT_PT_KPI_SPLIT: Final[float] = 24.0
    LINE_HEIGHT_MULTIPLIER: Final[float] = 1.3
    BULLET_HANGING_INDENT_PT: Final[float] = 14.0

    ALLOWED_FONT_PTS: Final[frozenset[float]] = frozenset(
        {
            FONT_PT_COVER_TITLE,
            FONT_PT_COVER_SUB,
            FONT_PT_SLIDE_TITLE,
            FONT_PT_SUBTITLE,
            FONT_PT_LEAD,
            FONT_PT_CARD_TITLE,
            FONT_PT_BODY,
            FONT_PT_TABLE_HEADER,
            FONT_PT_TABLE_CELL,
            FONT_PT_TABLE_COMPACT,
            FONT_PT_CAPTION,
            FONT_PT_KPI_VALUE,
            FONT_PT_KPI_SPLIT,
        }
    )
    ALLOWED_FONT_FAMILIES: Final[frozenset[str]] = frozenset(
        {FONT_FAMILY_PRIMARY, FONT_FAMILY_SECONDARY}
    )

    @classmethod
    def get_body_box_with_lead(cls, has_lead_text: bool) -> tuple[BoundingBox | None, BoundingBox]:
        """Compute bounding boxes for optional lead text and remaining body content."""
        if not has_lead_text:
            return None, cls.CONTENT_BOX
        return cls.CONTENT_BOX.split_vertical_top(cls.LEAD_TEXT_HEIGHT, cls.LEAD_TEXT_GAP)


@dataclass(frozen=True, slots=True)
class ParagraphSpec:
    """Specification for an individual paragraph inside a text stack."""

    text: str | None
    font_pt: float = SlideMaster.FONT_PT_BODY
    color_key: ColorKey = "text_dark"
    _: KW_ONLY
    bold: bool = False
    alignment: PP_ALIGN | None = None
    font_family: str = SlideMaster.FONT_FAMILY_PRIMARY
    space_after_pt: float | None = None
    max_lines: int | None = None
    is_heading: bool | None = None
    hanging_indent_pt: float | None = None

    def __post_init__(self) -> None:
        if not _is_finite_num(self.font_pt) or self.font_pt not in SlideMaster.ALLOWED_FONT_PTS:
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
    def has_content(self) -> bool:
        """Return True when the paragraph contains non-whitespace text to render."""
        return bool(self.text and self.text.strip())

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
def observe_layout(observer: LayoutObserver) -> Iterator[None]:
    """Register a callable observer for paragraph stack layout notifications within this context."""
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
        border_width_pt: float = SlideMaster.BORDER_WIDTH_DEFAULT_PT,
    ) -> None:
        """Add a rounded rectangular card shape accepting only SlideMaster ColorKey tokens."""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, box.left, box.top, box.width, box.height
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = _resolve_color(bg_color)
        if border_color is not None:
            if not _is_finite_num(border_width_pt) or border_width_pt <= 0.0:
                raise ValueError("border_width_pt must be > 0 when border_color is set.")
            shape.line.color.rgb = _resolve_color(border_color)
            shape.line.width = _pt(border_width_pt)
        else:
            shape.line.fill.background()

    @classmethod
    def add_styled_paragraph_stack(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        vertical_anchor: MSO_ANCHOR | None = None,
    ) -> None:
        """Create a zero-margin textbox and render a vertical stack of styled paragraphs."""
        _require(bool(specs), "Paragraph stack specs cannot be empty.")
        active_specs = tuple(s for s in specs if s.has_content)
        if not active_specs:
            return
        cls.notify_paragraph_stack(box, active_specs)
        tb = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Length(0)
        if vertical_anchor is not None:
            tf.vertical_anchor = vertical_anchor
        for idx, spec in enumerate(active_specs):
            cls._write_paragraph(tf, spec, reuse_first=(idx == 0))

    @classmethod
    def add_styled_textbox(cls, slide: Slide, box: BoundingBox, spec: ParagraphSpec) -> None:
        """Add a vertically centered single-paragraph styled textbox."""
        cls.add_styled_paragraph_stack(slide, box, (spec,), vertical_anchor=MSO_ANCHOR.MIDDLE)

    @classmethod
    def add_styled_card(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        bg_color: ColorKey = "bg_light",
        border_color: ColorKey | None = "border",
        border_width_pt: float = SlideMaster.BORDER_WIDTH_DEFAULT_PT,
    ) -> None:
        """Render a rounded card and populate an inset paragraph stack."""
        inner = box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y)
        cls.add_card(slide, box, bg_color, border_color, border_width_pt)
        cls.add_styled_paragraph_stack(slide, inner, specs)

    @classmethod
    def add_table(
        cls,
        slide: Slide,
        box: BoundingBox,
        cell_grid: Sequence[Sequence[tuple[ParagraphSpec, ColorKey]]],
    ) -> None:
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
        for r, (table_row, row) in enumerate(zip(frame.table.rows, resolved, strict=True)):
            table_row.height = row_h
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

    @staticmethod
    def _style_chart(chart: Chart, chart_type: XL_CHART_TYPE, colors: Sequence[RGBColor]) -> None:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = SlideMaster.FONT_FAMILY_PRIMARY
        chart.legend.font.size = _pt(SlideMaster.FONT_PT_CAPTION)
        if chart_type != XL_CHART_TYPE.PIE:
            for axis in (chart.category_axis, chart.value_axis):
                tick_font = axis.tick_labels.font
                tick_font.name = SlideMaster.FONT_FAMILY_PRIMARY
                tick_font.size = _pt(SlideMaster.FONT_PT_TABLE_COMPACT)
        targets = chart.series[0].points if chart_type == XL_CHART_TYPE.PIE else chart.series
        for idx, target in enumerate(targets):
            target.format.fill.solid()
            target.format.fill.fore_color.rgb = colors[idx % len(colors)]

    @classmethod
    def add_chart(
        cls,
        slide: Slide,
        chart_type: XL_CHART_TYPE,
        box: BoundingBox,
        categories: Sequence[str],
        series: Sequence[tuple[str, Sequence[float]]],
        series_colors: Sequence[ColorKey],
    ) -> None:
        """Add styled OpenXML chart and notify label observers."""
        _require(bool(categories), "Chart categories must be non-empty.")
        _require(bool(series), "Chart series must be non-empty.")
        _require(bool(series_colors), "Chart series_colors must be non-empty.")
        colors = [_resolve_color(k) for k in series_colors]
        chart_data = ChartData()
        chart_data.categories = list(categories)
        for name, values in series:
            chart_data.add_series(name, list(values))
        frame: Any = slide.shapes.add_chart(
            chart_type, box.left, box.top, box.width, box.height, chart_data
        )
        cls._style_chart(frame.chart, chart_type, colors)
        series_names = [name for name, _ in series]
        groups = (
            (categories, _CHART_CAT_WIDTH_RATIO, SlideMaster.FONT_PT_TABLE_COMPACT),
            (series_names, _CHART_SER_WIDTH_RATIO, SlideMaster.FONT_PT_CAPTION),
        )
        for items, ratio, pt in groups:
            lbl_w = Length(_emu((box.width * ratio) / len(items), min_val=1))
            lbl_box = BoundingBox(box.left, box.top, lbl_w, box.height)
            for text in items:
                cls.notify_paragraph_stack(
                    lbl_box, (ParagraphSpec(text, pt, max_lines=1, is_heading=True),)
                )

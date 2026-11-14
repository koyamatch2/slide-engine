"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives.

Acts as the Single Source of Truth (SSOT) for design tokens and coordinates, while
isolating python-pptx DOM manipulations behind self-validating, type-safe primitives.
Maintains zero internal module dependencies to preserve a strict DAG.
"""

from __future__ import annotations

import math
import re
from collections.abc import Generator, Mapping, Sequence
from contextlib import contextmanager, suppress
from contextvars import ContextVar
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, Protocol, get_args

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


def _require[T](value: T, expected: type[T]) -> T:
    if not isinstance(value, expected):
        raise TypeError(f"Expected {expected.__name__}, got {type(value).__name__}.")
    return value


def _pos_int(value: int) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise ValueError(f"Expected integer >= 1, got {value!r}.")
    return value


def _non_neg_float(value: float) -> float:
    if (
        isinstance(value, bool)
        or not isinstance(value, (int, float))
        or not math.isfinite(value)
        or value < 0
    ):
        raise ValueError(f"Expected finite non-negative number, got {value!r}.")
    return float(value)


def _pt(size: float) -> Length:
    """Validate a finite non-negative point size and convert it to EMU Length."""
    return Length(Pt(_non_neg_float(size)))


def _emu(value: int | float | Length, *, min_val: int | None = None) -> int:
    """Convert an EMU/numeric value to int while rejecting booleans, non-finites, and underflows."""
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f"Invalid EMU length value: {value!r}.")
    ival = int(value)
    if min_val is not None and ival < min_val:
        raise ValueError(f"Expected EMU length >= {min_val}, got {value!r}.")
    return ival


def clamp_length(
    value: int | float | Length,
    min_val: int | float | Length | None = None,
    max_val: int | float | Length | None = None,
) -> Length:
    """Clamp an EMU or numeric value within validated optional minimum and maximum bounds."""
    lo = -math.inf if min_val is None else _emu(min_val)
    hi = math.inf if max_val is None else _emu(max_val)
    if lo > hi:
        raise ValueError(f"clamp_length min_val ({lo}) cannot exceed max_val ({hi}).")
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
        coords = (_emu(self.left), _emu(self.top), _emu(self.width), _emu(self.height))
        if coords[2] <= 0 or coords[3] <= 0:
            raise ValueError(
                f"BoundingBox width ({self.width}) and height ({self.height}) must be positive."
            )
        if any(abs(v) > _MAX_BOX_SPAN_EMU for v in coords):
            raise ValueError(
                "BoundingBox coordinates out of physical bounds (possible double Inches() scaling)."
            )

    @property
    def right(self) -> Length:
        return Length(self.left + self.width)

    @property
    def bottom(self) -> Length:
        return Length(self.top + self.height)

    def inset(
        self,
        pad_x: Length,
        pad_y: Length | None = None,
        *,
        max_ratio_x: float = 1.0,
        max_ratio_y: float = 1.0,
    ) -> BoundingBox:
        """Create an inner bounding box reduced by clamped padding while preserving containment."""
        px_in = _emu(pad_x, min_val=0)
        py_in = _emu(pad_x if pad_y is None else pad_y, min_val=0)
        if not (0.0 <= max_ratio_x <= 1.0 and 0.0 <= max_ratio_y <= 1.0):
            raise ValueError("inset max_ratio_x and max_ratio_y must be in [0.0, 1.0].")
        w, h = int(self.width), int(self.height)
        px = min(px_in, int(w * max_ratio_x), (w - min(w, int(_MIN_INSET_W))) // 2)
        py = min(py_in, int(h * max_ratio_y), (h - min(h, int(_MIN_INSET_H))) // 2)
        return BoundingBox(
            Length(self.left + px), Length(self.top + py), Length(w - px * 2), Length(h - py * 2)
        )

    def split_horizontal(
        self, ratio: float = 0.5, gap: Length | None = None
    ) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally into left and right panes by ratio."""
        eff_gap = SlideMaster.SPLIT_GAP if gap is None else gap
        if isinstance(ratio, bool) or not (0.0 < ratio < 1.0):
            raise ValueError(f"split_horizontal ratio must be in (0.0, 1.0), got {ratio!r}.")
        left_w = Length(int((int(self.width) - _emu(eff_gap, min_val=0)) * ratio))
        return self.split_horizontal_left(left_w, eff_gap)

    def split_horizontal_left(self, width: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally with a fixed-width left pane."""
        off = _emu(width) + _emu(gap, min_val=0)
        return (
            BoundingBox(self.left, self.top, width, self.height),
            BoundingBox(Length(self.left + off), self.top, Length(self.width - off), self.height),
        )

    def split_vertical_top(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split vertically with a fixed-height top pane."""
        off = _emu(height) + _emu(gap, min_val=0)
        return (
            BoundingBox(self.left, self.top, self.width, height),
            BoundingBox(self.left, Length(self.top + off), self.width, Length(self.height - off)),
        )

    def split_vertical_bottom(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split vertically with a fixed-height bottom pane."""
        return self.split_vertical_top(
            Length(self.height - _emu(height) - _emu(gap, min_val=0)), gap
        )

    def sub_grid(
        self,
        rows: int,
        cols: int,
        gap_x: Length,
        gap_y: Length | None = None,
    ) -> list[BoundingBox]:
        """Compute sub-bounding boxes for a regular grid in row-major order."""
        r_cnt, c_cnt = _pos_int(rows), _pos_int(cols)
        gx = _emu(gap_x, min_val=0)
        gy = _emu(gap_x if gap_y is None else gap_y, min_val=0)
        cell_w = Length(int((int(self.width) - gx * (c_cnt - 1)) / c_cnt))
        cell_h = Length(int((int(self.height) - gy * (r_cnt - 1)) / r_cnt))
        return [
            BoundingBox(
                Length(self.left + c * (cell_w + gx)),
                Length(self.top + r * (cell_h + gy)),
                cell_w,
                cell_h,
            )
            for r in range(r_cnt)
            for c in range(c_cnt)
        ]

    def adaptive_grid(
        self,
        num_items: int,
        min_col_width: Length,
        gap_x: Length,
        gap_y: Length | None = None,
        *,
        balance_rows: bool = True,
    ) -> list[BoundingBox]:
        """Compute adaptive sub-grid bounding boxes adapting columns and rows to available width."""
        n, min_w = _pos_int(num_items), _emu(min_col_width, min_val=1)
        max_cols = max(1, min(n, int(self.width / min_w)))
        rows = math.ceil(n / max_cols)
        cols = math.ceil(n / rows) if balance_rows else max_cols
        eff_gx = clamp_length(gap_x, max_val=self.width * _ADAPTIVE_MAX_GAP_X_RATIO)
        eff_gy = clamp_length(
            gap_x if gap_y is None else gap_y, max_val=self.height * _ADAPTIVE_MAX_GAP_Y_RATIO
        )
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
        left=MARGIN_LEFT,
        top=Length(MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP),
        width=Length(SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT),
        height=Length(
            SLIDE_HEIGHT - MARGIN_BOTTOM - (MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP)
        ),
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


if set(get_args(ColorKey.__value__)) != set(SlideMaster.COLORS):
    raise RuntimeError("ColorKey literal and SlideMaster.COLORS keys are out of sync.")


def _resolve_color(key: ColorKey) -> RGBColor:
    """Resolve a validated SlideMaster color token to RGBColor."""
    if not isinstance(key, str) or key not in SlideMaster.COLORS:
        raise ValueError(f"Unknown color_key={key!r}; must be a SlideMaster.COLORS token.")
    return SlideMaster.COLORS[key]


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
            or float(self.font_pt) not in SlideMaster.ALLOWED_FONT_PTS
        ):
            raise ValueError(
                f"Forbidden font_pt={self.font_pt}; use a SlideMaster.FONT_PT_* token."
            )
        if (
            not isinstance(self.font_family, str)
            or self.font_family not in SlideMaster.ALLOWED_FONT_FAMILIES
        ):
            raise ValueError(f"Forbidden font_family={self.font_family!r}.")
        _resolve_color(self.color_key)
        if self.max_lines is not None:
            _pos_int(self.max_lines)
        for spacing in (self.space_after_pt, self.hanging_indent_pt):
            if spacing is not None:
                _non_neg_float(spacing)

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


class LayoutObserver(Protocol):
    """Protocol for observers listening to layout stack notifications."""

    def __call__(self, box: BoundingBox, specs: Sequence[ParagraphSpec], /) -> None: ...


_LAYOUT_OBSERVERS: ContextVar[tuple[LayoutObserver, ...]] = ContextVar(
    "layout_observers", default=()
)


@contextmanager
def observe_layout(observer: LayoutObserver) -> Generator[None, None, None]:
    """Register a callable observer for paragraph stack layout notifications within this context."""
    if not callable(observer):
        raise TypeError(f"Layout observer must be callable, got {type(observer).__name__}.")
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
        """Validate and notify registered layout observers of a paragraph stack and its box."""
        _require(box, BoundingBox)
        for s in specs:
            _require(s, ParagraphSpec)
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, specs)

    @staticmethod
    def _write_paragraph(tf: TextFrame, spec: ParagraphSpec, *, reuse_first: bool = False) -> None:
        """Populate and style a single OpenXML paragraph from a validated ParagraphSpec."""
        p = tf.paragraphs[0] if reuse_first else tf.add_paragraph()
        p.text = spec.text or ""
        p.font.name = spec.font_family
        p.font.size = _pt(spec.font_pt)
        p.line_spacing = _pt(spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER)
        p.font.bold = spec.bold
        p.font.color.rgb = SlideMaster.COLORS[spec.color_key]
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
        bg_color: ColorKey | None = None,
        border_color: ColorKey | None = None,
        border_width_pt: float = 1.0,
    ) -> Shape:
        """Add a rounded rectangular card shape accepting only SlideMaster ColorKey tokens."""
        _require(box, BoundingBox)
        bg_rgb = None if bg_color is None else _resolve_color(bg_color)
        border_rgb = None if border_color is None else _resolve_color(border_color)
        line_w = _pt(border_width_pt)

        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, box.left, box.top, box.width, box.height
        )
        if bg_rgb is not None:
            shape.fill.solid()
            shape.fill.fore_color.rgb = bg_rgb
        else:
            shape.fill.background()

        if border_rgb is not None and line_w > 0:
            shape.line.color.rgb = border_rgb
            shape.line.width = line_w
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
    def add_styled_textbox(
        cls,
        slide: Slide,
        box: BoundingBox,
        text: str,
        *,
        font_pt: float = SlideMaster.FONT_PT_BODY,
        color_key: ColorKey = "text_dark",
        bold: bool = False,
        alignment: PP_ALIGN | None = None,
        vertical_anchor: MSO_ANCHOR | None = MSO_ANCHOR.MIDDLE,
        font_family: str = SlideMaster.FONT_FAMILY_PRIMARY,
        max_lines: int | None = None,
        is_heading: bool | None = None,
    ) -> Shape:
        """Add a single-paragraph styled textbox."""
        spec = ParagraphSpec(
            text,
            font_pt,
            color_key,
            bold,
            alignment,
            font_family,
            max_lines=max_lines,
            is_heading=is_heading,
        )
        return cls.add_styled_paragraph_stack(slide, box, (spec,), vertical_anchor=vertical_anchor)

    @classmethod
    def add_styled_card(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        bg_color: ColorKey | None = "bg_light",
        border_color: ColorKey | None = "border",
        border_width_pt: float = 1.0,
        max_ratio_x: float = 1.0,
        max_ratio_y: float = 1.0,
        vertical_anchor: MSO_ANCHOR | None = None,
    ) -> Shape:
        """Render a rounded card and populate an inset paragraph stack."""
        inner = _require(box, BoundingBox).inset(
            SlideMaster.CARD_PADDING_X,
            SlideMaster.CARD_PADDING_Y,
            max_ratio_x=max_ratio_x,
            max_ratio_y=max_ratio_y,
        )
        for s in specs:
            _require(s, ParagraphSpec)
        cls.add_card(slide, box, bg_color, border_color, border_width_pt)
        return cls.add_styled_paragraph_stack(slide, inner, specs, vertical_anchor=vertical_anchor)

    @classmethod
    def add_table(
        cls,
        slide: Slide,
        box: BoundingBox,
        cell_grid: Sequence[Sequence[tuple[ParagraphSpec, ColorKey]]],
    ) -> GraphicFrame:
        """Render a 2D grid of (ParagraphSpec, fill ColorKey) cells and notify observers."""
        _require(box, BoundingBox)
        if not cell_grid or not cell_grid[0]:
            raise ValueError("Table cell_grid cannot be empty.")
        num_rows, num_cols = len(cell_grid), len(cell_grid[0])
        if any(len(row) != num_cols for row in cell_grid):
            raise ValueError("All rows in table cell_grid must have equal column count.")
        col_w, row_h = Length(int(box.width / num_cols)), Length(int(box.height / num_rows))
        pad_x = _pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        pad_y = _pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        eff_w = Length(_emu(col_w - pad_x * 2, min_val=1))
        eff_h = Length(_emu(row_h - pad_y * 2, min_val=1))
        resolved = [
            [(_require(spec, ParagraphSpec), _resolve_color(bg)) for spec, bg in row]
            for row in cell_grid
        ]

        frame = slide.shapes.add_table(num_rows, num_cols, box.left, box.top, box.width, box.height)
        for c in range(num_cols):
            frame.table.columns[c].width = col_w
        for r, row in enumerate(resolved):
            frame.table.rows[r].height = row_h
            for c, (spec, bg_rgb) in enumerate(row):
                cell_box = BoundingBox(
                    Length(int(box.left + c * col_w + pad_x)),
                    Length(int(box.top + r * row_h + pad_y)),
                    eff_w,
                    eff_h,
                )
                cls.notify_paragraph_stack(cell_box, (spec,))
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
    def _style_chart(
        chart: Chart, chart_type: XL_CHART_TYPE, font_family: str, colors: Sequence[RGBColor]
    ) -> None:
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = font_family
        chart.legend.font.size = _pt(SlideMaster.FONT_PT_CAPTION)
        for axis_attr in ("category_axis", "value_axis"):
            with suppress(ValueError):
                tick_font = getattr(chart, axis_attr).tick_labels.font
                tick_font.name = font_family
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
        *,
        font_family: str = SlideMaster.FONT_FAMILY_PRIMARY,
    ) -> None:
        """Validate chart inputs, add styled OpenXML chart, and notify label observers."""
        _require(box, BoundingBox)
        if (
            not categories
            or not series
            or not series_colors
            or font_family not in SlideMaster.ALLOWED_FONT_FAMILIES
            or any(len(vals) != len(categories) for _, vals in series)
            or (chart_type == XL_CHART_TYPE.PIE and len(series) != 1)
            or any(isinstance(v, bool) or not math.isfinite(v) for _, vals in series for v in vals)
        ):
            raise ValueError("Invalid chart categories, series, pie count, values, or font_family.")
        rgb_colors = tuple(_resolve_color(k) for k in series_colors)
        groups = (
            (categories, _CHART_CAT_WIDTH_RATIO, SlideMaster.FONT_PT_TABLE_COMPACT),
            ([name for name, _ in series], _CHART_SER_WIDTH_RATIO, SlideMaster.FONT_PT_CAPTION),
        )

        chart_data = ChartData()
        chart_data.categories = list(categories)
        for name, values in series:
            chart_data.add_series(name, list(values))

        frame: Any = slide.shapes.add_chart(
            chart_type, box.left, box.top, box.width, box.height, chart_data
        )
        cls._style_chart(frame.chart, chart_type, font_family, rgb_colors)
        for items, ratio, pt in groups:
            lbl_w = Length(_emu((box.width * ratio) / len(items), min_val=1))
            lbl_box = BoundingBox(box.left, box.top, lbl_w, box.height)
            for text in items:
                cls.notify_paragraph_stack(
                    lbl_box, (ParagraphSpec(text, pt, font_family=font_family, bold=True),)
                )

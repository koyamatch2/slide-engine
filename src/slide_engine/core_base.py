"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives.

Acts as the Single Source of Truth (SSOT) for design tokens and coordinates, while
isolating untyped python-pptx DOM manipulations behind type-safe primitives.
Maintains zero internal module dependencies to preserve a strict DAG.
"""

from __future__ import annotations

import math
import re
from collections.abc import Generator, Mapping, Sequence
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Final, Literal, Protocol

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length, Pt

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.shapes.autoshape import Shape
    from pptx.shapes.graphfrm import GraphicFrame
    from pptx.slide import Slide
    from pptx.table import Table, _Cell

__all__ = [
    "DEFAULT_INSET_MIN_H",
    "DEFAULT_INSET_MIN_W",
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

# =============================================================================
# 1. Geometry
# =============================================================================

DEFAULT_INSET_MIN_W: Final[Length] = Inches(0.400)
DEFAULT_INSET_MIN_H: Final[Length] = Inches(0.300)
_MAX_BOX_SPAN_EMU: Final[int] = int(Inches(50.0))
_ADAPTIVE_MAX_GAP_X_RATIO: Final[float] = 0.03
_ADAPTIVE_MAX_GAP_Y_RATIO: Final[float] = 0.04
_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_SER_WIDTH_RATIO: Final[float] = 0.80


def _pt(size: float) -> Length:
    """Convert point size to EMU Length inside the OpenXML anti-corruption layer."""
    return Length(Pt(size))


def clamp_length(
    value: int | float | Length,
    min_val: int | float | Length | None = None,
    max_val: int | float | Length | None = None,
) -> Length:
    """Clamp an EMU or numeric value within optional minimum and maximum bounds."""
    val_int = int(value)
    if min_val is not None:
        val_int = max(val_int, int(min_val))
    if max_val is not None:
        val_int = min(val_int, int(max_val))
    return Length(val_int)


def natural_sort_key(value: object) -> tuple[tuple[int, int, str], ...]:
    """Return natural sort key ordering numeric segments numerically (e.g., CORE-2 < CORE-10 < CORE-100)."""
    return tuple(
        (0, int(part), "") if part.isdigit() else (1, 0, part.lower())
        for part in re.split(r"(\d+)", str(value))
        if part
    )


@dataclass(frozen=True, slots=True)
class BoundingBox:
    """Represents a 2D rectangular bounding box on a slide canvas."""

    left: Length
    top: Length
    width: Length
    height: Length

    def __post_init__(self) -> None:
        """Enforce positive dimensions and reject double-scaled EMU coordinates."""
        if int(self.width) <= 0 or int(self.height) <= 0:
            raise ValueError(
                f"BoundingBox width ({self.width}) and height ({self.height}) must be positive."
            )
        if any(
            int(v) < -_MAX_BOX_SPAN_EMU or int(v) > _MAX_BOX_SPAN_EMU
            for v in (self.left, self.top, self.width, self.height)
        ):
            raise ValueError(
                "BoundingBox coordinates out of physical bounds (possible double Inches() scaling)."
            )

    @property
    def right(self) -> Length:
        """Calculate right boundary."""
        return Length(self.left + self.width)

    @property
    def bottom(self) -> Length:
        """Calculate bottom boundary."""
        return Length(self.top + self.height)

    def inset(
        self,
        pad_x: Length,
        pad_y: Length | None = None,
        *,
        max_ratio_x: float = 1.0,
        max_ratio_y: float = 1.0,
    ) -> BoundingBox:
        """Create a new inner bounding box reduced by padding with safety floor limits."""
        raw_pad_y = pad_x if pad_y is None else pad_y
        eff_pad_x = min(int(pad_x), int(self.width * max_ratio_x))
        eff_pad_y = min(int(raw_pad_y), int(self.height * max_ratio_y))
        inner_w = Length(max(int(DEFAULT_INSET_MIN_W), int(self.width - eff_pad_x * 2)))
        inner_h = Length(max(int(DEFAULT_INSET_MIN_H), int(self.height - eff_pad_y * 2)))
        return BoundingBox(
            Length(self.left + eff_pad_x), Length(self.top + eff_pad_y), inner_w, inner_h
        )

    def split_horizontal(
        self, ratio: float = 0.5, gap: Length | None = None
    ) -> tuple[BoundingBox, BoundingBox]:
        """Split this bounding box horizontally into left and right panes."""
        eff_gap = SlideMaster.SPLIT_GAP if gap is None else gap
        available_width = self.width - eff_gap
        left_width = Length(int(available_width * ratio))
        right_width = Length(int(available_width * (1.0 - ratio)))
        right_left = Length(self.left + left_width + eff_gap)
        return (
            BoundingBox(self.left, self.top, left_width, self.height),
            BoundingBox(right_left, self.top, right_width, self.height),
        )

    def split_horizontal_left(self, width: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split this bounding box horizontally with a fixed-width left pane."""
        offset = width + gap
        left_box = BoundingBox(self.left, self.top, width, self.height)
        right_box = BoundingBox(
            Length(self.left + offset), self.top, Length(self.width - offset), self.height
        )
        return left_box, right_box

    def split_vertical_top(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split this bounding box vertically with a fixed-height top pane."""
        offset = height + gap
        top_box = BoundingBox(self.left, self.top, self.width, height)
        bottom_box = BoundingBox(
            self.left, Length(self.top + offset), self.width, Length(self.height - offset)
        )
        return top_box, bottom_box

    def split_vertical_bottom(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split this bounding box vertically with a fixed-height bottom pane."""
        top_h = Length(self.height - height - gap)
        top_box = BoundingBox(self.left, self.top, self.width, top_h)
        bottom_box = BoundingBox(self.left, Length(self.top + top_h + gap), self.width, height)
        return top_box, bottom_box

    def sub_grid(
        self,
        rows: int,
        cols: int,
        gap_x: Length,
        gap_y: Length | None = None,
    ) -> list[BoundingBox]:
        """Compute sub-bounding boxes for a regular grid in row-major order."""
        eff_gap_y = gap_x if gap_y is None else gap_y
        cell_w = Length(int((self.width - gap_x * (cols - 1)) / cols))
        cell_h = Length(int((self.height - eff_gap_y * (rows - 1)) / rows))
        return [
            BoundingBox(
                Length(self.left + c_idx * (cell_w + gap_x)),
                Length(self.top + r_idx * (cell_h + eff_gap_y)),
                cell_w,
                cell_h,
            )
            for r_idx in range(rows)
            for c_idx in range(cols)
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
        """Compute adaptive sub-grid bounding boxes that automatically adapt columns and rows."""
        if num_items <= 0:
            return []
        max_cols = max(1, min(num_items, int(self.width / min_col_width)))
        rows = math.ceil(num_items / max_cols)
        cols = math.ceil(num_items / rows) if balance_rows else max_cols
        eff_gap_x = clamp_length(gap_x, max_val=self.width * _ADAPTIVE_MAX_GAP_X_RATIO)
        eff_gap_y = clamp_length(
            gap_x if gap_y is None else gap_y, max_val=self.height * _ADAPTIVE_MAX_GAP_Y_RATIO
        )
        return self.sub_grid(rows, cols, eff_gap_x, eff_gap_y)[:num_items]


# =============================================================================
# 2. Design Tokens (SSOT)
# =============================================================================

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
    """Design system constants, slide dimensions, and typography tokens."""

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

    COLORS: Final[Mapping[ColorKey, RGBColor]] = {
        "primary": RGBColor(16, 44, 87),  # Deep Navy
        "secondary": RGBColor(53, 95, 142),  # Steel Blue
        "accent": RGBColor(218, 98, 43),  # Burnt Orange
        "text_dark": RGBColor(33, 37, 41),  # Off-Black
        "text_light": RGBColor(248, 249, 250),  # Off-White
        "text_muted": RGBColor(108, 117, 125),  # Gray
        "bg_light": RGBColor(245, 247, 250),  # Light Cool Gray
        "bg_white": RGBColor(255, 255, 255),  # Pure White
        "border": RGBColor(222, 226, 230),  # Border Gray
        "fallback_bg": RGBColor(255, 243, 205),  # Soft Amber
    }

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


# =============================================================================
# 3. Typography Spec & Layout Observer
# =============================================================================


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
        """Enforce SlideMaster design token contracts on paragraph construction."""
        if float(self.font_pt) not in SlideMaster.ALLOWED_FONT_PTS:
            raise ValueError(
                f"Forbidden font_pt={self.font_pt}; must use a SlideMaster.FONT_PT_* token."
            )
        if self.font_family not in SlideMaster.ALLOWED_FONT_FAMILIES:
            raise ValueError(f"Forbidden font_family='{self.font_family}'.")
        if self.color_key not in SlideMaster.COLORS:
            raise ValueError(f"Unknown color_key='{self.color_key}'.")
        if self.max_lines is not None and self.max_lines <= 0:
            raise ValueError(f"max_lines must be >= 1 when specified, got {self.max_lines}.")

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

    def __call__(self, box: BoundingBox, specs: Sequence[ParagraphSpec], /) -> None:
        """Receive layout bounding box and paragraph specifications."""
        ...


_LAYOUT_OBSERVERS: ContextVar[tuple[LayoutObserver, ...]] = ContextVar(
    "layout_observers", default=()
)


@contextmanager
def observe_layout(observer: LayoutObserver) -> Generator[None, None, None]:
    """Register an observer for paragraph stack layout notifications within this context."""
    current = _LAYOUT_OBSERVERS.get()
    token = _LAYOUT_OBSERVERS.set((*current, observer))
    try:
        yield
    finally:
        _LAYOUT_OBSERVERS.reset(token)


# =============================================================================
# 4. OpenXML Shape Primitives
# =============================================================================


class ShapeBuilder:
    """Type-safe primitives for constructing PowerPoint shapes, tables, and charts."""

    @staticmethod
    def clean_slide_canvas(slide: Slide) -> None:
        """Purge all slide-level shapes from the slide canvas while preserving master backgrounds."""
        for shape in list(slide.shapes):
            sp_elem = shape.element
            sp_elem.getparent().remove(sp_elem)

    @staticmethod
    def purge_existing_slides(prs: PresentationType) -> None:
        """Purge all pre-existing dummy slides from the master presentation."""
        for i in range(len(prs.slides) - 1, -1, -1):
            r_id = prs.slides._sldIdLst[i].rId
            prs.part.drop_rel(r_id)
            del prs.slides._sldIdLst[i]

    @staticmethod
    def add_card(
        slide: Slide,
        box: BoundingBox,
        bg_color: ColorKey | None = None,
        border_color: ColorKey | None = None,
        border_width_pt: float = 1.0,
    ) -> Shape:
        """Add a rounded rectangular card shape accepting only SlideMaster ColorKey tokens."""
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, box.left, box.top, box.width, box.height
        )
        if bg_color is not None:
            if not isinstance(bg_color, str) or bg_color not in SlideMaster.COLORS:
                raise ValueError(f"Invalid bg_color token: {bg_color!r}")
            shape.fill.solid()
            shape.fill.fore_color.rgb = SlideMaster.COLORS[bg_color]
        else:
            shape.fill.background()

        if border_color is not None:
            if not isinstance(border_color, str) or border_color not in SlideMaster.COLORS:
                raise ValueError(f"Invalid border_color token: {border_color!r}")
            shape.line.color.rgb = SlideMaster.COLORS[border_color]
            shape.line.width = _pt(border_width_pt)
        else:
            shape.line.fill.background()
        return shape

    @staticmethod
    def add_textbox(slide: Slide, box: BoundingBox) -> Shape:
        """Add an empty text box with zero internal margins."""
        textbox = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        tf = textbox.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0)
        tf.margin_right = Inches(0)
        tf.margin_top = Inches(0)
        tf.margin_bottom = Inches(0)
        return textbox

    @classmethod
    def notify_paragraph_stack(cls, box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        """Notify registered layout observers of a paragraph stack and its bounding box."""
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, specs)

    @classmethod
    def add_paragraph_from_spec(
        cls, tf: Any, spec: ParagraphSpec, *, is_first: bool = False
    ) -> Any:
        """Add and format a styled paragraph from a ParagraphSpec instance."""
        p = (
            tf.paragraphs[0]
            if (is_first and len(tf.paragraphs) > 0 and not tf.paragraphs[0].text)
            else tf.add_paragraph()
        )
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
        if spec.hanging_indent_pt is not None and spec.hanging_indent_pt > 0:
            indent_emu = int(_pt(spec.hanging_indent_pt))
            p_pr = p._p.get_or_add_pPr()
            p_pr.set("marL", str(indent_emu))
            p_pr.set("indent", str(-indent_emu))
        return p

    @classmethod
    def add_styled_paragraph_stack(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        vertical_anchor: MSO_ANCHOR | None = None,
    ) -> Shape:
        """Create a textbox and render a vertical stack of styled paragraphs."""
        cls.notify_paragraph_stack(box, specs)
        tb = cls.add_textbox(slide, box)
        if vertical_anchor is not None:
            tb.text_frame.vertical_anchor = vertical_anchor
        valid_specs = [s for s in specs if s.text and s.text.strip()]
        for idx, spec in enumerate(valid_specs):
            cls.add_paragraph_from_spec(tb.text_frame, spec, is_first=(idx == 0))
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
        space_after_pt: float | None = None,
        max_lines: int | None = None,
        is_heading: bool | None = None,
        hanging_indent_pt: float | None = None,
    ) -> Shape:
        """Add a complete textbox with styled single-paragraph text."""
        spec = ParagraphSpec(
            text=text,
            font_pt=font_pt,
            color_key=color_key,
            bold=bold,
            alignment=alignment,
            font_family=font_family,
            space_after_pt=space_after_pt,
            max_lines=max_lines,
            is_heading=is_heading,
            hanging_indent_pt=hanging_indent_pt,
        )
        return cls.add_styled_paragraph_stack(slide, box, [spec], vertical_anchor=vertical_anchor)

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
        cls.add_card(
            slide,
            box,
            bg_color=bg_color,
            border_color=border_color,
            border_width_pt=border_width_pt,
        )
        inner = box.inset(
            SlideMaster.CARD_PADDING_X,
            SlideMaster.CARD_PADDING_Y,
            max_ratio_x=max_ratio_x,
            max_ratio_y=max_ratio_y,
        )
        return cls.add_styled_paragraph_stack(slide, inner, specs, vertical_anchor=vertical_anchor)

    @staticmethod
    def _init_table_frame(
        slide: Slide,
        box: BoundingBox,
        num_rows: int,
        num_cols: int,
        col_w: Length,
        row_h: Length,
    ) -> tuple[GraphicFrame, Table]:
        """Create OpenXML table shape and assign uniform column widths and row heights."""
        table_shape = slide.shapes.add_table(
            num_rows, num_cols, box.left, box.top, box.width, box.height
        )
        table = table_shape.table
        for col_idx in range(num_cols):
            table.columns[col_idx].width = col_w
        for r_idx in range(num_rows):
            table.rows[r_idx].height = row_h
        return table_shape, table

    @classmethod
    def _format_table_cell(
        cls, cell: _Cell, spec: ParagraphSpec, bg_key: ColorKey, pad_x: Length, pad_y: Length
    ) -> None:
        """Apply fill, physical margins, and typography to a single OpenXML table cell."""
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.fill.solid()
        cell.fill.fore_color.rgb = SlideMaster.COLORS[bg_key]
        cell.margin_left = pad_x
        cell.margin_right = pad_x
        cell.margin_top = pad_y
        cell.margin_bottom = pad_y
        cell.text_frame.word_wrap = True
        cls.add_paragraph_from_spec(cell.text_frame, spec, is_first=True)

    @classmethod
    def add_table(
        cls,
        slide: Slide,
        box: BoundingBox,
        cell_grid: Sequence[Sequence[tuple[ParagraphSpec, ColorKey]]],
    ) -> GraphicFrame:
        """Render a 2D grid of (ParagraphSpec, fill ColorKey) cells and notify observers."""
        if not cell_grid or not cell_grid[0]:
            raise ValueError("Table cell_grid cannot be empty.")
        num_rows, num_cols = len(cell_grid), len(cell_grid[0])
        if any(len(row) != num_cols for row in cell_grid):
            raise ValueError("All rows in table cell_grid must have equal column count.")

        col_w = Length(int(box.width / num_cols))
        row_h = Length(int(box.height / num_rows))
        pad_x = _pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        pad_y = _pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        eff_w = Length(max(0, int(col_w - pad_x * 2)))
        eff_h = Length(max(0, int(row_h - pad_y * 2)))

        table_shape, table = cls._init_table_frame(slide, box, num_rows, num_cols, col_w, row_h)
        for r_idx, row_cells in enumerate(cell_grid):
            for col_idx, (spec, bg_key) in enumerate(row_cells):
                cell_box = BoundingBox(
                    Length(int(box.left + col_idx * col_w + pad_x)),
                    Length(int(box.top + r_idx * row_h + pad_y)),
                    eff_w,
                    eff_h,
                )
                cls.notify_paragraph_stack(cell_box, [spec])
                cls._format_table_cell(table.cell(r_idx, col_idx), spec, bg_key, pad_x, pad_y)
        return table_shape

    @staticmethod
    def _style_chart_axes(chart: Any, font_family: str) -> None:
        """Apply uniform legible font styling to category and value axes."""
        for axis_attr in ("category_axis", "value_axis"):
            try:
                axis = getattr(chart, axis_attr, None)
                if axis is not None and hasattr(axis, "tick_labels"):
                    axis.tick_labels.font.name = font_family
                    axis.tick_labels.font.size = _pt(SlideMaster.FONT_PT_TABLE_COMPACT)
            except (ValueError, KeyError, AttributeError):
                pass

    @staticmethod
    def _style_chart_fills(
        chart: Any, chart_type: XL_CHART_TYPE, colors: Sequence[RGBColor]
    ) -> None:
        """Apply solid fills to series or individual pie slices."""
        if not colors:
            return
        targets = (
            chart.series[0].points
            if (chart_type == XL_CHART_TYPE.PIE and chart.series)
            else chart.series
        )
        for idx, target in enumerate(targets):
            target.format.fill.solid()
            target.format.fill.fore_color.rgb = colors[idx % len(colors)]

    @classmethod
    def _notify_chart_labels(
        cls,
        box: BoundingBox,
        categories: Sequence[str],
        series: Sequence[tuple[str, Sequence[float]]],
        font_family: str,
    ) -> None:
        """Emit virtual paragraph stack notifications for chart category and series labels."""
        groups: tuple[tuple[Sequence[str], float, float], ...] = (
            (categories, _CHART_CAT_WIDTH_RATIO, SlideMaster.FONT_PT_TABLE_COMPACT),
            ([name for name, _ in series], _CHART_SER_WIDTH_RATIO, SlideMaster.FONT_PT_CAPTION),
        )
        for items, width_ratio, font_pt in groups:
            if items:
                lbl_box = BoundingBox(
                    box.left,
                    box.top,
                    Length(int((box.width * width_ratio) / len(items))),
                    box.height,
                )
                for text in items:
                    cls.notify_paragraph_stack(
                        lbl_box, [ParagraphSpec(text, font_pt, font_family=font_family, bold=True)]
                    )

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
        """Build chart data, add styled OpenXML chart, and notify label observers."""
        chart_data = CategoryChartData()
        chart_data.categories = list(categories)
        for name, values in series:
            chart_data.add_series(name, list(values))

        chart_shape = slide.shapes.add_chart(
            chart_type,
            box.left,
            box.top,
            box.width,
            box.height,
            chart_data,  # type: ignore[arg-type]
        )
        chart: Any = getattr(chart_shape, "chart", chart_shape)
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.legend.font.name = font_family
        chart.legend.font.size = _pt(SlideMaster.FONT_PT_CAPTION)
        cls._style_chart_axes(chart, font_family)
        cls._style_chart_fills(chart, chart_type, [SlideMaster.COLORS[k] for k in series_colors])
        cls._notify_chart_labels(box, categories, series, font_family)

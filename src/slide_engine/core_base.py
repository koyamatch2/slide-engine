"""Core base module providing layout, geometry, typography, and styling primitives.

This module acts as the Single Source of Truth (SSOT) for design tokens,
coordinates, slide master layout resolution, and shape canvas manipulations.
It maintains zero external application dependencies to preserve a strict DAG.
"""

from __future__ import annotations

import math
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Final, Literal

from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length, Pt

ColorType = RGBColor
ColorKey = Literal[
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
    "fallback_text",
]

# BoundingBox Inset Default Minimum Dimensions
DEFAULT_INSET_MIN_W: Final[Length] = Inches(0.400)
DEFAULT_INSET_MIN_H: Final[Length] = Inches(0.300)

# Slide Layout Resolution Constants
LAYOUT_NAME_TARGETS: Final[Mapping[str, tuple[str, ...]]] = {
    "cover": ("title", "cover", "タイトル", "表紙"),
    "agenda": ("section", "header", "中扉", "セクション"),
    "body": ("blank", "title and content", "白紙", "コンテンツ"),
    "blank": ("blank", "白紙"),
}
DEFAULT_LAYOUT_TARGETS: Final[tuple[str, ...]] = ("blank", "白紙")
FALLBACK_LAYOUT_INDEX_COVER: Final[int] = 0
FALLBACK_LAYOUT_INDEX_BLANK: Final[int] = 6

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.shapes.autoshape import Shape
    from pptx.shapes.graphfrm import GraphicFrame
    from pptx.slide import Slide, SlideLayout
    from pptx.table import _Cell


@dataclass(frozen=True)
class BoundingBox:
    """Represents a 2D rectangular bounding box on a slide canvas."""

    left: Length
    top: Length
    width: Length
    height: Length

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
        min_w: Length | None = None,
        min_h: Length | None = None,
    ) -> BoundingBox:
        """Create a new inner bounding box reduced by padding with safety limits."""
        raw_pad_y = pad_x if pad_y is None else pad_y
        eff_pad_x = Length(min(int(pad_x), int(self.width * max_ratio_x)))
        eff_pad_y = Length(min(int(raw_pad_y), int(self.height * max_ratio_y)))

        default_min_w = DEFAULT_INSET_MIN_W if min_w is None else min_w
        default_min_h = DEFAULT_INSET_MIN_H if min_h is None else min_h

        inner_w = Length(max(int(default_min_w), int(self.width - (eff_pad_x * 2))))
        inner_h = Length(max(int(default_min_h), int(self.height - (eff_pad_y * 2))))

        return BoundingBox(
            left=Length(self.left + eff_pad_x),
            top=Length(self.top + eff_pad_y),
            width=inner_w,
            height=inner_h,
        )

    def scale_height(self, ratio: float) -> Length:
        """Scale box height by a floating-point multiplier."""
        return Length(int(self.height * ratio))

    def scale_width(self, ratio: float) -> Length:
        """Scale box width by a floating-point multiplier."""
        return Length(int(self.width * ratio))

    def split_horizontal(
        self,
        ratio: float,
        gap: Length,
    ) -> tuple[BoundingBox, BoundingBox]:
        """Split this bounding box horizontally into left and right panes.

        Args:
            ratio: Width ratio for the left pane (0.0 to 1.0).
            gap: Space between left and right panes.

        Returns:
            Tuple of (left_box, right_box).
        """
        available_width = self.width - gap
        left_width = Length(int(available_width * ratio))
        right_width = Length(int(available_width * (1.0 - ratio)))
        right_left = Length(self.left + left_width + gap)

        left_box = BoundingBox(self.left, self.top, left_width, self.height)
        right_box = BoundingBox(right_left, self.top, right_width, self.height)
        return left_box, right_box

    def split_vertical_top(
        self,
        height: Length,
        gap: Length,
    ) -> tuple[BoundingBox, BoundingBox]:
        """Split this bounding box vertically with a fixed-height top pane.

        Args:
            height: Fixed height for the top pane.
            gap: Vertical space between top and bottom panes.

        Returns:
            Tuple of (top_box, bottom_box).
        """
        offset = height + gap
        top_box = BoundingBox(self.left, self.top, self.width, height)
        bottom_box = BoundingBox(
            left=self.left,
            top=Length(self.top + offset),
            width=self.width,
            height=Length(self.height - offset),
        )
        return top_box, bottom_box

    def sub_grid(
        self,
        rows: int,
        cols: int,
        gap_x: Length,
        gap_y: Length | None = None,
        *,
        max_gap_x_ratio: float = 1.0,
        max_gap_y_ratio: float = 1.0,
    ) -> list[BoundingBox]:
        """Compute sub-bounding boxes for a regular grid in row-major order."""
        eff_gap_x = Length(min(int(gap_x), int(self.width * max_gap_x_ratio)))
        raw_gap_y = gap_x if gap_y is None else gap_y
        eff_gap_y = Length(min(int(raw_gap_y), int(self.height * max_gap_y_ratio)))

        cell_w = Length(int((self.width - eff_gap_x * (cols - 1)) / cols))
        cell_h = Length(int((self.height - eff_gap_y * (rows - 1)) / rows))

        grid: list[BoundingBox] = []
        for r_idx in range(rows):
            for c_idx in range(cols):
                c_left = Length(self.left + c_idx * (cell_w + eff_gap_x))
                c_top = Length(self.top + r_idx * (cell_h + eff_gap_y))
                grid.append(BoundingBox(c_left, c_top, cell_w, cell_h))
        return grid

    def adaptive_grid(
        self,
        num_items: int,
        min_col_width: Length,
        gap_x: Length,
        gap_y: Length | None = None,
        *,
        balance_rows: bool = True,
        max_gap_x_ratio: float = 0.03,
        max_gap_y_ratio: float = 0.04,
    ) -> list[BoundingBox]:
        """Compute adaptive sub-grid bounding boxes that automatically adapt columns and rows.

        Args:
            num_items: Total number of items to arrange.
            min_col_width: Minimum allowable column width before reducing columns.
            gap_x: Horizontal gap between grid cells.
            gap_y: Optional vertical gap between cells (defaults to gap_x).
            balance_rows: If True, balances column count across rows (e.g. 4 items in max 3 cols -> 2x2).
            max_gap_x_ratio: Maximum allowable horizontal gap ratio relative to width.
            max_gap_y_ratio: Maximum allowable vertical gap ratio relative to height.

        Returns:
            List of BoundingBox objects for each cell up to num_items.
        """
        if num_items <= 0:
            return []

        max_cols = max(1, min(num_items, int(self.width / min_col_width)))
        rows = math.ceil(num_items / max_cols)
        cols = math.ceil(num_items / rows) if balance_rows else max_cols

        eff_gap_y = gap_x if gap_y is None else gap_y
        all_cells = self.sub_grid(
            rows=rows,
            cols=cols,
            gap_x=gap_x,
            gap_y=eff_gap_y,
            max_gap_x_ratio=max_gap_x_ratio,
            max_gap_y_ratio=max_gap_y_ratio,
        )
        return all_cells[:num_items]


def clamp_length(
    value: int | float | Length,
    min_val: int | float | Length | None = None,
    max_val: int | float | Length | None = None,
) -> Length:
    """Clamp an EMU or integer value within optional minimum and maximum bounds."""
    val_int = int(value)
    if min_val is not None:
        val_int = max(val_int, int(min_val))
    if max_val is not None:
        val_int = min(val_int, int(max_val))
    return Length(val_int)


class SlideMaster:
    """Design system constants, slide dimensions, and master layout resolver."""

    # 16:9 Slide Dimensions
    SLIDE_WIDTH = Inches(13.333)
    SLIDE_HEIGHT = Inches(7.500)

    # Margins and content bounds
    MARGIN_LEFT = Inches(0.800)
    MARGIN_RIGHT = Inches(0.800)
    MARGIN_TOP = Inches(0.600)
    MARGIN_BOTTOM = Inches(0.600)

    # Header parameters
    HEADER_HEIGHT = Inches(1.000)
    HEADER_BODY_GAP = Inches(0.200)

    # Standard body content box (without lead text)
    CONTENT_BOX = BoundingBox(
        left=MARGIN_LEFT,
        top=Length(MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP),
        width=Length(SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT),
        height=Length(
            SLIDE_HEIGHT - MARGIN_BOTTOM - (MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP)
        ),
    )

    # Half content box for 50/50 split left pane (SSOT: derived below via split_horizontal)
    CONTENT_BOX_LEFT_HALF: BoundingBox

    # Header parameters
    HEADER_HEIGHT = Inches(1.000)

    # Lead text offset parameters
    LEAD_TEXT_HEIGHT = Inches(0.600)
    LEAD_TEXT_GAP = Inches(0.250)

    # Common Spacing Constants (SSOT)
    GRID_GAP = Inches(0.200)
    CARD_PADDING_X = Inches(0.200)
    CARD_PADDING_Y = Inches(0.160)
    SPLIT_GAP = Inches(0.400)

    # Table Cell Margin Constants (SSOT)
    TABLE_CELL_MARGIN_X_PT: float = 3.0
    TABLE_CELL_MARGIN_Y_PT: float = 1.5

    # Table Compact Thresholds (Rule.md §3-4 Special Case 1)
    TABLE_COMPACT_ROW_THRESHOLD: int = 8
    TABLE_COMPACT_COL_THRESHOLD: int = 4

    # Chart Label Width Ratios
    CHART_CATEGORY_LABEL_WIDTH_RATIO: float = 0.85
    CHART_SERIES_LABEL_WIDTH_RATIO: float = 0.80

    # Color Palette (Enterprise Navy & Neutral Standard)
    COLORS: Final[Mapping[ColorKey, RGBColor]] = {
        "primary": RGBColor(16, 44, 87),       # Deep Navy
        "secondary": RGBColor(53, 95, 142),    # Steel Blue
        "accent": RGBColor(218, 98, 43),       # Burnt Orange
        "text_dark": RGBColor(33, 37, 41),     # Off-Black
        "text_light": RGBColor(248, 249, 250), # Off-White
        "text_muted": RGBColor(108, 117, 125), # Gray
        "bg_light": RGBColor(245, 247, 250),   # Light Cool Gray
        "bg_white": RGBColor(255, 255, 255),   # Pure White
        "border": RGBColor(222, 226, 230),     # Border Gray
        "fallback_bg": RGBColor(255, 243, 205),# Soft Amber
        "fallback_text": RGBColor(133, 100, 4),# Amber Dark
    }

    # Typography Font Families
    FONT_FAMILY_PRIMARY = "Meiryo UI"
    FONT_FAMILY_SECONDARY = "Arial"

    # Common Typography Constants (Fixed Points)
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

    # Fixed Line Height Multiplier
    LINE_HEIGHT_MULTIPLIER: float = 1.3

    @classmethod
    def get_body_box_with_lead(cls, has_lead_text: bool) -> tuple[BoundingBox | None, BoundingBox]:
        """Compute bounding boxes for optional lead text and remaining body content.

        Args:
            has_lead_text: Whether lead text is present.

        Returns:
            A tuple of (lead_box, remaining_body_box).
        """
        if not has_lead_text:
            return None, cls.CONTENT_BOX

        lead_box, body_box = cls.CONTENT_BOX.split_vertical_top(
            cls.LEAD_TEXT_HEIGHT,
            cls.LEAD_TEXT_GAP,
        )
        return lead_box, body_box

    @classmethod
    def split_horizontal(
        cls,
        box: BoundingBox,
        split_ratio: float = 0.5,
        gap: Length | None = None,
    ) -> tuple[BoundingBox, BoundingBox]:
        """Split a bounding box horizontally into left and right panes.

        Args:
            box: Parent bounding box.
            split_ratio: Width ratio for the left pane (0.0 to 1.0).
            gap: Space between left and right panes.

        Returns:
            Tuple of (left_box, right_box).
        """
        effective_gap = cls.SPLIT_GAP if gap is None else gap
        return box.split_horizontal(split_ratio, effective_gap)

    @staticmethod
    def resolve_slide_layout(prs: PresentationType, slide_type: str) -> SlideLayout:
        """Resolve the appropriate master slide layout by name or fallback index.

        Args:
            prs: Presentation instance.
            slide_type: 'cover', 'agenda', 'body', or 'blank'.

        Returns:
            The resolved SlideLayout object.
        """
        targets = LAYOUT_NAME_TARGETS.get(slide_type, DEFAULT_LAYOUT_TARGETS)

        # Name-based match (case-insensitive)
        for layout in prs.slide_layouts:
            layout_name = layout.name.lower()
            if any(target in layout_name for target in targets):
                return layout

        # Fallback index logic: 0 for cover, 6 for blank, otherwise default first available
        if slide_type == "cover" and len(prs.slide_layouts) > FALLBACK_LAYOUT_INDEX_COVER:
            return prs.slide_layouts[FALLBACK_LAYOUT_INDEX_COVER]
        if len(prs.slide_layouts) > FALLBACK_LAYOUT_INDEX_BLANK:
            return prs.slide_layouts[FALLBACK_LAYOUT_INDEX_BLANK]
        return prs.slide_layouts[FALLBACK_LAYOUT_INDEX_COVER]


# Initialize CONTENT_BOX_LEFT_HALF derived directly from split_horizontal (SSOT)
SlideMaster.CONTENT_BOX_LEFT_HALF = SlideMaster.split_horizontal(SlideMaster.CONTENT_BOX)[0]


@dataclass(frozen=True)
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


class FontEngine:
    """Typography helper for point size conversions conforming to banned-api rule."""

    @staticmethod
    def pt(size: float) -> Length:
        """Safely construct a Pt instance conforming to banned-api rule."""
        return Length(Pt(size))


@dataclass(frozen=True)
class TableCellPlan:
    """Plan for an individual table cell layout, styling, and content."""

    row: int
    col: int
    box: BoundingBox
    spec: ParagraphSpec
    bg_color: RGBColor


@dataclass(frozen=True)
class TablePlan:
    """Overall layout plan for a styled table."""

    col_width: Length
    row_height: Length
    cells: tuple[TableCellPlan, ...]


def _resolve_table_row_colors(
    is_highlighted: bool,
    is_even: bool,
) -> tuple[RGBColor, ColorKey]:
    """Resolve background color and text color key for a table data row."""
    if is_highlighted:
        return SlideMaster.COLORS["fallback_bg"], "primary"
    if is_even:
        return SlideMaster.COLORS["bg_white"], "text_dark"
    return SlideMaster.COLORS["bg_light"], "text_dark"


def _plan_table_header_cells(
    box: BoundingBox,
    headers: Sequence[str],
    col_width: Length,
    pad_x: Length,
    pad_y: Length,
    eff_w: Length,
    eff_h: Length,
) -> list[TableCellPlan]:
    """Compute cell layout and specifications for table headers."""
    cells: list[TableCellPlan] = []
    for col_idx, header_text in enumerate(headers):
        cell_left = Length(int(box.left + col_idx * col_width))
        cell_box = BoundingBox(
            left=Length(int(cell_left + pad_x)),
            top=Length(int(box.top + pad_y)),
            width=eff_w,
            height=eff_h,
        )
        spec = ParagraphSpec(
            text=header_text,
            font_pt=SlideMaster.FONT_PT_TABLE_HEADER,
            color_key="text_light",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=1,
            is_heading=True,
        )
        cells.append(
            TableCellPlan(
                row=0,
                col=col_idx,
                box=cell_box,
                spec=spec,
                bg_color=SlideMaster.COLORS["primary"],
            )
        )
    return cells


def _plan_table_data_cells(
    box: BoundingBox,
    rows: Sequence[Sequence[str]],
    num_cols: int,
    col_width: Length,
    row_height: Length,
    pad_x: Length,
    pad_y: Length,
    eff_w: Length,
    eff_h: Length,
    cell_font_pt: float,
    highlight_row_index: int | None,
) -> list[TableCellPlan]:
    """Compute cell layout and specifications for table data rows."""
    cells: list[TableCellPlan] = []
    for row_idx, row_data in enumerate(rows):
        is_highlighted = highlight_row_index is not None and row_idx == highlight_row_index
        bg_col, text_color_key = _resolve_table_row_colors(
            is_highlighted, row_idx % 2 == 0
        )
        cell_top = Length(int(box.top + (row_idx + 1) * row_height))
        for col_idx in range(num_cols):
            cell_left = Length(int(box.left + col_idx * col_width))
            cell_box = BoundingBox(
                left=Length(int(cell_left + pad_x)),
                top=Length(int(cell_top + pad_y)),
                width=eff_w,
                height=eff_h,
            )
            cell_text = row_data[col_idx] if col_idx < len(row_data) else ""
            spec = ParagraphSpec(
                text=cell_text,
                font_pt=cell_font_pt,
                color_key=text_color_key,
                bold=is_highlighted,
                max_lines=None,
                is_heading=False,
            )
            cells.append(
                TableCellPlan(
                    row=row_idx + 1,
                    col=col_idx,
                    box=cell_box,
                    spec=spec,
                    bg_color=bg_col,
                )
            )
    return cells


def plan_table(
    box: BoundingBox,
    headers: Sequence[str],
    rows: Sequence[Sequence[str]],
    highlight_row_index: int | None = None,
) -> TablePlan:
    """Compute the complete layout, styling, and text plan for a table without pptx dependencies."""
    if not headers:
        raise ValueError("Table headers cannot be empty.")

    num_cols = len(headers)
    num_rows = len(rows) + 1

    col_width = Length(int(box.width / num_cols))
    row_height = Length(int(box.height / num_rows))

    is_compact = (
        len(rows) > SlideMaster.TABLE_COMPACT_ROW_THRESHOLD
        or len(headers) > SlideMaster.TABLE_COMPACT_COL_THRESHOLD
        or box.width < SlideMaster.CONTENT_BOX.width
    )
    cell_font_pt = (
        SlideMaster.FONT_PT_TABLE_COMPACT
        if is_compact
        else SlideMaster.FONT_PT_TABLE_CELL
    )

    pad_x = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
    pad_y = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
    eff_w = Length(max(0, int(col_width - pad_x * 2)))
    eff_h = Length(max(0, int(row_height - pad_y * 2)))

    header_cells = _plan_table_header_cells(
        box, headers, col_width, pad_x, pad_y, eff_w, eff_h
    )
    data_cells = _plan_table_data_cells(
        box,
        rows,
        num_cols,
        col_width,
        row_height,
        pad_x,
        pad_y,
        eff_w,
        eff_h,
        cell_font_pt,
        highlight_row_index,
    )

    return TablePlan(
        col_width=col_width,
        row_height=row_height,
        cells=tuple(header_cells + data_cells),
    )


class ShapeBuilder:
    """Helper methods for constructing PowerPoint shapes, borders, and text boxes."""

    @staticmethod
    def add_card(
        slide: Slide,
        box: BoundingBox,
        bg_color: RGBColor | None = None,
        border_color: RGBColor | None = None,
        border_width_pt: float = 1.0,
    ) -> Shape:
        """Add a rounded or standard rectangular card shape.

        Args:
            slide: Target slide.
            box: BoundingBox coordinates.
            bg_color: Fill color.
            border_color: Line border color.
            border_width_pt: Border width in points.

        Returns:
            The created Shape instance.
        """
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            box.left,
            box.top,
            box.width,
            box.height,
        )
        if bg_color is not None:
            shape.fill.solid()
            shape.fill.fore_color.rgb = bg_color
        else:
            shape.fill.background()

        if border_color is not None:
            shape.line.color.rgb = border_color
            shape.line.width = FontEngine.pt(border_width_pt)
        else:
            shape.line.fill.background()

        return shape

    @staticmethod
    def add_textbox(
        slide: Slide,
        box: BoundingBox,
        margin_zero: bool = True,
    ) -> Shape:
        """Add an empty text box with optional zero-margin reset.

        Args:
            slide: Target slide.
            box: BoundingBox coordinates.
            margin_zero: Whether to set text frame internal margins to 0.

        Returns:
            The created Shape instance.
        """
        textbox = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        tf = textbox.text_frame
        tf.word_wrap = True
        if margin_zero:
            tf.margin_left = Inches(0)
            tf.margin_right = Inches(0)
            tf.margin_top = Inches(0)
            tf.margin_bottom = Inches(0)
        return textbox

    @staticmethod
    def set_cell_solid_fill(cell: _Cell, color: RGBColor) -> None:
        """Apply solid fill and RGB color to a table cell."""
        cell.fill.solid()
        cell.fill.fore_color.rgb = color
        cell.margin_left = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        cell.margin_right = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        cell.margin_top = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        cell.margin_bottom = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)

    @classmethod
    def notify_paragraph_stack(
        cls,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
    ) -> None:
        """Hook point for paragraph stack layouts (intercepted by devtools and tests)."""
        pass

    @staticmethod
    def _resolve_table_row_colors(
        is_highlighted: bool,
        is_even: bool,
    ) -> tuple[RGBColor, ColorKey]:
        """Resolve background color and text color key for a table data row."""
        if is_highlighted:
            return SlideMaster.COLORS["fallback_bg"], "primary"
        if is_even:
            return SlideMaster.COLORS["bg_white"], "text_dark"
        return SlideMaster.COLORS["bg_light"], "text_dark"

    @classmethod
    def _render_table_header(
        cls,
        table: Any,
        box: BoundingBox,
        headers: Sequence[str],
        col_width: Length,
        pad_x: Length,
        pad_y: Length,
        eff_w: Length,
        eff_h: Length,
    ) -> None:
        """Render table header row cells, styling and notifying paragraph stack hook."""
        for col_idx, header_text in enumerate(headers):
            cell = table.cell(0, col_idx)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cls.set_cell_solid_fill(cell, SlideMaster.COLORS["primary"])

            cell_left = Length(int(box.left + col_idx * col_width))
            cell_box = BoundingBox(
                left=Length(int(cell_left + pad_x)),
                top=Length(int(box.top + pad_y)),
                width=eff_w,
                height=eff_h,
            )
            spec = ParagraphSpec(
                text=header_text,
                font_pt=SlideMaster.FONT_PT_TABLE_HEADER,
                color_key="text_light",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                max_lines=1,
                is_heading=True,
            )
            cls.notify_paragraph_stack(cell_box, [spec])

            tf = cell.text_frame
            tf.word_wrap = True
            cls.add_paragraph_from_spec(tf, spec, is_first=True)

    @classmethod
    def _render_table_data_rows(
        cls,
        table: Any,
        box: BoundingBox,
        rows: Sequence[Sequence[str]],
        num_cols: int,
        col_width: Length,
        row_height: Length,
        pad_x: Length,
        pad_y: Length,
        eff_w: Length,
        eff_h: Length,
        cell_font_pt: float,
        highlight_row_index: int | None,
    ) -> None:
        """Render table data row cells, styling and notifying paragraph stack hook."""
        for row_idx, row_data in enumerate(rows):
            is_highlighted = highlight_row_index is not None and row_idx == highlight_row_index
            bg_col, text_color_key = cls._resolve_table_row_colors(
                is_highlighted, row_idx % 2 == 0
            )

            cell_top = Length(int(box.top + (row_idx + 1) * row_height))
            for col_idx in range(num_cols):
                cell = table.cell(row_idx + 1, col_idx)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cls.set_cell_solid_fill(cell, bg_col)

                cell_left = Length(int(box.left + col_idx * col_width))
                cell_box = BoundingBox(
                    left=Length(int(cell_left + pad_x)),
                    top=Length(int(cell_top + pad_y)),
                    width=eff_w,
                    height=eff_h,
                )
                cell_text = row_data[col_idx] if col_idx < len(row_data) else ""
                spec = ParagraphSpec(
                    text=cell_text,
                    font_pt=cell_font_pt,
                    color_key=text_color_key,
                    bold=is_highlighted,
                    max_lines=None,
                    is_heading=False,
                )
                cls.notify_paragraph_stack(cell_box, [spec])

                tf = cell.text_frame
                tf.word_wrap = True
                cls.add_paragraph_from_spec(tf, spec, is_first=True)

    @classmethod
    def add_styled_table(
        cls,
        slide: Slide,
        box: BoundingBox,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        highlight_row_index: int | None = None,
    ) -> GraphicFrame:
        """Create and style a structured table within the target bounding box.

        Uniformly distributes column widths and row heights, determines compact font
        scaling based on density/geometry, resolves row background and text colors,
        and notifies the paragraph stack introspection hook with effective cell bounding boxes.

        Args:
            slide: Target slide.
            box: Content BoundingBox for the table.
            headers: Column header strings.
            rows: Sequence of data row strings.
            highlight_row_index: Optional zero-based index of data row to highlight.

        Returns:
            The created table GraphicFrame shape instance.
        """
        if not headers:
            raise ValueError("Table headers cannot be empty.")

        num_cols = len(headers)
        num_rows = len(rows) + 1

        table_shape = slide.shapes.add_table(
            num_rows, num_cols, box.left, box.top, box.width, box.height
        )
        table = table_shape.table

        col_width = Length(int(box.width / num_cols))
        row_height = Length(int(box.height / num_rows))
        for col_idx in range(num_cols):
            table.columns[col_idx].width = col_width
        for r_idx in range(num_rows):
            table.rows[r_idx].height = row_height

        is_compact = (
            len(rows) > SlideMaster.TABLE_COMPACT_ROW_THRESHOLD
            or len(headers) > SlideMaster.TABLE_COMPACT_COL_THRESHOLD
            or box.width < SlideMaster.CONTENT_BOX.width
        )
        cell_font_pt = (
            SlideMaster.FONT_PT_TABLE_COMPACT
            if is_compact
            else SlideMaster.FONT_PT_TABLE_CELL
        )

        pad_x = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        pad_y = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        eff_w = Length(max(0, int(col_width - pad_x * 2)))
        eff_h = Length(max(0, int(row_height - pad_y * 2)))

        cls._render_table_header(
            table,
            box,
            headers,
            col_width,
            pad_x,
            pad_y,
            eff_w,
            eff_h,
        )
        cls._render_table_data_rows(
            table,
            box,
            rows,
            num_cols,
            col_width,
            row_height,
            pad_x,
            pad_y,
            eff_w,
            eff_h,
            cell_font_pt,
            highlight_row_index,
        )

        return table_shape

    @staticmethod
    def build_chart_data(
        categories: list[str],
        series_items: Sequence[tuple[str, Sequence[float]]],
    ) -> CategoryChartData:
        """Construct CategoryChartData safely encapsulating untyped pptx calls."""
        chart_data = CategoryChartData()
        chart_data.categories = categories
        for name, values in series_items:
            chart_data.add_series(name, list(values))
        return chart_data

    @staticmethod
    def _style_chart_axes(chart: Any, font_family: str) -> None:
        """Apply uniform legible font styling to category and value axes."""
        try:
            cat_axis = getattr(chart, "category_axis", None)
            if cat_axis is not None and hasattr(cat_axis, "tick_labels"):
                cat_axis.tick_labels.font.name = font_family
                cat_axis.tick_labels.font.size = FontEngine.pt(SlideMaster.FONT_PT_TABLE_COMPACT)
        except (ValueError, KeyError, AttributeError):
            pass

        try:
            val_axis = getattr(chart, "value_axis", None)
            if val_axis is not None and hasattr(val_axis, "tick_labels"):
                val_axis.tick_labels.font.name = font_family
                val_axis.tick_labels.font.size = FontEngine.pt(SlideMaster.FONT_PT_TABLE_COMPACT)
        except (ValueError, KeyError, AttributeError):
            pass

    @staticmethod
    def _style_chart_fills(chart: Any, chart_type: XL_CHART_TYPE, series_colors: Sequence[RGBColor]) -> None:
        """Apply solid fills to series or individual pie slices."""
        if not series_colors:
            return

        if chart_type == XL_CHART_TYPE.PIE:
            if chart.series and len(chart.series) > 0:
                for idx, point in enumerate(chart.series[0].points):
                    point.format.fill.solid()
                    point.format.fill.fore_color.rgb = series_colors[idx % len(series_colors)]
        else:
            for idx, series_obj in enumerate(chart.series):
                series_obj.format.fill.solid()
                series_obj.format.fill.fore_color.rgb = series_colors[idx % len(series_colors)]

    @classmethod
    def _notify_chart_categories(
        cls,
        box: BoundingBox,
        chart_data: CategoryChartData,
    ) -> None:
        """Notify introspection hook for chart category labels."""
        categories: list[Any] = []
        try:
            if hasattr(chart_data, "categories") and chart_data.categories:
                categories = list(chart_data.categories)
        except (AttributeError, TypeError):
            pass

        if not categories:
            return

        num_cats = len(categories)
        cat_width = Length(int((box.width * SlideMaster.CHART_CATEGORY_LABEL_WIDTH_RATIO) / num_cats))
        cat_box = BoundingBox(left=box.left, top=box.top, width=cat_width, height=box.height)
        for cat in categories:
            cat_name = str(getattr(cat, "label", cat))
            spec = ParagraphSpec(
                text=cat_name,
                font_pt=SlideMaster.FONT_PT_TABLE_COMPACT,
                bold=True,
                max_lines=1,
                is_heading=True,
            )
            cls.notify_paragraph_stack(cat_box, [spec])

    @classmethod
    def _notify_chart_series(
        cls,
        box: BoundingBox,
        chart_data: CategoryChartData,
    ) -> None:
        """Notify introspection hook for chart series labels."""
        series_list: list[Any] = []
        try:
            if hasattr(chart_data, "series") and chart_data.series:
                series_list = list(chart_data.series)
            elif hasattr(chart_data, "__iter__"):
                series_list = list(chart_data)
        except (AttributeError, TypeError):
            pass

        if not series_list:
            return

        num_series = len(series_list)
        series_width = Length(int((box.width * SlideMaster.CHART_SERIES_LABEL_WIDTH_RATIO) / num_series))
        series_box = BoundingBox(left=box.left, top=box.top, width=series_width, height=box.height)
        for s in series_list:
            series_name = str(getattr(s, "name", ""))
            spec = ParagraphSpec(
                text=series_name,
                font_pt=SlideMaster.FONT_PT_CAPTION,
                bold=True,
                max_lines=1,
                is_heading=True,
            )
            cls.notify_paragraph_stack(series_box, [spec])

    @classmethod
    def _notify_chart_specs(
        cls,
        box: BoundingBox,
        chart_data: CategoryChartData,
    ) -> None:
        """Notify paragraph stack introspection hook for chart categories and series."""
        cls._notify_chart_categories(box, chart_data)
        cls._notify_chart_series(box, chart_data)

    @classmethod
    def add_styled_chart(
        cls,
        slide: Slide,
        chart_type: XL_CHART_TYPE,
        box: BoundingBox,
        chart_data: CategoryChartData,
        font_family: str,
        series_colors: Sequence[RGBColor],
    ) -> None:
        """Add and style a chart within the target bounding box."""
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
        chart.legend.font.size = FontEngine.pt(SlideMaster.FONT_PT_CAPTION)

        cls._style_chart_axes(chart, font_family)
        cls._style_chart_fills(chart, chart_type, series_colors)
        cls._notify_chart_specs(box, chart_data)

    @staticmethod
    def clean_slide_canvas(slide: Slide) -> None:
        """Purge all shapes from the slide canvas while preserving backgrounds.

        Deletes all slide-level shape elements without affecting master layout
        backgrounds, theme graphics, or static master placeholders.

        Args:
            slide: Target slide.
        """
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

    @classmethod
    def add_paragraph_from_spec(
        cls,
        tf: Any,
        spec: ParagraphSpec,
        *,
        is_first: bool = False,
    ) -> Any:
        """Add and format a styled paragraph from a ParagraphSpec instance.

        Args:
            tf: Target TextFrame.
            spec: Paragraph specification including styling and metadata.
            is_first: Whether to reuse existing first paragraph if empty.

        Returns:
            The created or reused Paragraph.
        """
        p = (
            tf.paragraphs[0]
            if (is_first and len(tf.paragraphs) > 0 and not tf.paragraphs[0].text)
            else tf.add_paragraph()
        )
        p.text = spec.text or ""
        p.font.name = spec.font_family
        p.font.size = FontEngine.pt(spec.font_pt)
        p.line_spacing = FontEngine.pt(spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER)
        p.font.bold = spec.bold
        p.font.color.rgb = SlideMaster.COLORS[spec.color_key]
        if spec.alignment is not None:
            p.alignment = spec.alignment
        if spec.space_after_pt is not None:
            p.space_after = FontEngine.pt(spec.space_after_pt)
        return p

    @classmethod
    def add_styled_paragraph(
        cls,
        tf: Any,
        text: str,
        *,
        font_pt: float = SlideMaster.FONT_PT_BODY,
        color_key: ColorKey = "text_dark",
        bold: bool = False,
        alignment: PP_ALIGN | None = None,
        font_family: str = SlideMaster.FONT_FAMILY_PRIMARY,
        space_after_pt: float | None = None,
        is_first: bool = False,
    ) -> Any:
        """Add and format a styled paragraph with fixed font size.

        Args:
            tf: Target TextFrame.
            text: Text content.
            font_pt: Font size in points.
            color_key: Color name in SlideMaster.COLORS.
            bold: Bold styling.
            alignment: Optional text alignment.
            font_family: Font family name.
            space_after_pt: Optional space after paragraph in points.
            is_first: Whether to reuse existing first paragraph if empty.

        Returns:
            The created or reused Paragraph.
        """
        spec = ParagraphSpec(
            text=text,
            font_pt=font_pt,
            color_key=color_key,
            bold=bold,
            alignment=alignment,
            font_family=font_family,
            space_after_pt=space_after_pt,
        )
        return cls.add_paragraph_from_spec(tf, spec, is_first=is_first)

    @classmethod
    def populate_paragraph_stack(
        cls,
        tf: Any,
        specs: Sequence[ParagraphSpec],
    ) -> None:
        """Render a vertical stack of styled paragraphs into a TextFrame with fixed font sizes.

        Args:
            tf: Target TextFrame.
            specs: Sequence of ParagraphSpec to render.
        """
        valid_specs = [s for s in specs if s.text and s.text.strip()]
        if not valid_specs:
            return

        for idx, spec in enumerate(valid_specs):
            cls.add_paragraph_from_spec(
                tf,
                spec,
                is_first=(idx == 0),
            )

    @classmethod
    def add_styled_paragraph_stack(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        margin_zero: bool = True,
        vertical_anchor: MSO_ANCHOR | None = None,
    ) -> Shape:
        """Create a textbox and render a vertical stack of styled paragraphs."""
        cls.notify_paragraph_stack(box, specs)
        tb = cls.add_textbox(slide, box, margin_zero=margin_zero)
        if vertical_anchor is not None:
            tb.text_frame.vertical_anchor = vertical_anchor
        cls.populate_paragraph_stack(tb.text_frame, specs)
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
        margin_zero: bool = True,
        space_after_pt: float | None = None,
        max_lines: int | None = None,
        is_heading: bool | None = None,
    ) -> Shape:
        """Add a complete textbox with styled single-paragraph text by delegating to add_styled_paragraph_stack."""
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
        )
        return cls.add_styled_paragraph_stack(
            slide,
            box,
            [spec],
            margin_zero=margin_zero,
            vertical_anchor=vertical_anchor,
        )


def render_standard_header(
    slide: Slide,
    title: str,
    subtitle: str | None = None,
    lead_text: str | None = None,
) -> None:
    """Render standardized corporate slide header with optional lead text.

    Args:
        slide: Target slide.
        title: Main slide title.
        subtitle: Optional tracker/category subtitle.
        lead_text: Optional one-sentence executive summary lead text.
    """
    # Header zone: Margins and header height from SlideMaster
    header_box = BoundingBox(
        left=SlideMaster.MARGIN_LEFT,
        top=SlideMaster.MARGIN_TOP,
        width=Length(SlideMaster.SLIDE_WIDTH - SlideMaster.MARGIN_LEFT - SlideMaster.MARGIN_RIGHT),
        height=SlideMaster.HEADER_HEIGHT,
    )
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        header_box,
        [
            ParagraphSpec(
                text=subtitle.upper() if subtitle else None,
                font_pt=SlideMaster.FONT_PT_SUBTITLE,
                color_key="secondary",
                bold=True,
                space_after_pt=2.0,
            ),
            ParagraphSpec(
                text=title,
                font_pt=SlideMaster.FONT_PT_SLIDE_TITLE,
                color_key="primary",
                bold=True,
            ),
        ],
    )

    # Optional Lead Text Box
    if lead_text:
        lead_box, _ = SlideMaster.get_body_box_with_lead(has_lead_text=True)
        if lead_box:
            ShapeBuilder.add_card(
                slide,
                lead_box,
                bg_color=SlideMaster.COLORS["bg_light"],
                border_color=SlideMaster.COLORS["border"],
                border_width_pt=0.75,
            )
            inner_box = lead_box.inset(
                SlideMaster.CARD_PADDING_X,
                SlideMaster.CARD_PADDING_Y,
            )
            ShapeBuilder.add_styled_textbox(
                slide,
                inner_box,
                lead_text,
                font_pt=SlideMaster.FONT_PT_LEAD,
                color_key="secondary",
                bold=True,
            )

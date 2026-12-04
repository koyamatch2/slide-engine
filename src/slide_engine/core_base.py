"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives."""

from __future__ import annotations

import math
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import KW_ONLY, dataclass, replace
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, final

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length

from slide_engine._ooxml import (
    OoxmlColor,
    append_paragraph,
    apply_native_bullet_xml,
    apply_table_cell_tc_pr,
    configure_font,
    insert_slidenum_field_xml,
    pt_length,
    rgb_color,
    set_first_slide_number_xml,
    set_solid_fill,
    strip_table_style_id,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import Slide
    from pptx.text.text import TextFrame

__all__ = [
    "BoundingBox",
    "CardStyle",
    "ColorKey",
    "ParagraphSpec",
    "ShapeBuilder",
    "SlideMaster",
    "TableBorderSpec",
    "TableCell",
    "TableCellStyle",
    "add_clean_slide",
    "create_presentation",
    "has_layout_observers",
    "notify_layout",
    "observe_layout",
    "set_first_slide_number",
]


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _emu(value: int | Length, *, min_val: int | None = None) -> int:
    _require(
        not isinstance(value, bool) and isinstance(value, int),
        f"Expected integer EMU length, got {value!r}.",
    )
    ival = int(value)
    if min_val is not None and ival < min_val:
        raise ValueError(f"Expected EMU length >= {min_val}, got {value!r}.")
    return ival


def _int(value: int, *, min_val: int, name: str) -> int:
    _require(
        not isinstance(value, bool) and isinstance(value, int) and value >= min_val,
        f"{name} must be an int >= {min_val}, got {value!r}.",
    )
    return value


def _finite_float(value: float, *, gt_zero: bool, name: str) -> None:
    valid = (
        not isinstance(value, bool)
        and isinstance(value, (int, float))
        and math.isfinite(value)
        and (value > 0.0 if gt_zero else value >= 0.0)
    )
    op = "> 0" if gt_zero else ">= 0"
    _require(valid, f"{name} must be a finite number {op}, got {value!r}.")


def _color_key(key: str, *, name: str) -> None:
    _require(key in SlideMaster.COLORS, f"{name} must be a valid ColorKey, got {key!r}.")


def _pad_pair(pad_x: Length | tuple[Length, Length]) -> tuple[Length, Length]:
    left, right = pad_x if isinstance(pad_x, tuple) else (pad_x, pad_x)
    return Length(_emu(left, min_val=0)), Length(_emu(right, min_val=0))


def _partition_emus(total: int, weights: Sequence[int], gap: int) -> list[int]:
    avail = total - gap * (len(weights) - 1)
    w_sum = sum(weights)
    parts = [(avail * w) // w_sum for w in weights]
    parts[-1] += avail - sum(parts)
    return parts


# ======================================================================
# Geometry & Design Tokens (SSOT)
# ======================================================================


@dataclass(frozen=True, slots=True)
class BoundingBox:
    """Immutable 2D rectangular bounding box on a slide canvas in EMU coordinates."""

    left: Length
    top: Length
    width: Length
    height: Length

    def __post_init__(self) -> None:
        for val, lo in ((self.left, 0), (self.top, 0), (self.width, 1), (self.height, 1)):
            _emu(val, min_val=lo)

    @property
    def right(self) -> Length:
        return Length(self.left + self.width)

    @property
    def bottom(self) -> Length:
        return Length(self.top + self.height)

    def inset(self, pad_x: Length | tuple[Length, Length], pad_y: Length) -> BoundingBox:
        """Create an inner bounding box reduced by padding, failing fast if padding exceeds bounds."""
        pad_l, pad_r = _pad_pair(pad_x)
        py = _emu(pad_y, min_val=0)
        return BoundingBox(
            Length(int(self.left) + int(pad_l)),
            Length(int(self.top) + py),
            Length(int(self.width) - int(pad_l) - int(pad_r)),
            Length(int(self.height) - py * 2),
        )

    def split_horizontal_left(self, width: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally with a fixed-width left pane."""
        off = _emu(width, min_val=1) + _emu(gap, min_val=0)
        return (
            BoundingBox(self.left, self.top, width, self.height),
            BoundingBox(Length(self.left + off), self.top, Length(self.width - off), self.height),
        )

    def split_horizontal_weights(self, weights: Sequence[int], gap_x: Length) -> list[BoundingBox]:
        """Split horizontally into proportional columns separated by gap_x."""
        _require(
            bool(weights)
            and all(not isinstance(w, bool) and isinstance(w, int) and w > 0 for w in weights),
            "split_horizontal_weights requires non-empty positive integer weights.",
        )
        gx = _emu(gap_x, min_val=0)
        col_ws = _partition_emus(int(self.width), weights, gx)
        boxes: list[BoundingBox] = []
        x_cur = int(self.left)
        for cw in col_ws:
            boxes.append(BoundingBox(Length(x_cur), self.top, Length(cw), self.height))
            x_cur += cw + gx
        return boxes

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
        _int(rows, min_val=1, name="sub_grid rows")
        _int(cols, min_val=1, name="sub_grid cols")
        gx, gy = _emu(gap_x, min_val=0), _emu(gap_x if gap_y is None else gap_y, min_val=0)
        col_ws = _partition_emus(int(self.width), (1,) * cols, gx)
        row_hs = _partition_emus(int(self.height), (1,) * rows, gy)
        boxes: list[BoundingBox] = []
        y_cur = int(self.top)
        for rh in row_hs:
            x_cur = int(self.left)
            for cw in col_ws:
                boxes.append(BoundingBox(Length(x_cur), Length(y_cur), Length(cw), Length(rh)))
                x_cur += cw + gx
            y_cur += rh + gy
        return boxes

    def center_vertical(self, max_height: Length) -> BoundingBox:
        """Return a vertically centered sub-box clamped to at most max_height."""
        h = Length(min(_emu(max_height, min_val=1), int(self.height)))
        return BoundingBox(
            self.left, Length(int(self.top) + (int(self.height) - int(h)) // 2), self.width, h
        )

    def align_right(self, max_width: Length) -> BoundingBox:
        """Return a right-aligned sub-box clamped to at most max_width."""
        w = Length(min(_emu(max_width, min_val=1), int(self.width)))
        return BoundingBox(Length(int(self.right) - int(w)), self.top, w, self.height)


type ColorKey = Literal[
    "primary",
    "secondary",
    "accent",
    "accent_bg",
    "status_positive",
    "status_negative",
    "text_dark",
    "text_light",
    "text_muted",
    "bg_light",
    "bg_white",
    "border",
    "highlight_bg",
]

_MARGIN_X: Final[Length] = Inches(0.500)
_COVER_MARGIN_Y: Final[Length] = Inches(0.500)
_HEADER_HEIGHT: Final[Length] = Inches(1.240)
_HEADER_BODY_GAP: Final[Length] = Inches(0.160)
_TAKEAWAY_HEIGHT: Final[Length] = Inches(0.620)
_TAKEAWAY_GAP: Final[Length] = Inches(0.140)
_PAGE_NUMBER_WIDTH: Final[Length] = Inches(0.600)
_PAGE_NUMBER_GAP: Final[Length] = Inches(0.120)
_DEFAULT_BLANK_LAYOUT_INDEX: Final[int] = 6


@final
class SlideMaster:
    """Single Source of Truth (SSOT) for slide dimensions, spacing, colors, and typography."""

    SLIDE_WIDTH: Final[Length] = Length(12_192_000)
    SLIDE_HEIGHT: Final[Length] = Inches(7.500)
    MARGIN_TOP: Final[Length] = Inches(0.320)
    MARGIN_BOTTOM: Final[Length] = Inches(0.340)
    FOOTNOTE_GAP: Final[Length] = Inches(0.120)
    FOOTNOTE_HEIGHT: Final[Length] = Inches(0.220)

    HEADER_BOX: Final[BoundingBox] = BoundingBox(
        _MARGIN_X,
        MARGIN_TOP,
        Length(SLIDE_WIDTH - _MARGIN_X * 2),
        _HEADER_HEIGHT,
    )
    CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        _MARGIN_X,
        Length(HEADER_BOX.bottom + _HEADER_BODY_GAP),
        HEADER_BOX.width,
        Length(
            SLIDE_HEIGHT
            - MARGIN_BOTTOM
            - FOOTNOTE_HEIGHT
            - FOOTNOTE_GAP
            - HEADER_BOX.bottom
            - _HEADER_BODY_GAP
        ),
    )
    FULL_CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        _MARGIN_X,
        _COVER_MARGIN_Y,
        CONTENT_BOX.width,
        Length(SLIDE_HEIGHT - _COVER_MARGIN_Y * 2),
    )
    _TAKEAWAY_SPLIT: Final[tuple[BoundingBox, BoundingBox]] = CONTENT_BOX.split_vertical_bottom(
        _TAKEAWAY_HEIGHT, _TAKEAWAY_GAP
    )
    TAKEAWAY_CONTENT_BOX: Final[BoundingBox] = _TAKEAWAY_SPLIT[0]
    TAKEAWAY_BOX: Final[BoundingBox] = _TAKEAWAY_SPLIT[1]
    FOOTNOTE_BOX: Final[BoundingBox] = BoundingBox(
        _MARGIN_X,
        Length(CONTENT_BOX.bottom + FOOTNOTE_GAP),
        Length(CONTENT_BOX.width - _PAGE_NUMBER_WIDTH - _PAGE_NUMBER_GAP),
        FOOTNOTE_HEIGHT,
    )
    PAGE_NUMBER_BOX: Final[BoundingBox] = BoundingBox(
        Length(FOOTNOTE_BOX.right + _PAGE_NUMBER_GAP),
        FOOTNOTE_BOX.top,
        _PAGE_NUMBER_WIDTH,
        FOOTNOTE_HEIGHT,
    )

    GRID_GAP: Final[Length] = Inches(0.200)
    CARD_PADDING_X: Final[Length] = Inches(0.180)
    CARD_PADDING_Y: Final[Length] = Inches(0.120)
    SPLIT_GAP: Final[Length] = Inches(0.400)
    RULE_THICKNESS: Final[Length] = Inches(0.015)
    ACCENT_BAR_WIDTH: Final[Length] = Inches(0.070)
    HEADER_BAND_HEIGHT: Final[Length] = Inches(0.400)
    HEADER_BAND_PAD_Y: Final[Length] = Inches(0.050)
    UNIT_HEADER_HEIGHT: Final[Length] = Inches(0.240)
    UNIT_HEADER_GAP: Final[Length] = Inches(0.040)

    SPACE_AFTER_COMPACT_PT: Final[float] = 2.0
    SPACE_AFTER_BODY_PT: Final[float] = 6.0
    SPACE_AFTER_TITLE_PT: Final[float] = 4.0
    BORDER_WIDTH_THIN_PT: Final[float] = 0.75
    BORDER_WIDTH_DEFAULT_PT: Final[float] = 1.0
    BORDER_WIDTH_HIGHLIGHT_PT: Final[float] = 1.5

    COLORS: Final[Mapping[ColorKey, OoxmlColor]] = MappingProxyType(
        {
            "primary": rgb_color(16, 44, 87),
            "secondary": rgb_color(45, 92, 143),
            "accent": rgb_color(186, 70, 24),
            "accent_bg": rgb_color(254, 233, 214),
            "status_positive": rgb_color(16, 118, 110),
            "status_negative": rgb_color(180, 40, 56),
            "text_dark": rgb_color(30, 36, 43),
            "text_light": rgb_color(255, 255, 255),
            "text_muted": rgb_color(100, 110, 122),
            "bg_light": rgb_color(244, 246, 249),
            "bg_white": rgb_color(255, 255, 255),
            "border": rgb_color(212, 218, 226),
            "highlight_bg": rgb_color(232, 240, 250),
        }
    )

    FONT_FAMILY_PRIMARY: Final[str] = "BIZ UDPGothic"
    FONT_FAMILY_SECONDARY: Final[str] = "Arial"
    FONT_TYPEFACES: Final[tuple[str, str]] = (FONT_FAMILY_PRIMARY, FONT_FAMILY_SECONDARY)
    FONT_WIDTH_RATIO_SECONDARY: Final[float] = 0.60

    FONT_PT_COVER_TITLE: Final[float] = 36.0
    FONT_PT_COVER_SUB: Final[float] = 22.0
    FONT_PT_SLIDE_TITLE: Final[float] = 24.0
    FONT_PT_LEAD: Final[float] = 16.0
    FONT_PT_CARD_TITLE: Final[float] = 14.0
    FONT_PT_BODY: Final[float] = 12.0
    FONT_PT_LABEL: Final[float] = 11.0
    FONT_PT_CAPTION: Final[float] = 10.0
    FONT_PT_KPI_SPLIT: Final[float] = 26.0
    LINE_HEIGHT_MULTIPLIER: Final[float] = 1.25
    BULLET_HANGING_INDENT_PT: Final[float] = 14.0

    ALLOWED_FONT_PTS: Final[frozenset[float]] = frozenset(
        {
            FONT_PT_COVER_TITLE,
            FONT_PT_COVER_SUB,
            FONT_PT_SLIDE_TITLE,
            FONT_PT_LEAD,
            FONT_PT_CARD_TITLE,
            FONT_PT_BODY,
            FONT_PT_LABEL,
            FONT_PT_CAPTION,
            FONT_PT_KPI_SPLIT,
        }
    )


# ======================================================================
# Text, Typography & Layout Observation
# ======================================================================


@dataclass(frozen=True, slots=True)
class ParagraphSpec:
    """Specification for an individual paragraph inside a text stack."""

    text: str | None
    font_pt: float = SlideMaster.FONT_PT_BODY
    color_key: ColorKey = "text_dark"
    _: KW_ONLY
    bold: bool = False
    bold_lead_in: bool = False
    alignment: PP_ALIGN | None = None
    space_after_pt: float | None = None
    max_lines: int | None = None
    is_heading: bool = False
    is_bullet: bool = False

    def __post_init__(self) -> None:
        _color_key(self.color_key, name="ParagraphSpec color_key")
        _require(
            self.font_pt in SlideMaster.ALLOWED_FONT_PTS,
            f"Forbidden font_pt={self.font_pt}; use SlideMaster.FONT_PT_*.",
        )
        if self.space_after_pt is not None:
            _finite_float(self.space_after_pt, gt_zero=False, name="ParagraphSpec space_after_pt")
        if self.max_lines is not None:
            _int(self.max_lines, min_val=1, name="ParagraphSpec max_lines")

    @property
    def has_content(self) -> bool:
        """Return True when the paragraph contains non-whitespace text to render."""
        return bool(self.text and self.text.strip())

    @property
    def effective_max_lines(self) -> int | None:
        """Resolve explicit line limit (1 for headings by default unless overridden)."""
        return (1 if self.is_heading else None) if self.max_lines is None else self.max_lines

    def effective_space_after_pt(self, *, is_last: bool) -> float | None:
        """Resolve post-paragraph spacing, applying bullet default when omitted."""
        if self.space_after_pt is not None:
            return self.space_after_pt
        return SlideMaster.SPACE_AFTER_BODY_PT if self.is_bullet and not is_last else None


type _LayoutObserver = Callable[[BoundingBox, Sequence[ParagraphSpec]], None]

_LAYOUT_OBSERVERS: ContextVar[tuple[_LayoutObserver, ...]] = ContextVar(
    "layout_observers", default=()
)


@contextmanager
def observe_layout(observer: _LayoutObserver) -> Iterator[None]:
    """Register a callable observer for paragraph stack layout notifications within this context."""
    token = _LAYOUT_OBSERVERS.set((*_LAYOUT_OBSERVERS.get(), observer))
    try:
        yield
    finally:
        _LAYOUT_OBSERVERS.reset(token)


def has_layout_observers() -> bool:
    """Return True when at least one layout observer is active in the current context."""
    return bool(_LAYOUT_OBSERVERS.get())


def notify_layout(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> tuple[ParagraphSpec, ...]:
    """Validate non-empty specs, extract active paragraphs, and notify layout observers."""
    _require(bool(specs), "Paragraph stack specs cannot be empty.")
    active = tuple(s for s in specs if s.has_content)
    if active:
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, active)
    return active


def _split_lead_in(text: str) -> tuple[str, str] | None:
    """Split text at the earliest '：' separator when both sides are non-empty."""
    head, sep, rest = text.partition("：")
    if not sep or not head.lstrip("• \t\u3000").strip() or not rest.strip():
        return None
    return head + sep, rest


_ZERO_LEN: Final[Length] = Length(0)


def _init_text_frame(
    tf: TextFrame,
    anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    pad_x: Length | tuple[Length, Length] = _ZERO_LEN,
    pad_y: Length = _ZERO_LEN,
    *,
    word_wrap: bool = True,
) -> TextFrame:
    tf.word_wrap = word_wrap
    tf.margin_left, tf.margin_right = _pad_pair(pad_x)
    tf.margin_top = tf.margin_bottom = pad_y
    tf.vertical_anchor = anchor
    return tf


def _write_paragraphs(tf: TextFrame, specs: Sequence[ParagraphSpec]) -> None:
    """Enable word wrap and write all styled paragraphs into a TextFrame."""
    tf.word_wrap = True
    last_idx = len(specs) - 1
    for idx, spec in enumerate(specs):
        p = tf.paragraphs[0] if idx == 0 else append_paragraph(tf)
        color = SlideMaster.COLORS[spec.color_key]
        configure_font(
            p.font, spec.font_pt, color, typefaces=SlideMaster.FONT_TYPEFACES, bold=spec.bold
        )
        p.line_spacing = SlideMaster.LINE_HEIGHT_MULTIPLIER
        raw_text = spec.text or ""
        split_parts = _split_lead_in(raw_text) if spec.bold_lead_in and not spec.bold else None
        run_parts: tuple[tuple[str, bool], ...] = (
            ((split_parts[0], True), (split_parts[1], False))
            if split_parts is not None
            else ((raw_text, spec.bold),)
        )
        for text_part, is_bold in run_parts:
            run = p.add_run()
            run.text = text_part
            configure_font(
                run.font, spec.font_pt, color, typefaces=SlideMaster.FONT_TYPEFACES, bold=is_bold
            )
        p.alignment = PP_ALIGN.LEFT if spec.alignment is None else spec.alignment
        if (space_after := spec.effective_space_after_pt(is_last=idx == last_idx)) is not None:
            p.space_after = pt_length(space_after)
        if spec.is_bullet:
            apply_native_bullet_xml(
                p,
                SlideMaster.BULLET_HANGING_INDENT_PT,
                color,
                SlideMaster.FONT_FAMILY_SECONDARY,
            )


# ======================================================================
# Shapes & Cards
# ======================================================================


@dataclass(frozen=True, slots=True)
class CardStyle:
    """Visual styling tokens for OpenXML shape cards."""

    bg_color: ColorKey = "bg_white"
    pad_x: Length | tuple[Length, Length] = SlideMaster.CARD_PADDING_X
    pad_y: Length = SlideMaster.CARD_PADDING_Y
    shape_type: MSO_SHAPE = MSO_SHAPE.RECTANGLE
    adjustment: float | None = None

    def __post_init__(self) -> None:
        _color_key(self.bg_color, name="CardStyle bg_color")
        _pad_pair(self.pad_x)
        _emu(self.pad_y, min_val=0)


def _add_solid_shape(
    slide: Slide, shape_type: MSO_SHAPE, box: BoundingBox, bg_color: ColorKey
) -> Any:
    shape = slide.shapes.add_shape(shape_type, box.left, box.top, box.width, box.height)
    shape.shadow.inherit = False
    set_solid_fill(shape.fill, SlideMaster.COLORS[bg_color])
    shape.line.fill.background()
    return shape


# ======================================================================
# Tables
# ======================================================================

_EMU_TOL: Final[int] = 1


@dataclass(frozen=True, slots=True)
class TableBorderSpec:
    """Visual styling token for an individual OpenXML table cell border."""

    color: ColorKey
    width_pt: float = SlideMaster.BORDER_WIDTH_THIN_PT

    def __post_init__(self) -> None:
        _color_key(self.color, name="TableBorderSpec color")
        _finite_float(self.width_pt, gt_zero=True, name="TableBorderSpec width_pt")


@dataclass(frozen=True, slots=True)
class TableCellStyle:
    """Visual styling tokens for an individual native PowerPoint table cell."""

    bg_color: ColorKey | None = None
    border_top: TableBorderSpec | None = None
    border_bottom: TableBorderSpec | None = None
    border_left: TableBorderSpec | None = None
    border_right: TableBorderSpec | None = None
    pad_x: Length | tuple[Length, Length] = SlideMaster.CARD_PADDING_X
    pad_y: Length = SlideMaster.CARD_PADDING_Y
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE

    def __post_init__(self) -> None:
        if self.bg_color is not None:
            _color_key(self.bg_color, name="TableCellStyle bg_color")
        _pad_pair(self.pad_x)
        _emu(self.pad_y, min_val=0)


_DEFAULT_TABLE_CELL_STYLE: Final[TableCellStyle] = TableCellStyle()


@dataclass(frozen=True, slots=True)
class TableCell:
    """Immutable content and style definition for a single native table cell."""

    specs: Sequence[ParagraphSpec] = ()
    style: TableCellStyle = _DEFAULT_TABLE_CELL_STYLE
    col_span: int = 1

    def __post_init__(self) -> None:
        _int(self.col_span, min_val=1, name="TableCell col_span")


def _border_pair(spec: TableBorderSpec | None) -> tuple[float, OoxmlColor] | None:
    return None if spec is None else (spec.width_pt, SlideMaster.COLORS[spec.color])


def _apply_table_cell_style(cell: Any, style: TableCellStyle) -> None:
    """Apply padding, vertical anchor, ECMA-376 borders, and fill to a table cell."""
    cell.margin_left, cell.margin_right = _pad_pair(style.pad_x)
    cell.margin_top = cell.margin_bottom = style.pad_y
    cell.vertical_anchor = style.vertical_anchor
    borders = (
        ("lnL", _border_pair(style.border_left)),
        ("lnR", _border_pair(style.border_right)),
        ("lnT", _border_pair(style.border_top)),
        ("lnB", _border_pair(style.border_bottom)),
    )
    fill_color = SlideMaster.COLORS[style.bg_color] if style.bg_color is not None else None
    apply_table_cell_tc_pr(cell, borders, fill_color)


def _merge_border(
    first: TableBorderSpec | None, second: TableBorderSpec | None, edge: str
) -> TableBorderSpec | None:
    _require(
        first is None or second is None or first == second,
        f"Conflicting shared table border on {edge}: {first!r} != {second!r}.",
    )
    return second if first is None else first


def _normalize_table_styles(rows: Sequence[Sequence[TableCell]]) -> list[list[TableCellStyle]]:
    """Expand col_span cells and mirror shared interior borders across physical table cells."""
    grid = [
        [
            replace(
                cell.style,
                border_left=cell.style.border_left if i == 0 else None,
                border_right=cell.style.border_right if i == cell.col_span - 1 else None,
            )
            for cell in row
            for i in range(cell.col_span)
        ]
        for row in rows
    ]
    num_rows, num_cols = len(grid), len(grid[0])
    for r in range(num_rows):
        for c in range(num_cols - 1):
            b = _merge_border(
                grid[r][c].border_right, grid[r][c + 1].border_left, f"{r}:{c}|{c + 1}"
            )
            grid[r][c] = replace(grid[r][c], border_right=b)
            grid[r][c + 1] = replace(grid[r][c + 1], border_left=b)
    for r in range(num_rows - 1):
        for c in range(num_cols):
            b = _merge_border(
                grid[r][c].border_bottom, grid[r + 1][c].border_top, f"{r}|{r + 1}:{c}"
            )
            grid[r][c] = replace(grid[r][c], border_bottom=b)
            grid[r + 1][c] = replace(grid[r + 1][c], border_top=b)
    return grid


def _validate_table_inputs(
    box: BoundingBox,
    rows: Sequence[Sequence[TableCell]],
    col_widths: Sequence[Length],
    row_heights: Sequence[Length],
) -> tuple[list[int], list[int], list[list[TableCellStyle]]]:
    """Validate table dimensions, col_span sums, box bounds, and cell padding fail-fast."""
    _require(bool(rows) and bool(col_widths), "Table rows and col_widths cannot be empty.")
    _require(
        len(row_heights) == len(rows),
        f"row_heights length ({len(row_heights)}) != rows ({len(rows)}).",
    )
    num_cols = len(col_widths)
    for r_idx, row in enumerate(rows):
        span_sum = sum(cell.col_span for cell in row)
        _require(
            span_sum == num_cols,
            f"Table row {r_idx} column span ({span_sum}) != col_widths ({num_cols}).",
        )
    col_emus = [_emu(w, min_val=1) for w in col_widths]
    row_emus = [_emu(h, min_val=1) for h in row_heights]
    _require(
        abs(sum(col_emus) - int(box.width)) <= _EMU_TOL
        and abs(sum(row_emus) - int(box.height)) <= _EMU_TOL,
        "Table col_widths/row_heights sum must match box dimensions within 1 EMU.",
    )
    styles = _normalize_table_styles(rows)
    for row_cells, rh in zip(rows, row_emus, strict=True):
        c_cur = 0
        for cell in row_cells:
            span_w = sum(col_emus[c_cur : c_cur + cell.col_span])
            pad_l, pad_r = _pad_pair(cell.style.pad_x)
            _require(
                span_w - int(pad_l) - int(pad_r) >= 1 and rh - int(cell.style.pad_y) * 2 >= 1,
                "Table cell box is too small for padding.",
            )
            c_cur += cell.col_span
    return col_emus, row_emus, styles


# ======================================================================
# Canvas Lifecycle
# ======================================================================


def create_presentation() -> PresentationType:
    """Create a blank 16:9 presentation in memory."""
    prs = Presentation()
    prs.slide_width = SlideMaster.SLIDE_WIDTH
    prs.slide_height = SlideMaster.SLIDE_HEIGHT
    return prs


def add_clean_slide(prs: PresentationType) -> Slide:
    """Append a blank slide and purge default placeholder shapes."""
    layouts = prs.slide_layouts
    layout_idx = _DEFAULT_BLANK_LAYOUT_INDEX if len(layouts) > _DEFAULT_BLANK_LAYOUT_INDEX else 0
    slide: Slide = prs.slides.add_slide(layouts[layout_idx])
    for shape in list(slide.shapes):
        shape.element.getparent().remove(shape.element)
    return slide


def set_first_slide_number(prs: PresentationType, first_num: int) -> None:
    """Set the starting slide number attribute (firstSlideNum) on presentation XML."""
    _int(first_num, min_val=0, name="first_num")
    set_first_slide_number_xml(prs, first_num)


# ======================================================================
# ShapeBuilder
# ======================================================================


class ShapeBuilder:
    """Type-safe, self-validating primitives for OpenXML shapes and tables."""

    @staticmethod
    def add_slide_number(slide: Slide, box: BoundingBox) -> None:
        """Add a right-aligned native OpenXML slidenum field within box."""
        tf = _init_text_frame(
            slide.shapes.add_textbox(box.left, box.top, box.width, box.height).text_frame,
            word_wrap=False,
        )
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        p.line_spacing = SlideMaster.LINE_HEIGHT_MULTIPLIER
        configure_font(
            p.font,
            SlideMaster.FONT_PT_CAPTION,
            SlideMaster.COLORS["text_muted"],
            typefaces=SlideMaster.FONT_TYPEFACES,
        )
        insert_slidenum_field_xml(p, slide.slide_id)

    @staticmethod
    def add_rect(slide: Slide, box: BoundingBox, bg_color: ColorKey) -> None:
        """Add a sharp rectangular shape accepting only SlideMaster ColorKey tokens."""
        _add_solid_shape(slide, MSO_SHAPE.RECTANGLE, box, bg_color)

    @staticmethod
    def add_textbox(
        slide: Slide,
        box: BoundingBox,
        specs: ParagraphSpec | Sequence[ParagraphSpec],
        *,
        vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    ) -> None:
        """Create a zero-margin textbox and render styled paragraph(s)."""
        spec_seq = (specs,) if isinstance(specs, ParagraphSpec) else specs
        if not (active := notify_layout(box, spec_seq)):
            return
        tf = _init_text_frame(
            slide.shapes.add_textbox(box.left, box.top, box.width, box.height).text_frame,
            vertical_anchor,
        )
        _write_paragraphs(tf, active)

    @staticmethod
    def add_styled_card(
        slide: Slide, box: BoundingBox, specs: Sequence[ParagraphSpec], *, style: CardStyle
    ) -> None:
        """Render a styled shape card and populate an inset paragraph stack."""
        inner = box.inset(style.pad_x, style.pad_y)
        active = notify_layout(inner, specs)
        shape = _add_solid_shape(slide, style.shape_type, box, style.bg_color)
        if style.adjustment is not None:
            shape.adjustments[0] = style.adjustment
        if active:
            tf = _init_text_frame(shape.text_frame, pad_x=style.pad_x, pad_y=style.pad_y)
            _write_paragraphs(tf, active)

    @staticmethod
    def add_table(
        slide: Slide,
        box: BoundingBox,
        rows: Sequence[Sequence[TableCell]],
        *,
        col_widths: Sequence[Length],
        row_heights: Sequence[Length],
    ) -> None:
        """Add a styled native OpenXML table without default theme banding and notify layout observers."""
        col_emus, row_emus, styles = _validate_table_inputs(box, rows, col_widths, row_heights)
        table = slide.shapes.add_table(
            len(rows), len(col_widths), box.left, box.top, box.width, box.height
        ).table
        table.first_row = table.last_row = table.first_col = table.last_col = False
        table.horz_banding = table.vert_banding = False
        strip_table_style_id(table)
        for c_idx, cw in enumerate(col_widths):
            table.columns[c_idx].width = cw

        y_cur = int(box.top)
        for r_idx, (row_cells, row_styles, row_h) in enumerate(
            zip(rows, styles, row_emus, strict=True)
        ):
            table.rows[r_idx].height = row_heights[r_idx]
            c_cur, x_cur = 0, int(box.left)
            for cell_spec in row_cells:
                span_w = sum(col_emus[c_cur : c_cur + cell_spec.col_span])
                if cell_spec.col_span > 1:
                    table.cell(r_idx, c_cur).merge(
                        table.cell(r_idx, c_cur + cell_spec.col_span - 1)
                    )
                if cell_spec.specs:
                    inner = BoundingBox(
                        Length(x_cur), Length(y_cur), Length(span_w), Length(row_h)
                    ).inset(cell_spec.style.pad_x, cell_spec.style.pad_y)
                    if active := notify_layout(inner, cell_spec.specs):
                        _write_paragraphs(table.cell(r_idx, c_cur).text_frame, active)
                x_cur += span_w
                c_cur += cell_spec.col_span
            for c_idx, style in enumerate(row_styles):
                _apply_table_cell_style(table.cell(r_idx, c_idx), style)
            y_cur += row_h

"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives."""

from __future__ import annotations

import math
import re
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import KW_ONLY, dataclass, replace
from itertools import accumulate, pairwise
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, cast, final, get_args

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.util import Inches, Length

from slide_engine._ooxml import (
    OoxmlColor,
    add_text_paragraph,
    apply_native_bullet_xml,
    apply_table_cell_tc_pr,
    configure_font,
    insert_slidenum_field_xml,
    pt_length,
    purge_slide_shapes,
    reset_notes_text_frame,
    rgb_color,
    set_first_slide_number_xml,
    set_solid_fill,
    shape_supports_adjustment,
    strip_table_style_id,
    validate_xml_text,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import Slide
    from pptx.text.text import TextFrame

__all__ = [
    "BoundingBox",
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
    "render_standard_frame",
    "set_first_slide_number",
]


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _int(value: int, min_val: int = 0) -> int:
    _require(
        not isinstance(value, bool) and isinstance(value, int) and value >= min_val,
        f"Expected int >= {min_val}, got {value!r}.",
    )
    return int(value)


def _finite_float(value: float, *, gt_zero: bool = False) -> float:
    _require(
        not isinstance(value, bool)
        and isinstance(value, (int, float))
        and math.isfinite(value)
        and (value > 0.0 if gt_zero else value >= 0.0),
        f"Expected finite float {'> 0' if gt_zero else '>= 0'}, got {value!r}.",
    )
    return float(value)


def _check_color(key: str) -> None:
    _require(key in SlideMaster.COLORS, f"Invalid ColorKey: {key!r}.")


def _check_type(value: object, expected: type[Any] | tuple[type[Any], ...], label: str) -> None:
    _require(isinstance(value, expected), f"Invalid {label}: {value!r}.")


def _pad_pair(pad_x: Length | tuple[Length, Length]) -> tuple[Length, Length]:
    left, right = pad_x if isinstance(pad_x, tuple) else (pad_x, pad_x)
    return Length(_int(left)), Length(_int(right))


def _partition_spans(
    start: int, total: int, weights: Sequence[int], gap: Length
) -> list[tuple[Length, Length]]:
    _require(bool(weights), "Weights cannot be empty.")
    clean_w = [_int(w, 1) for w in weights]
    g = _int(gap)
    avail = total - g * (len(clean_w) - 1)
    w_sum = sum(clean_w)
    bounds = [(avail * cum) // w_sum for cum in accumulate(clean_w, initial=0)]
    _require(
        all(b > a for a, b in pairwise(bounds)),
        "Available space is too small for weights and gap.",
    )
    return [
        (Length(start + a + idx * g), Length(b - a)) for idx, (a, b) in enumerate(pairwise(bounds))
    ]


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
        for name, lo in (("left", 0), ("top", 0), ("width", 1), ("height", 1)):
            object.__setattr__(self, name, Length(_int(getattr(self, name), lo)))

    @property
    def right(self) -> Length:
        return Length(self.left + self.width)

    @property
    def bottom(self) -> Length:
        return Length(self.top + self.height)

    def inset(self, pad_x: Length | tuple[Length, Length], pad_y: Length) -> BoundingBox:
        """Create an inner bounding box reduced by padding, failing fast if padding exceeds bounds."""
        pad_l, pad_r = _pad_pair(pad_x)
        py = _int(pad_y)
        return BoundingBox(
            Length(self.left + pad_l),
            Length(self.top + py),
            Length(self.width - pad_l - pad_r),
            Length(self.height - py * 2),
        )

    def split_horizontal_left(self, width: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally with a fixed-width left pane."""
        off = _int(width, 1) + _int(gap)
        return (
            BoundingBox(self.left, self.top, width, self.height),
            BoundingBox(Length(self.left + off), self.top, Length(self.width - off), self.height),
        )

    def split_horizontal_weights(self, weights: Sequence[int], gap_x: Length) -> list[BoundingBox]:
        """Split horizontally into proportional columns separated by gap_x."""
        return [
            BoundingBox(x, self.top, w, self.height)
            for x, w in _partition_spans(int(self.left), int(self.width), weights, gap_x)
        ]

    def split_vertical_top(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split vertically with a fixed-height top pane."""
        off = _int(height, 1) + _int(gap)
        return (
            BoundingBox(self.left, self.top, self.width, height),
            BoundingBox(self.left, Length(self.top + off), self.width, Length(self.height - off)),
        )

    def split_vertical_bottom(self, height: Length, gap: Length) -> tuple[BoundingBox, BoundingBox]:
        """Split vertically with a fixed-height bottom pane."""
        return self.split_vertical_top(Length(self.height - _int(height, 1) - _int(gap)), gap)

    def split_vertical_weights(self, weights: Sequence[int], gap_y: Length) -> list[BoundingBox]:
        """Split vertically into proportional rows separated by gap_y."""
        return [
            BoundingBox(self.left, y, self.width, h)
            for y, h in _partition_spans(int(self.top), int(self.height), weights, gap_y)
        ]

    def sub_grid(
        self, rows: int, cols: int, gap_x: Length, gap_y: Length | None = None
    ) -> list[BoundingBox]:
        """Compute sub-bounding boxes for a regular grid in row-major order."""
        gy = gap_x if gap_y is None else gap_y
        return [
            cell
            for row in self.split_vertical_weights((1,) * _int(rows, 1), gy)
            for cell in row.split_horizontal_weights((1,) * _int(cols, 1), gap_x)
        ]

    def center_vertical(self, max_height: Length) -> BoundingBox:
        """Return a vertically centered sub-box clamped to at most max_height."""
        h = min(_int(max_height, 1), int(self.height))
        return BoundingBox(
            self.left, Length(self.top + (self.height - h) // 2), self.width, Length(h)
        )

    def align_right(self, max_width: Length) -> BoundingBox:
        """Return a right-aligned sub-box clamped to at most max_width."""
        w = min(_int(max_width, 1), int(self.width))
        return BoundingBox(Length(self.right - w), self.top, Length(w), self.height)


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

    SLIDE_WIDTH: Final[Length] = Length(12_192_000)  # Exact 16:9 width (40/3 in) in EMUs.
    SLIDE_HEIGHT: Final[Length] = Inches(7.500)
    MARGIN_TOP: Final[Length] = Inches(0.320)
    MARGIN_BOTTOM: Final[Length] = Inches(0.340)
    FOOTNOTE_GAP: Final[Length] = Inches(0.120)
    FOOTNOTE_HEIGHT: Final[Length] = Inches(0.220)

    _FRAME_BOX: Final = BoundingBox(
        _MARGIN_X,
        MARGIN_TOP,
        Length(SLIDE_WIDTH - _MARGIN_X * 2),
        Length(SLIDE_HEIGHT - MARGIN_TOP - MARGIN_BOTTOM),
    )
    _HEADER_SPLIT: Final = _FRAME_BOX.split_vertical_top(_HEADER_HEIGHT, _HEADER_BODY_GAP)
    _BODY_SPLIT: Final = _HEADER_SPLIT[1].split_vertical_bottom(FOOTNOTE_HEIGHT, FOOTNOTE_GAP)
    _TAKEAWAY_SPLIT: Final = _BODY_SPLIT[0].split_vertical_bottom(_TAKEAWAY_HEIGHT, _TAKEAWAY_GAP)
    _FOOTER_SPLIT: Final = _BODY_SPLIT[1].split_horizontal_left(
        Length(_FRAME_BOX.width - _PAGE_NUMBER_WIDTH - _PAGE_NUMBER_GAP), _PAGE_NUMBER_GAP
    )
    HEADER_BOX: Final[BoundingBox] = _HEADER_SPLIT[0]
    CONTENT_BOX: Final[BoundingBox] = _BODY_SPLIT[0]
    FULL_CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        _MARGIN_X, _COVER_MARGIN_Y, _FRAME_BOX.width, Length(SLIDE_HEIGHT - _COVER_MARGIN_Y * 2)
    )
    TAKEAWAY_CONTENT_BOX: Final[BoundingBox] = _TAKEAWAY_SPLIT[0]
    TAKEAWAY_BOX: Final[BoundingBox] = _TAKEAWAY_SPLIT[1]
    FOOTNOTE_BOX: Final[BoundingBox] = _FOOTER_SPLIT[0]
    PAGE_NUMBER_BOX: Final[BoundingBox] = _FOOTER_SPLIT[1]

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
    GUIDE_CAPTION_HEIGHT: Final[Length] = Inches(0.300)

    SPACE_AFTER_COMPACT_PT: Final[float] = 2.0
    SPACE_AFTER_BODY_PT: Final[float] = 6.0
    SPACE_AFTER_TITLE_PT: Final[float] = 4.0
    BORDER_WIDTH_HAIRLINE_PT: Final[float] = 0.5
    BORDER_WIDTH_THIN_PT: Final[float] = 0.75
    BORDER_WIDTH_DEFAULT_PT: Final[float] = 1.0
    BORDER_WIDTH_HIGHLIGHT_PT: Final[float] = 1.5
    BORDER_WIDTH_GAP_PT: Final[float] = Inches(0.070).pt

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
    FONT_PT_SECTION_TITLE: Final[float] = 26.0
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
            FONT_PT_SECTION_TITLE,
        }
    )


if SlideMaster.COLORS.keys() != set(get_args(ColorKey.__value__)):
    raise RuntimeError("SlideMaster.COLORS must match ColorKey literal members.")
if (
    frozenset(v for k, v in vars(SlideMaster).items() if k.startswith("FONT_PT_"))
    != SlideMaster.ALLOWED_FONT_PTS
):
    raise RuntimeError("SlideMaster.ALLOWED_FONT_PTS must match SlideMaster.FONT_PT_* tokens.")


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
        if self.text is not None:
            _check_type(self.text, str, "text")
            validate_xml_text(self.text)
        _check_color(self.color_key)
        _require(
            not isinstance(self.font_pt, bool) and self.font_pt in SlideMaster.ALLOWED_FONT_PTS,
            f"Forbidden font_pt={self.font_pt}; use SlideMaster.FONT_PT_*.",
        )
        for flag_name in ("bold", "bold_lead_in", "is_heading", "is_bullet"):
            _check_type(getattr(self, flag_name), bool, flag_name)
        _require(
            not (self.is_heading and self.is_bullet),
            "ParagraphSpec cannot set both is_heading and is_bullet.",
        )
        if self.alignment is not None:
            _check_type(self.alignment, PP_ALIGN, "alignment")
        if self.space_after_pt is not None:
            _finite_float(self.space_after_pt)
        if self.max_lines is not None:
            _int(self.max_lines, 1)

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


def _check_paragraph_specs(
    specs: Sequence[ParagraphSpec], *, allow_empty: bool = False
) -> tuple[ParagraphSpec, ...]:
    _require(
        isinstance(specs, Sequence) and not isinstance(specs, (str, bytes)),
        f"Invalid specs sequence: {specs!r}.",
    )
    items = tuple(specs)
    if not allow_empty:
        _require(bool(items), "Paragraph stack specs cannot be empty.")
    for item in items:
        _check_type(item, ParagraphSpec, "ParagraphSpec")
    return items


def notify_layout(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> tuple[ParagraphSpec, ...]:
    """Validate non-empty specs, extract active paragraphs, and notify layout observers."""
    _check_type(box, BoundingBox, "box")
    validated = _check_paragraph_specs(specs)
    active = tuple(s for s in validated if s.has_content)
    if active:
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, active)
    return active


def _split_lead_in(text: str) -> tuple[str, str] | None:
    """Split text at the earliest full-width '：' (ASCII ':' is preserved for ratios/times)."""
    head, sep, rest = text.partition("：")
    if not sep or not head.strip() or not rest.strip():
        return None
    return head + sep, rest


_TAB_RUN_RE: Final[re.Pattern[str]] = re.compile(r"\t+")
_INVISIBLE_CHAR_RE: Final[re.Pattern[str]] = re.compile(r"[\u00ad\u200b\u2060\ufeff]")
_ZERO_LEN: Final[Length] = Length(0)


def _init_text_frame(
    tf: TextFrame,
    anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    *,
    word_wrap: bool = True,
) -> TextFrame:
    tf.word_wrap = word_wrap
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = _ZERO_LEN
    tf.vertical_anchor = anchor
    return tf


def _write_paragraphs(tf: TextFrame, specs: Sequence[ParagraphSpec]) -> None:
    """Enable word wrap and write all styled paragraphs into a TextFrame."""
    tf.word_wrap = True
    last_idx = len(specs) - 1
    for idx, spec in enumerate(specs):
        p = tf.paragraphs[0] if idx == 0 else add_text_paragraph(tf)
        color = SlideMaster.COLORS[spec.color_key]
        configure_font(
            p.font,
            spec.font_pt,
            color,
            ea_typeface=SlideMaster.FONT_FAMILY_PRIMARY,
            latin_typeface=SlideMaster.FONT_FAMILY_SECONDARY,
            bold=spec.bold,
        )
        p.line_spacing = SlideMaster.LINE_HEIGHT_MULTIPLIER
        raw_text = spec.text or ""
        lead = _split_lead_in(raw_text) if spec.bold_lead_in and not spec.bold else None
        runs = ((lead[0], True), (lead[1], False)) if lead else ((raw_text, spec.bold),)
        for text_part, is_bold in runs:
            run = p.add_run()
            run.text = text_part
            configure_font(
                run.font,
                spec.font_pt,
                color,
                ea_typeface=SlideMaster.FONT_FAMILY_PRIMARY,
                latin_typeface=SlideMaster.FONT_FAMILY_SECONDARY,
                bold=is_bold,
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
# Tables
# ======================================================================

_EMU_TOL: Final[int] = 1


@dataclass(frozen=True, slots=True)
class TableBorderSpec:
    """Visual styling token for an individual OpenXML table cell border."""

    color: ColorKey
    width_pt: float = SlideMaster.BORDER_WIDTH_THIN_PT

    def __post_init__(self) -> None:
        _check_color(self.color)
        _finite_float(self.width_pt, gt_zero=True)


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
            _check_color(self.bg_color)
        for edge in ("border_top", "border_bottom", "border_left", "border_right"):
            if (border := getattr(self, edge)) is not None:
                _check_type(border, TableBorderSpec, edge)
        _check_type(self.vertical_anchor, MSO_ANCHOR, "vertical_anchor")
        object.__setattr__(self, "pad_x", _pad_pair(self.pad_x))
        object.__setattr__(self, "pad_y", Length(_int(self.pad_y)))

    @property
    def pad_lr(self) -> tuple[Length, Length]:
        """Return normalized left and right horizontal padding in EMUs."""
        return cast(tuple[Length, Length], self.pad_x)


_DEFAULT_TABLE_CELL_STYLE: Final[TableCellStyle] = TableCellStyle()


@dataclass(frozen=True, slots=True)
class TableCell:
    """Immutable content and style definition for a single native table cell."""

    specs: Sequence[ParagraphSpec] = ()
    style: TableCellStyle = _DEFAULT_TABLE_CELL_STYLE
    col_span: int = 1

    def __post_init__(self) -> None:
        _check_type(self.style, TableCellStyle, "style")
        _int(self.col_span, 1)
        object.__setattr__(self, "specs", _check_paragraph_specs(self.specs, allow_empty=True))


def _border_pair(spec: TableBorderSpec | None) -> tuple[float, OoxmlColor] | None:
    return None if spec is None else (spec.width_pt, SlideMaster.COLORS[spec.color])


def _apply_table_cell_style(cell: Any, style: TableCellStyle) -> None:
    """Apply padding, vertical anchor, ECMA-376 borders, and fill to a table cell."""
    cell.margin_left, cell.margin_right = style.pad_lr
    cell.margin_top = cell.margin_bottom = style.pad_y
    cell.vertical_anchor = style.vertical_anchor
    fill_color = SlideMaster.COLORS[style.bg_color] if style.bg_color is not None else None
    apply_table_cell_tc_pr(
        cell,
        left=_border_pair(style.border_left),
        right=_border_pair(style.border_right),
        top=_border_pair(style.border_top),
        bottom=_border_pair(style.border_bottom),
        fill_color=fill_color,
    )


def _merge_border(
    first: TableBorderSpec | None, second: TableBorderSpec | None, edge: str
) -> TableBorderSpec | None:
    _require(
        first is None or second is None or first == second,
        f"Conflicting shared table border on {edge}: {first!r} != {second!r}.",
    )
    return second if first is None else first


def _normalize_table_styles(
    rows: Sequence[Sequence[TableCell]], num_cols: int
) -> list[list[TableCellStyle]]:
    """Expand col_span cells and mirror shared interior borders across physical table cells."""
    grid: list[list[TableCellStyle]] = []
    for r_idx, row in enumerate(rows):
        expanded = [
            replace(
                cell.style,
                border_left=cell.style.border_left if i == 0 else None,
                border_right=cell.style.border_right if i == cell.col_span - 1 else None,
            )
            for cell in row
            for i in range(cell.col_span)
        ]
        _require(
            len(expanded) == num_cols,
            f"Table row {r_idx} column span ({len(expanded)}) != col_widths ({num_cols}).",
        )
        grid.append(expanded)
    for r in range(len(grid)):
        for c in range(num_cols - 1):
            b = _merge_border(
                grid[r][c].border_right, grid[r][c + 1].border_left, f"{r}:{c}|{c + 1}"
            )
            grid[r][c] = replace(grid[r][c], border_right=b)
            grid[r][c + 1] = replace(grid[r][c + 1], border_left=b)
    for r in range(len(grid) - 1):
        for c in range(num_cols):
            b = _merge_border(
                grid[r][c].border_bottom, grid[r + 1][c].border_top, f"{r}|{r + 1}:{c}"
            )
            grid[r][c] = replace(grid[r][c], border_bottom=b)
            grid[r + 1][c] = replace(grid[r + 1][c], border_top=b)
    # Mirror merged cell's right border onto its origin <a:tc> for PowerPoint/OOXML rendering.
    for r_idx, row in enumerate(rows):
        c_cur = 0
        for cell in row:
            if cell.col_span > 1:
                grid[r_idx][c_cur] = replace(
                    grid[r_idx][c_cur],
                    border_right=grid[r_idx][c_cur + cell.col_span - 1].border_right,
                )
            c_cur += cell.col_span
    return grid


type _TableCellPlan = tuple[int, int, int, tuple[ParagraphSpec, ...]]
type _PreparedTable = tuple[
    list[list[TableCellStyle]],
    tuple[Length, ...],
    tuple[Length, ...],
    list[_TableCellPlan],
]


def _prepare_table(
    box: BoundingBox,
    rows: Sequence[Sequence[TableCell]],
    col_widths: Sequence[Length],
    row_heights: Sequence[Length],
) -> _PreparedTable:
    """Validate table geometry, normalize shared borders, and atomically notify layout observers."""
    _check_type(box, BoundingBox, "box")
    _require(bool(rows) and bool(col_widths), "Table rows and col_widths cannot be empty.")
    _require(
        len(row_heights) == len(rows),
        f"row_heights length ({len(row_heights)}) != rows ({len(rows)}).",
    )
    col_emus = [_int(w, 1) for w in col_widths]
    row_emus = [_int(h, 1) for h in row_heights]
    _require(
        abs(sum(col_emus) - int(box.width)) <= _EMU_TOL
        and abs(sum(row_emus) - int(box.height)) <= _EMU_TOL,
        "Table col_widths/row_heights sum must match box dimensions within 1 EMU.",
    )
    styles = _normalize_table_styles(rows, len(col_widths))
    staged: list[tuple[int, int, int, BoundingBox, Sequence[ParagraphSpec]]] = []
    y_cur = int(box.top)
    for r_idx, (row_cells, row_h) in enumerate(zip(rows, row_emus, strict=True)):
        c_cur, x_cur = 0, int(box.left)
        for cell_spec in row_cells:
            span = cell_spec.col_span
            span_w = sum(col_emus[c_cur : c_cur + span])
            inner = BoundingBox(Length(x_cur), Length(y_cur), Length(span_w), Length(row_h)).inset(
                cell_spec.style.pad_x, cell_spec.style.pad_y
            )
            staged.append((r_idx, c_cur, span, inner, cell_spec.specs))
            x_cur += span_w
            c_cur += span
        y_cur += row_h
    plans = [
        (r_idx, c_cur, span, notify_layout(inner, specs) if specs else ())
        for r_idx, c_cur, span, inner, specs in staged
    ]
    return styles, tuple(Length(w) for w in col_emus), tuple(Length(h) for h in row_emus), plans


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
    purge_slide_shapes(slide)
    return slide


def set_first_slide_number(prs: PresentationType, first_num: int) -> None:
    """Set the starting slide number attribute (firstSlideNum) on presentation XML."""
    set_first_slide_number_xml(prs, _int(first_num))


# ======================================================================
# ShapeBuilder
# ======================================================================


@final
class ShapeBuilder:
    """Type-safe, self-validating primitives for OpenXML shapes, tables, and speaker notes."""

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
            ea_typeface=SlideMaster.FONT_FAMILY_PRIMARY,
            latin_typeface=SlideMaster.FONT_FAMILY_SECONDARY,
        )
        insert_slidenum_field_xml(p, slide.slide_id)

    @staticmethod
    def add_shape(
        slide: Slide,
        shape_type: MSO_SHAPE,
        box: BoundingBox,
        bg_color: ColorKey,
        *,
        adjustment: float | None = None,
    ) -> None:
        """Add a solid borderless OpenXML auto-shape with optional geometry adjustment."""
        _check_type(shape_type, MSO_SHAPE, "MSO_SHAPE")
        _check_color(bg_color)
        adj = _finite_float(adjustment) if adjustment is not None else None
        if adj is not None:
            _require(
                adj <= 1.0 and shape_supports_adjustment(shape_type),
                f"Invalid adjustment {adjustment!r} for {shape_type!r}.",
            )
        shape = slide.shapes.add_shape(shape_type, box.left, box.top, box.width, box.height)
        shape.shadow.inherit = False
        set_solid_fill(shape.fill, SlideMaster.COLORS[bg_color])
        shape.line.fill.background()
        if adj is not None:
            shape.adjustments[0] = adj

    @staticmethod
    def add_rect(slide: Slide, box: BoundingBox, bg_color: ColorKey) -> None:
        """Add a sharp rectangular shape accepting only SlideMaster ColorKey tokens."""
        ShapeBuilder.add_shape(slide, MSO_SHAPE.RECTANGLE, box, bg_color)

    @staticmethod
    def add_textbox(
        slide: Slide,
        box: BoundingBox,
        specs: ParagraphSpec | Sequence[ParagraphSpec],
        *,
        vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    ) -> None:
        """Create a zero-margin textbox and render styled paragraph(s)."""
        _check_type(vertical_anchor, MSO_ANCHOR, "vertical_anchor")
        spec_seq = (specs,) if isinstance(specs, ParagraphSpec) else specs
        if not (active := notify_layout(box, spec_seq)):
            return
        tf = _init_text_frame(
            slide.shapes.add_textbox(box.left, box.top, box.width, box.height).text_frame,
            vertical_anchor,
        )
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
        styles, norm_col_widths, norm_row_heights, plans = _prepare_table(
            box, rows, col_widths, row_heights
        )
        table = slide.shapes.add_table(
            len(rows), len(norm_col_widths), box.left, box.top, box.width, box.height
        ).table
        table.first_row = table.last_row = table.first_col = table.last_col = False
        table.horz_banding = table.vert_banding = False
        strip_table_style_id(table)
        for c_idx, cw in enumerate(norm_col_widths):
            table.columns[c_idx].width = cw
        for r_idx, (row_styles, rh) in enumerate(zip(styles, norm_row_heights, strict=True)):
            table.rows[r_idx].height = rh
            for c_idx, style in enumerate(row_styles):
                _apply_table_cell_style(table.cell(r_idx, c_idx), style)
        for r_idx, c_cur, col_span, active in plans:
            cell = table.cell(r_idx, c_cur)
            if col_span > 1:
                cell.merge(table.cell(r_idx, c_cur + col_span - 1))
            if active:
                _write_paragraphs(cell.text_frame, active)

    @staticmethod
    def set_speaker_notes(slide: Slide, notes: str) -> None:
        """Write styled speaker notes paragraphs to slide's native notesSlide without layout observation."""
        _require(isinstance(notes, str), "Speaker notes must be a string.")
        validate_xml_text(notes)
        lines: list[str] = []
        for raw_line in notes.splitlines():
            cleaned = _TAB_RUN_RE.sub(" ", _INVISIBLE_CHAR_RE.sub("", raw_line)).strip()
            if cleaned:
                lines.append(cleaned)
            elif lines and lines[-1]:
                lines.append("")
        if lines and not lines[-1]:
            lines.pop()
        _require(bool(lines), "Speaker notes must be a non-empty string.")
        tf = reset_notes_text_frame(slide)
        last_idx = len(lines) - 1
        specs = tuple(
            ParagraphSpec(
                line,
                SlideMaster.FONT_PT_BODY,
                "text_dark",
                bold_lead_in=True,
                space_after_pt=(
                    SlideMaster.SPACE_AFTER_BODY_PT
                    if line and idx < last_idx and lines[idx + 1]
                    else None
                ),
            )
            for idx, line in enumerate(lines)
        )
        _write_paragraphs(tf, specs)


_TAKEAWAY_COL_WIDTHS: Final[tuple[Length, Length]] = (
    SlideMaster.ACCENT_BAR_WIDTH,
    Length(SlideMaster.TAKEAWAY_BOX.width - SlideMaster.ACCENT_BAR_WIDTH),
)
_TAKEAWAY_ACCENT_CELL: Final[TableCell] = TableCell(
    (), TableCellStyle(bg_color="primary", pad_x=_ZERO_LEN, pad_y=_ZERO_LEN)
)
_TAKEAWAY_TEXT_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="highlight_bg",
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)


def render_standard_frame(
    slide: Slide,
    title: str,
    lead: str,
    footnote: str | None = None,
    *,
    takeaway: str | None = None,
) -> BoundingBox:
    """Render header, page number, optional footer, and optional takeaway band; return body box."""
    for val in (title, lead, *(x for x in (footnote, takeaway) if x is not None)):
        _require(isinstance(val, str) and bool(val.strip()), f"Invalid frame text: {val!r}.")
    header_specs = (
        ParagraphSpec(
            title,
            SlideMaster.FONT_PT_SLIDE_TITLE,
            "primary",
            bold=True,
            space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
            is_heading=True,
        ),
        ParagraphSpec(lead, SlideMaster.FONT_PT_LEAD, max_lines=2),
    )
    footnote_spec = (
        None
        if footnote is None
        else ParagraphSpec(footnote, SlideMaster.FONT_PT_CAPTION, "text_muted", max_lines=1)
    )
    takeaway_spec = (
        None if takeaway is None else ParagraphSpec(takeaway, bold_lead_in=True, max_lines=2)
    )
    ShapeBuilder.add_textbox(
        slide, SlideMaster.HEADER_BOX, header_specs, vertical_anchor=MSO_ANCHOR.TOP
    )
    if footnote_spec is not None:
        ShapeBuilder.add_textbox(slide, SlideMaster.FOOTNOTE_BOX, footnote_spec)
    ShapeBuilder.add_slide_number(slide, SlideMaster.PAGE_NUMBER_BOX)
    if takeaway_spec is None:
        return SlideMaster.CONTENT_BOX
    ShapeBuilder.add_table(
        slide,
        SlideMaster.TAKEAWAY_BOX,
        ((_TAKEAWAY_ACCENT_CELL, TableCell((takeaway_spec,), _TAKEAWAY_TEXT_STYLE)),),
        col_widths=_TAKEAWAY_COL_WIDTHS,
        row_heights=(SlideMaster.TAKEAWAY_BOX.height,),
    )
    return SlideMaster.TAKEAWAY_CONTENT_BOX

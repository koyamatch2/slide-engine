"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives.

Acts as the Single Source of Truth (SSOT) for design tokens and coordinates, while
isolating python-pptx DOM manipulations behind self-validating, type-safe primitives.
Maintains zero internal module dependencies to preserve a strict DAG.
"""

from __future__ import annotations

import copy
import math
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import KW_ONLY, dataclass, replace
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, final

from pptx.chart.data import ChartData
from pptx.chart.plot import BarPlot
from pptx.chart.series import BarSeries
from pptx.dml.color import RGBColor
from pptx.enum.chart import (
    XL_AXIS_CROSSES,
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_TICK_LABEL_POSITION,
    XL_TICK_MARK,
)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Length, Pt

if TYPE_CHECKING:
    from pptx.chart.chart import Chart
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import Slide
    from pptx.text.text import TextFrame

__all__ = [
    "BoundingBox",
    "CardStyle",
    "ChartStyle",
    "ColorKey",
    "DataLabelMode",
    "LayoutObserver",
    "ParagraphSpec",
    "ShapeBuilder",
    "SlideMaster",
    "TableBorderSpec",
    "TableCell",
    "TableCellStyle",
    "observe_layout",
    "validate_chart_inputs",
]


# ======================================================================
# Utilities & Geometry
# ======================================================================


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _emu(value: int | float | Length, *, min_val: int | None = None) -> int:
    """Convert an EMU/numeric value to int while rejecting underflows."""
    ival = int(value)
    if min_val is not None and ival < min_val:
        raise ValueError(f"Expected EMU length >= {min_val}, got {value!r}.")
    return ival


def _pad_pair(pad_x: Length | tuple[Length, Length]) -> tuple[Length, Length]:
    """Resolve symmetric or asymmetric horizontal padding into validated (left, right) EMUs."""
    left, right = pad_x if isinstance(pad_x, tuple) else (pad_x, pad_x)
    return Length(_emu(left, min_val=0)), Length(_emu(right, min_val=0))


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
        pad_left, pad_right = _pad_pair(pad_x)
        py = _emu(pad_y, min_val=0)
        return BoundingBox(
            Length(int(self.left) + int(pad_left)),
            Length(int(self.top) + py),
            Length(int(self.width) - int(pad_left) - int(pad_right)),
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
        _require(bool(weights), "split_horizontal_weights weights cannot be empty.")
        _require(
            all(w > 0 for w in weights),
            "split_horizontal_weights weights must be positive integers.",
        )
        gx = _emu(gap_x, min_val=0)
        num_cols = len(weights)
        avail_w = int(self.width) - gx * (num_cols - 1)
        w_sum = sum(weights)
        col_ws = [(avail_w * w) // w_sum for w in weights]
        col_ws[-1] += avail_w - sum(col_ws)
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
        _require(rows > 0 and cols > 0, "sub_grid rows and cols must be positive.")
        gx = _emu(gap_x, min_val=0)
        gy = _emu(gap_x if gap_y is None else gap_y, min_val=0)
        cw = Length(int((self.width - gx * (cols - 1)) / cols))
        ch = Length(int((self.height - gy * (rows - 1)) / rows))
        return [
            BoundingBox(Length(self.left + c * (cw + gx)), Length(self.top + r * (ch + gy)), cw, ch)
            for r in range(rows)
            for c in range(cols)
        ]

    def center_vertical(self, max_height: Length) -> BoundingBox:
        """Return a vertically centered sub-box clamped to at most max_height."""
        h = Length(min(_emu(max_height, min_val=1), int(self.height)))
        return BoundingBox(self.left, Length(int(self.top + (self.height - h) / 2)), self.width, h)

    def align_right(self, max_width: Length) -> BoundingBox:
        """Return a right-aligned sub-box clamped to at most max_width."""
        w = Length(min(_emu(max_width, min_val=1), int(self.width)))
        return BoundingBox(Length(int(self.right) - int(w)), self.top, w, self.height)


# ======================================================================
# Design Tokens (SSOT)
# ======================================================================

type ColorKey = Literal[
    "primary",
    "secondary",
    "secondary_light",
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
type DataLabelMode = Literal["all", "highlight_only", "none"]

_MARGIN_RIGHT: Final[Length] = Inches(0.500)
_COVER_MARGIN_Y: Final[Length] = Inches(0.500)
_HEADER_BODY_GAP: Final[Length] = Inches(0.160)


@final
class SlideMaster:
    """Single Source of Truth (SSOT) for slide dimensions, spacing, colors, and typography."""

    SLIDE_WIDTH: Final[Length] = Inches(13.333)
    SLIDE_HEIGHT: Final[Length] = Inches(7.500)
    MARGIN_LEFT: Final[Length] = Inches(0.500)
    MARGIN_TOP: Final[Length] = Inches(0.320)
    MARGIN_BOTTOM: Final[Length] = Inches(0.340)
    HEADER_HEIGHT: Final[Length] = Inches(1.240)
    TAKEAWAY_HEIGHT: Final[Length] = Inches(0.620)
    TAKEAWAY_GAP: Final[Length] = Inches(0.140)
    FOOTNOTE_GAP: Final[Length] = Inches(0.120)
    FOOTNOTE_HEIGHT: Final[Length] = Inches(0.220)

    CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        MARGIN_LEFT,
        Length(MARGIN_TOP + HEADER_HEIGHT + _HEADER_BODY_GAP),
        Length(SLIDE_WIDTH - MARGIN_LEFT - _MARGIN_RIGHT),
        Length(
            SLIDE_HEIGHT
            - MARGIN_BOTTOM
            - FOOTNOTE_HEIGHT
            - FOOTNOTE_GAP
            - MARGIN_TOP
            - HEADER_HEIGHT
            - _HEADER_BODY_GAP
        ),
    )
    FULL_CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        MARGIN_LEFT,
        _COVER_MARGIN_Y,
        CONTENT_BOX.width,
        Length(SLIDE_HEIGHT - _COVER_MARGIN_Y * 2),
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

    COLORS: Final[Mapping[ColorKey, RGBColor]] = MappingProxyType(
        {
            "primary": RGBColor(16, 44, 87),
            "secondary": RGBColor(45, 92, 143),
            "secondary_light": RGBColor(106, 146, 188),
            "accent": RGBColor(186, 70, 24),
            "accent_bg": RGBColor(254, 233, 214),
            "status_positive": RGBColor(16, 118, 110),
            "status_negative": RGBColor(180, 40, 56),
            "text_dark": RGBColor(30, 36, 43),
            "text_light": RGBColor(255, 255, 255),
            "text_muted": RGBColor(100, 110, 122),
            "bg_light": RGBColor(244, 246, 249),
            "bg_white": RGBColor(255, 255, 255),
            "border": RGBColor(212, 218, 226),
            "highlight_bg": RGBColor(232, 240, 250),
        }
    )

    FONT_FAMILY_PRIMARY: Final[str] = "BIZ UDPGothic"
    FONT_FAMILY_SECONDARY: Final[str] = "Arial"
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

_OOXML_BULLET_SIZE_PCT: Final[str] = "100000"
_OOXML_LANG: Final[str] = "ja-JP"
_SLIDE_NUM_FIELD_ID: Final[str] = "{B6F15528-F159-4107-2D45-C7B5E268A3E5}"
_P_PR_POST_BULLET_TAGS: Final[tuple[str, ...]] = ("a:tabLst", "a:defRPr", "a:extLst")
_R_PR_POST_FONT_TAGS: Final[tuple[str, ...]] = (
    "a:sym",
    "a:hlinkClick",
    "a:hlinkMouseOver",
    "a:rtl",
    "a:extLst",
)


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
        if self.font_pt not in SlideMaster.ALLOWED_FONT_PTS:
            raise ValueError(f"Forbidden font_pt={self.font_pt}; use SlideMaster.FONT_PT_*.")

    @property
    def has_content(self) -> bool:
        """Return True when the paragraph contains non-whitespace text to render."""
        return bool(self.text and self.text.strip())

    @property
    def effective_max_lines(self) -> int | None:
        """Resolve explicit line limit (1 for headings by default unless overridden)."""
        if self.max_lines is not None:
            return self.max_lines
        return 1 if self.is_heading else None

    def effective_space_after_pt(self, *, is_last: bool) -> float | None:
        """Resolve post-paragraph spacing, applying bullet default when omitted."""
        if self.space_after_pt is not None:
            return self.space_after_pt
        return SlideMaster.SPACE_AFTER_BODY_PT if self.is_bullet and not is_last else None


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


def _rgb(color: ColorKey | RGBColor) -> RGBColor:
    return color if isinstance(color, RGBColor) else SlideMaster.COLORS[color]


def _configure_font(
    font: Any,
    font_pt: float,
    color: ColorKey | RGBColor,
    *,
    bold: bool = False,
) -> None:
    """Apply East Asian/Latin font script separation, size, color, and bold weight tokens."""
    latin = SlideMaster.FONT_FAMILY_SECONDARY
    font.name = latin
    r_pr = font._element
    r_pr.set("lang", _OOXML_LANG)
    r_pr.remove_all("a:ea", "a:cs")
    r_pr.insert_element_before(
        parse_xml(f'<a:ea {nsdecls("a")} typeface="{SlideMaster.FONT_FAMILY_PRIMARY}"/>'),
        *_R_PR_POST_FONT_TAGS,
    )
    r_pr.insert_element_before(
        parse_xml(f'<a:cs {nsdecls("a")} typeface="{latin}"/>'), *_R_PR_POST_FONT_TAGS
    )
    font.size = Pt(font_pt)
    font.color.rgb = _rgb(color)
    font.bold = bold


def _split_lead_in(text: str) -> tuple[str, str] | None:
    """Split text at the earliest '：' separator when both sides are non-empty."""
    if (idx := text.find("：")) < 0:
        return None
    split_at = idx + 1
    lead, rest = text[:split_at], text[split_at:]
    if not text[:idx].lstrip("• \t\u3000").strip() or not rest.strip():
        return None
    return lead, rest


def _apply_native_bullet(p: Any, color_key: ColorKey) -> None:
    """Apply hanging indent and OpenXML bullet properties before post-bullet paragraph elements."""
    indent_emu = int(Pt(SlideMaster.BULLET_HANGING_INDENT_PT))
    p_pr = p._p.get_or_add_pPr()
    p_pr.set("marL", str(indent_emu))
    p_pr.set("indent", str(-indent_emu))
    color = SlideMaster.COLORS[color_key]
    for xml in (
        f'<a:buClr {nsdecls("a")}><a:srgbClr val="{color}"/></a:buClr>',
        f'<a:buSzPct {nsdecls("a")} val="{_OOXML_BULLET_SIZE_PCT}"/>',
        f'<a:buFont {nsdecls("a")} typeface="{SlideMaster.FONT_FAMILY_SECONDARY}"/>',
        f'<a:buChar {nsdecls("a")} char="•"/>',
    ):
        p_pr.insert_element_before(parse_xml(xml), *_P_PR_POST_BULLET_TAGS)


def _resolve_active_specs(
    box: BoundingBox | None, specs: Sequence[ParagraphSpec]
) -> tuple[ParagraphSpec, ...]:
    """Validate non-empty specs, extract active paragraphs, and notify layout observers."""
    _require(bool(specs), "Paragraph stack specs cannot be empty.")
    active_specs = tuple(s for s in specs if s.has_content)
    if active_specs and box is not None and (observers := _LAYOUT_OBSERVERS.get()):
        for observer in observers:
            observer(box, active_specs)
    return active_specs


def _write_paragraphs(tf: TextFrame, specs: Sequence[ParagraphSpec]) -> None:
    """Enable word wrap and write all styled paragraphs into a TextFrame."""
    tf.word_wrap = True
    last_idx = len(specs) - 1
    for idx, spec in enumerate(specs):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        _configure_font(p.font, spec.font_pt, spec.color_key, bold=spec.bold)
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
            _configure_font(run.font, spec.font_pt, spec.color_key, bold=is_bold)
        p.alignment = PP_ALIGN.LEFT if spec.alignment is None else spec.alignment
        if (space_after := spec.effective_space_after_pt(is_last=idx == last_idx)) is not None:
            p.space_after = Pt(space_after)
        if spec.is_bullet:
            _apply_native_bullet(p, spec.color_key)


# ======================================================================
# Shapes & Cards
# ======================================================================


@dataclass(frozen=True, slots=True)
class CardStyle:
    """Visual styling tokens for OpenXML shape cards."""

    bg_color: ColorKey = "bg_white"
    border_color: ColorKey | None = None
    pad_x: Length | tuple[Length, Length] = SlideMaster.CARD_PADDING_X
    pad_y: Length = SlideMaster.CARD_PADDING_Y
    shape_type: MSO_SHAPE = MSO_SHAPE.RECTANGLE
    adjustment: float | None = None


def _set_line(line: Any, color: ColorKey | RGBColor, width_pt: float) -> None:
    line.color.rgb = _rgb(color)
    line.width = Pt(width_pt)


def _set_solid_fill(fill: Any, color: ColorKey | RGBColor) -> None:
    fill.solid()
    fill.fore_color.rgb = _rgb(color)


def _add_solid_shape(
    slide: Slide,
    shape_type: MSO_SHAPE,
    box: BoundingBox,
    bg_color: ColorKey,
    border_color: ColorKey | None = None,
) -> Any:
    shape = slide.shapes.add_shape(shape_type, box.left, box.top, box.width, box.height)
    shape.shadow.inherit = False
    _set_solid_fill(shape.fill, bg_color)
    shape.line.fill.background()
    if border_color is not None:
        _set_line(shape.line, border_color, SlideMaster.BORDER_WIDTH_DEFAULT_PT)
    return shape


# ======================================================================
# Charts
# ======================================================================

_BORDER_WIDTH_HAIRLINE_PT: Final[float] = 0.5
_CHART_LINE_EMPHASIS_PT: Final[float] = 2.25
_CHART_SERIES_COLORS: Final[tuple[RGBColor, ...]] = (
    SlideMaster.COLORS["primary"],
    SlideMaster.COLORS["secondary"],
    SlideMaster.COLORS["secondary_light"],
    RGBColor(162, 190, 220),
)
_CHART_MUTED_SERIES_COLORS: Final[tuple[RGBColor, ...]] = (
    SlideMaster.COLORS["text_muted"],
    RGBColor(144, 154, 166),
    RGBColor(186, 194, 204),
)
_DARK_CHART_COLORS: Final[frozenset[RGBColor]] = frozenset(
    {
        SlideMaster.COLORS["primary"],
        SlideMaster.COLORS["secondary"],
        SlideMaster.COLORS["accent"],
        SlideMaster.COLORS["text_muted"],
    }
)
_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_HBAR_CAT_WIDTH_RATIO: Final[float] = 0.25
_CHART_SER_WIDTH_RATIO: Final[float] = 0.80
_CHART_UNIT_WIDTH: Final[Length] = Inches(2.000)
_STACKED_CHART_TYPES: Final[frozenset[XL_CHART_TYPE]] = frozenset(
    {XL_CHART_TYPE.COLUMN_STACKED_100, XL_CHART_TYPE.BAR_STACKED_100}
)
_HORIZONTAL_BAR_CHART_TYPES: Final[frozenset[XL_CHART_TYPE]] = frozenset(
    {XL_CHART_TYPE.BAR_CLUSTERED, XL_CHART_TYPE.BAR_STACKED_100}
)
_CLUSTERED_BAR_CHART_TYPES: Final[frozenset[XL_CHART_TYPE]] = frozenset(
    {XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED}
)
_BAR_CHART_TYPES: Final[frozenset[XL_CHART_TYPE]] = (
    _CLUSTERED_BAR_CHART_TYPES | _STACKED_CHART_TYPES
)
_SUPPORTED_CHART_TYPES: Final[frozenset[XL_CHART_TYPE]] = _BAR_CHART_TYPES | {
    XL_CHART_TYPE.LINE_MARKERS
}
_CHART_DATA_LABEL_POSITIONS: Final[Mapping[XL_CHART_TYPE, XL_LABEL_POSITION]] = MappingProxyType(
    {
        XL_CHART_TYPE.COLUMN_CLUSTERED: XL_LABEL_POSITION.OUTSIDE_END,
        XL_CHART_TYPE.BAR_CLUSTERED: XL_LABEL_POSITION.OUTSIDE_END,
        XL_CHART_TYPE.LINE_MARKERS: XL_LABEL_POSITION.ABOVE,
        XL_CHART_TYPE.COLUMN_STACKED_100: XL_LABEL_POSITION.CENTER,
        XL_CHART_TYPE.BAR_STACKED_100: XL_LABEL_POSITION.CENTER,
    }
)
_CHART_GAP_WIDTH: Final[int] = 80
_CHART_GENERAL_NUMBER_FORMAT: Final[str] = "#,##0.##"
_CHART_PERCENT_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {0: '0%;-0%;""', 1: '0.0%;-0.0%;""'}
)


@dataclass(frozen=True, slots=True)
class ChartStyle:
    """Visual styling tokens for native OpenXML charts."""

    data_label_mode: DataLabelMode = "all"
    highlight_series_index: int | None = None
    highlight_category_index: int | None = None
    percent_decimals: Literal[0, 1] | None = None
    unit: str | None = None

    def __post_init__(self) -> None:
        _require(
            self.highlight_series_index is None or self.highlight_category_index is None,
            "Cannot specify both highlight_series_index and highlight_category_index.",
        )
        if self.highlight_series_index is not None:
            _require(
                self.highlight_series_index >= 0,
                f"highlight_series_index must be >= 0, got {self.highlight_series_index}.",
            )
        if self.highlight_category_index is not None:
            _require(
                self.highlight_category_index >= 0,
                f"highlight_category_index must be >= 0, got {self.highlight_category_index}.",
            )
        if self.data_label_mode == "highlight_only":
            _require(
                self.highlight_series_index is not None
                or self.highlight_category_index is not None,
                "data_label_mode='highlight_only' requires highlight_series_index or highlight_category_index.",
            )


def _resolve_chart_series_colors(series_count: int, style: ChartStyle) -> tuple[RGBColor, ...]:
    """Resolve deterministic color palette tokens for chart series based on highlight mode."""
    if style.highlight_series_index is not None:
        muted_iter = iter(_CHART_MUTED_SERIES_COLORS)
        return tuple(
            SlideMaster.COLORS["accent"]
            if idx == style.highlight_series_index
            else next(muted_iter)
            for idx in range(series_count)
        )
    if style.highlight_category_index is not None:
        return (SlideMaster.COLORS["text_muted"],)
    return _CHART_SERIES_COLORS


def _apply_number_format(target: Any, number_format: str) -> None:
    """Apply explicit unlinked OpenXML number format to axis tick labels or data labels."""
    target.number_format_is_linked = False
    target.number_format = number_format


def _style_chart_axes(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    *,
    has_negative: bool,
    number_format: str,
) -> None:
    """Style category/value axes and hide value axis on 100% stacked charts."""
    cat_axis = chart.category_axis
    cat_axis.major_tick_mark = XL_TICK_MARK.NONE
    cat_axis.minor_tick_mark = XL_TICK_MARK.NONE
    _configure_font(cat_axis.tick_labels.font, SlideMaster.FONT_PT_CAPTION, "text_muted")
    _set_line(
        cat_axis.format.line,
        "text_muted" if has_negative else "border",
        SlideMaster.BORDER_WIDTH_THIN_PT,
    )
    cat_axis.has_major_gridlines = False
    if has_negative:
        cat_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW

    val_axis = chart.value_axis
    val_axis.major_tick_mark = XL_TICK_MARK.NONE
    val_axis.minor_tick_mark = XL_TICK_MARK.NONE
    if chart_type in _HORIZONTAL_BAR_CHART_TYPES:
        cat_axis.reverse_order = True
        val_axis._element._remove_crosses()
        val_axis._element._add_crosses(val=XL_AXIS_CROSSES.MAXIMUM)

    if chart_type in _STACKED_CHART_TYPES:
        val_axis.has_major_gridlines = False
        val_axis.visible = False
        return
    _configure_font(val_axis.tick_labels.font, SlideMaster.FONT_PT_CAPTION, "text_muted")
    _apply_number_format(val_axis.tick_labels, number_format)
    _set_line(val_axis.format.line, "border", SlideMaster.BORDER_WIDTH_THIN_PT)
    val_axis.has_major_gridlines = True
    _set_line(val_axis.major_gridlines.format.line, "border", _BORDER_WIDTH_HAIRLINE_PT)


def _style_chart_series(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    style: ChartStyle,
    series_colors: tuple[RGBColor, ...],
) -> None:
    """Style chart legend, series fills, line weights/markers, and stacked boundaries."""
    if chart_type in _BAR_CHART_TYPES and isinstance(plot := chart.plots[0], BarPlot):
        plot.gap_width = _CHART_GAP_WIDTH
    chart.has_legend = len(chart.series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        _configure_font(chart.legend.font, SlideMaster.FONT_PT_CAPTION, "text_dark")

    for idx, series in enumerate(chart.series):
        color = series_colors[idx % len(series_colors)]
        if chart_type == XL_CHART_TYPE.LINE_MARKERS:
            if style.highlight_series_index is None:
                line_w = SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
            elif idx == style.highlight_series_index:
                line_w = _CHART_LINE_EMPHASIS_PT
            else:
                line_w = SlideMaster.BORDER_WIDTH_DEFAULT_PT
            _set_line(series.format.line, color, line_w)
            _set_solid_fill(series.marker.format.fill, color)
            _set_line(series.marker.format.line, color, SlideMaster.BORDER_WIDTH_DEFAULT_PT)
        else:
            if isinstance(series, BarSeries):
                series.invert_if_negative = False
            _set_solid_fill(series.format.fill, color)
            if chart_type in _STACKED_CHART_TYPES:
                _set_line(series.format.line, "bg_white", _BORDER_WIDTH_HAIRLINE_PT)
            elif style.highlight_category_index is not None:
                _set_solid_fill(series.points[style.highlight_category_index].format.fill, "accent")


def _style_chart_data_labels(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    style: ChartStyle,
    series_colors: tuple[RGBColor, ...],
    *,
    number_format: str,
) -> None:
    """Apply data label visibility, position, and contrast-aware font styling."""
    chart.plots[0].has_data_labels = False
    if style.data_label_mode == "none":
        return
    is_stacked = chart_type in _STACKED_CHART_TYPES
    label_pos = _CHART_DATA_LABEL_POSITIONS[chart_type]
    target_indices: Sequence[int] = ()
    if style.data_label_mode == "highlight_only" and style.highlight_category_index is not None:
        ser_dls = chart.series[0].data_labels
        ser_dls.show_value = False
        _apply_number_format(ser_dls, number_format)
    elif style.data_label_mode == "all":
        target_indices = range(len(chart.series))
    elif (hl_idx := style.highlight_series_index) is not None:
        target_indices = (hl_idx,)

    for idx in target_indices:
        series = chart.series[idx]
        bg_rgb = series_colors[idx % len(series_colors)]
        fg_key: ColorKey = (
            ("text_light" if bg_rgb in _DARK_CHART_COLORS else "text_dark")
            if is_stacked
            else "text_dark"
        )
        is_hl = style.data_label_mode == "highlight_only" or idx == style.highlight_series_index
        dl = series.data_labels
        dl.show_value = True
        dl.position = label_pos
        _apply_number_format(dl, number_format)
        _configure_font(dl.font, SlideMaster.FONT_PT_LABEL, fg_key, bold=is_hl)
    if style.highlight_category_index is not None:
        pt_dl = chart.series[0].points[style.highlight_category_index].data_label
        pt_dl.position = label_pos
        _configure_font(pt_dl.font, SlideMaster.FONT_PT_LABEL, "text_dark", bold=True)
        d_lbl = pt_dl._get_or_add_dLbl()
        if (show_val := d_lbl.find(qn("c:showVal"))) is not None:
            show_val.set("val", "1")
        else:
            d_lbl.append(parse_xml(f'<c:showVal {nsdecls("c")} val="1"/>'))


def _notify_chart_labels(
    chart_box: BoundingBox,
    chart_type: XL_CHART_TYPE,
    categories: Sequence[str],
    series_names: Sequence[str],
) -> None:
    """Notify active layout observers of chart category and legend label bounding boxes."""
    if not (observers := _LAYOUT_OBSERVERS.get()):
        return
    cat_w = Length(
        _emu(
            chart_box.width * _CHART_HBAR_CAT_WIDTH_RATIO
            if chart_type in _HORIZONTAL_BAR_CHART_TYPES
            else (chart_box.width * _CHART_CAT_WIDTH_RATIO) / len(categories),
            min_val=1,
        )
    )
    ser_w = Length(_emu((chart_box.width * _CHART_SER_WIDTH_RATIO) / len(series_names), min_val=1))
    for items, lbl_w in ((categories, cat_w), (series_names, ser_w)):
        lbl_box = BoundingBox(chart_box.left, chart_box.top, lbl_w, chart_box.height)
        for text in items:
            specs = (ParagraphSpec(text, SlideMaster.FONT_PT_CAPTION, is_heading=True),)
            for observer in observers:
                observer(lbl_box, specs)


def validate_chart_inputs(
    chart_type: XL_CHART_TYPE,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float]]],
    style: ChartStyle,
) -> None:
    """Validate chart dimensions, finite values, and highlight indices fail-fast."""
    _require(chart_type in _SUPPORTED_CHART_TYPES, f"Unsupported chart_type: {chart_type}.")
    _require(bool(categories), "Chart categories cannot be empty.")
    _require(bool(series), "Chart series cannot be empty.")
    _require(
        all(len(values) == len(categories) for _, values in series),
        "All chart series values must match categories length.",
    )
    _require(
        all(math.isfinite(v) for _, values in series for v in values),
        "All chart series values must be finite numbers.",
    )
    if style.highlight_series_index is not None:
        _require(
            style.highlight_series_index < len(series),
            f"highlight_series_index ({style.highlight_series_index}) out of bounds for {len(series)} series.",
        )
        _require(
            len(series) - 1 <= len(_CHART_MUTED_SERIES_COLORS),
            f"At most {len(_CHART_MUTED_SERIES_COLORS) + 1} series supported when highlighting a series, got {len(series)}.",
        )
    if style.highlight_category_index is not None:
        _require(len(series) == 1, "highlight_category_index requires single-series chart.")
        _require(
            chart_type in _CLUSTERED_BAR_CHART_TYPES,
            f"highlight_category_index is only supported for clustered column/bar charts, got {chart_type}.",
        )
        _require(
            style.highlight_category_index < len(categories),
            f"highlight_category_index ({style.highlight_category_index}) out of bounds for {len(categories)} categories.",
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
        _require(self.col_span >= 1, f"TableCell col_span must be >= 1, got {self.col_span}.")


def _border_xml(tag: str, spec: TableBorderSpec | None) -> str:
    """Build ECMA-376 cell border XML element with explicit noFill or solid stroke."""
    if spec is None:
        return f"<a:{tag} {nsdecls('a')}><a:noFill/></a:{tag}>"
    w_emu = int(Pt(spec.width_pt))
    rgb = SlideMaster.COLORS[spec.color]
    return (
        f'<a:{tag} {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
        f'<a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill>'
        f'<a:prstDash val="solid"/>'
        f"</a:{tag}>"
    )


def _apply_table_cell_style(cell: Any, style: TableCellStyle) -> None:
    """Apply padding, vertical anchor, ECMA-376 borders, and fill to a table cell."""
    cell.margin_left, cell.margin_right = _pad_pair(style.pad_x)
    cell.margin_top = cell.margin_bottom = style.pad_y
    cell.vertical_anchor = style.vertical_anchor
    tc_pr = cell._tc.get_or_add_tcPr()
    del tc_pr[:]
    fill_xml = (
        f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{SlideMaster.COLORS[style.bg_color]}"/></a:solidFill>'
        if style.bg_color is not None
        else f"<a:noFill {nsdecls('a')}/>"
    )
    for xml in (
        _border_xml("lnL", style.border_left),
        _border_xml("lnR", style.border_right),
        _border_xml("lnT", style.border_top),
        _border_xml("lnB", style.border_bottom),
        fill_xml,
    ):
        tc_pr.append(parse_xml(xml))


def _resolve_shared_border(
    first: TableBorderSpec | None,
    second: TableBorderSpec | None,
    edge: str,
) -> TableBorderSpec | None:
    """Resolve a shared interior cell border symmetrically and reject conflicting specs."""
    if first is None:
        return second
    if second is None:
        return first
    _require(
        first == second, f"Conflicting shared table border on {edge}: {first!r} != {second!r}."
    )
    return first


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
            left_cell, right_cell = grid[r][c], grid[r][c + 1]
            border = _resolve_shared_border(
                left_cell.border_right, right_cell.border_left, f"row {r} col {c}|{c + 1}"
            )
            grid[r][c] = replace(left_cell, border_right=border)
            grid[r][c + 1] = replace(right_cell, border_left=border)
    for r in range(num_rows - 1):
        for c in range(num_cols):
            top_cell, bot_cell = grid[r][c], grid[r + 1][c]
            border = _resolve_shared_border(
                top_cell.border_bottom, bot_cell.border_top, f"row {r}|{r + 1} col {c}"
            )
            grid[r][c] = replace(top_cell, border_bottom=border)
            grid[r + 1][c] = replace(bot_cell, border_top=border)
    return grid


def _validate_table_inputs(
    box: BoundingBox,
    rows: Sequence[Sequence[TableCell]],
    col_widths: Sequence[Length],
    row_heights: Sequence[Length],
) -> tuple[list[int], list[int], list[list[TableCellStyle]]]:
    """Validate table dimensions, col_span sums, box bounds, and cell padding fail-fast."""
    _require(bool(rows), "Table rows cannot be empty.")
    _require(bool(col_widths), "Table col_widths cannot be empty.")
    num_rows = len(rows)
    num_cols = len(col_widths)
    _require(
        len(row_heights) == num_rows,
        f"row_heights length ({len(row_heights)}) != rows ({num_rows}).",
    )
    for r_idx, row in enumerate(rows):
        span_sum = sum(cell.col_span for cell in row)
        _require(
            span_sum == num_cols,
            f"Table row {r_idx} column span ({span_sum}) != col_widths ({num_cols}).",
        )
    col_emus = [_emu(w, min_val=1) for w in col_widths]
    row_emus = [_emu(h, min_val=1) for h in row_heights]
    _require(
        abs(sum(col_emus) - int(box.width)) <= _EMU_TOL,
        f"sum(col_widths) ({sum(col_emus)}) must match box.width ({int(box.width)}) within {_EMU_TOL} EMU.",
    )
    _require(
        abs(sum(row_emus) - int(box.height)) <= _EMU_TOL,
        f"sum(row_heights) ({sum(row_emus)}) must match box.height ({int(box.height)}) within {_EMU_TOL} EMU.",
    )
    styles = _normalize_table_styles(rows)
    for row_styles, rh in zip(styles, row_emus, strict=True):
        for style, cw in zip(row_styles, col_emus, strict=True):
            pad_l, pad_r = _pad_pair(style.pad_x)
            _require(
                cw - int(pad_l) - int(pad_r) >= 1 and rh - int(style.pad_y) * 2 >= 1,
                "Table cell box is too small for padding.",
            )
    return col_emus, row_emus, styles


# ======================================================================
# ShapeBuilder
# ======================================================================


class ShapeBuilder:
    """Type-safe, self-validating primitives for OpenXML shapes, tables, and charts."""

    @staticmethod
    def clean_slide_canvas(slide: Slide) -> None:
        """Purge all slide-level shapes from the slide canvas."""
        for shape in list(slide.shapes):
            shape.element.getparent().remove(shape.element)

    @staticmethod
    def set_first_slide_number(prs: PresentationType, first_num: int) -> None:
        """Set the starting slide number attribute (firstSlideNum) on presentation XML."""
        _require(first_num >= 0, f"first_num must be >= 0, got {first_num}.")
        prs._element.set("firstSlideNum", str(first_num))

    @staticmethod
    def add_slide_number(slide: Slide, box: BoundingBox) -> None:
        """Add a right-aligned native OpenXML slidenum field within box."""
        tb = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        tf = tb.text_frame
        tf.word_wrap = False
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Length(0)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT
        p.line_spacing = SlideMaster.LINE_HEIGHT_MULTIPLIER
        _configure_font(p.font, SlideMaster.FONT_PT_CAPTION, "text_muted")
        fld_rpr = copy.deepcopy(p.font._element)
        fld_rpr.tag = qn("a:rPr")
        fld = parse_xml(
            f'<a:fld {nsdecls("a")} id="{_SLIDE_NUM_FIELD_ID}" type="slidenum"><a:t>‹#›</a:t></a:fld>'
        )
        fld.insert(0, fld_rpr)
        p._p.insert_element_before(fld, "a:endParaRPr")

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
        active_specs = _resolve_active_specs(box, spec_seq)
        if not active_specs:
            return
        tf = slide.shapes.add_textbox(box.left, box.top, box.width, box.height).text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Length(0)
        tf.vertical_anchor = vertical_anchor
        _write_paragraphs(tf, active_specs)

    @staticmethod
    def add_styled_card(
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        style: CardStyle,
    ) -> None:
        """Render a styled shape card and populate an inset paragraph stack."""
        inner = box.inset(style.pad_x, style.pad_y)
        active_specs = _resolve_active_specs(inner, specs)
        shape = _add_solid_shape(
            slide,
            style.shape_type,
            box,
            style.bg_color,
            style.border_color,
        )
        if style.adjustment is not None:
            shape.adjustments[0] = style.adjustment
        if not active_specs:
            return
        tf = shape.text_frame
        tf.margin_left = Length(int(inner.left) - int(box.left))
        tf.margin_right = Length(int(box.right) - int(inner.right))
        tf.margin_top = tf.margin_bottom = style.pad_y
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        _write_paragraphs(tf, active_specs)

    @classmethod
    def add_chart(
        cls,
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
        has_negative = any(v < 0 for _, values in series for v in values)
        if style.unit:
            unit_row, chart_box = box.split_vertical_top(
                SlideMaster.UNIT_HEADER_HEIGHT, SlideMaster.UNIT_HEADER_GAP
            )
            cls.add_textbox(
                slide,
                unit_row.align_right(_CHART_UNIT_WIDTH),
                ParagraphSpec(
                    f"(単位: {style.unit})",
                    SlideMaster.FONT_PT_CAPTION,
                    "text_muted",
                    alignment=PP_ALIGN.RIGHT,
                    max_lines=1,
                ),
            )
        else:
            chart_box = box
        number_format = (
            _CHART_PERCENT_FORMATS[style.percent_decimals]
            if style.percent_decimals is not None
            else _CHART_GENERAL_NUMBER_FORMAT
        )
        chart_data = ChartData(number_format=number_format)
        chart_data.categories = list(categories)
        for name, values in series:
            chart_data.add_series(name, list(values))
        frame: Any = slide.shapes.add_chart(
            chart_type, chart_box.left, chart_box.top, chart_box.width, chart_box.height, chart_data
        )
        chart = frame.chart
        chart.has_title = False
        _configure_font(chart.font, SlideMaster.FONT_PT_CAPTION, "text_dark")
        _style_chart_axes(chart, chart_type, has_negative=has_negative, number_format=number_format)
        _style_chart_series(chart, chart_type, style, series_colors)
        _style_chart_data_labels(
            chart, chart_type, style, series_colors, number_format=number_format
        )
        _notify_chart_labels(chart_box, chart_type, categories, [name for name, _ in series])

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
        if (tbl_pr := table._tbl.tblPr) is not None:
            tbl_pr.remove_all("a:tableStyleId")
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
                    if active := _resolve_active_specs(inner, cell_spec.specs):
                        _write_paragraphs(table.cell(r_idx, c_cur).text_frame, active)
                x_cur += span_w
                c_cur += cell_spec.col_span
            for c_idx, style in enumerate(row_styles):
                _apply_table_cell_style(table.cell(r_idx, c_idx), style)
            y_cur += row_h

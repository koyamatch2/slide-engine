"""Core base module providing layout geometry, design tokens, and OpenXML shape primitives."""

from __future__ import annotations

import copy
import math
import uuid
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import KW_ONLY, dataclass, replace
from decimal import Decimal
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal, final, get_args
from xml.sax.saxutils import quoteattr

from pptx.chart.data import ChartData
from pptx.chart.plot import BarPlot
from pptx.chart.series import BarSeries
from pptx.dml.color import RGBColor
from pptx.enum.chart import (
    XL_AXIS_CROSSES,
    XL_CHART_TYPE,
    XL_LABEL_POSITION,
    XL_LEGEND_POSITION,
    XL_MARKER_STYLE,
    XL_TICK_LABEL_POSITION,
    XL_TICK_MARK,
)
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Centipoints, Inches, Length, Pt

if TYPE_CHECKING:
    from pptx.chart.chart import Chart
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import Slide
    from pptx.text.text import TextFrame

__all__ = [
    "MAX_CHART_SERIES",
    "BoundingBox",
    "CardStyle",
    "ChartStyle",
    "ColorKey",
    "DataLabelMode",
    "DecimalPlaces",
    "ParagraphSpec",
    "ShapeBuilder",
    "SlideMaster",
    "TableBorderSpec",
    "TableCell",
    "TableCellStyle",
    "observe_layout",
    "validate_chart_inputs",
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

    def align_left(self, max_width: Length) -> BoundingBox:
        """Return a left-aligned sub-box clamped to at most max_width."""
        w = Length(min(_emu(max_width, min_val=1), int(self.width)))
        return BoundingBox(self.left, self.top, w, self.height)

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
type DataLabelMode = Literal["all", "highlight_only", "endpoints", "none"]
type DecimalPlaces = Literal[0, 1, 2]

_MARGIN_RIGHT: Final[Length] = Inches(0.500)
_COVER_MARGIN_Y: Final[Length] = Inches(0.500)
_HEADER_BODY_GAP: Final[Length] = Inches(0.160)


@final
class SlideMaster:
    """Single Source of Truth (SSOT) for slide dimensions, spacing, colors, and typography."""

    SLIDE_WIDTH: Final[Length] = Length(12_192_000)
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
    TAKEAWAY_CONTENT_BOX: Final[BoundingBox] = CONTENT_BOX.split_vertical_bottom(
        TAKEAWAY_HEIGHT, TAKEAWAY_GAP
    )[0]
    TAKEAWAY_BOX: Final[BoundingBox] = CONTENT_BOX.split_vertical_bottom(
        TAKEAWAY_HEIGHT, TAKEAWAY_GAP
    )[1]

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
    CHART_SERIES_COLORS: Final[tuple[RGBColor, ...]] = (
        COLORS["primary"],
        COLORS["secondary"],
        RGBColor(106, 146, 188),
        RGBColor(134, 168, 204),
    )
    CHART_MUTED_SERIES_COLORS: Final[tuple[RGBColor, ...]] = (
        COLORS["text_muted"],
        RGBColor(136, 146, 158),
        RGBColor(168, 176, 186),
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
_SLIDE_NUM_NAMESPACE: Final[uuid.UUID] = uuid.UUID("b6f15528-f159-4107-2d45-c7b5e268a3e5")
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
        _require(
            self.font_pt in SlideMaster.ALLOWED_FONT_PTS,
            f"Forbidden font_pt={self.font_pt}; use SlideMaster.FONT_PT_*.",
        )
        if self.space_after_pt is not None:
            _require(
                not isinstance(self.space_after_pt, bool)
                and isinstance(self.space_after_pt, (int, float))
                and math.isfinite(self.space_after_pt)
                and self.space_after_pt >= 0.0,
                f"ParagraphSpec space_after_pt must be a finite number >= 0, got {self.space_after_pt!r}.",
            )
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


def _rgb(color: ColorKey | RGBColor) -> RGBColor:
    return color if isinstance(color, RGBColor) else SlideMaster.COLORS[color]


def _configure_font(
    font: Any, font_pt: float, color: ColorKey | RGBColor, *, bold: bool = False
) -> None:
    """Apply East Asian/Latin font script separation, size, color, and bold weight tokens."""
    latin = SlideMaster.FONT_FAMILY_SECONDARY
    font.name = latin
    r_pr = font._element
    r_pr.set("lang", _OOXML_LANG)
    r_pr.remove_all("a:ea", "a:cs")
    for tag, typeface in (("ea", SlideMaster.FONT_FAMILY_PRIMARY), ("cs", latin)):
        r_pr.insert_element_before(
            parse_xml(f'<a:{tag} {nsdecls("a")} typeface="{typeface}"/>'),
            *_R_PR_POST_FONT_TAGS,
        )
    font.size = Centipoints(round(font_pt * 100))
    font.color.rgb = _rgb(color)
    font.bold = bold


def _split_lead_in(text: str) -> tuple[str, str] | None:
    """Split text at the earliest '：' separator when both sides are non-empty."""
    head, sep, rest = text.partition("：")
    if not sep or not head.lstrip("• \t\u3000").strip() or not rest.strip():
        return None
    return head + sep, rest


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
    active = tuple(s for s in specs if s.has_content)
    if active and box is not None:
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, active)
    return active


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
    pad_x: Length | tuple[Length, Length] = SlideMaster.CARD_PADDING_X
    pad_y: Length = SlideMaster.CARD_PADDING_Y
    shape_type: MSO_SHAPE = MSO_SHAPE.RECTANGLE
    adjustment: float | None = None

    def __post_init__(self) -> None:
        _pad_pair(self.pad_x)
        _emu(self.pad_y, min_val=0)


def _set_line(line: Any, color: ColorKey | RGBColor, width_pt: float) -> None:
    line.color.rgb = _rgb(color)
    line.width = Pt(width_pt)


def _set_solid_fill(fill: Any, color: ColorKey | RGBColor) -> None:
    fill.solid()
    fill.fore_color.rgb = _rgb(color)


def _add_solid_shape(
    slide: Slide, shape_type: MSO_SHAPE, box: BoundingBox, bg_color: ColorKey
) -> Any:
    shape = slide.shapes.add_shape(shape_type, box.left, box.top, box.width, box.height)
    shape.shadow.inherit = False
    _set_solid_fill(shape.fill, bg_color)
    shape.line.fill.background()
    return shape


# ======================================================================
# Charts
# ======================================================================

_BORDER_WIDTH_HAIRLINE_PT: Final[float] = 0.5
_CHART_LINE_EMPHASIS_PT: Final[float] = 2.25
MAX_CHART_SERIES: Final[int] = min(
    len(SlideMaster.CHART_SERIES_COLORS), len(SlideMaster.CHART_MUTED_SERIES_COLORS) + 1
)
_DARK_CHART_COLORS: Final[frozenset[RGBColor]] = frozenset(
    SlideMaster.COLORS[k] for k in ("primary", "secondary", "accent", "text_muted")
)
_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_HBAR_CAT_WIDTH_RATIO: Final[float] = 0.25
_CHART_SER_WIDTH_RATIO: Final[float] = 0.80
_CHART_MARKER_SIZE_EMPHASIS: Final[int] = 7
_CHART_MARKER_SIZE_DEFAULT: Final[int] = 6
_CHART_MARKER_SIZE_MUTED: Final[int] = 5


@dataclass(frozen=True, slots=True)
class _ChartProfile:
    """Chart-type specific layout, axis, and highlight capabilities."""

    label_position: XL_LABEL_POSITION
    zero_baseline: bool = False
    horizontal_bar: bool = False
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
            supports_endpoints=True,
        ),
        XL_CHART_TYPE.COLUMN_STACKED_100: _ChartProfile(XL_LABEL_POSITION.CENTER),
    }
)
_CHART_BASELINE_COLOR: Final[RGBColor] = RGBColor(140, 150, 162)
_CHART_SINGLE_GAP_WIDTH: Final[int] = 140
_CHART_SPARSE_SINGLE_GAP_WIDTH: Final[int] = 250
_CHART_MULTI_GAP_WIDTH: Final[int] = 80
_CHART_SPARSE_STACKED_GAP_WIDTH: Final[int] = 200
_STACKED_GAP_BY_CATS: Final[Mapping[int, int]] = MappingProxyType(
    {2: _CHART_SPARSE_STACKED_GAP_WIDTH, 3: _CHART_SINGLE_GAP_WIDTH}
)
_CHART_SPARSE_MAX_CATS: Final[int] = 2
_CHART_CLUSTER_OVERLAP: Final[int] = -15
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
_CHART_PERCENT_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {0: '[>=0.05]0%;""', 1: '[>=0.05]0.0%;""'}
)
_DATA_LABEL_MODES: Final[frozenset[str]] = frozenset(get_args(DataLabelMode.__value__))
_STACKED_TOTAL_EPSILON: Final[float] = 1e-9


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
                _int(idx, min_val=0, name="Highlight index")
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


def _resolve_chart_series_colors(series_count: int, style: ChartStyle) -> tuple[RGBColor, ...]:
    """Resolve deterministic color palette tokens for chart series based on highlight mode."""
    if style.highlight_series_index is not None:
        muted = iter(SlideMaster.CHART_MUTED_SERIES_COLORS)
        return tuple(
            SlideMaster.COLORS["accent"] if idx == style.highlight_series_index else next(muted)
            for idx in range(series_count)
        )
    if style.highlight_category_index is not None:
        return (SlideMaster.COLORS["text_muted"],)
    return SlideMaster.CHART_SERIES_COLORS[:series_count]


def _resolve_chart_number_formats(
    chart_type: XL_CHART_TYPE,
    series: Sequence[tuple[str, Sequence[float]]],
    style: ChartStyle,
) -> tuple[str, str]:
    """Resolve deterministic (data_label_format, axis_format) strings for a chart."""
    if chart_type == XL_CHART_TYPE.COLUMN_STACKED_100:
        percent_decimals = 0 if style.decimal_places is None else style.decimal_places
        return _CHART_PERCENT_FORMATS[percent_decimals], _CHART_PERCENT_AXIS_FORMAT

    all_vals = [v for _, values in series for v in values]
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
        base_fmt = _CHART_GENERAL_FORMATS.get(max_dec, _CHART_AUTO_NUMBER_FORMAT)

    min_v, max_v = min(all_vals), max(all_vals)
    data_label_fmt = base_fmt

    if _CHART_PROFILES[chart_type].zero_baseline:
        eff_min, eff_max = min(min_v, 0.0), max(max_v, 0.0)
    else:
        eff_min, eff_max = min_v, max_v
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
    return data_label_fmt, axis_fmt


def _style_chart_axes(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    style: ChartStyle,
    *,
    min_val: float,
    max_val: float,
    axis_number_format: str,
) -> None:
    """Style category/value axes, pin zero baseline on bar charts, and hide 100% stacked axis."""
    profile = _CHART_PROFILES[chart_type]
    has_negative = min_val < 0.0
    has_positive = max_val > 0.0
    cat_axis, val_axis = chart.category_axis, chart.value_axis
    cat_axis.major_tick_mark = cat_axis.minor_tick_mark = XL_TICK_MARK.NONE
    _configure_font(cat_axis.tick_labels.font, SlideMaster.FONT_PT_CAPTION, "text_dark")
    _set_line(
        cat_axis.format.line,
        "text_muted" if has_negative else _CHART_BASELINE_COLOR,
        SlideMaster.BORDER_WIDTH_THIN_PT,
    )
    cat_axis.has_major_gridlines = profile.horizontal_bar and has_negative and has_positive
    if cat_axis.has_major_gridlines:
        _set_line(cat_axis.major_gridlines.format.line, "border", _BORDER_WIDTH_HAIRLINE_PT)
    if has_negative:
        cat_axis.tick_label_position = (
            XL_TICK_LABEL_POSITION.HIGH
            if profile.zero_baseline and max_val < 0.0
            else XL_TICK_LABEL_POSITION.LOW
        )
    if chart_type == XL_CHART_TYPE.COLUMN_STACKED_100:
        if style.data_label_mode != "none":
            val_axis.has_major_gridlines = False
            val_axis.visible = False
            return
        val_axis.minimum_scale = 0.0
        val_axis.maximum_scale = 1.0
        val_axis.major_unit = _CHART_PERCENT_MAJOR_UNIT
    val_axis.major_tick_mark = val_axis.minor_tick_mark = XL_TICK_MARK.NONE
    if profile.horizontal_bar:
        cat_axis.reverse_order = True
        # ValueAxis.crosses mutates <c:catAx>, so set <c:valAx>/<c:crosses> directly for bottom axis.
        val_ax_el: Any = val_axis._element
        val_ax_el._remove_crossesAt()
        val_ax_el.get_or_add_crosses().val = XL_AXIS_CROSSES.MAXIMUM
    if profile.zero_baseline:
        if has_positive and not has_negative:
            val_axis.minimum_scale = 0.0
        elif has_negative and not has_positive:
            val_axis.maximum_scale = 0.0
    _configure_font(val_axis.tick_labels.font, SlideMaster.FONT_PT_CAPTION, "text_muted")
    val_axis.tick_labels.number_format = axis_number_format
    if profile.zero_baseline and style.data_label_mode == "all":
        val_axis.has_major_gridlines = False
        val_axis.visible = False
        return
    val_axis.format.line.fill.background()
    val_axis.has_major_gridlines = True
    _set_line(val_axis.major_gridlines.format.line, "border", _BORDER_WIDTH_HAIRLINE_PT)


def _style_chart_series(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    style: ChartStyle,
    series_colors: tuple[RGBColor, ...],
) -> None:
    """Style chart legend, series fills, line weights/markers, and stacked boundaries."""
    profile = _CHART_PROFILES[chart_type]
    if isinstance(plot := chart.plots[0], BarPlot):
        is_sparse = len(plot.categories) <= _CHART_SPARSE_MAX_CATS
        if profile.zero_baseline:
            plot.gap_width = (
                (_CHART_SPARSE_SINGLE_GAP_WIDTH if is_sparse else _CHART_SINGLE_GAP_WIDTH)
                if len(chart.series) == 1
                else _CHART_MULTI_GAP_WIDTH
            )
            if len(chart.series) > 1:
                # plot.overlap = 0 removes <c:overlap>, making PowerPoint fall back to -27.
                plot_el: Any = plot._element
                plot_el.get_or_add_overlap().val = _CHART_CLUSTER_OVERLAP
        else:
            plot.gap_width = _STACKED_GAP_BY_CATS.get(len(plot.categories), _CHART_MULTI_GAP_WIDTH)
    chart.has_legend = len(chart.series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        # False emits <c:overlay val="0"/> (do not overlap plot area).
        chart.legend.include_in_layout = False
        _configure_font(chart.legend.font, SlideMaster.FONT_PT_CAPTION, "text_dark")

    for idx, (series, color) in enumerate(zip(chart.series, series_colors, strict=True)):
        if chart_type == XL_CHART_TYPE.LINE_MARKERS:
            line_w = (
                SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
                if style.highlight_series_index is None
                else (
                    _CHART_LINE_EMPHASIS_PT
                    if idx == style.highlight_series_index
                    else SlideMaster.BORDER_WIDTH_DEFAULT_PT
                )
            )
            series.marker.style = XL_MARKER_STYLE.CIRCLE
            series.marker.size = (
                _CHART_MARKER_SIZE_DEFAULT
                if style.highlight_series_index is None
                else (
                    _CHART_MARKER_SIZE_EMPHASIS
                    if idx == style.highlight_series_index
                    else _CHART_MARKER_SIZE_MUTED
                )
            )
            _set_line(series.format.line, color, line_w)
            _set_solid_fill(series.marker.format.fill, color)
            _set_line(series.marker.format.line, color, SlideMaster.BORDER_WIDTH_DEFAULT_PT)
            continue
        if isinstance(series, BarSeries):
            series.invert_if_negative = False
        _set_solid_fill(series.format.fill, color)
        if chart_type == XL_CHART_TYPE.COLUMN_STACKED_100:
            _set_line(series.format.line, "bg_white", _BORDER_WIDTH_HAIRLINE_PT)
        elif style.highlight_category_index is not None:
            pt = series.points[style.highlight_category_index]
            _set_solid_fill(pt.format.fill, "accent")
            d_pt: Any = series._element.get_or_add_dPt_for_point(style.highlight_category_index)
            d_pt.remove_all("c:invertIfNegative")
            d_pt.insert_element_before(
                parse_xml(f'<c:invertIfNegative {nsdecls("c")} val="0"/>'),
                "c:marker",
                "c:bubble3D",
                "c:explosion",
                "c:spPr",
                "c:pictureOptions",
                "c:extLst",
            )


def _apply_d_lbl_white_bg(el: Any) -> None:
    """Apply an opaque white knockout fill and zero border to a chart data-label container."""
    el.remove_all("c:spPr")
    el.insert_element_before(
        parse_xml(
            f"<c:spPr {nsdecls('c', 'a')}>"
            f'<a:solidFill><a:srgbClr val="{SlideMaster.COLORS["bg_white"]}"/></a:solidFill>'
            "<a:ln><a:noFill/></a:ln>"
            "</c:spPr>"
        ),
        "c:txPr",
        "c:dLblPos",
        "c:showLegendKey",
        "c:showVal",
        "c:showCatName",
        "c:showSerName",
        "c:showPercent",
        "c:showBubbleSize",
        "c:separator",
        "c:showLeaderLines",
        "c:leaderLines",
        "c:extLst",
    )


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
    d_lbl: Any = pt_dl._get_or_add_dLbl()
    d_lbl.remove_all("c:numFmt", "c:showVal")
    d_lbl.insert_element_before(
        parse_xml(
            f'<c:numFmt {nsdecls("c")} formatCode={quoteattr(number_format)} sourceLinked="0"/>'
        ),
        "c:spPr",
        "c:txPr",
        "c:dLblPos",
        "c:showLegendKey",
        "c:showVal",
        "c:showCatName",
        "c:showSerName",
        "c:showPercent",
        "c:showBubbleSize",
        "c:separator",
        "c:extLst",
    )
    if white_bg:
        _apply_d_lbl_white_bg(d_lbl)
    d_lbl.insert_element_before(
        parse_xml(f'<c:showVal {nsdecls("c")} val="1"/>'),
        "c:showCatName",
        "c:showSerName",
        "c:showPercent",
        "c:showBubbleSize",
        "c:separator",
        "c:extLst",
    )
    _configure_font(pt_dl.font, SlideMaster.FONT_PT_LABEL, fg_key, bold=bold)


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
    series_color: RGBColor,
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
    is_stacked = chart_type == XL_CHART_TYPE.COLUMN_STACKED_100
    is_line = chart_type == XL_CHART_TYPE.LINE_MARKERS
    label_pos = _CHART_PROFILES[chart_type].label_position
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
            series_colors[idx], is_stacked=is_stacked, is_hl=is_hl, has_highlight=has_highlight
        )
        dl = chart.series[idx].data_labels
        dl.show_value = True
        dl.position = label_pos
        dl.number_format = number_format
        _configure_font(dl.font, SlideMaster.FONT_PT_LABEL, fg_key, bold=is_hl)
        if is_line:
            _apply_d_lbl_white_bg(dl._element)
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
    chart_type: XL_CHART_TYPE,
    categories: Sequence[str],
    series_names: Sequence[str],
) -> None:
    """Notify active layout observers of approximate chart category and legend label bounding boxes.

    OpenXML auto-layout computes actual plot bounds at render time, so conservative width ratios
    approximate label bounds.
    """
    if not (observers := _LAYOUT_OBSERVERS.get()):
        return
    cat_ratio = (
        _CHART_HBAR_CAT_WIDTH_RATIO
        if _CHART_PROFILES[chart_type].horizontal_bar
        else _CHART_CAT_WIDTH_RATIO / len(categories)
    )
    cat_w = Length(_emu(round(chart_box.width * cat_ratio), min_val=1))
    label_groups: list[tuple[Sequence[str], Length]] = [(categories, cat_w)]
    if len(series_names) > 1:
        ser_w = Length(
            _emu(round((chart_box.width * _CHART_SER_WIDTH_RATIO) / len(series_names)), min_val=1)
        )
        label_groups.append((series_names, ser_w))
    for items, lbl_w in label_groups:
        lbl_box = BoundingBox(chart_box.left, chart_box.top, lbl_w, chart_box.height)
        for text in items:
            specs = (ParagraphSpec(text, SlideMaster.FONT_PT_CAPTION, is_heading=True),)
            for observer in observers:
                observer(lbl_box, specs)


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
    """Validate chart dimensions, finite values, and highlight indices fail-fast."""
    _require(
        chart_type in _CHART_PROFILES,
        f"Unsupported chart_type: {chart_type}.",
    )
    _require(bool(categories), "Chart categories cannot be empty.")
    _require(
        1 <= len(series) <= MAX_CHART_SERIES,
        f"Chart series count must be between 1 and {MAX_CHART_SERIES}, got {len(series)}.",
    )
    _require(
        all(len(values) == len(categories) for _, values in series),
        "All chart series values must match categories length.",
    )
    _require(
        all(math.isfinite(v) for _, values in series for v in values),
        "All chart series values must be finite numbers.",
    )
    if chart_type == XL_CHART_TYPE.COLUMN_STACKED_100:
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
            _CHART_PROFILES[chart_type].supports_category_highlight,
            f"highlight_category_index is only supported for clustered column/bar charts, got {chart_type}.",
        )
        _require(
            style.highlight_category_index < len(categories),
            f"highlight_category_index ({style.highlight_category_index}) out of bounds for {len(categories)} categories.",
        )
    if style.data_label_mode == "endpoints":
        _require(
            _CHART_PROFILES[chart_type].supports_endpoints,
            f"data_label_mode='endpoints' is only supported for line charts, got {chart_type}.",
        )
        _require(
            len(categories) >= _CHART_SPARSE_MAX_CATS,
            f"data_label_mode='endpoints' requires at least {_CHART_SPARSE_MAX_CATS} categories.",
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
        _int(self.col_span, min_val=1, name="TableCell col_span")


def _border_xml(tag: str, spec: TableBorderSpec | None) -> str:
    if spec is None:
        return f"<a:{tag} {nsdecls('a')}><a:noFill/></a:{tag}>"
    w_emu, rgb = int(Pt(spec.width_pt)), SlideMaster.COLORS[spec.color]
    return (
        f'<a:{tag} {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
        f'<a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill>'
        f'<a:prstDash val="solid"/></a:{tag}>'
    )


def _apply_table_cell_style(cell: Any, style: TableCellStyle) -> None:
    """Apply padding, vertical anchor, ECMA-376 borders, and fill to a table cell."""
    cell.margin_left, cell.margin_right = _pad_pair(style.pad_x)
    cell.margin_top = cell.margin_bottom = style.pad_y
    cell.vertical_anchor = style.vertical_anchor
    tc_pr = cell._tc.get_or_add_tcPr()
    del tc_pr[:]
    for tag, spec in (
        ("lnL", style.border_left),
        ("lnR", style.border_right),
        ("lnT", style.border_top),
        ("lnB", style.border_bottom),
    ):
        tc_pr.append(parse_xml(_border_xml(tag, spec)))
    fill_xml = (
        f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{SlideMaster.COLORS[style.bg_color]}"/></a:solidFill>'
        if style.bg_color is not None
        else f"<a:noFill {nsdecls('a')}/>"
    )
    tc_pr.append(parse_xml(fill_xml))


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
        _int(first_num, min_val=0, name="first_num")
        prs._element.set("firstSlideNum", str(first_num))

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
        _configure_font(p.font, SlideMaster.FONT_PT_CAPTION, "text_muted")
        fld_rpr = copy.deepcopy(p.font._element)
        fld_rpr.tag = qn("a:rPr")
        fld_id = (
            f"{{{str(uuid.uuid5(_SLIDE_NUM_NAMESPACE, f'slidenum:{slide.slide_id}')).upper()}}}"
        )
        fld = parse_xml(
            f'<a:fld {nsdecls("a")} id="{fld_id}" type="slidenum"><a:t>‹#›</a:t></a:fld>'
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
        if not (active := _resolve_active_specs(box, spec_seq)):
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
        active = _resolve_active_specs(inner, specs)
        shape = _add_solid_shape(slide, style.shape_type, box, style.bg_color)
        if style.adjustment is not None:
            shape.adjustments[0] = style.adjustment
        if active:
            tf = _init_text_frame(shape.text_frame, pad_x=style.pad_x, pad_y=style.pad_y)
            _write_paragraphs(tf, active)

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
        profile = _CHART_PROFILES[chart_type]
        is_stacked = chart_type == XL_CHART_TYPE.COLUMN_STACKED_100
        all_vals = [v for _, values in series for v in values]
        min_val, max_val = min(all_vals), max(all_vals)
        chart_box = box
        if style.subtitle:
            sub_gap = (
                Length(0) if (not style.unit and len(series) > 1) else SlideMaster.UNIT_HEADER_GAP
            )
            sub_row, chart_box = chart_box.split_vertical_top(
                SlideMaster.UNIT_HEADER_HEIGHT, sub_gap
            )
            cls.add_textbox(
                slide,
                sub_row,
                ParagraphSpec(
                    style.subtitle,
                    SlideMaster.FONT_PT_BODY,
                    "primary",
                    bold=True,
                    alignment=PP_ALIGN.LEFT,
                    is_heading=True,
                ),
            )
        if style.unit:
            unit_gap = Length(0) if len(series) > 1 else SlideMaster.UNIT_HEADER_GAP
            unit_row, chart_box = chart_box.split_vertical_top(
                SlideMaster.UNIT_HEADER_HEIGHT, unit_gap
            )
            cls.add_textbox(
                slide,
                unit_row,
                ParagraphSpec(
                    f"(単位: {style.unit})",
                    SlideMaster.FONT_PT_CAPTION,
                    "text_muted",
                    alignment=PP_ALIGN.RIGHT if profile.horizontal_bar else PP_ALIGN.LEFT,
                    max_lines=1,
                ),
            )
        number_format, axis_number_format = _resolve_chart_number_formats(chart_type, series, style)
        plot_series = _normalize_stacked_100_series(series) if is_stacked else series
        chart_data = ChartData(number_format=number_format)
        chart_data.categories = list(categories)
        for name, values in plot_series:
            chart_data.add_series(name, list(values))
        frame: Any = slide.shapes.add_chart(
            chart_type, chart_box.left, chart_box.top, chart_box.width, chart_box.height, chart_data
        )
        chart = frame.chart
        chart.has_title = False
        _configure_font(chart.font, SlideMaster.FONT_PT_CAPTION, "text_dark")
        _style_chart_axes(
            chart,
            chart_type,
            style,
            min_val=min_val,
            max_val=max_val,
            axis_number_format=axis_number_format,
        )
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

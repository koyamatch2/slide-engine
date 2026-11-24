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
from dataclasses import KW_ONLY, dataclass, replace
from decimal import Decimal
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
from pptx.enum.dml import MSO_LINE_DASH_STYLE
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
    "FontFamily",
    "LayoutObserver",
    "ParagraphSpec",
    "ShapeBuilder",
    "SlideMaster",
    "TableBorderSpec",
    "TableCell",
    "TableCellStyle",
    "build_bullet_specs",
    "clamp_length",
    "decimal_places",
    "natural_sort_key",
    "observe_layout",
    "resolve_chart_series_colors",
]

_MIN_INSET_W: Final[Length] = Inches(0.400)
_MIN_INSET_H: Final[Length] = Inches(0.300)
_CHEVRON_ADJUSTMENT: Final[float] = 0.22
_CHEVRON_PAD_Y: Final[Length] = Inches(0.080)
_PENTAGON_PAD_LEFT: Final[Length] = Inches(0.120)
_CHEVRON_PAD_SIDE: Final[Length] = Inches(0.280)
_EDGE_PAIR: Final[int] = 2
_UNIT_HEADER_HEIGHT: Final[Length] = Inches(0.240)
_UNIT_HEADER_GAP: Final[Length] = Inches(0.040)
_CHART_SERIES_COLORS: Final[tuple[ColorKey, ...]] = (
    "primary",
    "secondary",
    "secondary_light",
    "secondary_pale",
)
_CHART_MUTED_SERIES_COLORS: Final[tuple[ColorKey, ...]] = (
    "chart_muted_1",
    "chart_muted_2",
    "chart_muted_3",
)
_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_HBAR_CAT_WIDTH_RATIO: Final[float] = 0.25
_CHART_SER_WIDTH_RATIO: Final[float] = 0.80
_OOXML_FONT_PT_SCALE: Final[int] = 100
_OOXML_BULLET_SIZE_PCT: Final[str] = "100000"
_OOXML_LANG: Final[str] = "ja-JP"
_SLIDE_NUM_FIELD_ID: Final[str] = "{B6F15528-F159-4107-2D45-C7B5E268A3E5}"
_P_PR_POST_BULLET_TAGS: Final[frozenset[str]] = frozenset(
    {qn("a:tabLst"), qn("a:defRPr"), qn("a:extLst")}
)
_R_PR_POST_FONT_TAGS: Final[frozenset[str]] = frozenset(
    {qn("a:sym"), qn("a:hlinkClick"), qn("a:hlinkMouseOver"), qn("a:rtl"), qn("a:extLst")}
)
_D_LBL_POST_SP_PR_TAGS: Final[frozenset[str]] = frozenset(
    {
        qn("c:txPr"),
        qn("c:dLblPos"),
        qn("c:showLegendKey"),
        qn("c:showVal"),
        qn("c:showCatName"),
        qn("c:showSerName"),
        qn("c:showPercent"),
        qn("c:showBubbleSize"),
        qn("c:separator"),
        qn("c:showLeaderLines"),
        qn("c:leaderLines"),
        qn("c:extLst"),
    }
)
_EMU_TOL: Final[int] = 1
_TC_PR_POST_BORDER_TAGS: Final[frozenset[str]] = frozenset(
    {
        qn("a:lnTlToBr"),
        qn("a:lnBlToTr"),
        qn("a:cell3D"),
        qn("a:noFill"),
        qn("a:solidFill"),
        qn("a:gradFill"),
        qn("a:blipFill"),
        qn("a:pattFill"),
        qn("a:grpFill"),
        qn("a:headers"),
        qn("a:extLst"),
    }
)
_TC_PR_POST_FILL_TAGS: Final[frozenset[str]] = frozenset({qn("a:headers"), qn("a:extLst")})
_TC_PR_BORDER_AND_FILL_TAGS: Final[tuple[str, ...]] = (
    "a:lnL",
    "a:lnR",
    "a:lnT",
    "a:lnB",
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
)
_SRGB_MAX: Final[float] = 255.0
_SRGB_LINEAR_THRESHOLD: Final[float] = 0.03928
_SRGB_LINEAR_DIVISOR: Final[float] = 12.92
_SRGB_GAMMA_OFFSET: Final[float] = 0.055
_SRGB_GAMMA_DIVISOR: Final[float] = 1.055
_SRGB_GAMMA_EXP: Final[float] = 2.4
_LUMINANCE_WEIGHTS: Final[tuple[float, float, float]] = (0.2126, 0.7152, 0.0722)
_CONTRAST_OFFSET: Final[float] = 0.05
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
_CHART_SPARSE_COLUMN_GAP_WIDTH: Final[int] = 140
_CHART_SPARSE_COLUMN_MAX_CATS: Final[int] = 4
_CHART_AXIS_INT_THRESHOLD: Final[float] = 10.0
_CHART_NUMBER_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {0: "#,##0", 1: "#,##0.0", 2: "#,##0.00"}
)
_CHART_PERCENT_FORMATS: Final[Mapping[int, str]] = MappingProxyType({0: "0%", 1: "0.0%"})
_CHART_STACKED_PERCENT_FORMATS: Final[Mapping[int, str]] = MappingProxyType(
    {0: '0%;-0%;""', 1: '0.0%;-0.0%;""'}
)
_DIGITS_RE: Final[re.Pattern[str]] = re.compile(r"(\d+)")


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _pt(size: float) -> Length:
    """Convert a point size to EMU Length."""
    return Length(Pt(size))


def _emu(value: int | float | Length, *, min_val: int | None = None) -> int:
    """Convert an EMU/numeric value to int while rejecting underflows."""
    ival = int(value)
    if min_val is not None and ival < min_val:
        raise ValueError(f"Expected EMU length >= {min_val}, got {value!r}.")
    return ival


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
            _emu(val, min_val=lo)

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

    def split_horizontal(
        self, left_weight: int = 1, right_weight: int = 1
    ) -> tuple[BoundingBox, BoundingBox]:
        """Split horizontally into left/right panes by integer weights separated by SPLIT_GAP."""
        _require(
            left_weight > 0 and right_weight > 0,
            "split_horizontal weights must be positive integers.",
        )
        avail = int(self.width) - int(SlideMaster.SPLIT_GAP)
        left_w = Length((avail * left_weight) // (left_weight + right_weight))
        return self.split_horizontal_left(left_w, SlideMaster.SPLIT_GAP)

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
        _require(
            avail_w >= num_cols,
            "split_horizontal_weights available width is too small for columns.",
        )
        w_sum = sum(weights)
        col_ws = [(avail_w * w) // w_sum for w in weights]
        col_ws[-1] += avail_w - sum(col_ws)
        _require(
            all(cw >= 1 for cw in col_ws),
            "split_horizontal_weights column widths must be positive.",
        )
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
        _require(cw >= 1 and ch >= 1, "sub_grid cell dimensions must be positive.")
        return [
            BoundingBox(Length(self.left + c * (cw + gx)), Length(self.top + r * (ch + gy)), cw, ch)
            for r in range(rows)
            for c in range(cols)
        ]

    def center_vertical(self, max_height: Length) -> BoundingBox:
        """Return a vertically centered sub-box clamped to at most max_height."""
        h = clamp_length(_emu(max_height, min_val=1), max_val=self.height)
        return BoundingBox(self.left, Length(int(self.top + (self.height - h) / 2)), self.width, h)

    def adaptive_grid(
        self,
        num_items: int,
        min_col_width: Length,
        gap_x: Length,
    ) -> list[BoundingBox]:
        """Compute adaptive sub-grid bounding boxes adapting columns and rows to available width."""
        _require(num_items > 0, "adaptive_grid num_items must be positive.")
        min_w = _emu(min_col_width, min_val=1)
        gx = _emu(gap_x, min_val=0)
        max_cols = max(1, min(num_items, int(self.width / min_w)))
        rows = math.ceil(num_items / max_cols)
        cols = math.ceil(num_items / rows)
        eff_gx = clamp_length(gx, max_val=self.width * SlideMaster.MAX_GAP_X_RATIO)
        eff_gy = clamp_length(gx, max_val=self.height * SlideMaster.MAX_GAP_Y_RATIO)
        return self.sub_grid(rows, cols, eff_gx, eff_gy)[:num_items]


type ColorKey = Literal[
    "primary",
    "secondary",
    "secondary_light",
    "secondary_pale",
    "accent",
    "accent_dark",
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
    "chart_muted_1",
    "chart_muted_2",
    "chart_muted_3",
]
type FontFamily = Literal["BIZ UDPGothic", "Arial"]
type DataLabelMode = Literal["all", "highlight_only", "none"]


@final
class SlideMaster:
    """Single Source of Truth (SSOT) for slide dimensions, spacing, colors, and typography."""

    SLIDE_WIDTH: Final[Length] = Inches(13.333)
    SLIDE_HEIGHT: Final[Length] = Inches(7.500)
    MARGIN_LEFT: Final[Length] = Inches(0.500)
    MARGIN_RIGHT: Final[Length] = Inches(0.500)
    MARGIN_TOP: Final[Length] = Inches(0.320)
    MARGIN_BOTTOM: Final[Length] = Inches(0.340)
    COVER_MARGIN_Y: Final[Length] = Inches(0.500)
    HEADER_HEIGHT: Final[Length] = Inches(1.240)
    HEADER_BODY_GAP: Final[Length] = Inches(0.160)
    TAKEAWAY_HEIGHT: Final[Length] = Inches(0.620)
    TAKEAWAY_GAP: Final[Length] = Inches(0.140)
    FOOTNOTE_GAP: Final[Length] = Inches(0.120)
    FOOTNOTE_HEIGHT: Final[Length] = Inches(0.220)
    PAGE_NUMBER_WIDTH: Final[Length] = Inches(0.600)
    PAGE_NUMBER_GAP: Final[Length] = Inches(0.120)

    CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        MARGIN_LEFT,
        Length(MARGIN_TOP + HEADER_HEIGHT + HEADER_BODY_GAP),
        Length(SLIDE_WIDTH - MARGIN_LEFT - MARGIN_RIGHT),
        Length(
            SLIDE_HEIGHT
            - MARGIN_BOTTOM
            - FOOTNOTE_HEIGHT
            - FOOTNOTE_GAP
            - MARGIN_TOP
            - HEADER_HEIGHT
            - HEADER_BODY_GAP
        ),
    )
    FOOTNOTE_BOX: Final[BoundingBox] = BoundingBox(
        MARGIN_LEFT,
        Length(CONTENT_BOX.bottom + FOOTNOTE_GAP),
        Length(CONTENT_BOX.width - PAGE_NUMBER_WIDTH - PAGE_NUMBER_GAP),
        FOOTNOTE_HEIGHT,
    )
    PAGE_NUMBER_BOX: Final[BoundingBox] = BoundingBox(
        Length(FOOTNOTE_BOX.right + PAGE_NUMBER_GAP),
        FOOTNOTE_BOX.top,
        PAGE_NUMBER_WIDTH,
        FOOTNOTE_HEIGHT,
    )
    FULL_CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        MARGIN_LEFT,
        COVER_MARGIN_Y,
        CONTENT_BOX.width,
        Length(SLIDE_HEIGHT - COVER_MARGIN_Y * 2),
    )

    GRID_GAP: Final[Length] = Inches(0.200)
    CARD_PADDING_X: Final[Length] = Inches(0.180)
    CARD_PADDING_Y: Final[Length] = Inches(0.120)
    SPLIT_GAP: Final[Length] = Inches(0.400)
    RULE_THICKNESS: Final[Length] = Inches(0.015)
    ACCENT_BAR_WIDTH: Final[Length] = Inches(0.070)
    HEADER_BAND_HEIGHT: Final[Length] = Inches(0.400)
    HEADER_BAND_PAD_Y: Final[Length] = Inches(0.050)
    TABLE_HEADER_MAX_HEIGHT: Final[Length] = Inches(0.720)
    TABLE_ROW_MAX_HEIGHT: Final[Length] = Inches(0.820)
    MAX_GAP_X_RATIO: Final[float] = 0.03
    MAX_GAP_Y_RATIO: Final[float] = 0.04

    SPACE_AFTER_COMPACT_PT: Final[float] = 2.0
    SPACE_AFTER_BODY_PT: Final[float] = 6.0
    SPACE_AFTER_TITLE_PT: Final[float] = 4.0
    SPACE_AFTER_COVER_PT: Final[float] = 14.0
    BORDER_WIDTH_HAIRLINE_PT: Final[float] = 0.5
    BORDER_WIDTH_THIN_PT: Final[float] = 0.75
    BORDER_WIDTH_DEFAULT_PT: Final[float] = 1.0
    BORDER_WIDTH_HIGHLIGHT_PT: Final[float] = 1.5
    BORDER_WIDTH_LINE_EMPHASIS_PT: Final[float] = 2.25

    COLORS: Final[Mapping[ColorKey, RGBColor]] = MappingProxyType(
        {
            "primary": RGBColor(16, 44, 87),
            "secondary": RGBColor(45, 92, 143),
            "secondary_light": RGBColor(106, 146, 188),
            "secondary_pale": RGBColor(162, 190, 220),
            "accent": RGBColor(186, 70, 24),
            "accent_dark": RGBColor(178, 66, 22),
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
            "chart_muted_1": RGBColor(100, 110, 122),
            "chart_muted_2": RGBColor(144, 154, 166),
            "chart_muted_3": RGBColor(186, 194, 204),
        }
    )

    FONT_FAMILY_PRIMARY: Final[FontFamily] = "BIZ UDPGothic"
    FONT_FAMILY_SECONDARY: Final[FontFamily] = "Arial"
    FONT_WIDTH_RATIO_SECONDARY: Final[float] = 0.60

    FONT_PT_COVER_TITLE: Final[float] = 36.0
    FONT_PT_COVER_SUB: Final[float] = 22.0
    FONT_PT_SLIDE_TITLE: Final[float] = 24.0
    FONT_PT_LEAD: Final[float] = 16.0
    FONT_PT_CARD_TITLE: Final[float] = 14.0
    FONT_PT_BODY: Final[float] = 12.0
    FONT_PT_LABEL: Final[float] = 11.0
    FONT_PT_TABLE_HEADER: Final[float] = 12.0
    FONT_PT_TABLE_CELL: Final[float] = 11.0
    FONT_PT_CAPTION: Final[float] = 10.0
    FONT_PT_FOOTER: Final[float] = 10.0
    FONT_PT_KPI_VALUE: Final[float] = 36.0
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
            FONT_PT_TABLE_HEADER,
            FONT_PT_TABLE_CELL,
            FONT_PT_CAPTION,
            FONT_PT_FOOTER,
            FONT_PT_KPI_VALUE,
            FONT_PT_KPI_SPLIT,
        }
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
    font_family: FontFamily = SlideMaster.FONT_FAMILY_PRIMARY
    space_after_pt: float | None = None
    max_lines: int | None = None
    is_heading: bool = False
    hanging_indent_pt: float | None = None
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


def build_bullet_specs(
    points: Sequence[str],
    *,
    space_after_pt: float | None = SlideMaster.SPACE_AFTER_BODY_PT,
) -> list[ParagraphSpec]:
    """Build bulleted paragraph specs with hanging indent and lead-in emphasis."""
    last_idx = len(points) - 1
    return [
        ParagraphSpec(
            pt,
            SlideMaster.FONT_PT_BODY,
            "text_dark",
            bold_lead_in=True,
            space_after_pt=None if idx == last_idx else space_after_pt,
            hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
            is_bullet=True,
        )
        for idx, pt in enumerate(points)
    ]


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


@dataclass(frozen=True, slots=True)
class CardStyle:
    """Visual styling tokens for rectangular cards and optional header bands."""

    bg_color: ColorKey | None = "bg_white"
    border_color: ColorKey | None = "border"
    border_width_pt: float = SlideMaster.BORDER_WIDTH_THIN_PT
    border_dashed: bool = False
    vertical_anchor: MSO_ANCHOR | None = None
    header_bg: ColorKey = "primary"
    header_height: Length = SlideMaster.HEADER_BAND_HEIGHT
    header_border_color: ColorKey | None = None
    bottom_rule_color: ColorKey | None = None
    pad_x: Length = SlideMaster.CARD_PADDING_X
    pad_y: Length = SlideMaster.CARD_PADDING_Y

    def __post_init__(self) -> None:
        if self.bg_color is None and self.border_color is not None:
            raise ValueError("CardStyle with bg_color=None cannot set border_color.")
        if self.border_dashed and self.border_color is None:
            raise ValueError("CardStyle with border_dashed=True requires border_color.")


_DEFAULT_CARD_STYLE: Final[CardStyle] = CardStyle()


@dataclass(frozen=True, slots=True)
class ChartStyle:
    """Visual styling tokens for native OpenXML charts."""

    series_colors: Sequence[ColorKey]
    data_label_mode: DataLabelMode = "all"
    highlight_series_index: int | None = None
    highlight_category_index: int | None = None
    percent_decimals: Literal[0, 1] | None = None
    unit: str | None = None

    def __post_init__(self) -> None:
        _require(bool(self.series_colors), "ChartStyle.series_colors cannot be empty.")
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
        if self.percent_decimals is not None:
            _require(
                self.percent_decimals in _CHART_PERCENT_FORMATS,
                f"percent_decimals must be 0 or 1, got {self.percent_decimals!r}.",
            )
        if self.data_label_mode == "highlight_only":
            _require(
                self.highlight_series_index is not None
                or self.highlight_category_index is not None,
                "data_label_mode='highlight_only' requires highlight_series_index or highlight_category_index.",
            )


@dataclass(frozen=True, slots=True)
class TableBorderSpec:
    """Visual styling token for an individual OpenXML table cell border."""

    color: ColorKey
    width_pt: float = SlideMaster.BORDER_WIDTH_THIN_PT

    def __post_init__(self) -> None:
        _require(
            math.isfinite(self.width_pt) and self.width_pt > 0.0,
            f"TableBorderSpec.width_pt must be finite and > 0, got {self.width_pt!r}.",
        )


@dataclass(frozen=True, slots=True)
class TableCellStyle:
    """Visual styling tokens for an individual native PowerPoint table cell."""

    bg_color: ColorKey | None = None
    border_top: TableBorderSpec | None = None
    border_bottom: TableBorderSpec | None = None
    border_left: TableBorderSpec | None = None
    border_right: TableBorderSpec | None = None
    pad_x: Length = SlideMaster.CARD_PADDING_X
    pad_y: Length = SlideMaster.CARD_PADDING_Y
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.MIDDLE

    def __post_init__(self) -> None:
        _emu(self.pad_x, min_val=0)
        _emu(self.pad_y, min_val=0)


_DEFAULT_TABLE_CELL_STYLE: Final[TableCellStyle] = TableCellStyle()


@dataclass(frozen=True, slots=True)
class TableCell:
    """Immutable content and style definition for a single native table cell."""

    specs: Sequence[ParagraphSpec] = ()
    style: TableCellStyle = _DEFAULT_TABLE_CELL_STYLE


# ======================================================================
# Shapes
# ======================================================================


def _set_line(line: Any, color: RGBColor, width_pt: float) -> None:
    line.color.rgb = color
    line.width = _pt(width_pt)


def _apply_border_dash(shape: Any, border_color: ColorKey | None, *, dashed: bool) -> None:
    if border_color is not None and dashed:
        shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH


def _add_solid_shape(
    slide: Slide,
    shape_type: MSO_SHAPE,
    box: BoundingBox,
    bg_color: ColorKey,
    border_color: ColorKey | None = None,
    border_width_pt: float = SlideMaster.BORDER_WIDTH_THIN_PT,
) -> Any:
    shape = slide.shapes.add_shape(shape_type, box.left, box.top, box.width, box.height)
    shape.shadow.inherit = False
    shape.fill.solid()
    shape.fill.fore_color.rgb = SlideMaster.COLORS[bg_color]
    shape.line.fill.background()
    if border_color is not None:
        _set_line(shape.line, SlideMaster.COLORS[border_color], border_width_pt)
    return shape


# ======================================================================
# Text & Typography
# ======================================================================


def _insert_xml_before(parent: Any, post_tags: frozenset[str], *xmls: str) -> None:
    """Insert parsed OpenXML elements before the first child matching post_tags."""
    pos = next(
        (idx for idx, child in enumerate(parent) if child.tag in post_tags),
        len(parent),
    )
    for offset, xml in enumerate(xmls):
        parent.insert(pos + offset, parse_xml(xml))


def _apply_font_scripts(font: Any, family: FontFamily) -> None:
    """Apply East Asian and Latin/CS font scripts in strict ECMA-376 child order."""
    latin = SlideMaster.FONT_FAMILY_SECONDARY
    font.name = latin
    r_pr = font._element
    r_pr.set("lang", _OOXML_LANG)
    r_pr.remove_all("a:ea", "a:cs")
    _insert_xml_before(
        r_pr,
        _R_PR_POST_FONT_TAGS,
        f'<a:ea {nsdecls("a")} typeface="{family}"/>',
        f'<a:cs {nsdecls("a")} typeface="{latin}"/>',
    )


def _split_lead_in(text: str) -> tuple[str, str] | None:
    """Split text at the earliest '：' or ': ' separator when both sides are non-empty."""
    candidates = [(idx, sep) for sep in ("：", ": ") if (idx := text.find(sep)) >= 0]
    if not candidates:
        return None
    idx, sep = min(candidates, key=lambda item: item[0])
    split_at = idx + len(sep)
    lead, rest = text[:split_at], text[split_at:]
    if not text[:idx].lstrip("• \t\u3000").strip() or not rest.strip():
        return None
    return lead, rest


def _apply_font_style(font: Any, spec: ParagraphSpec, *, bold: bool) -> None:
    """Apply font script separation, size, color, and weight tokens to a Font proxy."""
    _apply_font_scripts(font, spec.font_family)
    font.size = _pt(spec.font_pt)
    font.color.rgb = SlideMaster.COLORS[spec.color_key]
    font.bold = bold


def _apply_native_bullet(p: Any, spec: ParagraphSpec) -> None:
    """Insert OpenXML bullet properties before post-bullet paragraph property elements."""
    p_pr = p._p.get_or_add_pPr()
    color = SlideMaster.COLORS[spec.color_key]
    _insert_xml_before(
        p_pr,
        _P_PR_POST_BULLET_TAGS,
        f'<a:buClr {nsdecls("a")}><a:srgbClr val="{color}"/></a:buClr>',
        f'<a:buSzPct {nsdecls("a")} val="{_OOXML_BULLET_SIZE_PCT}"/>',
        f'<a:buFont {nsdecls("a")} typeface="{SlideMaster.FONT_FAMILY_SECONDARY}"/>',
        f'<a:buChar {nsdecls("a")} char="•"/>',
    )


# ======================================================================
# Charts
# ======================================================================


def _set_chart_font(
    font: Any,
    color_key: ColorKey | None = None,
    *,
    font_pt: float = SlideMaster.FONT_PT_CAPTION,
    bold: bool = False,
) -> None:
    _apply_font_scripts(font, SlideMaster.FONT_FAMILY_PRIMARY)
    font.size = _pt(font_pt)
    font.bold = bold
    if color_key is not None:
        font.color.rgb = SlideMaster.COLORS[color_key]


def _relative_luminance(rgb: RGBColor) -> float:
    """Compute WCAG relative luminance for an RGBColor."""
    channels = (int(c) / _SRGB_MAX for c in rgb)
    linear = (
        c / _SRGB_LINEAR_DIVISOR
        if c <= _SRGB_LINEAR_THRESHOLD
        else ((c + _SRGB_GAMMA_OFFSET) / _SRGB_GAMMA_DIVISOR) ** _SRGB_GAMMA_EXP
        for c in channels
    )
    return float(sum(w * v for w, v in zip(_LUMINANCE_WEIGHTS, linear, strict=True)))


def _contrast_label_color(bg_key: ColorKey) -> ColorKey:
    """Select text_light or text_dark maximizing WCAG contrast against bg_key."""
    bg_lum = _relative_luminance(SlideMaster.COLORS[bg_key])
    light_lum = _relative_luminance(SlideMaster.COLORS["text_light"])
    dark_lum = _relative_luminance(SlideMaster.COLORS["text_dark"])
    light_ratio = (max(bg_lum, light_lum) + _CONTRAST_OFFSET) / (
        min(bg_lum, light_lum) + _CONTRAST_OFFSET
    )
    dark_ratio = (max(bg_lum, dark_lum) + _CONTRAST_OFFSET) / (
        min(bg_lum, dark_lum) + _CONTRAST_OFFSET
    )
    return "text_light" if light_ratio >= dark_ratio else "text_dark"


def decimal_places(value: float, *, zero_tol: float = 0.0) -> int:
    """Return the number of significant fractional decimal digits of a finite float."""
    _require(math.isfinite(value), f"decimal_places requires a finite float, got {value!r}.")
    _require(
        math.isfinite(zero_tol) and zero_tol >= 0.0,
        f"zero_tol must be finite and >= 0, got {zero_tol!r}.",
    )
    clean = 0.0 if zero_tol > 0.0 and abs(value) <= zero_tol else float(value)
    exp = Decimal(str(clean)).normalize().as_tuple().exponent
    return max(0, -exp) if isinstance(exp, int) else 0


def resolve_chart_series_colors(
    series_count: int,
    *,
    highlight_series_index: int | None = None,
    highlight_category_index: int | None = None,
) -> tuple[ColorKey, ...]:
    """Resolve deterministic color palette tokens for chart series based on highlight mode."""
    _require(series_count >= 1, f"series_count must be >= 1, got {series_count}.")
    _require(
        highlight_series_index is None or highlight_category_index is None,
        "Cannot specify both highlight_series_index and highlight_category_index.",
    )
    if highlight_series_index is not None:
        _require(
            0 <= highlight_series_index < series_count,
            f"highlight_series_index ({highlight_series_index}) out of bounds for {series_count} series.",
        )
        _require(
            series_count - 1 <= len(_CHART_MUTED_SERIES_COLORS),
            f"At most {len(_CHART_MUTED_SERIES_COLORS) + 1} series supported when highlighting a series, got {series_count}.",
        )
        muted_iter = iter(_CHART_MUTED_SERIES_COLORS)
        return tuple(
            "accent" if idx == highlight_series_index else next(muted_iter)
            for idx in range(series_count)
        )
    if highlight_category_index is not None:
        _require(
            series_count == 1,
            f"highlight_category_index requires single-series chart, got {series_count} series.",
        )
        _require(
            highlight_category_index >= 0,
            f"highlight_category_index must be >= 0, got {highlight_category_index}.",
        )
        return ("chart_muted_1",)
    return _CHART_SERIES_COLORS


def _resolve_chart_number_format(
    series: Sequence[tuple[str, Sequence[float]]],
    percent_decimals: Literal[0, 1] | None = None,
    *,
    suppress_zero_percent: bool = False,
) -> str | None:
    """Return deterministic number format by percent decimals or max decimal places (0-2)."""
    if percent_decimals is not None:
        formats = (
            _CHART_STACKED_PERCENT_FORMATS if suppress_zero_percent else _CHART_PERCENT_FORMATS
        )
        return formats[percent_decimals]
    max_decimals = max(decimal_places(v) for _, values in series for v in values)
    return _CHART_NUMBER_FORMATS.get(max_decimals)


def _resolve_axis_number_format(
    series: Sequence[tuple[str, Sequence[float]]],
    percent_decimals: Literal[0, 1] | None,
    data_number_format: str | None,
) -> str | None:
    """Resolve value-axis number format, preferring integer ticks unless range is tiny."""
    if percent_decimals is not None:
        return data_number_format
    vals = [v for _, values in series for v in values]
    span = max(vals) - min(vals)
    max_abs = max(abs(v) for v in vals)
    effective_range = span if span > 0 else max_abs
    if effective_range >= _CHART_AXIS_INT_THRESHOLD:
        return _CHART_NUMBER_FORMATS[0]
    return data_number_format


def _apply_number_format(target: Any, number_format: str | None) -> None:
    """Apply explicit unlinked OpenXML number format to axis tick labels or data labels."""
    if number_format is not None:
        target.number_format_is_linked = False
        target.number_format = number_format


def _hides_value_axis(chart_type: XL_CHART_TYPE, style: ChartStyle, *, has_negative: bool) -> bool:
    """Return True when the value axis and major gridlines are hidden."""
    return chart_type in _STACKED_CHART_TYPES or (
        style.data_label_mode == "all"
        and chart_type != XL_CHART_TYPE.LINE_MARKERS
        and not has_negative
    )


def _style_chart_axes(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    style: ChartStyle,
    *,
    has_negative: bool,
    axis_number_format: str | None,
) -> None:
    """Style category/value axes and conditionally hide value axis noise."""
    cat_axis = chart.category_axis
    cat_axis.major_tick_mark = XL_TICK_MARK.NONE
    cat_axis.minor_tick_mark = XL_TICK_MARK.NONE
    _set_chart_font(cat_axis.tick_labels.font, "text_muted")
    cat_line_color: ColorKey = "text_muted" if has_negative else "border"
    _set_line(
        cat_axis.format.line, SlideMaster.COLORS[cat_line_color], SlideMaster.BORDER_WIDTH_THIN_PT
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

    if _hides_value_axis(chart_type, style, has_negative=has_negative):
        val_axis.has_major_gridlines = False
        val_axis.visible = False
        return
    _set_chart_font(val_axis.tick_labels.font, "text_muted")
    _apply_number_format(val_axis.tick_labels, axis_number_format)
    _set_line(val_axis.format.line, SlideMaster.COLORS["border"], SlideMaster.BORDER_WIDTH_THIN_PT)
    val_axis.has_major_gridlines = True
    _set_line(
        val_axis.major_gridlines.format.line,
        SlideMaster.COLORS["border"],
        SlideMaster.BORDER_WIDTH_HAIRLINE_PT,
    )


def _apply_category_highlight(series: Any, highlight_idx: int) -> None:
    """Color each category point so only highlight_idx uses accent and others are muted."""
    for pt_idx, point in enumerate(series.points):
        pt_color = SlideMaster.COLORS["accent" if pt_idx == highlight_idx else "chart_muted_1"]
        point.format.fill.solid()
        point.format.fill.fore_color.rgb = pt_color


def _style_chart_series(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    style: ChartStyle,
    *,
    category_count: int,
) -> None:
    """Style chart legend, series fills, line weights/markers, and stacked boundaries."""
    if chart_type in _BAR_CHART_TYPES and isinstance(plot := chart.plots[0], BarPlot):
        is_sparse_col = (
            chart_type == XL_CHART_TYPE.COLUMN_CLUSTERED
            and len(chart.series) == 1
            and category_count <= _CHART_SPARSE_COLUMN_MAX_CATS
        )
        plot.gap_width = _CHART_SPARSE_COLUMN_GAP_WIDTH if is_sparse_col else _CHART_GAP_WIDTH
    colors = [SlideMaster.COLORS[k] for k in style.series_colors]
    chart.has_legend = len(chart.series) > 1
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        _set_chart_font(chart.legend.font, "text_dark")

    for idx, series in enumerate(chart.series):
        color = colors[idx % len(colors)]
        if chart_type == XL_CHART_TYPE.LINE_MARKERS:
            if style.highlight_series_index is None:
                line_w = SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
            elif idx == style.highlight_series_index:
                line_w = SlideMaster.BORDER_WIDTH_LINE_EMPHASIS_PT
            else:
                line_w = SlideMaster.BORDER_WIDTH_DEFAULT_PT
            _set_line(series.format.line, color, line_w)
            series.marker.format.fill.solid()
            series.marker.format.fill.fore_color.rgb = color
            _set_line(series.marker.format.line, color, SlideMaster.BORDER_WIDTH_DEFAULT_PT)
        else:
            if isinstance(series, BarSeries):
                series.invert_if_negative = False
            series.format.fill.solid()
            series.format.fill.fore_color.rgb = color
            if chart_type in _STACKED_CHART_TYPES:
                _set_line(
                    series.format.line,
                    SlideMaster.COLORS["bg_white"],
                    SlideMaster.BORDER_WIDTH_HAIRLINE_PT,
                )
            elif style.highlight_category_index is not None:
                _apply_category_highlight(series, style.highlight_category_index)


def _apply_label_white_fill(target: Any) -> None:
    """Apply an opaque white halo fill without outline to a c:dLbls or c:dLbl target."""
    el = target._get_or_add_dLbl() if hasattr(target, "_get_or_add_dLbl") else target._element
    el.remove_all("c:spPr")
    bg_hex = SlideMaster.COLORS["bg_white"]
    _insert_xml_before(
        el,
        _D_LBL_POST_SP_PR_TAGS,
        f"<c:spPr {nsdecls('c', 'a')}>"
        f'<a:solidFill><a:srgbClr val="{bg_hex}"/></a:solidFill>'
        f"<a:ln><a:noFill/></a:ln>"
        f"</c:spPr>",
    )


def _apply_data_labels(
    owner: Any,
    color_key: ColorKey,
    *,
    position: XL_LABEL_POSITION,
    number_format: str | None,
    white_bg: bool = False,
    bold: bool = False,
) -> None:
    dl = owner.data_labels
    dl.show_value = True
    dl.position = position
    _set_chart_font(dl.font, color_key, font_pt=SlideMaster.FONT_PT_LABEL, bold=bold)
    _apply_number_format(dl, number_format)
    if white_bg:
        _apply_label_white_fill(dl)


def _place_negative_line_labels_below(
    series: Any, chart_type: XL_CHART_TYPE, *, bold: bool = False, white_bg: bool = False
) -> None:
    """Position data labels below markers for negative values on line charts."""
    if chart_type != XL_CHART_TYPE.LINE_MARKERS:
        return
    for pt_idx, val in enumerate(series.values):
        if val < 0:
            pt_dl = series.points[pt_idx].data_label
            pt_dl.position = XL_LABEL_POSITION.BELOW
            _set_chart_font(pt_dl.font, "text_dark", font_pt=SlideMaster.FONT_PT_LABEL, bold=bold)
            if white_bg:
                _apply_label_white_fill(pt_dl)


def _style_highlight_category_label(
    series: Any,
    category_idx: int,
    *,
    position: XL_LABEL_POSITION,
    white_bg: bool,
) -> None:
    """Style a single highlighted category point data label as bold label text."""
    pt_dl = series.points[category_idx].data_label
    pt_dl.position = position
    _set_chart_font(pt_dl.font, "text_dark", font_pt=SlideMaster.FONT_PT_LABEL, bold=True)
    d_lbl = pt_dl._get_or_add_dLbl()
    if (show_val := d_lbl.find(qn("c:showVal"))) is not None:
        show_val.set("val", "1")
    else:
        d_lbl.append(parse_xml(f'<c:showVal {nsdecls("c")} val="1"/>'))
    if white_bg:
        _apply_label_white_fill(pt_dl)


def _style_chart_data_labels(
    chart: Chart,
    chart_type: XL_CHART_TYPE,
    style: ChartStyle,
    *,
    number_format: str | None,
    white_bg: bool = False,
) -> None:
    """Apply data label visibility, position, and contrast-aware font styling."""
    plot = chart.plots[0]
    plot.has_data_labels = False
    if style.data_label_mode == "none":
        return
    is_stacked = chart_type in _STACKED_CHART_TYPES
    label_pos = _CHART_DATA_LABEL_POSITIONS[chart_type]
    if style.data_label_mode == "highlight_only" and style.highlight_category_index is not None:
        series = chart.series[0]
        ser_dls = series.data_labels
        ser_dls.show_value = False
        _apply_number_format(ser_dls, number_format)
        _style_highlight_category_label(
            series,
            style.highlight_category_index,
            position=label_pos,
            white_bg=white_bg,
        )
        return
    if style.data_label_mode == "all":
        target_indices: Sequence[int] = range(len(chart.series))
    elif (hl_idx := style.highlight_series_index) is not None:
        target_indices = (hl_idx,)
    else:
        raise ValueError("data_label_mode='highlight_only' requires a highlight index.")
    for idx in target_indices:
        series = chart.series[idx]
        bg_key = style.series_colors[idx % len(style.series_colors)]
        fg_key: ColorKey = _contrast_label_color(bg_key) if is_stacked else "text_dark"
        is_hl = style.data_label_mode == "highlight_only" or idx == style.highlight_series_index
        _apply_data_labels(
            series,
            fg_key,
            position=label_pos,
            number_format=number_format,
            white_bg=white_bg,
            bold=is_hl,
        )
        _place_negative_line_labels_below(series, chart_type, bold=is_hl, white_bg=white_bg)
    if style.highlight_category_index is not None:
        _style_highlight_category_label(
            chart.series[0],
            style.highlight_category_index,
            position=label_pos,
            white_bg=white_bg,
        )


def _validate_chart_inputs(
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


def _clear_table_style(table: Any) -> None:
    """Disable PowerPoint default table styling flags and strip tableStyleId."""
    table.first_row = False
    table.last_row = False
    table.first_col = False
    table.last_col = False
    table.horz_banding = False
    table.vert_banding = False
    table._tbl.tblPr.remove_all("a:tableStyleId")


def _border_xml(tag: str, spec: TableBorderSpec | None) -> str:
    """Build ECMA-376 cell border XML element with explicit noFill or solid stroke."""
    if spec is None:
        return f"<a:{tag} {nsdecls('a')}><a:noFill/></a:{tag}>"
    w_emu = int(_pt(spec.width_pt))
    rgb = SlideMaster.COLORS[spec.color]
    return (
        f'<a:{tag} {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
        f'<a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill>'
        f'<a:prstDash val="solid"/>'
        f"</a:{tag}>"
    )


def _apply_table_cell_style(cell: Any, style: TableCellStyle) -> None:
    """Apply padding, vertical anchor, ECMA-376 borders, and fill to a table cell."""
    cell.margin_left = style.pad_x
    cell.margin_right = style.pad_x
    cell.margin_top = style.pad_y
    cell.margin_bottom = style.pad_y
    cell.vertical_anchor = style.vertical_anchor
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_pr.remove_all(*_TC_PR_BORDER_AND_FILL_TAGS)
    _insert_xml_before(
        tc_pr,
        _TC_PR_POST_BORDER_TAGS,
        _border_xml("lnL", style.border_left),
        _border_xml("lnR", style.border_right),
        _border_xml("lnT", style.border_top),
        _border_xml("lnB", style.border_bottom),
    )
    fill_xml = (
        f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{SlideMaster.COLORS[style.bg_color]}"/></a:solidFill>'
        if style.bg_color is not None
        else f"<a:noFill {nsdecls('a')}/>"
    )
    _insert_xml_before(tc_pr, _TC_PR_POST_FILL_TAGS, fill_xml)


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
    """Mirror shared interior cell borders symmetrically across adjacent table cells."""
    num_rows = len(rows)
    num_cols = len(rows[0])
    grid = [[cell.style for cell in row] for row in rows]
    for r in range(num_rows):
        for c in range(num_cols - 1):
            border = _resolve_shared_border(
                grid[r][c].border_right,
                grid[r][c + 1].border_left,
                f"row {r} col {c}|{c + 1}",
            )
            grid[r][c] = replace(grid[r][c], border_right=border)
            grid[r][c + 1] = replace(grid[r][c + 1], border_left=border)
    for r in range(num_rows - 1):
        for c in range(num_cols):
            border = _resolve_shared_border(
                grid[r][c].border_bottom,
                grid[r + 1][c].border_top,
                f"row {r}|{r + 1} col {c}",
            )
            grid[r][c] = replace(grid[r][c], border_bottom=border)
            grid[r + 1][c] = replace(grid[r + 1][c], border_top=border)
    return grid


def _validate_table_inputs(
    box: BoundingBox,
    rows: Sequence[Sequence[TableCell]],
    col_widths: Sequence[Length],
    row_heights: Sequence[Length],
) -> tuple[int, int]:
    """Validate table dimensions, cell grid consistency, padding bounds, and box total bounds."""
    _require(bool(rows), "Table rows cannot be empty.")
    _require(bool(col_widths), "Table col_widths cannot be empty.")
    num_rows = len(rows)
    num_cols = len(col_widths)
    _require(
        len(row_heights) == num_rows,
        f"row_heights length ({len(row_heights)}) != rows ({num_rows}).",
    )
    for r_idx, row in enumerate(rows):
        _require(
            len(row) == num_cols,
            f"Table row {r_idx} column count ({len(row)}) != col_widths ({num_cols}).",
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
    for row_cells, rh in zip(rows, row_emus, strict=True):
        for cell_spec, cw in zip(row_cells, col_emus, strict=True):
            inner_w = cw - int(cell_spec.style.pad_x) * _EDGE_PAIR
            inner_h = rh - int(cell_spec.style.pad_y) * _EDGE_PAIR
            _require(
                inner_w >= 1 and inner_h >= 1,
                "Table cell box is too small for padding.",
            )
    return num_rows, num_cols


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
        _apply_font_scripts(p.font, SlideMaster.FONT_FAMILY_PRIMARY)
        p.font.size = _pt(SlideMaster.FONT_PT_FOOTER)
        color = SlideMaster.COLORS["text_muted"]
        p.font.color.rgb = color
        sz_val = int(SlideMaster.FONT_PT_FOOTER * _OOXML_FONT_PT_SCALE)
        latin = SlideMaster.FONT_FAMILY_SECONDARY
        ea = SlideMaster.FONT_FAMILY_PRIMARY
        fld = parse_xml(
            f'<a:fld {nsdecls("a")} id="{_SLIDE_NUM_FIELD_ID}" type="slidenum">'
            f'<a:rPr lang="{_OOXML_LANG}" sz="{sz_val}">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
            f'<a:latin typeface="{latin}"/>'
            f'<a:ea typeface="{ea}"/>'
            f'<a:cs typeface="{latin}"/>'
            f"</a:rPr>"
            f"<a:t>‹#›</a:t>"
            f"</a:fld>"
        )
        p._p.insert_element_before(fld, "a:endParaRPr")

    @staticmethod
    def _notify_paragraph_stack(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        """Notify registered layout observers of a paragraph stack and its bounding box."""
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, specs)

    @classmethod
    def _resolve_active_specs(
        cls, box: BoundingBox, specs: Sequence[ParagraphSpec]
    ) -> tuple[ParagraphSpec, ...]:
        """Validate non-empty specs, extract active paragraphs, and notify layout observers."""
        _require(bool(specs), "Paragraph stack specs cannot be empty.")
        active_specs = tuple(s for s in specs if s.has_content)
        if active_specs:
            cls._notify_paragraph_stack(box, active_specs)
        return active_specs

    @staticmethod
    def _write_paragraph(tf: TextFrame, spec: ParagraphSpec, *, reuse_first: bool) -> None:
        """Populate and style a single OpenXML paragraph from a validated ParagraphSpec."""
        p = tf.paragraphs[0] if reuse_first else tf.add_paragraph()
        _apply_font_style(p.font, spec, bold=spec.bold)
        p.line_spacing = SlideMaster.LINE_HEIGHT_MULTIPLIER
        raw_text = "" if spec.text is None else spec.text
        split_parts = _split_lead_in(raw_text) if spec.bold_lead_in and not spec.bold else None
        run_parts: tuple[tuple[str, bool], ...] = (
            ((split_parts[0], True), (split_parts[1], False))
            if split_parts is not None
            else ((raw_text, spec.bold),)
        )
        for text_part, is_bold in run_parts:
            run = p.add_run()
            run.text = text_part
            _apply_font_style(run.font, spec, bold=is_bold)
        p.alignment = PP_ALIGN.LEFT if spec.alignment is None else spec.alignment
        if spec.space_after_pt is not None:
            p.space_after = _pt(spec.space_after_pt)
        if spec.hanging_indent_pt:
            indent_emu = int(_pt(spec.hanging_indent_pt))
            p_pr = p._p.get_or_add_pPr()
            p_pr.set("marL", str(indent_emu))
            p_pr.set("indent", str(-indent_emu))
        if spec.is_bullet:
            _apply_native_bullet(p, spec)

    @classmethod
    def _write_paragraphs(cls, tf: TextFrame, specs: Sequence[ParagraphSpec]) -> None:
        """Enable word wrap and write all styled paragraphs into a TextFrame."""
        tf.word_wrap = True
        for idx, spec in enumerate(specs):
            cls._write_paragraph(tf, spec, reuse_first=(idx == 0))

    @classmethod
    def _populate_text_frame(
        cls,
        tf: TextFrame,
        specs: Sequence[ParagraphSpec],
        *,
        vertical_anchor: MSO_ANCHOR | None,
        margin_x: Length | tuple[Length, Length],
        margin_y: Length,
    ) -> None:
        """Configure text frame margins/alignment and write all paragraphs."""
        tf.margin_left, tf.margin_right = (
            margin_x if isinstance(margin_x, tuple) else (margin_x, margin_x)
        )
        tf.margin_top = tf.margin_bottom = margin_y
        tf.vertical_anchor = MSO_ANCHOR.TOP if vertical_anchor is None else vertical_anchor
        cls._write_paragraphs(tf, specs)

    @staticmethod
    def add_rect(
        slide: Slide,
        box: BoundingBox,
        bg_color: ColorKey,
        border_color: ColorKey | None = None,
        *,
        border_width_pt: float = SlideMaster.BORDER_WIDTH_THIN_PT,
        dashed: bool = False,
    ) -> None:
        """Add a sharp rectangular shape accepting only SlideMaster ColorKey tokens."""
        shape = _add_solid_shape(
            slide, MSO_SHAPE.RECTANGLE, box, bg_color, border_color, border_width_pt
        )
        _apply_border_dash(shape, border_color, dashed=dashed)

    @classmethod
    def add_chevron_card(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        bg_color: ColorKey,
        is_first: bool = False,
    ) -> None:
        """Render a single-shape pentagon or chevron flow step with asymmetric inner text padding."""
        _require(bool(specs), "Paragraph stack specs cannot be empty.")
        pad_left = _PENTAGON_PAD_LEFT if is_first else _CHEVRON_PAD_SIDE
        pad_right = _CHEVRON_PAD_SIDE
        pad_y = _CHEVRON_PAD_Y
        inner_w = int(box.width) - int(pad_left) - int(pad_right)
        inner_h = int(box.height) - int(pad_y) * _EDGE_PAIR
        _require(inner_w >= 1 and inner_h >= 1, "Chevron box is too small for text padding.")
        inner = BoundingBox(
            Length(int(box.left) + int(pad_left)),
            Length(int(box.top) + int(pad_y)),
            Length(inner_w),
            Length(inner_h),
        )
        shape = _add_solid_shape(
            slide,
            MSO_SHAPE.PENTAGON if is_first else MSO_SHAPE.CHEVRON,
            box,
            bg_color,
        )
        shape.adjustments[0] = _CHEVRON_ADJUSTMENT
        active_specs = cls._resolve_active_specs(inner, specs)
        if not active_specs:
            return
        cls._populate_text_frame(
            shape.text_frame,
            active_specs,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
            margin_x=(pad_left, pad_right),
            margin_y=pad_y,
        )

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
        active_specs = cls._resolve_active_specs(box, specs)
        if not active_specs:
            return
        tb = slide.shapes.add_textbox(box.left, box.top, box.width, box.height)
        cls._populate_text_frame(
            tb.text_frame,
            active_specs,
            vertical_anchor=vertical_anchor,
            margin_x=Length(0),
            margin_y=Length(0),
        )

    @classmethod
    def add_styled_textbox(cls, slide: Slide, box: BoundingBox, spec: ParagraphSpec) -> None:
        """Add a vertically centered single-paragraph styled textbox."""
        cls.add_styled_paragraph_stack(slide, box, (spec,), vertical_anchor=MSO_ANCHOR.MIDDLE)

    @classmethod
    def _render_card_surface(
        cls, slide: Slide, box: BoundingBox, style: CardStyle
    ) -> tuple[BoundingBox, BoundingBox, Any | None]:
        """Render optional bottom rule and background shape; return body, inner, and shape."""
        body_box = box
        if style.bottom_rule_color is not None:
            body_box, rule_box = box.split_vertical_bottom(SlideMaster.RULE_THICKNESS, Length(0))
            cls.add_rect(slide, rule_box, style.bottom_rule_color)
        shape = (
            _add_solid_shape(
                slide,
                MSO_SHAPE.RECTANGLE,
                body_box,
                style.bg_color,
                style.border_color,
                style.border_width_pt,
            )
            if style.bg_color is not None
            else None
        )
        if shape is not None:
            _apply_border_dash(shape, style.border_color, dashed=style.border_dashed)
        return body_box, body_box.inset(style.pad_x, style.pad_y), shape

    @classmethod
    def add_card_frame(
        cls,
        slide: Slide,
        box: BoundingBox,
        *,
        style: CardStyle = _DEFAULT_CARD_STYLE,
    ) -> BoundingBox:
        """Render a card background, border, and optional bottom rule; return the inset inner box."""
        _, inner, _ = cls._render_card_surface(slide, box, style)
        return inner

    @classmethod
    def add_styled_card(
        cls,
        slide: Slide,
        box: BoundingBox,
        specs: Sequence[ParagraphSpec],
        *,
        style: CardStyle = _DEFAULT_CARD_STYLE,
    ) -> None:
        """Render a rectangular card and populate an inset paragraph stack."""
        _require(bool(specs), "Paragraph stack specs cannot be empty.")
        body_box, inner, shape = cls._render_card_surface(slide, box, style)
        if shape is None:
            cls.add_styled_paragraph_stack(
                slide, inner, specs, vertical_anchor=style.vertical_anchor
            )
            return
        active_specs = cls._resolve_active_specs(inner, specs)
        if not active_specs:
            return
        cls._populate_text_frame(
            shape.text_frame,
            active_specs,
            vertical_anchor=style.vertical_anchor,
            margin_x=Length(inner.left - body_box.left),
            margin_y=Length(inner.top - body_box.top),
        )

    @classmethod
    def add_unit_header(
        cls,
        slide: Slide,
        box: BoundingBox,
        unit: str | None,
        *,
        alignment: PP_ALIGN = PP_ALIGN.RIGHT,
    ) -> BoundingBox:
        """Render an optional aligned unit label above box and return the remaining area."""
        if not unit:
            return box
        unit_box, remaining = box.split_vertical_top(_UNIT_HEADER_HEIGHT, _UNIT_HEADER_GAP)
        cls.add_styled_textbox(
            slide,
            unit_box,
            ParagraphSpec(
                f"(単位: {unit})",
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                alignment=alignment,
                max_lines=1,
            ),
        )
        return remaining

    @classmethod
    def add_headed_card(
        cls,
        slide: Slide,
        box: BoundingBox,
        header_specs: Sequence[ParagraphSpec],
        body_specs: Sequence[ParagraphSpec],
        *,
        style: CardStyle = _DEFAULT_CARD_STYLE,
    ) -> None:
        """Render a rectangular card topped by a non-overlapping solid header band."""
        header_box, body_box = box.split_vertical_top(style.header_height, Length(0))
        header_border = (
            style.header_border_color
            if style.header_border_color is not None
            else (style.header_bg if style.border_color is not None else None)
        )
        header_style = CardStyle(
            bg_color=style.header_bg,
            border_color=header_border,
            border_width_pt=style.border_width_pt,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        )
        cls.add_styled_card(slide, header_box, header_specs, style=header_style)
        cls.add_styled_card(slide, body_box, body_specs, style=style)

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
        _validate_chart_inputs(chart_type, categories, series, style)
        has_negative = any(v < 0 for _, values in series for v in values)
        hides_val_axis = _hides_value_axis(chart_type, style, has_negative=has_negative)
        shows_left_val_axis = chart_type not in _HORIZONTAL_BAR_CHART_TYPES and not hides_val_axis
        chart_box = cls.add_unit_header(
            slide,
            box,
            style.unit,
            alignment=PP_ALIGN.LEFT if shows_left_val_axis else PP_ALIGN.RIGHT,
        )
        is_stacked = chart_type in _STACKED_CHART_TYPES
        number_format = _resolve_chart_number_format(series, style.percent_decimals)
        label_number_format = _resolve_chart_number_format(
            series, style.percent_decimals, suppress_zero_percent=is_stacked
        )
        axis_number_format = _resolve_axis_number_format(
            series, style.percent_decimals, number_format
        )
        chart_data = ChartData(number_format=number_format or "General")
        chart_data.categories = list(categories)
        for name, values in series:
            chart_data.add_series(name, list(values))
        frame: Any = slide.shapes.add_chart(
            chart_type, chart_box.left, chart_box.top, chart_box.width, chart_box.height, chart_data
        )
        chart = frame.chart
        chart.has_title = False
        _style_chart_axes(
            chart,
            chart_type,
            style,
            has_negative=has_negative,
            axis_number_format=axis_number_format,
        )
        _style_chart_series(chart, chart_type, style, category_count=len(categories))
        white_bg = not hides_val_axis
        _style_chart_data_labels(
            chart, chart_type, style, number_format=label_number_format, white_bg=white_bg
        )
        series_names = [name for name, _ in series]
        cat_w = Length(
            _emu(
                chart_box.width * _CHART_HBAR_CAT_WIDTH_RATIO
                if chart_type in _HORIZONTAL_BAR_CHART_TYPES
                else (chart_box.width * _CHART_CAT_WIDTH_RATIO) / len(categories),
                min_val=1,
            )
        )
        ser_w = Length(
            _emu((chart_box.width * _CHART_SER_WIDTH_RATIO) / len(series_names), min_val=1)
        )
        for items, lbl_w in ((categories, cat_w), (series_names, ser_w)):
            lbl_box = BoundingBox(chart_box.left, chart_box.top, lbl_w, chart_box.height)
            for text in items:
                cls._notify_paragraph_stack(
                    lbl_box, (ParagraphSpec(text, SlideMaster.FONT_PT_CAPTION, is_heading=True),)
                )

    @classmethod
    def add_table(
        cls,
        slide: Slide,
        box: BoundingBox,
        rows: Sequence[Sequence[TableCell]],
        *,
        col_widths: Sequence[Length],
        row_heights: Sequence[Length],
    ) -> None:
        """Add a styled native OpenXML table without default theme banding and notify layout observers."""
        num_rows, num_cols = _validate_table_inputs(box, rows, col_widths, row_heights)
        styles = _normalize_table_styles(rows)
        table = slide.shapes.add_table(
            num_rows, num_cols, box.left, box.top, box.width, box.height
        ).table
        _clear_table_style(table)
        for c_idx, cw in enumerate(col_widths):
            table.columns[c_idx].width = cw
        for r_idx, rh in enumerate(row_heights):
            table.rows[r_idx].height = rh

        y_cur = int(box.top)
        for r_idx, (row_cells, row_styles, rh) in enumerate(
            zip(rows, styles, row_heights, strict=True)
        ):
            x_cur = int(box.left)
            for c_idx, (cell_spec, style, cw) in enumerate(
                zip(row_cells, row_styles, col_widths, strict=True)
            ):
                cell = table.cell(r_idx, c_idx)
                _apply_table_cell_style(cell, style)
                if cell_spec.specs:
                    inner_box = BoundingBox(
                        Length(x_cur + int(style.pad_x)),
                        Length(y_cur + int(style.pad_y)),
                        Length(int(cw) - int(style.pad_x) * _EDGE_PAIR),
                        Length(int(rh) - int(style.pad_y) * _EDGE_PAIR),
                    )
                    active_specs = cls._resolve_active_specs(inner_box, cell_spec.specs)
                    if active_specs:
                        cls._write_paragraphs(cell.text_frame, active_specs)
                x_cur += int(cw)
            y_cur += int(rh)

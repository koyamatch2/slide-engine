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
from typing import TYPE_CHECKING, Any, Final, Literal, final

from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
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
    "build_bullet_specs",
    "clamp_length",
    "natural_sort_key",
    "observe_layout",
]

_MIN_INSET_W: Final[Length] = Inches(0.400)
_MIN_INSET_H: Final[Length] = Inches(0.300)
_HEADER_BAND_PAD_Y: Final[Length] = Inches(0.050)
_UNIT_HEADER_HEIGHT: Final[Length] = Inches(0.240)
_UNIT_HEADER_GAP: Final[Length] = Inches(0.040)
_CHART_CAT_WIDTH_RATIO: Final[float] = 0.85
_CHART_SER_WIDTH_RATIO: Final[float] = 0.80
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
    "accent",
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
type FontFamily = Literal["Meiryo UI", "Arial"]
type DataLabelMode = Literal["all", "highlight_only", "none"]


@final
class SlideMaster:
    """Single Source of Truth (SSOT) for slide dimensions, spacing, colors, and typography."""

    SLIDE_WIDTH: Final[Length] = Inches(13.333)
    SLIDE_HEIGHT: Final[Length] = Inches(7.500)
    MARGIN_LEFT: Final[Length] = Inches(0.500)
    MARGIN_RIGHT: Final[Length] = Inches(0.500)
    MARGIN_TOP: Final[Length] = Inches(0.500)
    MARGIN_BOTTOM: Final[Length] = Inches(0.440)
    HEADER_HEIGHT: Final[Length] = Inches(0.560)
    HEADER_BODY_GAP: Final[Length] = Inches(0.180)
    FOOTNOTE_GAP: Final[Length] = Inches(0.100)
    FOOTNOTE_HEIGHT: Final[Length] = Inches(0.220)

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
        CONTENT_BOX.width,
        FOOTNOTE_HEIGHT,
    )
    FULL_CONTENT_BOX: Final[BoundingBox] = BoundingBox(
        MARGIN_LEFT,
        MARGIN_TOP,
        CONTENT_BOX.width,
        Length(SLIDE_HEIGHT - MARGIN_TOP * 2),
    )

    GRID_GAP: Final[Length] = Inches(0.200)
    CARD_PADDING_X: Final[Length] = Inches(0.180)
    CARD_PADDING_Y: Final[Length] = Inches(0.120)
    SPLIT_GAP: Final[Length] = Inches(0.400)
    RULE_THICKNESS: Final[Length] = Inches(0.015)
    HEADER_BAND_HEIGHT: Final[Length] = Inches(0.400)
    MAX_GAP_X_RATIO: Final[float] = 0.03
    MAX_GAP_Y_RATIO: Final[float] = 0.04

    TABLE_CELL_MARGIN_X_PT: Final[float] = 4.0
    TABLE_CELL_MARGIN_Y_PT: Final[float] = 2.0
    SPACE_AFTER_COMPACT_PT: Final[float] = 2.0
    SPACE_AFTER_BODY_PT: Final[float] = 3.0
    SPACE_AFTER_TITLE_PT: Final[float] = 4.0
    SPACE_AFTER_COVER_PT: Final[float] = 14.0
    BORDER_WIDTH_HAIRLINE_PT: Final[float] = 0.5
    BORDER_WIDTH_THIN_PT: Final[float] = 0.75
    BORDER_WIDTH_DEFAULT_PT: Final[float] = 1.0
    BORDER_WIDTH_HIGHLIGHT_PT: Final[float] = 1.5

    COLORS: Final[Mapping[ColorKey, RGBColor]] = MappingProxyType(
        {
            "primary": RGBColor(16, 44, 87),
            "secondary": RGBColor(45, 92, 143),
            "secondary_light": RGBColor(122, 158, 196),
            "accent": RGBColor(212, 88, 38),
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

    FONT_FAMILY_PRIMARY: Final[FontFamily] = "Meiryo UI"
    FONT_FAMILY_SECONDARY: Final[FontFamily] = "Arial"
    FONT_WIDTH_RATIO_SECONDARY: Final[float] = 0.60

    FONT_PT_COVER_TITLE: Final[float] = 32.0
    FONT_PT_COVER_SUB: Final[float] = 16.0
    FONT_PT_SLIDE_TITLE: Final[float] = 18.0
    FONT_PT_SUBTITLE: Final[float] = 11.0
    FONT_PT_CONCLUSION: Final[float] = 16.0
    FONT_PT_CARD_TITLE: Final[float] = 14.0
    FONT_PT_BODY: Final[float] = 12.0
    FONT_PT_TABLE_HEADER: Final[float] = 11.0
    FONT_PT_TABLE_CELL: Final[float] = 11.0
    FONT_PT_TABLE_COMPACT: Final[float] = 10.0
    FONT_PT_CAPTION: Final[float] = 10.0
    FONT_PT_KPI_VALUE: Final[float] = 36.0
    FONT_PT_KPI_SPLIT: Final[float] = 26.0
    LINE_HEIGHT_MULTIPLIER: Final[float] = 1.25
    BULLET_HANGING_INDENT_PT: Final[float] = 14.0

    ALLOWED_FONT_PTS: Final[frozenset[float]] = frozenset(
        {
            FONT_PT_COVER_TITLE,
            FONT_PT_COVER_SUB,
            FONT_PT_SLIDE_TITLE,
            FONT_PT_SUBTITLE,
            FONT_PT_CONCLUSION,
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
            f"•  {pt}",
            SlideMaster.FONT_PT_BODY,
            "text_dark",
            bold_lead_in=True,
            space_after_pt=None if idx == last_idx else space_after_pt,
            hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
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
    vertical_anchor: MSO_ANCHOR | None = None
    header_bg: ColorKey = "primary"
    header_height: Length = SlideMaster.HEADER_BAND_HEIGHT
    bottom_rule_color: ColorKey | None = None

    def __post_init__(self) -> None:
        if self.bg_color is None and self.border_color is not None:
            raise ValueError("CardStyle with bg_color=None cannot set border_color.")


_DEFAULT_CARD_STYLE: Final[CardStyle] = CardStyle()


@dataclass(frozen=True, slots=True)
class ChartStyle:
    """Visual styling tokens for native OpenXML charts."""

    series_colors: Sequence[ColorKey]
    data_label_mode: DataLabelMode = "all"
    highlight_series_index: int | None = None

    def __post_init__(self) -> None:
        _require(bool(self.series_colors), "ChartStyle.series_colors cannot be empty.")
        if self.highlight_series_index is not None:
            _require(
                self.highlight_series_index >= 0,
                f"highlight_series_index must be >= 0, got {self.highlight_series_index}.",
            )
        if self.data_label_mode == "highlight_only":
            _require(
                self.highlight_series_index is not None,
                "data_label_mode='highlight_only' requires highlight_series_index.",
            )


def _apply_booktabs_borders(cell: Any, row_idx: int, num_rows: int) -> None:
    """Apply horizontal-only booktabs borders to a table cell before fill setup."""
    tc_pr = cell._tc.get_or_add_tcPr()
    for side in ("lnL", "lnR", "lnT"):
        tc_pr.append(parse_xml(f"<a:{side} {nsdecls('a')}><a:noFill/></a:{side}>"))
    color = SlideMaster.COLORS["primary" if row_idx in (0, num_rows - 1) else "border"]
    w_pt = (
        SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
        if row_idx == 0
        else SlideMaster.BORDER_WIDTH_DEFAULT_PT
        if row_idx == num_rows - 1
        else SlideMaster.BORDER_WIDTH_HAIRLINE_PT
    )
    tc_pr.append(
        parse_xml(
            f'<a:lnB {nsdecls("a")} w="{int(_pt(w_pt))}" cap="flat" cmpd="sng" algn="ctr">'
            f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:lnB>'
        )
    )


def _add_solid_shape(
    slide: Slide, shape_type: MSO_SHAPE, box: BoundingBox, bg_color: ColorKey
) -> Any:
    shape = slide.shapes.add_shape(shape_type, box.left, box.top, box.width, box.height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = SlideMaster.COLORS[bg_color]
    shape.line.fill.background()
    return shape


def _set_chart_font(font: Any, color_key: ColorKey | None = None) -> None:
    font.name = SlideMaster.FONT_FAMILY_PRIMARY
    font.size = _pt(SlideMaster.FONT_PT_CAPTION)
    if color_key is not None:
        font.color.rgb = SlideMaster.COLORS[color_key]


def _set_line(line: Any, color: RGBColor, width_pt: float) -> None:
    line.color.rgb = color
    line.width = _pt(width_pt)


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


def _apply_run_style(run: Any, text: str, spec: ParagraphSpec, *, bold: bool) -> None:
    """Populate an OpenXML run with explicit font tokens from ParagraphSpec."""
    run.text = text
    run.font.name = spec.font_family
    run.font.size = _pt(spec.font_pt)
    run.font.color.rgb = SlideMaster.COLORS[spec.color_key]
    run.font.bold = bold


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
    def _notify_paragraph_stack(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        """Notify registered layout observers of a paragraph stack and its bounding box."""
        for observer in _LAYOUT_OBSERVERS.get():
            observer(box, specs)

    @staticmethod
    def _write_paragraph(tf: TextFrame, spec: ParagraphSpec, *, reuse_first: bool) -> None:
        """Populate and style a single OpenXML paragraph from a validated ParagraphSpec."""
        p = tf.paragraphs[0] if reuse_first else tf.add_paragraph()
        p.font.name = spec.font_family
        p.font.size = _pt(spec.font_pt)
        p.line_spacing = _pt(spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER)
        p.font.bold = spec.bold
        p.font.color.rgb = SlideMaster.COLORS[spec.color_key]
        raw_text = "" if spec.text is None else spec.text
        split_parts = _split_lead_in(raw_text) if spec.bold_lead_in and not spec.bold else None
        if split_parts is not None:
            lead, rest = split_parts
            _apply_run_style(p.add_run(), lead, spec, bold=True)
            _apply_run_style(p.add_run(), rest, spec, bold=False)
        else:
            p.text = raw_text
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
        shape = _add_solid_shape(slide, MSO_SHAPE.RECTANGLE, box, bg_color)
        if border_color is not None:
            _set_line(shape.line, SlideMaster.COLORS[border_color], border_width_pt)
            if dashed:
                shape.line.dash_style = MSO_LINE_DASH_STYLE.DASH

    @staticmethod
    def add_arrow(
        slide: Slide,
        box: BoundingBox,
        bg_color: ColorKey,
        *,
        direction: Literal["right", "down"] = "right",
    ) -> None:
        """Add a directional chevron or down-arrow shape without outline."""
        _add_solid_shape(
            slide,
            MSO_SHAPE.CHEVRON if direction == "right" else MSO_SHAPE.DOWN_ARROW,
            box,
            bg_color,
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
        _require(bool(specs), "Paragraph stack specs cannot be empty.")
        active_specs = tuple(s for s in specs if s.has_content)
        if not active_specs:
            return
        cls._notify_paragraph_stack(box, active_specs)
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
    def add_card_frame(
        cls,
        slide: Slide,
        box: BoundingBox,
        *,
        style: CardStyle = _DEFAULT_CARD_STYLE,
    ) -> BoundingBox:
        """Render a card background, border, and optional bottom rule; return the inset inner box."""
        body_box = box
        if style.bottom_rule_color is not None:
            body_box, rule_box = box.split_vertical_bottom(SlideMaster.RULE_THICKNESS, Length(0))
            cls.add_rect(slide, rule_box, style.bottom_rule_color)
        if style.bg_color is not None:
            cls.add_rect(
                slide,
                body_box,
                style.bg_color,
                style.border_color,
                border_width_pt=style.border_width_pt,
            )
        return body_box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y)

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
        inner = cls.add_card_frame(slide, box, style=style)
        cls.add_styled_paragraph_stack(slide, inner, specs, vertical_anchor=style.vertical_anchor)

    @classmethod
    def add_unit_header(cls, slide: Slide, box: BoundingBox, unit: str | None) -> BoundingBox:
        """Render an optional right-aligned unit label above box and return the remaining area."""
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
                alignment=PP_ALIGN.RIGHT,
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
        cls.add_rect(slide, header_box, style.header_bg)
        cls.add_styled_paragraph_stack(
            slide,
            header_box.inset(SlideMaster.CARD_PADDING_X, _HEADER_BAND_PAD_Y),
            header_specs,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        cls.add_styled_card(slide, body_box, body_specs, style=style)

    @classmethod
    def add_table(
        cls,
        slide: Slide,
        box: BoundingBox,
        cell_grid: Sequence[Sequence[tuple[ParagraphSpec, ColorKey]]],
        *,
        col_weights: Sequence[int] | None = None,
    ) -> None:
        """Render a 2D grid of (ParagraphSpec, fill ColorKey) cells and notify observers."""
        num_rows = len(cell_grid)
        num_cols = len(cell_grid[0])
        total_w = int(box.width)
        if col_weights is None:
            col_ws = [total_w // num_cols] * num_cols
        else:
            _require(
                len(col_weights) == num_cols,
                f"col_weights length ({len(col_weights)}) != columns ({num_cols}).",
            )
            _require(
                all(w > 0 for w in col_weights), "col_weights values must be positive integers."
            )
            w_sum = sum(col_weights)
            col_ws = [(total_w * w) // w_sum for w in col_weights]
        col_ws[-1] += total_w - sum(col_ws)
        row_h = Length(int(box.height / num_rows))
        pad_x = _pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        pad_y = _pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        eff_ws = [Length(_emu(cw - int(pad_x) * 2, min_val=1)) for cw in col_ws]
        eff_h = Length(_emu(row_h - pad_y * 2, min_val=1))
        frame = slide.shapes.add_table(num_rows, num_cols, box.left, box.top, box.width, box.height)
        table = frame.table
        table.first_row = table.horz_banding = False
        tbl_pr = table._tbl.tblPr
        if tbl_pr is not None and (style_el := tbl_pr.find(qn("a:tableStyleId"))) is not None:
            tbl_pr.remove(style_el)
        col_xs: list[int] = []
        x_cur = int(box.left + pad_x)
        for c, cw in enumerate(col_ws):
            table.columns[c].width = Length(cw)
            col_xs.append(x_cur)
            x_cur += cw
        y0 = box.top + pad_y
        for r, (table_row, row) in enumerate(zip(table.rows, cell_grid, strict=True)):
            table_row.height = row_h
            for c, (spec, bg) in enumerate(row):
                cbox = BoundingBox(Length(col_xs[c]), Length(y0 + r * row_h), eff_ws[c], eff_h)
                cls._notify_paragraph_stack(cbox, (spec,))
                cell = table.cell(r, c)
                _apply_booktabs_borders(cell, r, num_rows)
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                cell.fill.solid()
                cell.fill.fore_color.rgb = SlideMaster.COLORS[bg]
                cell.margin_left = cell.margin_right = pad_x
                cell.margin_top = cell.margin_bottom = pad_y
                cell.text_frame.word_wrap = True
                cls._write_paragraph(cell.text_frame, spec, reuse_first=True)

    @staticmethod
    def _style_chart(chart: Chart, chart_type: XL_CHART_TYPE, style: ChartStyle) -> None:
        colors = [SlideMaster.COLORS[k] for k in style.series_colors]
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = True
        _set_chart_font(chart.legend.font, "text_dark")
        if chart_type != XL_CHART_TYPE.PIE:
            for axis in (chart.category_axis, chart.value_axis):
                _set_chart_font(axis.tick_labels.font, "text_muted")
                _set_line(
                    axis.format.line, SlideMaster.COLORS["border"], SlideMaster.BORDER_WIDTH_THIN_PT
                )
            chart.category_axis.has_major_gridlines = False
            chart.value_axis.has_major_gridlines = True
            _set_line(
                chart.value_axis.major_gridlines.format.line,
                SlideMaster.COLORS["border"],
                SlideMaster.BORDER_WIDTH_HAIRLINE_PT,
            )
        targets = chart.series[0].points if chart_type == XL_CHART_TYPE.PIE else chart.series
        for idx, target in enumerate(targets):
            color = colors[idx % len(colors)]
            if chart_type == XL_CHART_TYPE.LINE_MARKERS:
                _set_line(target.format.line, color, SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT)
            else:
                target.format.fill.solid()
                target.format.fill.fore_color.rgb = color
        plot = chart.plots[0]
        if style.data_label_mode == "all":
            plot.has_data_labels = True
            plot.data_labels.show_percentage = chart_type == XL_CHART_TYPE.PIE
            plot.data_labels.show_value = chart_type != XL_CHART_TYPE.PIE
            _set_chart_font(plot.data_labels.font)
        elif style.data_label_mode == "none":
            plot.has_data_labels = False
        else:
            _require(
                chart_type != XL_CHART_TYPE.PIE,
                "data_label_mode='highlight_only' is not supported for pie charts.",
            )
            hl_idx = style.highlight_series_index
            if hl_idx is None or not (0 <= hl_idx < len(chart.series)):
                raise ValueError(
                    f"highlight_series_index ({hl_idx}) out of bounds for {len(chart.series)} series."
                )
            plot.has_data_labels = False
            dl = chart.series[hl_idx].data_labels
            dl.show_value = True
            _set_chart_font(dl.font)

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
        chart_data = ChartData()
        chart_data.categories = list(categories)
        for name, values in series:
            chart_data.add_series(name, list(values))
        frame: Any = slide.shapes.add_chart(
            chart_type, box.left, box.top, box.width, box.height, chart_data
        )
        cls._style_chart(frame.chart, chart_type, style)
        series_names = [name for name, _ in series]
        for items, ratio in (
            (categories, _CHART_CAT_WIDTH_RATIO),
            (series_names, _CHART_SER_WIDTH_RATIO),
        ):
            lbl_w = Length(_emu((box.width * ratio) / len(items), min_val=1))
            lbl_box = BoundingBox(box.left, box.top, lbl_w, box.height)
            for text in items:
                cls._notify_paragraph_stack(
                    lbl_box, (ParagraphSpec(text, SlideMaster.FONT_PT_CAPTION, is_heading=True),)
                )

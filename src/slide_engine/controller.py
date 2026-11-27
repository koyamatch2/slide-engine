"""Integration and orchestration layer.

Manages presentation lifecycle, standard headers/footers,
and dynamic template dispatching.
"""

from __future__ import annotations

import sys
import time
from collections.abc import Callable, Mapping
from functools import cache
from types import MappingProxyType
from typing import TYPE_CHECKING, Final, Literal, TypedDict, cast

from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR
from pptx.slide import Slide
from pptx.util import Inches, Length

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableCell,
    TableCellStyle,
)
from slide_engine.models import (
    SPLIT_RATIO_WEIGHTS,
    BasePayload,
    PresentationDeck,
    SlideDefinition,
    TemplateSpec,
    get_template_registry,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = [
    "DeckGenerationSummary",
    "RenderFunction",
    "add_clean_slide",
    "build_dynamic_dispatch_table",
    "create_presentation",
    "generate_presentation",
    "render_standard_frame",
]

type RenderFunction = Callable[[Slide, BasePayload, BoundingBox], None]


class DeckGenerationSummary(TypedDict):
    """Structured telemetry summary emitted after deck generation."""

    event: Literal["deck_generation_summary"]
    total_slides: int
    rendered_slides: int
    duration_ms: float


_DEFAULT_BLANK_LAYOUT_INDEX: Final[int] = 6
_MS_PER_SECOND: Final[float] = 1000.0
_HEADER_BOX: Final[BoundingBox] = BoundingBox(
    SlideMaster.MARGIN_LEFT,
    SlideMaster.MARGIN_TOP,
    SlideMaster.CONTENT_BOX.width,
    SlideMaster.HEADER_HEIGHT,
)
_PAGE_NUMBER_WIDTH: Final[Length] = Inches(0.600)
_PAGE_NUMBER_GAP: Final[Length] = Inches(0.120)
_FOOTNOTE_BOX: Final[BoundingBox] = BoundingBox(
    SlideMaster.MARGIN_LEFT,
    Length(SlideMaster.CONTENT_BOX.bottom + SlideMaster.FOOTNOTE_GAP),
    Length(SlideMaster.CONTENT_BOX.width - _PAGE_NUMBER_WIDTH - _PAGE_NUMBER_GAP),
    SlideMaster.FOOTNOTE_HEIGHT,
)
_PAGE_NUMBER_BOX: Final[BoundingBox] = BoundingBox(
    Length(_FOOTNOTE_BOX.right + _PAGE_NUMBER_GAP),
    _FOOTNOTE_BOX.top,
    _PAGE_NUMBER_WIDTH,
    SlideMaster.FOOTNOTE_HEIGHT,
)
_TAKEAWAY_ACCENT_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="primary",
    pad_x=Length(0),
    pad_y=Length(0),
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
_TAKEAWAY_TEXT_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="highlight_bg",
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)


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
    ShapeBuilder.clean_slide_canvas(slide)
    return slide


def render_standard_frame(
    slide: Slide,
    title: str | None,
    lead: str | None,
    footnote: str | None,
    *,
    takeaway: str | None = None,
) -> BoundingBox:
    """Render header, page number, optional footer, and optional takeaway band; return body box."""
    ShapeBuilder.add_textbox(
        slide,
        _HEADER_BOX,
        (
            ParagraphSpec(
                title,
                SlideMaster.FONT_PT_SLIDE_TITLE,
                "primary",
                bold=True,
                space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                max_lines=1,
                is_heading=True,
            ),
            ParagraphSpec(
                lead,
                SlideMaster.FONT_PT_LEAD,
                "text_dark",
                bold=False,
                max_lines=2,
                is_heading=False,
            ),
        ),
        vertical_anchor=MSO_ANCHOR.TOP,
    )
    if footnote:
        ShapeBuilder.add_textbox(
            slide,
            _FOOTNOTE_BOX,
            ParagraphSpec(
                footnote,
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                max_lines=1,
            ),
        )
    ShapeBuilder.add_slide_number(slide, _PAGE_NUMBER_BOX)
    if not takeaway or not takeaway.strip():
        return SlideMaster.CONTENT_BOX
    body_box, takeaway_box = SlideMaster.CONTENT_BOX.split_vertical_bottom(
        SlideMaster.TAKEAWAY_HEIGHT, SlideMaster.TAKEAWAY_GAP
    )
    accent_box, card_box = takeaway_box.split_horizontal_left(
        SlideMaster.ACCENT_BAR_WIDTH, Length(0)
    )
    takeaway_spec = ParagraphSpec(
        takeaway,
        SlideMaster.FONT_PT_BODY,
        "text_dark",
        bold_lead_in=True,
        max_lines=2,
    )
    ShapeBuilder.add_table(
        slide,
        takeaway_box,
        (
            (
                TableCell((), _TAKEAWAY_ACCENT_STYLE),
                TableCell((takeaway_spec,), _TAKEAWAY_TEXT_STYLE),
            ),
        ),
        col_widths=(accent_box.width, card_box.width),
        row_heights=(takeaway_box.height,),
    )
    return body_box


@cache
def build_dynamic_dispatch_table() -> Mapping[str, RenderFunction]:
    """Bind, verify, and cache render functions from already-imported template modules."""
    dispatch_table: dict[str, RenderFunction] = {}
    for template_id, spec in get_template_registry().items():
        mod_name = spec.payload_type.__module__
        mod = sys.modules.get(mod_name)
        fn_name = f"render_{template_id.lower().replace('-', '_')}"
        render_fn = getattr(mod, fn_name, None) if mod is not None else None
        if not callable(render_fn):
            raise ValueError(f"Module '{mod_name}' must export callable '{fn_name}'.")
        dispatch_table[template_id] = cast(RenderFunction, render_fn)
    return MappingProxyType(dispatch_table)


def _render_slide(
    prs: PresentationType,
    slide_def: SlideDefinition,
    registry: Mapping[str, TemplateSpec],
    dispatch_table: Mapping[str, RenderFunction],
) -> None:
    """Append a clean slide, render optional header, and dispatch pane render functions."""
    spec = registry[slide_def.template_id]
    slide = add_clean_slide(prs)
    body_box = (
        render_standard_frame(
            slide,
            slide_def.title,
            slide_def.lead,
            slide_def.footnote,
            takeaway=slide_def.takeaway,
        )
        if spec.renders_header
        else SlideMaster.FULL_CONTENT_BOX
    )
    primary_fn = dispatch_table[slide_def.template_id]
    if slide_def.right_template_id is None or slide_def.right_payload is None:
        primary_fn(slide, slide_def.payload, body_box)
        return
    left_box, right_box = body_box.split_horizontal_weights(
        SPLIT_RATIO_WEIGHTS[slide_def.effective_split_ratio], SlideMaster.SPLIT_GAP
    )
    primary_fn(slide, slide_def.payload, left_box)
    dispatch_table[slide_def.right_template_id](slide, slide_def.right_payload, right_box)


def generate_presentation(deck: PresentationDeck) -> tuple[PresentationType, DeckGenerationSummary]:
    """Generate a PowerPoint presentation deck from validated specification."""
    start_time = time.perf_counter()
    dispatch_table = build_dynamic_dispatch_table()
    registry = get_template_registry()
    prs = create_presentation()
    if registry[deck.slides[0].template_id].layout_type == "cover":
        ShapeBuilder.set_first_slide_number(prs, 0)

    for slide_def in deck.slides:
        _render_slide(prs, slide_def, registry, dispatch_table)

    total_slides = len(deck.slides)
    return prs, {
        "event": "deck_generation_summary",
        "total_slides": total_slides,
        "rendered_slides": total_slides,
        "duration_ms": round((time.perf_counter() - start_time) * _MS_PER_SECOND, 2),
    }

"""Integration and orchestration layer.

Manages presentation lifecycle, master layout resolution, standard headers,
and dynamic template dispatching.
"""

from __future__ import annotations

import importlib
import inspect
import os
import time
from collections.abc import Callable, Mapping
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final

from pptx import Presentation
from pptx.slide import Slide
from pptx.util import Length

from slide_engine.core_base import BoundingBox, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import PresentationDeck, SlideDefinition, get_template_registry

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import SlideLayout

type RenderFunction = Callable[[Slide, Any, BoundingBox], None]

LAYOUT_NAME_TARGETS: Final[Mapping[str, tuple[str, ...]]] = {
    "cover": ("title", "cover", "タイトル", "表紙"),
    "agenda": ("section", "header", "中扉", "セクション"),
    "body": ("blank", "title and content", "白紙", "コンテンツ"),
    "blank": ("blank", "白紙"),
}
DEFAULT_LAYOUT_TARGETS: Final[tuple[str, ...]] = ("blank", "白紙")
FALLBACK_LAYOUT_INDEX_COVER: Final[int] = 0
FALLBACK_LAYOUT_INDEX_BLANK: Final[int] = 6


def resolve_slide_layout(prs: PresentationType, slide_type: str) -> SlideLayout:
    """Resolve the appropriate master slide layout by name or fallback index."""
    targets = LAYOUT_NAME_TARGETS.get(slide_type, DEFAULT_LAYOUT_TARGETS)
    for layout in prs.slide_layouts:
        layout_name = layout.name.lower()
        if any(target in layout_name for target in targets):
            return layout
    if slide_type == "cover" and len(prs.slide_layouts) > FALLBACK_LAYOUT_INDEX_COVER:
        return prs.slide_layouts[FALLBACK_LAYOUT_INDEX_COVER]
    if len(prs.slide_layouts) > FALLBACK_LAYOUT_INDEX_BLANK:
        return prs.slide_layouts[FALLBACK_LAYOUT_INDEX_BLANK]
    return prs.slide_layouts[FALLBACK_LAYOUT_INDEX_COVER]


def create_presentation(master_path: Path | None = None) -> PresentationType:
    """Create a 16:9 presentation or load and purge a master template asset."""
    if master_path is not None:
        prs = Presentation(str(master_path))
        ShapeBuilder.purge_existing_slides(prs)
        return prs
    prs = Presentation()
    prs.slide_width = SlideMaster.SLIDE_WIDTH
    prs.slide_height = SlideMaster.SLIDE_HEIGHT
    return prs


def add_clean_slide(prs: PresentationType, slide_type: str = "blank") -> Slide:
    """Resolve layout, append a new slide, and purge default placeholder shapes."""
    slide: Slide = prs.slides.add_slide(resolve_slide_layout(prs, slide_type))
    ShapeBuilder.clean_slide_canvas(slide)
    return slide


def render_standard_header(
    slide: Slide, title: str, subtitle: str | None = None, lead_text: str | None = None
) -> BoundingBox:
    """Render standardized corporate slide header/lead text and return remaining body box."""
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
                max_lines=1,
                is_heading=True,
            ),
            ParagraphSpec(
                text=title,
                font_pt=SlideMaster.FONT_PT_SLIDE_TITLE,
                color_key="primary",
                bold=True,
                max_lines=2,
                is_heading=True,
            ),
        ],
    )
    lead_box, body_box = SlideMaster.get_body_box_with_lead(bool(lead_text))
    if lead_text and lead_box is not None:
        ShapeBuilder.add_card(
            slide,
            lead_box,
            bg_color="bg_light",
            border_color="border",
            border_width_pt=0.75,
        )
        inner_box = lead_box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y)
        ShapeBuilder.add_styled_textbox(
            slide,
            inner_box,
            lead_text,
            font_pt=SlideMaster.FONT_PT_LEAD,
            color_key="secondary",
            bold=True,
            max_lines=1,
            is_heading=False,
        )
    return body_box


def build_dynamic_dispatch_table() -> dict[str, RenderFunction]:
    """Dynamically bind and verify render functions from registered template plugin modules."""
    dispatch_table: dict[str, RenderFunction] = {}
    for template_id, spec in get_template_registry().items():
        mod = importlib.import_module(spec.payload_type.__module__)
        fn_name = mod.__name__.rpartition(".")[2]
        render_fn = getattr(mod, fn_name, None)
        if not callable(render_fn):
            raise ValueError(f"Module '{mod.__name__}' must export callable '{fn_name}'.")
        sig = inspect.signature(render_fn)
        if list(sig.parameters.keys()) != [
            "slide",
            "payload",
            "box",
        ] or sig.return_annotation not in (
            None,
            "None",
            type(None),
        ):
            raise TypeError(
                f"Renderer '{mod.__name__}.{fn_name}' must have signature "
                "(slide: Slide, payload: CoreXXPayload, box: BoundingBox) -> None."
            )
        dispatch_table[template_id] = render_fn
    return dispatch_table


@cache
def _default_dispatch_table() -> Mapping[str, RenderFunction]:
    """Return cached immutable render dispatch table."""
    return MappingProxyType(build_dynamic_dispatch_table())


def _get_asset_search_dirs() -> list[Path]:
    """Return ordered list of canonical directory paths to search for assets."""
    search_dirs: list[Path] = []
    if "SLIDE_ENGINE_ASSETS_DIR" in os.environ:
        search_dirs.append(Path(os.environ["SLIDE_ENGINE_ASSETS_DIR"]).resolve())
    search_dirs.append(Path("/app/assets").resolve())
    search_dirs.append(Path("assets").resolve())
    search_dirs.append((Path(__file__).resolve().parent.parent.parent / "assets").resolve())
    return search_dirs


class MasterAssetError(OSError):
    """Raised when a master presentation asset exists but fails to load or parse."""


def _resolve_safe_asset_path(theme_name: str) -> Path | None:
    """Resolve and verify theme asset path ensuring strict containment within asset directories."""
    filename = f"{theme_name}.pptx"
    for base_dir in _get_asset_search_dirs():
        if not base_dir.is_dir():
            continue
        try:
            candidate = (base_dir / filename).resolve()
            if candidate.is_relative_to(base_dir) and candidate.is_file():
                return candidate
        except (ValueError, OSError):
            continue
    return None


def _initialize_presentation(theme_name: str) -> tuple[PresentationType, bool]:
    """Initialize Presentation using master assets or clean fallback."""
    safe_path = _resolve_safe_asset_path(theme_name)
    if safe_path is not None:
        try:
            return create_presentation(safe_path), True
        except Exception as exc:
            raise MasterAssetError(
                f"Master template asset '{safe_path.name}' exists at '{safe_path}' "
                f"but failed to load or purge: {exc}"
            ) from exc
    return create_presentation(), False


def _execute_slide_render(
    slide: Slide,
    slide_def: SlideDefinition,
    dispatch_table: Mapping[str, RenderFunction],
) -> None:
    """Execute standard header rendering and pane dispatch."""
    spec = get_template_registry().get(slide_def.template_id)
    body_box = (
        render_standard_header(
            slide=slide,
            title=slide_def.title,
            subtitle=slide_def.subtitle,
            lead_text=slide_def.lead_text,
        )
        if (spec is None or spec.renders_header)
        else SlideMaster.CONTENT_BOX
    )

    primary_fn = dispatch_table.get(slide_def.template_id)
    if not primary_fn:
        raise ValueError(f"No renderer registered for '{slide_def.template_id}'.")

    if slide_def.right_payload is None or slide_def.right_template_id is None:
        primary_fn(slide, slide_def.payload, body_box)
        return

    right_fn = dispatch_table.get(slide_def.right_template_id)
    if not right_fn:
        raise ValueError(f"No renderer registered for right pane '{slide_def.right_template_id}'.")

    left_box, right_box = body_box.split_horizontal(slide_def.split_ratio)
    primary_fn(slide, slide_def.payload, left_box)
    right_fn(slide, slide_def.right_payload, right_box)


def _render_slide(
    prs: PresentationType,
    slide_def: SlideDefinition,
    dispatch_table: Mapping[str, RenderFunction],
) -> None:
    """Render a slide within the presentation."""
    spec = get_template_registry().get(slide_def.template_id)
    slide_type = spec.layout_type if spec else "body"
    slide = add_clean_slide(prs, slide_type)
    _execute_slide_render(slide, slide_def, dispatch_table)


def generate_presentation(
    deck: PresentationDeck,
    dispatch_table: Mapping[str, RenderFunction] | None = None,
) -> tuple[PresentationType, dict[str, Any]]:
    """Generate a PowerPoint presentation deck from validated specification."""
    start_time = time.perf_counter()
    table = _default_dispatch_table() if dispatch_table is None else dispatch_table
    prs, master_loaded = _initialize_presentation(deck.theme_name)

    rendered_count = 0
    for slide_def in deck.slides:
        _render_slide(prs, slide_def, table)
        rendered_count += 1

    elapsed_ms = (time.perf_counter() - start_time) * 1000.0
    summary = {
        "event": "deck_generation_summary",
        "total_slides": len(deck.slides),
        "rendered_slides": rendered_count,
        "duration_ms": round(elapsed_ms, 2),
        "theme_name": deck.theme_name,
        "master_loaded": master_loaded,
    }
    return prs, summary

"""Integration and orchestration layer.

Manages presentation lifecycle, master layout resolution, standard headers/footers,
and dynamic template dispatching.
"""

from __future__ import annotations

import os
import sys
import time
from collections.abc import Callable, Mapping
from dataclasses import dataclass
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import TYPE_CHECKING, Final, Literal, TypedDict, cast

from pptx import Presentation
from pptx.slide import Slide
from pptx.util import Inches, Length

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
)
from slide_engine.models import (
    SPLIT_RATIO_WEIGHTS,
    BasePayload,
    PresentationDeck,
    SlideDefinition,
    SlideLayoutType,
    TemplateSpec,
    get_template_registry,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import SlideLayout

__all__ = [
    "DeckGenerationSummary",
    "MasterAssetError",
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
    theme_name: str
    master_loaded: bool


@dataclass(frozen=True, slots=True)
class _LayoutSpec:
    """Matching rules for resolving master slide layouts safely."""

    exact_names: tuple[str, ...]
    partial_keywords: tuple[str, ...]
    exclude_keywords: tuple[str, ...]
    fallback_index: int


_FALLBACK_BLANK_INDEX: Final[int] = 6
_LAYOUT_SPECS: Final[Mapping[SlideLayoutType, _LayoutSpec]] = MappingProxyType(
    {
        "cover": _LayoutSpec(
            exact_names=(
                "title slide",
                "title",
                "cover",
                "タイトル スライド",
                "タイトルスライド",
                "表紙",
            ),
            partial_keywords=("title", "cover", "タイトル", "表紙"),
            exclude_keywords=("content", "コンテンツ", "only", "のみ"),
            fallback_index=0,
        ),
        "body": _LayoutSpec(
            exact_names=("blank", "白紙", "title and content", "タイトルとコンテンツ"),
            partial_keywords=("blank", "白紙", "title and content", "コンテンツ"),
            exclude_keywords=(),
            fallback_index=_FALLBACK_BLANK_INDEX,
        ),
    }
)
_MS_PER_SECOND: Final[float] = 1000.0
_REPO_ASSETS_DIR: Final[Path] = Path(__file__).resolve().parent.parent.parent / "assets"
_HEADER_RULE_OFFSET: Final[Length] = Inches(0.040)
_HEADER_BOX: Final[BoundingBox] = BoundingBox(
    SlideMaster.MARGIN_LEFT,
    SlideMaster.MARGIN_TOP,
    SlideMaster.CONTENT_BOX.width,
    SlideMaster.HEADER_HEIGHT,
)
_HEADER_RULE_BOX: Final[BoundingBox] = BoundingBox(
    SlideMaster.MARGIN_LEFT,
    Length(SlideMaster.MARGIN_TOP + SlideMaster.HEADER_HEIGHT + _HEADER_RULE_OFFSET),
    SlideMaster.CONTENT_BOX.width,
    SlideMaster.RULE_THICKNESS,
)


class MasterAssetError(OSError):
    """Raised when a master presentation asset exists but fails to load or parse."""


def _resolve_slide_layout(prs: PresentationType, slide_type: SlideLayoutType) -> SlideLayout:
    """Resolve the appropriate master slide layout by exact name, filtered match, or fallback."""
    if (spec := _LAYOUT_SPECS.get(slide_type)) is None:
        raise ValueError(f"Unknown slide_type: {slide_type!r}.")
    layouts = prs.slide_layouts
    exact_match = next(
        (lay for name in spec.exact_names for lay in layouts if lay.name.strip().lower() == name),
        None,
    )
    if exact_match is not None:
        return exact_match
    partial_match = next(
        (
            lay
            for kw in spec.partial_keywords
            for lay in layouts
            if kw in (lname := lay.name.strip().lower())
            and not any(ex in lname for ex in spec.exclude_keywords)
        ),
        None,
    )
    if partial_match is not None:
        return partial_match
    return layouts[0 if len(layouts) <= spec.fallback_index else spec.fallback_index]


def create_presentation(master_path: Path | None = None) -> PresentationType:
    """Create a 16:9 presentation or load and purge a master template asset."""
    if master_path is not None:
        try:
            prs = Presentation(str(master_path))
            ShapeBuilder.purge_existing_slides(prs)
        except Exception as exc:
            raise MasterAssetError(
                f"Master template asset '{master_path}' failed to load or purge: {exc}"
            ) from exc
        if not prs.slide_layouts:
            raise MasterAssetError(f"Master template asset '{master_path}' has no slide layouts.")
        return prs
    prs = Presentation()
    prs.slide_width = SlideMaster.SLIDE_WIDTH
    prs.slide_height = SlideMaster.SLIDE_HEIGHT
    return prs


def add_clean_slide(prs: PresentationType, slide_type: SlideLayoutType = "body") -> Slide:
    """Resolve layout, append a new slide, and purge default placeholder shapes."""
    slide: Slide = prs.slides.add_slide(_resolve_slide_layout(prs, slide_type))
    ShapeBuilder.clean_slide_canvas(slide)
    return slide


def render_standard_frame(
    slide: Slide,
    title: str | None,
    subtitle: str | None,
    footnote: str | None,
) -> BoundingBox:
    """Render header, divider rule, page number, and optional footer; return body box."""
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        _HEADER_BOX,
        (
            ParagraphSpec(
                subtitle,
                SlideMaster.FONT_PT_SUBTITLE,
                "secondary",
                bold=True,
                space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                is_heading=True,
            ),
            ParagraphSpec(
                title,
                SlideMaster.FONT_PT_SLIDE_TITLE,
                "primary",
                bold=True,
                max_lines=1,
                is_heading=True,
            ),
        ),
    )
    ShapeBuilder.add_rect(slide, _HEADER_RULE_BOX, "border")
    if footnote:
        ShapeBuilder.add_styled_textbox(
            slide,
            SlideMaster.FOOTNOTE_BOX,
            ParagraphSpec(
                footnote,
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                max_lines=1,
            ),
        )
    ShapeBuilder.add_slide_number(slide, SlideMaster.PAGE_NUMBER_BOX)
    return SlideMaster.CONTENT_BOX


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


def _resolve_safe_asset_path(theme_name: str) -> Path | None:
    """Resolve and verify theme asset path ensuring strict containment within asset directories."""
    env_dir = os.environ.get("SLIDE_ENGINE_ASSETS_DIR")
    search_dirs: tuple[Path, ...] = (
        *((Path(env_dir),) if env_dir else ()),
        Path("assets"),
        _REPO_ASSETS_DIR,
    )
    seen_dirs: set[Path] = set()
    for raw_dir in search_dirs:
        base_dir = raw_dir.resolve()
        if base_dir in seen_dirs or not base_dir.is_dir():
            continue
        seen_dirs.add(base_dir)
        candidate = (base_dir / f"{theme_name}.pptx").resolve()
        if candidate.parent == base_dir and candidate.is_file():
            return candidate
    return None


def _render_slide(
    prs: PresentationType,
    slide_def: SlideDefinition,
    registry: Mapping[str, TemplateSpec],
    dispatch_table: Mapping[str, RenderFunction],
) -> None:
    """Resolve layout, render optional header, and dispatch pane render functions."""
    spec = registry[slide_def.template_id]
    slide = add_clean_slide(prs, spec.layout_type)
    body_box = (
        render_standard_frame(slide, slide_def.title, slide_def.subtitle, slide_def.footnote)
        if spec.renders_header
        else SlideMaster.FULL_CONTENT_BOX
    )
    primary_fn = dispatch_table[slide_def.template_id]
    if slide_def.right_template_id is None or slide_def.right_payload is None:
        primary_fn(slide, slide_def.payload, body_box)
        return
    left_box, right_box = body_box.split_horizontal(*SPLIT_RATIO_WEIGHTS[slide_def.split_ratio])
    primary_fn(slide, slide_def.payload, left_box)
    dispatch_table[slide_def.right_template_id](slide, slide_def.right_payload, right_box)


def generate_presentation(deck: PresentationDeck) -> tuple[PresentationType, DeckGenerationSummary]:
    """Generate a PowerPoint presentation deck from validated specification."""
    start_time = time.perf_counter()
    dispatch_table = build_dynamic_dispatch_table()
    registry = get_template_registry()
    master_path = _resolve_safe_asset_path(deck.theme_name)
    prs = create_presentation(master_path)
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
        "theme_name": deck.theme_name,
        "master_loaded": master_path is not None,
    }

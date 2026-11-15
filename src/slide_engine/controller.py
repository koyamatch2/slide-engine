"""Integration and orchestration layer.

Manages presentation lifecycle, master layout resolution, standard headers,
and dynamic template dispatching.
"""

from __future__ import annotations

import importlib
import inspect
import os
import re
import time
from collections.abc import Callable, Mapping
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, get_args

from pptx import Presentation
from pptx.slide import Slide

from slide_engine.core_base import BoundingBox, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import (
    PresentationDeck,
    SlideDefinition,
    SlideLayoutType,
    get_template_registry,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import SlideLayout

__all__ = [
    "LAYOUT_NAME_TARGETS",
    "MasterAssetError",
    "RenderFunction",
    "add_clean_slide",
    "build_dynamic_dispatch_table",
    "create_presentation",
    "generate_presentation",
    "render_standard_header",
    "resolve_slide_layout",
]

type RenderFunction = Callable[[Slide, Any, BoundingBox], None]

LAYOUT_NAME_TARGETS: Final[Mapping[str, tuple[str, ...]]] = MappingProxyType(
    {
        "cover": ("title", "cover", "タイトル", "表紙"),
        "agenda": ("section", "header", "中扉", "セクション"),
        "body": ("blank", "title and content", "白紙", "コンテンツ"),
        "blank": ("blank", "白紙"),
    }
)
_FALLBACK_BLANK_INDEX: Final[int] = 6
_THEME_NAME_RE: Final[re.Pattern[str]] = re.compile(r"^[a-zA-Z0-9_-]+$")
_REPO_ASSETS_DIR: Final[Path] = Path(__file__).resolve().parent.parent.parent / "assets"
_HEADER_BOX: Final[BoundingBox] = BoundingBox(
    left=SlideMaster.MARGIN_LEFT,
    top=SlideMaster.MARGIN_TOP,
    width=SlideMaster.CONTENT_BOX.width,
    height=SlideMaster.HEADER_HEIGHT,
)

if set(LAYOUT_NAME_TARGETS) != {*get_args(SlideLayoutType.__value__), "blank"}:
    raise RuntimeError("SlideLayoutType literal and LAYOUT_NAME_TARGETS keys are out of sync.")


class MasterAssetError(OSError):
    """Raised when a master presentation asset exists but fails to load or parse."""


def resolve_slide_layout(prs: PresentationType, slide_type: str = "blank") -> SlideLayout:
    """Resolve the appropriate master slide layout by name or fallback index."""
    if (targets := LAYOUT_NAME_TARGETS.get(slide_type)) is None:
        raise ValueError(f"Unknown slide_type: {slide_type!r}.")
    if len(prs.slide_layouts) == 0:
        raise ValueError("Presentation contains no slide layouts.")
    for target in targets:
        for layout in prs.slide_layouts:
            if target in layout.name.lower():
                return layout
    idx = (
        0
        if slide_type == "cover" or len(prs.slide_layouts) <= _FALLBACK_BLANK_INDEX
        else _FALLBACK_BLANK_INDEX
    )
    return prs.slide_layouts[idx]


def create_presentation(master_path: Path | None = None) -> PresentationType:
    """Create a 16:9 presentation or load and purge a master template asset."""
    if master_path is not None:
        try:
            prs = Presentation(str(master_path))
            if len(prs.slide_layouts) == 0:
                raise ValueError("Master presentation has no slide layouts.")
            ShapeBuilder.purge_existing_slides(prs)
            return prs
        except Exception as exc:
            raise MasterAssetError(
                f"Master template asset '{master_path.name}' exists at '{master_path}' "
                f"but failed to load or purge: {exc}"
            ) from exc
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
    slide: Slide,
    title: str | None = None,
    subtitle: str | None = None,
    lead_text: str | None = None,
) -> BoundingBox:
    """Render standardized corporate slide header/lead text and return remaining body box."""
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        _HEADER_BOX,
        (
            ParagraphSpec(
                subtitle.upper() if subtitle else None,
                font_pt=SlideMaster.FONT_PT_SUBTITLE,
                color_key="secondary",
                bold=True,
                space_after_pt=2.0,
            ),
            ParagraphSpec(
                title,
                font_pt=SlideMaster.FONT_PT_SLIDE_TITLE,
                color_key="primary",
                bold=True,
                max_lines=2,
            ),
        ),
    )
    lead_box, body_box = SlideMaster.get_body_box_with_lead(bool(lead_text))
    if lead_text and lead_box is not None:
        ShapeBuilder.add_styled_card(
            slide,
            lead_box,
            (
                ParagraphSpec(
                    lead_text,
                    font_pt=SlideMaster.FONT_PT_LEAD,
                    color_key="secondary",
                    bold=True,
                    max_lines=1,
                    is_heading=False,
                ),
            ),
            border_width_pt=0.75,
        )
    return body_box


@cache
def build_dynamic_dispatch_table() -> Mapping[str, RenderFunction]:
    """Dynamically bind, verify, and cache render functions from registered template modules."""
    dispatch_table: dict[str, RenderFunction] = {}
    for template_id, spec in get_template_registry().items():
        mod = importlib.import_module(spec.payload_type.__module__)
        fn_name = mod.__name__.rpartition(".")[2]
        render_fn = getattr(mod, fn_name, None)
        if not callable(render_fn):
            raise ValueError(f"Module '{mod.__name__}' must export callable '{fn_name}'.")
        sig = inspect.signature(render_fn)
        params = list(sig.parameters.values())
        expected = (
            ("slide", {Slide, "Slide"}),
            ("payload", {spec.payload_type, spec.payload_type.__name__}),
            ("box", {BoundingBox, "BoundingBox"}),
        )
        if (
            len(params) != len(expected)
            or any(
                p.name != exp_name
                or p.annotation not in exp_types
                or p.default is not inspect.Parameter.empty
                or p.kind
                not in (inspect.Parameter.POSITIONAL_OR_KEYWORD, inspect.Parameter.POSITIONAL_ONLY)
                for p, (exp_name, exp_types) in zip(params, expected, strict=True)
            )
            or sig.return_annotation not in (None, "None", type(None))
        ):
            raise TypeError(
                f"Renderer '{mod.__name__}.{fn_name}' must have signature "
                f"(slide: Slide, payload: {spec.payload_type.__name__}, box: BoundingBox) -> None."
            )
        dispatch_table[template_id] = render_fn
    return MappingProxyType(dispatch_table)


def _resolve_safe_asset_path(theme_name: str) -> Path | None:
    """Resolve and verify theme asset path ensuring strict containment within asset directories."""
    if not isinstance(theme_name, str) or not _THEME_NAME_RE.fullmatch(theme_name):
        return None
    env_dir = os.environ.get("SLIDE_ENGINE_ASSETS_DIR")
    search_dirs: tuple[Path, ...] = (
        *((Path(env_dir),) if env_dir else ()),
        Path("/app/assets"),
        Path("assets"),
        _REPO_ASSETS_DIR,
    )
    for raw_dir in search_dirs:
        try:
            base_dir = raw_dir.resolve()
            candidate = (base_dir / f"{theme_name}.pptx").resolve()
            if base_dir.is_dir() and candidate.parent == base_dir and candidate.is_file():
                return candidate
        except ValueError:
            continue
        except OSError as exc:
            raise MasterAssetError(
                f"Failed to access master asset '{theme_name}.pptx' in '{raw_dir}': {exc}"
            ) from exc
    return None


def _render_slide(
    prs: PresentationType,
    slide_def: SlideDefinition,
    dispatch_table: Mapping[str, RenderFunction],
) -> None:
    """Resolve layout, render standard header if applicable, and dispatch single or split panes."""
    if (primary_fn := dispatch_table.get(slide_def.template_id)) is None:
        raise ValueError(f"No renderer registered for '{slide_def.template_id}'.")
    right_fn: RenderFunction | None = None
    if slide_def.right_template_id is not None or slide_def.right_payload is not None:
        if (
            slide_def.right_template_id is None
            or slide_def.right_payload is None
            or (right_fn := dispatch_table.get(slide_def.right_template_id)) is None
        ):
            raise ValueError(
                f"Invalid split configuration or renderer for '{slide_def.right_template_id}'."
            )

    spec = get_template_registry().get(slide_def.template_id)
    slide = add_clean_slide(prs, spec.layout_type if spec else "body")
    body_box = (
        render_standard_header(slide, slide_def.title, slide_def.subtitle, slide_def.lead_text)
        if (spec is None or spec.renders_header)
        else SlideMaster.CONTENT_BOX
    )
    if right_fn is None:
        primary_fn(slide, slide_def.payload, body_box)
        return
    left_box, right_box = body_box.split_horizontal(slide_def.split_ratio)
    primary_fn(slide, slide_def.payload, left_box)
    right_fn(slide, slide_def.right_payload, right_box)


def generate_presentation(
    deck: PresentationDeck,
    dispatch_table: Mapping[str, RenderFunction] | None = None,
) -> tuple[PresentationType, dict[str, Any]]:
    """Generate a PowerPoint presentation deck from validated specification."""
    if not deck.slides:
        raise ValueError("PresentationDeck must contain at least one slide.")
    start_time = time.perf_counter()
    table = build_dynamic_dispatch_table() if dispatch_table is None else dispatch_table
    master_path = _resolve_safe_asset_path(deck.theme_name)
    prs = create_presentation(master_path)

    for slide_def in deck.slides:
        _render_slide(prs, slide_def, table)

    elapsed_ms = (time.perf_counter() - start_time) * 1000.0
    total_slides = len(deck.slides)
    return prs, {
        "event": "deck_generation_summary",
        "total_slides": total_slides,
        "rendered_slides": total_slides,
        "duration_ms": round(elapsed_ms, 2),
        "theme_name": deck.theme_name,
        "master_loaded": master_path is not None,
    }

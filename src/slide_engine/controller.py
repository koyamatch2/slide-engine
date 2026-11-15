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
from typing import TYPE_CHECKING, Any, Final, cast, get_args

from pptx import Presentation
from pptx.slide import Slide

from slide_engine.core_base import BoundingBox, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import (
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
if frozenset(LAYOUT_NAME_TARGETS) != frozenset(get_args(SlideLayoutType.__value__)) | {"blank"}:
    raise RuntimeError("LAYOUT_NAME_TARGETS must stay synchronized with SlideLayoutType.")

_FALLBACK_BLANK_INDEX: Final[int] = 6
_RENDER_FN_ARG_COUNT: Final[int] = 3
_SUBTITLE_SPACE_AFTER_PT: Final[float] = 2.0
_LEAD_BORDER_WIDTH_PT: Final[float] = 0.75
_MS_PER_SECOND: Final[float] = 1000.0
_REPO_ASSETS_DIR: Final[Path] = Path(__file__).resolve().parent.parent.parent / "assets"
_HEADER_BOX: Final[BoundingBox] = BoundingBox(
    SlideMaster.MARGIN_LEFT,
    SlideMaster.MARGIN_TOP,
    SlideMaster.CONTENT_BOX.width,
    SlideMaster.HEADER_HEIGHT,
)


class MasterAssetError(OSError):
    """Raised when a master presentation asset exists but fails to load or parse."""


def resolve_slide_layout(prs: PresentationType, slide_type: str) -> SlideLayout:
    """Resolve the appropriate master slide layout by name or fallback index."""
    if (targets := LAYOUT_NAME_TARGETS.get(slide_type)) is None:
        raise ValueError(f"Unknown slide_type: {slide_type!r}.")
    layouts = prs.slide_layouts
    if len(layouts) == 0:
        raise ValueError("Presentation contains zero slide layouts.")
    fallback = (
        0
        if slide_type == "cover" or len(layouts) <= _FALLBACK_BLANK_INDEX
        else _FALLBACK_BLANK_INDEX
    )
    return next(
        (lay for t in targets for lay in layouts if t in lay.name.lower()), layouts[fallback]
    )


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


def add_clean_slide(prs: PresentationType, slide_type: str = "blank") -> Slide:
    """Resolve layout, append a new slide, and purge default placeholder shapes."""
    slide: Slide = prs.slides.add_slide(resolve_slide_layout(prs, slide_type))
    ShapeBuilder.clean_slide_canvas(slide)
    return slide


def render_standard_header(
    slide: Slide, title: str | None, subtitle: str | None, lead_text: str | None
) -> BoundingBox:
    """Render standardized corporate slide header/lead text and return remaining body box."""
    sub = subtitle.upper() if subtitle else None
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        _HEADER_BOX,
        (
            ParagraphSpec(
                sub,
                SlideMaster.FONT_PT_SUBTITLE,
                "secondary",
                bold=True,
                space_after_pt=_SUBTITLE_SPACE_AFTER_PT,
            ),
            ParagraphSpec(
                title, SlideMaster.FONT_PT_SLIDE_TITLE, "primary", bold=True, max_lines=2
            ),
        ),
    )
    lead_box, body_box = SlideMaster.get_body_box_with_lead(bool(lead_text))
    if lead_text and lead_box is not None:
        lead_spec = ParagraphSpec(
            lead_text,
            SlideMaster.FONT_PT_LEAD,
            "secondary",
            bold=True,
            max_lines=1,
            is_heading=False,
        )
        ShapeBuilder.add_styled_card(
            slide, lead_box, (lead_spec,), border_width_pt=_LEAD_BORDER_WIDTH_PT
        )
    return body_box


def _validate_render_signature(
    render_fn: object, payload_type: type[Any], mod_name: str, fn_name: str
) -> RenderFunction:
    """Verify render function callable signature and annotations: (Slide, CoreXXPayload, BoundingBox) -> None."""
    if not callable(render_fn):
        raise ValueError(f"Module '{mod_name}' must export callable '{fn_name}'.")
    sig = inspect.signature(render_fn)
    params = list(sig.parameters.values())
    disallowed = (
        inspect.Parameter.VAR_POSITIONAL,
        inspect.Parameter.VAR_KEYWORD,
        inspect.Parameter.KEYWORD_ONLY,
    )
    if len(params) != _RENDER_FN_ARG_COUNT or any(p.kind in disallowed for p in params):
        raise ValueError(
            f"Render function '{mod_name}.{fn_name}' must accept 3 positional parameters."
        )
    expected_ann = (
        (Slide, "Slide"),
        (payload_type, payload_type.__name__),
        (BoundingBox, "BoundingBox"),
    )
    for param, allowed in zip(params, expected_ann, strict=True):
        if param.annotation not in allowed:
            raise ValueError(
                f"'{mod_name}.{fn_name}' parameter '{param.name}' must be annotated as {allowed[1]}."
            )
    if sig.return_annotation not in (None, type(None), "None"):
        raise ValueError(f"'{mod_name}.{fn_name}' must declare return annotation '-> None'.")
    return cast(RenderFunction, render_fn)


@cache
def build_dynamic_dispatch_table() -> Mapping[str, RenderFunction]:
    """Dynamically bind, verify, and cache render functions from registered template modules."""
    dispatch_table: dict[str, RenderFunction] = {}
    for template_id, spec in get_template_registry().items():
        mod = importlib.import_module(spec.payload_type.__module__)
        fn_name = mod.__name__.rpartition(".")[2]
        render_fn = getattr(mod, fn_name, None)
        dispatch_table[template_id] = _validate_render_signature(
            render_fn, spec.payload_type, mod.__name__, fn_name
        )
    return MappingProxyType(dispatch_table)


def _resolve_safe_asset_path(theme_name: str) -> Path | None:
    """Resolve and verify theme asset path ensuring strict containment within asset directories."""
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
        except OSError as exc:
            msg = f"Failed to access master asset '{theme_name}.pptx' in '{raw_dir}': {exc}"
            raise MasterAssetError(msg) from exc
    return None


def _render_slide(
    prs: PresentationType,
    slide_def: SlideDefinition,
    registry: Mapping[str, TemplateSpec],
    dispatch_table: Mapping[str, RenderFunction],
) -> None:
    """Resolve layout, render optional header, and dispatch pane render functions."""
    if (spec := registry.get(slide_def.template_id)) is None:
        raise ValueError(f"Unknown template_id: '{slide_def.template_id}'.")
    slide = add_clean_slide(prs, spec.layout_type)
    body_box = (
        render_standard_header(slide, slide_def.title, slide_def.subtitle, slide_def.lead_text)
        if spec.renders_header
        else SlideMaster.CONTENT_BOX
    )
    primary_fn = dispatch_table[slide_def.template_id]
    if slide_def.right_template_id is None:
        primary_fn(slide, slide_def.payload, body_box)
        return
    if slide_def.right_template_id not in registry:
        raise ValueError(f"Unknown right_template_id: '{slide_def.right_template_id}'.")
    left_box, right_box = body_box.split_horizontal()
    primary_fn(slide, slide_def.payload, left_box)
    dispatch_table[slide_def.right_template_id](slide, slide_def.right_payload, right_box)


def generate_presentation(deck: PresentationDeck) -> tuple[PresentationType, dict[str, Any]]:
    """Generate a PowerPoint presentation deck from validated specification."""
    if not deck.slides:
        raise ValueError("PresentationDeck must contain at least one slide.")
    start_time = time.perf_counter()
    dispatch_table = build_dynamic_dispatch_table()
    registry = get_template_registry()
    master_path = _resolve_safe_asset_path(deck.theme_name)
    prs = create_presentation(master_path)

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

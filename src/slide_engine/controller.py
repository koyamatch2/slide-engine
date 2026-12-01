"""Integration, deck schema, unified plugin loader, and orchestration layer."""

from __future__ import annotations

import importlib
import time
from collections.abc import Callable, Mapping
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import TYPE_CHECKING, Annotated, Any, Final, Literal, Self, TypedDict, cast

from pptx import Presentation
from pptx.enum.text import MSO_ANCHOR
from pptx.slide import Slide
from pptx.util import Inches, Length
from pydantic import (
    AfterValidator,
    Field,
    SerializeAsAny,
    ValidationInfo,
    ValidatorFunctionWrapHandler,
    field_validator,
    model_validator,
)

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableCell,
    TableCellStyle,
)
from slide_engine.models import (
    BasePayload,
    ImmutableSeq,
    SafeText,
    StrictModel,
    TemplateSpec,
    natural_sort_key,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = [
    "SPLIT_RATIO_WEIGHTS",
    "DeckGenerationSummary",
    "PresentationDeck",
    "RenderFunction",
    "SlideDefinition",
    "SplitRatio",
    "add_clean_slide",
    "build_dynamic_dispatch_table",
    "create_presentation",
    "generate_presentation",
    "get_template_registry",
    "render_standard_frame",
]

type RenderFunction = Callable[[Slide, BasePayload, BoundingBox], None]
type SplitRatio = Literal["50:50", "60:40", "40:60"]

_MAX_SLIDES_PER_DECK: Final[int] = 100
SPLIT_RATIO_WEIGHTS: Final[Mapping[SplitRatio, tuple[int, int]]] = MappingProxyType(
    {"50:50": (1, 1), "60:40": (3, 2), "40:60": (2, 3)}
)


def _validate_template_id(value: str) -> str:
    if value not in get_template_registry():
        raise ValueError(f"Unknown template_id: '{value}'.")
    return value


type TemplateId = Annotated[SafeText, AfterValidator(_validate_template_id)]


class SlideDefinition(StrictModel):
    """Complete specification for a single presentation slide."""

    template_id: TemplateId
    title: SafeText | None = Field(
        default=None,
        description="スライド主題タイトル (1行厳守、簡潔なトピック)",
    )
    lead: SafeText | None = Field(
        default=None,
        description="スライド結論・リード文 (2行以内、So What＋定量根拠)",
    )
    footnote: SafeText | None = Field(default=None, description="出典・注釈フッター (1行厳守)")
    takeaway: SafeText | None = Field(
        default=None,
        description="下段示唆・次アクション帯 (2行以内・leadの言い換え禁止)",
    )
    payload: SerializeAsAny[BasePayload]
    right_template_id: TemplateId | None = None
    right_payload: SerializeAsAny[BasePayload] | None = None
    split_ratio: SplitRatio | None = None

    @property
    def effective_split_ratio(self) -> SplitRatio:
        """Return explicit split_ratio or default '50:50' for split slides."""
        return "50:50" if self.split_ratio is None else self.split_ratio

    @field_validator("payload", "right_payload", mode="wrap")
    @classmethod
    def _coerce_pane_payload(
        cls, value: Any, handler: ValidatorFunctionWrapHandler, info: ValidationInfo
    ) -> Any:
        """Validate pane payload against its registered schema while forwarding context."""
        if value is None:
            return handler(None)
        tid_key = "template_id" if info.field_name == "payload" else "right_template_id"
        if (tid := info.data.get(tid_key)) is None or (
            spec := get_template_registry().get(tid)
        ) is None:
            return value
        if isinstance(value, spec.payload_type):
            return value
        return spec.payload_type.model_validate(value, context=info.context)

    @model_validator(mode="after")
    def _validate_slide_layout(self) -> Self:
        """Enforce header requirements/suppression, paired split fields, and split ratio contracts."""
        registry = get_template_registry()
        renders_header = registry[self.template_id].renders_header
        if not renders_header and any(
            v is not None for v in (self.title, self.lead, self.footnote, self.takeaway)
        ):
            raise ValueError(f"Template '{self.template_id}' forbids title/lead/footnote/takeaway.")
        if renders_header and (self.title is None or self.lead is None):
            raise ValueError(f"Template '{self.template_id}' requires both 'title' and 'lead'.")
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError("'right_template_id' and 'right_payload' must be paired.")
        if self.right_template_id is None or self.right_payload is None:
            if self.split_ratio is not None:
                raise ValueError("Single-pane slide forbids 'split_ratio'.")
            return self
        for tid in (self.template_id, self.right_template_id):
            if not registry[tid].supports_split:
                raise ValueError(f"Template '{tid}' does not support horizontal split.")
        ratio = self.effective_split_ratio
        narrow_tid = {"60:40": self.right_template_id, "40:60": self.template_id}.get(ratio)
        if narrow_tid is not None and not registry[narrow_tid].supports_narrow_pane:
            raise ValueError(f"Template '{narrow_tid}' does not support narrow 40% pane ({ratio}).")
        self.payload.validate_split_payload()
        self.right_payload.validate_split_payload()
        return self

    @model_validator(mode="after")
    def _validate_takeaway_support(self) -> Self:
        """Ensure optional takeaway band is only used with takeaway-capable templates."""
        if self.takeaway is None:
            return self
        registry = get_template_registry()
        for tid in (self.template_id, self.right_template_id):
            if tid is not None and not registry[tid].supports_takeaway:
                raise ValueError(f"Template '{tid}' does not support 'takeaway' band.")
        return self


class PresentationDeck(StrictModel):
    """Root model for an entire presentation deck."""

    slides: ImmutableSeq[SlideDefinition] = Field(min_length=1, max_length=_MAX_SLIDES_PER_DECK)


def _load_plugin_module(file_path: Path, suffix: str) -> tuple[str, TemplateSpec, RenderFunction]:
    mod_name = f"slide_engine.{file_path.stem}"
    try:
        mod = importlib.import_module(mod_name)
    except Exception as exc:
        raise RuntimeError(f"Failed to import template module '{mod_name}': {exc}") from exc
    spec = vars(mod).get("SPEC")
    if not isinstance(spec, TemplateSpec):
        raise RuntimeError(f"Module '{mod_name}' must export 'SPEC' as a TemplateSpec instance.")
    if spec.payload_type.__module__ != mod.__name__:
        raise RuntimeError(
            f"Template '{mod_name}' SPEC.payload_type must be defined inside '{mod_name}'."
        )
    fn_name = f"render_core_{suffix}"
    render_fn = vars(mod).get(fn_name)
    if not callable(render_fn):
        raise RuntimeError(f"Module '{mod_name}' must export callable '{fn_name}'.")
    return f"CORE-{suffix}", spec, cast(RenderFunction, render_fn)


@cache
def _load_plugins() -> tuple[Mapping[str, TemplateSpec], Mapping[str, RenderFunction]]:
    """Lazily discover, verify, and cache immutable template specs and render callables."""
    candidates: list[tuple[Path, str]] = []
    seen_nums: dict[int, Path] = {}
    for file_path in sorted(
        Path(__file__).resolve().parent.glob("render_core_*.py"),
        key=lambda p: (natural_sort_key(p), p.name),
    ):
        suffix = file_path.stem.removeprefix("render_core_")
        if not (suffix.isascii() and suffix.isdigit()) or int(suffix) <= 0:
            raise RuntimeError(
                f"Invalid template module filename '{file_path.name}': expected positive numeric suffix."
            )
        num_id = int(suffix)
        if num_id in seen_nums:
            raise RuntimeError(
                f"Duplicate numeric template ID {num_id}: '{seen_nums[num_id].name}' and '{file_path.name}'."
            )
        seen_nums[num_id] = file_path
        candidates.append((file_path, suffix))
    if not candidates:
        raise RuntimeError("No template plugins (render_core_*.py) discovered.")
    registry: dict[str, TemplateSpec] = {}
    dispatch_table: dict[str, RenderFunction] = {}
    for file_path, suffix in candidates:
        tid, spec, render_fn = _load_plugin_module(file_path, suffix)
        registry[tid] = spec
        dispatch_table[tid] = render_fn
    return MappingProxyType(registry), MappingProxyType(dispatch_table)


def get_template_registry() -> Mapping[str, TemplateSpec]:
    """Return immutable mapping of discovered template specifications."""
    return _load_plugins()[0]


def build_dynamic_dispatch_table() -> Mapping[str, RenderFunction]:
    """Return immutable mapping of discovered template render callables."""
    return _load_plugins()[1]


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
    body_box, takeaway_box = SlideMaster.TAKEAWAY_CONTENT_BOX, SlideMaster.TAKEAWAY_BOX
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

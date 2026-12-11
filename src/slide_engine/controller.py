"""Integration, deck schema, unified plugin loader, and orchestration layer."""

from __future__ import annotations

import argparse
import importlib
import time
import traceback
from collections.abc import Callable, Mapping
from functools import cache
from pathlib import Path
from types import MappingProxyType
from typing import (
    TYPE_CHECKING,
    Annotated,
    Any,
    BinaryIO,
    Final,
    Literal,
    NoReturn,
    Self,
    TypedDict,
    cast,
)

from pptx.enum.text import MSO_ANCHOR
from pptx.slide import Slide
from pptx.util import Length
from pydantic import (
    AfterValidator,
    Field,
    SerializeAsAny,
    ValidationError,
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
    add_clean_slide,
    create_presentation,
    set_first_slide_number,
)
from slide_engine.models import (
    BasePayload,
    ImmutableSeq,
    NotesText,
    SafeText,
    StrictModel,
    TemplateSpec,
    discover_core_files,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = [
    "MAX_INPUT_BYTES",
    "SPLIT_RATIO_WEIGHTS",
    "CliUsageError",
    "DeckGenerationSummary",
    "InputSizeError",
    "PresentationDeck",
    "RenderFunction",
    "SlideDefinition",
    "SplitRatio",
    "StrictArgumentParser",
    "build_dynamic_dispatch_table",
    "format_deck_load_error",
    "format_engine_error",
    "generate_presentation",
    "get_template_registry",
    "load_deck_bounded",
    "render_standard_frame",
]

type RenderFunction = Callable[[Slide, BasePayload, BoundingBox], None]
type SplitRatio = Literal["50:50", "60:40", "40:60"]

MAX_INPUT_BYTES: Final[int] = 10 * 1024 * 1024
_MAX_SLIDES_PER_DECK: Final[int] = 100
SPLIT_RATIO_WEIGHTS: Final[Mapping[SplitRatio, tuple[int, int]]] = MappingProxyType(
    {"50:50": (1, 1), "60:40": (3, 2), "40:60": (2, 3)}
)


class InputSizeError(ValueError):
    """Raised when raw JSON deck input exceeds MAX_INPUT_BYTES prior to parsing."""


class CliUsageError(Exception):
    """Raised when CLI arguments fail parsing so usage errors map to exit code 1."""


class StrictArgumentParser(argparse.ArgumentParser):
    """ArgumentParser subclass routing parse errors to CliUsageError instead of exit code 2."""

    def error(self, message: str) -> NoReturn:
        raise CliUsageError(message)


def format_engine_error(exc: Exception) -> tuple[int, dict[str, Any]]:
    """Format an unexpected engine exception as an exit-code 2 JSON telemetry payload."""
    return 2, {
        "event": "fatal_engine_error",
        "error_type": type(exc).__name__,
        "message": str(exc),
        "traceback": "".join(traceback.format_exception(exc)),
    }


def format_deck_load_error(
    exc: Exception, *, include_stage: bool = False
) -> tuple[int, dict[str, Any]]:
    """Map deck loading/validation exceptions to deterministic exit codes and JSON telemetry."""
    if isinstance(exc, OSError):
        payload: dict[str, Any] = {
            "event": "io_error",
            "error_type": type(exc).__name__,
            "message": str(exc),
        }
        if include_stage:
            payload["stage"] = "input"
        return 3, payload
    if isinstance(exc, InputSizeError):
        return 1, {
            "event": "input_size_error",
            "max_bytes": MAX_INPUT_BYTES,
            "message": str(exc),
        }
    if isinstance(exc, ValidationError):
        return 1, {
            "event": "validation_error",
            "errors": exc.errors(include_url=False, include_context=False, include_input=False),
        }
    return format_engine_error(exc)


def _validate_template_id(value: str) -> str:
    if value not in get_template_registry():
        raise ValueError(f"Unknown template_id: '{value}'.")
    return value


type TemplateId = Annotated[SafeText, AfterValidator(_validate_template_id)]


class SlideDefinition(StrictModel):
    """Complete specification for a single presentation slide."""

    template_id: TemplateId = Field(description="単体または左ペインのテンプレートID (例: CORE-30)")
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
    notes: NotesText | None = Field(
        default=None,
        description="発表者ノート・口頭スクリプト・前提条件補足 (複数段落可・最大4,000字・スライド面非描画)",
    )
    payload: SerializeAsAny[BasePayload] = Field(
        description="template_id に対応するテンプレート固有ペイロード",
    )
    right_template_id: TemplateId | None = Field(
        default=None,
        description="左右分割時の右ペイン用テンプレートID (right_payload とペア指定必須)",
    )
    right_payload: SerializeAsAny[BasePayload] | None = Field(
        default=None,
        description="左右分割時の右ペイン用ペイロード (right_template_id とペア指定必須)",
    )
    split_ratio: SplitRatio | None = Field(
        default=None,
        description="左右分割比率 (左右分割時のみ指定可: 50:50 / 60:40 / 40:60、単体時は指定禁止)",
    )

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
        return (
            value
            if isinstance(value, spec.payload_type)
            else spec.payload_type.model_validate(value, context=info.context)
        )

    @model_validator(mode="after")
    def _validate_split_contract(self) -> Self:
        """Enforce paired split fields, split ratio rules, and split-pane payload constraints."""
        if (self.right_template_id is None) != (self.right_payload is None):
            raise ValueError("'right_template_id' and 'right_payload' must be paired.")
        if self.right_template_id is None or self.right_payload is None:
            if self.split_ratio is not None:
                raise ValueError("Single-pane slide forbids 'split_ratio'.")
            return self
        registry = get_template_registry()
        for tid in (self.template_id, self.right_template_id):
            if not registry[tid].supports_split:
                raise ValueError(f"Template '{tid}' does not support horizontal split.")
        ratio: SplitRatio = self.split_ratio or "50:50"
        narrow_tid = {"60:40": self.right_template_id, "40:60": self.template_id}.get(ratio)
        if narrow_tid is not None and not registry[narrow_tid].supports_narrow_pane:
            raise ValueError(f"Template '{narrow_tid}' does not support narrow 40% pane ({ratio}).")
        self.payload.validate_split_payload()
        self.right_payload.validate_split_payload()
        return self

    @model_validator(mode="after")
    def _validate_frame_contract(self) -> Self:
        """Enforce header requirements/suppression and optional takeaway band capability."""
        registry = get_template_registry()
        if not registry[self.template_id].renders_header:
            if (self.title, self.lead, self.footnote, self.takeaway) != (None, None, None, None):
                raise ValueError(
                    f"Template '{self.template_id}' forbids title/lead/footnote/takeaway."
                )
            return self
        if self.title is None or self.lead is None:
            raise ValueError(f"Template '{self.template_id}' requires both 'title' and 'lead'.")
        if self.takeaway is not None:
            for tid in (self.template_id, self.right_template_id):
                if tid is not None and not registry[tid].supports_takeaway:
                    raise ValueError(f"Template '{tid}' does not support 'takeaway' band.")
        return self


class PresentationDeck(StrictModel):
    """Root model for an entire presentation deck."""

    slides: ImmutableSeq[SlideDefinition] = Field(min_length=1, max_length=_MAX_SLIDES_PER_DECK)


def _read_bounded_bytes(stream: BinaryIO, max_bytes: int) -> bytes:
    """Read at most max_bytes from a binary stream, raising InputSizeError on overflow."""
    chunks: list[bytes] = []
    remaining = max_bytes + 1
    while remaining > 0:
        chunk = stream.read(remaining)
        if not chunk:
            break
        chunks.append(chunk)
        remaining -= len(chunk)
    data = b"".join(chunks)
    if len(data) > max_bytes:
        raise InputSizeError(f"Input exceeds maximum allowed size of {max_bytes} bytes.")
    return data


def load_deck_bounded(
    source: Path | BinaryIO, *, max_bytes: int = MAX_INPUT_BYTES
) -> PresentationDeck:
    """Read bounded UTF-8 JSON bytes from a file path or binary stream and validate deck."""
    if isinstance(source, Path):
        with source.open("rb") as fh:
            raw_bytes = _read_bounded_bytes(fh, max_bytes)
    else:
        raw_bytes = _read_bounded_bytes(source, max_bytes)
    return PresentationDeck.model_validate_json(raw_bytes)


@cache
def _load_plugins() -> tuple[Mapping[str, TemplateSpec], Mapping[str, RenderFunction]]:
    """Lazily discover, verify, and cache immutable template specs and render callables."""
    try:
        plugin_files = discover_core_files(
            Path(__file__).resolve().parent.glob("render_core_*.py"), prefix="render_core_"
        )
    except ValueError as exc:
        raise RuntimeError(str(exc)) from exc
    registry: dict[str, TemplateSpec] = {}
    dispatch_table: dict[str, RenderFunction] = {}
    for tid, file_path in plugin_files.items():
        suffix = tid.removeprefix("CORE-")
        mod_name = f"slide_engine.{file_path.stem}"
        try:
            mod = importlib.import_module(mod_name)
        except Exception as exc:
            raise RuntimeError(f"Failed to import template module '{mod_name}': {exc}") from exc
        if not isinstance(spec := vars(mod).get("SPEC"), TemplateSpec):
            raise RuntimeError(f"Module '{mod_name}' must export 'SPEC' as a TemplateSpec.")
        if spec.payload_type.__module__ != mod.__name__:
            raise RuntimeError(
                f"Template '{mod_name}' SPEC.payload_type must be defined inside '{mod_name}'."
            )
        if not callable(render_fn := vars(mod).get(f"render_core_{suffix}")):
            raise RuntimeError(f"Module '{mod_name}' must export callable 'render_core_{suffix}'.")
        registry[tid] = spec
        dispatch_table[tid] = cast(RenderFunction, render_fn)
    if not registry:
        raise RuntimeError("No template plugins (render_core_*.py) discovered.")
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


_MS_PER_SECOND: Final[float] = 1000.0
_TAKEAWAY_COL_WIDTHS: Final[tuple[Length, Length]] = (
    SlideMaster.ACCENT_BAR_WIDTH,
    Length(SlideMaster.TAKEAWAY_BOX.width - SlideMaster.ACCENT_BAR_WIDTH),
)
_TAKEAWAY_ACCENT_CELL: Final[TableCell] = TableCell(
    (), TableCellStyle(bg_color="primary", pad_x=Length(0), pad_y=Length(0))
)
_TAKEAWAY_TEXT_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="highlight_bg",
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)


def render_standard_frame(
    slide: Slide,
    title: str,
    lead: str,
    footnote: str | None = None,
    *,
    takeaway: str | None = None,
) -> BoundingBox:
    """Render header, page number, optional footer, and optional takeaway band; return body box."""
    for name, val, optional in (
        ("title", title, False),
        ("lead", lead, False),
        ("footnote", footnote, True),
        ("takeaway", takeaway, True),
    ):
        if not ((optional and val is None) or (isinstance(val, str) and bool(val.strip()))):
            raise ValueError(f"Standard frame '{name}' must be a non-empty string.")
    ShapeBuilder.add_textbox(
        slide,
        SlideMaster.HEADER_BOX,
        (
            ParagraphSpec(
                title,
                SlideMaster.FONT_PT_SLIDE_TITLE,
                "primary",
                bold=True,
                space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                is_heading=True,
            ),
            ParagraphSpec(lead, SlideMaster.FONT_PT_LEAD, max_lines=2),
        ),
        vertical_anchor=MSO_ANCHOR.TOP,
    )
    if footnote is not None:
        ShapeBuilder.add_textbox(
            slide,
            SlideMaster.FOOTNOTE_BOX,
            ParagraphSpec(footnote, SlideMaster.FONT_PT_CAPTION, "text_muted", max_lines=1),
        )
    ShapeBuilder.add_slide_number(slide, SlideMaster.PAGE_NUMBER_BOX)
    if takeaway is None:
        return SlideMaster.CONTENT_BOX
    ShapeBuilder.add_table(
        slide,
        SlideMaster.TAKEAWAY_BOX,
        (
            (
                _TAKEAWAY_ACCENT_CELL,
                TableCell(
                    (ParagraphSpec(takeaway, bold_lead_in=True, max_lines=2),), _TAKEAWAY_TEXT_STYLE
                ),
            ),
        ),
        col_widths=_TAKEAWAY_COL_WIDTHS,
        row_heights=(SlideMaster.TAKEAWAY_BOX.height,),
    )
    return SlideMaster.TAKEAWAY_CONTENT_BOX


def generate_presentation(deck: PresentationDeck) -> tuple[PresentationType, DeckGenerationSummary]:
    """Generate a PowerPoint presentation deck from validated specification."""
    start_time = time.perf_counter()
    registry, dispatch = _load_plugins()
    prs = create_presentation()
    if registry[deck.slides[0].template_id].layout_type == "cover":
        set_first_slide_number(prs, 0)

    for s in deck.slides:
        slide = add_clean_slide(prs)
        body_box = (
            render_standard_frame(
                slide, s.title or "", s.lead or "", s.footnote, takeaway=s.takeaway
            )
            if registry[s.template_id].renders_header
            else SlideMaster.FULL_CONTENT_BOX
        )
        if s.right_template_id is None or s.right_payload is None:
            dispatch[s.template_id](slide, s.payload, body_box)
        else:
            left_box, right_box = body_box.split_horizontal_weights(
                SPLIT_RATIO_WEIGHTS[s.split_ratio or "50:50"], SlideMaster.SPLIT_GAP
            )
            dispatch[s.template_id](slide, s.payload, left_box)
            dispatch[s.right_template_id](slide, s.right_payload, right_box)
        if s.notes is not None:
            ShapeBuilder.set_speaker_notes(slide, s.notes)

    total_slides = len(deck.slides)
    return prs, {
        "event": "deck_generation_summary",
        "total_slides": total_slides,
        "rendered_slides": total_slides,
        "duration_ms": round((time.perf_counter() - start_time) * _MS_PER_SECOND, 2),
    }

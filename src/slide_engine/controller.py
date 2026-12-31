"""Integration, deck schema, unified plugin loader, and orchestration layer."""

from __future__ import annotations

import importlib
import inspect
import io
import re
import time
from collections.abc import Callable, Iterable, Mapping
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
    Self,
    TypedDict,
    cast,
)

from pptx.slide import Slide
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
    ShapeBuilder,
    SlideMaster,
    add_clean_slide,
    create_presentation,
    render_standard_frame,
)
from slide_engine.models import (
    BasePayload,
    ImmutableSeq,
    NotesText,
    SafeText,
    StrictModel,
    TemplateSpec,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

__all__ = [
    "MAX_INPUT_BYTES",
    "SPLIT_RATIO_WEIGHTS",
    "DeckGenerationSummary",
    "InputSizeError",
    "PresentationDeck",
    "SlideDefinition",
    "SplitRatio",
    "build_dynamic_dispatch_table",
    "discover_core_files",
    "generate_presentation",
    "get_template_registry",
    "load_deck_bounded",
    "natural_sort_key",
    "serialize_presentation_bytes",
    "split_pane_boxes",
]

type RenderFunction = Callable[[Slide, BasePayload, BoundingBox], None]
type SplitRatio = Literal["50:50", "60:40", "40:60"]

MAX_INPUT_BYTES: Final[int] = 10 * 1024 * 1024
_READ_CHUNK_BYTES: Final[int] = 64 * 1024
_MAX_SLIDES_PER_DECK: Final[int] = 100
SPLIT_RATIO_WEIGHTS: Final[Mapping[SplitRatio, tuple[int, int]]] = MappingProxyType(
    {"50:50": (1, 1), "60:40": (3, 2), "40:60": (2, 3)}
)


def split_pane_boxes(
    body_box: BoundingBox, ratio: SplitRatio = "50:50"
) -> tuple[BoundingBox, BoundingBox]:
    """Split a body bounding box horizontally into left and right panes."""
    if not isinstance(body_box, BoundingBox):
        raise ValueError(f"Invalid body_box: {body_box!r}.")
    if ratio not in SPLIT_RATIO_WEIGHTS:
        raise ValueError(f"Unsupported split ratio: {ratio!r}.")
    left_box, right_box = body_box.split_horizontal_weights(
        SPLIT_RATIO_WEIGHTS[ratio], SlideMaster.SPLIT_GAP
    )
    return left_box, right_box


class InputSizeError(ValueError):
    """Raised when raw JSON deck input exceeds the configured byte limit prior to parsing."""

    def __init__(self, message: str, *, max_bytes: int = MAX_INPUT_BYTES) -> None:
        super().__init__(message)
        self.max_bytes: int = max_bytes


def serialize_presentation_bytes(prs: PresentationType) -> bytes:
    """Serialize an in-memory Presentation to raw .pptx bytes."""
    buffer = io.BytesIO()
    prs.save(buffer)
    return buffer.getvalue()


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
        """Validate pane payload against its preceding template_id schema while forwarding context."""
        if value is None:
            return handler(None)
        tid_key = "template_id" if info.field_name == "payload" else "right_template_id"
        if (tid := info.data.get(tid_key)) is None or (
            spec := get_template_registry().get(tid)
        ) is None:
            if isinstance(value, (Mapping, BasePayload)):
                # Suppress secondary extra_forbidden errors when template_id is invalid or omitted.
                return BasePayload()
            return handler(value)
        if isinstance(value, spec.payload_type) and info.context is None:
            return value
        raw_payload = (
            value.model_dump(mode="python") if isinstance(value, spec.payload_type) else value
        )
        return spec.payload_type.model_validate(raw_payload, context=info.context)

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
        for pane_label, tid, payload in (
            ("Left", self.template_id, self.payload),
            ("Right", self.right_template_id, self.right_payload),
        ):
            try:
                payload.validate_split_payload()
            except ValueError as exc:
                raise ValueError(f"{pane_label} pane ({tid}): {exc}") from exc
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
    if max_bytes <= 0:
        raise ValueError(f"max_bytes must be positive, got {max_bytes}.")
    buf = bytearray()
    remaining = max_bytes + 1
    while remaining > 0:
        chunk = stream.read(min(_READ_CHUNK_BYTES, remaining))
        if not chunk:
            break
        buf.extend(chunk)
        remaining -= len(chunk)
    if len(buf) > max_bytes:
        raise InputSizeError(
            f"Input exceeds maximum allowed size of {max_bytes} bytes.",
            max_bytes=max_bytes,
        )
    return bytes(buf)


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


_DIGITS_RE: Final[re.Pattern[str]] = re.compile(r"(\d+)")


def natural_sort_key(value: object) -> tuple[tuple[int, int, str], ...]:
    """Return natural sort key ordering numeric segments numerically (e.g., CORE-2 < CORE-10)."""
    return tuple(
        (0, int(part), "") if part.isdigit() else (1, 0, part.lower())
        for part in _DIGITS_RE.split(str(value))
        if part
    )


def discover_core_files(paths: Iterable[Path], *, prefix: str) -> dict[str, Path]:
    """Sort numbered template files, validate positive numeric IDs, and reject numeric duplicates."""
    seen_nums: dict[int, str] = {}
    discovered: dict[str, Path] = {}
    for file_path in sorted(paths, key=lambda p: (natural_sort_key(p.name), p.name)):
        suffix = file_path.stem.removeprefix(prefix)
        if (
            not file_path.stem.startswith(prefix)
            or not (suffix.isascii() and suffix.isdigit())
            or (num_id := int(suffix)) <= 0
        ):
            raise ValueError(
                f"Invalid filename '{file_path.name}': expected '{prefix}<id>' with positive numeric ID."
            )
        if prev_name := seen_nums.get(num_id):
            raise ValueError(
                f"Duplicate numeric ID {num_id}: '{prev_name}' and '{file_path.name}'."
            )
        seen_nums[num_id] = file_path.name
        discovered[f"CORE-{suffix}"] = file_path
    return discovered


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
        try:
            inspect.signature(render_fn).bind(None, None, None)
        except (TypeError, ValueError) as exc:
            raise RuntimeError(
                f"Module '{mod_name}' callable 'render_core_{suffix}' must accept (slide, payload, box)."
            ) from exc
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
    duration_ms: float


_MS_PER_SECOND: Final[float] = 1000.0


def generate_presentation(deck: PresentationDeck) -> tuple[PresentationType, DeckGenerationSummary]:
    """Generate a PowerPoint presentation deck from validated specification."""
    start_time = time.perf_counter()
    registry, dispatch = _load_plugins()
    # Cover slide occupies page 0 so the first content slide starts at page 1.
    first_num = 0 if registry[deck.slides[0].template_id].layout_type == "cover" else None
    prs = create_presentation(first_slide_number=first_num)

    for idx, s in enumerate(deck.slides):
        slide = add_clean_slide(prs)
        pane = "frame"
        tid = s.template_id
        try:
            if registry[tid].renders_header:
                assert s.title is not None and s.lead is not None
                body_box = render_standard_frame(
                    slide, s.title, s.lead, s.footnote, takeaway=s.takeaway
                )
            else:
                body_box = SlideMaster.FULL_CONTENT_BOX
            pane = "left"
            if s.right_template_id is None or s.right_payload is None:
                dispatch[tid](slide, s.payload, body_box)
            else:
                left_box, right_box = split_pane_boxes(body_box, s.split_ratio or "50:50")
                dispatch[tid](slide, s.payload, left_box)
                pane = "right"
                tid = s.right_template_id
                dispatch[tid](slide, s.right_payload, right_box)
            if s.notes is not None:
                pane = "notes"
                tid = s.template_id
                ShapeBuilder.set_speaker_notes(slide, s.notes)
        except Exception as exc:
            exc.add_note(f"Slide {idx} ({pane}, {tid})")
            raise

    return prs, {
        "event": "deck_generation_summary",
        "total_slides": len(deck.slides),
        "duration_ms": round((time.perf_counter() - start_time) * _MS_PER_SECOND, 2),
    }

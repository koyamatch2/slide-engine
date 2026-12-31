"""Pure in-memory layout capacity calculation and pre-flight auditing subsystem."""

from __future__ import annotations

import math
import re
import types
import unicodedata
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, replace
from functools import cache
from types import MappingProxyType
from typing import (
    Annotated,
    Any,
    Final,
    Literal,
    TypeAliasType,
    Union,
    get_args,
    get_origin,
)

from pydantic import BaseModel

from slide_engine.controller import (
    PresentationDeck,
    SlideDefinition,
    SplitRatio,
    build_dynamic_dispatch_table,
    get_template_registry,
    split_pane_boxes,
)
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    SlideMaster,
    add_clean_slide,
    create_presentation,
    observe_layout,
    render_standard_frame,
)
from slide_engine.models import (
    ASCII_PRINTABLE_PATTERN,
    BasePayload,
    Quota,
    StrictModel,
    TemplateSpec,
)

__all__ = [
    "BODY_SAFETY",
    "HEADING_SAFETY",
    "WIDE_EAW_CLASSES",
    "ZERO_WIDTH_CATEGORIES",
    "DeckAuditResult",
    "FieldCapacity",
    "FieldLimit",
    "LayoutMode",
    "LintIssue",
    "audit_deck",
    "calculate_template_limits",
    "exceeds_limit",
    "extract_field_metadata",
    "measure_text",
    "modes_for_spec",
    "observe_header_limits",
    "slide_pane_modes",
    "strip_field_indices",
    "text_width_em",
    "walk_payload_strings",
]

type LayoutMode = Literal["single", "split_wide", "split_half", "split_narrow"]
type WidthUnit = Literal["em", "char"]

HEADING_SAFETY: Final[float] = 0.90
BODY_SAFETY: Final[float] = 0.80
WIDE_EAW_CLASSES: Final[frozenset[str]] = frozenset({"W", "F", "A"})
ZERO_WIDTH_CATEGORIES: Final[frozenset[str]] = frozenset({"Mn", "Me", "Cf"})

_FIELD_MARKER_RE: Final[re.Pattern[str]] = re.compile(
    r"__FIELD:([0-9A-F]+)(?::[0-9A-F]+)?__", re.IGNORECASE
)
_HEIGHT_TOL_PT: Final[float] = 1e-6
_WIDTH_TOL: Final[float] = 1e-6
_MIN_OVER_DISPLAY: Final[float] = 0.1
_MIN_OVER_FILL_RATIO: Final[float] = 1.01
_MIN_WRAP_DEDUCT_CAPACITY: Final[int] = 2
_FIELD_INDEX_RE: Final[re.Pattern[str]] = re.compile(r"\[\d+\]")


def strip_field_indices(field_path: str) -> str:
    """Remove list index brackets (e.g., '[0]') from an indexed field path."""
    return _FIELD_INDEX_RE.sub("", field_path)


_MODE_SPLITS: Final[Mapping[LayoutMode, tuple[SplitRatio, int] | None]] = MappingProxyType(
    {
        "single": None,
        "split_wide": ("60:40", 0),
        "split_half": ("50:50", 1),
        "split_narrow": ("60:40", 1),
    }
)
_SPLIT_PANE_MODES: Final[Mapping[SplitRatio, tuple[LayoutMode, LayoutMode]]] = MappingProxyType(
    {
        "50:50": ("split_half", "split_half"),
        "60:40": ("split_wide", "split_narrow"),
        "40:60": ("split_narrow", "split_wide"),
    }
)


def slide_pane_modes(slide: SlideDefinition) -> tuple[LayoutMode, LayoutMode | None]:
    """Resolve effective LayoutMode for left and optional right panes of a SlideDefinition."""
    if slide.right_template_id is None:
        return ("single", None)
    return _SPLIT_PANE_MODES[slide.split_ratio or "50:50"]


def modes_for_spec(spec: TemplateSpec) -> tuple[LayoutMode, ...]:
    """Return supported reverse-calculation layout modes for a template specification."""
    if not spec.supports_split:
        return ("single",)
    if spec.supports_narrow_pane:
        return ("single", "split_wide", "split_half", "split_narrow")
    return ("single", "split_wide", "split_half")


def _pane_box(
    spec: TemplateSpec, layout_mode: LayoutMode, *, with_takeaway: bool = False
) -> BoundingBox:
    """Return the canonical bounding box for a template and layout mode."""
    base_box = (
        SlideMaster.TAKEAWAY_CONTENT_BOX
        if with_takeaway
        else (SlideMaster.CONTENT_BOX if spec.renders_header else SlideMaster.FULL_CONTENT_BOX)
    )
    if (split_cfg := _MODE_SPLITS[layout_mode]) is None:
        return base_box
    return split_pane_boxes(base_box, split_cfg[0])[split_cfg[1]]


@dataclass(frozen=True, slots=True, kw_only=True)
class FieldMeta:
    """Field metadata extracted from Pydantic models for capacity calculations."""

    description: str = ""
    quota: int | None = None
    is_text: bool = False
    ascii_only: bool = False


@dataclass(frozen=True, slots=True, kw_only=True)
class FieldLimit:
    """Calculated character limits and typography metadata for a payload field."""

    field_path: str
    template_id: str
    layout_mode: LayoutMode
    font_pt: float
    max_chars: int
    rec_chars: int
    is_heading: bool
    unit: WidthUnit = "em"
    notes: str = ""


class FieldCapacity(StrictModel):
    """Capacity and fill-ratio feedback for a single text field from pre-flight auditing."""

    slide_index: int
    pane: Literal["frame", "left", "right"]
    template_id: str
    layout_mode: LayoutMode
    field_path: str
    unit: WidthUnit
    used: float
    rec_chars: int
    headroom: float
    fill_ratio: float
    status: Literal["ok", "over"]


class LintIssue(StrictModel):
    """Single non-fatal aesthetic or density lint finding from pre-flight auditing."""

    slide_index: int
    pane: Literal["left", "right"]
    template_id: str
    layout_mode: LayoutMode
    message: str


class DeckAuditResult(StrictModel):
    """Complete pre-flight audit result combining capacity telemetry and lint issues."""

    fields: tuple[FieldCapacity, ...]
    lint_issues: tuple[LintIssue, ...]

    @property
    def over_budget_count(self) -> int:
        """Return number of text fields exceeding their recommended capacity."""
        return sum(1 for f in self.fields if f.status == "over")

    @property
    def lint_issue_count(self) -> int:
        """Return number of non-fatal aesthetic/density lint issues."""
        return len(self.lint_issues)

    @property
    def is_ok(self) -> bool:
        """Return True when all fields are within budget and no lint issues exist."""
        return self.over_budget_count == 0 and self.lint_issue_count == 0

    @property
    def status(self) -> Literal["ok", "over_budget", "lint_warning", "issues_found"]:
        """Return canonical status label summarizing capacity and lint findings."""
        if self.is_ok:
            return "ok"
        if self.over_budget_count > 0 and self.lint_issue_count > 0:
            return "issues_found"
        return "over_budget" if self.over_budget_count > 0 else "lint_warning"


def text_width_em(text: str) -> float:
    """Measure effective text width in full-width em units (NFC; W/F/A=1.0, Mn/Me/Cf=0.0, others=0.6)."""
    if not isinstance(text, str):
        raise ValueError(f"Expected str, got {type(text).__name__}.")
    normalized = unicodedata.normalize("NFC", text)
    return sum(
        0.0
        if unicodedata.category(ch) in ZERO_WIDTH_CATEGORIES
        else (
            1.0
            if unicodedata.east_asian_width(ch) in WIDE_EAW_CLASSES
            else SlideMaster.FONT_WIDTH_RATIO_SECONDARY
        )
        for ch in normalized
    )


def measure_text(text: str, unit: WidthUnit = "em") -> float:
    """Measure text consumption in either em units or raw ASCII character count."""
    if unit == "em":
        return text_width_em(text)
    if unit == "char":
        if not isinstance(text, str):
            raise ValueError(f"Expected str, got {type(text).__name__}.")
        return float(len(text))
    raise ValueError(f"Unsupported width unit: {unit!r} (expected 'em' or 'char').")


def exceeds_limit(used: float, rec_chars: int) -> bool:
    """Return True when measured text consumption exceeds rec_chars beyond float tolerance."""
    return used > rec_chars + _WIDTH_TOL


def _unwrap_field_type(ann: Any) -> tuple[Any, bool]:
    ascii_flag = False
    while True:
        origin = get_origin(ann)
        if isinstance(ann, TypeAliasType):
            ann = ann.__value__
        elif isinstance(origin, TypeAliasType):
            ann = origin.__value__[get_args(ann)]
        elif origin is Annotated:
            args = get_args(ann)
            ascii_flag |= any(
                getattr(m, "pattern", None) == ASCII_PRINTABLE_PATTERN for m in args[1:]
            )
            ann = args[0]
        elif origin in (Union, types.UnionType):
            non_none = [a for a in get_args(ann) if a is not type(None)]
            if len(non_none) != 1:
                return ann, ascii_flag
            ann = non_none[0]
        elif origin in (list, tuple, Sequence):
            args = get_args(ann)
            if not args or (origin is tuple and len(args) > 1 and args[1] is not Ellipsis):
                return ann, ascii_flag
            ann = args[0]
        else:
            return ann, ascii_flag


@cache
def extract_field_metadata(model_cls: type[BaseModel], prefix: str = "") -> Mapping[str, FieldMeta]:
    """Extract immutable field metadata and quota constraints directly from model_fields."""
    results: dict[str, FieldMeta] = {}
    pfx = f"{prefix}." if prefix else ""
    for name, finfo in model_cls.model_fields.items():
        path = f"{pfx}{name}"
        quotas = [m for m in finfo.metadata if isinstance(m, Quota)]
        if len(quotas) > 1:
            raise ValueError(f"Field '{path}' cannot declare multiple Quota markers.")
        leaf, ann_ascii = _unwrap_field_type(finfo.annotation)
        if isinstance(leaf, type) and issubclass(leaf, BaseModel):
            if quotas:
                raise ValueError(f"Sub-model field '{path}' cannot declare 'Quota'.")
            results.update(extract_field_metadata(leaf, path))
            continue
        is_text = leaf is str
        if not is_text and quotas:
            raise ValueError(f"Non-text field '{path}' cannot declare 'Quota'.")
        raw_q = quotas[0].min_chars if quotas else None
        has_ascii = ann_ascii or any(
            getattr(m, "pattern", None) == ASCII_PRINTABLE_PATTERN for m in finfo.metadata
        )
        results[path] = FieldMeta(
            description=str(finfo.description or ""),
            quota=raw_q,
            is_text=is_text,
            ascii_only=has_ascii,
        )
    return MappingProxyType(results)


def walk_payload_strings(
    data: Any,
    metas: Mapping[str, FieldMeta],
    fn: Callable[[str, str, str], str],
    schema_path: str = "",
    indexed_path: str = "",
) -> Any:
    """Recursively traverse payload models/sequences and transform text leaves."""
    match data:
        case str():
            return fn(schema_path, indexed_path, data) if metas[schema_path].is_text else data
        case BaseModel():
            s_pfx = f"{schema_path}." if schema_path else ""
            i_pfx = f"{indexed_path}." if indexed_path else ""
            updates = {
                f: walk_payload_strings(getattr(data, f), metas, fn, f"{s_pfx}{f}", f"{i_pfx}{f}")
                for f in type(data).model_fields
            }
            return data.model_copy(update=updates)
        case list() | tuple():
            items = (
                walk_payload_strings(item, metas, fn, schema_path, f"{indexed_path}[{idx}]")
                for idx, item in enumerate(data)
            )
            return tuple(items) if isinstance(data, tuple) else list(items)
        case _:
            return data


def _encode_marker(field_path: str, disambiguator: str = "") -> str:
    """Encode a field path into an ASCII marker token; optional disambiguator prevents duplicate-value collisions."""
    suffix = f":{disambiguator.encode('utf-8').hex().upper()}" if disambiguator else ""
    return f"__FIELD:{field_path.encode('utf-8').hex().upper()}{suffix}__"


def _compute_body_budget(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> float:
    last_idx = len(specs) - 1
    fixed_h_pt = sum(
        (
            s.effective_max_lines * s.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
            if s.effective_max_lines is not None
            else 0.0
        )
        + (s.effective_space_after_pt(is_last=idx == last_idx) or 0.0)
        for idx, s in enumerate(specs)
    )
    if fixed_h_pt > box.height.pt + _HEIGHT_TOL_PT:
        raise ValueError(
            f"Fixed-line height ({fixed_h_pt:.1f}pt) exceeds box height ({box.height.pt:.1f}pt)."
        )
    body_count = sum(1 for s in specs if s.effective_max_lines is None)
    return max(0.0, box.height.pt - fixed_h_pt) / body_count if body_count else 0.0


def _compute_spec_max_chars(
    box: BoundingBox, spec: ParagraphSpec, body_h_pt: float, *, ascii_only: bool = False
) -> int:
    char_w = spec.font_pt * SlideMaster.FONT_WIDTH_RATIO_SECONDARY if ascii_only else spec.font_pt
    eff_w = box.width.pt - (SlideMaster.BULLET_HANGING_INDENT_PT if spec.is_bullet else 0.0)
    if (chars_per_line := math.floor(eff_w / char_w + _WIDTH_TOL)) < 1:
        raise ValueError(f"Box width ({eff_w:.1f}pt) cannot fit 1 char at {spec.font_pt}pt.")
    line_h = spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
    if spec.effective_max_lines is not None:
        max_lines = spec.effective_max_lines
    elif (max_lines := math.floor((body_h_pt + _HEIGHT_TOL_PT) / line_h)) < 1:
        raise ValueError(
            f"Remaining body height ({body_h_pt:.1f}pt) cannot fit 1 line ({line_h:.1f}pt)."
        )
    wrap_loss = (
        (max_lines - 1)
        if not spec.is_heading and chars_per_line >= _MIN_WRAP_DEDUCT_CAPACITY
        else 0
    )
    capacity = chars_per_line * max_lines - wrap_loss
    if spec.bold_lead_in and not spec.bold and capacity >= _MIN_WRAP_DEDUCT_CAPACITY:
        capacity -= 1
    return capacity


def _extract_marker_limits(
    markers: Sequence[str],
    decor_len: int,
    max_chars: int,
    safety_factor: float,
    metas: Mapping[str, FieldMeta],
) -> list[tuple[str, int, int]]:
    spare = max_chars - decor_len - len(markers)
    if spare < 0:
        raise ValueError(
            f"Decor ({decor_len} chars) leaves insufficient room for {len(markers)} marker(s)."
        )
    quotas = [metas[k].quota for k in markers]
    main_indices = [idx for idx, cap in enumerate(quotas) if cap is None]
    if not main_indices:
        raise ValueError(f"Paragraph markers {markers!r} cannot all declare 'quota'.")
    allocs = [1] * len(quotas)
    for idx, cap in enumerate(quotas):
        if cap is not None:
            grant = min(cap - 1, spare)
            allocs[idx] += grant
            spare -= grant
    for idx in main_indices:
        allocs[idx] += spare // len(main_indices)
    results: list[tuple[str, int, int]] = []
    for marker, m_max, quota in zip(markers, allocs, quotas, strict=True):
        if quota is not None and m_max < quota:
            raise ValueError(f"Field '{marker}' physical capacity ({m_max}) below quota ({quota}).")
        if (safe_rec := math.floor(m_max * safety_factor)) < 1:
            raise ValueError(
                f"Field '{marker}' capacity ({m_max} chars) too small for safety {safety_factor:.2f}."
            )
        results.append((marker, m_max, safe_rec))
    return results


def _calculate_stack_limits(
    box: BoundingBox,
    specs: Sequence[ParagraphSpec],
    template_id: str,
    layout_mode: LayoutMode,
    metas: Mapping[str, FieldMeta],
) -> list[FieldLimit]:
    active = [s for s in specs if s.has_content]
    body_h_pt = _compute_body_budget(box, active)
    results: list[FieldLimit] = []
    for spec in active:
        raw_text = spec.text or ""
        if not (
            markers := [
                bytes.fromhex(t).decode("utf-8") for t in _FIELD_MARKER_RE.findall(raw_text)
            ]
        ):
            continue
        decor = _FIELD_MARKER_RE.sub("", raw_text)
        has_ascii = any(metas[m].ascii_only for m in markers)
        is_ascii = decor.isascii() and all(metas[m].ascii_only for m in markers)
        if has_ascii and not is_ascii:
            raise ValueError(
                f"ASCII-only marker(s) in {markers!r} cannot be mixed with non-ASCII decor or fields."
            )
        unit: WidthUnit = "char" if is_ascii else "em"
        max_c = _compute_spec_max_chars(box, spec, body_h_pt, ascii_only=is_ascii)
        safety = HEADING_SAFETY if spec.is_heading else BODY_SAFETY
        decor_units = math.ceil(measure_text(decor, unit) - _WIDTH_TOL) if decor else 0
        for path, m_max, m_rec in _extract_marker_limits(
            markers, decor_units, max_c, safety, metas
        ):
            results.append(
                FieldLimit(
                    field_path=path,
                    template_id=template_id,
                    layout_mode=layout_mode,
                    font_pt=spec.font_pt,
                    max_chars=m_max,
                    rec_chars=m_rec,
                    is_heading=spec.is_heading,
                    unit=unit,
                    notes=metas[path].description or path,
                )
            )
    return results


def _observe_and_calculate(
    render_call: Callable[[], object],
    template_id: str,
    layout_mode: LayoutMode,
    metas: Mapping[str, FieldMeta],
) -> list[FieldLimit]:
    """Execute render_call under observe_layout and aggregate minimum FieldLimits per path."""
    raw_limits: list[FieldLimit] = []
    with observe_layout(
        lambda b, s: raw_limits.extend(
            _calculate_stack_limits(b, s, template_id, layout_mode, metas)
        )
    ):
        render_call()
    grouped: dict[str, FieldLimit] = {}
    for lim in raw_limits:
        if (prev := grouped.get(lim.field_path)) is None:
            grouped[lim.field_path] = lim
            continue
        if prev.unit != lim.unit:
            raise ValueError(
                f"Inconsistent width units for '{lim.field_path}': '{prev.unit}' != '{lim.unit}'."
            )
        base = min(prev, lim, key=lambda x: (x.rec_chars, x.max_chars))
        grouped[lim.field_path] = replace(
            base,
            max_chars=min(prev.max_chars, lim.max_chars),
            rec_chars=min(prev.rec_chars, lim.rec_chars),
        )
    return sorted(grouped.values(), key=lambda lim: lim.field_path)


@cache
def observe_header_limits() -> Mapping[str, FieldLimit]:
    """Observe and cache fixed common header/footer/takeaway frame limits."""
    header_slide = add_clean_slide(create_presentation())
    limits = _observe_and_calculate(
        lambda: render_standard_frame(
            header_slide,
            _encode_marker("title"),
            _encode_marker("lead"),
            _encode_marker("footnote"),
            takeaway=_encode_marker("takeaway"),
        ),
        "CORE-COMMON",
        "single",
        extract_field_metadata(SlideDefinition),
    )
    return MappingProxyType({lim.field_path: lim for lim in limits})


def calculate_template_limits(
    template_id: str,
    raw_payload: BasePayload | Mapping[str, Any],
    layout_mode: LayoutMode = "single",
    *,
    with_takeaway: bool = False,
    require_all_fields: bool = True,
    prs: Any = None,
) -> tuple[FieldLimit, ...]:
    """Reverse-calculate field limits by observing a template render for the given layout mode."""
    resolved_spec = get_template_registry()[template_id]
    if layout_mode not in modes_for_spec(resolved_spec):
        raise ValueError(f"Template '{template_id}' does not support layout mode '{layout_mode}'.")
    if with_takeaway and not resolved_spec.supports_takeaway:
        raise ValueError(f"Template '{template_id}' does not support takeaway band.")
    box = _pane_box(resolved_spec, layout_mode, with_takeaway=with_takeaway)
    base_obj = (
        raw_payload
        if isinstance(raw_payload, resolved_spec.payload_type)
        else resolved_spec.payload_type.model_validate(raw_payload)
    )
    if layout_mode != "single":
        base_obj.validate_split_payload()
    metas = extract_field_metadata(resolved_spec.payload_type)
    expected_paths = {path for path, meta in metas.items() if meta.is_text}
    payload_obj = walk_payload_strings(base_obj, metas, lambda p, ip, _v: _encode_marker(p, ip))
    slide = add_clean_slide(create_presentation() if prs is None else prs)
    render_fn = build_dynamic_dispatch_table()[template_id]
    limits = _observe_and_calculate(
        lambda: render_fn(slide, payload_obj, box), template_id, layout_mode, metas
    )
    captured = {lim.field_path for lim in limits}
    unexpected = captured - expected_paths
    missing = (expected_paths - captured) if require_all_fields else set()
    if missing or unexpected:
        raise RuntimeError(
            f"Template '{template_id}' ({layout_mode}) marker mismatch: "
            f"missing={sorted(missing)}, unexpected={sorted(unexpected)}."
        )
    return tuple(limits)


@dataclass(frozen=True, slots=True)
class _PaneTarget:
    """Resolved target metadata and bounding box for auditing one slide pane."""

    slide_index: int
    pane: Literal["left", "right"]
    template_id: str
    layout_mode: LayoutMode
    box: BoundingBox


def _make_capacity(
    slide_index: int,
    pane: Literal["frame", "left", "right"],
    raw_used: float,
    lim: FieldLimit,
) -> FieldCapacity:
    """Build a structured FieldCapacity from an observed FieldLimit without exposing max_chars."""
    is_over = exceeds_limit(raw_used, lim.rec_chars)
    used = round(raw_used, 1)
    headroom = round(lim.rec_chars - raw_used, 1) + 0.0
    fill_ratio = round(raw_used / lim.rec_chars, 2)
    if is_over:
        used = max(used, round(lim.rec_chars + _MIN_OVER_DISPLAY, 1))
        headroom = min(headroom, -_MIN_OVER_DISPLAY)
        fill_ratio = max(fill_ratio, _MIN_OVER_FILL_RATIO)
    return FieldCapacity(
        slide_index=slide_index,
        pane=pane,
        template_id=lim.template_id,
        layout_mode=lim.layout_mode,
        field_path=lim.field_path,
        unit=lim.unit,
        used=used,
        rec_chars=lim.rec_chars,
        headroom=headroom,
        fill_ratio=fill_ratio,
        status="over" if is_over else "ok",
    )


def _audit_pane(
    target: _PaneTarget, payload: BasePayload, prs: Any
) -> tuple[list[FieldCapacity], list[LintIssue]]:
    """Audit a single rendered pane for actual capacities and Tier 2 aesthetic/density lints."""
    spec = get_template_registry()[target.template_id]
    metas = extract_field_metadata(spec.payload_type)
    leaf_values: dict[str, str] = {}
    indexed_metas: dict[str, FieldMeta] = {}

    def _mark(s_path: str, i_path: str, val: str) -> str:
        leaf_values[i_path] = val
        indexed_metas[i_path] = metas[s_path]
        return _encode_marker(i_path)

    marked = walk_payload_strings(payload, metas, _mark)
    slide = add_clean_slide(prs)
    render_fn = build_dynamic_dispatch_table()[target.template_id]
    try:
        limits = _observe_and_calculate(
            lambda: render_fn(slide, marked, target.box),
            target.template_id,
            target.layout_mode,
            indexed_metas,
        )
    except Exception as exc:
        pane_label = "body" if target.layout_mode == "single" else target.pane
        exc.add_note(f"slides[{target.slide_index}] ({pane_label}, {target.template_id})")
        raise
    observed = {lim.field_path: lim for lim in limits}
    capacities = [
        _make_capacity(
            target.slide_index,
            target.pane,
            measure_text(text, lim.unit),
            lim,
        )
        for path, text in leaf_values.items()
        if (lim := observed.get(path)) is not None
    ]
    lint_issues = [
        LintIssue(
            slide_index=target.slide_index,
            pane=target.pane,
            template_id=target.template_id,
            layout_mode=target.layout_mode,
            message=msg,
        )
        for msg in payload.lint_payload(is_split=target.layout_mode != "single")
    ]
    return capacities, lint_issues


def audit_deck(deck: PresentationDeck) -> DeckAuditResult:
    """Audit every slide of a validated PresentationDeck for capacities and Tier 2 lint issues."""
    registry = get_template_registry()
    prs = create_presentation()
    hdr = observe_header_limits()
    fields: list[FieldCapacity] = []
    lint_issues: list[LintIssue] = []
    for idx, slide_def in enumerate(deck.slides):
        for fld, lim in hdr.items():
            if isinstance(val := getattr(slide_def, fld), str):
                fields.append(_make_capacity(idx, "frame", measure_text(val, lim.unit), lim))
        left_mode, right_mode = slide_pane_modes(slide_def)
        body_box = (
            SlideMaster.TAKEAWAY_CONTENT_BOX
            if slide_def.takeaway is not None
            else (
                SlideMaster.CONTENT_BOX
                if registry[slide_def.template_id].renders_header
                else SlideMaster.FULL_CONTENT_BOX
            )
        )
        if (
            slide_def.right_template_id is not None
            and slide_def.right_payload is not None
            and right_mode is not None
        ):
            left_box, right_box = split_pane_boxes(body_box, slide_def.split_ratio or "50:50")
            panes: list[tuple[_PaneTarget, BasePayload]] = [
                (
                    _PaneTarget(idx, "left", slide_def.template_id, left_mode, left_box),
                    slide_def.payload,
                ),
                (
                    _PaneTarget(idx, "right", slide_def.right_template_id, right_mode, right_box),
                    slide_def.right_payload,
                ),
            ]
        else:
            panes = [
                (
                    _PaneTarget(idx, "left", slide_def.template_id, left_mode, body_box),
                    slide_def.payload,
                )
            ]
        for target, payload in panes:
            pane_fields, pane_lints = _audit_pane(target, payload, prs)
            fields.extend(pane_fields)
            lint_issues.extend(pane_lints)
    return DeckAuditResult(fields=tuple(fields), lint_issues=tuple(lint_issues))

"""Comprehensive test suite for Slide Engine.

Verifies:
1. TestCoreEngineInvariants: Core engine pipeline, geometric calculations, pure planning functions,
   ShapeBuilder contracts, deck structural defenses, LayoutObserver safety, and CLI telemetry.
2. TestPluginContractInvariants: Bijective template discovery, DAG import purity, schema validation,
   extreme numerical defenses, 1 EMU containment, non-overlapping layout, and absolute typography.
3. TestDevtoolsZeroDriftInvariants: Reverse calculation marker capture completeness, core module AST
   purity, odd-split subset pairing, and bit-level zero drift synchronization with AI_SLIDE_RULES.md.
"""

from __future__ import annotations

import ast
import inspect
import io
import json
import math
import re
import sys
import textwrap
import types
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Annotated, Any, Final, Literal, TypeAliasType, get_args, get_origin

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length, Pt
from pydantic import AfterValidator, Field, StringConstraints, ValidationError

from slide_engine.__main__ import main
from slide_engine.controller import (
    MasterAssetError,
    _resolve_safe_asset_path,
    add_clean_slide,
    build_dynamic_dispatch_table,
    create_presentation,
    generate_presentation,
    render_standard_header,
)
from slide_engine.core_base import (
    DEFAULT_INSET_MIN_H,
    DEFAULT_INSET_MIN_W,
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    natural_sort_key,
    observe_layout,
)
from slide_engine.devtools import (
    CATALOG_END_MARKER,
    CATALOG_START_MARKER,
    FieldLimit,
    FieldMeta,
    build_sample_deck,
    build_visual_audit_deck,
    calculate_header_limits,
    calculate_stack_limits,
    check_artifacts_sync,
    collect_all_rules,
    create_marked_payload,
    effective_secondary_payload,
    extract_field_metadata,
    generate_rules_markdown,
    generate_sample_deck_json,
    has_secondary_layout,
    iter_annotation_targets,
    resolve_secondary_variant,
    run_template_reverse_calculation,
    sync_all_artifacts,
    sync_markdown_catalog,
    unwrap_model_type,
)
from slide_engine.devtools import (
    main as devtools_main,
)
from slide_engine.models import (
    MAX_SLIDES_PER_DECK,
    MAX_TEXT_LEN,
    BasePayload,
    PresentationDeck,
    SlideDefinition,
    TemplateSpec,
    get_template_registry,
)

TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()
PKG_DIR: Final[Path] = Path(__file__).resolve().parent.parent / "src" / "slide_engine"
SAMPLE_DECK_PATH: Final[Path] = (
    Path(__file__).resolve().parent.parent / "examples" / "sample_deck.json"
)

# ======================================================================
# Test-wide Tolerances and SSOT Extraction Invariants
# ======================================================================

EMU_ROUNDING_TOLERANCE: Final[int] = 1
LINE_SPACING_EMU_TOLERANCE: Final[int] = 10

LONG_TEXT_PASSTHROUGH_LEN: Final[int] = 300
MIN_DENSE_APPEARANCES: Final[int] = 2
ODD_SUBSET_SIZE: Final[int] = 3
MIN_QUOTA_FLOOR: Final[int] = 2
CLI_EXIT_VALIDATION_ERROR: Final[int] = 1
CLI_EXIT_IO_ERROR: Final[int] = 3
MIN_SUMMARY_JA_LEN: Final[int] = 5
MIN_ALLOWED_FONT_PT: Final[float] = 8.0
MAX_ALLOWED_FONT_PT: Final[float] = 48.0
MIN_LINE_HEIGHT_MULT: Final[float] = 1.1
MAX_LINE_HEIGHT_MULT: Final[float] = 1.6
MIN_SECONDARY_WIDTH_RATIO: Final[float] = 0.4
MAX_SECONDARY_WIDTH_RATIO: Final[float] = 0.9
MAX_MARGIN_RATIO: Final[float] = 0.20
ASPECT_RATIO_16_9: Final[float] = 16.0 / 9.0
ASPECT_RATIO_TOLERANCE: Final[float] = 1e-3
HEADING_SAFETY_FACTOR: Final[float] = 0.90
BODY_SAFETY_FACTOR: Final[float] = 0.80


def _pt_len(size: float) -> Length:
    """Convert point value to Length for OpenXML assertions."""
    return Length(Pt(size))


ALLOWED_FONT_SIZES: Final[frozenset[Length]] = frozenset(
    _pt_len(val)
    for name, val in SlideMaster.__dict__.items()
    if name.startswith("FONT_PT_") and isinstance(val, (int, float))
)
FONT_SWITCH_EXCEPTION_TIDS: Final[frozenset[str]] = frozenset({"CORE-10", "CORE-60"})
ALLOWED_DAG_IMPORTS: Final[Mapping[str, frozenset[str]]] = {
    "core_base": frozenset(),
    "models": frozenset({"core_base"}),
    "controller": frozenset({"core_base", "models"}),
    "devtools": frozenset({"core_base", "models", "controller"}),
    "__main__": frozenset({"core_base", "models", "controller"}),
    "__init__": frozenset({"core_base", "models", "controller"}),
}
PLUGIN_ALLOWED_IMPORTS: Final[frozenset[str]] = frozenset({"core_base", "models"})
FORBIDDEN_MODEL_CONST_IMPORTS: Final[frozenset[str]] = frozenset(
    {"MAX_TEXT_LEN", "MAX_SLIDES_PER_DECK"}
)
SUPPORTED_META_ATTRS: Final[frozenset[str]] = frozenset(
    {
        "min_length",
        "max_length",
        "ge",
        "gt",
        "le",
        "lt",
        "multiple_of",
        "pattern",
        "ascii_only",
        "strict",
        "strip_whitespace",
        "to_upper",
        "to_lower",
    }
)


# ======================================================================
# Generic Payload Mutators (Zero-Touch Invariant Generators)
# ======================================================================


def _thaw(value: Any) -> Any:
    """Recursively convert read-only mappings and tuples into mutable dicts and lists."""
    match value:
        case Mapping():
            return {k: _thaw(v) for k, v in value.items()}
        case list() | tuple():
            return [_thaw(item) for item in value]
        case _:
            return value


def _is_float_annotation(annotation: Any) -> bool:
    """Return True if annotation is float or a container/union/annotated wrapper of float."""
    return any(target is float for target in iter_annotation_targets(annotation))


def _map_numeric_leaves(v: Any, fn: Callable[[float], float]) -> Any:
    """Recursively apply fn to numeric leaves across sequences and mappings."""
    match v:
        case int() | float() if not isinstance(v, bool):
            return fn(float(v))
        case list() | tuple():
            return [_map_numeric_leaves(x, fn) for x in v]
        case Mapping():
            return {k: _map_numeric_leaves(val, fn) for k, val in v.items()}
        case _:
            return v


def _transform_float_fields(
    data: Any,
    model_cls: type[BasePayload],
    fn: Callable[[float], float],
    *,
    validate_fallback: bool = False,
) -> Any:
    """Recursively transform float fields declared on model_cls and nested BasePayload models."""
    if not isinstance(data, Mapping):
        return _thaw(data)

    out: dict[str, Any] = {}
    for k, v in data.items():
        finfo = model_cls.model_fields.get(k)
        sub_cls = unwrap_model_type(finfo.annotation) if finfo else None
        if finfo is not None and _is_float_annotation(finfo.annotation):
            out[k] = _map_numeric_leaves(v, fn)
        elif sub_cls is not None and isinstance(v, Mapping):
            out[k] = _transform_float_fields(v, sub_cls, fn, validate_fallback=validate_fallback)
        elif sub_cls is not None and isinstance(v, (list, tuple)):
            out[k] = [
                _transform_float_fields(item, sub_cls, fn, validate_fallback=validate_fallback)
                for item in v
            ]
        else:
            out[k] = _thaw(v)

    if validate_fallback:
        try:
            model_cls.model_validate(out)
        except ValidationError:
            return _thaw(data)
    return out


def mutate_payload_strings(data: Any, model_cls: type[BasePayload], target_len: int) -> Any:
    """Recursively mutate non-Literal string fields to target_len Japanese characters."""
    metas = extract_field_metadata(model_cls)
    replacement = "あ" * target_len

    def _walk(node: Any, path: str = "") -> Any:
        match node:
            case str():
                meta = metas.get(path)
                return node if (meta is not None and meta.is_literal) else replacement
            case Mapping():
                return {k: _walk(v, f"{path}.{k}" if path else k) for k, v in node.items()}
            case list() | tuple():
                return [_walk(item, path) for item in node]
            case _:
                return node

    return _walk(data)


def mutate_payload_numbers(
    data: Any, model_cls: type[BasePayload], target_val: float | Sequence[float]
) -> Any:
    """Recursively replace float fields with target_val (cycling if sequence)."""
    seq = list(target_val) if isinstance(target_val, Sequence) else [target_val]
    it = iter(seq * 100)
    return _transform_float_fields(data, model_cls, lambda _orig: next(it), validate_fallback=True)


def strip_optional_fields(data: Any, model_cls: type[BasePayload]) -> Any:
    """Generate minimal payload by replacing None-accepting optional fields with None."""
    if not isinstance(data, Mapping):
        return _thaw(data)

    res: dict[str, Any] = _thaw(data)
    for k, v in list(res.items()):
        finfo = model_cls.model_fields.get(k)
        sub_cls = unwrap_model_type(finfo.annotation) if finfo else None
        if sub_cls is not None and isinstance(v, Mapping):
            res[k] = strip_optional_fields(v, sub_cls)
        elif sub_cls is not None and isinstance(v, list):
            res[k] = [strip_optional_fields(item, sub_cls) for item in v]
        try:
            model_cls.model_validate({**res, k: None})
            res[k] = None
        except ValidationError:
            pass
    return res


def mutate_payload_extremes(
    data: Any, model_cls: type[BasePayload], extreme_val: float
) -> tuple[dict[str, Any], bool]:
    """Inject extreme floating point values (nan, inf) into float fields."""
    injected = False

    def _inject(_orig: float) -> float:
        nonlocal injected
        injected = True
        return extreme_val

    return _transform_float_fields(data, model_cls, _inject), injected


# ======================================================================
# Class 1: Core Engine Platform Invariants
# ======================================================================


def _verify_paragraph_specs_and_formatting(slide: Any) -> None:
    """Verify ShapeBuilder paragraph formatting, styling, and alignment."""
    tf = ShapeBuilder.add_textbox(slide, SlideMaster.CONTENT_BOX).text_frame
    cases = [
        ParagraphSpec("Test Title", 18.0, "primary", True, PP_ALIGN.CENTER, space_after_pt=6.0),
        ParagraphSpec("Second Line", 10.0, "text_dark"),
        ParagraphSpec("Third Line", 12.0, "secondary"),
        ParagraphSpec(None),
    ]
    for idx, spec in enumerate(cases):
        p = ShapeBuilder.add_paragraph_from_spec(tf, spec, is_first=(idx == 0))
        assert len(tf.paragraphs) == idx + 1
        assert p.text == (spec.text or "")
        assert p.font.bold is spec.bold
        assert p.font.size == _pt_len(spec.font_pt)
        assert p.line_spacing == _pt_len(spec.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER)
        assert p.font.color.rgb == SlideMaster.COLORS[spec.color_key]
    assert tf.paragraphs[0].alignment == PP_ALIGN.CENTER
    assert tf.paragraphs[0].space_after == _pt_len(6.0)


def _verify_table_rendering_delegation(slide: Any) -> None:
    """Verify ShapeBuilder.add_table geometry conservation, cell styling, and observer notifications."""
    captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
    box = SlideMaster.CONTENT_BOX
    hdr_pt, cell_pt = SlideMaster.FONT_PT_TABLE_HEADER, SlideMaster.FONT_PT_TABLE_CELL
    cell_grid: list[list[tuple[ParagraphSpec, ColorKey]]] = [
        [
            (ParagraphSpec("項目", hdr_pt, "text_light", True), "primary"),
            (ParagraphSpec("値", hdr_pt, "text_light", True), "primary"),
        ],
        [
            (ParagraphSpec("A", cell_pt, "text_dark"), "bg_white"),
            (ParagraphSpec("100", cell_pt, "primary", True), "fallback_bg"),
        ],
    ]
    num_rows, num_cols = len(cell_grid), len(cell_grid[0])

    with observe_layout(lambda b, s: captured.append((b, list(s)))):
        table = ShapeBuilder.add_table(slide, box, cell_grid).table

    assert (len(table.columns), len(table.rows)) == (num_cols, num_rows)
    col_w, row_h = table.columns[0].width, table.rows[0].height
    assert abs(col_w * num_cols - box.width) <= num_cols * EMU_ROUNDING_TOLERANCE
    assert abs(row_h * num_rows - box.height) <= num_rows * EMU_ROUNDING_TOLERANCE
    assert len(captured) == num_rows * num_cols
    assert all(0 < b.width < col_w and 0 < b.height < row_h for b, _ in captured)
    assert all(
        box.left <= b.left and b.right <= box.right + EMU_ROUNDING_TOLERANCE for b, _ in captured
    )

    for r_idx, row_cells in enumerate(cell_grid):
        for c_idx, (spec, bg_key) in enumerate(row_cells):
            cell = table.cell(r_idx, c_idx)
            p = cell.text_frame.paragraphs[0]
            assert cell.fill.fore_color.rgb == SlideMaster.COLORS[bg_key]
            assert (p.text, p.font.size, p.font.bold, p.font.color.rgb) == (
                spec.text or "",
                _pt_len(spec.font_pt),
                spec.bold,
                SlideMaster.COLORS[spec.color_key],
            )

    with pytest.raises(ValueError, match="Table cell_grid cannot be empty."):
        ShapeBuilder.add_table(slide, box, [])
    with pytest.raises(ValueError, match="equal column count"):
        ShapeBuilder.add_table(
            slide,
            box,
            [
                [(ParagraphSpec("A"), "bg_white"), (ParagraphSpec("B"), "bg_white")],
                [(ParagraphSpec("C"), "bg_white")],
            ],
        )


def _verify_chart_rendering_delegation(slide: Any) -> None:
    """Verify ShapeBuilder.add_chart OpenXML construction, pie/series fills, and label notifications."""
    captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
    categories = ["Q1", "Q2", "Q3", "Q4"]
    series_items = [
        ("売上高", [100.0, 120.0, 140.0, 160.0]),
        ("営業利益", [20.0, 25.0, 30.0, 35.0]),
    ]
    box = SlideMaster.CONTENT_BOX
    initial_shape_count = len(slide.shapes)

    with observe_layout(lambda b, s: captured.append((b, list(s)))):
        ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            box,
            categories,
            series_items,
            ("primary", "secondary"),
        )

    assert len(slide.shapes) == initial_shape_count + 1 and slide.shapes[-1].has_chart is True
    assert [s[0].text for _, s in captured] == [*categories, *(n for n, _ in series_items)]
    assert all(
        0 < b.width <= box.width and box.left <= b.left and b.right <= box.right
        for b, _ in captured
    )


def _verify_split_bounds_and_pairing(split_tids: Sequence[str]) -> None:
    """Verify split_ratio bounds, whitespace normalization, and split field pairing invariants."""
    if not split_tids:
        return
    ratio_meta = SlideDefinition.model_fields["split_ratio"].metadata
    ge_ratio = next(float(m.ge) for m in ratio_meta if getattr(m, "ge", None) is not None)
    le_ratio = next(float(m.le) for m in ratio_meta if getattr(m, "le", None) is not None)
    t0 = split_tids[0]
    t1 = split_tids[1] if len(split_tids) > 1 else split_tids[0]
    p_left = effective_secondary_payload(TEMPLATE_REGISTRY[t0])
    p_right = effective_secondary_payload(TEMPLATE_REGISTRY[t1])
    base_split = {
        "template_id": t0,
        "payload": p_left,
        "right_template_id": t1,
        "right_payload": p_right,
    }

    for bad_ratio in (
        math.nextafter(ge_ratio, -math.inf),
        math.nextafter(le_ratio, math.inf),
        float("nan"),
        float("inf"),
    ):
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate({**base_split, "split_ratio": bad_ratio})

    padded = SlideDefinition.model_validate(
        {**base_split, "template_id": f"  {t0}  ", "right_template_id": f"\t{t1}\n"}
    )
    assert (padded.template_id, padded.right_template_id) == (t0, t1)

    if t0 != t1:
        wrong_obj = TEMPLATE_REGISTRY[t1].payload_type.model_validate(p_right)
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate({"template_id": t0, "payload": wrong_obj})

    for omit_key in ("right_payload", "right_template_id"):
        with pytest.raises(ValidationError, match="must be provided together"):
            SlideDefinition.model_validate({k: v for k, v in base_split.items() if k != omit_key})


def _verify_textbox_and_canvas_cleanup(slide: Any) -> None:
    """Verify add_styled_textbox, add_styled_card None-spec filtering, and canvas purging."""
    box = SlideMaster.CONTENT_BOX
    captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
    custom_max_lines = 3
    with observe_layout(lambda b, s: captured.append((b, list(s)))):
        ShapeBuilder.add_styled_textbox(
            slide, box, "Custom Textbox", max_lines=custom_max_lines, is_heading=True
        )

    spec = captured[0][1][0]
    assert (spec.text, spec.effective_max_lines, spec.effective_is_heading) == (
        "Custom Textbox",
        custom_max_lines,
        True,
    )

    card_captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
    with observe_layout(lambda b, s: card_captured.append((b, list(s)))):
        tb_card = ShapeBuilder.add_styled_card(
            slide,
            box,
            [
                ParagraphSpec("Header", bold=True),
                ParagraphSpec(None, bold=True, space_after_pt=20.0),
            ],
            bg_color="bg_white",
            border_color="accent",
        )
    assert card_captured[0][0] == box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y)
    assert [p.text for p in tb_card.text_frame.paragraphs] == ["Header"]

    ShapeBuilder.clean_slide_canvas(slide)
    assert len(slide.shapes) == 0


def _verify_slide_master_token_invariants() -> None:
    """Verify SlideMaster SSOT constants obey aspect ratio, margin bounds, and typography hierarchy."""
    assert SlideMaster.SLIDE_WIDTH > SlideMaster.SLIDE_HEIGHT > Length(0)
    aspect = float(SlideMaster.SLIDE_WIDTH) / float(SlideMaster.SLIDE_HEIGHT)
    assert abs(aspect - ASPECT_RATIO_16_9) < ASPECT_RATIO_TOLERANCE

    for margin in (
        SlideMaster.MARGIN_LEFT,
        SlideMaster.MARGIN_RIGHT,
        SlideMaster.MARGIN_TOP,
        SlideMaster.MARGIN_BOTTOM,
    ):
        assert Length(0) < margin < Length(int(SlideMaster.SLIDE_WIDTH * MAX_MARGIN_RATIO))

    cbox = SlideMaster.CONTENT_BOX
    expected_top = Length(
        SlideMaster.MARGIN_TOP + SlideMaster.HEADER_HEIGHT + SlideMaster.HEADER_BODY_GAP
    )
    assert cbox.left == SlideMaster.MARGIN_LEFT
    assert cbox.top == expected_top
    assert cbox.right == Length(SlideMaster.SLIDE_WIDTH - SlideMaster.MARGIN_RIGHT)
    assert cbox.bottom == Length(SlideMaster.SLIDE_HEIGHT - SlideMaster.MARGIN_BOTTOM)

    font_pts = [
        float(val)
        for name, val in SlideMaster.__dict__.items()
        if name.startswith("FONT_PT_") and isinstance(val, (int, float))
    ]
    assert font_pts and all(MIN_ALLOWED_FONT_PT <= pt <= MAX_ALLOWED_FONT_PT for pt in font_pts)
    assert (
        SlideMaster.FONT_PT_TABLE_COMPACT
        < SlideMaster.FONT_PT_TABLE_CELL
        <= SlideMaster.FONT_PT_BODY
        <= SlideMaster.FONT_PT_CARD_TITLE
        < SlideMaster.FONT_PT_SLIDE_TITLE
        < SlideMaster.FONT_PT_COVER_TITLE
    )
    assert SlideMaster.FONT_PT_KPI_SPLIT < SlideMaster.FONT_PT_KPI_VALUE
    assert MIN_LINE_HEIGHT_MULT <= SlideMaster.LINE_HEIGHT_MULTIPLIER <= MAX_LINE_HEIGHT_MULT
    assert (
        MIN_SECONDARY_WIDTH_RATIO
        <= SlideMaster.FONT_WIDTH_RATIO_SECONDARY
        <= MAX_SECONDARY_WIDTH_RATIO
    )


class TestCoreEngineInvariants:
    """Core engine platform invariants: geometry math, rendering primitives, structural limits, and CLI."""

    def test_bounding_box_and_slide_master_geometry(self) -> None:
        """Verify SlideMaster SSOT invariants, inset clamping, split geometry conservation, and adaptive grid."""
        _verify_slide_master_token_invariants()
        box_raw = BoundingBox(Length(1000), Length(2000), Length(3000), Length(4000))
        assert (box_raw.right, box_raw.bottom) == (Length(4000), Length(6000))
        assert isinstance(box_raw.right, Length) and isinstance(box_raw.bottom, Length)

        content_box = SlideMaster.CONTENT_BOX
        assert all(
            isinstance(v, Length)
            for v in (content_box.left, content_box.top, content_box.width, content_box.height)
        )

        # 2. Inset math and clamping to SSOT constants
        box_inches = BoundingBox(Inches(1.0), Inches(1.0), Inches(2.0), Inches(1.5))
        assert box_inches.inset(Inches(0.2), Inches(0.1)) == BoundingBox(
            Inches(1.2), Inches(1.1), Inches(1.6), Inches(1.3)
        )
        clamped = box_inches.inset(Inches(5.0), Inches(5.0))
        assert clamped.width >= DEFAULT_INSET_MIN_W and clamped.height >= DEFAULT_INSET_MIN_H

        # 3. split_horizontal geometry conservation
        left_box, right_box = content_box.split_horizontal(0.5)
        gap = SlideMaster.SPLIT_GAP
        assert (left_box, right_box) == content_box.split_horizontal(0.5, gap)
        assert (left_box.left, left_box.top, left_box.height) == (
            content_box.left,
            content_box.top,
            content_box.height,
        )
        assert (right_box.top, right_box.height) == (content_box.top, content_box.height)
        assert (
            abs(int(left_box.width + right_box.width + gap) - int(content_box.width))
            <= EMU_ROUNDING_TOLERANCE
        )
        assert right_box.left == Length(left_box.left + left_box.width + gap)
        assert right_box.right <= SlideMaster.SLIDE_WIDTH
        assert right_box.bottom <= SlideMaster.SLIDE_HEIGHT

        # 4. split_vertical_top, split_vertical_bottom, split_horizontal_left, and lead text offset
        lead_box, body_box = SlideMaster.get_body_box_with_lead(has_lead_text=True)
        assert lead_box is not None and lead_box.top == content_box.top
        assert (lead_box, body_box) == content_box.split_vertical_top(
            SlideMaster.LEAD_TEXT_HEIGHT, SlideMaster.LEAD_TEXT_GAP
        )
        assert body_box.top == Length(
            content_box.top + SlideMaster.LEAD_TEXT_HEIGHT + SlideMaster.LEAD_TEXT_GAP
        )
        assert body_box.height < content_box.height
        assert SlideMaster.get_body_box_with_lead(has_lead_text=False) == (None, content_box)

        top_pane, bot_pane = content_box.split_vertical_bottom(Inches(0.500), Inches(0.150))
        assert top_pane.top == content_box.top
        assert bot_pane.bottom == content_box.bottom and bot_pane.height == Inches(0.500)
        assert top_pane.height + Inches(0.150) + bot_pane.height == content_box.height

        fixed_left, rem_right = content_box.split_horizontal_left(
            Inches(0.850), SlideMaster.GRID_GAP
        )
        assert fixed_left.left == content_box.left and fixed_left.width == Inches(0.850)
        assert rem_right.right == content_box.right
        assert fixed_left.width + SlideMaster.GRID_GAP + rem_right.width == content_box.width

        # 5. adaptive_grid layout behavior
        grid_box = BoundingBox(Inches(1.0), Inches(1.0), Inches(10.0), Inches(6.0))
        assert grid_box.adaptive_grid(0, Inches(3.0), Inches(0.2)) == []
        assert grid_box.adaptive_grid(-2, Inches(3.0), Inches(0.2)) == []

        n_grid_4 = 4
        grid_4 = grid_box.adaptive_grid(n_grid_4, Inches(3.0), Inches(0.2), balance_rows=True)
        assert len(grid_4) == n_grid_4
        assert grid_4[0].top == grid_4[1].top < grid_4[2].top == grid_4[3].top

        narrow_box = BoundingBox(Inches(1.0), Inches(1.0), Inches(2.0), Inches(6.0))
        n_grid_narrow = 3
        grid_narrow = narrow_box.adaptive_grid(n_grid_narrow, Inches(3.0), Inches(0.2))
        assert len(grid_narrow) == n_grid_narrow
        assert grid_narrow[0].left == grid_narrow[1].left == grid_narrow[2].left
        assert grid_narrow[0].top < grid_narrow[1].top < grid_narrow[2].top

    def test_chart_label_monotonicity_and_header_resolution(self) -> None:
        """Chart label widths must shrink monotonically with item count, and header returns body_box."""
        prs = create_presentation()
        box = SlideMaster.CONTENT_BOX
        series_2 = [("売上高", [10.0, 20.0, 30.0, 40.0]), ("営業利益", [1.0, 2.0, 3.0, 4.0])]

        def _capture_chart(
            cats: list[str], ser: list[tuple[str, list[float]]]
        ) -> list[BoundingBox]:
            slide = add_clean_slide(prs)
            boxes: list[BoundingBox] = []
            with observe_layout(lambda b, _s: boxes.append(b)):
                ShapeBuilder.add_chart(
                    slide, XL_CHART_TYPE.COLUMN_CLUSTERED, box, cats, ser, ("primary", "secondary")
                )
            return boxes

        boxes_4 = _capture_chart(["Q1", "Q2", "Q3", "Q4"], series_2)
        boxes_8 = _capture_chart(
            [f"Q{i}" for i in range(1, 9)],
            [("売上高", [10.0] * 8), ("営業利益", [1.0] * 8), ("経常利益", [0.5] * 8)],
        )
        assert boxes_8[0].width < boxes_4[0].width
        assert boxes_8[8].width < boxes_4[4].width

        assert render_standard_header(add_clean_slide(prs, "body"), "Title", "Sub") == box
        expected_body = SlideMaster.get_body_box_with_lead(True)[1]
        assert (
            render_standard_header(add_clean_slide(prs, "body"), "Title", "Sub", "Lead")
            == expected_body
        )

    def test_layout_observer_context_safety(self) -> None:
        """observe_layout registers observers, supports nesting, and cleans up on exit/exception."""
        box = SlideMaster.CONTENT_BOX
        spec = ParagraphSpec(text="Test")
        events: list[str] = []

        def _outer(_b: BoundingBox, s: Sequence[ParagraphSpec]) -> None:
            events.append(f"outer:{s[0].text}")

        def _inner(_b: BoundingBox, s: Sequence[ParagraphSpec]) -> None:
            events.append(f"inner:{s[0].text}")

        with observe_layout(_outer):
            ShapeBuilder.notify_paragraph_stack(box, [spec])
            with observe_layout(_inner):
                ShapeBuilder.notify_paragraph_stack(box, [spec])
            ShapeBuilder.notify_paragraph_stack(box, [spec])

        ShapeBuilder.notify_paragraph_stack(box, [spec])
        with pytest.raises(RuntimeError):
            with observe_layout(_outer):
                raise RuntimeError("Boom")
        ShapeBuilder.notify_paragraph_stack(box, [spec])

        assert events == ["outer:Test", "outer:Test", "inner:Test", "outer:Test"]

    def test_shape_builder_and_paragraph_spec_contracts(self) -> None:
        """Verify ParagraphSpec effective properties, ShapeBuilder contracts, and canvas purging."""
        spec_cases = [
            (ParagraphSpec("Heading", bold=True), True, 1),
            (ParagraphSpec("Body", bold=False), False, None),
            (ParagraphSpec("Override", bold=True, is_heading=False), False, None),
            (ParagraphSpec("Multi-line", bold=True, max_lines=2), True, 2),
            (ParagraphSpec("Trend", bold=False, max_lines=1), False, 1),
        ]
        for s, exp_heading, exp_lines in spec_cases:
            assert (s.effective_is_heading, s.effective_max_lines) == (exp_heading, exp_lines)

        slide = add_clean_slide(create_presentation())
        _verify_paragraph_specs_and_formatting(slide)
        _verify_table_rendering_delegation(slide)
        _verify_chart_rendering_delegation(slide)
        _verify_textbox_and_canvas_cleanup(slide)

    def test_deck_and_slide_structural_defenses(self) -> None:
        """Deck and Slide structural limits: MAX_SLIDES_PER_DECK, path traversal, and split bounds."""
        rep_tid = next(iter(TEMPLATE_REGISTRY))
        spec = TEMPLATE_REGISTRY[rep_tid]
        valid_slide = SlideDefinition.model_validate(
            {"template_id": rep_tid, "title": "Title", "payload": spec.sample_payload}
        )

        PresentationDeck.model_validate({"slides": [valid_slide] * MAX_SLIDES_PER_DECK})
        with pytest.raises(ValidationError):
            PresentationDeck.model_validate({"slides": [valid_slide] * (MAX_SLIDES_PER_DECK + 1)})

        for inv_theme in (
            "../../../../etc/passwd",
            "/app/assets/malicious",
            "../corporate_blue",
            "corporate/blue",
            "theme\\sub",
            "theme name with space",
            "theme$special!",
            "",
            "a" * (MAX_TEXT_LEN + 1),
        ):
            with pytest.raises(ValidationError):
                PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [valid_slide]})

        for unsafe_path in ("../../../../etc/passwd", "..\\something", "non_existent_theme_999"):
            assert _resolve_safe_asset_path(unsafe_path) is None

        with pytest.raises(ValidationError):
            SlideDefinition.model_validate({"template_id": rep_tid, "payload": BasePayload()})

        split_tids = [tid for tid, s in TEMPLATE_REGISTRY.items() if s.supports_split]
        _verify_split_bounds_and_pairing(split_tids)

        with pytest.raises(TypeError):
            get_template_registry()["__MUTATION_PROBE__"] = spec  # type: ignore[index]

    def test_model_roundtrip_diagnostics_and_spec_immutability(self) -> None:
        """Verify SerializeAsAny roundtrip, field-scoped error locs, bounded template_id errors, and deep-frozen specs."""
        deck = PresentationDeck.model_validate_json(SAMPLE_DECK_PATH.read_text(encoding="utf-8"))
        dumped = deck.model_dump()
        assert all(bool(s["payload"]) for s in dumped["slides"])
        assert PresentationDeck.model_validate(dumped) == deck
        assert PresentationDeck.model_validate_json(deck.model_dump_json()) == deck

        t0 = next(iter(TEMPLATE_REGISTRY))
        p0 = TEMPLATE_REGISTRY[t0].sample_payload
        loc_cases: list[tuple[dict[str, Any], str]] = [
            ({"template_id": t0, "payload": {}}, "payload"),
            ({"template_id": 123, "payload": p0}, "template_id"),
        ]
        if split_tids := [tid for tid, s in TEMPLATE_REGISTRY.items() if s.supports_split]:
            st0 = split_tids[0]
            st1 = split_tids[1] if len(split_tids) > 1 else split_tids[0]
            sp0, sp1 = TEMPLATE_REGISTRY[st0].sample_payload, TEMPLATE_REGISTRY[st1].sample_payload
            loc_cases.extend(
                [
                    (
                        {
                            "template_id": st0,
                            "payload": sp0,
                            "right_template_id": st1,
                            "right_payload": {},
                        },
                        "right_payload",
                    ),
                    (
                        {
                            "template_id": st0,
                            "payload": sp0,
                            "right_template_id": 999,
                            "right_payload": sp1,
                        },
                        "right_template_id",
                    ),
                ]
            )
        for bad_input, expected_root_loc in loc_cases:
            with pytest.raises(ValidationError) as exc_info:
                SlideDefinition.model_validate(bad_input)
            assert all(e["loc"][0] == expected_root_loc for e in exc_info.value.errors())

        oversized_tid = "X" * (MAX_TEXT_LEN + 500)
        with pytest.raises(ValidationError) as exc_long:
            SlideDefinition.model_validate({"template_id": oversized_tid, "payload": {}})
        assert [(e["loc"], e["type"]) for e in exc_long.value.errors()] == [
            (("template_id",), "string_too_long")
        ]
        assert oversized_tid not in str(exc_long.value)

        spec = TEMPLATE_REGISTRY[t0]
        with pytest.raises(ValidationError):
            spec.description = "mutated"
        with pytest.raises(TypeError):
            spec.sample_payload["__mutated__"] = "x"  # type: ignore[index]
        for val in spec.sample_payload.values():
            assert not isinstance(val, list)
            if isinstance(val, Mapping):
                with pytest.raises(TypeError):
                    val["__mutated__"] = "x"  # type: ignore[index]

    def test_cli_pipeline_and_master_asset_fail_closed(
        self,
        monkeypatch: pytest.MonkeyPatch,
        capsys: pytest.CaptureFixture[str],
        tmp_path: Path,
    ) -> None:
        """Sample deck E2E execution, reloadability, CLI telemetry/exit codes, and master asset fail-closed."""
        deck = PresentationDeck.model_validate_json(SAMPLE_DECK_PATH.read_text(encoding="utf-8"))
        prs, summary = generate_presentation(deck)
        assert summary["event"] == "deck_generation_summary"
        assert summary["total_slides"] == summary["rendered_slides"] == len(deck.slides)
        assert summary["duration_ms"] > 0

        buffer = io.BytesIO()
        prs.save(buffer)
        buffer.seek(0)
        assert len(Presentation(buffer).slides) == len(deck.slides)

        out_file = tmp_path / "cli_output.pptx"
        monkeypatch.setattr(
            sys, "argv", ["slide-engine", "-i", str(SAMPLE_DECK_PATH), "-o", str(out_file)]
        )
        with pytest.raises(SystemExit) as exc_ok:
            main()
        assert exc_ok.value.code == 0 and out_file.stat().st_size > 0

        telemetry = json.loads(capsys.readouterr().err.strip().splitlines()[-1])
        assert (
            telemetry["event"],
            telemetry["total_slides"],
            telemetry["rendered_slides"],
            telemetry["theme_name"],
        ) == ("deck_generation_summary", len(deck.slides), len(deck.slides), deck.theme_name)
        assert "master_loaded" in telemetry

        # Missing master falls back cleanly; existing corrupted master fails closed
        min_deck = PresentationDeck(theme_name="non_existent_theme_999", slides=[deck.slides[0]])
        prs_fb, sum_fb = generate_presentation(min_deck)
        assert sum_fb["master_loaded"] is False and len(prs_fb.slides) == 1

        bad_master = tmp_path / "test_corrupt_theme.pptx"
        bad_master.write_bytes(b"NOT A VALID PPTX ZIP")
        monkeypatch.setattr("slide_engine.controller._get_asset_search_dirs", lambda: [tmp_path])

        with pytest.raises(MasterAssetError, match="failed to load or purge"):
            generate_presentation(min_deck.model_copy(update={"theme_name": "test_corrupt_theme"}))

        bad_json = tmp_path / "corrupt.json"
        bad_json.write_text("{ invalid json }", encoding="utf-8")
        corrupt_theme_json = tmp_path / "corrupt_theme_deck.json"
        corrupt_theme_json.write_text(
            min_deck.model_copy(update={"theme_name": "test_corrupt_theme"}).model_dump_json(),
            encoding="utf-8",
        )

        cli_err_cases = [
            (bad_json, out_file, CLI_EXIT_VALIDATION_ERROR),
            (tmp_path / "missing_input.json", out_file, CLI_EXIT_IO_ERROR),
            (SAMPLE_DECK_PATH, tmp_path / "no_dir" / "nested" / "out.pptx", CLI_EXIT_IO_ERROR),
            (corrupt_theme_json, out_file, CLI_EXIT_IO_ERROR),
        ]
        for in_path, target_out, expected_code in cli_err_cases:
            monkeypatch.setattr(
                sys, "argv", ["slide-engine", "-i", str(in_path), "-o", str(target_out)]
            )
            with pytest.raises(SystemExit) as exc_cli:
                main()
            assert exc_cli.value.code == expected_code

    def test_natural_sort_key_invariants(self) -> None:
        """Verify natural_sort_key orders template IDs and file paths numerically."""
        samples = ["ITEM-100", "ITEM-10", "ITEM-02", "ITEM-01", "ITEM-90", "ITEM-30", "ITEM-COMMON"]
        assert sorted(samples, key=natural_sort_key) == [
            "ITEM-01",
            "ITEM-02",
            "ITEM-10",
            "ITEM-30",
            "ITEM-90",
            "ITEM-100",
            "ITEM-COMMON",
        ]
        files = ["render_item_100.py", "render_item_10.py", "render_item_02.py"]
        assert sorted(files, key=natural_sort_key) == [
            "render_item_02.py",
            "render_item_10.py",
            "render_item_100.py",
        ]


# ======================================================================
# Class 2: Plugin Contract and Design Governance Invariants
# ======================================================================


def _extract_import_from_targets(node: ast.ImportFrom) -> list[tuple[str, list[str]]]:
    """Extract internal or importlib targets from an ast.ImportFrom node."""
    mod = node.module or ""
    names = [a.name for a in node.names]
    if mod.startswith("slide_engine."):
        return [(mod.removeprefix("slide_engine."), names)]
    if mod == "slide_engine" or node.level > 0:
        return [(mod if (node.level > 0 and mod) else name, [name]) for name in names]
    if mod.startswith("importlib"):
        return [("importlib", names)]
    return []


def _extract_internal_imports(tree: ast.AST) -> list[tuple[str, list[str]]]:
    """Extract (target_module_stem, imported_symbol_names) for internal or dynamic imports."""
    imports: list[tuple[str, list[str]]] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name == "slide_engine" or alias.name.startswith("slide_engine."):
                    imports.append((alias.name.removeprefix("slide_engine."), [alias.name]))
                elif alias.name.startswith("importlib"):
                    imports.append(("importlib", [alias.name]))
        elif isinstance(node, ast.ImportFrom):
            imports.extend(_extract_import_from_targets(node))
    return imports


def _has_numeric_literal(node: ast.AST | None) -> bool:
    """Return True if AST subtree contains any int or float literal constant (excluding bool)."""
    if node is None:
        return False
    return any(
        isinstance(sub, ast.Constant)
        and isinstance(sub.value, (int, float))
        and not isinstance(sub.value, bool)
        for sub in ast.walk(node)
    )


def _call_target_name(func: ast.expr) -> str:
    """Resolve simple function or method name from an AST Call func node."""
    if isinstance(func, ast.Name):
        return func.id
    return func.attr if isinstance(func, ast.Attribute) else ""


def _extract_assigned_names(node: ast.AST) -> list[str]:
    """Extract variable target names from Assign or AnnAssign AST nodes."""
    if isinstance(node, ast.Assign):
        return [t.id for t in node.targets if isinstance(t, ast.Name)]
    if isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
        return [node.target.id]
    return []


def _verify_plugin_token_usage(py_file: Path, tree: ast.AST) -> None:
    """Verify plugin does not hardcode numeric font_pt literals or local FONT_PT_* constants."""
    for node in ast.walk(tree):
        for target_name in _extract_assigned_names(node):
            assert not target_name.startswith("FONT_PT_"), (
                f"Local font constant '{target_name}' forbidden in {py_file.name}; "
                f"use SlideMaster.FONT_PT_*."
            )
            if "font" in target_name.lower() or target_name.endswith("_pt"):
                val_node = getattr(node, "value", None)
                assert not _has_numeric_literal(val_node), (
                    f"Numeric literal assigned to font variable '{target_name}' in {py_file.name}"
                )
        if isinstance(node, ast.Call):
            fn_name = _call_target_name(node.func)
            font_args = [
                *(node.args[1:2] if fn_name == "ParagraphSpec" else ()),
                *(node.args[3:4] if fn_name == "add_styled_textbox" else ()),
                *(
                    kw.value
                    for kw in node.keywords
                    if kw.arg == "font_pt" and fn_name in ("ParagraphSpec", "add_styled_textbox")
                ),
            ]
            assert not any(_has_numeric_literal(arg) for arg in font_args), (
                f"Hardcoded numeric font_pt literal in {fn_name} at {py_file.name}:{node.lineno}"
            )


def _verify_dag_and_plugin_ast_governance(pkg_dir: Path) -> None:
    """Verify full 4-layer DAG import rules across all modules and token usage in plugins."""
    for py_file in sorted(pkg_dir.glob("*.py")):
        stem = py_file.stem
        is_plugin = stem.startswith("render_core_")
        allowed = PLUGIN_ALLOWED_IMPORTS if is_plugin else ALLOWED_DAG_IMPORTS.get(stem, frozenset())
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))

        for target_mod, imported_names in _extract_internal_imports(tree):
            if target_mod == "importlib" and not is_plugin:
                continue
            assert target_mod in allowed, (
                f"DAG layer violation in {py_file.name}: imports '{target_mod}' "
                f"(allowed: {sorted(allowed)})"
            )
            if is_plugin and target_mod == "models":
                forbidden = FORBIDDEN_MODEL_CONST_IMPORTS.intersection(imported_names)
                assert not forbidden, (
                    f"Governance violation: {py_file.name} directly imports {sorted(forbidden)}."
                )

        if is_plugin:
            _verify_plugin_token_usage(py_file, tree)


def _assert_supported_field_metadata(meta: Any, field_name: str) -> None:
    """Fail closed if a field metadata object contains unrecognized constraint attributes."""
    active_attrs = {
        attr
        for attr in dir(meta)
        if not attr.startswith("_")
        and not callable(getattr(meta, attr, None))
        and getattr(meta, attr, None) is not None
        and getattr(meta, attr, None) is not False
    }
    unknown = active_attrs - SUPPORTED_META_ATTRS
    assert active_attrs and not unknown, (
        f"Unsupported or unknown constraint metadata on '{field_name}': {meta!r} (unknown: {unknown})"
    )


def _synthesize_seq_or_str_violations(val: Any, meta: Any) -> list[Any]:
    """Synthesize sequence and string boundary violations from a metadata item."""
    out: list[Any] = []
    min_l, max_l = getattr(meta, "min_length", None), getattr(meta, "max_length", None)
    if isinstance(val, (list, tuple)) and val:
        if min_l is not None and int(min_l) > 0:
            out.append(_thaw(val[: int(min_l) - 1]))
        if max_l is not None:
            out.append([_thaw(val[0])] * (int(max_l) + 1))
    elif isinstance(val, str):
        if min_l is not None and int(min_l) > 0:
            out.append("a" * (int(min_l) - 1))
        if max_l is not None and int(max_l) != MAX_TEXT_LEN:
            out.append("a" * (int(max_l) + 1))
        if getattr(meta, "pattern", None) is not None:
            out.append("\x00__INVALID_PATTERN__\n")
        if getattr(meta, "ascii_only", False):
            out.append("非ASCII文字あいう")
    return out


def _synthesize_num_violations(val: Any, meta: Any) -> list[Any]:
    """Synthesize numeric boundary violations (ge, gt, le, lt, multiple_of) from metadata."""
    if not isinstance(val, (int, float)) or isinstance(val, bool):
        return []
    is_int = isinstance(val, int)
    step: int | float = 1 if is_int else 1.0
    out: list[Any] = []
    if (ge := getattr(meta, "ge", None)) is not None:
        out.append((int(ge) if is_int else float(ge)) - step)
    if (gt := getattr(meta, "gt", None)) is not None:
        out.append(int(gt) if is_int else float(gt))
    if (le := getattr(meta, "le", None)) is not None:
        out.append((int(le) if is_int else float(le)) + step)
    if (lt := getattr(meta, "lt", None)) is not None:
        out.append(int(lt) if is_int else float(lt))
    if (mult := getattr(meta, "multiple_of", None)) is not None:
        out.append((int(mult) + 1) if is_int else float(mult) * 1.5)
    return out


def _unwrap_annotated_items(items: Sequence[Any]) -> list[Any]:
    """Flatten FieldInfo.metadata or direct constraint metadata items, skipping validator callables."""
    out: list[Any] = []
    for item in items:
        if callable(item) or getattr(item, "func", None) is not None:
            continue
        inner = getattr(item, "metadata", None)
        if isinstance(inner, (list, tuple)):
            out.extend(inner)
        else:
            out.append(item)
    return out


def _collect_annotation_metadata(
    annotation: Any, *, in_seq: bool = False
) -> tuple[list[Any], list[Any], set[type]]:
    """Extract (top_metas, seq_item_metas, leaf_types) across TypeAliasType, Union, and Annotated."""
    if isinstance(annotation, TypeAliasType):
        return _collect_annotation_metadata(annotation.__value__, in_seq=in_seq)
    origin = get_origin(annotation)
    args = get_args(annotation)
    if origin is Annotated and args:
        sub_top, sub_seq, leaf_t = _collect_annotation_metadata(args[0], in_seq=in_seq)
        extra = _unwrap_annotated_items(args[1:])
        if in_seq:
            return sub_top, [*extra, *sub_seq], leaf_t
        return [*extra, *sub_top], sub_seq, leaf_t
    if origin in (types.UnionType, set) and args:
        tops, seqs, leaves = [], [], set()
        for arg in args:
            if arg is not type(None):
                t, s, l_set = _collect_annotation_metadata(arg, in_seq=in_seq)
                tops.extend(t)
                seqs.extend(s)
                leaves.update(l_set)
        return tops, seqs, leaves
    if origin in (list, Sequence, tuple) and args:
        _, seqs, leaves = _collect_annotation_metadata(args[0], in_seq=True)
        return [], seqs, {list, *leaves}
    return ([], [], {annotation}) if isinstance(annotation, type) else ([], [], set())


def _resolve_probe_value(val: Any, leaf_types: set[type]) -> Any:
    """Return val if non-None, otherwise synthesize a typed fallback value for Optional fields."""
    if val is not None:
        return val
    if int in leaf_types:
        return 0
    if float in leaf_types:
        return 0.0
    if str in leaf_types:
        return "a"
    return ["a"] if list in leaf_types else None


def _synthesize_field_violations(
    base_dict: Mapping[str, Any], field_name: str, finfo: Any, is_literal: bool
) -> list[dict[str, Any]]:
    """Synthesize single-violation payloads from declarative field and element constraints."""
    bad_vals: list[Any] = []
    ann_top_metas, ann_seq_metas, leaf_types = _collect_annotation_metadata(finfo.annotation)
    val = _resolve_probe_value(base_dict.get(field_name), leaf_types)
    if is_literal and not isinstance(val, (list, tuple)):
        bad_vals.append("__invalid_literal__")

    for meta in (*finfo.metadata, *ann_top_metas):
        if getattr(meta, "func", None) is not None:
            continue
        _assert_supported_field_metadata(meta, field_name)
        bad_vals.extend(_synthesize_seq_or_str_violations(val, meta))
        bad_vals.extend(_synthesize_num_violations(val, meta))

    elem_probe = val[0] if (isinstance(val, (list, tuple)) and val) else _resolve_probe_value(None, leaf_types - {list})
    tail = list(_thaw(val[1:])) if (isinstance(val, (list, tuple)) and len(val) > 1) else []
    for emeta in ann_seq_metas:
        _assert_supported_field_metadata(emeta, f"{field_name}[]")
        for bad_elem in (*_synthesize_seq_or_str_violations(elem_probe, emeta), *_synthesize_num_violations(elem_probe, emeta)):
            bad_vals.append([bad_elem, *tail])

    results = [{**_thaw(base_dict), field_name: bv} for bv in bad_vals]
    if finfo.is_required() and field_name in base_dict:
        results.append({k: _thaw(v) for k, v in base_dict.items() if k != field_name})
    return results


def _synthesize_single_violation_payloads(
    base_dict: Mapping[str, Any], model_cls: type[BasePayload]
) -> list[dict[str, Any]]:
    """Recursively synthesize single-constraint-violation payloads across model_cls hierarchy."""
    metas = extract_field_metadata(model_cls)
    synthesized: list[dict[str, Any]] = []
    for k, finfo in model_cls.model_fields.items():
        meta = metas.get(k)
        synthesized.extend(
            _synthesize_field_violations(base_dict, k, finfo, bool(meta and meta.is_literal))
        )
        sub_cls = unwrap_model_type(finfo.annotation)
        val = base_dict.get(k)
        if sub_cls is not None and isinstance(val, Mapping):
            for sub_bad in _synthesize_single_violation_payloads(val, sub_cls):
                synthesized.append({**_thaw(base_dict), k: sub_bad})
        elif (
            sub_cls is not None
            and isinstance(val, (list, tuple))
            and val
            and isinstance(val[0], Mapping)
        ):
            for sub_bad in _synthesize_single_violation_payloads(val[0], sub_cls):
                synthesized.append({**_thaw(base_dict), k: [sub_bad, *_thaw(val[1:])]})
    return synthesized


def _collect_schema_validator_functions(schema: Any) -> list[Callable[..., Any]]:
    """Recursively extract all custom validator functions from a Pydantic core schema."""
    funcs: list[Callable[..., Any]] = []
    match schema:
        case Mapping():
            if str(schema.get("type", "")).startswith("function-"):
                fn_entry = schema.get("function")
                fn = fn_entry.get("function") if isinstance(fn_entry, Mapping) else fn_entry
                if callable(fn) and getattr(fn, "__name__", "") != "_freeze_value":
                    funcs.append(fn)
            for k, v in schema.items():
                if k != "metadata":
                    funcs.extend(_collect_schema_validator_functions(v))
        case list() | tuple():
            for item in schema:
                funcs.extend(_collect_schema_validator_functions(item))
    return funcs


def _extract_expected_raise_sites(model_cls: type[BasePayload]) -> set[tuple[str, range]]:
    """Extract (source_file, line_range) for every raise statement across all custom validators."""
    sites: set[tuple[str, range]] = set()
    for fn in _collect_schema_validator_functions(model_cls.__pydantic_core_schema__):
        src_file = inspect.getsourcefile(fn) or ""
        lines, start_line = inspect.getsourcelines(fn)
        tree = ast.parse(textwrap.dedent("".join(lines)))
        for node in ast.walk(tree):
            if isinstance(node, ast.Raise):
                lo = start_line + node.lineno - 1
                hi = start_line + (node.end_lineno or node.lineno)
                sites.add((src_file, range(lo, hi)))
    return sites


def _extract_traceback_raise_site(exc: ValidationError) -> tuple[str, int] | None:
    """Extract innermost (filename, lineno) from a ValidationError's underlying cause traceback."""
    err_obj = exc.errors()[0].get("ctx", {}).get("error")
    tb = getattr(err_obj, "__traceback__", None)
    if tb is None:
        return None
    while tb.tb_next is not None:
        tb = tb.tb_next
    return tb.tb_frame.f_code.co_filename, tb.tb_lineno


def _verify_invalid_samples_single_violation(tid: str, spec: TemplateSpec) -> None:
    """Verify schema-synthesized and distinct imperative invalid payloads cover every raise branch."""
    model_cls = spec.payload_type
    expected_sites = _extract_expected_raise_sites(model_cls)
    fn_count = len(set(_collect_schema_validator_functions(model_cls.__pydantic_core_schema__)))
    required_count = max(fn_count, len(expected_sites))
    assert len(spec.invalid_sample_payloads) >= required_count, (
        f"{tid} requires at least {required_count} invalid_sample_payloads, "
        f"got {len(spec.invalid_sample_payloads)}"
    )

    explicit_signatures: set[tuple[tuple[int | str, ...], str, str]] = set()
    covered_sites: set[tuple[str, range]] = set()
    for explicit_payload in spec.invalid_sample_payloads:
        with pytest.raises(ValidationError) as exc_info:
            model_cls.model_validate(explicit_payload)
        errs = exc_info.value.errors()
        assert len(errs) == 1, (
            f"{tid} explicit invalid payload violated multiple constraints: {errs}"
        )
        sig = (tuple(errs[0]["loc"]), errs[0]["type"], errs[0]["msg"])
        assert sig not in explicit_signatures, f"{tid} duplicate invalid_sample_payloads: {sig}"
        explicit_signatures.add(sig)
        if (hit := _extract_traceback_raise_site(exc_info.value)) is not None:
            for site in expected_sites:
                if hit[0] == site[0] and hit[1] in site[1]:
                    covered_sites.add(site)

    assert covered_sites == expected_sites, (
        f"{tid} invalid_sample_payloads missed custom validator raise branch(es): "
        f"covered {len(covered_sites)}/{len(expected_sites)}"
    )

    synthesized = _synthesize_single_violation_payloads(spec.sample_payload, model_cls)
    assert len(synthesized) + len(explicit_signatures) >= 1
    for invalid_payload in synthesized:
        with pytest.raises(ValidationError) as exc_info:
            model_cls.model_validate(invalid_payload)
        assert len(exc_info.value.errors()) == 1


def _verify_constraint_synthesizer_and_fail_closed() -> None:
    """Verify synthesis of gt/lt/multiple_of/pattern/ascii_only/Optional/seq and fail-closed."""

    def _positive_even(v: int) -> int:
        if v < 0:
            raise ValueError("must be non-negative")
        if v % 2 != 0:
            raise ValueError("must be even")
        return v

    class _ConstraintProbe(BasePayload):
        pos: float = Field(gt=0.0, lt=10.0)
        even: int = Field(multiple_of=2)
        code: Annotated[str, StringConstraints(min_length=2, max_length=5, pattern=r"^[A-Z]+$")]
        ascii_tag: Annotated[str, StringConstraints(ascii_only=True)] = "TAG"
        opt_num: int | None = Field(default=None, ge=0)
        seq_items: list[Annotated[int, Field(gt=0)]] = [1, 2]
        after_val: Annotated[int, AfterValidator(_positive_even)] = 2

    sample = {"pos": 5.0, "even": 4, "code": "ABC", "ascii_tag": "TAG", "opt_num": None, "seq_items": [1, 2], "after_val": 2}
    synthesized = _synthesize_single_violation_payloads(sample, _ConstraintProbe)
    expected_bad_fields = {"pos", "even", "code", "ascii_tag", "opt_num", "seq_items"}
    violated_fields: set[str] = set()
    for bad in synthesized:
        with pytest.raises(ValidationError) as exc_info:
            _ConstraintProbe.model_validate(bad)
        errs = exc_info.value.errors()
        assert len(errs) == 1
        violated_fields.add(str(errs[0]["loc"][0]))
    assert expected_bad_fields <= violated_fields
    expected_after_raises = 2
    assert len(_extract_expected_raise_sites(_ConstraintProbe)) == expected_after_raises

    class _UnknownMeta:
        custom_unsupported_rule = True

    with pytest.raises(AssertionError, match="Unsupported or unknown constraint metadata"):
        _assert_supported_field_metadata(_UnknownMeta(), "probe_field")
def _verify_non_split_rejection(tid: str, spec: TemplateSpec) -> None:
    """Verify non-split-capable template rejects horizontal split in both pane positions."""
    pairs: list[tuple[str, Any, str, Any]] = [(tid, spec.sample_payload, tid, spec.sample_payload)]
    other_tid = next((k for k, v in TEMPLATE_REGISTRY.items() if v.supports_split), None)
    if other_tid is not None:
        other_p = effective_secondary_payload(TEMPLATE_REGISTRY[other_tid])
        pairs.extend(
            [
                (tid, spec.sample_payload, other_tid, other_p),
                (other_tid, other_p, tid, spec.sample_payload),
            ]
        )
    for l_id, l_p, r_id, r_p in pairs:
        with pytest.raises(ValidationError, match="does not support horizontal split"):
            SlideDefinition.model_validate(
                {
                    "template_id": l_id,
                    "payload": l_p,
                    "right_template_id": r_id,
                    "right_payload": r_p,
                }
            )


def _assert_json_schema_strings_bounded(node: Any, ceiling: int, ctx: str) -> None:
    """Recursively verify every non-Literal string schema node enforces exact SafeText maxLength == ceiling."""
    if isinstance(node, dict):
        if node.get("type") == "string" and "enum" not in node and "const" not in node:
            max_len = node.get("maxLength")
            assert isinstance(max_len, int) and max_len == ceiling, (
                f"String schema at {ctx} must use SafeText (maxLength == {ceiling}), got {max_len}"
            )
        for k, v in node.items():
            _assert_json_schema_strings_bounded(v, ceiling, f"{ctx}.{k}")
    elif isinstance(node, list):
        for idx, item in enumerate(node):
            _assert_json_schema_strings_bounded(item, ceiling, f"{ctx}[{idx}]")


def _has_unconstrained_float_field(model_cls: type[BasePayload]) -> bool:
    """Return True if model_cls hierarchy contains a float field without ge/gt lower bounds."""
    visited: set[type[BasePayload]] = set()
    stack: list[type[BasePayload]] = [model_cls]
    while stack:
        cls = stack.pop()
        if cls in visited:
            continue
        visited.add(cls)
        for finfo in cls.model_fields.values():
            if _is_float_annotation(finfo.annotation):
                has_lower = any(
                    getattr(m, "ge", None) is not None or getattr(m, "gt", None) is not None
                    for m in finfo.metadata
                )
                if not has_lower:
                    return True
            if (sub := unwrap_model_type(finfo.annotation)) is not None:
                stack.append(sub)
    return False


def _build_mutation_payload_suite(spec: TemplateSpec, is_secondary: bool) -> dict[str, BasePayload]:
    """Build suite of distinct mutated payloads for rendering and geometry probing."""
    base_dict: dict[str, Any] = _thaw(
        effective_secondary_payload(spec) if is_secondary else spec.sample_payload
    )
    model_cls = spec.payload_type
    mutations: dict[str, BasePayload] = {
        "standard": model_cls.model_validate(base_dict),
        "1_char": model_cls.model_validate(mutate_payload_strings(base_dict, model_cls, 1)),
        "300_chars": model_cls.model_validate(
            mutate_payload_strings(base_dict, model_cls, LONG_TEXT_PASSTHROUGH_LEN)
        ),
        "opt_stripped": model_cls.model_validate(strip_optional_fields(base_dict, model_cls)),
    }

    expect_numeric = _has_unconstrained_float_field(model_cls)
    for name, num_val in (
        ("num_zero", 0.0),
        ("num_neg", -100.0),
        ("num_mixed", [100.0, -50.0, -0.01, 10.0]),
        ("num_all_neg_mixed", [-100.0, -50.0, -0.01, -150.01]),
    ):
        mutated_dict = mutate_payload_numbers(base_dict, model_cls, num_val)
        if expect_numeric:
            assert mutated_dict != base_dict, (
                f"Numeric mutation '{name}' silently collapsed on {model_cls.__name__}"
            )
        if mutated_dict != base_dict:
            mutations[name] = model_cls.model_validate(mutated_dict)
    return mutations


def _get_template_probe_configurations(
    spec: TemplateSpec,
) -> list[tuple[str, BoundingBox, bool]]:
    """Determine (config_name, box, is_secondary) combinations to test all supported layouts."""
    _, body_box_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)
    box_left, box_right = SlideMaster.CONTENT_BOX.split_horizontal()
    configs: list[tuple[str, BoundingBox, bool]] = [
        ("CONTENT_BOX:standard", SlideMaster.CONTENT_BOX, False),
        ("CONTENT_BOX_WITH_LEAD:standard", body_box_lead, False),
    ]
    if spec.supports_split:
        configs.extend(
            [
                ("CONTENT_BOX_LEFT_HALF:split", box_left, True),
                ("CONTENT_BOX_RIGHT_HALF:split", box_right, True),
            ]
        )
    elif has_secondary_layout(spec):
        configs.extend(
            [
                ("CONTENT_BOX:secondary", SlideMaster.CONTENT_BOX, True),
                ("CONTENT_BOX_WITH_LEAD:secondary", body_box_lead, True),
            ]
        )
    return configs


def _shapes_overlap(a: Any, b: Any, tol: int = EMU_ROUNDING_TOLERANCE) -> bool:
    """Return True if two shapes overlap by more than tol EMU in both dimensions."""
    sep_h = (a.left + a.width <= b.left + tol) or (b.left + b.width <= a.left + tol)
    sep_v = (a.top + a.height <= b.top + tol) or (b.top + b.height <= a.top + tol)
    return not (sep_h or sep_v)


def _assert_pairwise_disjoint(items: Sequence[Any], tol: int, msg: str) -> None:
    """Assert that no two shapes in items overlap by more than tol EMU."""
    for idx, s1 in enumerate(items):
        for s2 in items[idx + 1 :]:
            assert not _shapes_overlap(s1, s2, tol), msg


def _assert_shapes_geometry(
    shapes: Sequence[Any], container: BoundingBox, tid: str, box_name: str
) -> None:
    """Assert 1 EMU container containment and 2D non-overlapping invariants for all shapes."""
    tol = EMU_ROUNDING_TOLERANCE
    for idx, s in enumerate(shapes):
        assert s.left >= container.left - tol and s.top >= container.top - tol, (
            f"Overhang {tid}:{idx}"
        )
        assert s.left + s.width <= container.right + tol, f"Right overhang {tid} ({box_name}):{idx}"
        assert s.top + s.height <= container.bottom + tol, (
            f"Bottom overhang {tid} ({box_name}):{idx}"
        )

    text_shapes = [
        s for s in shapes if getattr(s, "has_text_frame", False) and s.text_frame.text.strip()
    ]
    data_shapes = [
        s for s in shapes if getattr(s, "has_table", False) or getattr(s, "has_chart", False)
    ]
    bg_shapes = [s for s in shapes if s not in text_shapes and s not in data_shapes]

    _assert_pairwise_disjoint(text_shapes, tol, f"Textboxes overlap in {tid} ({box_name})")
    _assert_pairwise_disjoint(bg_shapes, tol, f"Background shapes overlap in {tid} ({box_name})")

    for d in data_shapes:
        for other in shapes:
            if other is not d:
                assert not _shapes_overlap(d, other, tol), (
                    f"Table/Chart overlaps another shape in {tid} ({box_name})"
                )

    for t in text_shapes:
        for bg in bg_shapes:
            if _shapes_overlap(t, bg, tol):
                cont_h = bg.left - tol <= t.left and t.left + t.width <= bg.left + bg.width + tol
                cont_v = bg.top - tol <= t.top and t.top + t.height <= bg.top + bg.height + tol
                assert cont_h and cont_v, f"Textbox collides with card/bar in {tid} ({box_name})"


def _extract_slide_typography(shapes: Sequence[Any], tid: str, ctx: str) -> list[Length]:
    """Validate and extract font.size sequence across all text frames and table cells on a slide."""
    tfs = [s.text_frame for s in shapes if s.has_text_frame]
    for s in shapes:
        if s.has_table:
            tfs.extend(c.text_frame for c in s.table.iter_cells())

    sizes: list[Length] = []
    for tf in tfs:
        for p in tf.paragraphs:
            if not p.text or not p.text.strip():
                continue
            assert isinstance(p.font.size, Length) and p.font.size in ALLOWED_FONT_SIZES, (
                f"Invalid font.size in {tid} ({ctx})"
            )
            assert isinstance(p.line_spacing, Length), f"Missing line_spacing in {tid} ({ctx})"
            expected_spacing = int(p.font.size * SlideMaster.LINE_HEIGHT_MULTIPLIER)
            assert abs(int(p.line_spacing) - expected_spacing) <= LINE_SPACING_EMU_TOLERANCE
            sizes.append(p.font.size)
    return sizes


class TestPluginContractInvariants:
    """Plugin design governance invariants: discovery, signatures, schema defenses, geometry, and typography."""

    def test_plugin_discovery_signatures_and_metadata_contract(self) -> None:
        """Verify bijective template resolution, zero CORE-00, signatures, DAG imports, and Japanese summaries."""
        dispatch_table = build_dynamic_dispatch_table()
        expected_tids = {
            f"CORE-{p.stem.removeprefix('render_core_').upper()}"
            for p in PKG_DIR.glob("render_core_*.py")
        }
        assert set(TEMPLATE_REGISTRY.keys()) == set(dispatch_table.keys()) == expected_tids
        assert len(expected_tids) >= 1
        assert "CORE-00" not in TEMPLATE_REGISTRY and not (PKG_DIR / "render_core_00.py").exists()

        for tid, spec in TEMPLATE_REGISTRY.items():
            assert not getattr(spec, "is_fallback", False)
            assert (
                isinstance(spec.summary_ja, str)
                and len(spec.summary_ja.strip()) >= MIN_SUMMARY_JA_LEN
            )
            assert any(
                "\u3040" <= ch <= "\u30ff" or "\u4e00" <= ch <= "\u9fff" for ch in spec.summary_ja
            )

            sig = inspect.signature(dispatch_table[tid])
            assert list(sig.parameters.keys()) == ["slide", "payload", "box"]
            assert sig.return_annotation in (None, "None", type(None))

        _verify_dag_and_plugin_ast_governance(PKG_DIR)
        _verify_constraint_synthesizer_and_fail_closed()

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_schema_validation_defenses(self, tid: str) -> None:
        """Verify single-violation invalid samples, forbid extra fields, DoS/NaN/Inf defense, and optional stripping."""
        spec = TEMPLATE_REGISTRY[tid]
        model_cls = spec.payload_type
        _verify_invalid_samples_single_violation(tid, spec)

        with pytest.raises(ValidationError, match="Extra inputs are not permitted"):
            model_cls.model_validate({**spec.sample_payload, "__extra__": "invalid"})

        if not spec.supports_split:
            _verify_non_split_rejection(tid, spec)

        _assert_json_schema_strings_bounded(model_cls.model_json_schema(), MAX_TEXT_LEN, tid)
        assert model_cls.model_validate(
            mutate_payload_strings(spec.sample_payload, model_cls, MAX_TEXT_LEN)
        )
        with pytest.raises(ValidationError):
            model_cls.model_validate(
                mutate_payload_strings(spec.sample_payload, model_cls, MAX_TEXT_LEN + 1)
            )
        assert model_cls.model_validate(strip_optional_fields(spec.sample_payload, model_cls))

        for extreme in (float("nan"), float("inf")):
            mutated, injected = mutate_payload_extremes(spec.sample_payload, model_cls, extreme)
            if injected:
                with pytest.raises(ValidationError):
                    model_cls.model_validate(mutated)

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_geometry_and_typography_invariants(self, tid: str) -> None:
        """Verify 1 EMU containment, 2D non-overlapping, allowed typography, 1-vs-300 stability, and compact scaling."""
        spec = TEMPLATE_REGISTRY[tid]
        render_fn = build_dynamic_dispatch_table()[tid]
        std_fonts: set[Length] = set()
        sec_fonts: set[Length] = set()

        for cfg_name, box, is_secondary in _get_template_probe_configurations(spec):
            mutations = _build_mutation_payload_suite(spec, is_secondary)
            sizes_by_mut: dict[str, list[Length]] = {}
            has_chart = False

            for mut_name, payload in mutations.items():
                slide = add_clean_slide(create_presentation())
                render_fn(slide, payload, box)
                shapes = list(slide.shapes)
                ctx = f"{cfg_name}:{mut_name}"
                _assert_shapes_geometry(shapes, box, tid, ctx)
                sizes_by_mut[mut_name] = _extract_slide_typography(shapes, tid, ctx)
                has_chart = has_chart or any(s.has_chart for s in shapes)

            if not has_chart:
                assert len(sizes_by_mut["1_char"]) > 0
                if not is_secondary and not std_fonts:
                    std_fonts = set(sizes_by_mut["standard"])
                elif is_secondary and not sec_fonts:
                    sec_fonts = set(sizes_by_mut["standard"])

            assert sizes_by_mut["1_char"] == sizes_by_mut["300_chars"], (
                f"Typography drifted between 1-char and 300-char mutations in {tid} ({cfg_name})"
            )

        if std_fonts and sec_fonts:
            if tid in FONT_SWITCH_EXCEPTION_TIDS:
                assert sorted(sec_fonts) < sorted(std_fonts), (
                    f"Exception template {tid} must compact its font size in secondary layout"
                )
            else:
                assert sec_fonts == std_fonts, (
                    f"Non-exception template {tid} unlawfully switched font sizes: "
                    f"{std_fonts} vs {sec_fonts}"
                )


# ======================================================================
# Class 3: Devtools Offline Calculation and Zero-Drift Invariants
# ======================================================================

ALL_CALCULATED_RULES: Final[list[FieldLimit]] = collect_all_rules(TEMPLATE_REGISTRY)
FORBIDDEN_CORE_TID_RE: Final[re.Pattern[str]] = re.compile(r"^CORE-(?!COMMON$)[A-Z0-9]+$")


def _collect_marker_paths(data: Any) -> set[str]:
    """Recursively collect canonical field paths from __FIELD:<path>__ markers in data."""
    paths: set[str] = set()
    match data:
        case str() if data.startswith("__FIELD:") and data.endswith("__"):
            paths.add(data[8:-2])
        case Mapping():
            for v in data.values():
                paths.update(_collect_marker_paths(v))
        case list() | tuple():
            for item in data:
                paths.update(_collect_marker_paths(item))
    return paths


def _find_forbidden_ast_literals(file_path: Path) -> list[tuple[int, str]]:
    """Scan AST of a core Python module for hardcoded template ID string literals."""
    tree = ast.parse(file_path.read_text(encoding="utf-8"), filename=str(file_path))
    return [
        (getattr(node, "lineno", 0), node.value)
        for node in ast.walk(tree)
        if isinstance(node, ast.Constant)
        and isinstance(node.value, str)
        and FORBIDDEN_CORE_TID_RE.match(node.value) is not None
    ]


def _assert_audit_deck_contracts(
    deck: PresentationDeck,
    registry: Mapping[str, TemplateSpec],
    *,
    verify_render: bool = False,
) -> None:
    """Verify visual audit deck covers single, split, and dense modes strictly within registry."""
    registry_keys = set(registry.keys())
    single_counts: dict[str, int] = {}
    split_covered: set[str] = set()

    for slide in deck.slides:
        assert slide.template_id in registry_keys
        if slide.right_template_id is None:
            single_counts[slide.template_id] = single_counts.get(slide.template_id, 0) + 1
        else:
            assert slide.right_template_id in registry_keys
            split_covered.update((slide.template_id, slide.right_template_id))

    for tid, spec in registry.items():
        assert single_counts.get(tid, 0) >= 1
        assert (tid in split_covered) == spec.supports_split
        if has_secondary_layout(spec) and not spec.supports_split:
            assert single_counts.get(tid, 0) >= MIN_DENSE_APPEARANCES

    if verify_render:
        prs, _ = generate_presentation(deck)
        assert len(prs.slides) == len(deck.slides)


def _verify_secondary_variant_contracts() -> None:
    """Verify resolve_secondary_variant and has_secondary_layout across synthetic and live specs."""

    class _DummyPayload(BasePayload):
        text: str = Field(default="x")

    base_kwargs: dict[str, Any] = {
        "payload_type": _DummyPayload,
        "description": "Dummy",
        "summary_ja": "ダミー仕様検証",
        "sample_payload": {"text": "a"},
    }
    spec_none = TemplateSpec(**base_kwargs, supports_split=False)
    spec_split = TemplateSpec(**base_kwargs, supports_split=True)
    spec_dense = TemplateSpec(
        **base_kwargs,
        supports_split=False,
        secondary_sample_payload={"text": "b"},
    )
    assert (resolve_secondary_variant(spec_none), has_secondary_layout(spec_none)) == (
        "none",
        False,
    )
    assert (resolve_secondary_variant(spec_split), has_secondary_layout(spec_split)) == (
        "split",
        True,
    )
    assert (resolve_secondary_variant(spec_dense), has_secondary_layout(spec_dense)) == (
        "dense",
        True,
    )

    variants = {resolve_secondary_variant(spec) for spec in TEMPLATE_REGISTRY.values()}
    assert variants <= {"none", "split", "dense"}
    for spec in TEMPLATE_REGISTRY.values():
        assert has_secondary_layout(spec) is (resolve_secondary_variant(spec) != "none")


def _verify_reverse_calc_physical_and_monotonic_bounds(
    tid: str,
    spec: TemplateSpec,
    limits: Sequence[FieldLimit],
    metas: Mapping[str, FieldMeta],
    dispatch_table: Mapping[str, Any],
    *,
    is_secondary: bool,
) -> None:
    """Verify safety-factor caps, quota ceilings, physical box area bounds, and split monotonicity."""
    for lim in limits:
        assert 1 <= lim.rec_chars <= lim.max_chars and lim.font_pt > 0
        meta = metas.get(lim.field_path)
        if meta is not None and meta.quota is not None and lim.max_chars > MIN_QUOTA_FLOOR:
            assert lim.max_chars <= meta.quota[0] and lim.rec_chars <= meta.quota[1]

    # Physical area & paragraph safety-factor bound per observed stack in active layout mode
    render_fn = dispatch_table[tid]
    layout_mode: Literal["single", "secondary"] = "secondary" if is_secondary else "single"
    payload_obj = spec.payload_type.model_validate(
        create_marked_payload(tid, is_secondary=is_secondary)
    )
    base_box = SlideMaster.get_body_box_with_lead(spec.renders_header)[1]
    target_box = (
        base_box.split_horizontal(0.5)[0]
        if (is_secondary and resolve_secondary_variant(spec) == "split")
        else base_box
    )

    def _check_area(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        stack_lims = calculate_stack_limits(box, specs, tid, layout_mode, dict(metas), {})
        box_area_pt2 = box.width.pt * box.height.pt
        for lim in stack_lims:
            min_char_w = lim.font_pt * SlideMaster.FONT_WIDTH_RATIO_SECONDARY
            line_h = lim.font_pt * SlideMaster.LINE_HEIGHT_MULTIPLIER
            if lim.max_chars > MIN_QUOTA_FLOOR:
                assert lim.max_chars * min_char_w <= box.width.pt * max(
                    1, math.floor(box.height.pt / line_h)
                )
                assert (lim.max_chars * min_char_w * line_h) <= box_area_pt2 * 1.05
        if len(stack_lims) == 1 and stack_lims[0].max_chars > MIN_QUOTA_FLOOR:
            s_lim = stack_lims[0]
            factor = HEADING_SAFETY_FACTOR if s_lim.is_heading else BODY_SAFETY_FACTOR
            assert s_lim.rec_chars <= max(1, math.floor(s_lim.max_chars * factor))

    with observe_layout(_check_area):
        render_fn(add_clean_slide(create_presentation()), payload_obj, target_box)

    # Split width monotonicity under identical payload (narrower box -> <= char capacity)
    if not is_secondary and spec.supports_split:
        full_raw: list[FieldLimit] = []
        split_raw: list[FieldLimit] = []
        with observe_layout(
            lambda b, s: full_raw.extend(
                calculate_stack_limits(b, s, tid, "single", dict(metas), {})
            )
        ):
            render_fn(add_clean_slide(create_presentation()), payload_obj, base_box)
        with observe_layout(
            lambda b, s: split_raw.extend(
                calculate_stack_limits(b, s, tid, "secondary", dict(metas), {})
            )
        ):
            render_fn(
                add_clean_slide(create_presentation()),
                payload_obj,
                base_box.split_horizontal(0.5)[0],
            )
        full_map = {lim.field_path: lim for lim in full_raw}
        split_map = {lim.field_path: lim for lim in split_raw}
        for fpath, flim in full_map.items():
            slim = split_map[fpath]
            assert slim.max_chars <= flim.max_chars and slim.rec_chars <= flim.rec_chars


class TestDevtoolsZeroDriftInvariants:
    """Devtools design invariants: metadata extraction, marker capture, core AST purity, and zero-drift sync."""

    def test_devtools_metadata_header_and_quota_invariants(self) -> None:
        """Verify FieldMeta extraction, None-spec stack budget parity, CORE-COMMON header bounds, and quota non-collapse."""
        expected_ratio = 0.30

        class SubItem(BasePayload):
            name: str = Field(description="アイテム名")
            unit: str = Field(
                default="円",
                description="単位",
                json_schema_extra=dict[str, Any](ratio_quota=expected_ratio, quota=[6, 4]),
            )
            kind: Literal["A", "B"] = Field(default="A")
            bad_quota: str = Field(
                default="x", json_schema_extra=dict[str, Any](quota=(True, False))
            )

        class RootPayload(BasePayload):
            grouped_item: SubItem = Field(json_schema_extra={"rule_group": "custom_group"})

        metas = extract_field_metadata(RootPayload)
        assert (metas["custom_group.unit"].quota, metas["custom_group.unit"].ratio_quota) == (
            (6, 4),
            expected_ratio,
        )
        assert metas["custom_group.kind"].is_literal is True
        assert metas["custom_group.bad_quota"].quota is None
        assert metas["grouped_item.name"].description == "アイテム名"

        fm = FieldMeta(field_path="t", description="セル ({num_headers}列 × {num_rows}行)")
        assert fm.format_description(num_headers=4, num_rows=6) == "セル (4列 × 6行)"
        assert fm.format_description(num_headers=4) == "セル (4列 × {num_rows}行)"

        box = SlideMaster.CONTENT_BOX
        dummy_meta = {"body": FieldMeta(field_path="body", description="Body")}
        assert calculate_stack_limits(
            box, [ParagraphSpec("__FIELD:body__")], "CORE-COMMON", "single", dummy_meta, {}
        ) == calculate_stack_limits(
            box,
            [ParagraphSpec(None, bold=True, space_after_pt=100.0), ParagraphSpec("__FIELD:body__")],
            "CORE-COMMON",
            "single",
            dummy_meta,
            {},
        )

        header_limits = calculate_header_limits()
        assert {lim.template_id for lim in header_limits} == {"CORE-COMMON"}
        assert {lim.field_path for lim in header_limits} == {"title", "subtitle", "lead_text"}
        assert all(1 <= h.rec_chars <= h.max_chars and h.font_pt > 0 for h in header_limits)

        for tid, spec in TEMPLATE_REGISTRY.items():
            for path, meta in extract_field_metadata(spec.payload_type).items():
                if meta.quota is not None and path == meta.field_path:
                    q_max, q_rec = meta.quota
                    matched = [
                        lim
                        for lim in ALL_CALCULATED_RULES
                        if lim.template_id == tid and lim.field_path == path
                    ]
                    assert matched
                    for lim in matched:
                        assert lim.rec_chars >= min(q_rec, MIN_QUOTA_FLOOR)
                        assert lim.max_chars >= min(q_max, MIN_QUOTA_FLOOR)

    def test_marker_budget_ratio_quota_and_variant_classification(self) -> None:
        """Verify ratio_quota enforcement, multi-quota budget conservation, case-folded markers, and secondary variants."""
        # 100pt wide box @ 10pt heading -> max_chars=10, rec_chars=9
        box_100pt = BoundingBox(Length(0), Length(0), Length(Pt(100.0)), Length(Pt(30.0)))
        ratio_metas = {
            "val": FieldMeta(field_path="val"),
            "unitCode": FieldMeta(field_path="unitCode", quota=(6, 4), ratio_quota=0.25),
            "share": FieldMeta(field_path="share", ratio_quota=0.30),
        }

        # ratio_quota (floor(10*0.25)=2, floor(9*0.25)=2) tighter than quota (6, 4), plus case-mutated marker
        combined = calculate_stack_limits(
            box_100pt,
            [ParagraphSpec("__FIELD:VAL____field:UNITCODE__", font_pt=10.0, bold=True)],
            "CORE-COMMON",
            "single",
            ratio_metas,
            {},
        )
        by_path = {lim.field_path: (lim.max_chars, lim.rec_chars) for lim in combined}
        assert by_path["unitCode"] == (2, 2)
        assert by_path["val"] == (8, 7)

        # Standalone ratio_quota without fixed quota tuple
        ratio_only = calculate_stack_limits(
            box_100pt,
            [ParagraphSpec("__FIELD:val____FIELD:share__", font_pt=10.0, bold=True)],
            "CORE-COMMON",
            "single",
            ratio_metas,
            {},
        )
        ratio_map = {lim.field_path: (lim.max_chars, lim.rec_chars) for lim in ratio_only}
        assert ratio_map["share"] == (3, 2)
        assert ratio_map["val"] == (7, 7)

        # Tight box (60pt @ 10pt -> max_chars=6, rec_chars=5) with two large quotas + one main field
        box_60pt = BoundingBox(Length(0), Length(0), Length(Pt(60.0)), Length(Pt(30.0)))
        multi_quota_metas = {
            "q1": FieldMeta(field_path="q1", quota=(5, 4)),
            "q2": FieldMeta(field_path="q2", quota=(5, 4)),
            "main": FieldMeta(field_path="main"),
        }
        tight_limits = calculate_stack_limits(
            box_60pt,
            [ParagraphSpec("__FIELD:q1____FIELD:q2____FIELD:main__", font_pt=10.0, bold=True)],
            "CORE-COMMON",
            "single",
            multi_quota_metas,
            {},
        )
        tight_max_budget = 6
        tight_rec_budget = 5
        assert sum(lim.max_chars for lim in tight_limits) <= tight_max_budget
        assert sum(lim.rec_chars for lim in tight_limits) <= tight_rec_budget
        assert all(1 <= lim.rec_chars <= lim.max_chars for lim in tight_limits)

        _verify_secondary_variant_contracts()

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_all_injected_field_markers_captured(self, tid: str) -> None:
        """Verify 100% of injected __FIELD:<path>__ markers are captured and obey physical/monotonic bounds."""
        spec = TEMPLATE_REGISTRY[tid]
        dispatch_table = build_dynamic_dispatch_table()
        metas = extract_field_metadata(spec.payload_type)

        for is_secondary in (False, True):
            if is_secondary and not has_secondary_layout(spec):
                continue

            expected_paths = _collect_marker_paths(create_marked_payload(tid, is_secondary))
            limits = run_template_reverse_calculation(tid, spec, is_secondary, dispatch_table)
            assert {lim.field_path for lim in limits} == expected_paths
            _verify_reverse_calc_physical_and_monotonic_bounds(
                tid, spec, limits, metas, dispatch_table, is_secondary=is_secondary
            )

    def test_core_modules_zero_template_id_literals(self) -> None:
        """Verify all non-plugin core modules contain zero hardcoded template IDs (including CORE-00)."""
        core_files = [
            p for p in sorted(PKG_DIR.glob("*.py")) if not p.name.startswith("render_core_")
        ]
        assert len(core_files) > 0
        for py_file in core_files:
            violations = _find_forbidden_ast_literals(py_file)
            assert not violations, f"Hardcoded template IDs in {py_file.name}: {violations}"

    def test_devtools_odd_split_subset_pairing(self) -> None:
        """Verify odd-count split-capable subsets pair cleanly with wrap-around in visual and sample decks."""
        split_keys = [
            k
            for k, v in sorted(TEMPLATE_REGISTRY.items(), key=lambda it: natural_sort_key(it[0]))
            if v.supports_split
        ]
        if not split_keys:
            return
        odd_count = ODD_SUBSET_SIZE if len(split_keys) >= ODD_SUBSET_SIZE else 1
        subset = {k: TEMPLATE_REGISTRY[k] for k in split_keys[:odd_count]}
        limits = collect_all_rules(subset)
        assert {lim.template_id for lim in limits} == set(subset.keys()) | {"CORE-COMMON"}
        _assert_audit_deck_contracts(build_visual_audit_deck(limits, registry=subset), subset)
        _assert_audit_deck_contracts(build_sample_deck(registry=subset), subset)

    def test_rules_markdown_zero_drift_and_visual_deck(self, tmp_path: Path) -> None:
        """Verify zero-drift across AI_SLIDE_RULES.md, sample_deck.json, README.md catalog, and CLI sync."""
        md = generate_rules_markdown(TEMPLATE_REGISTRY, ALL_CALCULATED_RULES)
        assert md == generate_rules_markdown(TEMPLATE_REGISTRY, ALL_CALCULATED_RULES)

        for tid in TEMPLATE_REGISTRY:
            assert f"`{tid}`" in md
        table_rows = [line for line in md.splitlines() if line.startswith("| `CORE-")]
        assert len(table_rows) == len(TEMPLATE_REGISTRY) + len(ALL_CALCULATED_RULES)

        repo_root = Path(__file__).resolve().parent.parent
        rules_path = repo_root / "artifacts" / "AI_SLIDE_RULES.md"
        assert rules_path.read_text(encoding="utf-8") == md, (
            "artifacts/AI_SLIDE_RULES.md is out of sync with devtools output. "
            "Run 'python -m slide_engine.devtools' to update."
        )

        sample_json = generate_sample_deck_json(TEMPLATE_REGISTRY)
        assert SAMPLE_DECK_PATH.read_text(encoding="utf-8") == sample_json, (
            "examples/sample_deck.json is out of sync with devtools output. "
            "Run 'python -m slide_engine.devtools' to update."
        )
        _assert_audit_deck_contracts(build_sample_deck(TEMPLATE_REGISTRY), TEMPLATE_REGISTRY)

        readme_path = repo_root / "README.md"
        readme_text = readme_path.read_text(encoding="utf-8")
        assert readme_text == sync_markdown_catalog(readme_text, TEMPLATE_REGISTRY), (
            "README.md template catalog is out of sync with devtools output. "
            "Run 'python -m slide_engine.devtools' to update."
        )
        assert check_artifacts_sync(repo_root) == []
        assert devtools_main(["--check"]) == 0

        with pytest.raises(ValueError, match="markers"):
            sync_markdown_catalog("# Missing Markers\n", TEMPLATE_REGISTRY)

        sandbox_readme = tmp_path / "README.md"
        sandbox_readme.write_text(
            f"# Doc\n{CATALOG_START_MARKER}\nstale\n{CATALOG_END_MARKER}\n",
            encoding="utf-8",
        )
        assert set(check_artifacts_sync(tmp_path)) == {
            "artifacts/AI_SLIDE_RULES.md",
            "examples/sample_deck.json",
            "README.md",
        }
        written = sync_all_artifacts(tmp_path, write_pptx=False)
        assert "artifacts/visual_check_deck.pptx" not in written
        assert check_artifacts_sync(tmp_path) == []

        deck = build_visual_audit_deck(ALL_CALCULATED_RULES)
        _assert_audit_deck_contracts(deck, TEMPLATE_REGISTRY, verify_render=True)

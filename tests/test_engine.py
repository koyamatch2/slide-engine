"""Comprehensive test suite for Slide Engine.

Verifies:
1. TestCoreEngineInvariants: Core engine pipeline, geometric calculations, pure planning functions,
   ShapeBuilder contracts, deck structural defenses, LayoutObserver safety, and CLI telemetry.
2. TestPluginContractInvariants: Bijective template discovery, DAG import purity, schema validation,
   extreme numerical defenses, mutation rendering resilience, 1 EMU containment, and absolute typography.
3. TestDevtoolsZeroDriftInvariants: Reverse calculation marker capture completeness, AST purity,
   registry subset resilience, and bit-level zero drift synchronization with AI_SLIDE_RULES.md.
"""

from __future__ import annotations

import ast
import copy
import inspect
import io
import json
import math
import sys
import types
from collections.abc import Sequence
from pathlib import Path
from typing import Annotated, Any, Final, Union, get_args, get_origin

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import BaseModel, Field, ValidationError

from slide_engine.__main__ import main
from slide_engine.controller import (
    MasterAssetError,
    _resolve_safe_asset_path,
    build_dynamic_dispatch_table,
    generate_presentation,
)
from slide_engine.core_base import (
    DEFAULT_INSET_MIN_H,
    DEFAULT_INSET_MIN_W,
    BoundingBox,
    FontEngine,
    LayoutObserver,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableCellPlan,
    TablePlan,
    observe_layout,
    plan_chart_labels,
    plan_table,
)
from slide_engine.devtools import (
    FieldLimit,
    _find_field_info,
    _is_literal_field,
    build_visual_audit_deck,
    calculate_header_limits,
    collect_all_rules,
    create_marked_payload,
    generate_rules_markdown,
    run_template_reverse_calculation,
)
from slide_engine.models import (
    LONG_TEXT_PASSTHROUGH_LEN,
    MAX_SAFE_TEXT_LEN,
    MAX_SHORT_TEXT_LEN,
    MAX_SLIDES_PER_DECK,
    TEMPLATE_REGISTRY,
    BasePayload,
    FieldMeta,
    PresentationDeck,
    SlideDefinition,
    TemplateSpec,
    extract_field_metadata,
    natural_sort_key,
    unwrap_model_type,
)

# ======================================================================
# Test-wide Tolerances and SSOT Extraction Invariants
# ======================================================================

# Absolute physical tolerances (IMMUTABLE: do not loosen under any circumstances)
EMU_ROUNDING_TOLERANCE: Final[int] = 1  # 1 EMU integer rounding tolerance
LINE_SPACING_EMU_TOLERANCE: Final[int] = 10  # 10 EMU OpenXML line spacing conversion tolerance

# Structural test invariants
MIN_SPLIT_TEMPLATES: Final[int] = 2  # Minimum split-capable templates required for pairwise split
MIN_DENSE_APPEARANCES: Final[int] = (
    2  # Minimum appearances for non-split templates with secondary layout
)
ODD_SUBSET_SIZE: Final[int] = 3  # Odd subset size for subset resilience tests
MIN_LIMIT_ROW_PARTS: Final[int] = (
    3  # Minimum split parts for markdown limit table row (| CORE | field | ...)
)
CLI_EXIT_VALIDATION_ERROR: Final[int] = 1  # CLI exit code for schema validation failure
CLI_EXIT_IO_ERROR: Final[int] = 3  # CLI exit code for presentation save I/O failure
MIN_SUMMARY_JA_LEN: Final[int] = 5  # Minimum character length for Japanese template descriptions
WATERFALL_STEP_SHAPES_COUNT: Final[int] = 3  # (bar, val_tb, lbl_tb) per waterfall step column
WATERFALL_STEP_TEXTS_COUNT: Final[int] = 2  # (val_tb, lbl_tb) textboxes per waterfall step column


def _build_allowed_font_sizes() -> frozenset[Length]:
    """Dynamically derive the set of strictly allowed font sizes from SlideMaster tokens."""
    return frozenset(
        FontEngine.pt(val)
        for name, val in SlideMaster.__dict__.items()
        if name.startswith("FONT_PT_") and isinstance(val, (int, float))
    )


ALLOWED_FONT_SIZES: Final[frozenset[Length]] = _build_allowed_font_sizes()


def _extract_numeric_bounds(model_cls: type[BaseModel], field_name: str) -> tuple[float, float]:
    """Dynamically extract (ge, le) bounds from a Pydantic model field's metadata."""
    finfo = model_cls.model_fields.get(field_name)
    if finfo is None:
        raise KeyError(f"Field '{field_name}' not found in {model_cls.__name__}")
    ge_val: float | None = None
    le_val: float | None = None
    for meta in finfo.metadata:
        ge_cand = getattr(meta, "ge", None)
        if ge_cand is not None:
            ge_val = float(ge_cand)
        le_cand = getattr(meta, "le", None)
        if le_cand is not None:
            le_val = float(le_cand)
    if ge_val is None or le_val is None:
        raise ValueError(
            f"Numeric bounds (ge, le) missing for field '{field_name}' in {model_cls.__name__}"
        )
    return ge_val, le_val


# ======================================================================
# Generic Payload Mutators (Zero-Touch Invariant Generators)
# ======================================================================


def _resolve_field_info(model_cls: type[BasePayload], path: str) -> Any:
    """Traverse path segments to locate target FieldInfo in model hierarchy."""
    if not path:
        return None
    current_cls: type[BasePayload] | None = model_cls
    segments = path.split(".")
    for idx, seg in enumerate(segments):
        if current_cls is None or not issubclass(current_cls, BasePayload):
            return None
        finfo = _find_field_info(current_cls, seg)
        if finfo is None or idx == len(segments) - 1:
            return finfo
        current_cls = unwrap_model_type(finfo.annotation)
    return None


def _is_optional_annotation(annotation: Any) -> bool:
    """Check if type annotation accepts None."""
    origin = get_origin(annotation)
    if origin in (Union, types.UnionType):
        return any(a is type(None) for a in get_args(annotation))
    if origin is Annotated:
        args = get_args(annotation)
        if args:
            return _is_optional_annotation(args[0])
    return False


def _is_optional_field(finfo: Any) -> bool:
    """Return True if FieldInfo allows None or has default=None."""
    if finfo.default is None and not finfo.is_required():
        return True
    return _is_optional_annotation(finfo.annotation)


def _is_float_annotation(annotation: Any) -> bool:
    """Check if annotation is float or sequence of float."""
    if annotation is float:
        return True
    origin = get_origin(annotation)
    args = get_args(annotation)
    if origin is Annotated and args:
        return _is_float_annotation(args[0])
    if origin in (Union, types.UnionType) and args:
        return any(_is_float_annotation(a) for a in args)
    if origin in (list, Sequence, tuple, set) and args:
        return _is_float_annotation(args[0])
    return False


def _check_numeric_bounds_violation(finfo: Any, val: float) -> bool:
    """Return True if val violates ge, gt, le, or lt constraints on finfo."""
    if math.isnan(val) or math.isinf(val):
        return False
    for meta in finfo.metadata:
        ge = getattr(meta, "ge", None)
        if ge is not None and val < ge:
            return True
        gt = getattr(meta, "gt", None)
        if gt is not None and val <= gt:
            return True
        le = getattr(meta, "le", None)
        if le is not None and val > le:
            return True
        lt = getattr(meta, "lt", None)
        if lt is not None and val >= lt:
            return True
    return False


def _mutate_string_value(
    val: str,
    model_cls: type[BasePayload],
    target_len: int,
    path: str,
) -> str:
    """Mutate a single string value according to schema constraints."""
    if _is_literal_field(model_cls, path):
        return val
    finfo = _resolve_field_info(model_cls, path)
    effective_len = target_len
    if finfo is not None:
        for meta in finfo.metadata:
            if getattr(meta, "pattern", None) is not None:
                return val
            max_len = getattr(meta, "max_length", None)
            if max_len is not None and effective_len > max_len:
                effective_len = max_len
    return "あ" * effective_len


def mutate_payload_strings(
    data: Any,
    model_cls: type[BasePayload],
    target_len: int,
    path: str = "",
) -> Any:
    """Recursively mutate string fields to target_len Japanese characters."""
    if isinstance(data, str):
        return _mutate_string_value(data, model_cls, target_len, path)
    if isinstance(data, dict):
        return {
            k: mutate_payload_strings(v, model_cls, target_len, f"{path}.{k}" if path else k)
            for k, v in data.items()
        }
    if isinstance(data, list):
        return [mutate_payload_strings(item, model_cls, target_len, path) for item in data]
    return data


def mutate_payload_numbers(
    data: Any,
    model_cls: type[BasePayload],
    target_val: float | Sequence[float],
    path: str = "",
    _counter: list[int] | None = None,
) -> Any:
    """Recursively replace float fields with target_val, respecting constraints."""
    if _counter is None:
        _counter = [0]
    finfo = _resolve_field_info(model_cls, path)
    if isinstance(data, (int, float)) and not isinstance(data, bool):
        if finfo is not None and _is_float_annotation(finfo.annotation):
            candidate = (
                target_val[_counter[0] % len(target_val)]
                if isinstance(target_val, Sequence)
                else target_val
            )
            _counter[0] += 1
            if _check_numeric_bounds_violation(finfo, candidate):
                return data
            return candidate
        return data

    if isinstance(data, dict):
        return {
            k: mutate_payload_numbers(
                v, model_cls, target_val, f"{path}.{k}" if path else k, _counter
            )
            for k, v in data.items()
        }
    if isinstance(data, list):
        return [
            mutate_payload_numbers(item, model_cls, target_val, path, _counter) for item in data
        ]
    return data


def _collect_string_field_paths(
    data: Any,
    model_cls: type[BasePayload],
    path: str = "",
) -> list[str]:
    """Collect all non-Literal string field paths in the payload."""
    if isinstance(data, str):
        if not _is_literal_field(model_cls, path):
            return [path]
        return []
    paths: list[str] = []
    if isinstance(data, dict):
        for k, v in data.items():
            child_path = f"{path}.{k}" if path else k
            paths.extend(_collect_string_field_paths(v, model_cls, child_path))
    elif isinstance(data, list):
        for item in data:
            paths.extend(_collect_string_field_paths(item, model_cls, path))
    return list(dict.fromkeys(paths))


def _mutate_single_string_field(
    data: Any,
    model_cls: type[BasePayload],
    target_path: str,
    target_len: int,
    curr_path: str = "",
) -> Any:
    """Mutate only the string fields matching target_path to target_len."""
    if isinstance(data, str):
        if curr_path == target_path and not _is_literal_field(model_cls, curr_path):
            return "あ" * target_len
        return data
    if isinstance(data, dict):
        return {
            k: _mutate_single_string_field(
                v, model_cls, target_path, target_len, f"{curr_path}.{k}" if curr_path else k
            )
            for k, v in data.items()
        }
    if isinstance(data, list):
        return [
            _mutate_single_string_field(item, model_cls, target_path, target_len, curr_path)
            for item in data
        ]
    return data


def strip_optional_fields(
    data: Any,
    model_cls: type[BasePayload],
) -> Any:
    """Generate minimal payload by replacing optional fields with None."""
    if not isinstance(data, dict):
        return copy.deepcopy(data)

    res: dict[str, Any] = {}
    for k, v in data.items():
        finfo = _find_field_info(model_cls, k)
        if finfo is not None and _is_optional_field(finfo):
            res[k] = None
            continue

        sub_cls = unwrap_model_type(finfo.annotation) if finfo else None
        if isinstance(v, dict) and sub_cls and issubclass(sub_cls, BasePayload):
            res[k] = strip_optional_fields(v, sub_cls)
        elif isinstance(v, list) and sub_cls and issubclass(sub_cls, BasePayload):
            res[k] = [
                strip_optional_fields(item, sub_cls)
                if isinstance(item, dict)
                else copy.deepcopy(item)
                for item in v
            ]
        else:
            res[k] = copy.deepcopy(v)
    return res


def mutate_payload_extremes(
    data: Any,
    model_cls: type[BasePayload],
    extreme_val: float,
    path: str = "",
) -> tuple[dict[str, Any], bool]:
    """Inject extreme floating point values (nan, inf) into float fields."""
    injected = False

    def _inject(curr_data: Any, curr_path: str) -> Any:
        nonlocal injected
        finfo = _resolve_field_info(model_cls, curr_path)
        if isinstance(curr_data, (int, float)) and not isinstance(curr_data, bool):
            if finfo is not None and _is_float_annotation(finfo.annotation):
                injected = True
                return extreme_val
            return curr_data
        if isinstance(curr_data, dict):
            return {
                k: _inject(v, f"{curr_path}.{k}" if curr_path else k) for k, v in curr_data.items()
            }
        if isinstance(curr_data, list):
            return [_inject(item, curr_path) for item in curr_data]
        return curr_data

    if not isinstance(data, dict):
        raise TypeError("Payload data must be a dictionary.")

    result = _inject(data, path)
    return result, injected


# ======================================================================
# Class 1: Core Engine Platform Invariants
# ======================================================================


def _verify_paragraph_specs_and_formatting(slide: Any) -> None:
    """Verify ShapeBuilder paragraph formatting, styling, and alignment."""
    tb = ShapeBuilder.add_textbox(slide, SlideMaster.CONTENT_BOX)
    tf = tb.text_frame

    spec = ParagraphSpec(
        text="Test Title",
        font_pt=18.0,
        color_key="primary",
        bold=True,
        alignment=PP_ALIGN.CENTER,
        space_after_pt=6.0,
    )
    expected_paragraphs = 1
    p1 = ShapeBuilder.add_paragraph_from_spec(tf, spec, is_first=True)
    assert len(tf.paragraphs) == expected_paragraphs
    assert p1.text == "Test Title"
    assert p1.font.bold is True
    assert p1.font.size == FontEngine.pt(18.0)
    assert p1.line_spacing == FontEngine.pt(18.0 * SlideMaster.LINE_HEIGHT_MULTIPLIER)
    assert p1.font.color.rgb == SlideMaster.COLORS["primary"]
    assert p1.alignment == PP_ALIGN.CENTER
    assert p1.space_after == FontEngine.pt(6.0)

    spec2 = ParagraphSpec(text="Second Line", font_pt=10.0, color_key="text_dark")
    p2 = ShapeBuilder.add_paragraph_from_spec(tf, spec2, is_first=False)
    expected_paragraphs += 1
    assert len(tf.paragraphs) == expected_paragraphs
    assert p2.text == "Second Line"

    p3 = ShapeBuilder.add_styled_paragraph(
        tf,
        "Third Line",
        font_pt=12.0,
        color_key="secondary",
        bold=False,
        is_first=False,
    )
    expected_paragraphs += 1
    assert len(tf.paragraphs) == expected_paragraphs
    assert p3.text == "Third Line"
    assert p3.font.color.rgb == SlideMaster.COLORS["secondary"]

    spec_none = ParagraphSpec(text=None)
    p4 = ShapeBuilder.add_paragraph_from_spec(tf, spec_none, is_first=False)
    expected_paragraphs += 1
    assert len(tf.paragraphs) == expected_paragraphs
    assert p4.text == ""


def _verify_table_rendering_delegation(slide: Any) -> None:
    """Verify ShapeBuilder.add_styled_table strictly delegates to plan_table and reflects all cell plans."""
    captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []

    def _mock_notify(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        captured.append((box, list(specs)))

    headers = ["項目", "値"]
    rows = [["A", "100"], ["B", "200"]]
    box = SlideMaster.CONTENT_BOX
    highlight_idx = 1
    expected_plan = plan_table(
        box,
        headers=headers,
        rows=rows,
        highlight_row_index=highlight_idx,
    )
    num_cols = len(headers)
    num_rows = 1 + len(rows)

    with observe_layout(_mock_notify):
        shape = ShapeBuilder.add_styled_table(
            slide,
            box,
            headers=headers,
            rows=rows,
            highlight_row_index=highlight_idx,
        )

    assert shape is not None
    table = shape.table
    assert len(table.columns) == num_cols
    assert len(table.rows) == num_rows
    assert all(
        table.columns[col_idx].width == expected_plan.col_width for col_idx in range(num_cols)
    )
    assert all(table.rows[r_idx].height == expected_plan.row_height for r_idx in range(num_rows))

    # 1. LayoutObserver notifications must match plan cells exactly
    assert captured == [(c.box, [c.spec]) for c in expected_plan.cells]

    # 2. Rendered OpenXML cells must match plan cells exactly
    for c_plan in expected_plan.cells:
        cell = table.cell(c_plan.row, c_plan.col)
        assert cell.fill.fore_color.rgb == c_plan.bg_color
        p = cell.text_frame.paragraphs[0]
        assert p.text == (c_plan.spec.text or "")
        assert p.font.size == FontEngine.pt(c_plan.spec.font_pt)
        assert p.font.bold == c_plan.spec.bold
        assert p.font.color.rgb == SlideMaster.COLORS[c_plan.spec.color_key]

    with pytest.raises(ValueError, match="Table headers cannot be empty."):
        ShapeBuilder.add_styled_table(slide, box, headers=[], rows=[])


def _verify_chart_rendering_delegation(slide: Any) -> None:
    """Verify ShapeBuilder.add_styled_chart strictly delegates label notifications to plan_chart_labels."""
    captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []

    def _mock_notify(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        captured.append((box, list(specs)))

    categories = ["Q1", "Q2", "Q3", "Q4"]
    series_items = [
        ("売上高", [100.0, 120.0, 140.0, 160.0]),
        ("営業利益", [20.0, 25.0, 30.0, 35.0]),
    ]
    chart_data = ShapeBuilder.build_chart_data(categories, series_items)
    box = SlideMaster.CONTENT_BOX
    expected_labels = plan_chart_labels(box, chart_data)
    initial_shape_count = len(slide.shapes)

    with observe_layout(_mock_notify):
        ShapeBuilder.add_styled_chart(
            slide=slide,
            chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
            box=box,
            chart_data=chart_data,
            font_family=SlideMaster.FONT_FAMILY_PRIMARY,
            series_colors=[SlideMaster.COLORS["primary"], SlideMaster.COLORS["secondary"]],
        )

    assert len(slide.shapes) == initial_shape_count + 1
    added_shape = slide.shapes[-1]
    assert added_shape.has_chart is True

    assert [(b, s[0]) for b, s in captured] == list(expected_labels)
    assert all(len(s) == 1 for _, s in captured)


def _verify_textbox_and_canvas_cleanup(slide: Any) -> None:
    """Verify add_styled_textbox metadata pass-through and canvas shape purging."""
    box = SlideMaster.CONTENT_BOX
    captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []

    def _mock_notify(b: BoundingBox, s: Sequence[ParagraphSpec]) -> None:
        captured.append((b, list(s)))

    custom_max_lines = 3
    with observe_layout(_mock_notify):
        ShapeBuilder.add_styled_textbox(
            slide,
            box,
            "Custom Textbox",
            max_lines=custom_max_lines,
            is_heading=True,
        )

    assert len(captured) == 1
    spec = captured[0][1][0]
    assert spec.text == "Custom Textbox"
    assert spec.max_lines == custom_max_lines
    assert spec.is_heading is True
    assert spec.effective_max_lines == custom_max_lines
    assert spec.effective_is_heading is True

    assert len(slide.shapes) > 0
    ShapeBuilder.clean_slide_canvas(slide)
    assert len(slide.shapes) == 0


class TestCoreEngineInvariants:
    """Core engine platform invariants: geometry math, planners, rendering integration, structural limits, and CLI."""

    def test_bounding_box_and_slide_master_geometry(self) -> None:
        """Verify CONTENT_BOX regression guard, inset clamping, split geometry conservation, and adaptive grid."""
        # 0. Basic BoundingBox coordinate math and Length type preservation
        box_raw = BoundingBox(
            left=Length(1000),
            top=Length(2000),
            width=Length(3000),
            height=Length(4000),
        )
        assert box_raw.right == Length(4000)
        assert box_raw.bottom == Length(6000)
        assert isinstance(box_raw.right, Length)
        assert isinstance(box_raw.bottom, Length)

        # 1. CONTENT_BOX legacy regression guard (Principle 2 R4 exception)
        legacy_box = BoundingBox(
            left=Inches(0.800),
            top=Inches(1.800),
            width=Inches(11.733),
            height=Inches(5.100),
        )
        assert SlideMaster.CONTENT_BOX.left == legacy_box.left
        assert SlideMaster.CONTENT_BOX.top == legacy_box.top
        assert SlideMaster.CONTENT_BOX.width == legacy_box.width
        assert SlideMaster.CONTENT_BOX.height == legacy_box.height
        assert isinstance(SlideMaster.CONTENT_BOX.left, Length)
        assert isinstance(SlideMaster.CONTENT_BOX.top, Length)
        assert isinstance(SlideMaster.CONTENT_BOX.width, Length)
        assert isinstance(SlideMaster.CONTENT_BOX.height, Length)

        # 2. Inset math and clamping to SSOT constants
        box_inches = BoundingBox(Inches(1.0), Inches(1.0), Inches(2.0), Inches(1.5))
        normal_inset = box_inches.inset(Inches(0.2), Inches(0.1))
        assert normal_inset.left == Inches(1.2)
        assert normal_inset.top == Inches(1.1)
        assert normal_inset.width == Inches(1.6)
        assert normal_inset.height == Inches(1.3)

        clamped_inset = box_inches.inset(Inches(5.0), Inches(5.0))
        assert clamped_inset.width >= DEFAULT_INSET_MIN_W
        assert clamped_inset.height >= DEFAULT_INSET_MIN_H

        # 3. split_horizontal geometry conservation
        content_box = SlideMaster.CONTENT_BOX
        left_box, right_box = SlideMaster.split_horizontal(content_box, split_ratio=0.5)
        gap = SlideMaster.SPLIT_GAP
        assert isinstance(left_box.left, Length)
        assert isinstance(left_box.width, Length)
        assert isinstance(right_box.left, Length)
        assert isinstance(right_box.width, Length)
        assert left_box.left == content_box.left
        assert left_box.top == content_box.top
        assert right_box.top == content_box.top
        assert left_box.height == content_box.height
        assert right_box.height == content_box.height
        assert (
            abs(int(left_box.width + right_box.width + gap) - int(content_box.width))
            <= EMU_ROUNDING_TOLERANCE
        )
        assert right_box.left == Length(left_box.left + left_box.width + gap)
        assert right_box.right <= SlideMaster.SLIDE_WIDTH
        assert right_box.bottom <= SlideMaster.SLIDE_HEIGHT

        direct_left, direct_right = content_box.split_horizontal(0.5, gap)
        assert direct_left == left_box
        assert direct_right == right_box

        # 4. split_vertical_top and lead text offset
        lead_box, body_box = SlideMaster.get_body_box_with_lead(has_lead_text=True)
        assert lead_box is not None
        assert lead_box.top == content_box.top
        expected_top = Length(
            content_box.top + SlideMaster.LEAD_TEXT_HEIGHT + SlideMaster.LEAD_TEXT_GAP
        )
        assert body_box.top == expected_top
        assert body_box.height < content_box.height

        direct_lead, direct_body = content_box.split_vertical_top(
            SlideMaster.LEAD_TEXT_HEIGHT,
            SlideMaster.LEAD_TEXT_GAP,
        )
        assert direct_lead == lead_box
        assert direct_body == body_box

        no_lead, full_body = SlideMaster.get_body_box_with_lead(has_lead_text=False)
        assert no_lead is None
        assert full_body == content_box

        # 5. adaptive_grid layout behavior
        grid_box = BoundingBox(Inches(1.0), Inches(1.0), Inches(10.0), Inches(6.0))
        assert grid_box.adaptive_grid(0, Inches(3.0), Inches(0.2)) == []
        assert grid_box.adaptive_grid(-2, Inches(3.0), Inches(0.2)) == []

        n_grid_4 = 4
        grid_4 = grid_box.adaptive_grid(n_grid_4, Inches(3.0), Inches(0.2), balance_rows=True)
        assert len(grid_4) == n_grid_4
        assert grid_4[0].top == grid_4[1].top
        assert grid_4[2].top > grid_4[0].top
        assert grid_4[2].top == grid_4[3].top

        narrow_box = BoundingBox(Inches(1.0), Inches(1.0), Inches(2.0), Inches(6.0))
        n_grid_narrow = 3
        grid_narrow = narrow_box.adaptive_grid(n_grid_narrow, Inches(3.0), Inches(0.2))
        assert len(grid_narrow) == n_grid_narrow
        assert grid_narrow[0].left == grid_narrow[1].left == grid_narrow[2].left
        assert grid_narrow[0].top < grid_narrow[1].top < grid_narrow[2].top

    def test_pure_table_planner(self) -> None:
        """plan_table must enforce thresholds for compact fonts, handle short rows, and style rows."""
        box = SlideMaster.CONTENT_BOX
        with pytest.raises(ValueError, match="Table headers cannot be empty."):
            plan_table(box, headers=[], rows=[])

        std_headers = ["H1", "H2"]
        std_rows = [["A1", "A2"], ["B1", "B2"]]
        std_hl_idx = 1
        std_plan = plan_table(
            box,
            headers=std_headers,
            rows=std_rows,
            highlight_row_index=std_hl_idx,
        )
        assert isinstance(std_plan, TablePlan)
        assert all(isinstance(c, TableCellPlan) for c in std_plan.cells)
        n_std_cols = len(std_headers)
        n_std_rows = 1 + len(std_rows)
        assert len(std_plan.cells) == n_std_cols * n_std_rows
        assert std_plan.col_width == Length(int(box.width / n_std_cols))
        assert std_plan.row_height == Length(int(box.height / n_std_rows))

        pad_x = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        pad_y = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        expected_cell_w = Length(int(std_plan.col_width - pad_x * 2))
        expected_cell_h = Length(int(std_plan.row_height - pad_y * 2))
        assert all(c.box.width == expected_cell_w for c in std_plan.cells)
        assert all(c.box.height == expected_cell_h for c in std_plan.cells)

        h_cells = [c for c in std_plan.cells if c.row == 0]
        assert len(h_cells) == n_std_cols
        assert all(c.bg_color == SlideMaster.COLORS["primary"] for c in h_cells)
        assert all(c.spec.color_key == "text_light" for c in h_cells)
        assert all(c.spec.bold is True for c in h_cells)
        assert all(c.spec.is_heading is True for c in h_cells)
        assert all(c.spec.max_lines == 1 for c in h_cells)
        assert all(c.spec.font_pt == SlideMaster.FONT_PT_TABLE_HEADER for c in h_cells)

        d_cells = [c for c in std_plan.cells if c.row > 0]
        assert all(c.spec.font_pt == SlideMaster.FONT_PT_TABLE_CELL for c in d_cells)
        assert all(c.spec.is_heading is False for c in d_cells)
        assert all(c.spec.max_lines is None for c in d_cells)

        row1_cells = [c for c in std_plan.cells if c.row == 1]
        assert all(c.bg_color == SlideMaster.COLORS["bg_white"] for c in row1_cells)
        assert all(c.spec.bold is False and c.spec.color_key == "text_dark" for c in row1_cells)

        hl_row_idx = 1 + std_hl_idx
        row2_cells = [c for c in std_plan.cells if c.row == hl_row_idx]
        assert all(c.bg_color == SlideMaster.COLORS["fallback_bg"] for c in row2_cells)
        assert all(c.spec.bold is True and c.spec.color_key == "primary" for c in row2_cells)

        no_hl_rows = [["R0"], ["R1"]]
        plan_no_hl = plan_table(box, headers=["H1"], rows=no_hl_rows)
        last_row_idx = len(no_hl_rows)
        row2_no_hl = [c for c in plan_no_hl.cells if c.row == last_row_idx]
        assert all(c.bg_color == SlideMaster.COLORS["bg_light"] for c in row2_no_hl)

        plan_short = plan_table(box, headers=["H1", "H2", "H3"], rows=[["X"]])
        short_row_cells = [c for c in plan_short.cells if c.row == 1]
        assert [c.spec.text for c in short_row_cells] == ["X", "", ""]

        r_thresh = SlideMaster.TABLE_COMPACT_ROW_THRESHOLD
        plan_r_exact = plan_table(box, headers=["H1"], rows=[["V"] for _ in range(r_thresh)])
        assert all(
            c.spec.font_pt == SlideMaster.FONT_PT_TABLE_CELL
            for c in plan_r_exact.cells
            if c.row > 0
        )
        plan_r_over = plan_table(box, headers=["H1"], rows=[["V"] for _ in range(r_thresh + 1)])
        assert all(
            c.spec.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT
            for c in plan_r_over.cells
            if c.row > 0
        )

        c_thresh = SlideMaster.TABLE_COMPACT_COL_THRESHOLD
        plan_c_exact = plan_table(
            box, headers=[f"H{i}" for i in range(c_thresh)], rows=[["V"] * c_thresh]
        )
        assert all(
            c.spec.font_pt == SlideMaster.FONT_PT_TABLE_CELL
            for c in plan_c_exact.cells
            if c.row > 0
        )
        plan_c_over = plan_table(
            box, headers=[f"H{i}" for i in range(c_thresh + 1)], rows=[["V"] * (c_thresh + 1)]
        )
        assert all(
            c.spec.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT
            for c in plan_c_over.cells
            if c.row > 0
        )

        plan_split = plan_table(
            SlideMaster.CONTENT_BOX_LEFT_HALF, headers=["H1", "H2"], rows=[["1", "2"]]
        )
        assert all(
            c.spec.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT
            for c in plan_split.cells
            if c.row > 0
        )

    def test_pure_chart_label_planner(self) -> None:
        """plan_chart_labels must derive virtual bounding boxes based on width ratio constants."""
        box = SlideMaster.CONTENT_BOX
        categories = ["Q1", "Q2", "Q3", "Q4"]
        series_items = [("売上高", [10.0, 20.0, 30.0, 40.0]), ("営業利益", [1.0, 2.0, 3.0, 4.0])]
        chart_data = ShapeBuilder.build_chart_data(
            categories=categories,
            series_items=series_items,
        )

        labels = plan_chart_labels(box, chart_data)
        n_categories = len(categories)
        expected_total_labels = n_categories + len(series_items)
        assert len(labels) == expected_total_labels

        cat_labels = labels[:n_categories]
        assert [s.text for b, s in cat_labels] == ["Q1", "Q2", "Q3", "Q4"]
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for b, s in cat_labels)
        assert all(
            s.bold is True and s.max_lines == 1 and s.is_heading is True for b, s in cat_labels
        )
        expected_cat_w = Length(
            int((box.width * SlideMaster.CHART_CATEGORY_LABEL_WIDTH_RATIO) / n_categories)
        )
        assert all(b.width == expected_cat_w for b, _ in cat_labels)
        assert all(b.left == box.left and b.top == box.top for b, _ in cat_labels)

        series_labels = labels[n_categories:]
        assert [s.text for b, s in series_labels] == ["売上高", "営業利益"]
        assert all(s.font_pt == SlideMaster.FONT_PT_CAPTION for b, s in series_labels)
        assert all(
            s.bold is True and s.max_lines == 1 and s.is_heading is True for b, s in series_labels
        )
        expected_series_w = Length(
            int((box.width * SlideMaster.CHART_SERIES_LABEL_WIDTH_RATIO) / len(series_items))
        )
        assert all(b.width == expected_series_w for b, _ in series_labels)

        empty_data = ShapeBuilder.build_chart_data(categories=[], series_items=[])
        assert plan_chart_labels(box, empty_data) == ()

    def test_layout_observer_context_safety(self) -> None:
        """observe_layout registers observers, supports nesting, and cleans up on exit/exception."""
        box = SlideMaster.CONTENT_BOX
        spec = ParagraphSpec(text="Test")

        outer_captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
        inner_captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []

        def _outer_func(b: BoundingBox, s: Sequence[ParagraphSpec]) -> None:
            outer_captured.append((b, list(s)))

        def _inner_func(b: BoundingBox, s: Sequence[ParagraphSpec]) -> None:
            inner_captured.append((b, list(s)))

        outer_observer: LayoutObserver = _outer_func
        inner_observer: LayoutObserver = _inner_func

        outer_count = 0
        inner_count = 0
        with observe_layout(outer_observer):
            ShapeBuilder.notify_paragraph_stack(box, [spec])
            outer_count += 1
            assert len(outer_captured) == outer_count
            assert outer_captured[0][1][0].text == "Test"

            with observe_layout(inner_observer):
                ShapeBuilder.notify_paragraph_stack(box, [spec])
                outer_count += 1
                inner_count += 1
                assert len(outer_captured) == outer_count
                assert len(inner_captured) == inner_count

            ShapeBuilder.notify_paragraph_stack(box, [spec])
            outer_count += 1
            assert len(outer_captured) == outer_count
            assert len(inner_captured) == inner_count

        ShapeBuilder.notify_paragraph_stack(box, [spec])
        assert len(outer_captured) == outer_count

        with pytest.raises(RuntimeError):
            with observe_layout(outer_observer):
                assert len(outer_captured) == outer_count
                raise RuntimeError("Boom")

        ShapeBuilder.notify_paragraph_stack(box, [spec])
        assert len(outer_captured) == outer_count

    def test_field_metadata_and_template_spec_properties(self) -> None:
        """Verify secondary layout properties of TemplateSpec and recursive field metadata extraction."""
        spec_plain = TemplateSpec(
            payload_type=BasePayload,
            supports_split=False,
            description="Plain",
            sample_payload={},
        )
        assert spec_plain.secondary_mode_label is None
        assert spec_plain.has_secondary_layout is False

        spec_split = TemplateSpec(
            payload_type=BasePayload,
            supports_split=True,
            description="Split",
            sample_payload={},
        )
        assert spec_split.has_secondary_layout is True

        spec_dense = TemplateSpec(
            payload_type=BasePayload,
            supports_split=False,
            description="Dense",
            sample_payload={},
            split_sample_payload={"dense": True},
            secondary_mode_label="高密度 (8項目)",
        )
        assert spec_dense.has_secondary_layout is True
        assert spec_dense.secondary_mode_label == "高密度 (8項目)"

        expected_ratio_quota = 0.30

        class SubItem(BasePayload):
            dummy_name: str = Field(description="アイテム名")
            dummy_badge: str = Field(
                default="P0",
                description="バッジ表記",
                json_schema_extra=dict[str, Any](quota=(6, 4)),
            )
            dummy_unit: str = Field(
                default="円",
                description="単位表記",
                json_schema_extra=dict[str, Any](ratio_quota=expected_ratio_quota, quota=[6, 4]),
            )

        class RootPayload(BasePayload):
            dummy_title: str = Field(description="ルート見出し")
            dummy_items: list[SubItem] = Field(description="リスト項目")
            grouped_item: SubItem = Field(json_schema_extra={"rule_group": "custom_group"})

        metas = extract_field_metadata(RootPayload)
        assert "dummy_title" in metas
        assert metas["dummy_title"].description == "ルート見出し"
        assert metas["dummy_title"].quota is None
        assert metas["dummy_title"].ratio_quota is None

        assert "dummy_items.dummy_name" in metas
        assert metas["dummy_items.dummy_name"].description == "アイテム名"
        assert metas["dummy_items.dummy_badge"].quota == (6, 4)
        assert metas["dummy_items.dummy_unit"].quota == (6, 4)
        assert metas["dummy_items.dummy_unit"].ratio_quota == expected_ratio_quota

        assert "custom_group.dummy_name" in metas
        assert "custom_group.dummy_badge" in metas
        assert metas["custom_group.dummy_badge"].quota == (6, 4)
        assert metas["grouped_item.dummy_name"].description == "アイテム名"

        fm_template = FieldMeta(
            field_path="test",
            description="テーブル列ヘッダー ({num_cols}列 × {num_rows}行)",
        )
        assert (
            fm_template.format_description(num_cols=4, num_rows=6)
            == "テーブル列ヘッダー (4列 × 6行)"
        )
        assert (
            fm_template.format_description(num_cols=4) == "テーブル列ヘッダー (4列 × {num_rows}行)"
        )
        assert (
            fm_template.format_description(num_cols=4, num_rows=6, extra="foo")
            == "テーブル列ヘッダー (4列 × 6行)"
        )

        for tid, spec in TEMPLATE_REGISTRY.items():
            mod_metas = extract_field_metadata(spec.payload_type)
            assert isinstance(mod_metas, dict)
            assert len(mod_metas) > 0, f"{tid} must have extracted field metadata"

    def test_shape_builder_and_paragraph_spec_contracts(self) -> None:
        """Verify ParagraphSpec effective properties, ShapeBuilder paragraph/table/chart/textbox contracts, and canvas purging."""
        spec_h = ParagraphSpec(text="Heading", bold=True)
        assert spec_h.effective_is_heading is True
        assert spec_h.effective_max_lines == 1

        spec_b = ParagraphSpec(text="Body", bold=False)
        assert spec_b.effective_is_heading is False
        assert spec_b.effective_max_lines is None

        spec_override_h = ParagraphSpec(text="Not heading but bold", bold=True, is_heading=False)
        assert spec_override_h.effective_is_heading is False
        assert spec_override_h.effective_max_lines is None

        custom_heading_lines = 2
        spec_custom_lines = ParagraphSpec(
            text="Multi-line heading", bold=True, max_lines=custom_heading_lines
        )
        assert spec_custom_lines.effective_is_heading is True
        assert spec_custom_lines.effective_max_lines == custom_heading_lines

        spec_single_body = ParagraphSpec(text="Trend", bold=False, max_lines=1)
        assert spec_single_body.effective_is_heading is False
        assert spec_single_body.effective_max_lines == 1

        prs = Presentation()
        prs.slide_width = SlideMaster.SLIDE_WIDTH
        prs.slide_height = SlideMaster.SLIDE_HEIGHT
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        _verify_paragraph_specs_and_formatting(slide)
        _verify_table_rendering_delegation(slide)
        _verify_chart_rendering_delegation(slide)
        _verify_textbox_and_canvas_cleanup(slide)

    def test_deck_and_slide_structural_defenses(self) -> None:
        """Deck and Slide structural limits: MAX_SLIDES_PER_DECK, path traversal, and split bounds."""
        rep_tid = next(iter(TEMPLATE_REGISTRY))
        spec = TEMPLATE_REGISTRY[rep_tid]
        slide_dict = {
            "template_id": rep_tid,
            "title": "Title",
            "payload": spec.sample_payload,
        }
        PresentationDeck.model_validate(
            {"theme_name": "corporate_blue", "slides": [slide_dict] * MAX_SLIDES_PER_DECK}
        )
        with pytest.raises(ValidationError):
            PresentationDeck.model_validate(
                {"theme_name": "corporate_blue", "slides": [slide_dict] * (MAX_SLIDES_PER_DECK + 1)}
            )

        invalid_themes = [
            "../../../../etc/passwd",
            "/app/assets/malicious",
            "../corporate_blue",
            "corporate/blue",
            "theme\\sub",
            "theme name with space",
            "theme$special!",
            "",
            "a" * (MAX_SHORT_TEXT_LEN + 1),
        ]
        for inv_theme in invalid_themes:
            with pytest.raises(ValidationError):
                PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [slide_dict]})

        assert _resolve_safe_asset_path("../../../../etc/passwd") is None
        assert _resolve_safe_asset_path("..\\something") is None
        assert _resolve_safe_asset_path("non_existent_random_theme_12345") is None

        ge_ratio, le_ratio = _extract_numeric_bounds(SlideDefinition, "split_ratio")
        split_supported = [tid for tid, s in TEMPLATE_REGISTRY.items() if s.supports_split]
        assert len(split_supported) >= MIN_SPLIT_TEMPLATES
        p_left = TEMPLATE_REGISTRY[split_supported[0]].effective_split_payload
        p_right = TEMPLATE_REGISTRY[split_supported[1]].effective_split_payload

        ratio_under = math.nextafter(ge_ratio, -math.inf)
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(
                {
                    "template_id": split_supported[0],
                    "title": "Under Ratio",
                    "payload": p_left,
                    "right_template_id": split_supported[1],
                    "right_payload": p_right,
                    "split_ratio": ratio_under,
                }
            )

        ratio_over = math.nextafter(le_ratio, math.inf)
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(
                {
                    "template_id": split_supported[0],
                    "title": "Over Ratio",
                    "payload": p_left,
                    "right_template_id": split_supported[1],
                    "right_payload": p_right,
                    "split_ratio": ratio_over,
                }
            )

        with pytest.raises(ValidationError, match="must be provided together"):
            SlideDefinition.model_validate(
                {
                    "template_id": split_supported[0],
                    "title": "Missing Payload",
                    "payload": p_left,
                    "right_template_id": split_supported[1],
                }
            )
        with pytest.raises(ValidationError, match="must be provided together"):
            SlideDefinition.model_validate(
                {
                    "template_id": split_supported[0],
                    "title": "Missing ID",
                    "payload": p_left,
                    "right_payload": p_right,
                }
            )

        unsupported = [tid for tid, s in TEMPLATE_REGISTRY.items() if not s.supports_split]
        for tid in unsupported:
            with pytest.raises(ValidationError, match="does not support horizontal split"):
                SlideDefinition.model_validate(
                    {
                        "template_id": tid,
                        "title": f"Invalid Split for {tid}",
                        "payload": TEMPLATE_REGISTRY[tid].sample_payload,
                        "right_template_id": split_supported[0],
                        "right_payload": p_left,
                    }
                )

    def test_cli_pipeline_and_sample_deck_e2e(
        self,
        monkeypatch: pytest.MonkeyPatch,
        capsys: pytest.CaptureFixture[str],
        tmp_path: Path,
    ) -> None:
        """Sample deck end-to-end execution, reloadability, CLI telemetry, and exit code handling."""
        sample_path = Path(__file__).resolve().parent.parent / "examples" / "sample_deck.json"
        deck = PresentationDeck.model_validate_json(sample_path.read_text(encoding="utf-8"))
        prs, summary = generate_presentation(deck)

        assert summary["event"] == "deck_generation_summary"
        assert summary["total_slides"] == len(deck.slides)
        assert summary["rendered_slides"] == len(deck.slides)
        assert summary["duration_ms"] > 0

        buffer = io.BytesIO()
        prs.save(buffer)
        buffer.seek(0)
        reloaded_prs = Presentation(buffer)
        assert len(reloaded_prs.slides) == len(deck.slides)

        out_file = tmp_path / "cli_output.pptx"
        test_argv = ["slide-engine", "-i", str(sample_path), "-o", str(out_file)]
        monkeypatch.setattr(sys, "argv", test_argv)
        with pytest.raises(SystemExit) as exc_info:
            main()
        assert exc_info.value.code == 0
        assert out_file.exists()
        assert out_file.stat().st_size > 0

        captured = capsys.readouterr()
        stderr_lines = [line for line in captured.err.strip().splitlines() if line]
        assert len(stderr_lines) >= 1
        telemetry = json.loads(stderr_lines[-1])
        assert telemetry["event"] == "deck_generation_summary"
        assert telemetry["total_slides"] == len(deck.slides)
        assert telemetry["rendered_slides"] == len(deck.slides)
        assert telemetry["duration_ms"] > 0
        assert telemetry["theme_name"] == deck.theme_name
        assert "master_loaded" in telemetry

        bad_json = tmp_path / "corrupt.json"
        bad_json.write_text("{ invalid json payload }", encoding="utf-8")
        monkeypatch.setattr(sys, "argv", ["slide-engine", "-i", str(bad_json), "-o", str(out_file)])
        with pytest.raises(SystemExit) as exc_err:
            main()
        assert exc_err.value.code == CLI_EXIT_VALIDATION_ERROR

        invalid_out = tmp_path / "nonexistent_dir" / "nested" / "out.pptx"
        monkeypatch.setattr(
            sys, "argv", ["slide-engine", "-i", str(sample_path), "-o", str(invalid_out)]
        )
        with pytest.raises(SystemExit) as exc_io:
            main()
        assert exc_io.value.code == CLI_EXIT_IO_ERROR

        # Corrupted master template asset must abort with Exit Code 3 instead of silent fallback
        # Safely isolated inside tmp_path without touching root assets/
        bad_master = tmp_path / "test_corrupt_theme.pptx"
        bad_master.write_bytes(b"NOT A VALID PPTX ZIP")
        monkeypatch.setattr("slide_engine.controller._get_asset_search_dirs", lambda: [tmp_path])

        deck_dict = json.loads(sample_path.read_text(encoding="utf-8"))
        deck_dict["theme_name"] = "test_corrupt_theme"
        bad_deck_json = tmp_path / "corrupt_theme_deck.json"
        bad_deck_json.write_text(json.dumps(deck_dict), encoding="utf-8")
        monkeypatch.setattr(
            sys, "argv", ["slide-engine", "-i", str(bad_deck_json), "-o", str(out_file)]
        )
        with pytest.raises(SystemExit) as exc_corrupt:
            main()
        assert exc_corrupt.value.code == CLI_EXIT_IO_ERROR

    def test_master_asset_lifecycle_and_fail_closed(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        """Verify master asset clean fallback on missing, and fail-closed MasterAssetError on corruption."""
        sample_path = Path(__file__).resolve().parent.parent / "examples" / "sample_deck.json"
        deck = PresentationDeck.model_validate_json(sample_path.read_text(encoding="utf-8"))

        # 1. Non-existent theme falls back cleanly to blank master with master_loaded=False
        deck_missing = deck.model_copy(update={"theme_name": "non_existent_theme_xyz_999"})
        prs_fallback, summary_fallback = generate_presentation(deck_missing)
        assert summary_fallback["master_loaded"] is False
        assert summary_fallback["theme_name"] == "non_existent_theme_xyz_999"
        assert len(prs_fallback.slides) == len(deck.slides)

        # 2. Existing but corrupted theme raises MasterAssetError (Fail-closed) isolated in tmp_path
        corrupted_file = tmp_path / "temp_broken_master.pptx"
        corrupted_file.write_bytes(b"CORRUPTED PPTX BINARY")
        monkeypatch.setattr("slide_engine.controller._get_asset_search_dirs", lambda: [tmp_path])

        deck_corrupted = deck.model_copy(update={"theme_name": "temp_broken_master"})
        with pytest.raises(MasterAssetError, match="failed to load or purge"):
            generate_presentation(deck_corrupted)

    def test_natural_sort_key_invariants(self) -> None:
        """Verify natural_sort_key orders template IDs and file paths numerically (e.g., ITEM-2 < ITEM-10 < ITEM-90 < ITEM-100)."""
        samples = ["ITEM-100", "ITEM-10", "ITEM-02", "ITEM-01", "ITEM-90", "ITEM-30", "ITEM-COMMON"]
        sorted_samples = sorted(samples, key=natural_sort_key)
        assert sorted_samples == [
            "ITEM-01",
            "ITEM-02",
            "ITEM-10",
            "ITEM-30",
            "ITEM-90",
            "ITEM-100",
            "ITEM-COMMON",
        ]

        file_samples = [
            "render_item_100.py",
            "render_item_10.py",
            "render_item_02.py",
            "render_item_90.py",
        ]
        sorted_files = sorted(file_samples, key=natural_sort_key)
        assert sorted_files == [
            "render_item_02.py",
            "render_item_10.py",
            "render_item_90.py",
            "render_item_100.py",
        ]


# ======================================================================
# Class 2: Plugin Contract and Design Governance Invariants
# ======================================================================


def _verify_dag_no_cross_plugin_imports(pkg_dir: Path) -> None:
    """Verify that no render_core_* module imports from another render_core_* module (DAG governance)."""
    for py_file in pkg_dir.glob("render_core_*.py"):
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    assert not ("render_core_" in alias.name and alias.name != py_file.stem), (
                        f"Cross-plugin import violation in {py_file.name}: {alias.name}"
                    )
            elif isinstance(node, ast.ImportFrom):
                mod = node.module or ""
                assert not ("render_core_" in mod and mod != py_file.stem), (
                    f"Cross-plugin import violation in {py_file.name}: {mod}"
                )
                if "models" in mod:
                    for alias in node.names:
                        assert alias.name not in ("MAX_SHORT_TEXT_LEN", "MAX_SAFE_TEXT_LEN"), (
                            f"Governance violation: {py_file.name} directly imports {alias.name}. "
                            f"Use ShortText or SafeText type annotations instead."
                        )


def _verify_invalid_samples_single_violation(tid: str, spec: TemplateSpec) -> None:
    """Every template must define invalid_sample_payloads and all must violate exactly 1 constraint."""
    assert len(spec.invalid_sample_payloads) >= 1, f"{tid} must define invalid_sample_payloads"
    for invalid_payload in spec.invalid_sample_payloads:
        with pytest.raises(ValidationError) as exc_info:
            spec.payload_type.model_validate(invalid_payload)
        assert len(exc_info.value.errors()) == 1, (
            f"{tid} invalid sample violated multiple constraints: {exc_info.value.errors()}"
        )


def _verify_extra_and_split_constraints(tid: str, spec: TemplateSpec) -> None:
    """Verify that extra fields are forbidden and unsupported split templates are rejected."""
    sample_with_extra = dict(spec.sample_payload)
    sample_with_extra["__forbidden_injected_extra__"] = "invalid"
    with pytest.raises(ValidationError, match="Extra inputs are not permitted"):
        spec.payload_type.model_validate(sample_with_extra)

    if not spec.supports_split:
        split_candidates = [k for k, v in TEMPLATE_REGISTRY.items() if v.supports_split]
        assert len(split_candidates) > 0
        other_tid = split_candidates[0]
        other_p = TEMPLATE_REGISTRY[other_tid].effective_split_payload
        with pytest.raises(ValidationError, match="does not support horizontal split"):
            SlideDefinition.model_validate(
                {
                    "template_id": tid,
                    "title": f"Invalid Left Split for {tid}",
                    "payload": spec.sample_payload,
                    "right_template_id": other_tid,
                    "right_payload": other_p,
                }
            )
        with pytest.raises(ValidationError, match="does not support horizontal split"):
            SlideDefinition.model_validate(
                {
                    "template_id": other_tid,
                    "title": f"Invalid Right Split for {tid}",
                    "payload": other_p,
                    "right_template_id": tid,
                    "right_payload": spec.sample_payload,
                }
            )


def _verify_dos_and_optional_stripping(spec: TemplateSpec) -> None:
    """Verify DoS string length defenses for each text field and minimal optional-stripped payload acceptance."""
    dos_target_len = max(MAX_SHORT_TEXT_LEN, MAX_SAFE_TEXT_LEN) + 1
    paths = _collect_string_field_paths(spec.sample_payload, spec.payload_type)
    for p in paths:
        dos_payload = _mutate_single_string_field(
            spec.sample_payload, spec.payload_type, p, dos_target_len
        )
        with pytest.raises(ValidationError) as exc_info:
            spec.payload_type.model_validate(dos_payload)
        assert any(
            err["type"] in ("string_too_long", "value_error") for err in exc_info.value.errors()
        )

    minimal_payload = strip_optional_fields(spec.sample_payload, spec.payload_type)
    validated_min = spec.payload_type.model_validate(minimal_payload)
    assert validated_min is not None


def _build_mutation_payload_suite(spec: TemplateSpec, is_secondary: bool) -> dict[str, BasePayload]:
    """Build comprehensive suite of mutated payloads for rendering resilience probing."""
    base_dict = copy.deepcopy(spec.effective_split_payload if is_secondary else spec.sample_payload)
    model_cls = spec.payload_type
    mutations: dict[str, BasePayload] = {
        "standard": model_cls.model_validate(base_dict),
        "1_char": model_cls.model_validate(mutate_payload_strings(base_dict, model_cls, 1)),
        "300_chars": model_cls.model_validate(
            mutate_payload_strings(base_dict, model_cls, LONG_TEXT_PASSTHROUGH_LEN)
        ),
        "opt_stripped": model_cls.model_validate(strip_optional_fields(base_dict, model_cls)),
    }

    num_variations: list[tuple[str, float | Sequence[float]]] = [
        ("num_zero", 0.0),
        ("num_neg", -100.0),
        ("num_mixed", [100.0, -50.0, -0.01, 10.0]),
        ("num_all_neg_mixed", [-100.0, -50.0, -0.01, -150.01]),
    ]
    for name, num_val in num_variations:
        mutated_dict = mutate_payload_numbers(base_dict, model_cls, num_val)
        mutations[name] = model_cls.model_validate(mutated_dict)

    return mutations


def _get_template_probe_configurations(
    spec: TemplateSpec,
) -> list[tuple[str, BoundingBox, bool]]:
    """Determine (config_name, box, is_secondary) combinations to thoroughly test all layouts.

    Includes single, lead-text, split panes (if supported), and dense non-split secondary modes.
    """
    _, body_box_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)
    box_right_half = SlideMaster.split_horizontal(SlideMaster.CONTENT_BOX)[1]

    configs: list[tuple[str, BoundingBox, bool]] = [
        ("CONTENT_BOX:standard", SlideMaster.CONTENT_BOX, False),
        ("CONTENT_BOX_WITH_LEAD:standard", body_box_lead, False),
    ]
    if spec.supports_split:
        configs.append(("CONTENT_BOX_LEFT_HALF:split", SlideMaster.CONTENT_BOX_LEFT_HALF, True))
        configs.append(("CONTENT_BOX_RIGHT_HALF:split", box_right_half, True))
    elif spec.has_secondary_layout:
        configs.append(("CONTENT_BOX:secondary", SlideMaster.CONTENT_BOX, True))
        configs.append(("CONTENT_BOX_WITH_LEAD:secondary", body_box_lead, True))

    return configs


def _render_and_collect_shapes(render_fn: Any, payload: BasePayload, box: BoundingBox) -> list[Any]:
    """Execute template renderer on a clean canvas and return generated shapes."""
    prs = Presentation()
    prs.slide_width = SlideMaster.SLIDE_WIDTH
    prs.slide_height = SlideMaster.SLIDE_HEIGHT
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    render_fn(slide, payload, box)
    return list(slide.shapes)


def _assert_shapes_contained(
    shapes: Sequence[Any], container: BoundingBox, tid: str, box_name: str
) -> None:
    """Assert all shapes stay strictly within container bounds within 1 EMU tolerance."""
    for idx, shape in enumerate(shapes):
        s_right = shape.left + shape.width
        s_bottom = shape.top + shape.height
        assert shape.left >= container.left - EMU_ROUNDING_TOLERANCE, (
            f"Shape {idx} in {tid} ({box_name}) left overhang: {container.left - shape.left} EMU"
        )
        assert shape.top >= container.top - EMU_ROUNDING_TOLERANCE, (
            f"Shape {idx} in {tid} ({box_name}) top overhang: {container.top - shape.top} EMU"
        )
        assert s_right <= container.right + EMU_ROUNDING_TOLERANCE, (
            f"Shape {idx} in {tid} ({box_name}) right overhang: {s_right - container.right} EMU"
        )
        assert s_bottom <= container.bottom + EMU_ROUNDING_TOLERANCE, (
            f"Shape {idx} in {tid} ({box_name}) bottom overhang: {s_bottom - container.bottom} EMU"
        )


def _collect_paragraph_typography_stamps(
    tf: Any, tid: str, ctx: str
) -> list[tuple[Length, Length]]:
    """Extract and validate font.size and line_spacing from all non-empty paragraphs in a text frame."""
    results: list[tuple[Length, Length]] = []
    for p in tf.paragraphs:
        if not p.text or not p.text.strip():
            continue
        assert p.font.size is not None, f"Missing font.size in {tid} ({ctx}): '{p.text[:30]}'"
        assert isinstance(p.font.size, Length)
        assert p.font.size in ALLOWED_FONT_SIZES, (
            f"Font size {p.font.size.pt:.1f}pt in {tid} ({ctx}) not in ALLOWED_FONT_SIZES"
        )
        assert p.line_spacing is not None, f"Missing line_spacing in {tid} ({ctx}): '{p.text[:30]}'"
        assert isinstance(p.line_spacing, Length)
        expected_spacing = int(p.font.size * SlideMaster.LINE_HEIGHT_MULTIPLIER)
        assert abs(int(p.line_spacing) - expected_spacing) <= LINE_SPACING_EMU_TOLERANCE, (
            f"line_spacing in {tid} ({ctx}) deviates from expected: {int(p.line_spacing)} vs {expected_spacing}"
        )
        results.append((p.font.size, p.line_spacing))
    return results


def _extract_slide_typography(shapes: Sequence[Any], tid: str, ctx: str) -> list[Length]:
    """Extract validated font.size sequence across all text frames and table cells on a slide."""
    font_sizes: list[Length] = []
    for shape in shapes:
        if shape.has_text_frame:
            stamps = _collect_paragraph_typography_stamps(shape.text_frame, tid, ctx)
            font_sizes.extend(size for size, _ in stamps)
        if shape.has_table:
            for cell in shape.table.iter_cells():
                stamps = _collect_paragraph_typography_stamps(cell.text_frame, tid, ctx)
                font_sizes.extend(size for size, _ in stamps)
    return font_sizes


def _is_waterfall_payload(payload_cls: type[BasePayload]) -> bool:
    """Identify waterfall payload schema by structural introspection (nested model with float and bool)."""
    for finfo in payload_cls.model_fields.values():
        sub_cls = unwrap_model_type(finfo.annotation)
        if sub_cls and issubclass(sub_cls, BasePayload):
            has_float = any(_is_float_annotation(f.annotation) for f in sub_cls.model_fields.values())
            has_bool = any(f.annotation is bool for f in sub_cls.model_fields.values())
            if has_float and has_bool:
                return True
    return False


def _verify_waterfall_step_columns(step_columns: list[list[Any]]) -> int:
    """Verify each step column structure (bar and textboxes) and return count of negative labels checked."""
    checked_negative_count = 0
    for col in step_columns:
        bars = [s for s in col if not s.has_text_frame or not s.text_frame.text.strip()]
        texts = [s for s in col if s.has_text_frame and s.text_frame.text.strip()]
        assert len(bars) == 1, f"Expected 1 bar in column, found {len(bars)}"
        assert len(texts) == WATERFALL_STEP_TEXTS_COUNT, (
            f"Expected {WATERFALL_STEP_TEXTS_COUNT} textboxes (val, lbl), found {len(texts)}"
        )

        bar_shape = bars[0]
        texts_sorted = sorted(texts, key=lambda s: s.top)
        val_shape = texts_sorted[0]
        lbl_shape = texts_sorted[1]

        val_text = val_shape.text_frame.text.strip()
        if val_text.startswith("-") or val_text.startswith("▲"):
            checked_negative_count += 1
            bar_bottom = bar_shape.top + bar_shape.height
            assert val_shape.top >= bar_bottom - EMU_ROUNDING_TOLERANCE, (
                f"Negative label overlaps bar interior: val_top={val_shape.top}, bar_bottom={bar_bottom}"
            )
            val_bottom = val_shape.top + val_shape.height
            assert val_bottom <= lbl_shape.top + EMU_ROUNDING_TOLERANCE, (
                f"Negative label collides with category label: val_bottom={val_bottom}, lbl_top={lbl_shape.top}"
            )
    return checked_negative_count


def _populate_kpi_max_payload(
    data: Any,
    metas: dict[str, FieldMeta],
    limits_by_path: dict[str, FieldLimit],
    p: str = "",
) -> Any:
    """Populate KPI card string fields with exact maximum characters for physical boundary testing."""
    if isinstance(data, str):
        canon = metas[p].field_path if p in metas else p
        lim = limits_by_path.get(canon)
        if lim is not None and lim.max_chars > 0:
            if lim.font_pt >= SlideMaster.FONT_PT_KPI_SPLIT:
                return "9" * lim.max_chars
            return "あ" * lim.max_chars
        return data
    if isinstance(data, dict):
        return {
            k: _populate_kpi_max_payload(v, metas, limits_by_path, f"{p}.{k}" if p else k)
            for k, v in data.items()
        }
    if isinstance(data, list):
        return [_populate_kpi_max_payload(item, metas, limits_by_path, p) for item in data]
    return data


def _verify_kpi_card_physical_containment(shapes: list[Any], tid: str, mode: str) -> None:
    """Verify that KPI card textboxes do not exceed card inner width or inner height at max characters."""
    for s in shapes:
        if s.has_text_frame:
            tf = s.text_frame
            box_w_pt = s.width.pt
            total_text_h_pt = 0.0
            for p in tf.paragraphs:
                text = p.text.strip()
                if not text:
                    continue
                f_size = p.font.size.pt if p.font.size else SlideMaster.FONT_PT_BODY
                is_secondary = p.font.name == SlideMaster.FONT_FAMILY_SECONDARY
                ratio = SlideMaster.FONT_WIDTH_RATIO_SECONDARY if is_secondary else 1.0
                est_w_pt = len(text) * f_size * ratio
                assert est_w_pt <= box_w_pt + 1.0, (
                    f"Horizontal text overflow in {tid} ({mode}): text='{text}', "
                    f"est_w={est_w_pt:.1f}pt, box_w={box_w_pt:.1f}pt"
                )
                line_h = f_size * SlideMaster.LINE_HEIGHT_MULTIPLIER
                space_after = p.space_after.pt if p.space_after else 0.0
                total_text_h_pt += line_h + space_after

            assert total_text_h_pt <= s.height.pt + 1.0, (
                f"Vertical paragraph stack overflow in {tid} ({mode}): "
                f"total_h={total_text_h_pt:.1f}pt, box_h={s.height.pt:.1f}pt"
            )


class TestPluginContractInvariants:
    """Plugin design governance invariants: discovery, signatures, schema defenses, and immutability."""

    def test_plugin_discovery_and_signature_contract(self) -> None:
        """Verify bijective template resolution, zero CORE-00/fallback, signature adherence, and DAG imports."""
        dispatch_table = build_dynamic_dispatch_table()
        pkg_dir = Path(__file__).resolve().parent.parent / "src" / "slide_engine"
        expected_tids = {
            f"CORE-{p.stem.replace('render_core_', '').upper()}"
            for p in pkg_dir.glob("render_core_*.py")
        }
        assert set(TEMPLATE_REGISTRY.keys()) == expected_tids
        assert set(dispatch_table.keys()) == expected_tids
        assert len(expected_tids) >= 1

        assert "CORE-00" not in TEMPLATE_REGISTRY
        assert "CORE-00" not in dispatch_table
        assert not (pkg_dir / "render_core_00.py").exists()

        for tid, spec in TEMPLATE_REGISTRY.items():
            assert not getattr(spec, "is_fallback", False), f"{tid} must not be marked as fallback"

        for template_id, render_fn in dispatch_table.items():
            sig = inspect.signature(render_fn)
            params = list(sig.parameters.keys())
            assert params == ["slide", "payload", "box"], (
                f"Renderer '{template_id}' parameter signature mismatch: {params} != ['slide', 'payload', 'box']"
            )
            assert sig.return_annotation in (None, "None", type(None))

        _verify_dag_no_cross_plugin_imports(pkg_dir)

    def test_all_templates_define_valid_summary_ja(self) -> None:
        """Verify 100% of discovered templates define a non-empty summary_ja in Japanese."""
        for tid, spec in TEMPLATE_REGISTRY.items():
            assert spec.summary_ja is not None, f"Template '{tid}' missing summary_ja"
            assert isinstance(spec.summary_ja, str)
            assert len(spec.summary_ja.strip()) >= MIN_SUMMARY_JA_LEN, (
                f"Template '{tid}' summary_ja is too short: '{spec.summary_ja}'"
            )
            has_japanese = any(
                "\u3040" <= ch <= "\u30ff" or "\u4e00" <= ch <= "\u9fff" for ch in spec.summary_ja
            )
            assert has_japanese, (
                f"Template '{tid}' summary_ja does not contain Japanese: '{spec.summary_ja}'"
            )

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_schema_validation_defenses(self, tid: str) -> None:
        """Verify single-violation invalid samples, forbid extra fields, DoS string defense, and optional stripping."""
        spec = TEMPLATE_REGISTRY[tid]
        _verify_invalid_samples_single_violation(tid, spec)
        _verify_extra_and_split_constraints(tid, spec)
        _verify_dos_and_optional_stripping(spec)

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_extreme_numerical_defenses(self, tid: str) -> None:
        """Verify that floating point fields reject nan and inf (allow_inf_nan=False)."""
        spec = TEMPLATE_REGISTRY[tid]
        model_cls = spec.payload_type

        p_nan, has_nan = mutate_payload_extremes(spec.sample_payload, model_cls, float("nan"))
        if has_nan:
            with pytest.raises(ValidationError):
                model_cls.model_validate(p_nan)

        p_inf, has_inf = mutate_payload_extremes(spec.sample_payload, model_cls, float("inf"))
        if has_inf:
            with pytest.raises(ValidationError):
                model_cls.model_validate(p_inf)

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_mutation_rendering_resilience(self, tid: str) -> None:
        """Render all mutation payloads across single, lead, and split boxes without crash."""
        spec = TEMPLATE_REGISTRY[tid]
        render_fn = build_dynamic_dispatch_table()[tid]
        configs = _get_template_probe_configurations(spec)

        for _cfg_name, box, is_secondary in configs:
            mutations = _build_mutation_payload_suite(spec, is_secondary)
            for _mut_name, payload in mutations.items():
                shapes = _render_and_collect_shapes(render_fn, payload, box)
                assert isinstance(shapes, list)

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_geometry_containment_invariant(self, tid: str) -> None:
        """All shapes must strictly fit within layout container (or full slide for cover) within 1 EMU."""
        spec = TEMPLATE_REGISTRY[tid]
        render_fn = build_dynamic_dispatch_table()[tid]
        configs = _get_template_probe_configurations(spec)

        slide_boundary = BoundingBox(
            Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT
        )

        for cfg_name, box, is_secondary in configs:
            mutations = _build_mutation_payload_suite(spec, is_secondary)
            container = box if spec.renders_header else slide_boundary

            for _mut_name, payload in mutations.items():
                shapes = _render_and_collect_shapes(render_fn, payload, box)
                _assert_shapes_contained(shapes, container, tid, cfg_name)

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_typography_immutability_invariant(self, tid: str) -> None:
        """Verify explicit font sizes in allowed set, line spacing tolerance, and 1-char vs 300-char stability."""
        spec = TEMPLATE_REGISTRY[tid]
        render_fn = build_dynamic_dispatch_table()[tid]
        configs = _get_template_probe_configurations(spec)

        for cfg_name, box, is_secondary in configs:
            mutations = _build_mutation_payload_suite(spec, is_secondary)

            shapes_1 = _render_and_collect_shapes(render_fn, mutations["1_char"], box)
            sizes_1 = _extract_slide_typography(shapes_1, tid, f"{cfg_name}:1_char")

            shapes_300 = _render_and_collect_shapes(render_fn, mutations["300_chars"], box)
            sizes_300 = _extract_slide_typography(shapes_300, tid, f"{cfg_name}:300_chars")

            has_chart = any(shape.has_chart for shape in shapes_1)
            if not has_chart:
                assert len(sizes_1) > 0, f"Expected non-empty typography in {tid} ({cfg_name})"

            assert sizes_1 == sizes_300, (
                f"Typography drifted between 1-char and 300-char mutations in {tid} ({cfg_name}): "
                f"{[s.pt for s in sizes_1]} != {[s.pt for s in sizes_300]}"
            )

    def test_waterfall_negative_label_geometry_invariants(self) -> None:
        """Verify waterfall negative step value labels never overlap bar interior or category labels."""
        candidates = [
            (tid, spec)
            for tid, spec in TEMPLATE_REGISTRY.items()
            if _is_waterfall_payload(spec.payload_type)
        ]
        assert len(candidates) == 1, "Expected exactly 1 waterfall template in registry"
        tid, spec = candidates[0]
        render_fn = build_dynamic_dispatch_table()[tid]

        box = SlideMaster.CONTENT_BOX
        test_numeric_variations = [
            [-100.0, -50.0, -80.0, -120.0],
            [200.0, -500.0, -100.0, 300.0],
            [-0.01, -0.02, -0.03, -0.04],
        ]

        for num_seq in test_numeric_variations:
            mutated_dict = mutate_payload_numbers(spec.sample_payload, spec.payload_type, num_seq)
            payload = spec.payload_type.model_validate(mutated_dict)
            shapes = _render_and_collect_shapes(render_fn, payload, box)

            _assert_shapes_contained(shapes, box, tid, "waterfall_negative_scale")

            shapes_by_x: dict[int, list[Any]] = {}
            for s in shapes:
                shapes_by_x.setdefault(int(s.left), []).append(s)

            expected_steps = 0
            for f_name in type(payload).model_fields:
                val = getattr(payload, f_name)
                if isinstance(val, list):
                    expected_steps = len(val)
                    break
            assert expected_steps > 0
            step_columns = [
                grp for grp in shapes_by_x.values() if len(grp) == WATERFALL_STEP_SHAPES_COUNT
            ]
            connector_columns = [grp for grp in shapes_by_x.values() if len(grp) == 1]

            assert len(step_columns) == expected_steps, (
                f"Expected {expected_steps} step columns with {WATERFALL_STEP_SHAPES_COUNT} shapes each, "
                f"found {len(step_columns)}. Group lengths: {[len(g) for g in shapes_by_x.values()]}"
            )
            assert len(connector_columns) == expected_steps - 1, (
                f"Expected {expected_steps - 1} connectors with 1 shape each, found {len(connector_columns)}"
            )
            assert len(shapes_by_x) == expected_steps + (expected_steps - 1), (
                f"Unexpected extraneous column groupings in {tid}: {len(shapes_by_x)} != {2 * expected_steps - 1}"
            )

            checked_negatives = _verify_waterfall_step_columns(step_columns)
            assert checked_negatives >= 1, (
                f"Vacuous test execution: zero negative labels checked for num_seq={num_seq}"
            )

    def test_kpi_card_text_fit_invariants(self) -> None:
        """Verify KPI card fields at physical maximum character limits fit within card inner dimensions without overflow."""
        candidates = [
            (tid, spec)
            for tid, spec in TEMPLATE_REGISTRY.items()
            if "KPI" in (spec.description or "")
        ]
        assert len(candidates) == 1, "Expected exactly 1 KPI template in registry"
        tid, spec = candidates[0]
        dispatch_table = build_dynamic_dispatch_table()
        render_fn = dispatch_table[tid]

        # Respect effective body height with lead text (4.250 in) for single and split configurations
        _, body_box_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)
        split_box_lead = SlideMaster.split_horizontal(body_box_lead, 0.5)[0]

        test_configs = [
            ("single", body_box_lead, spec.sample_payload),
            ("split", split_box_lead, spec.effective_split_payload),
        ]

        for mode, box, sample in test_configs:
            is_split = mode == "split"
            limits = run_template_reverse_calculation(
                tid, spec, is_split=is_split, dispatch_table=dispatch_table
            )
            limits_by_path = {lim.field_path: lim for lim in limits}
            metas = extract_field_metadata(spec.payload_type)

            max_payload_dict = _populate_kpi_max_payload(sample, metas, limits_by_path)
            payload = spec.payload_type.model_validate(max_payload_dict)

            shapes = _render_and_collect_shapes(render_fn, payload, box)
            _assert_shapes_contained(shapes, box, tid, f"kpi_max_chars_{mode}")
            _verify_kpi_card_physical_containment(shapes, tid, mode)


# ======================================================================
# Class 3: Devtools Offline Calculation and Zero-Drift Invariants
# ======================================================================


def _collect_marker_paths(data: Any) -> set[str]:
    """Recursively collect canonical field paths from __FIELD:<path>__ markers in data."""
    paths: set[str] = set()
    if isinstance(data, str) and data.startswith("__FIELD:") and data.endswith("__"):
        paths.add(data[8:-2])
    elif isinstance(data, dict):
        for v in data.values():
            paths.update(_collect_marker_paths(v))
    elif isinstance(data, list):
        for item in data:
            paths.update(_collect_marker_paths(item))
    return paths


def _check_ast_purity(
    file_path: Path,
    forbidden: set[str],
    ignored_subtrees: set[str],
) -> list[tuple[int, str]]:
    """Scan AST of a python file to detect forbidden string literals outside ignored subtrees."""
    content = file_path.read_text(encoding="utf-8")
    tree = ast.parse(content, filename=str(file_path))
    violations: list[tuple[int, str]] = []

    def _walk_node(node: ast.AST) -> None:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)):
            if node.name in ignored_subtrees:
                return
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            if node.value in forbidden:
                violations.append((getattr(node, "lineno", 0), node.value))
        for child in ast.iter_child_nodes(node):
            _walk_node(child)

    _walk_node(tree)
    return violations


def _collect_audit_deck_appearances(
    deck: PresentationDeck,
    registry_keys: set[str],
) -> tuple[dict[str, int], set[str]]:
    """Scan deck slides to verify strict registry membership and collect appearance metrics."""
    single_counts: dict[str, int] = {}
    split_covered: set[str] = set()

    for slide in deck.slides:
        assert slide.template_id in registry_keys, (
            f"Unknown template_id '{slide.template_id}' in audit deck"
        )
        if slide.right_template_id is None:
            single_counts[slide.template_id] = single_counts.get(slide.template_id, 0) + 1
        else:
            assert slide.right_template_id in registry_keys, (
                f"Unknown right_template_id '{slide.right_template_id}' in audit deck"
            )
            split_covered.add(slide.template_id)
            split_covered.add(slide.right_template_id)

    return single_counts, split_covered


def _verify_audit_deck_template_contracts(
    registry: dict[str, TemplateSpec],
    single_counts: dict[str, int],
    split_covered: set[str],
) -> None:
    """Verify single, split, and dense mode coverage invariants for all registry templates."""
    for tid, spec in registry.items():
        assert single_counts.get(tid, 0) >= 1, (
            f"Template '{tid}' missing single full-width verification slide in audit deck"
        )
        if spec.supports_split:
            assert tid in split_covered, (
                f"Split-capable template '{tid}' missing split verification slide in audit deck"
            )
        else:
            assert tid not in split_covered, (
                f"Non-split template '{tid}' unexpectedly present in split slide in audit deck"
            )
        if spec.has_secondary_layout and not spec.supports_split:
            assert single_counts.get(tid, 0) >= MIN_DENSE_APPEARANCES, (
                f"Non-split template '{tid}' with secondary layout expected at least "
                f"{MIN_DENSE_APPEARANCES} single slides (standard + high-density), "
                f"found {single_counts.get(tid, 0)}"
            )


def _assert_visual_audit_deck_coverage(
    deck: PresentationDeck,
    registry: dict[str, TemplateSpec],
) -> None:
    """Verify visual audit deck satisfies complete coverage invariants without mirroring slide count arithmetic.

    Invariants verified:
    1. Scope invariant: all slide template IDs (left and right) belong strictly to the registry.
    2. Single mode coverage: every template in registry appears as a single full-width slide.
    3. Split mode coverage: every split-capable template appears in a split slide (and non-split never do).
    4. Dense non-split coverage: templates with secondary layout and no split support appear at least twice in single mode.
    5. Render integrity: presentation generates valid slides matching slide count exactly.
    """
    assert isinstance(deck, PresentationDeck)
    assert len(deck.slides) > 0, "Audit deck must contain at least one slide"

    single_counts, split_covered = _collect_audit_deck_appearances(deck, set(registry.keys()))
    _verify_audit_deck_template_contracts(registry, single_counts, split_covered)

    prs, _ = generate_presentation(deck)
    assert len(prs.slides) == len(deck.slides), (
        f"Generated presentation slide count mismatch: {len(prs.slides)} != {len(deck.slides)}"
    )


COMMON_ALLOWED_FIELD_NAMES: Final[frozenset[str]] = frozenset(SlideDefinition.model_fields.keys())


def _derive_forbidden_field_literals(registry: dict[str, TemplateSpec]) -> set[str]:
    """Dynamically derive forbidden plugin-specific field paths and leaf names."""
    all_fields: set[str] = set()
    for spec in registry.values():
        metas = extract_field_metadata(spec.payload_type)
        for path in metas:
            all_fields.add(path)
            for seg in path.split("."):
                all_fields.add(seg)
    return all_fields - COMMON_ALLOWED_FIELD_NAMES


def _is_markdown_limit_table_row(line: str) -> bool:
    """Check if markdown line represents a row in the reverse-calculated limits table."""
    parts = line.split("|")
    return (
        line.startswith("| `CORE-")
        and len(parts) >= MIN_LIMIT_ROW_PARTS
        and parts[2].strip().startswith("`")
    )


def _verify_rules_markdown_content(
    md: str,
    registry: dict[str, TemplateSpec],
    limits: list[FieldLimit],
) -> None:
    """Verify markdown content covers all registry templates and reverse-calculated limits."""
    lines = md.splitlines()

    for tid in registry:
        assert f"`{tid}`" in md, f"Template '{tid}' missing from rules markdown"

    limit_rows = [line for line in lines if _is_markdown_limit_table_row(line)]
    assert len(limit_rows) == len(limits), (
        f"Mismatch between markdown limit row count and calculated limits: {len(limit_rows)} != {len(limits)}"
    )

    for lim in limits:
        spec = registry.get(lim.template_id)
        if lim.layout_mode == "split":
            layout_label = (
                spec.secondary_mode_label
                if spec and spec.secondary_mode_label
                else "左右分割 (50%)"
            )
        else:
            layout_label = "全スライド共通" if lim.template_id == "CORE-COMMON" else "単体全幅 (100%)"

        prefix = f"| `{lim.template_id}` | `{lim.field_path}` | {layout_label} | "
        matching_rows = [row for row in limit_rows if row.startswith(prefix)]
        assert len(matching_rows) == 1, (
            f"Expected exactly 1 table row for {lim.template_id} {lim.field_path} ({layout_label}), "
            f"found {len(matching_rows)}"
        )

        row = matching_rows[0]
        assert f"**{lim.rec_chars}** 字" in row, f"rec_chars missing in row: {row}"
        assert f"{lim.max_chars} 字" in row, f"max_chars missing in row: {row}"
        assert f"{lim.font_pt:.1f} pt" in row, f"font_pt missing in row: {row}"


class TestDevtoolsZeroDriftInvariants:
    """Devtools design invariants: complete marker extraction, AST purity, subset resilience, and zero-drift sync."""

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_all_injected_field_markers_captured(self, tid: str) -> None:
        """Verify 100% of injected __FIELD:<path>__ markers are captured across single and secondary layouts."""
        spec = TEMPLATE_REGISTRY[tid]
        dispatch_table = build_dynamic_dispatch_table()

        for is_split in [False, True]:
            if is_split and not spec.has_secondary_layout:
                continue

            marked_payload = create_marked_payload(tid, is_split)
            expected_paths = _collect_marker_paths(marked_payload)

            limits = run_template_reverse_calculation(tid, spec, is_split, dispatch_table)
            captured_paths = {lim.field_path for lim in limits}

            assert captured_paths == expected_paths, (
                f"Marker set mismatch in {tid} (split={is_split}): "
                f"missing={expected_paths - captured_paths}, unrequested={captured_paths - expected_paths}"
            )

            for lim in limits:
                assert lim.rec_chars >= 1, f"Invalid rec_chars in {tid}: {lim.rec_chars}"
                assert lim.max_chars >= lim.rec_chars, (
                    f"max_chars < rec_chars in {tid} ({lim.field_path}): {lim.max_chars} < {lim.rec_chars}"
                )
                assert lim.font_pt > 0, f"Non-positive font_pt in {tid}: {lim.font_pt}"

    def test_devtools_and_test_suite_purity_ast(self) -> None:
        """Verify devtools.py and tests/test_engine.py contain zero template ID literals and zero guessing keywords."""
        forbidden_keys = set(TEMPLATE_REGISTRY.keys())
        forbidden_fields = _derive_forbidden_field_literals(TEMPLATE_REGISTRY)
        assert forbidden_fields, "Expected non-empty forbidden plugin field set"
        forbidden_literals = forbidden_keys | forbidden_fields

        dev_ignored_subtrees = {"_extract_description_kwargs"}
        test_ignored_subtrees: set[str] = set()

        root_dir = Path(__file__).resolve().parent.parent
        devtools_path = root_dir / "src" / "slide_engine" / "devtools.py"
        test_path = Path(__file__).resolve()

        dev_violations = _check_ast_purity(devtools_path, forbidden_literals, dev_ignored_subtrees)
        assert not dev_violations, f"Forbidden AST literals in devtools.py: {dev_violations}"

        test_violations = _check_ast_purity(test_path, forbidden_literals, test_ignored_subtrees)
        assert not test_violations, f"Forbidden AST literals in test_engine.py: {test_violations}"

    def test_devtools_subset_resilience(self) -> None:
        """collect_all_rules, build_visual_audit_deck, and generate_presentation must cleanly execute on registry subsets."""
        split_keys = [
            k for k, v in sorted(TEMPLATE_REGISTRY.items(), key=lambda it: natural_sort_key(it[0]))
            if v.supports_split
        ]
        assert len(split_keys) >= ODD_SUBSET_SIZE, (
            "Expected at least 3 split-capable templates in registry"
        )
        subset_split = {k: TEMPLATE_REGISTRY[k] for k in split_keys[:ODD_SUBSET_SIZE]}

        limits_split = collect_all_rules(subset_split)
        assert {lim.template_id for lim in limits_split} == set(subset_split.keys()) | {"CORE-COMMON"}

        deck_split = build_visual_audit_deck(limits_split, registry=subset_split)
        _assert_visual_audit_deck_coverage(deck_split, subset_split)

        non_split_keys = [
            k for k, v in sorted(TEMPLATE_REGISTRY.items(), key=lambda it: natural_sort_key(it[0]))
            if not v.supports_split
        ]
        if non_split_keys:
            subset_non_split = {k: TEMPLATE_REGISTRY[k] for k in non_split_keys}
            limits_non_split = collect_all_rules(subset_non_split)
            assert {lim.template_id for lim in limits_non_split} == set(subset_non_split.keys()) | {"CORE-COMMON"}
            deck_non_split = build_visual_audit_deck(limits_non_split, registry=subset_non_split)
            _assert_visual_audit_deck_coverage(deck_non_split, subset_non_split)

    def test_rules_markdown_zero_drift_and_visual_deck(self) -> None:
        """generate_rules_markdown must match artifacts/AI_SLIDE_RULES.md exactly, and visual deck must render validly."""
        limits = collect_all_rules(TEMPLATE_REGISTRY)
        md1 = generate_rules_markdown(TEMPLATE_REGISTRY, limits)
        md2 = generate_rules_markdown(TEMPLATE_REGISTRY, limits)
        assert md1 == md2

        _verify_rules_markdown_content(md1, TEMPLATE_REGISTRY, limits)

        rules_path = Path(__file__).resolve().parent.parent / "artifacts" / "AI_SLIDE_RULES.md"
        assert rules_path.exists(), f"artifacts/AI_SLIDE_RULES.md not found at {rules_path}"
        disk_content = rules_path.read_text(encoding="utf-8")
        assert disk_content == md1, (
            "artifacts/AI_SLIDE_RULES.md is out of sync with devtools output. "
            "Run 'python -m slide_engine.devtools' to update."
        )

        deck = build_visual_audit_deck(limits)
        _assert_visual_audit_deck_coverage(deck, TEMPLATE_REGISTRY)

    def test_common_header_limits_reverse_calculation(self) -> None:
        """Verify common header fields (title, subtitle, lead_text) satisfy strict geometric invariants."""
        header_limits = calculate_header_limits()
        paths = {lim.field_path: lim for lim in header_limits}
        assert set(paths.keys()) == {"title", "subtitle", "lead_text"}

        header_width_pt = SlideMaster.CONTENT_BOX.width.pt

        # 1. Main title (20pt, up to 2 lines, heading 90% safety factor)
        title_lim = paths["title"]
        assert title_lim.font_pt == SlideMaster.FONT_PT_SLIDE_TITLE
        assert title_lim.is_heading is True
        title_cpl = math.floor(header_width_pt / SlideMaster.FONT_PT_SLIDE_TITLE)
        assert title_lim.max_chars == title_cpl * 2
        assert title_lim.rec_chars == math.floor(title_lim.max_chars * 0.90)
        assert 1 <= title_lim.rec_chars <= title_lim.max_chars

        # 2. Subtitle (10pt, 1 line, heading 90% safety factor)
        sub_lim = paths["subtitle"]
        assert sub_lim.font_pt == SlideMaster.FONT_PT_SUBTITLE
        assert sub_lim.is_heading is True
        sub_cpl = math.floor(header_width_pt / SlideMaster.FONT_PT_SUBTITLE)
        assert sub_lim.max_chars == sub_cpl
        assert sub_lim.rec_chars == math.floor(sub_lim.max_chars * 0.90)
        assert 1 <= sub_lim.rec_chars <= sub_lim.max_chars

        # 3. Lead text (10.5pt, strictly 1 line in inset card, body 80% safety factor)
        lead_lim = paths["lead_text"]
        assert lead_lim.font_pt == SlideMaster.FONT_PT_LEAD
        assert lead_lim.is_heading is False
        lead_box, _ = SlideMaster.get_body_box_with_lead(has_lead_text=True)
        assert lead_box is not None
        inner_lead = lead_box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y)
        lead_cpl = math.floor(inner_lead.width.pt / SlideMaster.FONT_PT_LEAD)
        assert lead_lim.max_chars == lead_cpl
        assert lead_lim.rec_chars == math.floor(lead_lim.max_chars * 0.80)
        assert 1 <= lead_lim.rec_chars <= lead_lim.max_chars

    def test_rules_markdown_preamble_dynamic_sync(self) -> None:
        """Verify rules markdown preamble dynamically reflects header reverse calculation and body box geometry."""
        limits = collect_all_rules(TEMPLATE_REGISTRY)
        md = generate_rules_markdown(TEMPLATE_REGISTRY, limits)
        paths = {lim.field_path: lim for lim in limits if lim.template_id == "CORE-COMMON"}

        t_lim = paths["title"]
        s_lim = paths["subtitle"]
        l_lim = paths["lead_text"]
        _, body_box_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)

        assert f"推奨 **{t_lim.rec_chars}** 字（上限 {t_lim.max_chars} 字 / 最大2行）" in md
        assert f"1行あたり約{t_lim.max_chars // 2}字" in md
        assert f"推奨 **{s_lim.rec_chars}** 字（上限 {s_lim.max_chars} 字 / 1行）" in md
        assert f"推奨 **{l_lim.rec_chars}** 字（上限 {l_lim.max_chars} 字 / **1行厳守**）" in md
        assert f"実効ボディ高（{body_box_lead.height.inches:.3f} in）" in md

    def test_metadata_quota_not_collapsed_to_single_char(self) -> None:
        """Verify fields with explicit quota metadata do not collapse to 1 char."""
        limits = collect_all_rules(TEMPLATE_REGISTRY)
        for tid, spec in TEMPLATE_REGISTRY.items():
            metas = extract_field_metadata(spec.payload_type)
            for path, meta in metas.items():
                if meta.quota is not None:
                    matched = [
                        lim for lim in limits
                        if lim.template_id == tid and lim.field_path == path
                    ]
                    for lim in matched:
                        q_max, q_rec = meta.quota
                        assert lim.rec_chars >= min(q_rec, 2), (
                            f"Field {tid}.{path} quota collapsed: rec={lim.rec_chars}"
                        )
                        assert lim.max_chars >= min(q_max, 2)

    def test_body_box_lead_shrink_invariants(self) -> None:
        """Verify body box height strictly considers lead text reduction for header-rendering slides."""
        _, body_box_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)
        assert body_box_lead.height < SlideMaster.CONTENT_BOX.height
        assert body_box_lead.top > SlideMaster.CONTENT_BOX.top

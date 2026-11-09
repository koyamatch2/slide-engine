"""Comprehensive test suite for Slide Engine.

Verifies:
1. TestDynamicDispatch: Bijective 1-to-1 template registry resolution, zero fallback / CORE-00 absence,
   and strict (slide, payload, box) 3-argument function signatures.
2. TestSchemaAndStructuralDefenses: Pydantic V2 structural integrity constraints, boundary limits,
   denial-of-service protection (>1000 chars), and 300-character long text pass-through.
3. TestGeometryAndRendering: Error-free sample deck generation, clean template rendering across
   single and split layouts, absolute font.size and line_spacing OpenXML stamping, and CLI telemetry.
4. TestDevtoolsAndRuleSync: Offline rule calculation, deterministic Markdown generation,
   synchronization with artifacts/AI_SLIDE_RULES.md, and visual audit deck structural validity.
"""

from __future__ import annotations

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
    _resolve_safe_asset_path,
    build_dynamic_dispatch_table,
    generate_presentation,
)
from slide_engine.core_base import (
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
    _is_literal_field,
    build_visual_audit_deck,
    collect_all_rules,
    generate_rules_markdown,
)
from slide_engine.models import (
    LONG_TEXT_PASSTHROUGH_LEN,
    MAX_SLIDES_PER_DECK,
    TEMPLATE_REGISTRY,
    BasePayload,
    FieldMeta,
    PresentationDeck,
    SlideDefinition,
    TemplateSpec,
    extract_field_metadata,
    unwrap_model_type,
)

# ======================================================================
# Test-wide Tolerances and SSOT Extraction Invariants
# ======================================================================

# Absolute physical tolerances (IMMUTABLE: do not loosen under any circumstances)
EMU_ROUNDING_TOLERANCE: Final[int] = 1  # 1 EMU integer rounding tolerance
LINE_SPACING_EMU_TOLERANCE: Final[int] = 10  # 10 EMU OpenXML line spacing conversion tolerance


def _build_allowed_font_sizes() -> frozenset[Length]:
    """Dynamically derive the set of strictly allowed font sizes from SlideMaster tokens."""
    return frozenset(
        FontEngine.pt(val)
        for name, val in SlideMaster.__dict__.items()
        if name.startswith("FONT_PT_") and isinstance(val, (int, float))
    )


ALLOWED_FONT_SIZES: Final[frozenset[Length]] = _build_allowed_font_sizes()


def _extract_numeric_bounds(
    model_cls: type[BaseModel], field_name: str
) -> tuple[float, float]:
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


def _find_model_field_info(model_cls: type[BasePayload], seg: str) -> Any:
    """Find FieldInfo in model_cls by field name or rule_group."""
    for fname, finfo in model_cls.model_fields.items():
        if fname == seg:
            return finfo
        raw_extra = finfo.json_schema_extra
        rule_group = raw_extra.get("rule_group") if isinstance(raw_extra, dict) else None
        if rule_group == seg:
            return finfo
    return None


def _resolve_field_info(model_cls: type[BasePayload], path: str) -> Any:
    """Traverse path segments to locate target FieldInfo in model hierarchy."""
    if not path:
        return None
    current_cls: type[BasePayload] | None = model_cls
    segments = path.split(".")
    for idx, seg in enumerate(segments):
        if current_cls is None or not issubclass(current_cls, BasePayload):
            return None
        finfo = _find_model_field_info(current_cls, seg)
        if finfo is None:
            return None
        if idx == len(segments) - 1:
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
    respect_constraints: bool,
) -> str:
    """Mutate a single string value according to schema constraints."""
    if _is_literal_field(model_cls, path):
        return val
    finfo = _resolve_field_info(model_cls, path)
    effective_len = target_len
    if respect_constraints and finfo is not None:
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
    respect_constraints: bool = True,
) -> Any:
    """Recursively mutate string fields to target_len Japanese characters."""
    if isinstance(data, str):
        return _mutate_string_value(
            data, model_cls, target_len, path, respect_constraints
        )
    if isinstance(data, dict):
        return {
            k: mutate_payload_strings(
                v, model_cls, target_len, f"{path}.{k}" if path else k, respect_constraints
            )
            for k, v in data.items()
        }
    if isinstance(data, list):
        return [
            mutate_payload_strings(
                item, model_cls, target_len, path, respect_constraints
            )
            for item in data
        ]
    return data


def mutate_payload_numbers(
    data: Any,
    model_cls: type[BasePayload],
    target_val: float,
    path: str = "",
) -> Any:
    """Recursively replace float fields with target_val, respecting constraints."""
    finfo = _resolve_field_info(model_cls, path)
    if isinstance(data, (int, float)) and not isinstance(data, bool):
        if finfo is not None and _is_float_annotation(finfo.annotation):
            if _check_numeric_bounds_violation(finfo, target_val):
                return data
            return target_val
        return data

    if isinstance(data, dict):
        return {
            k: mutate_payload_numbers(
                v, model_cls, target_val, f"{path}.{k}" if path else k
            )
            for k, v in data.items()
        }
    if isinstance(data, list):
        return [
            mutate_payload_numbers(item, model_cls, target_val, path)
            for item in data
        ]
    return data


def strip_optional_fields(
    data: Any,
    model_cls: type[BasePayload],
    path: str = "",
) -> Any:
    """Generate minimal payload by replacing optional fields with None."""
    if not isinstance(data, dict):
        return copy.deepcopy(data)

    res: dict[str, Any] = {}
    for k, v in data.items():
        child_path = f"{path}.{k}" if path else k
        finfo = _find_model_field_info(model_cls, k)
        if finfo is not None and _is_optional_field(finfo):
            res[k] = None
            continue

        sub_cls = unwrap_model_type(finfo.annotation) if finfo else None
        if isinstance(v, dict) and sub_cls and issubclass(sub_cls, BasePayload):
            res[k] = strip_optional_fields(v, sub_cls, child_path)
        elif isinstance(v, list) and sub_cls and issubclass(sub_cls, BasePayload):
            res[k] = [
                strip_optional_fields(item, sub_cls, child_path)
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
                k: _inject(v, f"{curr_path}.{k}" if curr_path else k)
                for k, v in curr_data.items()
            }
        if isinstance(curr_data, list):
            return [_inject(item, curr_path) for item in curr_data]
        return curr_data

    if not isinstance(data, dict):
        raise TypeError("Payload data must be a dictionary.")

    result = _inject(data, path)
    return result, injected


# ======================================================================
# 1. Dynamic Dispatch Verification
# ======================================================================


class TestDynamicDispatch:
    """Verifies template registry, filesystem synchronization, and renderer function signatures."""

    def test_all_registered_templates_have_renderers(self) -> None:
        """Bijective 1-to-1 matching across filesystem, TEMPLATE_REGISTRY, and dispatch_table."""
        dispatch_table = build_dynamic_dispatch_table()
        pkg_dir = Path(__file__).resolve().parent.parent / "src" / "slide_engine"
        expected_tids = {
            f"CORE-{p.stem.replace('render_core_', '').upper()}"
            for p in pkg_dir.glob("render_core_*.py")
        }
        assert set(TEMPLATE_REGISTRY.keys()) == expected_tids
        assert set(dispatch_table.keys()) == expected_tids
        assert len(expected_tids) >= 1

    def test_no_core00_or_fallback_registered(self) -> None:
        """CORE-00 and fallback mechanisms must be completely eradicated."""
        dispatch_table = build_dynamic_dispatch_table()
        assert "CORE-00" not in TEMPLATE_REGISTRY
        assert "CORE-00" not in dispatch_table

        pkg_dir = Path(__file__).resolve().parent.parent / "src" / "slide_engine"
        assert not (pkg_dir / "render_core_00.py").exists()

        for tid, spec in TEMPLATE_REGISTRY.items():
            assert not getattr(spec, "is_fallback", False), f"{tid} must not be marked as fallback"

    def test_renderer_function_signatures(self) -> None:
        """All renderers must strictly accept (slide, payload, box) -> None."""
        dispatch_table = build_dynamic_dispatch_table()
        for template_id, render_fn in dispatch_table.items():
            sig = inspect.signature(render_fn)
            params = list(sig.parameters.keys())
            assert params == ["slide", "payload", "box"], (
                f"Renderer '{template_id}' parameter signature mismatch: {params} != ['slide', 'payload', 'box']"
            )
            assert sig.return_annotation in (None, "None", type(None))

    def test_template_spec_secondary_layout_properties(self) -> None:
        """TemplateSpec must correctly resolve secondary_mode_label and has_secondary_layout."""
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

    def test_extract_field_metadata_recursive_resolution(self) -> None:
        """extract_field_metadata must resolve descriptions, quotas, ratio_quotas, and rule_groups."""
        class SubItem(BasePayload):
            name: str = Field(description="アイテム名")
            badge: str = Field(
                default="P0",
                description="バッジ表記",
                json_schema_extra=dict[str, Any](quota=(6, 4)),
            )
            unit: str = Field(
                default="円",
                description="単位表記",
                json_schema_extra=dict[str, Any](ratio_quota=0.30, quota=[6, 4]),
            )

        class RootPayload(BasePayload):
            title: str = Field(description="ルート見出し")
            items: list[SubItem] = Field(description="リスト項目")
            grouped_item: SubItem = Field(json_schema_extra={"rule_group": "custom_group"})

        metas = extract_field_metadata(RootPayload)

        # 1. Direct leaf field
        assert "title" in metas
        assert metas["title"].description == "ルート見出し"
        assert metas["title"].quota is None
        assert metas["title"].ratio_quota is None

        # 2. Nested model in list
        assert "items.name" in metas
        assert metas["items.name"].description == "アイテム名"
        assert "items.badge" in metas
        assert metas["items.badge"].quota == (6, 4)
        assert "items.unit" in metas
        assert metas["items.unit"].quota == (6, 4)
        assert metas["items.unit"].ratio_quota == 0.30

        # 3. Rule group consolidation and raw aliases
        assert "custom_group.name" in metas
        assert "custom_group.badge" in metas
        assert metas["custom_group.badge"].quota == (6, 4)
        assert "grouped_item.name" in metas  # Raw alias
        assert metas["grouped_item.name"].description == "アイテム名"

        # 4. FieldMeta.format_description dynamic placeholders
        fm_template = FieldMeta(
            field_path="test",
            description="テーブル列ヘッダー ({num_cols}列 × {num_rows}行)",
        )
        assert fm_template.format_description(num_cols=4, num_rows=6) == "テーブル列ヘッダー (4列 × 6行)"
        # Missing placeholder must remain untouched without error
        assert fm_template.format_description(num_cols=4) == "テーブル列ヘッダー (4列 × {num_rows}行)"
        # Extra kwargs are safely ignored
        assert fm_template.format_description(num_cols=4, num_rows=6, extra="foo") == "テーブル列ヘッダー (4列 × 6行)"

        # 5. Check real registry template models resolve without error
        for tid, spec in TEMPLATE_REGISTRY.items():
            mod_metas = extract_field_metadata(spec.payload_type)
            assert isinstance(mod_metas, dict)
            assert len(mod_metas) > 0, f"{tid} must have extracted field metadata"


# ======================================================================
# 2. Schema and Structural Defenses Verification
# ======================================================================


class TestSchemaAndStructuralDefenses:
    """Verifies Pydantic V2 structural validation, error defenses, and long text pass-through."""

    def test_template_custom_invalid_payloads_rejected(self) -> None:
        """Every template must define at least one invalid sample and reject it via ValidationError."""
        for tid, spec in TEMPLATE_REGISTRY.items():
            assert len(spec.invalid_sample_payloads) >= 1, (
                f"Template '{tid}' must define invalid_sample_payloads"
            )
            for invalid_payload in spec.invalid_sample_payloads:
                with pytest.raises(ValidationError) as exc_info:
                    spec.payload_type.model_validate(invalid_payload)
                assert len(exc_info.value.errors()) == 1

    def test_deck_slide_count_limit(self) -> None:
        """Deck must allow up to MAX_SLIDES_PER_DECK (100) and reject 101 slides."""
        spec = TEMPLATE_REGISTRY["CORE-01"]
        slide_dict = {
            "template_id": "CORE-01",
            "title": "Title",
            "payload": spec.sample_payload,
        }
        # 100 slides is valid
        PresentationDeck.model_validate(
            {"theme_name": "corporate_blue", "slides": [slide_dict] * MAX_SLIDES_PER_DECK}
        )
        # 101 slides is rejected
        with pytest.raises(ValidationError):
            PresentationDeck.model_validate(
                {"theme_name": "corporate_blue", "slides": [slide_dict] * (MAX_SLIDES_PER_DECK + 1)}
            )

    def test_theme_name_path_traversal_and_invalid_chars(self) -> None:
        """PresentationDeck must reject path traversal sequences and invalid theme characters."""
        spec = TEMPLATE_REGISTRY["CORE-01"]
        slide_dict = {
            "template_id": "CORE-01",
            "title": "Title",
            "payload": spec.sample_payload,
        }
        invalid_themes = [
            "../../../../etc/passwd",
            "/app/assets/malicious",
            "../corporate_blue",
            "corporate/blue",
            "theme\\sub",
            "theme name with space",
            "theme$special!",
            "",
            "a" * 1001,
        ]
        for inv_theme in invalid_themes:
            with pytest.raises(ValidationError):
                PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [slide_dict]})

    def test_resolve_safe_asset_path_containment(self) -> None:
        """Controller _resolve_safe_asset_path must return None for traversal or missing themes."""
        assert _resolve_safe_asset_path("../../../../etc/passwd") is None
        assert _resolve_safe_asset_path("..\\something") is None
        assert _resolve_safe_asset_path("non_existent_random_theme_12345") is None

    def test_unsupported_split_template_raises_error(self) -> None:
        """Templates with supports_split=False must reject horizontal split."""
        for tid in ["CORE-01", "CORE-02"]:
            spec = TEMPLATE_REGISTRY[tid]
            with pytest.raises(ValidationError, match="does not support horizontal split"):
                SlideDefinition.model_validate(
                    {
                        "template_id": tid,
                        "title": f"Invalid Split for {tid}",
                        "payload": spec.sample_payload,
                        "right_template_id": "CORE-10",
                        "right_payload": TEMPLATE_REGISTRY["CORE-10"].effective_split_payload,
                    }
                )

    def test_payload_purity_rejects_extra_fields(self) -> None:
        """All registered template payloads must reject forbidden extra attributes."""
        for _tid, spec in TEMPLATE_REGISTRY.items():
            sample_with_extra = dict(spec.sample_payload)
            sample_with_extra["__forbidden_injected_extra__"] = "malicious"
            with pytest.raises(ValidationError, match="Extra inputs are not permitted"):
                spec.payload_type.model_validate(sample_with_extra)

    def test_split_ratio_and_partial_fields_bounds(self) -> None:
        """Split layout must enforce ratio bounds (0.25..0.75) and pair right_template_id with right_payload."""
        p_left = TEMPLATE_REGISTRY["CORE-10"].effective_split_payload
        p_right = TEMPLATE_REGISTRY["CORE-20"].effective_split_payload

        # Ratio out of bounds
        with pytest.raises(ValidationError, match="greater than or equal to 0.25"):
            SlideDefinition.model_validate(
                {
                    "template_id": "CORE-10",
                    "title": "Invalid Ratio",
                    "payload": p_left,
                    "right_template_id": "CORE-20",
                    "right_payload": p_right,
                    "split_ratio": 0.20,
                }
            )
        with pytest.raises(ValidationError, match="less than or equal to 0.75"):
            SlideDefinition.model_validate(
                {
                    "template_id": "CORE-10",
                    "title": "Invalid Ratio",
                    "payload": p_left,
                    "right_template_id": "CORE-20",
                    "right_payload": p_right,
                    "split_ratio": 0.80,
                }
            )

        # Partial split fields
        with pytest.raises(ValidationError, match="must be provided together"):
            SlideDefinition.model_validate(
                {
                    "template_id": "CORE-10",
                    "title": "Missing Payload",
                    "payload": p_left,
                    "right_template_id": "CORE-20",
                }
            )
        with pytest.raises(ValidationError, match="must be provided together"):
            SlideDefinition.model_validate(
                {
                    "template_id": "CORE-10",
                    "title": "Missing ID",
                    "payload": p_left,
                    "right_payload": p_right,
                }
            )

    def test_table_structural_invariants(self) -> None:
        """CORE-10 Table must strictly enforce column matching, highlight row range, and dimensions."""
        spec = TEMPLATE_REGISTRY["CORE-10"]

        # Column mismatch: row has 3 cells while headers has 2
        with pytest.raises(ValidationError, match="column count"):
            spec.payload_type.model_validate(
                {
                    "headers": ["Col1", "Col2"],
                    "rows": [["A", "B", "C"]],
                }
            )

        # highlight_row_index out of bounds
        with pytest.raises(ValidationError, match="highlight_row_index"):
            spec.payload_type.model_validate(
                {
                    "headers": ["Col1", "Col2"],
                    "rows": [["A", "B"]],
                    "highlight_row_index": 5,
                }
            )

        # Row count out of bounds (> 15)
        with pytest.raises(ValidationError):
            spec.payload_type.model_validate(
                {
                    "headers": ["Col1"],
                    "rows": [["Val"]] * 16,
                }
            )

    def test_chart_structural_invariants(self) -> None:
        """CORE-30 Chart must enforce series length matching categories and single series for pie chart."""
        spec = TEMPLATE_REGISTRY["CORE-30"]

        # Series values length mismatch
        with pytest.raises(ValidationError, match="does not match categories length"):
            spec.payload_type.model_validate(
                {
                    "chart_type": "column",
                    "categories": ["Cat1", "Cat2"],
                    "series": [{"name": "S1", "values": [10.0, 20.0, 30.0]}],
                }
            )

        # Pie chart with 2 series
        with pytest.raises(ValidationError, match="requires exactly 1 series"):
            spec.payload_type.model_validate(
                {
                    "chart_type": "pie",
                    "categories": ["Cat1", "Cat2"],
                    "series": [
                        {"name": "S1", "values": [10.0, 20.0]},
                        {"name": "S2", "values": [30.0, 40.0]},
                    ],
                }
            )

    def test_collection_bounds_invariants(self) -> None:
        """Template item collection bounds must be strictly enforced."""
        # CORE-02: items min 1, max 8
        spec_02 = TEMPLATE_REGISTRY["CORE-02"]
        with pytest.raises(ValidationError, match="at least 1"):
            spec_02.payload_type.model_validate({"items": []})
        with pytest.raises(ValidationError, match="at most 8"):
            spec_02.payload_type.model_validate(
                {"items": [{"number": f"0{i}", "title": f"T{i}"} for i in range(1, 10)]}
            )

        # CORE-20: steps min 2, max 6
        spec_20 = TEMPLATE_REGISTRY["CORE-20"]
        with pytest.raises(ValidationError, match="at least 2"):
            spec_20.payload_type.model_validate(
                {"steps": [{"step_number": 1, "title": "S1", "description": "D1"}]}
            )
        with pytest.raises(ValidationError, match="at most 6"):
            spec_20.payload_type.model_validate(
                {
                    "steps": [
                        {"step_number": i, "title": f"S{i}", "description": f"D{i}"}
                        for i in range(1, 8)
                    ]
                }
            )

        # CORE-40: 4 quadrants required (missing quadrant must raise ValidationError)
        spec_40 = TEMPLATE_REGISTRY["CORE-40"]
        sample_40 = dict(spec_40.sample_payload)
        del sample_40["bottom_right"]
        with pytest.raises(ValidationError, match="bottom_right"):
            spec_40.payload_type.model_validate(sample_40)

        # CORE-60: metrics min 2, max 4
        spec_60 = TEMPLATE_REGISTRY["CORE-60"]
        with pytest.raises(ValidationError, match="at least 2"):
            spec_60.payload_type.model_validate({"metrics": [{"label": "L1", "value": "100"}]})
        with pytest.raises(ValidationError, match="at most 4"):
            spec_60.payload_type.model_validate(
                {"metrics": [{"label": f"L{i}", "value": f"{i}00"} for i in range(1, 6)]}
            )

        # CORE-80: steps min 2, max 8
        spec_80 = TEMPLATE_REGISTRY["CORE-80"]
        with pytest.raises(ValidationError, match="at least 2"):
            spec_80.payload_type.model_validate(
                {"steps": [{"label": "S1", "value": 10.0, "is_total": True}]}
            )
        with pytest.raises(ValidationError, match="at most 8"):
            spec_80.payload_type.model_validate(
                {
                    "steps": [
                        {"label": f"S{i}", "value": 10.0, "is_total": (i == 1)}
                        for i in range(1, 10)
                    ]
                }
            )

    def test_dos_protection_over_1000_chars_rejected(self) -> None:
        """Strings exceeding 1000 characters must be rejected by Pydantic to prevent DoS attacks."""
        spec = TEMPLATE_REGISTRY["CORE-50"]
        with pytest.raises(ValidationError):
            spec.payload_type.model_validate(
                {"placeholder_label": "A" * 1001}
            )

    def test_long_text_pass_through_300_chars(self) -> None:
        """Every template must accept 300-character Japanese text without validation error or render crash."""
        dispatch = build_dynamic_dispatch_table()

        for tid, spec in TEMPLATE_REGISTRY.items():
            long_payload_dict = mutate_payload_strings(
                spec.sample_payload,
                spec.payload_type,
                LONG_TEXT_PASSTHROUGH_LEN,
            )
            # 1. Pydantic schema validation must pass
            validated_payload = spec.payload_type.model_validate(long_payload_dict)
            assert validated_payload is not None

            # 2. Single-pane rendering must pass without error
            prs = Presentation()
            prs.slide_width = SlideMaster.SLIDE_WIDTH
            prs.slide_height = SlideMaster.SLIDE_HEIGHT
            slide_single = prs.slides.add_slide(prs.slide_layouts[6])
            render_fn = dispatch[tid]
            render_fn(slide_single, validated_payload, SlideMaster.CONTENT_BOX)

            # 3. Split-pane rendering must pass without error if supported
            if spec.supports_split:
                slide_split = prs.slides.add_slide(prs.slide_layouts[6])
                render_fn(slide_split, validated_payload, SlideMaster.CONTENT_BOX_LEFT_HALF)

    def test_generic_payload_mutators_contracts(self) -> None:
        """Generic mutators must produce valid mutations and correctly isolate extrema."""
        for _tid, spec in TEMPLATE_REGISTRY.items():
            sample = spec.sample_payload
            model_cls = spec.payload_type

            # 1. 1-character mutation validation
            p_1char = mutate_payload_strings(sample, model_cls, 1)
            assert model_cls.model_validate(p_1char) is not None

            # 2. 300-character mutation validation
            p_300char = mutate_payload_strings(
                sample, model_cls, LONG_TEXT_PASSTHROUGH_LEN
            )
            assert model_cls.model_validate(p_300char) is not None

            # 3. Optional stripped mutation validation
            p_opt = strip_optional_fields(sample, model_cls)
            assert model_cls.model_validate(p_opt) is not None

            # 4. Number zero mutation (if valid against bounds)
            p_num0 = mutate_payload_numbers(sample, model_cls, 0.0)
            assert isinstance(p_num0, dict)

            # 5. Extreme values injection (nan)
            p_nan, has_float = mutate_payload_extremes(sample, model_cls, float("nan"))
            if has_float:
                with pytest.raises(ValidationError):
                    model_cls.model_validate(p_nan)


# ======================================================================
# 3. Geometry, Typography Stamping, and Rendering Verification
# ======================================================================


class TestGeometryAndRendering:
    """Verifies end-to-end presentation generation, geometry math, typography stamping, and CLI execution."""

    def test_sample_deck_runs_cleanly(self) -> None:
        """examples/sample_deck.json must process cleanly and produce valid PPTX bytes and telemetry."""
        sample_path = Path(__file__).resolve().parent.parent / "examples" / "sample_deck.json"
        deck = PresentationDeck.model_validate_json(sample_path.read_text(encoding="utf-8"))
        prs, summary = generate_presentation(deck)

        assert summary["event"] == "deck_generation_summary"
        assert summary["total_slides"] == len(deck.slides)
        assert summary["rendered_slides"] == len(deck.slides)
        assert summary["duration_ms"] > 0

        # Verify PPTX serialization and re-loading
        buffer = io.BytesIO()
        prs.save(buffer)
        buffer.seek(0)
        reloaded_prs = Presentation(buffer)
        assert len(reloaded_prs.slides) == len(deck.slides)

    def test_all_registered_templates_render_cleanly(self) -> None:
        """Every registered template must render without error on single and split panes."""
        dispatch = build_dynamic_dispatch_table()
        prs = Presentation()
        prs.slide_width = SlideMaster.SLIDE_WIDTH
        prs.slide_height = SlideMaster.SLIDE_HEIGHT

        for tid, spec in TEMPLATE_REGISTRY.items():
            render_fn = dispatch[tid]
            payload = spec.payload_type.model_validate(spec.sample_payload)

            # Single pane
            slide_single = prs.slides.add_slide(prs.slide_layouts[6])
            render_fn(slide_single, payload, SlideMaster.CONTENT_BOX)

            # Split pane (if supported)
            if spec.supports_split:
                slide_split = prs.slides.add_slide(prs.slide_layouts[6])
                render_fn(slide_split, payload, SlideMaster.CONTENT_BOX_LEFT_HALF)

    def test_absolute_font_size_and_line_spacing_stamped(self) -> None:
        """All rendered text paragraphs must be stamped with explicit Length font.size and line_spacing."""
        sample_path = Path(__file__).resolve().parent.parent / "examples" / "sample_deck.json"
        deck = PresentationDeck.model_validate_json(sample_path.read_text(encoding="utf-8"))
        prs, _ = generate_presentation(deck)

        checked_count = 0
        for slide in prs.slides:
            for shape in slide.shapes:
                if shape.has_text_frame:
                    checked_count += self._verify_text_frame_stamps(shape.text_frame)
                if shape.has_table:
                    for cell in shape.table.iter_cells():
                        checked_count += self._verify_text_frame_stamps(cell.text_frame)

        assert checked_count > 0, "Expected at least one non-empty paragraph to verify stamps"

    @staticmethod
    def _verify_text_frame_stamps(tf: Any) -> int:
        """Verify explicit font.size and line_spacing on all non-empty paragraphs in a text frame."""
        count = 0
        for p in tf.paragraphs:
            if not p.text or not p.text.strip():
                continue
            assert p.font.size is not None, f"Paragraph '{p.text[:30]}' is missing font.size"
            assert isinstance(p.font.size, Length)
            assert p.font.size > 0
            assert p.line_spacing is not None, f"Paragraph '{p.text[:30]}' is missing line_spacing"
            assert isinstance(p.line_spacing, Length)
            expected_spacing = int(p.font.size * SlideMaster.LINE_HEIGHT_MULTIPLIER)
            assert abs(int(p.line_spacing) - expected_spacing) <= 10, (
                f"line_spacing {int(p.line_spacing)} deviates from {expected_spacing}"
            )
            count += 1
        return count

    def test_content_box_calculated_matches_legacy_constants(self) -> None:
        """Calculated CONTENT_BOX must match legacy hardcoded dimensions exactly down to the EMU."""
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

    def test_bounding_box_geometry_and_invariants(self) -> None:
        """BoundingBox coordinate math and inset behavior must maintain Length types and clamp safely."""
        box = BoundingBox(
            left=Length(1000),
            top=Length(2000),
            width=Length(3000),
            height=Length(4000),
        )
        assert box.right == Length(4000)
        assert box.bottom == Length(6000)
        assert isinstance(box.right, Length)
        assert isinstance(box.bottom, Length)

        # Inset normal
        box_inches = BoundingBox(Inches(1.0), Inches(1.0), Inches(2.0), Inches(1.5))
        normal_inset = box_inches.inset(Inches(0.2), Inches(0.1))
        assert normal_inset.left == Inches(1.2)
        assert normal_inset.top == Inches(1.1)
        assert normal_inset.width == Inches(1.6)
        assert normal_inset.height == Inches(1.3)

        # Inset clamped at default minimums (0.4in x 0.3in)
        clamped_inset = box_inches.inset(Inches(5.0), Inches(5.0))
        assert clamped_inset.width >= Inches(0.400)
        assert clamped_inset.height >= Inches(0.300)

    def test_split_horizontal_geometry_conservation(self) -> None:
        """split_horizontal must conserve total container width and align vertical bounds."""
        content_box = SlideMaster.CONTENT_BOX
        left_box, right_box = SlideMaster.split_horizontal(content_box, split_ratio=0.5)

        assert isinstance(left_box.left, Length)
        assert isinstance(left_box.width, Length)
        assert isinstance(right_box.left, Length)
        assert isinstance(right_box.width, Length)

        assert left_box.left == content_box.left
        assert left_box.top == content_box.top
        assert right_box.top == content_box.top
        assert left_box.height == content_box.height
        assert right_box.height == content_box.height

        gap = SlideMaster.SPLIT_GAP
        assert abs(int(left_box.width + right_box.width + gap) - int(content_box.width)) <= 1
        assert right_box.left == Length(left_box.left + left_box.width + gap)
        assert right_box.right <= SlideMaster.SLIDE_WIDTH
        assert right_box.bottom <= SlideMaster.SLIDE_HEIGHT

        # Direct BoundingBox.split_horizontal method returns identical layout
        direct_left, direct_right = content_box.split_horizontal(0.5, gap)
        assert direct_left == left_box
        assert direct_right == right_box

    def test_adaptive_grid_layout_behavior(self) -> None:
        """adaptive_grid must handle zero items, balance 2x2 grids, and collapse in narrow boxes."""
        box = BoundingBox(Inches(1), Inches(1), Inches(10.0), Inches(6.0))

        # 0 or negative items -> empty list
        assert box.adaptive_grid(0, Inches(3.0), Inches(0.2)) == []
        assert box.adaptive_grid(-2, Inches(3.0), Inches(0.2)) == []

        # 4 items with min_col_width=3.0in in 10in container -> 2x2 grid
        grid_4 = box.adaptive_grid(4, Inches(3.0), Inches(0.2), balance_rows=True)
        assert len(grid_4) == 4
        assert grid_4[0].top == grid_4[1].top
        assert grid_4[2].top > grid_4[0].top
        assert grid_4[2].top == grid_4[3].top

        # Narrow container collapses to 1 column
        narrow_box = BoundingBox(Inches(1), Inches(1), Inches(2.0), Inches(6.0))
        grid_narrow = narrow_box.adaptive_grid(3, Inches(3.0), Inches(0.2))
        assert len(grid_narrow) == 3
        assert grid_narrow[0].left == grid_narrow[1].left == grid_narrow[2].left
        assert grid_narrow[0].top < grid_narrow[1].top < grid_narrow[2].top

    def test_lead_text_box_offset(self) -> None:
        """Lead text presence must reduce and offset the body content box."""
        lead_box, body_box = SlideMaster.get_body_box_with_lead(has_lead_text=True)
        assert lead_box is not None
        assert lead_box.top == SlideMaster.CONTENT_BOX.top
        expected_top = Length(
            SlideMaster.CONTENT_BOX.top
            + SlideMaster.LEAD_TEXT_HEIGHT
            + SlideMaster.LEAD_TEXT_GAP
        )
        assert body_box.top == expected_top
        assert body_box.height < SlideMaster.CONTENT_BOX.height

        # Direct BoundingBox.split_vertical_top returns identical layout
        direct_lead, direct_body = SlideMaster.CONTENT_BOX.split_vertical_top(
            SlideMaster.LEAD_TEXT_HEIGHT,
            SlideMaster.LEAD_TEXT_GAP,
        )
        assert direct_lead == lead_box
        assert direct_body == body_box

        # Without lead text
        no_lead, full_body = SlideMaster.get_body_box_with_lead(has_lead_text=False)
        assert no_lead is None
        assert full_body == SlideMaster.CONTENT_BOX

    def test_clean_slide_canvas_purges_shapes(self) -> None:
        """clean_slide_canvas must remove all dynamic shapes on the canvas."""
        prs = Presentation()
        prs.slide_width = SlideMaster.SLIDE_WIDTH
        prs.slide_height = SlideMaster.SLIDE_HEIGHT
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        slide.shapes.add_textbox(Inches(1), Inches(1), Inches(2), Inches(2))
        slide.shapes.add_table(2, 2, Inches(3), Inches(3), Inches(2), Inches(2))
        assert len(slide.shapes) == 2

        ShapeBuilder.clean_slide_canvas(slide)
        assert len(slide.shapes) == 0

    def test_paragraph_spec_effective_properties(self) -> None:
        """ParagraphSpec must resolve effective_is_heading and effective_max_lines properly."""
        # Default heading (bold=True)
        spec_h = ParagraphSpec(text="Heading", bold=True)
        assert spec_h.effective_is_heading is True
        assert spec_h.effective_max_lines == 1

        # Default body (bold=False)
        spec_b = ParagraphSpec(text="Body", bold=False)
        assert spec_b.effective_is_heading is False
        assert spec_b.effective_max_lines is None

        # Explicit heading flag overriding bold
        spec_override_h = ParagraphSpec(text="Not heading but bold", bold=True, is_heading=False)
        assert spec_override_h.effective_is_heading is False
        assert spec_override_h.effective_max_lines is None

        # Explicit max_lines overriding default
        spec_custom_lines = ParagraphSpec(text="Multi-line heading", bold=True, max_lines=2)
        assert spec_custom_lines.effective_is_heading is True
        assert spec_custom_lines.effective_max_lines == 2

        # Non-heading with explicit 1 line (e.g. trend/badge/unit)
        spec_single_body = ParagraphSpec(text="Trend", bold=False, max_lines=1)
        assert spec_single_body.effective_is_heading is False
        assert spec_single_body.effective_max_lines == 1

    def test_shape_builder_add_paragraph_from_spec(self) -> None:
        """ShapeBuilder.add_paragraph_from_spec must format paragraph accurately from spec."""
        prs = Presentation()
        prs.slide_width = SlideMaster.SLIDE_WIDTH
        prs.slide_height = SlideMaster.SLIDE_HEIGHT
        slide = prs.slides.add_slide(prs.slide_layouts[6])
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

        p1 = ShapeBuilder.add_paragraph_from_spec(tf, spec, is_first=True)
        assert len(tf.paragraphs) == 1
        assert p1.text == "Test Title"
        assert p1.font.bold is True
        assert p1.font.size == FontEngine.pt(18.0)
        assert p1.line_spacing == FontEngine.pt(18.0 * SlideMaster.LINE_HEIGHT_MULTIPLIER)
        assert p1.font.color.rgb == SlideMaster.COLORS["primary"]
        assert p1.alignment == PP_ALIGN.CENTER
        assert p1.space_after == FontEngine.pt(6.0)

        # Second paragraph with is_first=False
        spec2 = ParagraphSpec(text="Second Line", font_pt=10.0, color_key="text_dark")
        p2 = ShapeBuilder.add_paragraph_from_spec(tf, spec2, is_first=False)
        assert len(tf.paragraphs) == 2
        assert p2.text == "Second Line"

        # Delegated add_styled_paragraph consistency
        p3 = ShapeBuilder.add_styled_paragraph(
            tf,
            "Third Line",
            font_pt=12.0,
            color_key="secondary",
            bold=False,
            is_first=False,
        )
        assert len(tf.paragraphs) == 3
        assert p3.text == "Third Line"
        assert p3.font.color.rgb == SlideMaster.COLORS["secondary"]

        # None text handled gracefully
        spec_none = ParagraphSpec(text=None)
        p4 = ShapeBuilder.add_paragraph_from_spec(tf, spec_none, is_first=False)
        assert len(tf.paragraphs) == 4
        assert p4.text == ""

    def test_shape_builder_add_styled_table(self) -> None:
        """ShapeBuilder.add_styled_table must properly build tables, scale fonts, and notify hooks."""
        prs = Presentation()
        prs.slide_width = SlideMaster.SLIDE_WIDTH
        prs.slide_height = SlideMaster.SLIDE_HEIGHT
        slide = prs.slides.add_slide(prs.slide_layouts[6])

        captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []

        def _mock_notify(box: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
            captured.append((box, list(specs)))

        headers = ["項目", "値"]
        rows = [["A", "100"], ["B", "200"]]
        box = SlideMaster.CONTENT_BOX

        with observe_layout(_mock_notify):
            shape = ShapeBuilder.add_styled_table(
                slide,
                box,
                headers=headers,
                rows=rows,
                highlight_row_index=1,
            )

        assert shape is not None
        table = shape.table
        assert len(table.columns) == 2
        assert len(table.rows) == 3

        # Notification assertions: 2 headers + 4 data cells = 6 notifications
        assert len(captured) == 6

        # Header notifications
        header_boxes = [b for b, s in captured[:2]]
        header_specs = [s[0] for b, s in captured[:2]]
        assert all(s.is_heading is True for s in header_specs)
        assert all(s.max_lines == 1 for s in header_specs)
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_HEADER for s in header_specs)

        # Data cell notifications
        data_specs = [s[0] for b, s in captured[2:]]
        assert all(s.is_heading is False for s in data_specs)
        assert all(s.max_lines is None for s in data_specs)
        # 2 rows x 2 cols on standard CONTENT_BOX -> standard cell font
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_CELL for s in data_specs)

        # Highlighted row (index 1 -> data row 1)
        assert data_specs[0].bold is False  # row 0 not highlighted
        assert data_specs[2].bold is True  # row 1 highlighted
        assert data_specs[2].color_key == "primary"

        # Check effective margins in cell bounding boxes
        pad_x = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_X_PT)
        pad_y = FontEngine.pt(SlideMaster.TABLE_CELL_MARGIN_Y_PT)
        col_w = Length(int(box.width / 2))
        row_h = Length(int(box.height / 3))
        assert header_boxes[0].width == Length(int(col_w - pad_x * 2))
        assert header_boxes[0].height == Length(int(row_h - pad_y * 2))

        # Test compact font selection under 3 conditions:
        # Condition 1: split box (width < CONTENT_BOX.width)
        captured_compact: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
        with observe_layout(lambda b, s: captured_compact.append((b, list(s)))):
            ShapeBuilder.add_styled_table(
                slide,
                SlideMaster.CONTENT_BOX_LEFT_HALF,
                headers=["H1", "H2"],
                rows=[["1", "2"]],
            )
        data_compact_specs = [s[0] for b, s in captured_compact[2:]]
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for s in data_compact_specs)

        # Condition 2: rows > 8
        captured_rows: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
        with observe_layout(lambda b, s: captured_rows.append((b, list(s)))):
            ShapeBuilder.add_styled_table(
                slide,
                SlideMaster.CONTENT_BOX,
                headers=["H1", "H2"],
                rows=[["1", "2"] for _ in range(9)],
            )
        data_rows_specs = [s[0] for b, s in captured_rows[2:]]
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for s in data_rows_specs)

        # Condition 3: headers > 4
        captured_headers: list[tuple[BoundingBox, list[ParagraphSpec]]] = []
        with observe_layout(lambda b, s: captured_headers.append((b, list(s)))):
            ShapeBuilder.add_styled_table(
                slide,
                SlideMaster.CONTENT_BOX,
                headers=[f"H{i}" for i in range(5)],
                rows=[["1"] * 5],
            )
        data_header_specs = [s[0] for b, s in captured_headers[5:]]
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for s in data_header_specs)

        # Empty headers raises ValueError
        with pytest.raises(ValueError, match="Table headers cannot be empty."):
            ShapeBuilder.add_styled_table(slide, box, headers=[], rows=[])

    def test_shape_builder_add_styled_chart(self) -> None:
        """ShapeBuilder.add_styled_chart must properly create charts and notify axis/legend specs."""
        prs = Presentation()
        prs.slide_width = SlideMaster.SLIDE_WIDTH
        prs.slide_height = SlideMaster.SLIDE_HEIGHT
        slide = prs.slides.add_slide(prs.slide_layouts[6])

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

        with observe_layout(_mock_notify):
            ShapeBuilder.add_styled_chart(
                slide=slide,
                chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
                box=box,
                chart_data=chart_data,
                font_family=SlideMaster.FONT_FAMILY_PRIMARY,
                series_colors=[SlideMaster.COLORS["primary"], SlideMaster.COLORS["secondary"]],
            )

        # Notification assertions: 4 categories + 2 series = 6 notifications
        assert len(captured) == 6

        # Category notifications (first 4)
        cat_boxes = [b for b, s in captured[:4]]
        cat_specs = [s[0] for b, s in captured[:4]]
        assert [s.text for s in cat_specs] == categories
        assert all(s.is_heading is True for s in cat_specs)
        assert all(s.max_lines == 1 for s in cat_specs)
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for s in cat_specs)

        expected_cat_w = Length(int((box.width * 0.85) / 4))
        assert all(b.width == expected_cat_w for b in cat_boxes)

        # Series notifications (last 2)
        series_boxes = [b for b, s in captured[4:]]
        series_specs = [s[0] for b, s in captured[4:]]
        assert [s.text for s in series_specs] == ["売上高", "営業利益"]
        assert all(s.is_heading is True for s in series_specs)
        assert all(s.max_lines == 1 for s in series_specs)
        assert all(s.font_pt == SlideMaster.FONT_PT_CAPTION for s in series_specs)

        expected_series_w = Length(int((box.width * 0.80) / 2))
        assert all(b.width == expected_series_w for b in series_boxes)

    def test_plan_table_pure_logic(self) -> None:
        """plan_table pure planning logic without PPTX dependencies."""
        box = SlideMaster.CONTENT_BOX

        # Empty headers check
        with pytest.raises(ValueError, match="Table headers cannot be empty."):
            plan_table(box, headers=[], rows=[])

        # Standard non-compact table (2 cols x 2 rows)
        standard_plan = plan_table(
            box,
            headers=["H1", "H2"],
            rows=[["A1", "A2"], ["B1", "B2"]],
            highlight_row_index=1,
        )
        assert isinstance(standard_plan, TablePlan)
        assert all(isinstance(c, TableCellPlan) for c in standard_plan.cells)
        assert len(standard_plan.cells) == 6
        assert standard_plan.col_width == Length(int(box.width / 2))
        assert standard_plan.row_height == Length(int(box.height / 3))

        # Check headers (row 0)
        h_cells = [c for c in standard_plan.cells if c.row == 0]
        assert len(h_cells) == 2
        assert all(c.bg_color == SlideMaster.COLORS["primary"] for c in h_cells)
        assert all(c.spec.color_key == "text_light" for c in h_cells)
        assert all(c.spec.bold is True for c in h_cells)
        assert all(c.spec.is_heading is True for c in h_cells)
        assert all(c.spec.max_lines == 1 for c in h_cells)
        assert all(c.spec.font_pt == SlideMaster.FONT_PT_TABLE_HEADER for c in h_cells)

        # Check standard data cell font (not compact)
        d_cells = [c for c in standard_plan.cells if c.row > 0]
        assert all(c.spec.font_pt == SlideMaster.FONT_PT_TABLE_CELL for c in d_cells)
        assert all(c.spec.is_heading is False for c in d_cells)
        assert all(c.spec.max_lines is None for c in d_cells)

        # Alternating background colors & highlight
        row1_cells = [c for c in standard_plan.cells if c.row == 1]
        assert all(c.bg_color == SlideMaster.COLORS["bg_white"] for c in row1_cells)
        assert all(c.spec.bold is False for c in row1_cells)
        assert all(c.spec.color_key == "text_dark" for c in row1_cells)

        row2_cells = [c for c in standard_plan.cells if c.row == 2]
        assert all(c.bg_color == SlideMaster.COLORS["fallback_bg"] for c in row2_cells)
        assert all(c.spec.bold is True for c in row2_cells)
        assert all(c.spec.color_key == "primary" for c in row2_cells)

        # Non-highlighted odd row has bg_light
        plan_no_hl = plan_table(box, headers=["H1"], rows=[["R0"], ["R1"]])
        row2_no_hl = [c for c in plan_no_hl.cells if c.row == 2]
        assert all(c.bg_color == SlideMaster.COLORS["bg_light"] for c in row2_no_hl)

        # Short row padding with empty string
        plan_short = plan_table(box, headers=["H1", "H2", "H3"], rows=[["X"]])
        short_row_cells = [c for c in plan_short.cells if c.row == 1]
        assert [c.spec.text for c in short_row_cells] == ["X", "", ""]

        # Compact condition: rows > 8
        plan_many_rows = plan_table(box, headers=["H1", "H2"], rows=[["1", "2"] for _ in range(9)])
        data_cells_rows = [c for c in plan_many_rows.cells if c.row > 0]
        assert all(c.spec.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for c in data_cells_rows)

        # Compact condition: headers > 4
        plan_many_cols = plan_table(box, headers=[f"H{i}" for i in range(5)], rows=[["1"] * 5])
        data_cells_cols = [c for c in plan_many_cols.cells if c.row > 0]
        assert all(c.spec.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for c in data_cells_cols)

        # Compact condition: split pane width
        plan_split = plan_table(SlideMaster.CONTENT_BOX_LEFT_HALF, headers=["H1", "H2"], rows=[["1", "2"]])
        data_cells_split = [c for c in plan_split.cells if c.row > 0]
        assert all(c.spec.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for c in data_cells_split)

    def test_plan_chart_labels_pure_logic(self) -> None:
        """plan_chart_labels pure planning logic without PPTX dependencies."""
        box = SlideMaster.CONTENT_BOX
        chart_data = ShapeBuilder.build_chart_data(
            categories=["Q1", "Q2", "Q3", "Q4"],
            series_items=[("売上高", [10.0, 20.0, 30.0, 40.0]), ("営業利益", [1.0, 2.0, 3.0, 4.0])],
        )

        labels = plan_chart_labels(box, chart_data)
        assert len(labels) == 6  # 4 categories + 2 series

        # Category labels (first 4)
        cat_labels = labels[:4]
        assert [s.text for b, s in cat_labels] == ["Q1", "Q2", "Q3", "Q4"]
        assert all(s.font_pt == SlideMaster.FONT_PT_TABLE_COMPACT for b, s in cat_labels)
        assert all(s.bold is True for b, s in cat_labels)
        assert all(s.max_lines == 1 for b, s in cat_labels)
        assert all(s.is_heading is True for b, s in cat_labels)
        expected_cat_w = Length(int((box.width * SlideMaster.CHART_CATEGORY_LABEL_WIDTH_RATIO) / 4))
        assert all(b.width == expected_cat_w for b, s in cat_labels)
        assert all(b.left == box.left for b, s in cat_labels)
        assert all(b.top == box.top for b, s in cat_labels)

        # Series labels (last 2)
        series_labels = labels[4:]
        assert [s.text for b, s in series_labels] == ["売上高", "営業利益"]
        assert all(s.font_pt == SlideMaster.FONT_PT_CAPTION for b, s in series_labels)
        assert all(s.bold is True for b, s in series_labels)
        assert all(s.max_lines == 1 for b, s in series_labels)
        assert all(s.is_heading is True for b, s in series_labels)
        expected_series_w = Length(int((box.width * SlideMaster.CHART_SERIES_LABEL_WIDTH_RATIO) / 2))
        assert all(b.width == expected_series_w for b, s in series_labels)

        # Empty chart data returns empty tuple
        empty_data = ShapeBuilder.build_chart_data(categories=[], series_items=[])
        assert plan_chart_labels(box, empty_data) == ()

    def test_layout_observer_and_observe_layout(self) -> None:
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

        # 1. Outer observer receives notification
        with observe_layout(outer_observer):
            ShapeBuilder.notify_paragraph_stack(box, [spec])
            assert len(outer_captured) == 1
            assert outer_captured[0][1][0].text == "Test"

            # 2. Nested observers both receive notification
            with observe_layout(inner_observer):
                ShapeBuilder.notify_paragraph_stack(box, [spec])
                assert len(outer_captured) == 2
                assert len(inner_captured) == 1

            # 3. Inner observer is removed after nested block exit
            ShapeBuilder.notify_paragraph_stack(box, [spec])
            assert len(outer_captured) == 3
            assert len(inner_captured) == 1

        # 4. Outer observer is removed after outer block exit
        ShapeBuilder.notify_paragraph_stack(box, [spec])
        assert len(outer_captured) == 3

        # 5. Cleanup occurs even if an exception is raised
        with pytest.raises(RuntimeError):
            with observe_layout(outer_observer):
                assert len(outer_captured) == 3
                raise RuntimeError("Boom")

        # After exception, observer is still detached
        ShapeBuilder.notify_paragraph_stack(box, [spec])
        assert len(outer_captured) == 3

    def test_shape_builder_add_styled_textbox_metadata_passthrough(self) -> None:
        """add_styled_textbox must properly pass max_lines and is_heading to ParagraphSpec."""
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        box = SlideMaster.CONTENT_BOX

        captured: list[tuple[BoundingBox, list[ParagraphSpec]]] = []

        def _mock_notify(b: BoundingBox, s: Sequence[ParagraphSpec]) -> None:
            captured.append((b, list(s)))

        with observe_layout(_mock_notify):
            ShapeBuilder.add_styled_textbox(
                slide,
                box,
                "Custom Textbox",
                max_lines=3,
                is_heading=True,
            )

        assert len(captured) == 1
        spec = captured[0][1][0]
        assert spec.text == "Custom Textbox"
        assert spec.max_lines == 3
        assert spec.is_heading is True
        assert spec.effective_max_lines == 3
        assert spec.effective_is_heading is True

    def test_core80_waterfall_edge_cases(self) -> None:
        """CORE-80 must render cleanly with zero-range and all-negative steps."""
        waterfall_spec = TEMPLATE_REGISTRY["CORE-80"]
        dispatch = build_dynamic_dispatch_table()
        render_fn = dispatch["CORE-80"]

        # Case 1: All values zero
        prs1 = Presentation()
        prs1.slide_width = SlideMaster.SLIDE_WIDTH
        prs1.slide_height = SlideMaster.SLIDE_HEIGHT
        slide1 = prs1.slides.add_slide(prs1.slide_layouts[6])
        payload_zero = waterfall_spec.payload_type.model_validate(
            {
                "steps": [
                    {"label": "S1", "value": 0.0, "is_total": True},
                    {"label": "S2", "value": 0.0, "is_total": False},
                    {"label": "S3", "value": 0.0, "is_total": True},
                ]
            }
        )
        render_fn(slide1, payload_zero, SlideMaster.CONTENT_BOX)
        assert len(slide1.shapes) > 0

        # Case 2: All negative steps
        prs2 = Presentation()
        prs2.slide_width = SlideMaster.SLIDE_WIDTH
        prs2.slide_height = SlideMaster.SLIDE_HEIGHT
        slide2 = prs2.slides.add_slide(prs2.slide_layouts[6])
        payload_neg = waterfall_spec.payload_type.model_validate(
            {
                "steps": [
                    {"label": "初期予算", "value": -100.0, "is_total": True},
                    {"label": "追加コストA", "value": -50.0, "is_total": False},
                    {"label": "微小変動", "value": -0.01, "is_total": False},
                    {"label": "最終実績", "value": -150.01, "is_total": True},
                ]
            }
        )
        render_fn(slide2, payload_neg, SlideMaster.CONTENT_BOX)
        assert len(slide2.shapes) > 0

    def test_cli_execution_and_telemetry(
        self,
        monkeypatch: pytest.MonkeyPatch,
        capsys: pytest.CaptureFixture[str],
        tmp_path: Path,
    ) -> None:
        """CLI main() must generate presentation, emit JSON telemetry to stderr, and exit with 0."""
        sample_path = Path(__file__).resolve().parent.parent / "examples" / "sample_deck.json"
        out_file = tmp_path / "cli_output.pptx"

        test_argv = ["slide-engine", "-i", str(sample_path), "-o", str(out_file)]
        monkeypatch.setattr(sys, "argv", test_argv)

        with pytest.raises(SystemExit) as exc_info:
            main()

        assert exc_info.value.code == 0
        assert out_file.exists()
        assert out_file.stat().st_size > 0

        # Verify stderr structured telemetry
        captured = capsys.readouterr()
        stderr_lines = [line for line in captured.err.strip().splitlines() if line]
        assert len(stderr_lines) >= 1
        telemetry = json.loads(stderr_lines[-1])
        assert telemetry["event"] == "deck_generation_summary"
        assert telemetry["total_slides"] == 12
        assert telemetry["rendered_slides"] == 12
        assert telemetry["duration_ms"] > 0


# ======================================================================
# 4. Devtools and Rule Synchronization Verification
# ======================================================================


class TestDevtoolsAndRuleSync:
    """Verifies devtools offline calculation, deterministic Markdown generation, and visual deck integrity."""

    def test_collect_all_rules_covers_all_templates(self) -> None:
        """collect_all_rules must cover all registered templates and produce valid positive character limits."""
        limits = collect_all_rules(TEMPLATE_REGISTRY)
        covered_tids = {lim.template_id for lim in limits}
        assert covered_tids == set(TEMPLATE_REGISTRY.keys())

        for lim in limits:
            assert lim.max_chars > 0, f"Field '{lim.field_path}' in '{lim.template_id}' has non-positive max_chars"
            assert lim.rec_chars > 0, f"Field '{lim.field_path}' in '{lim.template_id}' has non-positive rec_chars"
            assert lim.max_chars >= lim.rec_chars, (
                f"Field '{lim.field_path}' max_chars ({lim.max_chars}) < rec_chars ({lim.rec_chars})"
            )
            assert lim.font_pt > 0, f"Field '{lim.field_path}' in '{lim.template_id}' has invalid font_pt"
            assert lim.layout_mode in ("single", "split")

    def test_generate_rules_markdown_deterministic(self) -> None:
        """generate_rules_markdown must be deterministic and exactly match artifacts/AI_SLIDE_RULES.md."""
        limits = collect_all_rules(TEMPLATE_REGISTRY)
        md1 = generate_rules_markdown(TEMPLATE_REGISTRY, limits)
        md2 = generate_rules_markdown(TEMPLATE_REGISTRY, limits)
        assert md1 == md2

        # Header check
        assert f"## 2. テンプレート一覧カタログ（厳選{len(TEMPLATE_REGISTRY)}種）" in md1
        assert "## 3. フィールド別推奨文字数・物理上限一覧（逆算マスターテーブル）" in md1

        # All templates must be listed in Markdown
        for tid in TEMPLATE_REGISTRY:
            assert f"`{tid}`" in md1

        # Verify exact file synchronization with artifacts/AI_SLIDE_RULES.md
        rules_path = Path(__file__).resolve().parent.parent / "artifacts" / "AI_SLIDE_RULES.md"
        assert rules_path.exists(), (
            f"artifacts/AI_SLIDE_RULES.md does not exist at {rules_path}. "
            "Run 'python -m slide_engine.devtools' to generate."
        )
        disk_content = rules_path.read_text(encoding="utf-8")
        assert disk_content == md1, (
            "artifacts/AI_SLIDE_RULES.md is out of sync with devtools.py output. "
            "Run 'python -m slide_engine.devtools' to synchronize."
        )

    def test_build_visual_audit_deck_validation(self) -> None:
        """build_visual_audit_deck must produce a valid PresentationDeck covering all template verification layouts."""
        limits = collect_all_rules(TEMPLATE_REGISTRY)
        deck = build_visual_audit_deck(limits)
        assert isinstance(deck, PresentationDeck)
        assert len(deck.slides) == 15

        # All slides must be structurally valid
        for slide in deck.slides:
            assert slide.template_id in TEMPLATE_REGISTRY
            if slide.right_template_id:
                assert slide.right_template_id in TEMPLATE_REGISTRY

    def test_devtools_zero_template_id_hardcoding(self) -> None:
        """devtools.py must not contain any specific 'CORE-' template ID literals or field-name guessing hacks."""
        devtools_path = Path(__file__).resolve().parent.parent / "src" / "slide_engine" / "devtools.py"
        source_code = devtools_path.read_text(encoding="utf-8")
        assert "CORE-" not in source_code, (
            "Found 'CORE-' literal in devtools.py. devtools.py must remain a purely generic "
            "introspection engine with zero hardcoded template IDs."
        )

        # Field-name substring guessing keywords must be completely eradicated
        guessing_keywords = ['"trend"', '"badge"', '"unit"', '"date_str"', '"number"']
        for kw in guessing_keywords:
            assert kw not in source_code, (
                f"Found field-name guessing keyword {kw} in devtools.py. devtools.py must not rely on "
                "hardcoded field name matching; all quotas and behavior must be driven by Pydantic Field metadata."
            )

    def test_devtools_template_removal_resilience(self) -> None:
        """collect_all_rules and build_visual_audit_deck must run cleanly with arbitrary registry subsets."""
        # Subset 1: An arbitrary small subset of templates (e.g. 3 templates with odd count of split templates)
        subset_keys = ["CORE-10", "CORE-20", "CORE-40"]
        subset_registry = {k: TEMPLATE_REGISTRY[k] for k in subset_keys if k in TEMPLATE_REGISTRY}
        assert len(subset_registry) == len(subset_keys)

        limits_subset = collect_all_rules(subset_registry)
        assert len(limits_subset) > 0
        assert {lim.template_id for lim in limits_subset} == set(subset_keys)

        deck_subset = build_visual_audit_deck(limits_subset, registry=subset_registry)
        assert isinstance(deck_subset, PresentationDeck)
        assert len(deck_subset.slides) > 0

        for slide in deck_subset.slides:
            assert slide.template_id in subset_registry
            if slide.right_template_id:
                assert slide.right_template_id in subset_registry

        # Full rendering verification: verify that Presentation is generated cleanly
        prs, _ = generate_presentation(deck_subset)
        assert len(prs.slides) == len(deck_subset.slides)

        # Subset 2: Subset with no split-capable templates (e.g. cover/agenda only)
        non_split_keys = [k for k, v in TEMPLATE_REGISTRY.items() if not v.supports_split]
        if non_split_keys:
            non_split_registry = {k: TEMPLATE_REGISTRY[k] for k in non_split_keys}
            limits_non_split = collect_all_rules(non_split_registry)
            deck_non_split = build_visual_audit_deck(limits_non_split, registry=non_split_registry)
            assert isinstance(deck_non_split, PresentationDeck)
            for slide in deck_non_split.slides:
                assert slide.template_id in non_split_registry
                assert slide.right_template_id is None
            prs_non_split, _ = generate_presentation(deck_non_split)
            assert len(prs_non_split.slides) == len(deck_non_split.slides)


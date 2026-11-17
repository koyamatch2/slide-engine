"""Essential invariant and boundary contract test suite for Slide Engine.

Verifies non-tautological, mutation-resistant system invariants and foundation contracts:
1. Architecture & Registry Bijection: 4-layer import DAG, zero hardcoded CORE-XX IDs,
   zero private/plugin coupling in tests, and bijective plugin discovery.
2. Foundation Fail-Fast Boundary Contracts: Declarative boundary validation on primitives,
   tokens, SafeText, TemplateSpec, SlideDefinition, PresentationDeck, controller, and devtools.
3. Plugin Dual Validation Invariants: Per-field SafeText/StrictModel rejection and 1000-char
   passthrough across TEMPLATE_REGISTRY.
4. Physical Geometry & Metamorphic Typography Invariants: 1 EMU containment, 2D non-overlap (with
   headers and offset split panes), token-only typography, and 1-char vs 300-char font invariance.
5. Reverse Calculation Monotonicity & Zero-Drift Invariants: Usability floor, split width
   monotonicity, and zero-drift across derived artifacts and audit decks.
6. CLI Binary Pipe & Fail-Closed Exit Codes: STDIN->STDOUT binary stream purity, OpenXML
   reloadability, STDERR JSON telemetry, and deterministic exit codes (0, 1, 2, 3).
"""

from __future__ import annotations

import ast
import io
import json
import re
import sys
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import TYPE_CHECKING, Any, Final, cast

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Length, Pt
from pydantic import BaseModel, Field, TypeAdapter, ValidationError, create_model

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
    natural_sort_key,
    observe_layout,
)
from slide_engine.models import (
    MAX_SLIDES_PER_DECK,
    MAX_TEXT_LEN,
    BasePayload,
    PresentationDeck,
    SafeText,
    SlideDefinition,
    StrictModel,
    TemplateSpec,
    get_template_registry,
)

if TYPE_CHECKING:
    from pptx.slide import Slide

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TESTS_DIR: Final[Path] = REPO_ROOT / "tests"
SAMPLE_DECK_PATH: Final[Path] = REPO_ROOT / "examples" / "sample_deck.json"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()

EMU_TOL: Final[int] = 1
LINE_SPACING_TOL: Final[int] = 10
LONG_TEXT_LEN: Final[int] = 300
MIN_DENSE_SLIDES: Final[int] = 2
MIN_USABILITY_REC_CHARS: Final[int] = 5
CLI_EXIT_VALIDATION_ERROR: Final[int] = 1
CLI_EXIT_ENGINE_ERROR: Final[int] = 2
CLI_EXIT_IO_ERROR: Final[int] = 3

ALLOWED_FONT_SIZES: Final[frozenset[Length]] = frozenset(
    Length(Pt(pt)) for pt in SlideMaster.ALLOWED_FONT_PTS
)
ALLOWED_DAG_IMPORTS: Final[Mapping[str, frozenset[str]]] = {
    "core_base": frozenset(),
    "models": frozenset({"core_base"}),
    "controller": frozenset({"core_base", "models"}),
    "devtools": frozenset({"core_base", "models", "controller"}),
    "__main__": frozenset({"core_base", "models", "controller"}),
    "__init__": frozenset({"core_base", "models", "controller"}),
}
PLUGIN_ALLOWED_IMPORTS: Final[frozenset[str]] = frozenset({"core_base", "models"})
FORBIDDEN_MODEL_CONSTS: Final[frozenset[str]] = frozenset({"MAX_TEXT_LEN", "MAX_SLIDES_PER_DECK"})
FORBIDDEN_TID_RE: Final[re.Pattern[str]] = re.compile(r"^CORE-(?!COMMON$)[A-Z0-9]+$")


# ======================================================================
# Shared Invariant Helpers
# ======================================================================


def _extract_internal_imports(tree: ast.AST) -> list[tuple[str, list[str]]]:
    imports: list[tuple[str, list[str]]] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name == "slide_engine" or alias.name.startswith("slide_engine."):
                    imports.append((alias.name.removeprefix("slide_engine."), [alias.name]))
                elif alias.name.startswith("importlib"):
                    imports.append(("importlib", [alias.name]))
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            names = [alias.name for alias in node.names]
            if mod.startswith("slide_engine."):
                imports.append((mod.removeprefix("slide_engine."), names))
            elif mod.startswith("importlib"):
                imports.append(("importlib", names))
            elif node.level > 0 and mod:
                imports.append((mod, names))
            elif mod == "slide_engine" or node.level > 0:
                imports.extend((name, [name]) for name in names)
    return imports


def _thaw(value: Any) -> Any:
    if isinstance(value, Mapping):
        return {k: _thaw(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [_thaw(v) for v in value]
    return value


def _mutate_path(
    base: Mapping[str, Any], keys: tuple[str | int, ...], key_or_idx: str | int, value: Any = ...
) -> dict[str, Any]:
    mut: dict[str, Any] = _thaw(base)
    node: Any = mut
    for k in keys:
        node = node[k]
    if value is ...:
        del node[key_or_idx]
    else:
        node[key_or_idx] = value
    return mut


def _clear_optionals(data: Mapping[str, Any], model_obj: BaseModel) -> dict[str, Any]:
    out: dict[str, Any] = _thaw(data)
    for k, finfo in type(model_obj).model_fields.items():
        if k not in out:
            continue
        sub_val = getattr(model_obj, k)
        if not finfo.is_required() and finfo.default is None:
            out[k] = None
        elif isinstance(sub_val, BaseModel) and isinstance(out[k], Mapping):
            out[k] = _clear_optionals(out[k], sub_val)
        elif isinstance(sub_val, list) and isinstance(out[k], list):
            out[k] = [
                _clear_optionals(item_d, item_m)
                if isinstance(item_m, BaseModel) and isinstance(item_d, Mapping)
                else item_d
                for item_d, item_m in zip(out[k], sub_val, strict=True)
            ]
    return out


def _contains(outer: Any, inner: Any) -> bool:
    return bool(
        inner.left >= outer.left - EMU_TOL
        and inner.top >= outer.top - EMU_TOL
        and inner.left + inner.width <= outer.left + outer.width + EMU_TOL
        and inner.top + inner.height <= outer.top + outer.height + EMU_TOL
    )


def _overlaps(a: Any, b: Any) -> bool:
    sep_h = (a.left + a.width <= b.left + EMU_TOL) or (b.left + b.width <= a.left + EMU_TOL)
    sep_v = (a.top + a.height <= b.top + EMU_TOL) or (b.top + b.height <= a.top + EMU_TOL)
    return not (sep_h or sep_v)


def _assert_shapes_geometry(
    shapes: Sequence[Any], container: BoundingBox, tid: str, ctx: str
) -> None:
    text_shapes, data_shapes, bg_shapes = [], [], []
    for idx, shape in enumerate(shapes):
        assert _contains(container, shape), f"Overhang in {tid} ({ctx}):{idx}"
        if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
            text_shapes.append(shape)
        elif getattr(shape, "has_table", False) or getattr(shape, "has_chart", False):
            data_shapes.append(shape)
        else:
            bg_shapes.append(shape)

    for group, label in ((text_shapes, "Textboxes"), (bg_shapes, "Background shapes")):
        for idx, s1 in enumerate(group):
            for s2 in group[idx + 1 :]:
                assert not _overlaps(s1, s2), f"{label} overlap in {tid} ({ctx})"
    for d in data_shapes:
        assert all(not _overlaps(d, other) for other in shapes if other is not d), (
            f"Data overlap in {tid}"
        )
    for t in text_shapes:
        for bg in bg_shapes:
            if _overlaps(t, bg):
                assert _contains(bg, t), f"Textbox collides with card border in {tid} ({ctx})"

    bare_bg = [b for b in bg_shapes if not any(_overlaps(t, b) for t in text_shapes)]
    for c in bare_bg:
        lefts = [b for b in bare_bg if b is not c and abs((b.left + b.width) - c.left) <= EMU_TOL]
        rights = [b for b in bare_bg if b is not c and abs((c.left + c.width) - b.left) <= EMU_TOL]
        if lefts and rights:
            for neighbor in (*lefts, *rights):
                v_gap = max(
                    0, c.top - (neighbor.top + neighbor.height), neighbor.top - (c.top + c.height)
                )
                assert v_gap <= EMU_TOL, f"Bridge gap {v_gap} EMU in {tid} ({ctx})"


# ======================================================================
# 1. Architecture, DAG & Registry Bijection
# ======================================================================


def test_architecture_dag_and_universal_purity() -> None:
    """Verify 4-layer DAG, zero CORE-XX leakage, zero private/plugin test coupling, and bijection."""
    dispatch_table = controller.build_dynamic_dispatch_table()
    expected_tids = {
        f"CORE-{p.stem.removeprefix('render_core_').upper()}"
        for p in PKG_DIR.glob("render_core_*.py")
    }
    assert set(TEMPLATE_REGISTRY.keys()) == set(dispatch_table.keys()) == expected_tids

    for py_file in (*sorted(PKG_DIR.glob("*.py")), *sorted(TESTS_DIR.rglob("*.py"))):
        is_test = py_file.parent == TESTS_DIR or TESTS_DIR in py_file.parents
        is_plugin = not is_test and py_file.stem.startswith("render_core_")
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
        for target_mod, imported_names in _extract_internal_imports(tree):
            if is_test:
                assert not target_mod.startswith("render_core_"), f"Plugin import in {py_file.name}"
                priv = [n for n in imported_names if n.startswith("_") and not n.endswith("__")]
                assert not priv, f"Private import in {py_file.name}: {priv}"
                continue
            if target_mod == "importlib" and not is_plugin:
                continue
            allowed = (
                PLUGIN_ALLOWED_IMPORTS
                if is_plugin
                else ALLOWED_DAG_IMPORTS.get(py_file.stem, frozenset())
            )
            assert target_mod in allowed, f"DAG violation in {py_file.name}: {target_mod}"
            if is_plugin and target_mod == "models":
                assert not FORBIDDEN_MODEL_CONSTS.intersection(imported_names)
        if not is_plugin:
            hardcoded = [
                n.value
                for n in ast.walk(tree)
                if isinstance(n, ast.Constant)
                and isinstance(n.value, str)
                and FORBIDDEN_TID_RE.match(n.value) is not None
            ]
            assert not hardcoded, f"Hardcoded CORE-XX in {py_file.name}: {hardcoded}"


# ======================================================================
# 2. Foundation Fail-Fast Boundary Contracts
# ======================================================================

_CBOX: Final[BoundingBox] = SlideMaster.CONTENT_BOX

_CORE_BASE_PROBES: Final[tuple[tuple[str, Callable[[Slide], object]], ...]] = (
    ("bbox_negative_left", lambda _s: BoundingBox(Length(-1), Length(0), Inches(1), Inches(1))),
    ("bbox_zero_width", lambda _s: BoundingBox(Length(0), Length(0), Length(0), Inches(1))),
    ("bbox_excessive_span", lambda _s: BoundingBox(Length(0), Length(0), Inches(60.0), Inches(1))),
    ("inset_ratio_above_one", lambda _s: _CBOX.inset(Inches(0), Inches(0), max_ratio_y=1.5)),
    ("inset_ratio_negative", lambda _s: _CBOX.inset(Inches(0), Inches(0), max_ratio_y=-0.1)),
    ("split_horiz_ratio_zero", lambda _s: _CBOX.split_horizontal(ratio=0.0)),
    ("split_horiz_ratio_one", lambda _s: _CBOX.split_horizontal(ratio=1.0)),
    ("split_horiz_ratio_bool", lambda _s: _CBOX.split_horizontal(ratio=cast(float, True))),
    ("split_horiz_ratio_nan", lambda _s: _CBOX.split_horizontal(ratio=float("nan"))),
    ("sub_grid_zero_rows", lambda _s: _CBOX.sub_grid(0, 1, Inches(0))),
    (
        "clamp_length_inverted_bounds",
        lambda _s: clamp_length(Inches(1), min_val=Inches(2), max_val=Inches(1)),
    ),
    ("paragraph_unapproved_font_pt", lambda _s: ParagraphSpec("x", font_pt=11.5)),
    (
        "paragraph_unapproved_font_family",
        lambda _s: ParagraphSpec("x", font_family="Comic Sans MS"),
    ),
    (
        "paragraph_unknown_color_key",
        lambda _s: ParagraphSpec("x", color_key=cast(ColorKey, "neon")),
    ),
    ("paragraph_zero_max_lines", lambda _s: ParagraphSpec("x", max_lines=0)),
    ("paragraph_negative_space_after", lambda _s: ParagraphSpec("x", space_after_pt=-1.0)),
    ("card_unknown_bg_color", lambda s: ShapeBuilder.add_card(s, _CBOX, cast(ColorKey, "bad"))),
    (
        "card_zero_border_width",
        lambda s: ShapeBuilder.add_card(
            s, _CBOX, "bg_light", border_color="border", border_width_pt=0.0
        ),
    ),
    ("paragraph_stack_empty", lambda s: ShapeBuilder.add_styled_paragraph_stack(s, _CBOX, ())),
    ("table_empty_grid", lambda s: ShapeBuilder.add_table(s, _CBOX, ())),
    (
        "chart_empty_categories",
        lambda s: ShapeBuilder.add_chart(
            s, XL_CHART_TYPE.COLUMN_CLUSTERED, _CBOX, (), [("S", [1.0])], ("primary",)
        ),
    ),
    (
        "chart_pie_multiple_series",
        lambda s: ShapeBuilder.add_chart(
            s,
            XL_CHART_TYPE.PIE,
            _CBOX,
            ["A"],
            [("S1", [1.0]), ("S2", [2.0])],
            ("primary", "secondary"),
        ),
    ),
    (
        "resolve_unknown_slide_layout",
        lambda _s: controller.resolve_slide_layout(
            controller.create_presentation(), "unknown_layout"
        ),
    ),
)


@pytest.mark.parametrize(
    "call", [fn for _, fn in _CORE_BASE_PROBES], ids=[cid for cid, _ in _CORE_BASE_PROBES]
)
def test_core_base_fail_fast_contracts(call: Callable[[Slide], object]) -> None:
    """Verify core_base primitives and layout lookup reject invalid inputs."""
    slide = controller.add_clean_slide(controller.create_presentation())
    with pytest.raises(ValueError):
        call(slide)


def test_observe_layout_and_safetext_contracts() -> None:
    """Verify observe_layout non-callable rejection and SafeText normalization/whitespace reject."""
    with pytest.raises(ValueError), observe_layout(cast(Any, "not_callable")):
        pass
    adapter: TypeAdapter[str] = TypeAdapter(SafeText)
    assert adapter.validate_python("  a\u2028b\u2029c\vd\fe\x85f\r\ng  ") == "a b c d e f g"
    with pytest.raises(ValidationError):
        adapter.validate_python("\u2028 \u2029 \x85")


_REP_SPEC: Final[TemplateSpec] = next(
    s for s in TEMPLATE_REGISTRY.values() if s.secondary_sample_payload is not None
)
_SPLIT_TIDS: Final[list[str]] = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
_BASE_SPLIT_SLIDE: Final[dict[str, Any]] = {
    "template_id": _SPLIT_TIDS[0],
    "payload": devtools.effective_secondary_payload(TEMPLATE_REGISTRY[_SPLIT_TIDS[0]]),
    "right_template_id": _SPLIT_TIDS[-1],
    "right_payload": devtools.effective_secondary_payload(TEMPLATE_REGISTRY[_SPLIT_TIDS[-1]]),
}


@pytest.mark.parametrize(
    "spec_override",
    [
        pytest.param({"payload_type": BasePayload, "sample_payload": {}}, id="empty_base_payload"),
        pytest.param(
            {"secondary_sample_payload": _REP_SPEC.sample_payload},
            id="identical_secondary_sample",
        ),
        pytest.param(
            {
                "supports_split": False,
                "secondary_sample_payload": _REP_SPEC.secondary_sample_payload,
            },
            id="non_split_without_mode_label",
        ),
        pytest.param({"summary_ja": "English Only"}, id="english_only_summary_ja"),
        pytest.param(
            {"invalid_sample_payloads": [_REP_SPEC.sample_payload]},
            id="valid_sample_in_invalid_list",
        ),
    ],
)
def test_template_spec_rejection_contracts(spec_override: dict[str, Any]) -> None:
    """Verify TemplateSpec rejects incomplete, redundant, or invalid plugin specifications."""
    base_kwargs: dict[str, Any] = {
        "payload_type": _REP_SPEC.payload_type,
        "description": "Probe",
        "summary_ja": "検証用テンプレート仕様",
        "sample_payload": _REP_SPEC.sample_payload,
    }
    with pytest.raises(ValidationError):
        TemplateSpec(**{**base_kwargs, **spec_override})


@pytest.mark.parametrize(
    "bad_slide",
    [
        pytest.param({"template_id": "UNKNOWN-99", "payload": {"title": "OK"}}, id="unknown_tid"),
        pytest.param(
            {k: v for k, v in _BASE_SPLIT_SLIDE.items() if k != "right_payload"},
            id="missing_right_payload",
        ),
        pytest.param(
            {k: v for k, v in _BASE_SPLIT_SLIDE.items() if k != "right_template_id"},
            id="missing_right_template_id",
        ),
    ],
)
def test_slide_definition_split_and_id_rejection(bad_slide: dict[str, Any]) -> None:
    """Verify SlideDefinition rejects unknown template IDs and unpaired split pane fields."""
    with pytest.raises(ValidationError):
        SlideDefinition.model_validate(bad_slide)


def test_slide_deck_and_registry_immutability_contracts() -> None:
    """Verify SlideDefinition missing-ID isolation, deck limit, and immutable registry/samples."""
    rep_tid, rep_spec = next(iter(TEMPLATE_REGISTRY.items()))
    with pytest.raises(ValidationError) as exc_missing_tid:
        SlideDefinition.model_validate({"payload": {"title": "only_payload"}})
    assert all(err["type"] != "extra_forbidden" for err in exc_missing_tid.value.errors())

    valid_slide = SlideDefinition.model_validate(
        {"template_id": rep_tid, "payload": rep_spec.sample_payload}
    )
    with pytest.raises(ValidationError):
        PresentationDeck(slides=[valid_slide] * (MAX_SLIDES_PER_DECK + 1))

    for target_map in (get_template_registry(), rep_spec.sample_payload):
        with pytest.raises(TypeError):
            cast(Any, target_map)["__probe__"] = "x"


@pytest.mark.parametrize(
    "bad_extra",
    [
        pytest.param({"unknown": 1}, id="unknown_key"),
        pytest.param({"quota": (True, False)}, id="bool_quota"),
        pytest.param({"quota": (4, 6)}, id="inverted_quota"),
        pytest.param({"quota": (0, 0)}, id="zero_quota"),
        pytest.param({"rule_group": "  "}, id="blank_rule_group"),
    ],
)
def test_devtools_bad_field_extras_rejected(bad_extra: dict[str, Any]) -> None:
    """Verify devtools rejects malformed json_schema_extra metadata."""
    bad_cls = create_model(
        "_BadExtra",
        __base__=BasePayload,
        t=(SafeText, Field(default="x", json_schema_extra=bad_extra)),
    )
    with pytest.raises(ValueError):
        devtools.extract_field_metadata(bad_cls)


@pytest.mark.parametrize(
    "bad_md",
    [
        pytest.param("no markers", id="missing_markers"),
        pytest.param(devtools.CATALOG_START_MARKER, id="unclosed_marker"),
    ],
)
def test_devtools_bad_catalog_markers_rejected(bad_md: str) -> None:
    """Verify sync_markdown_catalog rejects missing or unclosed catalog markers."""
    with pytest.raises(ValueError):
        devtools.sync_markdown_catalog(bad_md, TEMPLATE_REGISTRY)


def test_devtools_reverse_calc_fail_fast_contracts() -> None:
    """Verify devtools fails fast on uncaptured markers and physical stack height overflow."""
    rep_tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
    with pytest.raises(RuntimeError):
        devtools.run_template_reverse_calculation(
            rep_tid,
            spec,
            False,
            {rep_tid: lambda _s, _p, _b: None},
            controller.create_presentation(),
        )
    with pytest.raises(ValueError):
        devtools.calculate_stack_limits(
            BoundingBox(Length(0), Length(0), Inches(5.0), Inches(0.1)),
            [ParagraphSpec("A", max_lines=2)],
            rep_tid,
            "single",
            {},
            {},
        )


@pytest.mark.parametrize("inv_theme", ["../escaped", "a\\b", ""])
def test_invalid_theme_name_rejected(inv_theme: str) -> None:
    """Verify PresentationDeck rejects traversal, separator, and empty theme names."""
    rep_tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
    valid_slide = SlideDefinition.model_validate(
        {"template_id": rep_tid, "payload": spec.sample_payload}
    )
    with pytest.raises(ValidationError):
        PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [valid_slide]})


def test_controller_fail_fast_and_containment_contracts(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Verify controller dispatch check, empty deck guard, and asset containment."""
    rep_tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
    probe_cls = create_model(
        "_ProbePayload", __base__=BasePayload, title=(SafeText, Field(description="タイトル"))
    )
    probe_spec = TemplateSpec(
        payload_type=probe_cls,
        description="Dispatch Probe",
        summary_ja="ディスパッチ未実装検証用プローブ",
        sample_payload={"title": "OK"},
    )
    controller.build_dynamic_dispatch_table.cache_clear()
    try:
        with monkeypatch.context() as mp:
            mp.setattr(controller, "get_template_registry", lambda: {"PROBE-01": probe_spec})
            with pytest.raises(ValueError, match="callable"):
                controller.build_dynamic_dispatch_table()
    finally:
        controller.build_dynamic_dispatch_table.cache_clear()

    with pytest.raises(ValueError):
        controller.generate_presentation(PresentationDeck.model_construct(slides=[]))

    valid_slide = SlideDefinition.model_validate(
        {"template_id": rep_tid, "payload": spec.sample_payload}
    )
    assets_dir = tmp_path / "assets"
    assets_dir.mkdir()
    Presentation().save(str(tmp_path / "escaped.pptx"))
    bypassed = PresentationDeck.model_construct(theme_name="../escaped", slides=[valid_slide])
    monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", str(assets_dir))
    assert controller.generate_presentation(bypassed)[1]["master_loaded"] is False

    with pytest.raises(controller.MasterAssetError):
        monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", "x" * 5000)
        controller.generate_presentation(PresentationDeck(theme_name="any", slides=[valid_slide]))


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_dual_validation_invariants(tid: str) -> None:
    """Verify per-field SafeText/StrictModel rejection and 1000-char passthrough per plugin."""
    spec = TEMPLATE_REGISTRY[tid]
    model_cls = spec.payload_type
    metas = devtools.extract_field_metadata(model_cls)
    root_obj = model_cls.model_validate(spec.sample_payload)
    stack: list[tuple[tuple[str | int, ...], Any, Any, str]] = [
        ((), spec.sample_payload, root_obj, "")
    ]
    invalid_payloads: list[dict[str, Any]] = []
    while stack:
        keys, raw_val, model_val, meta_path = stack.pop()
        if isinstance(raw_val, Mapping):
            assert isinstance(model_val, StrictModel), (
                f"Model {type(model_val).__name__} must subclass StrictModel."
            )
            invalid_payloads.append(_mutate_path(spec.sample_payload, keys, "__extra__", "invalid"))
            fields = type(model_val).model_fields
            for fname, finfo in fields.items():
                if finfo.is_required() and fname in raw_val:
                    invalid_payloads.append(_mutate_path(spec.sample_payload, keys, fname))
                if raw_val.get(fname) is None:
                    invalid_payloads.extend(
                        _mutate_path(spec.sample_payload, keys, fname, v)
                        for v in ("A" * (MAX_TEXT_LEN + 1), " \n ")
                    )
            for k, v in raw_val.items():
                child_meta = f"{meta_path}.{k}" if meta_path else k
                stack.append(((*keys, k), v, getattr(model_val, k, None), child_meta))
        elif isinstance(raw_val, list):
            for idx, item in enumerate(raw_val):
                child_m = (
                    model_val[idx] if isinstance(model_val, list) and idx < len(model_val) else None
                )
                stack.append(((*keys, idx), item, child_m, meta_path))
        elif isinstance(raw_val, str):
            meta = metas.get(meta_path)
            if meta is None or not meta.is_literal:
                bad_strs = ["A" * (MAX_TEXT_LEN + 1), " \n "]
                if meta is not None and meta.ascii_only:
                    bad_strs.append("全")
                invalid_payloads.extend(
                    _mutate_path(spec.sample_payload, keys[:-1], keys[-1], s) for s in bad_strs
                )
        elif isinstance(raw_val, (int, float)) and not isinstance(raw_val, bool):
            bad_nums: tuple[Any, ...] = (
                (True, float("nan"), float("inf")) if isinstance(raw_val, float) else (True,)
            )
            invalid_payloads.extend(
                _mutate_path(spec.sample_payload, keys[:-1], keys[-1], n) for n in bad_nums
            )

    for bad_p in invalid_payloads:
        with pytest.raises(ValidationError):
            model_cls.model_validate(bad_p)

    if not spec.renders_header:
        for hdr in ("title", "subtitle", "lead_text"):
            with pytest.raises(ValidationError):
                SlideDefinition.model_validate(
                    {"template_id": tid, "payload": spec.sample_payload, hdr: "H"}
                )
    if not spec.supports_split:
        s_tid = next(k for k, v in TEMPLATE_REGISTRY.items() if v.supports_split)
        s_p = devtools.effective_secondary_payload(TEMPLATE_REGISTRY[s_tid])
        for (lid, lp), (rid, rp) in (
            ((tid, spec.sample_payload), (s_tid, s_p)),
            ((s_tid, s_p), (tid, spec.sample_payload)),
        ):
            with pytest.raises(ValidationError):
                SlideDefinition.model_validate(
                    {
                        "template_id": lid,
                        "payload": lp,
                        "right_template_id": rid,
                        "right_payload": rp,
                    }
                )

    max_payload = devtools.transform_payload_strings(
        spec.sample_payload,
        metas,
        lambda p, _: ("A" if metas[p].ascii_only else "あ") * MAX_TEXT_LEN,
    )
    model_cls.model_validate(max_payload)


# ======================================================================
# 4. Physical Geometry & Metamorphic Typography Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_geometry_and_typography_invariants(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap (with header & offset pane), and font invariance."""
    spec = TEMPLATE_REGISTRY[tid]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    prs = controller.create_presentation()
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    body_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)[1]
    metas = devtools.extract_field_metadata(spec.payload_type)

    if spec.renders_header:
        full_slide = controller.add_clean_slide(prs, spec.layout_type)
        body_box = controller.render_standard_header(full_slide, "標題", "SUBTITLE", "要約リード文")
        render_fn(full_slide, spec.payload_type.model_validate(spec.sample_payload), body_box)
        _assert_shapes_geometry(list(full_slide.shapes), canvas, tid, "full_slide")

    configs: list[tuple[str, BoundingBox, Mapping[str, Any]]] = [
        ("single", SlideMaster.CONTENT_BOX, spec.sample_payload)
    ]
    if devtools.resolve_secondary_variant(spec) != "none":
        sec_box = body_lead.split_horizontal()[1] if spec.supports_split else body_lead
        configs.append(("secondary", sec_box, devtools.effective_secondary_payload(spec)))

    fonts_by_mode: dict[str, set[Length]] = {}
    rendered_payloads: list[BasePayload] = []
    for mode_name, box, raw_base in configs:
        thawed_base: dict[str, Any] = _thaw(raw_base)
        standard_obj = spec.payload_type.model_validate(thawed_base)
        char_1 = devtools.transform_payload_strings(
            thawed_base, metas, lambda p, _: "A" if metas[p].ascii_only else "あ"
        )
        char_300 = devtools.transform_payload_strings(
            char_1, metas, lambda _p, ch: ch * LONG_TEXT_LEN
        )
        variants: list[tuple[str, BasePayload]] = [
            ("standard", standard_obj),
            ("1_char", spec.payload_type.model_validate(char_1)),
            ("300_chars", spec.payload_type.model_validate(char_300)),
        ]
        if (opt_none := _clear_optionals(thawed_base, standard_obj)) != thawed_base:
            variants.append(("opt_none", spec.payload_type.model_validate(opt_none)))
        for k in spec.payload_type.model_fields:
            if (meta := metas.get(k)) and meta.literal_choices:
                for choice in meta.literal_choices:
                    if choice == thawed_base.get(k):
                        continue
                    try:
                        lit_obj = spec.payload_type.model_validate({**thawed_base, k: choice})
                    except ValidationError:
                        trimmed = {
                            fk: fv[:1]
                            if isinstance(fv, list) and fv and isinstance(fv[0], Mapping)
                            else fv
                            for fk, fv in thawed_base.items()
                        }
                        lit_obj = spec.payload_type.model_validate({**trimmed, k: choice})
                    variants.append((f"{k}_{choice}", lit_obj))

        sizes_by_mut: dict[str, list[Length]] = {}
        has_chart = False
        for mut_name, payload in variants:
            slide = controller.add_clean_slide(prs)
            render_fn(slide, payload, box)
            rendered_payloads.append(payload)
            shapes: list[Any] = list(slide.shapes)
            ctx = f"{mode_name}:{mut_name}"
            _assert_shapes_geometry(shapes, box, tid, ctx)

            tfs = [s.text_frame for s in shapes if s.has_text_frame]
            for s in shapes:
                if s.has_table:
                    tfs.extend(c.text_frame for c in s.table.iter_cells())
            sizes: list[Length] = []
            for tf in tfs:
                for p in tf.paragraphs:
                    if p.text.strip():
                        assert (
                            isinstance(p.font.size, Length) and p.font.size in ALLOWED_FONT_SIZES
                        ), tid
                        expected = int(p.font.size * SlideMaster.LINE_HEIGHT_MULTIPLIER)
                        assert isinstance(p.line_spacing, Length), f"No line_spacing: {tid} ({ctx})"
                        assert abs(int(p.line_spacing) - expected) <= LINE_SPACING_TOL
                        sizes.append(p.font.size)
            sizes_by_mut[mut_name] = sizes
            has_chart = has_chart or any(s.has_chart for s in shapes)

        if not has_chart:
            assert sizes_by_mut["1_char"]
            assert sizes_by_mut["1_char"] == sizes_by_mut["300_chars"], f"Font drift in {tid}"
            fonts_by_mode[mode_name] = set(sizes_by_mut["standard"])

    for k in spec.payload_type.model_fields:
        if (meta := metas.get(k)) and meta.literal_choices:
            assert set(meta.literal_choices) <= {getattr(p, k) for p in rendered_payloads}, tid

    if "single" in fonts_by_mode and "secondary" in fonts_by_mode:
        assert max(fonts_by_mode["secondary"]) <= max(fonts_by_mode["single"])
        assert min(fonts_by_mode["secondary"]) <= min(fonts_by_mode["single"])


# ======================================================================
# 5. Reverse Calculation Monotonicity & Zero-Drift Invariants
# ======================================================================


def test_reverse_calculation_and_zero_drift_invariants() -> None:
    """Verify reverse-calculated bounds, split monotonicity, zero drift, and audit deck coverage."""
    all_rules = devtools.collect_all_rules(TEMPLATE_REGISTRY)
    metas_by_tid = {
        tid: devtools.extract_field_metadata(spec.payload_type)
        for tid, spec in TEMPLATE_REGISTRY.items()
    }
    metas_by_tid["CORE-COMMON"] = devtools.extract_field_metadata(SlideDefinition)

    for lim in all_rules:
        assert lim.font_pt in SlideMaster.ALLOWED_FONT_PTS
        meta = metas_by_tid[lim.template_id][lim.field_path]
        if meta.ascii_only:
            assert lim.ascii_only
        if meta.quota is not None:
            assert meta.quota[1] <= lim.rec_chars <= lim.max_chars <= meta.quota[0]
        else:
            assert MIN_USABILITY_REC_CHARS <= lim.rec_chars <= lim.max_chars

    rules_by_key = {(lim.template_id, lim.layout_mode, lim.field_path): lim for lim in all_rules}
    for (tid, mode, fpath), flim in rules_by_key.items():
        if mode == "single" and tid != "CORE-COMMON" and TEMPLATE_REGISTRY[tid].supports_split:
            slim = rules_by_key[(tid, "secondary", fpath)]
            assert slim.max_chars <= flim.max_chars and slim.rec_chars <= flim.rec_chars

    assert devtools.main(["--check"]) == 0
    audit_deck = devtools.build_visual_audit_deck(all_rules)
    reg_keys = set(TEMPLATE_REGISTRY.keys())
    single_counts: dict[str, int] = {}
    split_covered: set[str] = set()
    for s in audit_deck.slides:
        assert s.template_id in reg_keys
        if s.right_template_id is None:
            single_counts[s.template_id] = single_counts.get(s.template_id, 0) + 1
        else:
            assert s.right_template_id in reg_keys
            split_covered.update((s.template_id, s.right_template_id))
    for tid, spec in TEMPLATE_REGISTRY.items():
        assert single_counts.get(tid, 0) >= 1 and (tid in split_covered) == spec.supports_split
        if devtools.resolve_secondary_variant(spec) != "none" and not spec.supports_split:
            assert single_counts.get(tid, 0) >= MIN_DENSE_SLIDES
    audit_prs, _ = controller.generate_presentation(audit_deck)
    assert len(audit_prs.slides) == len(audit_deck.slides)


# ======================================================================
# 6. CLI Binary Pipe & Fail-Closed Exit Codes
# ======================================================================


def test_cli_pipeline_and_fail_closed_exit_codes(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Verify STDIN->STDOUT binary pipe purity, OpenXML reloadability, and exit codes (0, 1, 2, 3)."""
    raw_json = SAMPLE_DECK_PATH.read_bytes()
    deck = PresentationDeck.model_validate_json(raw_json)
    assert PresentationDeck.model_validate_json(deck.model_dump_json()) == deck

    in_buf, out_buf, err_buf = io.BytesIO(raw_json), io.BytesIO(), io.BytesIO()
    for attr, buf in (("stdin", in_buf), ("stdout", out_buf), ("stderr", err_buf)):
        monkeypatch.setattr(sys, attr, io.TextIOWrapper(buf, encoding="utf-8"))
    monkeypatch.setattr(sys, "argv", ["slide-engine"])
    with pytest.raises(SystemExit) as exc_pipe:
        main()
    assert exc_pipe.value.code == 0
    out_buf.seek(0)
    assert len(Presentation(out_buf).slides) == len(deck.slides)
    telemetry = json.loads(err_buf.getvalue().decode("utf-8").strip().splitlines()[-1])
    assert telemetry["event"] == "deck_generation_summary"
    assert telemetry["rendered_slides"] == len(deck.slides)

    min_deck = PresentationDeck(theme_name="non_existent_theme_999", slides=[deck.slides[0]])
    assert controller.generate_presentation(min_deck)[1]["master_loaded"] is False

    bad_master = tmp_path / "test_corrupt_theme.pptx"
    bad_master.write_bytes(b"NOT A VALID PPTX ZIP")
    monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", str(tmp_path))

    master_prs = Presentation()
    master_prs.slides.add_slide(master_prs.slide_layouts[0])
    master_prs.save(str(tmp_path / "valid_master.pptx"))
    layout_by_type = {
        s: controller.resolve_slide_layout(master_prs, s).name
        for s in controller.LAYOUT_NAME_TARGETS
    }
    assert "blank" in layout_by_type["body"].lower()
    master_out, summary = controller.generate_presentation(
        deck.model_copy(update={"theme_name": "valid_master"})
    )
    assert summary["master_loaded"] is True
    assert len(master_out.slides) == len(deck.slides)
    for s_def, s_out in zip(deck.slides, master_out.slides, strict=True):
        exp_type = TEMPLATE_REGISTRY[s_def.template_id].layout_type
        assert s_out.slide_layout.name == layout_by_type[exp_type]

    corrupt_deck_obj = min_deck.model_copy(update={"theme_name": "test_corrupt_theme"})
    with pytest.raises(controller.MasterAssetError):
        controller.generate_presentation(corrupt_deck_obj)

    monkeypatch.setattr(
        "slide_engine.__main__.generate_presentation",
        lambda _deck: (_ for _ in ()).throw(RuntimeError("engine boom")),
    )
    monkeypatch.setattr(
        sys, "argv", ["slide-engine", "-i", str(SAMPLE_DECK_PATH), "-o", str(tmp_path / "out.pptx")]
    )
    with pytest.raises(SystemExit) as exc_eng:
        main()
    assert exc_eng.value.code == CLI_EXIT_ENGINE_ERROR


@pytest.mark.parametrize(
    ("error_kind", "expected_code"),
    [
        pytest.param("invalid_json", CLI_EXIT_VALIDATION_ERROR, id="invalid_json"),
        pytest.param("missing_input", CLI_EXIT_IO_ERROR, id="missing_input"),
        pytest.param("unwritable_output", CLI_EXIT_IO_ERROR, id="unwritable_output"),
        pytest.param("corrupt_master", CLI_EXIT_IO_ERROR, id="corrupt_master"),
    ],
)
def test_cli_error_exit_codes(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, error_kind: str, expected_code: int
) -> None:
    """Verify CLI fails closed with deterministic exit codes for validation and I/O errors."""
    out_file = tmp_path / "out.pptx"
    if error_kind == "invalid_json":
        in_file = tmp_path / "corrupt.json"
        in_file.write_text("{ invalid json }", encoding="utf-8")
    elif error_kind == "missing_input":
        in_file = tmp_path / "missing.json"
    elif error_kind == "unwritable_output":
        in_file = SAMPLE_DECK_PATH
        out_file = tmp_path / "no_dir" / "nested" / "out.pptx"
    else:
        (tmp_path / "test_corrupt_theme.pptx").write_bytes(b"NOT A VALID PPTX ZIP")
        monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", str(tmp_path))
        deck = PresentationDeck.model_validate_json(SAMPLE_DECK_PATH.read_bytes())
        corrupt_obj = PresentationDeck(theme_name="test_corrupt_theme", slides=[deck.slides[0]])
        in_file = tmp_path / "corrupt_theme.json"
        in_file.write_text(corrupt_obj.model_dump_json(), encoding="utf-8")

    monkeypatch.setattr(sys, "argv", ["slide-engine", "-i", str(in_file), "-o", str(out_file)])
    with pytest.raises(SystemExit) as exc_cli:
        main()
    assert exc_cli.value.code == expected_code

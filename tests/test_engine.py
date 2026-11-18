"""Essential invariant and boundary contract test suite for Slide Engine.

Verifies non-tautological, mutation-resistant system invariants and foundation contracts:
1. Architecture & Registry Bijection: 4-layer import DAG, zero hardcoded CORE-XX IDs,
   zero private/plugin coupling in tests, and bijective plugin discovery.
2. Foundation Fail-Fast Boundary Contracts: Declarative boundary validation on primitives,
   tokens, SafeText, TemplateSpec, SlideDefinition, and PresentationDeck.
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
import importlib
import io
import json
import re
import sys
from collections.abc import Callable, Iterator, Mapping, Sequence
from itertools import combinations
from pathlib import Path
from typing import TYPE_CHECKING, Any, Final, cast

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Length, Pt
from pydantic import BaseModel, TypeAdapter, ValidationError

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
)
from slide_engine.models import (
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


def _iter_invalid_payloads(raw: Any, model_val: Any) -> Iterator[Any]:
    if isinstance(raw, Mapping):
        assert isinstance(model_val, StrictModel)
        base = dict(raw)
        yield {**base, "__extra__": "invalid"}
        for fname, finfo in type(model_val).model_fields.items():
            if finfo.is_required() and fname in base:
                yield {k: v for k, v in base.items() if k != fname}
            if fname not in base:
                continue
            val = base[fname]
            if val is None:
                yield from ({**base, fname: bad} for bad in ("A" * (MAX_TEXT_LEN + 1), " \n "))
            else:
                for bad in _iter_invalid_payloads(val, getattr(model_val, fname)):
                    yield {**base, fname: bad}
    elif isinstance(raw, list | tuple) and raw:
        for bad in _iter_invalid_payloads(raw[0], model_val[0]):
            yield [bad, *raw[1:]]
    elif isinstance(raw, str):
        yield from ("A" * (MAX_TEXT_LEN + 1), " \n ")
    elif not isinstance(raw, bool) and isinstance(raw, int | float):
        yield True
        if isinstance(raw, float):
            yield from (float("nan"), float("inf"))


def _clear_optionals(data: Mapping[str, Any], model_obj: BaseModel) -> dict[str, Any]:
    out: dict[str, Any] = dict(data)
    for k, finfo in type(model_obj).model_fields.items():
        if k not in out:
            continue
        sub_val = getattr(model_obj, k)
        if not finfo.is_required() and finfo.default is None:
            out[k] = None
        elif isinstance(sub_val, BaseModel) and isinstance(out[k], Mapping):
            out[k] = _clear_optionals(out[k], sub_val)
        elif isinstance(sub_val, list | tuple) and isinstance(out[k], list | tuple):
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
        for s1, s2 in combinations(group, 2):
            assert not _overlaps(s1, s2), f"{label} overlap in {tid} ({ctx})"
    for d in data_shapes:
        assert all(not _overlaps(d, other) for other in shapes if other is not d), (
            f"Data overlap in {tid}"
        )
    for t in text_shapes:
        for bg in bg_shapes:
            if _overlaps(t, bg):
                assert _contains(bg, t), f"Textbox collides with card border in {tid} ({ctx})"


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
        is_test = py_file.is_relative_to(TESTS_DIR)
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
        if is_test:
            for n in ast.walk(tree):
                if isinstance(n, ast.Call):
                    fn = getattr(n.func, "attr", getattr(n.func, "id", ""))
                    assert fn not in {"model_construct", "suppress"}, (
                        f"Forbidden call '{fn}' in {py_file.name}"
                    )
                    if fn == "cast":
                        args = n.args[:1] or [kw.value for kw in n.keywords if kw.arg == "typ"]
                        assert not any(
                            getattr(a, "id", getattr(a, "attr", "")) == "Any" for a in args
                        ), f"Forbidden cast(Any, ...) in {py_file.name}"
        elif not is_plugin and py_file.stem != "__init__":
            mod_obj = importlib.import_module(f"slide_engine.{py_file.stem}")
            pub_defs = {
                name
                for s in tree.body
                for name in (
                    [s.name]
                    if isinstance(s, ast.FunctionDef | ast.AsyncFunctionDef | ast.ClassDef)
                    else [s.name.id]
                    if isinstance(s, ast.TypeAlias)
                    else [s.target.id]
                    if isinstance(s, ast.AnnAssign) and isinstance(s.target, ast.Name)
                    else [t.id for t in s.targets if isinstance(t, ast.Name)]
                    if isinstance(s, ast.Assign)
                    else ()
                )
                if not name.startswith("_")
            }
            assert hasattr(mod_obj, "__all__"), f"Missing __all__ in {py_file.name}"
            assert pub_defs == set(mod_obj.__all__), (
                f"Public defs != __all__ in {py_file.name}: {pub_defs ^ set(mod_obj.__all__)}"
            )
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
)


@pytest.mark.parametrize(
    "call", [fn for _, fn in _CORE_BASE_PROBES], ids=[cid for cid, _ in _CORE_BASE_PROBES]
)
def test_core_base_fail_fast_contracts(call: Callable[[Slide], object]) -> None:
    """Verify core_base primitives reject invalid inputs."""
    slide = controller.add_clean_slide(controller.create_presentation())
    with pytest.raises(ValueError):
        call(slide)


def test_safetext_normalization_and_whitespace_rejection() -> None:
    """Verify SafeText normalizes Unicode line breaks and rejects whitespace-only strings."""
    adapter: TypeAdapter[str] = TypeAdapter(SafeText)
    assert adapter.validate_python("  a\u2028b\u2029c\vd\fe\x85f\r\ng  ") == "a b c d e f g"
    with pytest.raises(ValidationError):
        adapter.validate_python("\u2028 \u2029 \x85")


_SPLIT_TIDS: Final[list[str]] = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
_BASE_SPLIT_SLIDE: Final[dict[str, Any]] = {
    "template_id": _SPLIT_TIDS[0],
    "payload": devtools.effective_secondary_payload(TEMPLATE_REGISTRY[_SPLIT_TIDS[0]]),
    "right_template_id": _SPLIT_TIDS[-1],
    "right_payload": devtools.effective_secondary_payload(TEMPLATE_REGISTRY[_SPLIT_TIDS[-1]]),
}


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


@pytest.mark.parametrize("inv_theme", ["../escaped", "a\\b", ""])
def test_invalid_theme_name_rejected(inv_theme: str) -> None:
    """Verify PresentationDeck rejects traversal, separator, and empty theme names."""
    rep_tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
    valid_slide = SlideDefinition.model_validate(
        {"template_id": rep_tid, "payload": spec.sample_payload}
    )
    with pytest.raises(ValidationError):
        PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [valid_slide]})


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_strict_model_and_field_rejections(tid: str) -> None:
    """Verify every plugin model enforces StrictModel and rejects per-field invalid inputs."""
    spec = TEMPLATE_REGISTRY[tid]
    model_cls = spec.payload_type
    root_obj = model_cls.model_validate(spec.sample_payload)
    for bad_p in _iter_invalid_payloads(spec.sample_payload, root_obj):
        with pytest.raises(ValidationError):
            model_cls.model_validate(bad_p)


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_header_and_split_capability_guards(tid: str) -> None:
    """Verify SlideDefinition rejects headers or split panes when unsupported by the plugin."""
    spec = TEMPLATE_REGISTRY[tid]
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


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_1000_char_passthrough(tid: str) -> None:
    """Verify all non-Literal text fields pass validation at MAX_TEXT_LEN (1,000 chars)."""
    spec = TEMPLATE_REGISTRY[tid]
    metas = devtools.extract_field_metadata(spec.payload_type)
    max_payload = devtools.transform_payload_strings(
        spec.sample_payload,
        metas,
        lambda _p, _: "A" * MAX_TEXT_LEN,
    )
    spec.payload_type.model_validate(max_payload)


# ======================================================================
# 4. Physical Geometry & Metamorphic Typography Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_geometry_and_typography_invariants(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap, token-only typography, and font invariance."""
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
        ("single", SlideMaster.CONTENT_BOX, spec.sample_payload),
        *(
            (f"extra_{i}", SlideMaster.CONTENT_BOX, extra)
            for i, extra in enumerate(spec.extra_sample_payloads)
        ),
    ]
    if devtools.resolve_secondary_variant(spec) != "none":
        sec_box = body_lead.split_horizontal()[1] if spec.supports_split else body_lead
        configs.append(("secondary", sec_box, devtools.effective_secondary_payload(spec)))

    fonts_by_mode: dict[str, set[Length]] = {}
    for mode_name, box, raw_base in configs:
        standard_obj = spec.payload_type.model_validate(raw_base)
        char_1 = devtools.transform_payload_strings(raw_base, metas, lambda _p, _: "A")
        char_300 = devtools.transform_payload_strings(
            char_1, metas, lambda _p, ch: ch * LONG_TEXT_LEN
        )
        variants: list[tuple[str, BasePayload]] = [
            ("standard", standard_obj),
            ("1_char", spec.payload_type.model_validate(char_1)),
            ("300_chars", spec.payload_type.model_validate(char_300)),
        ]
        if (opt_none := _clear_optionals(raw_base, standard_obj)) != raw_base:
            variants.append(("opt_none", spec.payload_type.model_validate(opt_none)))

        sizes_by_mut: dict[str, list[Length]] = {}
        has_chart = False
        for mut_name, payload in variants:
            slide = controller.add_clean_slide(prs)
            render_fn(slide, payload, box)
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

    if "single" in fonts_by_mode and "secondary" in fonts_by_mode:
        assert max(fonts_by_mode["secondary"]) <= max(fonts_by_mode["single"])
        assert min(fonts_by_mode["secondary"]) <= min(fonts_by_mode["single"])


# ======================================================================
# 5. Reverse Calculation Monotonicity & Zero-Drift Invariants
# ======================================================================


def test_reverse_calculation_bounds_invariants() -> None:
    """Verify reverse-calculated font tokens, quota bounds, and usability floors."""
    all_rules = devtools.collect_all_rules(TEMPLATE_REGISTRY)
    metas_by_tid = {
        tid: devtools.extract_field_metadata(spec.payload_type)
        for tid, spec in TEMPLATE_REGISTRY.items()
    }
    metas_by_tid["CORE-COMMON"] = devtools.extract_field_metadata(SlideDefinition)

    for lim in all_rules:
        assert lim.font_pt in SlideMaster.ALLOWED_FONT_PTS
        meta = metas_by_tid[lim.template_id][lim.field_path]
        if meta.quota is not None:
            assert meta.quota[1] <= lim.rec_chars <= lim.max_chars <= meta.quota[0]
        else:
            assert MIN_USABILITY_REC_CHARS <= lim.rec_chars <= lim.max_chars


def test_reverse_calculation_split_monotonicity() -> None:
    """Verify split secondary character limits never exceed single-pane limits."""
    all_rules = devtools.collect_all_rules(TEMPLATE_REGISTRY)
    rules_by_key = {(lim.template_id, lim.layout_mode, lim.field_path): lim for lim in all_rules}
    for (tid, mode, fpath), flim in rules_by_key.items():
        if mode == "single" and tid != "CORE-COMMON" and TEMPLATE_REGISTRY[tid].supports_split:
            slim = rules_by_key[(tid, "secondary", fpath)]
            assert slim.max_chars <= flim.max_chars and slim.rec_chars <= flim.rec_chars


def test_devtools_artifacts_zero_drift() -> None:
    """Verify generated artifacts (rules, sample deck, README catalog) have zero drift."""
    assert devtools.main(["--check"]) == 0


def test_visual_audit_deck_coverage_and_generation() -> None:
    """Verify visual audit deck covers single, dense, and split layouts and renders cleanly."""
    all_rules = devtools.collect_all_rules(TEMPLATE_REGISTRY)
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


def test_cli_stdin_stdout_pipe_and_telemetry(monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify STDIN->STDOUT binary pipe produces reloadable PPTX and STDERR summary JSON."""
    raw_json = SAMPLE_DECK_PATH.read_bytes()
    deck = PresentationDeck.model_validate_json(raw_json)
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


def test_controller_missing_theme_falls_back_to_blank() -> None:
    """Verify missing master theme falls back to default blank presentation."""
    deck = PresentationDeck.model_validate_json(SAMPLE_DECK_PATH.read_bytes())
    min_deck = PresentationDeck(theme_name="non_existent_theme_999", slides=[deck.slides[0]])
    assert controller.generate_presentation(min_deck)[1]["master_loaded"] is False


def test_controller_valid_master_preserves_layouts(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Verify valid master presentation is loaded and target slide layouts are matched."""
    deck = PresentationDeck.model_validate_json(SAMPLE_DECK_PATH.read_bytes())
    monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", str(tmp_path))
    master_prs = Presentation()
    master_prs.slides.add_slide(master_prs.slide_layouts[0])
    master_prs.save(str(tmp_path / "valid_master.pptx"))
    master_out, summary = controller.generate_presentation(
        deck.model_copy(update={"theme_name": "valid_master"})
    )
    assert summary["master_loaded"] is True
    assert len(master_out.slides) == len(deck.slides)
    names_by_type: dict[str, set[str]] = {}
    for s_def, s_out in zip(deck.slides, master_out.slides, strict=True):
        layout_type = TEMPLATE_REGISTRY[s_def.template_id].layout_type
        names_by_type.setdefault(layout_type, set()).add(s_out.slide_layout.name)
    assert all(len(names) == 1 for names in names_by_type.values())
    assert len({next(iter(names)) for names in names_by_type.values()}) == len(names_by_type)
    assert "blank" in next(iter(names_by_type["body"])).lower()


def test_cli_engine_error_returns_exit_code_2(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Verify unexpected engine exceptions exit with status code 2."""

    def _raise_engine_boom(_deck: PresentationDeck) -> Any:
        raise RuntimeError("engine boom")

    monkeypatch.setattr("slide_engine.__main__.generate_presentation", _raise_engine_boom)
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
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    error_kind: str,
    expected_code: int,
) -> None:
    """Verify CLI fails closed with deterministic exit codes and suppresses success telemetry."""
    out_file = tmp_path / "out.pptx"
    match error_kind:
        case "invalid_json":
            in_file = tmp_path / "corrupt.json"
            in_file.write_text("{ invalid json }", encoding="utf-8")
        case "missing_input":
            in_file = tmp_path / "missing.json"
        case "unwritable_output":
            in_file = SAMPLE_DECK_PATH
            out_file = tmp_path / "no_dir" / "nested" / "out.pptx"
        case _:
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
    assert "deck_generation_summary" not in capsys.readouterr().err

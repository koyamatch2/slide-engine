"""Essential invariant and boundary contract test suite for Slide Engine.

Verifies only non-tautological, mutation-resistant system invariants and foundation contracts:
1. Architecture & Purity Invariants: 4-layer import DAG, zero hardcoded CORE-XX IDs,
   zero private/plugin coupling in tests, bijective discovery, and disguise-syntax rejection.
2. Foundation Fail-Fast Boundary Contracts: Declarative parametrized boundary validation
   on primitives, tokens, specs, SafeText contracts, controller dispatch, and devtools metadata.
3. Plugin Dual Validation Invariants: Per-plugin structural error rejection, 1000-char text
   passthrough, and optional field stripping across TEMPLATE_REGISTRY.
4. Physical Geometry & Metamorphic Typography Invariants: 1 EMU containment, 2D non-overlap (with
   headers and offset split panes), token-only typography, and 1-char vs 300-char font invariance.
5. Reverse Calculation Budget, Monotonicity & Zero-Drift Invariants: Multi-marker stack budget
   conservation, split width monotonicity, and zero-drift across derived artifacts and audit decks.
6. CLI Binary Pipe & Fail-Closed Exit Codes: STDIN->STDOUT binary stream purity, OpenXML
   reloadability, STDERR JSON telemetry, and deterministic exit codes (0, 1, 2, 3).
"""

from __future__ import annotations

import ast
import contextlib
import io
import json
import re
import sys
import tokenize
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import replace
from pathlib import Path
from typing import TYPE_CHECKING, Annotated, Any, Final, Literal, cast, get_args

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Length, Pt
from pydantic import BaseModel, Field, StringConstraints, ValidationError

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
    SlideLayoutType,
    TemplateSpec,
    extract_literal_choices,
    get_template_registry,
    iter_annotation_targets,
    thaw_data,
    unwrap_model_type,
)

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TESTS_DIR: Final[Path] = REPO_ROOT / "tests"
SAMPLE_DECK_PATH: Final[Path] = REPO_ROOT / "examples" / "sample_deck.json"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()

EMU_TOL: Final[int] = 1
LINE_SPACING_TOL: Final[int] = 10
LONG_TEXT_LEN: Final[int] = 300
MIN_DENSE_COUNT: Final[int] = 2
MIN_USABILITY_REC_CHARS: Final[int] = 5
EXPECTED_TEST_COUNT: Final[int] = 6
MICRO_NUM_SCALE: Final[float] = 0.001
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
# Generic Schema-Driven Payload Mutators (Zero-Touch)
# ======================================================================


def _map_number_entry(val: Any, fn: Callable[[Any], Any]) -> Any:
    if isinstance(val, (list, tuple)):
        return [fn(x) for x in val]
    return None if val is None else fn(val)


def _map_numbers(
    data: Any,
    model_cls: type[BasePayload],
    fn: Callable[[Any], Any],
    targets: tuple[type, ...] = (float,),
) -> Any:
    if not isinstance(data, Mapping):
        return thaw_data(data)
    out: dict[str, Any] = {}
    for k, v in data.items():
        finfo = model_cls.model_fields.get(k)
        if finfo is not None and any(
            t in targets for t in iter_annotation_targets(finfo.annotation)
        ):
            out[k] = _map_number_entry(v, fn)
        elif finfo is not None and (sub_cls := unwrap_model_type(finfo.annotation)):
            out[k] = (
                _map_numbers(v, sub_cls, fn, targets)
                if isinstance(v, Mapping)
                else [_map_numbers(x, sub_cls, fn, targets) for x in v]
            )
        else:
            out[k] = thaw_data(v)
    return out


def _mutate_strings(
    data: Any, model_cls: type[BasePayload], target_len: int, *, ascii_fill: str = "A"
) -> Any:
    metas = devtools.extract_field_metadata(model_cls)
    return devtools.transform_payload_strings(
        data,
        metas,
        lambda p, _: (ascii_fill if (m := metas.get(p)) and m.ascii_only else "あ") * target_len,
    )


def _field_min_length(finfo: Any) -> int:
    if finfo is None:
        return 1
    return max((m.min_length for m in finfo.metadata if hasattr(m, "min_length")), default=1)


def _shrink_lists_to_min(data: Any, model_cls: type[BasePayload] | None, finfo: Any = None) -> Any:
    if isinstance(data, Mapping):
        fields = model_cls.model_fields if model_cls else {}
        return {
            k: _shrink_lists_to_min(
                v,
                unwrap_model_type(sub_f.annotation) if (sub_f := fields.get(k)) else None,
                sub_f,
            )
            for k, v in data.items()
        }
    if isinstance(data, (list, tuple)):
        return [_shrink_lists_to_min(x, model_cls) for x in data[: _field_min_length(finfo)]]
    return data


def _iter_literal_variants(
    data: Mapping[str, Any], model_cls: type[BasePayload]
) -> Iterator[tuple[str, dict[str, Any]]]:
    for k, finfo in model_cls.model_fields.items():
        if k not in data:
            continue
        for choice in extract_literal_choices(finfo.annotation):
            if choice != data[k]:
                yield f"{k}_{choice}", {**data, k: choice}
        if (sub := unwrap_model_type(finfo.annotation)) and isinstance(data[k], Mapping):
            for name, sub_dict in _iter_literal_variants(data[k], sub):
                yield f"{k}.{name}", {**data, k: sub_dict}


def _strip_nested_optional(val: Any, finfo: Any) -> Any:
    if finfo is None or (sub := unwrap_model_type(finfo.annotation)) is None:
        return val
    if isinstance(val, Mapping):
        return _strip_optionals(val, sub)
    if isinstance(val, list):
        return [_strip_optionals(x, sub) for x in val]
    return val


def _strip_optionals(data: Any, model_cls: type[BasePayload]) -> Any:
    if not isinstance(data, Mapping):
        return thaw_data(data)
    res: dict[str, Any] = thaw_data(data)
    for k, v in list(res.items()):
        res[k] = _strip_nested_optional(v, model_cls.model_fields.get(k))
        with contextlib.suppress(ValidationError):
            model_cls.model_validate({**res, k: None})
            res[k] = None
    return res


# ======================================================================
# 1. Architecture & Test Purity Helpers
# ======================================================================


def _extract_import_from(mod: str, level: int, names: list[str]) -> list[tuple[str, list[str]]]:
    if mod.startswith("slide_engine."):
        return [(mod.removeprefix("slide_engine."), names)]
    if mod.startswith("importlib"):
        return [("importlib", names)]
    if level > 0 and mod:
        return [(mod, names)]
    if mod == "slide_engine" or level > 0:
        return [(n, [n]) for n in names]
    return []


def _extract_internal_imports(tree: ast.AST) -> list[tuple[str, list[str]]]:
    imports: list[tuple[str, list[str]]] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for a in node.names:
                if a.name == "slide_engine" or a.name.startswith("slide_engine."):
                    imports.append((a.name.removeprefix("slide_engine."), [a.name]))
                elif a.name.startswith("importlib"):
                    imports.append(("importlib", [a.name]))
        elif isinstance(node, ast.ImportFrom):
            names = [a.name for a in node.names]
            imports.extend(_extract_import_from(node.module or "", node.level, names))
    return imports


def _find_hardcoded_tids(tree: ast.AST) -> list[tuple[int, str]]:
    return [
        (getattr(n, "lineno", 0), n.value)
        for n in ast.walk(tree)
        if isinstance(n, ast.Constant)
        and isinstance(n.value, str)
        and FORBIDDEN_TID_RE.match(n.value) is not None
    ]


def _is_nested_ifexp(node: ast.IfExp) -> bool:
    return any(
        isinstance(sub, ast.IfExp)
        for child in ast.iter_child_nodes(node)
        for sub in ast.walk(child)
    )


def _is_parallel_literal_assign(node: ast.Assign) -> bool:
    if not any(isinstance(t, (ast.Tuple, ast.List)) for t in node.targets):
        return False
    if isinstance(node.value, (ast.Tuple, ast.List)):
        return True
    return isinstance(node.value, ast.IfExp) and (
        isinstance(node.value.body, (ast.Tuple, ast.List))
        or isinstance(node.value.orelse, (ast.Tuple, ast.List))
    )


def _assert_no_disguise_syntax(files: Sequence[Path]) -> None:
    issues: list[str] = []
    for path in files:
        raw = path.read_text(encoding="utf-8")
        tree = ast.parse(raw, filename=str(path))
        for tok in tokenize.generate_tokens(io.StringIO(raw).readline):
            if tok.type == tokenize.OP and tok.string == ";":
                issues.append(f"{path.name}:{tok.start[0]} semicolon statement")
        for node in ast.walk(tree):
            if isinstance(node, ast.IfExp) and _is_nested_ifexp(node):
                issues.append(f"{path.name}:{node.lineno} nested IfExp")
            elif isinstance(node, ast.Assign) and _is_parallel_literal_assign(node):
                issues.append(f"{path.name}:{node.lineno} parallel tuple-literal assign")
    assert not issues, f"Disguise syntax violations: {issues}"


def _assert_test_suite_universal_purity(tests_dir: Path) -> None:
    test_count = 0
    for test_file in sorted(tests_dir.rglob("*.py")):
        tree = ast.parse(test_file.read_text(encoding="utf-8"), filename=str(test_file))
        for target_mod, imported_names in _extract_internal_imports(tree):
            assert not target_mod.startswith("render_core_"), f"Plugin import in {test_file.name}"
            priv = [n for n in imported_names if n.startswith("_") and not n.endswith("__")]
            assert not priv, f"Private import in {test_file.name}: {priv}"
        assert not _find_hardcoded_tids(tree), f"Hardcoded CORE-XX in {test_file.name}"
        test_count += sum(
            1
            for n in ast.walk(tree)
            if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef)) and n.name.startswith("test_")
        )
    assert test_count == EXPECTED_TEST_COUNT, (
        f"Expected {EXPECTED_TEST_COUNT} test_* definitions, got {test_count}"
    )


# ======================================================================
# 2. Physical Geometry, Typography & Reverse-Calc Helpers
# ======================================================================


def _contains(outer: Any, inner: Any) -> bool:
    return bool(
        inner.left >= outer.left - EMU_TOL
        and inner.top >= outer.top - EMU_TOL
        and inner.left + inner.width <= outer.left + outer.width + EMU_TOL
        and inner.top + inner.height <= outer.top + outer.height + EMU_TOL
    )


def _shapes_overlap(a: Any, b: Any) -> bool:
    sep_h = (a.left + a.width <= b.left + EMU_TOL) or (b.left + b.width <= a.left + EMU_TOL)
    sep_v = (a.top + a.height <= b.top + EMU_TOL) or (b.top + b.height <= a.top + EMU_TOL)
    return not (sep_h or sep_v)


def _assert_pairwise_disjoint(items: Sequence[Any], msg: str) -> None:
    for idx, s1 in enumerate(items):
        for s2 in items[idx + 1 :]:
            assert not _shapes_overlap(s1, s2), msg


def _assert_horizontal_bridges(bare_bg: Sequence[Any], tid: str, ctx: str) -> None:
    """Verify horizontally bridging background shapes connect vertically without gaps."""
    for c in bare_bg:
        lefts = [b for b in bare_bg if b is not c and abs((b.left + b.width) - c.left) <= EMU_TOL]
        rights = [b for b in bare_bg if b is not c and abs((c.left + c.width) - b.left) <= EMU_TOL]
        if lefts and rights:
            for neighbor in (*lefts, *rights):
                v_gap = max(
                    0, c.top - (neighbor.top + neighbor.height), neighbor.top - (c.top + c.height)
                )
                assert v_gap <= EMU_TOL, f"Bridge gap {v_gap} EMU in {tid} ({ctx})"


def _assert_shapes_geometry(
    shapes: Sequence[Any], container: BoundingBox, tid: str, ctx: str
) -> None:
    for idx, s in enumerate(shapes):
        assert _contains(container, s), f"Overhang in {tid} ({ctx}):{idx}"

    text_shapes: list[Any] = []
    data_shapes: list[Any] = []
    bg_shapes: list[Any] = []
    for s in shapes:
        if getattr(s, "has_text_frame", False) and s.text_frame.text.strip():
            text_shapes.append(s)
        elif getattr(s, "has_table", False) or getattr(s, "has_chart", False):
            data_shapes.append(s)
        else:
            bg_shapes.append(s)

    _assert_pairwise_disjoint(text_shapes, f"Textboxes overlap in {tid} ({ctx})")
    _assert_pairwise_disjoint(bg_shapes, f"Background shapes overlap in {tid} ({ctx})")
    for d in data_shapes:
        assert all(not _shapes_overlap(d, o) for o in shapes if o is not d), f"Data overlap {tid}"
    for t in text_shapes:
        for bg in bg_shapes:
            if _shapes_overlap(t, bg):
                assert _contains(bg, t), f"Textbox collides with card border in {tid} ({ctx})"
    bare_bg = [b for b in bg_shapes if not any(_shapes_overlap(t, b) for t in text_shapes)]
    _assert_horizontal_bridges(bare_bg, tid, ctx)


def _extract_slide_typography(shapes: Sequence[Any], tid: str, ctx: str) -> list[Length]:
    tfs = [s.text_frame for s in shapes if s.has_text_frame]
    for s in shapes:
        if s.has_table:
            tfs.extend(c.text_frame for c in s.table.iter_cells())
    sizes: list[Length] = []
    for tf in tfs:
        for p in tf.paragraphs:
            if p.text and p.text.strip():
                assert isinstance(p.font.size, Length) and p.font.size in ALLOWED_FONT_SIZES, tid
                expected = int(p.font.size * SlideMaster.LINE_HEIGHT_MULTIPLIER)
                assert isinstance(p.line_spacing, Length), f"Missing line_spacing in {tid} ({ctx})"
                assert abs(int(p.line_spacing) - expected) <= LINE_SPACING_TOL
                sizes.append(p.font.size)
    return sizes


_NUMERIC_SCALES: Final[tuple[tuple[str, Callable[[Any], float]], ...]] = (
    ("num_zero", lambda _v: 0.0),
    ("num_negated", lambda v: -float(v)),
    ("num_micro", lambda v: float(v) * MICRO_NUM_SCALE),
)


def _build_mutations(spec: TemplateSpec, *, is_secondary: bool) -> dict[str, BasePayload]:
    base = thaw_data(
        devtools.effective_secondary_payload(spec) if is_secondary else spec.sample_payload
    )
    cls = spec.payload_type
    muts: dict[str, BasePayload] = {
        "standard": cls.model_validate(base),
        "1_char": cls.model_validate(_mutate_strings(base, cls, 1)),
        "300_chars": cls.model_validate(_mutate_strings(base, cls, LONG_TEXT_LEN)),
        "opt_stripped": cls.model_validate(_strip_optionals(base, cls)),
    }
    min_base = _shrink_lists_to_min(base, cls)
    has_min = min_base != base
    if has_min:
        muts["min_elems"] = cls.model_validate(min_base)
    for name, fn in _NUMERIC_SCALES:
        if (cand := _map_numbers(base, cls, fn)) != base:
            muts[name] = cls.model_validate(cand)
    sources = [("std", base), ("min", min_base)] if has_min else [("std", base)]
    for pfx, src in sources:
        for name, cand in _iter_literal_variants(src, cls):
            with contextlib.suppress(ValidationError):
                muts[f"{pfx}_{name}"] = cls.model_validate(cand)
    return muts


def _mask_other_paragraphs(
    active: Sequence[ParagraphSpec], idx: int, selected_text: str | None = None
) -> list[ParagraphSpec]:
    out: list[ParagraphSpec] = []
    for i, item in enumerate(active):
        if i != idx:
            out.append(replace(item, text="x"))
        elif selected_text is not None:
            out.append(replace(item, text=selected_text))
        else:
            out.append(item)
    return out


def _capture_and_verify_stack_budgets(
    prs: PresentationType,
    render_fn: Any,
    payload_obj: BasePayload,
    box: BoundingBox,
    tid: str,
    mode: Literal["single", "secondary"],
) -> dict[str, devtools.FieldLimit]:
    """Capture field limits while verifying per-paragraph multi-marker budget conservation."""
    metas = devtools.extract_field_metadata(type(payload_obj))
    solo_meta = {"__solo__": devtools.FieldMeta("__solo__")}
    captured: list[devtools.FieldLimit] = []

    def _hook(b: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        active = [s for s in specs if s.text and s.text.strip()]
        captured.extend(devtools.calculate_stack_limits(b, active, tid, mode, metas, {}))
        for idx in range(len(active)):
            only_this = devtools.calculate_stack_limits(
                b, _mask_other_paragraphs(active, idx), tid, mode, metas, {}
            )
            if len(only_this) >= MIN_DENSE_COUNT:
                solo_specs = _mask_other_paragraphs(active, idx, "__FIELD:__solo____")
                solo = devtools.calculate_stack_limits(b, solo_specs, tid, mode, solo_meta, {})[0]
                assert sum(c.max_chars for c in only_this) <= solo.max_chars
                assert sum(c.rec_chars for c in only_this) <= solo.rec_chars

    with observe_layout(_hook):
        render_fn(controller.add_clean_slide(prs), payload_obj, box)
    return {lim.field_path: lim for lim in captured}


def _assert_deck_coverage(deck: PresentationDeck, *, verify_render: bool = False) -> None:
    reg_keys = set(TEMPLATE_REGISTRY.keys())
    single_counts: dict[str, int] = {}
    split_covered: set[str] = set()
    for s in deck.slides:
        assert s.template_id in reg_keys
        if s.right_template_id is None:
            single_counts[s.template_id] = single_counts.get(s.template_id, 0) + 1
        else:
            assert s.right_template_id in reg_keys
            split_covered.update((s.template_id, s.right_template_id))
    for tid, spec in TEMPLATE_REGISTRY.items():
        assert single_counts.get(tid, 0) >= 1 and (tid in split_covered) == spec.supports_split
        if devtools.resolve_secondary_variant(spec) != "none" and not spec.supports_split:
            assert single_counts.get(tid, 0) >= MIN_DENSE_COUNT
    if verify_render:
        prs, _ = controller.generate_presentation(deck)
        assert len(prs.slides) == len(deck.slides)


# ======================================================================
# 3. Fail-Fast Contract Guards
# ======================================================================


class _OkPayload(BasePayload):
    title: SafeText = Field(description="タイトル")


class _MinLenSafePayload(BasePayload):
    title: Annotated[SafeText, StringConstraints(min_length=5)]


class _ConstPayload(BasePayload):
    tag: Literal["fixed"] = "fixed"


class _RawStrPayload(BasePayload):
    raw: str = Field(default="x")


class _RawConstrainedStrPayload(BasePayload):
    raw: Annotated[str, StringConstraints(min_length=1, max_length=MAX_TEXT_LEN)] = "x"


class _TightMaxSafePayload(BasePayload):
    title: Annotated[SafeText, StringConstraints(max_length=10)] = "x"


class _NonStrictSub(BaseModel):
    x: SafeText = "x"


class _NonStrictHolderPayload(BasePayload):
    sub: _NonStrictSub


type ContractCase = tuple[str, Callable[[], None]]


def _raise_case(
    case_id: str,
    exc_type: type[BaseException],
    fn: Callable[[], object],
    *,
    match: str | None = None,
) -> ContractCase:
    def _check() -> None:
        with pytest.raises(exc_type, match=match):
            fn()

    return (case_id, _check)


def _fresh_slide() -> Any:
    return controller.add_clean_slide(controller.create_presentation())


def _probe_non_callable_observer() -> None:
    with observe_layout(cast(Any, "not_callable")):
        pass


def _build_core_base_contract_cases() -> list[ContractCase]:
    cbox = SlideMaster.CONTENT_BOX
    probes: tuple[tuple[str, Callable[[], object]], ...] = (
        ("bbox_negative_left", lambda: BoundingBox(Length(-1), Length(0), Inches(1), Inches(1))),
        ("bbox_zero_width", lambda: BoundingBox(Length(0), Length(0), Length(0), Inches(1))),
        (
            "bbox_excessive_span",
            lambda: BoundingBox(Length(0), Length(0), Inches(60.0), Inches(1)),
        ),
        ("inset_ratio_above_one", lambda: cbox.inset(Inches(0), Inches(0), max_ratio_y=1.5)),
        ("inset_ratio_negative", lambda: cbox.inset(Inches(0), Inches(0), max_ratio_y=-0.1)),
        ("split_horiz_ratio_zero", lambda: cbox.split_horizontal(ratio=0.0)),
        ("split_horiz_ratio_one", lambda: cbox.split_horizontal(ratio=1.0)),
        ("split_horiz_ratio_bool", lambda: cbox.split_horizontal(ratio=cast(float, True))),
        ("split_horiz_ratio_nan", lambda: cbox.split_horizontal(ratio=float("nan"))),
        ("sub_grid_zero_rows", lambda: cbox.sub_grid(0, 1, Inches(0))),
        (
            "clamp_length_inverted_bounds",
            lambda: clamp_length(Inches(1), min_val=Inches(2), max_val=Inches(1)),
        ),
        ("paragraph_unapproved_font_pt", lambda: ParagraphSpec("x", font_pt=11.5)),
        (
            "paragraph_unapproved_font_family",
            lambda: ParagraphSpec("x", font_family="Comic Sans MS"),
        ),
        (
            "paragraph_unknown_color_key",
            lambda: ParagraphSpec("x", color_key=cast(ColorKey, "neon")),
        ),
        ("paragraph_zero_max_lines", lambda: ParagraphSpec("x", max_lines=0)),
        ("paragraph_negative_space_after", lambda: ParagraphSpec("x", space_after_pt=-1.0)),
        (
            "card_unknown_bg_color",
            lambda: ShapeBuilder.add_card(_fresh_slide(), cbox, bg_color=cast(ColorKey, "bad")),
        ),
        (
            "card_zero_border_width",
            lambda: ShapeBuilder.add_card(
                _fresh_slide(),
                cbox,
                bg_color="bg_light",
                border_color="border",
                border_width_pt=0.0,
            ),
        ),
        (
            "paragraph_stack_empty",
            lambda: ShapeBuilder.add_styled_paragraph_stack(_fresh_slide(), cbox, ()),
        ),
        ("table_empty_grid", lambda: ShapeBuilder.add_table(_fresh_slide(), cbox, ())),
        (
            "chart_empty_categories",
            lambda: ShapeBuilder.add_chart(
                _fresh_slide(),
                XL_CHART_TYPE.COLUMN_CLUSTERED,
                cbox,
                (),
                [("S", [1.0])],
                ("primary",),
            ),
        ),
        (
            "chart_pie_multiple_series",
            lambda: ShapeBuilder.add_chart(
                _fresh_slide(),
                XL_CHART_TYPE.PIE,
                cbox,
                ["A"],
                [("S1", [1.0]), ("S2", [2.0])],
                ("primary", "secondary"),
            ),
        ),
        ("observe_layout_non_callable", _probe_non_callable_observer),
        (
            "resolve_unknown_slide_layout",
            lambda: controller.resolve_slide_layout(
                controller.create_presentation(), "unknown_layout"
            ),
        ),
    )
    return [_raise_case(cid, ValueError, fn) for cid, fn in probes]


def _check_safetext_normalization() -> None:
    assert _OkPayload(title="  a\u2028b\u2029c\vd\fe\x85f\r\ng  ").title == "a b c d e f g"
    with pytest.raises(ValidationError):
        _OkPayload(title="\u2028 \u2029 \x85")


def _check_valid_custom_specs(base_spec: Mapping[str, Any]) -> ContractCase:
    def _check() -> None:
        min_len_spec = TemplateSpec(
            **{
                **base_spec,
                "payload_type": _MinLenSafePayload,
                "sample_payload": {"title": "12345"},
            }
        )
        assert min_len_spec.payload_type is _MinLenSafePayload
        const_spec = TemplateSpec(
            **{
                **base_spec,
                "payload_type": _ConstPayload,
                "sample_payload": {"tag": "fixed"},
                "supports_split": False,
            }
        )
        assert const_spec.secondary_mode_label is None

    return ("spec_valid_custom_min_len_and_literal", _check)


def _spec_reject_case(
    case_id: str, base_spec: Mapping[str, Any], overrides: Mapping[str, Any]
) -> ContractCase:
    return _raise_case(case_id, ValidationError, lambda: TemplateSpec(**{**base_spec, **overrides}))


def _check_missing_template_id_isolation() -> None:
    with pytest.raises(ValidationError) as exc_missing_tid:
        SlideDefinition.model_validate({"payload": {"title": "only_payload"}})
    assert all(err["type"] != "extra_forbidden" for err in exc_missing_tid.value.errors())


def _slide_reject_case(case_id: str, slide_data: Mapping[str, Any]) -> ContractCase:
    return _raise_case(case_id, ValidationError, lambda: SlideDefinition.model_validate(slide_data))


def _frozen_immutability_case(spec: TemplateSpec) -> ContractCase:
    def _check() -> None:
        for target_map in (get_template_registry(), spec.sample_payload):
            with pytest.raises(TypeError):
                cast(Any, target_map)["__probe__"] = "x"

    return ("frozen_registry_and_sample_immutability", _check)


def _build_model_and_split_contract_cases(
    spec: TemplateSpec, valid_slide: SlideDefinition
) -> list[ContractCase]:
    base_spec: dict[str, Any] = {
        "payload_type": _OkPayload,
        "description": "Probe",
        "summary_ja": "検証用ダミーテンプレート仕様",
        "sample_payload": {"title": "OK"},
    }
    spec_reject_overrides: tuple[tuple[str, dict[str, Any]], ...] = (
        ("spec_reject_raw_str", {"payload_type": _RawStrPayload, "sample_payload": {"raw": "x"}}),
        (
            "spec_reject_raw_constrained_str",
            {"payload_type": _RawConstrainedStrPayload, "sample_payload": {"raw": "x"}},
        ),
        (
            "spec_reject_tight_max_safetext",
            {"payload_type": _TightMaxSafePayload, "sample_payload": {"title": "x"}},
        ),
        (
            "spec_reject_non_strict_nested_model",
            {"payload_type": _NonStrictHolderPayload, "sample_payload": {"sub": {"x": "ok"}}},
        ),
        ("spec_reject_empty_base_payload", {"payload_type": BasePayload, "sample_payload": {}}),
        ("spec_reject_identical_secondary_sample", {"secondary_sample_payload": {"title": "OK"}}),
        (
            "spec_reject_non_split_without_mode_label",
            {"supports_split": False, "secondary_sample_payload": {"title": "Alt"}},
        ),
        ("spec_reject_english_only_summary_ja", {"summary_ja": "English Only"}),
        ("spec_reject_valid_in_invalid_samples", {"invalid_sample_payloads": [{"title": "OK"}]}),
    )
    split_tids = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
    base_split = {
        "template_id": split_tids[0],
        "payload": devtools.effective_secondary_payload(TEMPLATE_REGISTRY[split_tids[0]]),
        "right_template_id": split_tids[-1],
        "right_payload": devtools.effective_secondary_payload(TEMPLATE_REGISTRY[split_tids[-1]]),
    }
    bad_slides: tuple[tuple[str, dict[str, Any]], ...] = (
        ("slide_reject_extra_split_ratio", {**base_split, "split_ratio": 0.5}),
        (
            "slide_reject_unknown_template_id",
            {"template_id": "UNKNOWN-99", "payload": {"title": "OK"}},
        ),
        (
            "slide_reject_missing_right_payload",
            {k: v for k, v in base_split.items() if k != "right_payload"},
        ),
        (
            "slide_reject_missing_right_template_id",
            {k: v for k, v in base_split.items() if k != "right_template_id"},
        ),
    )
    return [
        ("safetext_line_break_normalization_and_whitespace_reject", _check_safetext_normalization),
        _check_valid_custom_specs(base_spec),
        *[_spec_reject_case(cid, base_spec, ov) for cid, ov in spec_reject_overrides],
        ("slide_missing_template_id_error_isolation", _check_missing_template_id_isolation),
        _raise_case(
            "deck_exceed_max_slides",
            ValidationError,
            lambda: PresentationDeck(slides=[valid_slide] * (MAX_SLIDES_PER_DECK + 1)),
        ),
        *[_slide_reject_case(cid, data) for cid, data in bad_slides],
        _frozen_immutability_case(spec),
    ]


def _bad_extra_case(case_id: str, extra: dict[str, Any]) -> ContractCase:
    def _check() -> None:
        bad_cls = type(
            "_BadExtra",
            (BasePayload,),
            {"__annotations__": {"t": SafeText}, "t": Field(default="x", json_schema_extra=extra)},
        )
        with pytest.raises(ValueError):
            devtools.extract_field_metadata(bad_cls)

    return (case_id, _check)


def _bad_catalog_case(case_id: str, bad_md: str) -> ContractCase:
    return _raise_case(
        case_id, ValueError, lambda: devtools.sync_markdown_catalog(bad_md, TEMPLATE_REGISTRY)
    )


def _check_missing_render_callable() -> None:
    controller.build_dynamic_dispatch_table.cache_clear()
    probe_spec = TemplateSpec(
        payload_type=_OkPayload,
        description="Dispatch Probe",
        summary_ja="ディスパッチ未実装検証用プローブ",
        sample_payload={"title": "OK"},
    )
    try:
        with pytest.MonkeyPatch.context() as mp:
            mp.setattr(controller, "get_template_registry", lambda: {"PROBE-01": probe_spec})
            with pytest.raises(ValueError, match="callable"):
                controller.build_dynamic_dispatch_table()
    finally:
        controller.build_dynamic_dispatch_table.cache_clear()


def _invalid_theme_case(case_id: str, inv_theme: str, valid_slide: SlideDefinition) -> ContractCase:
    def _check() -> None:
        with pytest.raises(ValidationError):
            PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [valid_slide]})
        bypassed = PresentationDeck.model_construct(theme_name=inv_theme, slides=[valid_slide])
        assert controller.generate_presentation(bypassed)[1]["master_loaded"] is False

    return (case_id, _check)


def _invalid_assets_env_case(valid_slide: SlideDefinition) -> ContractCase:
    def _check() -> None:
        with pytest.MonkeyPatch.context() as mp, pytest.raises(controller.MasterAssetError):
            mp.setenv("SLIDE_ENGINE_ASSETS_DIR", "x" * 5000)
            controller.generate_presentation(
                PresentationDeck(theme_name="any", slides=[valid_slide])
            )

    return ("controller_invalid_assets_dir_env", _check)


def _build_devtools_and_controller_contract_cases(
    rep_tid: str, spec: TemplateSpec, valid_slide: SlideDefinition
) -> list[ContractCase]:
    bad_extras: tuple[tuple[str, dict[str, Any]], ...] = (
        ("devtools_extra_unknown_key", {"unknown": 1}),
        ("devtools_extra_bool_quota", {"quota": (True, False)}),
        ("devtools_extra_inverted_quota", {"quota": (4, 6)}),
        ("devtools_extra_zero_quota", {"quota": (0, 0)}),
        ("devtools_extra_ratio_above_one", {"ratio_quota": 1.5}),
        ("devtools_extra_bool_ratio", {"ratio_quota": True}),
        ("devtools_extra_blank_rule_group", {"rule_group": "  "}),
    )
    bad_catalogs: tuple[tuple[str, str], ...] = (
        ("devtools_catalog_missing_markers", "no markers"),
        ("devtools_catalog_unclosed_marker", devtools.CATALOG_START_MARKER),
    )
    bad_themes: tuple[tuple[str, str], ...] = (
        ("theme_reject_parent_traversal", "../../../../etc/passwd"),
        ("theme_reject_absolute_path", "/app/assets/x"),
        ("theme_reject_relative_dotdot", "../blue"),
        ("theme_reject_forward_slash", "a/b"),
        ("theme_reject_backslash", "a\\b"),
        ("theme_reject_empty_string", ""),
    )
    tiny = Inches(0.1)
    wide = Inches(5.0)
    return [
        _raise_case(
            "devtools_reject_uncaptured_field_marker",
            RuntimeError,
            lambda: devtools.run_template_reverse_calculation(
                rep_tid,
                spec,
                False,
                {rep_tid: lambda _s, _p, _b: None},
                controller.create_presentation(),
            ),
        ),
        *[_bad_extra_case(cid, extra) for cid, extra in bad_extras],
        *[_bad_catalog_case(cid, md) for cid, md in bad_catalogs],
        _raise_case(
            "devtools_stack_height_overflow",
            ValueError,
            lambda: devtools.calculate_stack_limits(
                BoundingBox(Length(0), Length(0), wide, tiny),
                [ParagraphSpec("A", max_lines=2)],
                rep_tid,
                "single",
                {},
                {},
            ),
        ),
        ("controller_reject_missing_render_callable", _check_missing_render_callable),
        _raise_case(
            "controller_reject_empty_deck",
            ValueError,
            lambda: controller.generate_presentation(PresentationDeck.model_construct(slides=[])),
        ),
        *[_invalid_theme_case(cid, theme, valid_slide) for cid, theme in bad_themes],
        _invalid_assets_env_case(valid_slide),
    ]


def _build_foundation_contract_cases() -> tuple[ContractCase, ...]:
    rep_tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
    valid_slide = SlideDefinition.model_validate(
        {"template_id": rep_tid, "payload": spec.sample_payload}
    )
    return (
        *_build_core_base_contract_cases(),
        *_build_model_and_split_contract_cases(spec, valid_slide),
        *_build_devtools_and_controller_contract_cases(rep_tid, spec, valid_slide),
    )


_FOUNDATION_CONTRACT_CASES: Final[tuple[ContractCase, ...]] = _build_foundation_contract_cases()


def _inject_bad_number(
    sample: Mapping[str, Any],
    model_cls: type[BasePayload],
    bad_val: Any,
    num_targets: tuple[type, ...],
) -> dict[str, Any] | None:
    base: dict[str, Any] = thaw_data(sample)
    cand = _map_numbers(base, model_cls, lambda _v: bad_val, num_targets)
    return cand if cand != base else None


def _assert_plugin_dual_validation(tid: str, spec: TemplateSpec) -> None:
    model_cls = spec.payload_type
    invalid_payloads: list[dict[str, Any]] = [
        {**spec.sample_payload, "__extra__": "invalid"},
        _mutate_strings(spec.sample_payload, model_cls, MAX_TEXT_LEN + 1),
        *(
            {k: v for k, v in spec.sample_payload.items() if k != req}
            for req, finfo in model_cls.model_fields.items()
            if finfo.is_required() and req in spec.sample_payload
        ),
    ]
    if any(m.ascii_only for m in devtools.extract_field_metadata(model_cls).values()):
        invalid_payloads.append(_mutate_strings(spec.sample_payload, model_cls, 1, ascii_fill="全"))
    for bad_val, num_targets in (
        (True, (int, float)),
        (float("nan"), (float,)),
        (float("inf"), (float,)),
    ):
        if mutated := _inject_bad_number(spec.sample_payload, model_cls, bad_val, num_targets):
            invalid_payloads.append(mutated)

    for bad_p in invalid_payloads:
        with pytest.raises(ValidationError):
            model_cls.model_validate(bad_p)

    bad_slides: list[dict[str, Any]] = []
    if not spec.renders_header:
        bad_slides.extend(
            {"template_id": tid, "payload": spec.sample_payload, hdr: "H"}
            for hdr in ("title", "subtitle", "lead_text")
        )
    if not spec.supports_split:
        s_tid = next(k for k, v in TEMPLATE_REGISTRY.items() if v.supports_split)
        s_p = devtools.effective_secondary_payload(TEMPLATE_REGISTRY[s_tid])
        pair = ((tid, spec.sample_payload), (s_tid, s_p))
        bad_slides.extend(
            {"template_id": lid, "payload": lp, "right_template_id": rid, "right_payload": rp}
            for (lid, lp), (rid, rp) in (pair, pair[::-1])
        )
    for bad_s in bad_slides:
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(bad_s)

    assert model_cls.model_validate(_mutate_strings(spec.sample_payload, model_cls, MAX_TEXT_LEN))
    assert model_cls.model_validate(_strip_optionals(spec.sample_payload, model_cls))


def _assert_valid_master_and_layouts(deck: PresentationDeck, tmp_path: Path) -> None:
    master_prs = Presentation()
    master_prs.slides.add_slide(master_prs.slide_layouts[0])
    master_prs.save(str(tmp_path / "valid_master.pptx"))
    layout_by_type = {
        s: controller.resolve_slide_layout(master_prs, s).name
        for s in controller.LAYOUT_NAME_TARGETS
    }
    assert "blank" in layout_by_type["body"].lower()
    assert all(
        any(t in layout_by_type[s].lower() for t in ts)
        for s, ts in controller.LAYOUT_NAME_TARGETS.items()
    )
    master_out, summary = controller.generate_presentation(
        deck.model_copy(update={"theme_name": "valid_master"})
    )
    assert summary["master_loaded"] is True
    assert len(master_out.slides) == len(deck.slides)
    for s_def, s_out in zip(deck.slides, master_out.slides, strict=True):
        exp_type = TEMPLATE_REGISTRY[s_def.template_id].layout_type
        assert s_out.slide_layout.name == layout_by_type[exp_type]


# ======================================================================
# Essential System Invariant & Contract Test Suite (6 Universal Domains)
# ======================================================================


class TestSlideEngineInvariants:
    """Essential, universally quantified invariant and contract test suite for Slide Engine."""

    def test_architecture_dag_and_universal_purity(self) -> None:
        """Verify 4-layer DAG, disguise-syntax prohibition, zero CORE-XX leakage, and bijection."""
        dispatch_table = controller.build_dynamic_dispatch_table()
        expected_tids = {
            f"CORE-{p.stem.removeprefix('render_core_').upper()}"
            for p in PKG_DIR.glob("render_core_*.py")
        }
        assert set(TEMPLATE_REGISTRY.keys()) == set(dispatch_table.keys()) == expected_tids
        assert expected_tids
        assert set(SlideMaster.COLORS.keys()) == set(get_args(ColorKey.__value__))
        assert set(controller.LAYOUT_NAME_TARGETS.keys()) == {
            *get_args(SlideLayoutType.__value__),
            "blank",
        }

        src_files = sorted(PKG_DIR.glob("*.py"))
        for py_file in src_files:
            is_plugin = py_file.stem.startswith("render_core_")
            allowed = (
                PLUGIN_ALLOWED_IMPORTS
                if is_plugin
                else ALLOWED_DAG_IMPORTS.get(py_file.stem, frozenset())
            )
            tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
            for target_mod, imported_names in _extract_internal_imports(tree):
                if target_mod == "importlib" and not is_plugin:
                    continue
                assert target_mod in allowed, f"DAG violation in {py_file.name}: {target_mod}"
                if is_plugin and target_mod == "models":
                    assert not FORBIDDEN_MODEL_CONSTS.intersection(imported_names)
            if not is_plugin:
                assert not _find_hardcoded_tids(tree), f"Hardcoded CORE-XX in {py_file.name}"

        _assert_test_suite_universal_purity(TESTS_DIR)
        _assert_no_disguise_syntax([*src_files, *sorted(TESTS_DIR.glob("*.py"))])
        assert len({cid for cid, _ in _FOUNDATION_CONTRACT_CASES}) == len(
            _FOUNDATION_CONTRACT_CASES
        )

    @pytest.mark.parametrize(
        ("case_id", "check_fn"),
        _FOUNDATION_CONTRACT_CASES,
        ids=[cid for cid, _ in _FOUNDATION_CONTRACT_CASES],
    )
    def test_foundation_fail_fast_contracts(
        self, case_id: str, check_fn: Callable[[], None]
    ) -> None:
        """Verify declarative fail-fast boundary contracts across core_base, models, devtools, and controller."""
        assert case_id
        check_fn()

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_dual_validation_invariants(self, tid: str) -> None:
        """Verify structural error rejection, 1000-char passthrough, and optional stripping per plugin."""
        _assert_plugin_dual_validation(tid, TEMPLATE_REGISTRY[tid])

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_geometry_and_typography_invariants(self, tid: str) -> None:
        """Verify 1 EMU containment, 2D non-overlap (with header & offset pane), and font invariance."""
        spec = TEMPLATE_REGISTRY[tid]
        render_fn = controller.build_dynamic_dispatch_table()[tid]
        prs = controller.create_presentation()
        canvas = BoundingBox(
            Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT
        )
        body_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)[1]

        if spec.renders_header:
            full_slide = controller.add_clean_slide(prs, spec.layout_type)
            body_box = controller.render_standard_header(
                full_slide, "標題", "SUBTITLE", "要約リード文"
            )
            render_fn(full_slide, spec.payload_type.model_validate(spec.sample_payload), body_box)
            _assert_shapes_geometry(list(full_slide.shapes), canvas, tid, "full_slide")

        sec_box = body_lead.split_horizontal()[1] if spec.supports_split else body_lead
        configs = (
            ("single", SlideMaster.CONTENT_BOX, False),
            ("secondary", sec_box, devtools.resolve_secondary_variant(spec) != "none"),
        )
        fonts_by_mode: dict[str, set[Length]] = {}
        rendered_payloads: list[BasePayload] = []

        for mode_name, box, is_sec in configs:
            sizes_by_mut: dict[str, list[Length]] = {}
            has_chart = False
            for mut_name, payload in _build_mutations(spec, is_secondary=is_sec).items():
                slide = controller.add_clean_slide(prs)
                render_fn(slide, payload, box)
                rendered_payloads.append(payload)
                shapes = list(slide.shapes)
                ctx = f"{mode_name}:{mut_name}"
                _assert_shapes_geometry(shapes, box, tid, ctx)
                sizes_by_mut[mut_name] = _extract_slide_typography(shapes, tid, ctx)
                has_chart = has_chart or any(s.has_chart for s in shapes)

            assert sizes_by_mut["1_char"] == sizes_by_mut["300_chars"], f"Font drift in {tid}"
            if not has_chart:
                assert sizes_by_mut["1_char"]
                fonts_by_mode[mode_name] = set(sizes_by_mut["standard"])

        for k, finfo in spec.payload_type.model_fields.items():
            if choices := set(extract_literal_choices(finfo.annotation)):
                assert choices <= {getattr(p, k) for p in rendered_payloads}, tid

        if "single" in fonts_by_mode and "secondary" in fonts_by_mode:
            assert max(fonts_by_mode["secondary"]) <= max(fonts_by_mode["single"])
            assert min(fonts_by_mode["secondary"]) <= min(fonts_by_mode["single"])

    def test_reverse_calculation_and_zero_drift_invariants(self) -> None:
        """Verify reverse-calculated bounds, stack budget conservation, split monotonicity, and sync."""
        all_rules = devtools.collect_all_rules(TEMPLATE_REGISTRY)
        metas_by_tid = {
            tid: devtools.extract_field_metadata(spec.payload_type)
            for tid, spec in TEMPLATE_REGISTRY.items()
        }
        metas_by_tid["CORE-COMMON"] = devtools.extract_field_metadata(SlideDefinition)

        for lim in all_rules:
            assert lim.font_pt in SlideMaster.ALLOWED_FONT_PTS
            meta = metas_by_tid[lim.template_id].get(lim.field_path)
            if meta is not None and meta.ascii_only:
                assert lim.ascii_only
            if meta is not None and meta.quota is not None:
                assert meta.quota[1] <= lim.rec_chars <= lim.max_chars <= meta.quota[0]
            elif meta is None or meta.ratio_quota is None:
                assert MIN_USABILITY_REC_CHARS <= lim.rec_chars <= lim.max_chars
            else:
                assert 1 <= lim.rec_chars <= lim.max_chars

        dispatch_table = controller.build_dynamic_dispatch_table()
        prs = controller.create_presentation()
        for tid, spec in TEMPLATE_REGISTRY.items():
            payload_obj = spec.payload_type.model_validate(
                devtools.create_marked_payload(tid, False)
            )
            base_box = SlideMaster.get_body_box_with_lead(spec.renders_header)[1]
            full_map = _capture_and_verify_stack_budgets(
                prs, dispatch_table[tid], payload_obj, base_box, tid, "single"
            )
            if spec.supports_split:
                split_map = _capture_and_verify_stack_budgets(
                    prs,
                    dispatch_table[tid],
                    payload_obj,
                    base_box.split_horizontal(0.5)[0],
                    tid,
                    "secondary",
                )
                for fpath, slim in split_map.items():
                    flim = full_map[fpath]
                    assert slim.max_chars <= flim.max_chars and slim.rec_chars <= flim.rec_chars

        assert devtools.main(["--check"]) == 0
        _assert_deck_coverage(devtools.build_sample_deck(TEMPLATE_REGISTRY))
        _assert_deck_coverage(devtools.build_visual_audit_deck(all_rules), verify_render=True)

    def test_cli_pipeline_and_fail_closed_exit_codes(
        self,
        monkeypatch: pytest.MonkeyPatch,
        tmp_path: Path,
    ) -> None:
        """Verify STDIN->STDOUT binary pipe purity, OpenXML reloadability, and exit codes (0, 1, 2, 3)."""
        raw_json = SAMPLE_DECK_PATH.read_bytes()
        deck = PresentationDeck.model_validate_json(raw_json)
        assert PresentationDeck.model_validate_json(deck.model_dump_json()) == deck

        in_buf = io.BytesIO(raw_json)
        out_buf = io.BytesIO()
        err_buf = io.BytesIO()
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
        _assert_valid_master_and_layouts(deck, tmp_path)
        corrupt_deck_obj = min_deck.model_copy(update={"theme_name": "test_corrupt_theme"})
        with pytest.raises(controller.MasterAssetError):
            controller.generate_presentation(corrupt_deck_obj)

        bad_json = tmp_path / "corrupt.json"
        bad_json.write_text("{ invalid json }", encoding="utf-8")
        corrupt_deck = tmp_path / "corrupt_theme.json"
        corrupt_deck.write_text(corrupt_deck_obj.model_dump_json(), encoding="utf-8")
        out_file = tmp_path / "out.pptx"
        for in_p, out_p, expected_code in (
            (bad_json, out_file, CLI_EXIT_VALIDATION_ERROR),
            (tmp_path / "missing.json", out_file, CLI_EXIT_IO_ERROR),
            (SAMPLE_DECK_PATH, tmp_path / "no_dir" / "nested" / "out.pptx", CLI_EXIT_IO_ERROR),
            (corrupt_deck, out_file, CLI_EXIT_IO_ERROR),
        ):
            monkeypatch.setattr(sys, "argv", ["slide-engine", "-i", str(in_p), "-o", str(out_p)])
            with pytest.raises(SystemExit) as exc_cli:
                main()
            assert exc_cli.value.code == expected_code

        monkeypatch.setattr(
            "slide_engine.__main__.generate_presentation",
            lambda _deck: (_ for _ in ()).throw(RuntimeError("engine boom")),
        )
        monkeypatch.setattr(
            sys, "argv", ["slide-engine", "-i", str(SAMPLE_DECK_PATH), "-o", str(out_file)]
        )
        with pytest.raises(SystemExit) as exc_eng:
            main()
        assert exc_eng.value.code == CLI_EXIT_ENGINE_ERROR

"""Essential invariant test suite for Slide Engine.

Verifies only non-1-to-1, universally quantified, mutation-resistant system invariants:
1. Architecture & DAG Invariants: 4-layer import DAG, zero hardcoded template IDs in core/tests,
   zero private/plugin coupling in tests, and bijective plugin discovery.
2. Fail-Fast Contract & Dual Validation Invariants: Immediate rejection of invalid primitives,
   tokens, specs, metadata, uncaptured markers, and structural errors; passthrough of 1000-char text.
3. Physical Geometry & Metamorphic Typography Invariants: 1 EMU containment, 2D non-overlap (with
   headers and offset split panes), token-only typography, and 1-char vs 300-char font invariance.
4. Reverse Calculation Budget, Monotonicity & Zero-Drift Invariants: Multi-marker stack budget
   conservation, split width monotonicity, and zero-drift across derived artifacts and audit decks.
5. CLI Binary Pipe & Fail-Closed Exit Codes: STDIN->STDOUT binary stream purity, OpenXML
   reloadability, STDERR JSON telemetry, and deterministic exit codes (0, 1, 2, 3).
"""

from __future__ import annotations

import ast
import contextlib
import io
import json
import re
import sys
import types
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import replace
from pathlib import Path
from types import MappingProxyType
from typing import (
    TYPE_CHECKING,
    Annotated,
    Any,
    Final,
    Literal,
    TypeAliasType,
    Union,
    get_args,
    get_origin,
)

import pytest
from pptx import Presentation
from pptx.util import Inches, Length, Pt
from pydantic import Field, ValidationError

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    SlideMaster,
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
    TemplateSpec,
    get_template_registry,
    thaw_data,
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
EXPECTED_TEST_COUNT: Final[int] = 5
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
MAX_LOC_DEFAULT_PLUGIN: Final[int] = 145
LOC_BUDGETS: Final[Mapping[str, int]] = {
    "core_base.py": 540,
    "models.py": 250,
    "controller.py": 210,
    "devtools.py": 880,
    "__main__.py": 95,
    "__init__.py": 15,
    "render_core_80.py": 215,
    "test_engine.py": 1050,
}
CONST_NAME_RE: Final[re.Pattern[str]] = re.compile(r"^_?[A-Z][A-Z0-9_]*$")
SKIP_DECORATORS: Final[frozenset[str]] = frozenset({"model_validator", "field_validator"})
DEAD_DEFAULT_ALLOWLIST: Final[frozenset[tuple[str, str, str]]] = frozenset(
    {("devtools", "main", "argv")}
)


# ======================================================================
# Generic Schema-Driven Payload Mutators (Zero-Touch)
# ======================================================================


def _iter_type_targets(ann: Any) -> Iterator[Any]:
    if isinstance(ann, TypeAliasType):
        yield from _iter_type_targets(ann.__value__)
    elif (origin := get_origin(ann)) is Annotated and (args := get_args(ann)):
        yield from _iter_type_targets(args[0])
    elif origin in (types.UnionType, Union, list, Sequence, tuple, set):
        for arg in get_args(ann):
            if arg is not type(None):
                yield from _iter_type_targets(arg)
    else:
        yield ann


def _unwrap_model(ann: Any) -> type[BasePayload] | None:
    return next(
        (t for t in _iter_type_targets(ann) if isinstance(t, type) and issubclass(t, BasePayload)),
        None,
    )


def _is_total_step(item: Any) -> bool:
    return bool(
        isinstance(item, Mapping)
        and isinstance(item.get("is_total"), bool)
        and isinstance(item.get("value"), (int, float))
        and not isinstance(item.get("value"), bool)
    )


def _reconcile_cumulative_totals(data: Any) -> Any:
    if isinstance(data, Mapping):
        return {k: _reconcile_cumulative_totals(v) for k, v in data.items()}
    if not isinstance(data, list):
        return data
    if data and all(_is_total_step(x) for x in data):
        running, out = 0.0, []
        for idx, item in enumerate(data):
            val = running if idx > 0 and item["is_total"] else float(item["value"])
            out.append({**item, "value": val})
            running = val if item["is_total"] else running + val
        return out
    return [_reconcile_cumulative_totals(x) for x in data]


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
        sub_cls = _unwrap_model(finfo.annotation) if finfo else None
        if finfo is not None and any(t in targets for t in _iter_type_targets(finfo.annotation)):
            out[k] = (
                [fn(x) for x in v]
                if isinstance(v, (list, tuple))
                else (None if v is None else fn(v))
            )
        elif sub_cls is not None:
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


def _shrink_lists_to_min(data: Any, model_cls: type[BasePayload] | None, finfo: Any = None) -> Any:
    if isinstance(data, Mapping):
        out: dict[str, Any] = {}
        for k, v in data.items():
            sub_f = model_cls.model_fields.get(k) if model_cls else None
            sub_c = _unwrap_model(sub_f.annotation) if sub_f else None
            out[k] = _shrink_lists_to_min(v, sub_c, sub_f)
        return out
    if isinstance(data, (list, tuple)):
        min_len = max(
            (m.min_length for m in (finfo.metadata if finfo else ()) if hasattr(m, "min_length")),
            default=1,
        )
        return [_shrink_lists_to_min(x, model_cls) for x in data[:min_len]]
    return data


def _literal_choices(annotation: Any) -> tuple[Any, ...]:
    return tuple(
        v for t in _iter_type_targets(annotation) if get_origin(t) is Literal for v in get_args(t)
    )


def _iter_literal_variants(
    data: Mapping[str, Any], model_cls: type[BasePayload]
) -> Iterator[tuple[str, dict[str, Any]]]:
    for k, finfo in model_cls.model_fields.items():
        if k not in data:
            continue
        for choice in _literal_choices(finfo.annotation):
            if choice != data[k]:
                yield f"{k}_{choice}", {**data, k: choice}
        if (sub := _unwrap_model(finfo.annotation)) and isinstance(data[k], Mapping):
            for name, sub_dict in _iter_literal_variants(data[k], sub):
                yield f"{k}.{name}", {**data, k: sub_dict}


def _strip_optionals(data: Any, model_cls: type[BasePayload]) -> Any:
    if not isinstance(data, Mapping):
        return thaw_data(data)
    res: dict[str, Any] = thaw_data(data)
    for k, v in list(res.items()):
        if (f := model_cls.model_fields.get(k)) and (sub := _unwrap_model(f.annotation)):
            res[k] = (
                _strip_optionals(v, sub)
                if isinstance(v, Mapping)
                else ([_strip_optionals(x, sub) for x in v] if isinstance(v, list) else v)
            )
        with contextlib.suppress(ValidationError):
            model_cls.model_validate({**res, k: None})
            res[k] = None
    return res


# ======================================================================
# 1. Architecture & Test Purity Helpers
# ======================================================================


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
            mod, names = node.module or "", [a.name for a in node.names]
            if mod.startswith("slide_engine."):
                imports.append((mod.removeprefix("slide_engine."), names))
            elif mod == "slide_engine" or node.level > 0:
                imports.extend((mod if (node.level > 0 and mod) else n, [n]) for n in names)
            elif mod.startswith("importlib"):
                imports.append(("importlib", names))
    return imports


def _find_hardcoded_tids(tree: ast.AST) -> list[tuple[int, str]]:
    return [
        (getattr(n, "lineno", 0), n.value)
        for n in ast.walk(tree)
        if isinstance(n, ast.Constant)
        and isinstance(n.value, str)
        and FORBIDDEN_TID_RE.match(n.value) is not None
    ]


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


def _node_name(node: ast.AST | None) -> str | None:
    if isinstance(node, ast.Name):
        return node.id
    if isinstance(node, ast.Attribute):
        return node.attr
    return _node_name(node.func) if isinstance(node, ast.Call) else None


def _is_skipped_method(node: ast.FunctionDef | ast.AsyncFunctionDef) -> bool:
    is_dunder = node.name.startswith("__") and node.name.endswith("__")
    return is_dunder or any(_node_name(d) in SKIP_DECORATORS for d in node.decorator_list)


def _assign_target(stmt: ast.stmt) -> str | None:
    if isinstance(stmt, ast.AnnAssign):
        return _node_name(stmt.target)
    return (
        _node_name(stmt.targets[0])
        if isinstance(stmt, ast.Assign) and len(stmt.targets) == 1
        else None
    )


def _iter_non_color_nodes(
    node: ast.AST, hidden: frozenset[str] = frozenset()
) -> Iterator[tuple[ast.AST, frozenset[str]]]:
    if (isinstance(node, ast.TypeAlias) and node.name.id == "ColorKey") or (
        isinstance(node, (ast.Assign, ast.AnnAssign)) and _assign_target(node) == "COLORS"
    ):
        return
    if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef, ast.TypeAlias)):
        hidden = hidden | {node.name.id if isinstance(node, ast.TypeAlias) else node.name}
    yield node, hidden
    for child in ast.iter_child_nodes(node):
        yield from _iter_non_color_nodes(child, hidden)


def _collect_src_references(trees: Mapping[str, ast.Module]) -> tuple[set[str], set[str]]:
    idents: set[str] = set()
    strings: set[str] = set()
    for mod, tree in trees.items():
        for node, hidden in _iter_non_color_nodes(tree):
            if (
                isinstance(node, (ast.Name, ast.Attribute))
                and isinstance(node.ctx, ast.Load)
                and (sym := node.id if isinstance(node, ast.Name) else node.attr) not in hidden
            ):
                idents.add(sym)
            elif isinstance(node, ast.Constant) and isinstance(node.value, str):
                strings.add(node.value)
            elif mod == "__init__" and isinstance(node, ast.ImportFrom):
                idents.update(a.name for a in node.names)
    return idents, strings


def _collect_class_symbols(mod: str, cls: ast.ClassDef) -> list[tuple[str, str, bool]]:
    syms: list[tuple[str, str, bool]] = [(f"{mod}.{cls.name}", cls.name, False)]
    for m in cls.body:
        if isinstance(m, (ast.FunctionDef, ast.AsyncFunctionDef)) and not _is_skipped_method(m):
            syms.append((f"{mod}.{cls.name}.{m.name}", m.name, False))
        elif mod == "core_base" and cls.name == "SlideMaster" and (name := _assign_target(m)):
            if name.startswith("FONT_PT_"):
                syms.append((f"SlideMaster.{name}", name, False))
            elif name == "COLORS" and (
                d := next((x for x in ast.walk(m) if isinstance(x, ast.Dict)), None)
            ):
                for k in d.keys:
                    if isinstance(k, ast.Constant) and isinstance(k.value, str):
                        syms.append((f"SlideMaster.COLORS[{k.value!r}]", k.value, True))
    return syms


def _assert_no_dead_src_symbols(trees: Mapping[str, ast.Module]) -> None:
    idents, strings = _collect_src_references(trees)
    defs: list[tuple[str, str, bool]] = []
    for mod, tree in trees.items():
        for stmt in tree.body:
            if isinstance(stmt, ast.ClassDef):
                defs.extend(_collect_class_symbols(mod, stmt))
            elif isinstance(stmt, (ast.FunctionDef, ast.AsyncFunctionDef)) and not (
                mod.startswith("render_core_") and stmt.name == mod
            ):
                defs.append((f"{mod}.{stmt.name}", stmt.name, False))
            elif isinstance(stmt, ast.TypeAlias):
                defs.append((f"{mod}.{stmt.name.id}", stmt.name.id, False))
            elif (
                (name := _assign_target(stmt))
                and CONST_NAME_RE.match(name)
                and name != "SPEC"
                and not name.startswith("__")
            ):
                defs.append((f"{mod}.{name}", name, False))
    dead = [q for q, key, is_str in defs if key not in (strings if is_str else idents)]
    assert not dead, f"Dead symbols/tokens in src/: {dead}"


def _collect_src_calls(
    trees: Mapping[str, ast.Module],
) -> dict[str, list[tuple[int, set[str]]] | None]:
    calls: dict[str, list[tuple[int, set[str]]] | None] = {}
    for tree in trees.values():
        for node in ast.walk(tree):
            if not isinstance(node, ast.Call) or (callee := _node_name(node.func)) is None:
                continue
            if any(isinstance(a, ast.Starred) for a in node.args) or any(
                kw.arg is None for kw in node.keywords
            ):
                calls[callee] = None
            elif (bucket := calls.setdefault(callee, [])) is not None:
                bucket.append((len(node.args), {kw.arg for kw in node.keywords if kw.arg}))
    return calls


def _check_fn_defaults(
    mod: str,
    fn: ast.FunctionDef | ast.AsyncFunctionDef,
    *,
    is_bound: bool,
    calls_by_name: Mapping[str, list[tuple[int, set[str]]] | None],
) -> list[str]:
    if (fn_calls := calls_by_name.get(fn.name, [])) is None:
        return []
    pos = [a.arg for a in fn.args.posonlyargs + fn.args.args]
    offset = 1 if is_bound and pos else 0
    params: list[tuple[str, int | None]] = [
        (pos[i], i - offset) for i in range(max(len(pos) - len(fn.args.defaults), offset), len(pos))
    ]
    params.extend(
        (a.arg, None)
        for a, d in zip(fn.args.kwonlyargs, fn.args.kw_defaults, strict=True)
        if d is not None
    )
    bad: list[str] = []
    for param, pos_idx in params:
        if (mod, fn.name, param) in DEAD_DEFAULT_ALLOWLIST:
            continue
        passed = sum(
            1
            for n_pos, kws in fn_calls
            if param in kws or (pos_idx is not None and n_pos > pos_idx)
        )
        if passed in (0, len(fn_calls)):
            kind = "never passed" if passed == 0 else "always passed (dead default)"
            bad.append(f"{mod}.{fn.name}({param}=...): {kind} in src/")
    return bad


def _assert_no_dead_default_args(trees: Mapping[str, ast.Module]) -> None:
    calls = _collect_src_calls(trees)
    dead: list[str] = []
    for mod, tree in trees.items():
        for stmt in tree.body:
            if isinstance(stmt, (ast.FunctionDef, ast.AsyncFunctionDef)):
                dead.extend(_check_fn_defaults(mod, stmt, is_bound=False, calls_by_name=calls))
            elif isinstance(stmt, ast.ClassDef):
                for m in stmt.body:
                    if isinstance(
                        m, (ast.FunctionDef, ast.AsyncFunctionDef)
                    ) and not _is_skipped_method(m):
                        is_bound = not any(
                            _node_name(d) == "staticmethod" for d in m.decorator_list
                        )
                        dead.extend(
                            _check_fn_defaults(mod, m, is_bound=is_bound, calls_by_name=calls)
                        )
    assert not dead, f"Dead default argument(s) in src/: {dead}"


def _assert_loc_budgets(src_files: Sequence[Path]) -> None:
    overages: list[str] = []
    for path in [*src_files, TESTS_DIR / "test_engine.py"]:
        is_plugin = path.stem.startswith("render_core_")
        budget = (
            LOC_BUDGETS.get(path.name, MAX_LOC_DEFAULT_PLUGIN)
            if is_plugin
            else LOC_BUDGETS[path.name]
        )
        loc = len(path.read_text(encoding="utf-8").splitlines())
        if loc > budget:
            overages.append(f"{path.name}: {loc} > {budget}")
    assert not overages, f"LOC budget exceeded: {overages}"


# ======================================================================
# 2. Physical Geometry, Typography & Reverse-Calc Helpers
# ======================================================================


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


def _contains(outer: Any, inner: Any) -> bool:
    return bool(
        outer.left - EMU_TOL <= inner.left
        and inner.left + inner.width <= outer.left + outer.width + EMU_TOL
        and outer.top - EMU_TOL <= inner.top
        and inner.top + inner.height <= outer.top + outer.height + EMU_TOL
    )


def _assert_shapes_geometry(
    shapes: Sequence[Any], container: BoundingBox, tid: str, ctx: str
) -> None:
    for idx, s in enumerate(shapes):
        assert _contains(container, s), f"Overhang in {tid} ({ctx}):{idx}"

    text_shapes = [
        s for s in shapes if getattr(s, "has_text_frame", False) and s.text_frame.text.strip()
    ]
    data_shapes = [
        s for s in shapes if getattr(s, "has_table", False) or getattr(s, "has_chart", False)
    ]
    bg_shapes = [s for s in shapes if s not in text_shapes and s not in data_shapes]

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


def _build_mutations(spec: TemplateSpec, is_secondary: bool) -> dict[str, BasePayload]:
    base = thaw_data(
        (spec.secondary_sample_payload or spec.sample_payload)
        if is_secondary
        else spec.sample_payload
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
    for name, seq in (("num_zero", (0.0,)), ("num_mixed_neg", (-100.0, 50.0, 0.0, 0.01, 100.0))):
        it = iter(seq * 100)

        def _next_num(_: Any, seq_it: Iterator[float] = it) -> float:
            return next(seq_it)

        if (cand := _map_numbers(base, cls, _next_num)) != base:
            muts[name] = cls.model_validate(_reconcile_cumulative_totals(cand))
    for pfx, src in [("std", base), *([("min", min_base)] if has_min else [])]:
        for name, cand in _iter_literal_variants(src, cls):
            with contextlib.suppress(ValidationError):
                muts[f"{pfx}_{name}"] = cls.model_validate(cand)
    return muts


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
    captured: list[devtools.FieldLimit] = []

    def _hook(b: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        def _calc(
            s: Sequence[ParagraphSpec], m: dict[str, devtools.FieldMeta] = metas
        ) -> list[devtools.FieldLimit]:
            return devtools.calculate_stack_limits(b, s, tid, mode, m, {})

        active = [s for s in specs if s.text and s.text.strip()]
        captured.extend(_calc(active))
        for idx in range(len(active)):
            only_this = _calc(
                [x if i == idx else replace(x, text="x") for i, x in enumerate(active)]
            )
            if len(only_this) >= MIN_DENSE_COUNT:
                solo_specs = [
                    replace(x, text="__FIELD:__solo____" if i == idx else "x")
                    for i, x in enumerate(active)
                ]
                solo = _calc(solo_specs, {"__solo__": devtools.FieldMeta("__solo__")})[0]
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
        if spec.secondary_sample_payload is not None and not spec.supports_split:
            assert single_counts.get(tid, 0) >= MIN_DENSE_COUNT
    if verify_render:
        prs, _ = controller.generate_presentation(deck)
        assert len(prs.slides) == len(deck.slides)


def _assert_fail_fast_contract_guards() -> None:
    """Verify fail-fast rejection across primitives, TemplateSpec, devtools, and deck bounds."""

    class _OkPayload(BasePayload):
        title: SafeText = Field(description="タイトル")

    class _RawStrPayload(BasePayload):
        raw: str = Field(default="x")

    assert _OkPayload(title="  a\u2028b\u2029c\vd\fe\x85f\r\ng  ").title == "a b c d e f g"
    with pytest.raises(ValidationError):
        _OkPayload(title="\u2028 \u2029 \x85")

    base_spec: dict[str, Any] = {
        "payload_type": _OkPayload,
        "description": "Probe",
        "summary_ja": "検証用ダミーテンプレート仕様",
        "sample_payload": {"title": "OK"},
    }
    rep_tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
    valid_slide = SlideDefinition.model_validate(
        {"template_id": rep_tid, "payload": spec.sample_payload}
    )
    split_tids = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
    s0, s1 = TEMPLATE_REGISTRY[split_tids[0]], TEMPLATE_REGISTRY[split_tids[-1]]
    base_split = {
        "template_id": split_tids[0],
        "payload": s0.secondary_sample_payload or s0.sample_payload,
        "right_template_id": split_tids[-1],
        "right_payload": s1.secondary_sample_payload or s1.sample_payload,
    }

    cbox = SlideMaster.CONTENT_BOX
    for fn in (
        lambda: BoundingBox(Length(0), Length(0), Length(0), Length(100)),
        lambda: BoundingBox(Inches(cbox.left), Length(0), Inches(1), Inches(1)),
        lambda: ParagraphSpec("x", font_pt=11.5),
        lambda: ParagraphSpec("x", font_family="Comic Sans MS"),
        lambda: ParagraphSpec("x", max_lines=0),
    ):
        with pytest.raises(ValueError):
            fn()
    with pytest.MonkeyPatch.context() as mp, pytest.raises(RuntimeError):
        mp.setattr(
            devtools, "build_dynamic_dispatch_table", lambda: {rep_tid: lambda _s, _p, _b: None}
        )
        devtools.collect_all_rules({rep_tid: spec})
    with pytest.raises(ValidationError):
        PresentationDeck(slides=[valid_slide] * (MAX_SLIDES_PER_DECK + 1))

    for spec_kw in (
        {"payload_type": _RawStrPayload, "sample_payload": {"raw": "x"}},
        {"summary_ja": "English Only"},
        {"invalid_sample_payloads": [{"title": "OK"}]},
    ):
        with pytest.raises(ValidationError):
            TemplateSpec(**{**base_spec, **spec_kw})

    for bad_split in (
        *({**base_split, "split_ratio": r} for r in (0.49, 0.51, float("nan"), float("inf"))),
        *(
            {k: v for k, v in base_split.items() if k != omit}
            for omit in ("right_payload", "right_template_id")
        ),
    ):
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(bad_split)

    bad_extras: tuple[dict[str, Any], ...] = (
        {"unknown": 1},
        {"quota": (True, False)},
        {"quota": (4, 6)},
        {"quota": (0, 0)},
        {"ratio_quota": 1.5},
        {"rule_group": "  "},
    )
    for extra in bad_extras:
        bad_cls = type(
            "_BadExtra",
            (BasePayload,),
            {"__annotations__": {"t": SafeText}, "t": Field(default="x", json_schema_extra=extra)},
        )
        with pytest.raises(ValueError):
            devtools.extract_field_metadata(bad_cls)

    for inv_theme in ("../../../../etc/passwd", "/app/assets/x", "../blue", "a/b", "a\\b", ""):
        with pytest.raises(ValidationError):
            PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [valid_slide]})

    assert isinstance(get_template_registry(), MappingProxyType)
    assert isinstance(spec.sample_payload, MappingProxyType)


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
        changed = False

        def _inject(_: Any, val: Any = bad_val) -> Any:
            nonlocal changed
            changed = True
            return val

        mutated = _map_numbers(spec.sample_payload, model_cls, _inject, num_targets)
        if changed:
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
        s_spec = TEMPLATE_REGISTRY[s_tid]
        s_p = s_spec.secondary_sample_payload or s_spec.sample_payload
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
    master_out, summary = controller.generate_presentation(
        deck.model_copy(update={"theme_name": "valid_master"})
    )
    assert summary["master_loaded"] is True
    assert len(master_out.slides) == len(deck.slides)
    seen: dict[str, str] = {}
    for s_def, s_out in zip(deck.slides, master_out.slides, strict=True):
        ltype = TEMPLATE_REGISTRY[s_def.template_id].layout_type
        assert seen.setdefault(ltype, s_out.slide_layout.name) == s_out.slide_layout.name
    assert "blank" in seen["body"].lower()
    assert len(set(seen.values())) == len(seen)


# ======================================================================
# Essential System Invariant Test Suite
# ======================================================================


class TestSlideEngineInvariants:
    """Essential, universally quantified invariant test suite for Slide Engine."""

    def test_architecture_dag_and_universal_purity(self) -> None:
        """Verify 4-layer DAG, anti-slop AST/LOC gates, zero CORE-XX leakage, and bijection."""
        dispatch_table = controller.build_dynamic_dispatch_table()
        expected_tids = {
            f"CORE-{p.stem.removeprefix('render_core_').upper()}"
            for p in PKG_DIR.glob("render_core_*.py")
        }
        assert set(TEMPLATE_REGISTRY.keys()) == set(dispatch_table.keys()) == expected_tids
        assert expected_tids

        src_files = sorted(PKG_DIR.glob("*.py"))
        trees: dict[str, ast.Module] = {}
        for py_file in src_files:
            is_plugin = py_file.stem.startswith("render_core_")
            allowed = (
                PLUGIN_ALLOWED_IMPORTS
                if is_plugin
                else ALLOWED_DAG_IMPORTS.get(py_file.stem, frozenset())
            )
            tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
            trees[py_file.stem] = tree
            for target_mod, imported_names in _extract_internal_imports(tree):
                if target_mod == "importlib" and not is_plugin:
                    continue
                assert target_mod in allowed, f"DAG violation in {py_file.name}: {target_mod}"
                if is_plugin and target_mod == "models":
                    assert not FORBIDDEN_MODEL_CONSTS.intersection(imported_names)
            if not is_plugin:
                assert not _find_hardcoded_tids(tree), f"Hardcoded CORE-XX in {py_file.name}"

        _assert_test_suite_universal_purity(TESTS_DIR)
        _assert_loc_budgets(src_files)
        _assert_no_dead_src_symbols(trees)
        _assert_no_dead_default_args(trees)

    def test_plugin_dual_validation_invariants(self) -> None:
        """Verify fail-fast contract guards, structural errors, and 1000-char passthrough."""
        _assert_fail_fast_contract_guards()
        for tid in sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key):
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
        _, body_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)

        if spec.renders_header:
            full_slide = controller.add_clean_slide(prs, spec.layout_type)
            body_box = controller.render_standard_header(
                full_slide, "標題", "SUBTITLE", "要約リード文"
            )
            render_fn(full_slide, spec.payload_type.model_validate(spec.sample_payload), body_box)
            _assert_shapes_geometry(list(full_slide.shapes), canvas, tid, "full_slide")

        sec_box = body_lead.split_horizontal()[1] if spec.supports_split else body_lead
        configs = [
            ("single", SlideMaster.CONTENT_BOX, False),
            (
                "secondary",
                sec_box,
                spec.supports_split or spec.secondary_sample_payload is not None,
            ),
        ]
        fonts_by_mode: dict[str, set[Length]] = {}
        rendered_payloads: list[BasePayload] = []

        for mode_name, box, is_sec in configs:
            sizes_by_mut: dict[str, list[Length]] = {}
            has_chart = False
            for mut_name, payload in _build_mutations(spec, is_sec).items():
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
            if choices := set(_literal_choices(finfo.annotation)):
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

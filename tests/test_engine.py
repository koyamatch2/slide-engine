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
   reloadability, STDERR JSON telemetry, and deterministic exit codes (0, 1, 3).
"""

from __future__ import annotations

import ast
import io
import json
import re
import sys
from collections.abc import Callable, Mapping, Sequence
from dataclasses import replace
from pathlib import Path
from typing import Any, Final, Literal

import pytest
from pptx import Presentation
from pptx.util import Inches, Length, Pt
from pydantic import Field, ValidationError

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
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
)

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TESTS_DIR: Final[Path] = REPO_ROOT / "tests"
SAMPLE_DECK_PATH: Final[Path] = REPO_ROOT / "examples" / "sample_deck.json"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()
ALL_CALCULATED_RULES: Final[list[devtools.FieldLimit]] = devtools.collect_all_rules(
    TEMPLATE_REGISTRY
)

EMU_TOL: Final[int] = 1
LINE_SPACING_TOL: Final[int] = 10
LONG_TEXT_LEN: Final[int] = 300
MIN_DENSE_COUNT: Final[int] = 2
MIN_QUOTA_FLOOR: Final[int] = 2
CLI_EXIT_VALIDATION_ERROR: Final[int] = 1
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


def _thaw(v: Any) -> Any:
    if isinstance(v, Mapping):
        return {k: _thaw(val) for k, val in v.items()}
    return [_thaw(x) for x in v] if isinstance(v, (list, tuple)) else v


def _map_floats(data: Any, model_cls: type[BasePayload], fn: Callable[[float], float]) -> Any:
    if not isinstance(data, Mapping):
        return _thaw(data)
    out: dict[str, Any] = {}
    for k, v in data.items():
        finfo = model_cls.model_fields.get(k)
        sub_cls = devtools.unwrap_model_type(finfo.annotation) if finfo else None
        if finfo is not None and any(
            t is float for t in devtools.iter_annotation_targets(finfo.annotation)
        ):
            out[k] = [fn(float(x)) for x in v] if isinstance(v, (list, tuple)) else fn(float(v))
        elif sub_cls is not None:
            out[k] = (
                _map_floats(v, sub_cls, fn)
                if isinstance(v, Mapping)
                else [_map_floats(x, sub_cls, fn) for x in v]
            )
        else:
            out[k] = _thaw(v)
    return out


def _mutate_strings(data: Any, model_cls: type[BasePayload], target_len: int) -> Any:
    metas, rep = devtools.extract_field_metadata(model_cls), "あ" * target_len

    def _walk(node: Any, path: str = "") -> Any:
        if isinstance(node, str):
            return node if ((m := metas.get(path)) is not None and m.is_literal) else rep
        if isinstance(node, Mapping):
            return {k: _walk(v, f"{path}.{k}" if path else k) for k, v in node.items()}
        return [_walk(x, path) for x in node] if isinstance(node, (list, tuple)) else node

    return _walk(data)


def _strip_optionals(data: Any, model_cls: type[BasePayload]) -> Any:
    if not isinstance(data, Mapping):
        return _thaw(data)
    res: dict[str, Any] = _thaw(data)
    for k, v in list(res.items()):
        if (f := model_cls.model_fields.get(k)) and (
            sub := devtools.unwrap_model_type(f.annotation)
        ):
            res[k] = (
                _strip_optionals(v, sub)
                if isinstance(v, Mapping)
                else [_strip_optionals(x, sub) for x in v]
                if isinstance(v, list)
                else v
            )
        try:
            model_cls.model_validate({**res, k: None})
            res[k] = None
        except ValidationError:
            pass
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
    for test_file in sorted(tests_dir.rglob("*.py")):
        tree = ast.parse(test_file.read_text(encoding="utf-8"), filename=str(test_file))
        for target_mod, imported_names in _extract_internal_imports(tree):
            assert not target_mod.startswith("render_core_"), f"Plugin import in {test_file.name}"
            priv = [n for n in imported_names if n.startswith("_") and not n.endswith("__")]
            assert not priv, f"Private import in {test_file.name}: {priv}"
        assert not _find_hardcoded_tids(tree), f"Hardcoded CORE-XX in {test_file.name}"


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


def _assert_shapes_geometry(
    shapes: Sequence[Any], container: BoundingBox, tid: str, ctx: str
) -> None:
    for idx, s in enumerate(shapes):
        assert s.left >= container.left - EMU_TOL and s.top >= container.top - EMU_TOL, (
            f"Top/left overhang in {tid} ({ctx}):{idx}"
        )
        assert s.left + s.width <= container.right + EMU_TOL, f"Right overhang {tid} ({ctx}):{idx}"
        assert s.top + s.height <= container.bottom + EMU_TOL, (
            f"Bottom overhang {tid} ({ctx}):{idx}"
        )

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
                assert (
                    bg.left - EMU_TOL <= t.left
                    and t.left + t.width <= bg.left + bg.width + EMU_TOL
                    and bg.top - EMU_TOL <= t.top
                    and t.top + t.height <= bg.top + bg.height + EMU_TOL
                ), f"Textbox collides with card border in {tid} ({ctx})"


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
    base = _thaw(
        devtools.effective_secondary_payload(spec) if is_secondary else spec.sample_payload
    )
    cls = spec.payload_type
    muts = {
        "standard": cls.model_validate(base),
        "1_char": cls.model_validate(_mutate_strings(base, cls, 1)),
        "300_chars": cls.model_validate(_mutate_strings(base, cls, LONG_TEXT_LEN)),
        "opt_stripped": cls.model_validate(_strip_optionals(base, cls)),
    }
    for name, seq in (("num_zero", [0.0]), ("num_mixed_neg", [-100.0, 50.0, 0.0, -0.01, 100.0])):
        it = iter(seq * 100)
        cand = _map_floats(base, cls, lambda _: next(it))  # noqa: B023
        if cand != base:
            try:
                muts[name] = cls.model_validate(cand)
            except ValidationError:
                pass
    return muts


def _capture_and_verify_stack_budgets(
    render_fn: Any,
    payload_obj: BasePayload,
    box: BoundingBox,
    tid: str,
    mode: Literal["single", "secondary"],
    metas: Mapping[str, devtools.FieldMeta],
) -> dict[str, devtools.FieldLimit]:
    """Capture field limits while verifying per-paragraph multi-marker budget conservation."""
    captured: list[devtools.FieldLimit] = []

    def _hook(b: BoundingBox, specs: Sequence[ParagraphSpec]) -> None:
        active = [s for s in specs if s.text and s.text.strip()]
        captured.extend(devtools.calculate_stack_limits(b, active, tid, mode, dict(metas), {}))
        for idx in range(len(active)):
            only_this = devtools.calculate_stack_limits(
                b,
                [x if i == idx else replace(x, text="x") for i, x in enumerate(active)],
                tid,
                mode,
                dict(metas),
                {},
            )
            if len(only_this) >= MIN_DENSE_COUNT:
                solo_specs = [
                    replace(x, text="__FIELD:__solo____" if i == idx else "x")
                    for i, x in enumerate(active)
                ]
                solo = devtools.calculate_stack_limits(
                    b, solo_specs, tid, mode, {"__solo__": devtools.FieldMeta("__solo__")}, {}
                )[0]
                assert sum(c.max_chars for c in only_this) <= max(len(only_this), solo.max_chars)
                assert sum(c.rec_chars for c in only_this) <= max(len(only_this), solo.rec_chars)

    with observe_layout(_hook):
        render_fn(controller.add_clean_slide(controller.create_presentation()), payload_obj, box)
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
        if devtools.has_secondary_layout(spec) and not spec.supports_split:
            assert single_counts.get(tid, 0) >= MIN_DENSE_COUNT
    if verify_render:
        prs, _ = controller.generate_presentation(deck)
        assert len(prs.slides) == len(deck.slides)


# ======================================================================
# Essential System Invariant Test Suite
# ======================================================================


class TestSlideEngineInvariants:
    """Essential, universally quantified invariant test suite for Slide Engine."""

    def test_architecture_dag_and_universal_purity(self) -> None:
        """Verify 4-layer DAG, zero hardcoded CORE-XX in core/tests, and bijective discovery."""
        dispatch_table = controller.build_dynamic_dispatch_table()
        expected_tids = {
            f"CORE-{p.stem.removeprefix('render_core_').upper()}"
            for p in PKG_DIR.glob("render_core_*.py")
        }
        assert set(TEMPLATE_REGISTRY.keys()) == set(dispatch_table.keys()) == expected_tids
        assert expected_tids

        for py_file in sorted(PKG_DIR.glob("*.py")):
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

    def test_fail_fast_contract_guards(self) -> None:
        """Verify fail-fast rejection across primitives, TemplateSpec, devtools, and deck bounds."""
        slide = controller.add_clean_slide(controller.create_presentation())

        class _OkPayload(BasePayload):
            title: SafeText = Field(description="タイトル")

        class _RawStrPayload(BasePayload):
            raw: str = Field(default="x")

        base_spec: dict[str, Any] = {
            "payload_type": _OkPayload,
            "description": "Probe",
            "summary_ja": "検証用ダミーテンプレート仕様",
            "sample_payload": {"title": "OK"},
        }
        rep_tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
        valid_slide = SlideDefinition.model_validate(
            {"template_id": rep_tid, "title": "T", "payload": spec.sample_payload}
        )
        split_tids = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
        base_split = {
            "template_id": split_tids[0],
            "payload": devtools.effective_secondary_payload(TEMPLATE_REGISTRY[split_tids[0]]),
            "right_template_id": split_tids[-1],
            "right_payload": devtools.effective_secondary_payload(
                TEMPLATE_REGISTRY[split_tids[-1]]
            ),
        }

        probes: tuple[tuple[type[Exception], Callable[[], object]], ...] = (
            (ValueError, lambda: BoundingBox(Length(0), Length(0), Length(0), Length(100))),
            (
                ValueError,
                lambda: BoundingBox(
                    Inches(SlideMaster.CONTENT_BOX.left), Length(0), Inches(1), Inches(1)
                ),
            ),
            (ValueError, lambda: ParagraphSpec("x", font_pt=11.5)),
            (ValueError, lambda: ParagraphSpec("x", font_family="Comic Sans MS")),
            (ValueError, lambda: ParagraphSpec("x", color_key="neon")),  # type: ignore[arg-type]
            (ValueError, lambda: ParagraphSpec("x", max_lines=0)),
            (
                ValueError,
                lambda: ShapeBuilder.add_card(slide, SlideMaster.CONTENT_BOX, bg_color="bad"),  # type: ignore[arg-type]
            ),
            (
                ValidationError,
                lambda: TemplateSpec(
                    **{**base_spec, "payload_type": _RawStrPayload, "sample_payload": {"raw": "x"}}
                ),
            ),
            (ValidationError, lambda: TemplateSpec(**{**base_spec, "summary_ja": "English Only"})),
            (
                ValidationError,
                lambda: TemplateSpec(**{**base_spec, "invalid_sample_payloads": [{"title": "OK"}]}),
            ),
            (
                RuntimeError,
                lambda: devtools.run_template_reverse_calculation(
                    rep_tid, spec, False, {rep_tid: lambda _s, _p, _b: None}
                ),
            ),
            (
                ValidationError,
                lambda: PresentationDeck.model_validate(
                    {"slides": [valid_slide] * (MAX_SLIDES_PER_DECK + 1)}
                ),
            ),
        )
        for exc_cls, fn in probes:
            with pytest.raises(exc_cls):
                fn()

        for bad_split in (
            *({**base_split, "split_ratio": r} for r in (0.24, 0.76, float("nan"), float("inf"))),
            *(
                {k: v for k, v in base_split.items() if k != omit}
                for omit in ("right_payload", "right_template_id")
            ),
        ):
            with pytest.raises(ValidationError):
                SlideDefinition.model_validate(bad_split)

        for bad_extra in (
            {"unknown": 1},
            {"quota": (True, False)},
            {"quota": (4, 6)},
            {"quota": (0, 0)},
            {"ratio_quota": 1.5},
            {"rule_group": "  "},
        ):
            bad_cls = type(
                "_BadExtra",
                (BasePayload,),
                {
                    "__annotations__": {"t": SafeText},
                    "t": Field(default="x", json_schema_extra=dict[str, Any](bad_extra)),
                },
            )
            with pytest.raises(ValueError):
                devtools.extract_field_metadata(bad_cls)

        for inv_theme in ("../../../../etc/passwd", "/app/assets/x", "../blue", "a/b", "a\\b", ""):
            with pytest.raises(ValidationError):
                PresentationDeck.model_validate({"theme_name": inv_theme, "slides": [valid_slide]})
            bypassed = PresentationDeck.model_construct(theme_name=inv_theme, slides=[valid_slide])
            assert controller.generate_presentation(bypassed)[1]["master_loaded"] is False

        with pytest.raises(TypeError):
            get_template_registry()["__PROBE__"] = spec  # type: ignore[index]
        with pytest.raises(TypeError):
            spec.sample_payload["__probe__"] = "x"  # type: ignore[index]

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_dual_validation_invariants(self, tid: str) -> None:
        """Verify structural errors fail closed while 1000-char strings and stripped optionals pass."""
        spec = TEMPLATE_REGISTRY[tid]
        model_cls = spec.payload_type

        with pytest.raises(ValidationError):
            model_cls.model_validate({**spec.sample_payload, "__extra__": "invalid"})

        for req_name, finfo in model_cls.model_fields.items():
            if finfo.is_required() and req_name in spec.sample_payload:
                with pytest.raises(ValidationError):
                    model_cls.model_validate(
                        {k: v for k, v in spec.sample_payload.items() if k != req_name}
                    )

        if not spec.supports_split:
            split_tid = next(k for k, v in TEMPLATE_REGISTRY.items() if v.supports_split)
            split_p = devtools.effective_secondary_payload(TEMPLATE_REGISTRY[split_tid])
            for l_id, l_p, r_id, r_p in (
                (tid, spec.sample_payload, split_tid, split_p),
                (split_tid, split_p, tid, spec.sample_payload),
            ):
                with pytest.raises(ValidationError, match="does not support horizontal split"):
                    SlideDefinition.model_validate(
                        {
                            "template_id": l_id,
                            "payload": l_p,
                            "right_template_id": r_id,
                            "right_payload": r_p,
                        }
                    )

        assert model_cls.model_validate(
            _mutate_strings(spec.sample_payload, model_cls, MAX_TEXT_LEN)
        )
        with pytest.raises(ValidationError):
            model_cls.model_validate(
                _mutate_strings(spec.sample_payload, model_cls, MAX_TEXT_LEN + 1)
            )
        assert model_cls.model_validate(_strip_optionals(spec.sample_payload, model_cls))

        for extreme in (float("nan"), float("inf")):
            mutated = _map_floats(spec.sample_payload, model_cls, lambda _x: extreme)  # noqa: B023
            if mutated != _thaw(spec.sample_payload):
                with pytest.raises(ValidationError):
                    model_cls.model_validate(mutated)

    @pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
    def test_plugin_geometry_and_typography_invariants(self, tid: str) -> None:
        """Verify 1 EMU containment, 2D non-overlap (with header & offset pane), and font invariance."""
        spec = TEMPLATE_REGISTRY[tid]
        render_fn = controller.build_dynamic_dispatch_table()[tid]
        canvas = BoundingBox(
            Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT
        )
        _, body_lead = SlideMaster.get_body_box_with_lead(has_lead_text=True)

        if spec.renders_header:
            full_slide = controller.add_clean_slide(
                controller.create_presentation(), spec.layout_type
            )
            body_box = controller.render_standard_header(
                full_slide, "標題", "SUBTITLE", "要約リード文"
            )
            render_fn(full_slide, spec.payload_type.model_validate(spec.sample_payload), body_box)
            _assert_shapes_geometry(list(full_slide.shapes), canvas, tid, "full_slide")

        sec_box = body_lead.split_horizontal()[1] if spec.supports_split else body_lead
        configs = [
            ("single", SlideMaster.CONTENT_BOX, False),
            ("secondary", sec_box, devtools.has_secondary_layout(spec)),
        ]
        fonts_by_mode: dict[str, set[Length]] = {}

        for mode_name, box, is_sec in configs:
            sizes_by_mut: dict[str, list[Length]] = {}
            has_chart = False
            for mut_name, payload in _build_mutations(spec, is_sec).items():
                slide = controller.add_clean_slide(controller.create_presentation())
                render_fn(slide, payload, box)
                shapes = list(slide.shapes)
                ctx = f"{mode_name}:{mut_name}"
                _assert_shapes_geometry(shapes, box, tid, ctx)
                sizes_by_mut[mut_name] = _extract_slide_typography(shapes, tid, ctx)
                has_chart = has_chart or any(s.has_chart for s in shapes)

            assert sizes_by_mut["1_char"] == sizes_by_mut["300_chars"], f"Font drift in {tid}"
            if not has_chart:
                assert sizes_by_mut["1_char"]
                fonts_by_mode[mode_name] = set(sizes_by_mut["standard"])

        if "single" in fonts_by_mode and "secondary" in fonts_by_mode:
            assert max(fonts_by_mode["secondary"]) <= max(fonts_by_mode["single"])
            assert min(fonts_by_mode["secondary"]) <= min(fonts_by_mode["single"])

    def test_reverse_calculation_and_zero_drift_invariants(self) -> None:
        """Verify reverse-calculated bounds, stack budget conservation, split monotonicity, and sync."""
        metas_by_tid = {
            tid: devtools.extract_field_metadata(spec.payload_type)
            for tid, spec in TEMPLATE_REGISTRY.items()
        }
        metas_by_tid["CORE-COMMON"] = devtools.extract_field_metadata(SlideDefinition)

        for lim in ALL_CALCULATED_RULES:
            assert 1 <= lim.rec_chars <= lim.max_chars
            assert lim.font_pt in SlideMaster.ALLOWED_FONT_PTS
            meta = metas_by_tid[lim.template_id].get(lim.field_path)
            if meta is not None and meta.quota is not None and lim.max_chars > MIN_QUOTA_FLOOR:
                assert lim.max_chars <= meta.quota[0] and lim.rec_chars <= meta.quota[1]

        dispatch_table = controller.build_dynamic_dispatch_table()
        for tid, spec in TEMPLATE_REGISTRY.items():
            metas = metas_by_tid[tid]
            payload_obj = spec.payload_type.model_validate(
                devtools.create_marked_payload(tid, False)
            )
            base_box = SlideMaster.get_body_box_with_lead(spec.renders_header)[1]
            full_map = _capture_and_verify_stack_budgets(
                dispatch_table[tid], payload_obj, base_box, tid, "single", metas
            )
            if spec.supports_split:
                split_map = _capture_and_verify_stack_budgets(
                    dispatch_table[tid],
                    payload_obj,
                    base_box.split_horizontal(0.5)[0],
                    tid,
                    "secondary",
                    metas,
                )
                for fpath, slim in split_map.items():
                    flim = full_map[fpath]
                    assert slim.max_chars <= flim.max_chars and slim.rec_chars <= flim.rec_chars

        assert devtools.main(["--check"]) == 0
        _assert_deck_coverage(devtools.build_sample_deck(TEMPLATE_REGISTRY))
        _assert_deck_coverage(
            devtools.build_visual_audit_deck(ALL_CALCULATED_RULES), verify_render=True
        )

    def test_cli_pipeline_and_fail_closed_exit_codes(
        self,
        monkeypatch: pytest.MonkeyPatch,
        tmp_path: Path,
    ) -> None:
        """Verify STDIN->STDOUT binary pipe purity, OpenXML reloadability, and exit codes (0, 1, 3)."""
        raw_json = SAMPLE_DECK_PATH.read_bytes()
        deck = PresentationDeck.model_validate_json(raw_json)
        assert PresentationDeck.model_validate_json(deck.model_dump_json()) == deck

        class _MockStream(io.TextIOWrapper):
            def __init__(self, buf: io.BytesIO) -> None:
                super().__init__(buf, encoding="utf-8")

        in_buf, out_buf, err_buf = io.BytesIO(raw_json), io.BytesIO(), io.BytesIO()
        monkeypatch.setattr(sys, "stdin", _MockStream(in_buf))
        monkeypatch.setattr(sys, "stdout", _MockStream(out_buf))
        monkeypatch.setattr(sys, "stderr", _MockStream(err_buf))
        monkeypatch.setattr(sys, "argv", ["slide-engine"])
        with pytest.raises(SystemExit) as exc_pipe:
            main()
        assert exc_pipe.value.code == 0
        out_buf.seek(0)
        assert len(Presentation(out_buf).slides) == len(deck.slides)
        telemetry = json.loads(err_buf.getvalue().decode("utf-8").strip().splitlines()[-1])
        assert (telemetry["event"], telemetry["rendered_slides"]) == (
            "deck_generation_summary",
            len(deck.slides),
        )

        min_deck = PresentationDeck(theme_name="non_existent_theme_999", slides=[deck.slides[0]])
        assert controller.generate_presentation(min_deck)[1]["master_loaded"] is False

        bad_master = tmp_path / "test_corrupt_theme.pptx"
        bad_master.write_bytes(b"NOT A VALID PPTX ZIP")
        monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", str(tmp_path))
        with pytest.raises(controller.MasterAssetError):
            controller.generate_presentation(
                min_deck.model_copy(update={"theme_name": "test_corrupt_theme"})
            )

        bad_json = tmp_path / "corrupt.json"
        bad_json.write_text("{ invalid json }", encoding="utf-8")
        corrupt_deck = tmp_path / "corrupt_theme.json"
        corrupt_deck.write_text(
            min_deck.model_copy(update={"theme_name": "test_corrupt_theme"}).model_dump_json(),
            encoding="utf-8",
        )
        out_file = tmp_path / "out.pptx"
        for in_path, target_out, expected_code in (
            (bad_json, out_file, CLI_EXIT_VALIDATION_ERROR),
            (tmp_path / "missing.json", out_file, CLI_EXIT_IO_ERROR),
            (SAMPLE_DECK_PATH, tmp_path / "no_dir" / "nested" / "out.pptx", CLI_EXIT_IO_ERROR),
            (corrupt_deck, out_file, CLI_EXIT_IO_ERROR),
        ):
            monkeypatch.setattr(
                sys, "argv", ["slide-engine", "-i", str(in_path), "-o", str(target_out)]
            )
            with pytest.raises(SystemExit) as exc_cli:
                main()
            assert exc_cli.value.code == expected_code

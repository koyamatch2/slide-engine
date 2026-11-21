"""Essential invariant and boundary contract test suite for Slide Engine."""

from __future__ import annotations

import ast
import io
import json
import re
import sys
from collections.abc import Mapping, Sequence
from itertools import combinations, pairwise
from pathlib import Path
from typing import Any, Final

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Length, Pt
from pydantic import BaseModel, TypeAdapter, ValidationError

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ChartStyle,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
    natural_sort_key,
)
from slide_engine.models import (
    MAX_TEXT_LEN,
    PresentationDeck,
    SafeText,
    SlideDefinition,
    StrictModel,
    TemplateSpec,
    get_template_registry,
)

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TESTS_DIR: Final[Path] = REPO_ROOT / "tests"
SAMPLE_DECK_PATH: Final[Path] = REPO_ROOT / "examples" / "sample_deck.json"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()

EMU_TOL: Final[int] = 1
ALLOWED_FONT_SIZES: Final[frozenset[Length]] = frozenset(
    Length(Pt(pt)) for pt in SlideMaster.ALLOWED_FONT_PTS
)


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


def _assert_shapes_and_typography(
    shapes: Sequence[Any], container: BoundingBox, tid: str, ctx: str
) -> list[Length]:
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

    tfs = [s.text_frame for s in shapes if s.has_text_frame]
    for s in shapes:
        if s.has_table:
            tfs.extend(c.text_frame for c in s.table.iter_cells())
    sizes: list[Length] = []
    for tf in tfs:
        for p in tf.paragraphs:
            if p.text.strip():
                assert isinstance(p.font.size, Length) and p.font.size in ALLOWED_FONT_SIZES, tid
                for run in p.runs:
                    if run.text.strip() and (len(p.runs) > 1 or run.font.size is not None):
                        assert (
                            isinstance(run.font.size, Length)
                            and run.font.size in ALLOWED_FONT_SIZES
                        ), tid
                expected = int(p.font.size * SlideMaster.LINE_HEIGHT_MULTIPLIER)
                assert isinstance(p.line_spacing, Length), f"No line_spacing: {tid} ({ctx})"
                assert abs(int(p.line_spacing) - expected) <= 10
                sizes.append(p.font.size)
    return sizes


# ======================================================================
# 1. Architecture, DAG & Registry Bijection
# ======================================================================


def test_architecture_dag_and_universal_purity() -> None:
    """Verify 4-layer DAG, zero CORE-XX leakage, zero plugin test coupling, and bijection."""
    allowed_dag = {
        "core_base": frozenset(),
        "models": frozenset({"core_base"}),
        "controller": frozenset({"core_base", "models"}),
        "devtools": frozenset({"core_base", "models", "controller"}),
        "__main__": frozenset({"core_base", "models", "controller"}),
        "__init__": frozenset({"core_base", "models", "controller"}),
    }
    forbidden_tid_re = re.compile(r"^CORE-(?!COMMON$)[A-Z0-9]+$")
    expected_tids = {
        f"CORE-{p.stem.removeprefix('render_core_').upper()}"
        for p in PKG_DIR.glob("render_core_*.py")
    }
    assert set(TEMPLATE_REGISTRY) == set(controller.build_dynamic_dispatch_table()) == expected_tids

    for py_file in (*sorted(PKG_DIR.glob("*.py")), *sorted(TESTS_DIR.rglob("*.py"))):
        is_test = py_file.is_relative_to(TESTS_DIR)
        is_plugin = not is_test and py_file.stem.startswith("render_core_")
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
        for target_mod, imported_names in _extract_internal_imports(tree):
            if is_test:
                assert not target_mod.startswith("render_core_"), f"Plugin import in {py_file.name}"
                continue
            if target_mod == "importlib" and not is_plugin:
                continue
            allowed = (
                frozenset({"core_base", "models"})
                if is_plugin
                else allowed_dag.get(py_file.stem, frozenset())
            )
            assert target_mod in allowed, f"DAG violation in {py_file.name}: {target_mod}"
            if is_plugin and target_mod == "models":
                assert not {"MAX_TEXT_LEN", "MAX_SLIDES_PER_DECK"}.intersection(imported_names)
        if not is_plugin:
            bad_tids = [
                n.value
                for n in ast.walk(tree)
                if isinstance(n, ast.Constant)
                and isinstance(n.value, str)
                and forbidden_tid_re.match(n.value) is not None
            ]
            assert not bad_tids, f"Hardcoded CORE-XX in {py_file.name}: {bad_tids}"


# ======================================================================
# 2. Foundation Fail-Fast Boundary Contracts
# ======================================================================


def test_core_base_fail_fast_contracts() -> None:
    """Verify core_base primitives reject invalid inputs."""
    cbox = SlideMaster.CONTENT_BOX
    slide = controller.add_clean_slide(controller.create_presentation())
    for call in (
        lambda: BoundingBox(Length(-1), Length(0), Inches(1), Inches(1)),
        lambda: BoundingBox(Length(0), Length(0), Length(0), Inches(1)),
        lambda: cbox.sub_grid(0, 1, Inches(0)),
        lambda: cbox.center_vertical(Length(0)),
        lambda: cbox.split_horizontal(0, 1),
        lambda: cbox.split_horizontal(1, 0),
        lambda: clamp_length(Inches(1), min_val=Inches(2), max_val=Inches(1)),
        lambda: ParagraphSpec("x", font_pt=11.5),
        lambda: CardStyle(bg_color=None, border_color="border"),
        lambda: ShapeBuilder.add_styled_paragraph_stack(slide, cbox, ()),
        lambda: ChartStyle(series_colors=()),
        lambda: ChartStyle(series_colors=("primary",), data_label_mode="highlight_only"),
        lambda: ChartStyle(series_colors=("primary",), highlight_series_index=-1),
        lambda: ShapeBuilder.add_table(
            slide, cbox, [[(ParagraphSpec("a"), "bg_white")]], col_weights=(1, 2)
        ),
        lambda: ShapeBuilder.add_table(
            slide, cbox, [[(ParagraphSpec("a"), "bg_white")]], col_weights=(0,)
        ),
        lambda: ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.PIE,
            cbox,
            ["A"],
            [("S", [1.0])],
            ChartStyle(("primary",), "highlight_only", 0),
        ),
        lambda: ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            cbox,
            ["A"],
            [("S", [1.0])],
            ChartStyle(("primary",), "highlight_only", 1),
        ),
    ):
        with pytest.raises(ValueError):
            call()


def test_safetext_normalization_and_bounds() -> None:
    """Verify SafeText normalizes Unicode line breaks and enforces length bounds."""
    adapter: TypeAdapter[str] = TypeAdapter(SafeText)
    assert adapter.validate_python("  a\u2028b\u2029c\vd\fe\x85f\r\ng  ") == "a b c d e f g"
    for bad in ("\u2028 \u2029 \x85", "A" * (MAX_TEXT_LEN + 1)):
        with pytest.raises(ValidationError):
            adapter.validate_python(bad)


def test_slide_definition_and_deck_rejections() -> None:
    """Verify SlideDefinition and PresentationDeck reject invalid IDs, splits, headers, and themes."""
    split_tids = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
    no_hdr_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.renders_header)
    no_split_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.supports_split)
    no_split_payload = TEMPLATE_REGISTRY[no_split_tid].sample_payload
    wide_only_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and not s.supports_narrow_pane
    )
    wide_only_payload = TEMPLATE_REGISTRY[wide_only_tid].effective_secondary_payload
    base_split = {
        "template_id": split_tids[0],
        "payload": TEMPLATE_REGISTRY[split_tids[0]].effective_secondary_payload,
        "right_template_id": split_tids[-1],
        "right_payload": TEMPLATE_REGISTRY[split_tids[-1]].effective_secondary_payload,
    }
    bad_slides = [
        {"template_id": "UNKNOWN-99", "payload": {"title": "OK"}},
        {k: v for k, v in base_split.items() if k != "right_payload"},
        {k: v for k, v in base_split.items() if k != "right_template_id"},
        *(
            {
                "template_id": no_hdr_tid,
                "payload": TEMPLATE_REGISTRY[no_hdr_tid].sample_payload,
                hdr: "H",
            }
            for hdr in ("title", "subtitle", "footnote")
        ),
        {**base_split, "template_id": no_split_tid, "payload": no_split_payload},
        {**base_split, "right_template_id": no_split_tid, "right_payload": no_split_payload},
        {
            "template_id": split_tids[0],
            "payload": TEMPLATE_REGISTRY[split_tids[0]].sample_payload,
            "split_ratio": "60:40",
        },
        {
            **base_split,
            "right_template_id": wide_only_tid,
            "right_payload": wide_only_payload,
            "split_ratio": "60:40",
        },
        {
            **base_split,
            "template_id": wide_only_tid,
            "payload": wide_only_payload,
            "split_ratio": "40:60",
        },
    ]
    for bad_slide in bad_slides:
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(bad_slide)

    rep_tid, rep_spec = next(iter(TEMPLATE_REGISTRY.items()))
    valid_slide = SlideDefinition.model_validate(
        {"template_id": rep_tid, "payload": rep_spec.sample_payload}
    )
    with pytest.raises(ValidationError):
        TemplateSpec.model_validate(
            {**TEMPLATE_REGISTRY[no_split_tid].model_dump(), "supports_narrow_pane": True}
        )
    with pytest.raises(ValidationError):
        PresentationDeck.model_validate({"theme_name": "../escaped", "slides": [valid_slide]})


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_dual_validation(tid: str) -> None:
    """Verify StrictModel, per-field SafeText rejection, 1000-char passthrough, and invalid samples."""
    spec = TEMPLATE_REGISTRY[tid]
    model_cls = spec.payload_type
    metas = devtools.extract_field_metadata(model_cls)
    seen_types: set[type[BaseModel]] = set()
    stack: list[Any] = [model_cls.model_validate(spec.sample_payload)]
    while stack:
        item = stack.pop()
        if isinstance(item, BaseModel):
            item_cls = type(item)
            if item_cls in seen_types:
                continue
            seen_types.add(item_cls)
            assert isinstance(item, StrictModel)
            assert item_cls.model_config == StrictModel.model_config
            stack.extend(getattr(item, fname) for fname in item_cls.model_fields)
        elif isinstance(item, list | tuple):
            stack.extend(item)

    str_targets: set[str] = set()

    def _collect(p: str, v: str) -> str:
        str_targets.add(p)
        return v

    devtools.transform_payload_strings(spec.sample_payload, metas, _collect)
    assert str_targets
    for target in sorted(str_targets):

        def _blank(p: str, v: str, t: str = target) -> str:
            return " \n " if p == t else v

        bad = devtools.transform_payload_strings(spec.sample_payload, metas, _blank)
        with pytest.raises(ValidationError):
            model_cls.model_validate(bad)

    max_payload = devtools.transform_payload_strings(
        spec.sample_payload, metas, lambda _p, _: "A" * MAX_TEXT_LEN
    )
    model_cls.model_validate(max_payload)

    for idx, inv_p in enumerate(spec.invalid_sample_payloads):
        with pytest.raises(ValidationError) as exc_info:
            model_cls.model_validate(inv_p)
        errs = exc_info.value.errors()
        assert len(errs) == 1, (
            f"{tid} invalid_sample_payloads[{idx}] must violate 1 constraint, "
            f"got {len(errs)}: {errs}"
        )


# ======================================================================
# 4. Physical Geometry & Metamorphic Typography Invariants
# ======================================================================


def test_standard_frame_geometry_and_typography() -> None:
    """Verify standard header/footer containment, non-overlap with body box, and token typography."""
    slide = controller.add_clean_slide(controller.create_presentation())
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    subtitle_text = "02. 現状分析 | Scope"
    body_box = controller.render_standard_frame(
        slide, "標題", subtitle_text, "出典: 社内試算 (2026年11月)"
    )
    shapes: list[Any] = list(slide.shapes)
    assert _assert_shapes_and_typography(shapes, canvas, "CORE-COMMON", "frame")
    assert _contains(canvas, body_box)
    assert all(not _overlaps(shape, body_box) for shape in shapes)
    rendered_texts = [p.text for s in shapes if s.has_text_frame for p in s.text_frame.paragraphs]
    assert subtitle_text in rendered_texts


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_geometry_and_typography_invariants(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap, token-only typography, and font invariance."""
    spec = TEMPLATE_REGISTRY[tid]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    prs = controller.create_presentation()
    single_box = devtools.layout_box(spec, "single")
    metas = devtools.extract_field_metadata(spec.payload_type)

    def _render_check(
        raw: Mapping[str, Any], box: BoundingBox, ctx: str
    ) -> tuple[list[Length], bool]:
        slide = controller.add_clean_slide(prs)
        render_fn(slide, spec.payload_type.model_validate(raw), box)
        shapes: list[Any] = list(slide.shapes)
        return _assert_shapes_and_typography(shapes, box, tid, ctx), any(
            s.has_chart for s in shapes
        )

    configs: list[tuple[str, BoundingBox, Mapping[str, Any]]] = [
        *(
            (
                m,
                devtools.layout_box(spec, m),
                spec.sample_payload if m == "single" else spec.effective_secondary_payload,
            )
            for m in devtools.modes_for_spec(spec)
        ),
        *((f"extra_{i}", single_box, extra) for i, extra in enumerate(spec.extra_sample_payloads)),
    ]

    fonts_by_mode: dict[str, set[Length]] = {}
    for mode_name, box, raw_base in configs:
        _render_check(raw_base, box, f"{mode_name}:raw_base")
        char_1 = devtools.transform_payload_strings(raw_base, metas, lambda _p, _: "A")
        sizes_1, has_chart = _render_check(char_1, box, f"{mode_name}:1_char")
        if not has_chart:
            assert sizes_1
            char_300 = devtools.transform_payload_strings(char_1, metas, lambda _p, ch: ch * 300)
            sizes_300, _ = _render_check(char_300, box, f"{mode_name}:300_chars")
            assert sizes_1 == sizes_300, f"Font drift in {tid}"
            fonts_by_mode[mode_name] = set(sizes_1)
        if mode_name == "single":
            std_obj = spec.payload_type.model_validate(raw_base)
            if (opt_none := _clear_optionals(raw_base, std_obj)) != raw_base:
                _render_check(opt_none, box, "single:opt_none")

    if "single" in fonts_by_mode and "split_half" in fonts_by_mode:
        assert max(fonts_by_mode["split_half"]) <= max(fonts_by_mode["single"])
        assert min(fonts_by_mode["split_half"]) <= min(fonts_by_mode["single"])


# ======================================================================
# 5. Reverse Calculation Invariants
# ======================================================================


def test_reverse_calculation_invariants() -> None:
    """Verify reverse-calculated bounds, usability floors, and split width monotonicity."""
    metas_by_tid = {
        tid: devtools.extract_field_metadata(spec.payload_type)
        for tid, spec in TEMPLATE_REGISTRY.items()
    }
    metas_by_tid["CORE-COMMON"] = devtools.extract_field_metadata(SlideDefinition)
    rules = devtools.collect_all_rules()
    rules_by_key = {(r.template_id, r.layout_mode, r.field_path): r for r in rules}

    for lim in rules:
        meta = metas_by_tid[lim.template_id][lim.field_path]
        if meta.quota is not None:
            assert meta.quota[1] <= lim.rec_chars <= lim.max_chars <= meta.quota[0]
        else:
            assert 5 <= lim.rec_chars <= lim.max_chars

    for tid, spec in TEMPLATE_REGISTRY.items():
        modes = devtools.modes_for_spec(spec)
        text_fields = [fp for fp, m in metas_by_tid[tid].items() if m.is_text]
        for wider, narrower in pairwise(modes):
            for fp in text_fields:
                wlim = rules_by_key[(tid, wider, fp)]
                nlim = rules_by_key[(tid, narrower, fp)]
                assert nlim.rec_chars <= wlim.rec_chars, (tid, wider, narrower, fp)
                assert nlim.max_chars <= wlim.max_chars, (tid, wider, narrower, fp)
        for mode in modes:
            for extra in spec.extra_sample_payloads:
                for elim in devtools.calculate_field_limits(tid, extra, mode):
                    ref = rules_by_key[(tid, mode, elim.field_path)]
                    assert elim.rec_chars >= ref.rec_chars, (tid, mode, elim.field_path)
                    assert elim.max_chars >= ref.max_chars, (tid, mode, elim.field_path)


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
    out_prs = Presentation(out_buf)
    assert len(out_prs.slides) == len(deck.slides)
    assert (out_prs.slide_width, out_prs.slide_height) == (
        SlideMaster.SLIDE_WIDTH,
        SlideMaster.SLIDE_HEIGHT,
    )
    telemetry = json.loads(err_buf.getvalue().decode("utf-8").strip().splitlines()[-1])
    assert telemetry["event"] == "deck_generation_summary"
    assert telemetry["rendered_slides"] == len(deck.slides)


def test_controller_valid_master_preserves_layouts(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """Verify valid master presentation is loaded and target slide layouts are matched."""
    slides = [
        next(
            SlideDefinition.model_validate({"template_id": t, "payload": s.sample_payload})
            for t, s in TEMPLATE_REGISTRY.items()
            if s.layout_type == layout
        )
        for layout in ("cover", "body")
    ]
    monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", str(tmp_path))
    master_prs = Presentation()
    master_prs.slides.add_slide(master_prs.slide_layouts[0])
    master_prs.save(str(tmp_path / "valid_master.pptx"))
    master_out, summary = controller.generate_presentation(
        PresentationDeck(theme_name="valid_master", slides=slides)
    )
    assert summary["master_loaded"] is True
    assert len(master_out.slides) == 2
    cover_layout, body_layout = (s.slide_layout.name for s in master_out.slides)
    assert cover_layout != body_layout and "blank" in body_layout.lower()


@pytest.mark.parametrize(
    ("error_kind", "expected_code"),
    [
        ("invalid_json", 1),
        ("engine_error", 2),
        ("missing_input", 3),
        ("unwritable_output", 3),
        ("corrupt_master", 3),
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
        case "engine_error":

            def _boom(_deck: PresentationDeck) -> Any:
                raise RuntimeError("engine boom")

            monkeypatch.setattr("slide_engine.__main__.generate_presentation", _boom)
            in_file = SAMPLE_DECK_PATH
        case "missing_input":
            in_file = tmp_path / "missing.json"
        case "unwritable_output":
            in_file = SAMPLE_DECK_PATH
            out_file = tmp_path / "no_dir" / "nested" / "out.pptx"
        case _:
            (tmp_path / "test_corrupt_theme.pptx").write_bytes(b"NOT A VALID PPTX ZIP")
            monkeypatch.setenv("SLIDE_ENGINE_ASSETS_DIR", str(tmp_path))
            deck = PresentationDeck.model_validate_json(SAMPLE_DECK_PATH.read_bytes())
            in_file = tmp_path / "corrupt_theme.json"
            in_file.write_text(
                PresentationDeck(
                    theme_name="test_corrupt_theme", slides=[deck.slides[0]]
                ).model_dump_json(),
                encoding="utf-8",
            )

    monkeypatch.setattr(sys, "argv", ["slide-engine", "-i", str(in_file), "-o", str(out_file)])
    with pytest.raises(SystemExit) as exc_cli:
        main()
    assert exc_cli.value.code == expected_code
    assert "deck_generation_summary" not in capsys.readouterr().err

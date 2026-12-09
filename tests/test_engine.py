"""Essential invariant test suite for Slide Engine."""

from __future__ import annotations

import ast
import io
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Mapping, Sequence
from itertools import combinations, count, pairwise
from pathlib import Path
from typing import Any, Final

import pytest
from pptx import Presentation
from pptx.util import Length
from pydantic import TypeAdapter, ValidationError

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.controller import (
    PresentationDeck,
    get_template_registry,
    render_standard_frame,
)
from slide_engine.core_base import (
    BoundingBox,
    SlideMaster,
    add_clean_slide,
    create_presentation,
)
from slide_engine.models import (
    MAX_TEXT_LEN,
    BasePayload,
    FiniteFloat,
    SafeText,
    TemplateSpec,
    natural_sort_key,
)

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()
TEMPLATE_SAMPLES: Final[Mapping[str, devtools.TemplateSamples]] = devtools.load_template_samples()

EMU_TOL: Final[int] = 1
METAMORPHIC_LONG_TEXT_LEN: Final[int] = 300
_UNIQUE_ASCII_CHARS: Final[str] = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
A_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/main"
OOXML_NS: Final[dict[str, str]] = {"a": A_NS}
VARIANT_CASES: Final[tuple[tuple[str, int], ...]] = tuple(
    (tid, v_idx)
    for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key)
    for v_idx in range(len(TEMPLATE_SAMPLES[tid].variants))
)


# ======================================================================
# Shared Invariant Helpers
# ======================================================================


def _extract_internal_imports(tree: ast.AST) -> list[str]:
    raw_names: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            raw_names.extend(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            if node.level > 0:
                raw_names.extend(
                    [f"slide_engine.{mod}"]
                    if mod
                    else [f"slide_engine.{a.name}" for a in node.names]
                )
            elif mod == "slide_engine":
                raw_names.extend(f"slide_engine.{a.name}" for a in node.names)
            else:
                raw_names.append(mod)
    imports: list[str] = []
    for name in raw_names:
        if name == "slide_engine" or name.startswith("slide_engine."):
            imports.append(name.removeprefix("slide_engine."))
        elif name.startswith("importlib"):
            imports.append("importlib")
    return imports


def _forbidden_tids(tree: ast.AST, own_tid: str | None) -> list[str]:
    pattern = re.compile(r"CORE-[A-Z0-9]+" if own_tid else r"^CORE-[A-Z0-9]+$")
    allowed = {"CORE-COMMON"} | ({own_tid} if own_tid else set())
    return [
        tid
        for n in ast.walk(tree)
        if isinstance(n, ast.Constant) and isinstance(n.value, str)
        for tid in pattern.findall(n.value)
        if tid not in allowed
    ]


def _map_text_fields(
    data: Any,
    paths: frozenset[str],
    fn: Callable[[str, str], str],
    path: str = "",
) -> Any:
    prefix = f"{path}." if path else ""
    match data:
        case str():
            return fn(path, data) if path in paths else data
        case Mapping():
            return {k: _map_text_fields(v, paths, fn, f"{prefix}{k}") for k, v in data.items()}
        case list() | tuple():
            items = (_map_text_fields(item, paths, fn, path) for item in data)
            return tuple(items) if isinstance(data, tuple) else list(items)
        case _:
            return data


def _unique_char_mapper() -> Callable[[str, str], str]:
    seq = count()
    base = len(_UNIQUE_ASCII_CHARS)
    return lambda _p, _v: (
        _UNIQUE_ASCII_CHARS[i]
        if (i := next(seq)) < base
        else f"{_UNIQUE_ASCII_CHARS[i // base - 1]}{_UNIQUE_ASCII_CHARS[i % base]}"
    )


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


def _chart_fonts(chart: Any) -> list[Any]:
    fonts = [chart.font, chart.category_axis.tick_labels.font]
    if chart.value_axis.visible:
        fonts.append(chart.value_axis.tick_labels.font)
    if chart.has_legend:
        fonts.append(chart.legend.font)
    return fonts


def _text_frame_fonts(tf: Any) -> list[Any]:
    fonts: list[Any] = []
    for p in tf.paragraphs:
        if not p.text.strip():
            continue
        fonts.append(p.font)
        for run in p.runs:
            if run.text.strip() and (len(p.runs) > 1 or run.font.size is not None):
                fonts.append(run.font)
    return fonts


def _observe_fonts(shapes: Sequence[Any]) -> list[Any]:
    fonts: list[Any] = []
    for s in shapes:
        if s.has_text_frame:
            fonts.extend(_text_frame_fonts(s.text_frame))
        if s.has_table:
            for row in s.table.rows:
                for cell in row.cells:
                    fonts.extend(_text_frame_fonts(cell.text_frame))
        elif s.has_chart:
            fonts.extend(_chart_fonts(s.chart))
    return fonts


def _is_valid_font_token(font: Any) -> bool:
    size = font.size
    return (
        isinstance(size, Length)
        and int(size) % 127 == 0
        and (size.centipoints / 100) in SlideMaster.ALLOWED_FONT_PTS
        and bool(font.name == SlideMaster.FONT_FAMILY_SECONDARY)
    )


def _assert_typography(shapes: Sequence[Any], tid: str) -> None:
    fonts = _observe_fonts(shapes)
    assert fonts, f"No typography observed in {tid}"
    bad = [(f.name, f.size) for f in fonts if not _is_valid_font_token(f)]
    assert not bad, f"Invalid font token in {tid}: {bad}"


def _assert_geometry(
    shapes: Sequence[Any],
    container: BoundingBox,
    tid: str,
    ctx: str,
) -> None:
    overhangs = [idx for idx, s in enumerate(shapes) if not _contains(container, s)]
    assert not overhangs, f"Overhang in {tid} ({ctx}):{overhangs[0]}"
    text_shapes = [
        (i, s) for i, s in enumerate(shapes) if s.has_text_frame and s.text_frame.text.strip()
    ]
    data_shapes = [(i, s) for i, s in enumerate(shapes) if s.has_chart or s.has_table]
    non_bg = {i for i, _ in text_shapes} | {i for i, _ in data_shapes}
    bg_shapes = [(i, s) for i, s in enumerate(shapes) if i not in non_bg]

    for group, label in ((text_shapes, "Textboxes"), (bg_shapes, "Background shapes")):
        overlaps = [(i1, i2) for (i1, s1), (i2, s2) in combinations(group, 2) if _overlaps(s1, s2)]
        assert not overlaps, f"{label} overlap in {tid} ({ctx}): {overlaps}"
    data_overlaps = [
        (di, oi)
        for di, d in data_shapes
        for oi, other in enumerate(shapes)
        if oi != di and _overlaps(d, other)
    ]
    assert not data_overlaps, f"Data overlap in {tid} ({ctx}): {data_overlaps}"
    card_collisions = [
        (ti, bi)
        for ti, t in text_shapes
        for bi, bg in bg_shapes
        if _overlaps(t, bg) and not _contains(bg, t)
    ]
    assert not card_collisions, (
        f"Textbox collides with card border in {tid} ({ctx}): {card_collisions}"
    )


def _split_eligible(spec: TemplateSpec, raw: BasePayload | Mapping[str, Any]) -> bool:
    try:
        obj = raw if isinstance(raw, BasePayload) else spec.payload_type.model_validate(raw)
        obj.validate_split_payload()
    except ValueError:
        return False
    return True


def _render_shapes(
    prs: Any,
    spec: TemplateSpec,
    render_fn: Callable[..., None],
    raw: BasePayload | Mapping[str, Any],
    box: BoundingBox,
) -> list[Any]:
    slide = add_clean_slide(prs)
    obj = raw if isinstance(raw, BasePayload) else spec.payload_type.model_validate(raw)
    render_fn(slide, obj, box)
    return list(slide.shapes)


def _assert_pane_render(
    prs: Any,
    tid: str,
    spec: TemplateSpec,
    raw: BasePayload | Mapping[str, Any],
    mode: devtools.LayoutMode,
    ctx: str,
) -> BoundingBox:
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    box = devtools.pane_box(spec, mode)
    shapes = _render_shapes(prs, spec, render_fn, raw, box)
    _assert_geometry(shapes, box, tid, ctx)
    _assert_typography(shapes, tid)
    if spec.supports_takeaway:
        tk_box = devtools.pane_box(spec, mode, with_takeaway=True)
        tk_shapes = _render_shapes(prs, spec, render_fn, raw, tk_box)
        _assert_geometry(tk_shapes, tk_box, tid, f"{ctx}:takeaway")
        _assert_typography(tk_shapes, tid)
    return box


def _assert_pptx_ooxml_invariants(prs: Any, ctx: str) -> None:
    """Verify fixed-box autofit omission, table tcPr/tblPr schema, and chart font tokens."""
    pptx_buf = io.BytesIO()
    prs.save(pptx_buf)
    allowed_szs = {str(round(pt * 100)) for pt in SlideMaster.ALLOWED_FONT_PTS}
    with zipfile.ZipFile(pptx_buf) as zf:
        for name in sorted(zf.namelist()):
            if name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                assert not root.findall(".//a:spAutoFit", OOXML_NS), ctx
                assert not root.findall(".//a:normAutofit", OOXML_NS), ctx
                for tbl in root.findall(".//a:tbl", OOXML_NS):
                    tbl_pr = tbl.find("a:tblPr", OOXML_NS)
                    assert tbl_pr is not None and tbl_pr.find("a:tableStyleId", OOXML_NS) is None
                    for tc_pr in tbl.findall(".//a:tc/a:tcPr", OOXML_NS):
                        tags = [el.tag.removeprefix(f"{{{A_NS}}}") for el in tc_pr]
                        assert tags[:4] == ["lnL", "lnR", "lnT", "lnB"] and len(tags) == 5
                        assert tags[4] in {"noFill", "solidFill"}
            elif name.startswith("ppt/charts/chart") and name.endswith(".xml"):
                for rpr in ET.fromstring(zf.read(name)).findall(".//a:defRPr", OOXML_NS):
                    latin = rpr.find("a:latin", OOXML_NS)
                    ea = rpr.find("a:ea", OOXML_NS)
                    assert rpr.attrib.get("sz") in allowed_szs, ctx
                    assert latin is not None
                    assert latin.attrib.get("typeface") == SlideMaster.FONT_FAMILY_SECONDARY, ctx
                    assert ea is not None
                    assert ea.attrib.get("typeface") == SlideMaster.FONT_FAMILY_PRIMARY, ctx


def _minimal_deck_json() -> bytes:
    first_slide = next(iter(TEMPLATE_SAMPLES.values())).primary_slide
    return (
        PresentationDeck(slides=(first_slide,)).model_dump_json(exclude_none=True).encode("utf-8")
    )


# ======================================================================
# 1. Architecture, DAG & Registry Bijection
# ======================================================================


def test_architecture_dag_and_universal_purity() -> None:
    """Verify 4-layer DAG, zero CORE-XX leakage, and template registry bijection."""
    allowed_dag = {
        "_ooxml": frozenset(),
        "models": frozenset(),
        "core_base": frozenset({"_ooxml"}),
        "core_charts": frozenset({"_ooxml", "core_base"}),
        "controller": frozenset({"core_base", "models", "importlib"}),
        "devtools": frozenset({"core_base", "core_charts", "models", "controller"}),
        "__main__": frozenset({"core_base", "models", "controller"}),
        "__init__": frozenset({"core_base", "models", "controller"}),
    }
    expected_tids = {
        f"CORE-{p.stem.removeprefix('render_core_').upper()}"
        for p in PKG_DIR.glob("render_core_*.py")
    }
    dispatch_table = controller.build_dynamic_dispatch_table()
    assert set(TEMPLATE_REGISTRY) == expected_tids
    assert set(dispatch_table) == expected_tids
    assert set(TEMPLATE_SAMPLES) == expected_tids

    for py_file in sorted(PKG_DIR.glob("*.py")):
        is_plugin = py_file.stem.startswith("render_core_")
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
        allowed = (
            frozenset({"core_base", "core_charts", "models"})
            if is_plugin
            else allowed_dag.get(py_file.stem, frozenset())
        )
        for target_mod in _extract_internal_imports(tree):
            assert target_mod in allowed, f"DAG violation in {py_file.name}: {target_mod}"
        own_tid = f"CORE-{py_file.stem.removeprefix('render_core_').upper()}" if is_plugin else None
        bad_tids = _forbidden_tids(tree, own_tid)
        assert not bad_tids, f"Forbidden CORE-XX in {py_file.name}: {bad_tids}"


# ======================================================================
# 2. XML & Numeric Safety Invariants
# ======================================================================


def test_xml_and_numeric_safety_invariants() -> None:
    """Verify SafeText rejects XML-illegal/oversized strings and FiniteFloat rejects non-finite values."""
    safe: TypeAdapter[str] = TypeAdapter(SafeText)
    for bad in ("\u2028\x85", "\t\t", "A" * (MAX_TEXT_LEN + 1), "\x00", "a\ud800b", "a\uffffb"):
        with pytest.raises(ValidationError):
            safe.validate_python(bad)

    ff: TypeAdapter[float] = TypeAdapter(FiniteFloat)
    for bad_num in (True, False, float("nan"), float("inf"), 10**400):
        with pytest.raises(ValidationError):
            ff.validate_python(bad_num)
    with pytest.raises(ValidationError):
        ff.validate_json("1" + "0" * 400)


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
def test_plugin_dual_validation(tid: str) -> None:
    """Verify per-field SafeText blank rejection and 1000-char passthrough across plugins."""
    spec = TEMPLATE_REGISTRY[tid]
    model_cls = spec.payload_type
    raw_sample = TEMPLATE_SAMPLES[tid].primary_payload.model_dump(mode="json")
    text_paths = frozenset(
        r.field_path for r in devtools.collect_all_rules() if r.template_id == tid
    )
    assert text_paths

    for target in sorted(text_paths):

        def _blank(p: str, v: str, t: str = target) -> str:
            return " \n " if p == t else v

        bad_blank = _map_text_fields(raw_sample, text_paths, _blank)
        with pytest.raises(ValidationError):
            model_cls.model_validate(bad_blank)

    seq = count()
    max_payload = _map_text_fields(
        raw_sample, text_paths, lambda _p, _v: f"{next(seq):04d}{'A' * (MAX_TEXT_LEN - 4)}"
    )
    model_cls.model_validate(max_payload)


# ======================================================================
# 4. Physical Geometry, OOXML & Metamorphic Typography Invariants
# ======================================================================


def test_standard_frame_geometry_and_typography() -> None:
    """Verify standard header/footer containment, non-overlap, takeaway shrink, and typography."""
    prs = create_presentation()
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)

    boxes: list[BoundingBox] = []
    for ctx, takeaway in (("frame", None), ("frame_takeaway", "次アクション：重点領域へ投資集中")):
        slide = add_clean_slide(prs)
        body_box = render_standard_frame(
            slide,
            "現状分析と最適化方針",
            "クラウド統合により運用コストを40%削減し、意思決定リードタイムを半減する",
            "出典: 社内試算 (2026年11月)",
            takeaway=takeaway,
        )
        shapes: list[Any] = list(slide.shapes)
        _assert_geometry(shapes, canvas, "CORE-COMMON", ctx)
        _assert_typography(shapes, "CORE-COMMON")
        assert _contains(canvas, body_box)
        assert all(not _overlaps(shape, body_box) for shape in shapes)
        boxes.append(body_box)
    assert boxes[1].height < boxes[0].height


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
def test_plugin_mode_geometry_and_font_invariance(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap, token typography, and font invariance per mode."""
    spec = TEMPLATE_REGISTRY[tid]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    prs = create_presentation()
    text_paths = frozenset(
        r.field_path for r in devtools.collect_all_rules() if r.template_id == tid
    )

    sample_set = TEMPLATE_SAMPLES[tid]
    for mode in devtools.modes_for_spec(spec):
        base_payload = (
            sample_set.primary_payload
            if mode == "single"
            else sample_set.effective_secondary_payload
        )
        raw_base = base_payload.model_dump(mode="json")
        box = _assert_pane_render(prs, tid, spec, base_payload, mode, f"{mode}:base")
        char_1 = _map_text_fields(raw_base, text_paths, _unique_char_mapper())
        shapes_1 = _render_shapes(prs, spec, render_fn, char_1, box)
        _assert_typography(shapes_1, tid)
        char_300 = _map_text_fields(
            char_1,
            text_paths,
            lambda _p, ch: (ch * METAMORPHIC_LONG_TEXT_LEN)[:METAMORPHIC_LONG_TEXT_LEN],
        )
        shapes_300 = _render_shapes(prs, spec, render_fn, char_300, box)
        _assert_typography(shapes_300, tid)
        assert [f.size for f in _observe_fonts(shapes_1)] == [
            f.size for f in _observe_fonts(shapes_300)
        ], f"Font drift in {tid} ({mode})"


@pytest.mark.parametrize(
    ("tid", "v_idx"),
    VARIANT_CASES,
    ids=[f"{tid}-v{v_idx}" for tid, v_idx in VARIANT_CASES],
)
def test_plugin_variant_geometry(tid: str, v_idx: int) -> None:
    """Verify 1 EMU containment, 2D non-overlap, and token typography per variant payload."""
    spec = TEMPLATE_REGISTRY[tid]
    raw_variant = TEMPLATE_SAMPLES[tid].variants[v_idx]
    prs = create_presentation()

    v_modes: list[devtools.LayoutMode] = ["single"]
    if spec.supports_split and _split_eligible(spec, raw_variant):
        v_modes.append("split_half")
        if spec.supports_narrow_pane:
            v_modes.append("split_narrow")
    for v_mode in v_modes:
        _assert_pane_render(prs, tid, spec, raw_variant, v_mode, f"variant[{v_idx}]:{v_mode}")


def test_unified_examples_deck_geometry_and_ooxml() -> None:
    """Verify full sample_deck.json end-to-end geometry, typography, and OOXML invariants."""
    deck = PresentationDeck.model_validate_json(
        (REPO_ROOT / "examples" / "sample_deck.json").read_bytes()
    )
    prs, _ = controller.generate_presentation(deck)
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    for idx, (sdef, slide) in enumerate(zip(deck.slides, prs.slides, strict=True), start=1):
        slide_shapes = list(slide.shapes)
        _assert_geometry(slide_shapes, canvas, sdef.template_id, f"sample_deck.json#{idx}")
        _assert_typography(slide_shapes, sdef.template_id)
    _assert_pptx_ooxml_invariants(prs, "sample_deck.json")


# ======================================================================
# 5. Reverse Calculation Monotonicity Invariant
# ======================================================================


def test_reverse_calculation_monotonicity() -> None:
    """Verify reverse-calculated character limits are monotonic across narrower split widths."""
    rules_by_key = {
        (r.template_id, r.layout_mode, r.field_path): r for r in devtools.collect_all_rules()
    }
    paths_by_tid: dict[str, set[str]] = {}
    for tid, _mode, fp in rules_by_key:
        paths_by_tid.setdefault(tid, set()).add(fp)

    for tid, spec in TEMPLATE_REGISTRY.items():
        for wider, narrower in pairwise(devtools.modes_for_spec(spec)):
            for fp in paths_by_tid[tid]:
                wlim, nlim = rules_by_key[(tid, wider, fp)], rules_by_key[(tid, narrower, fp)]
                assert nlim.rec_chars <= wlim.rec_chars, (tid, wider, narrower, fp)
                assert nlim.max_chars <= wlim.max_chars, (tid, wider, narrower, fp)


# ======================================================================
# 6. CLI Binary Pipe & Fail-Closed Exit Codes
# ======================================================================


def test_cli_stdin_stdout_pipe_and_telemetry(monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify STDIN->STDOUT binary pipe produces reloadable PPTX and STDERR summary JSON."""
    raw_json = _minimal_deck_json()
    in_buf, out_buf, err_buf = io.BytesIO(raw_json), io.BytesIO(), io.BytesIO()
    for attr, buf in (("stdin", in_buf), ("stdout", out_buf), ("stderr", err_buf)):
        monkeypatch.setattr(sys, attr, io.TextIOWrapper(buf, encoding="utf-8"))
    monkeypatch.setattr(sys, "argv", ["slide-engine"])
    with pytest.raises(SystemExit) as exc_pipe:
        main()
    assert exc_pipe.value.code == 0
    out_buf.seek(0)
    out_prs = Presentation(out_buf)
    assert len(out_prs.slides) == 1
    assert (out_prs.slide_width, out_prs.slide_height) == (
        SlideMaster.SLIDE_WIDTH,
        SlideMaster.SLIDE_HEIGHT,
    )
    telemetry = json.loads(err_buf.getvalue().decode("utf-8").strip().splitlines()[-1])
    assert telemetry["event"] == "deck_generation_summary"
    assert telemetry["rendered_slides"] == 1


@pytest.mark.parametrize(
    ("error_kind", "expected_code", "expected_event"),
    [
        ("invalid_json", 1, "validation_error"),
        ("invalid_utf8", 1, "validation_error"),
        ("cli_usage", 1, "cli_usage_error"),
        ("oversized_stdin", 1, "input_size_error"),
        ("engine_error", 2, "fatal_engine_error"),
        ("missing_input", 3, "io_error"),
        ("unwritable_output", 3, "io_error"),
    ],
)
def test_cli_fail_closed_exit_codes(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    error_kind: str,
    expected_code: int,
    expected_event: str,
) -> None:
    """Verify CLI input, usage, engine, and I/O errors fail closed with single-line JSON."""
    in_file, out_file = tmp_path / "in.json", tmp_path / "out.pptx"
    argv = ["slide-engine", "-i", str(in_file), "-o", str(out_file)]
    if error_kind == "invalid_json":
        in_file.write_text("{ invalid json }", encoding="utf-8")
    elif error_kind == "invalid_utf8":
        in_file.write_bytes(b"\xff\xfe\x00")
    elif error_kind == "cli_usage":
        argv = ["slide-engine", "--unknown-flag"]
    elif error_kind == "oversized_stdin":
        oversized = b" " * (controller.MAX_INPUT_BYTES + 1)
        monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(oversized), encoding="utf-8"))
        argv = ["slide-engine"]
    elif error_kind == "engine_error":
        monkeypatch.setattr(
            "slide_engine.__main__.generate_presentation",
            lambda _deck: (_ for _ in ()).throw(RuntimeError("engine boom")),
        )
        in_file.write_bytes(_minimal_deck_json())
    elif error_kind == "unwritable_output":
        in_file.write_bytes(_minimal_deck_json())
        out_file = tmp_path / "no_dir" / "nested" / "out.pptx"
        argv = ["slide-engine", "-i", str(in_file), "-o", str(out_file)]

    monkeypatch.setattr(sys, "argv", argv)
    with pytest.raises(SystemExit) as exc_cli:
        main()
    assert exc_cli.value.code == expected_code
    captured = capsys.readouterr()
    assert captured.out == ""
    assert "deck_generation_summary" not in captured.err
    lines = captured.err.strip().splitlines()
    assert len(lines) == 1
    assert json.loads(lines[0])["event"] == expected_event

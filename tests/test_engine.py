"""Essential invariant and boundary contract test suite for Slide Engine."""

from __future__ import annotations

import ast
import io
import json
import math
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Mapping, Sequence
from itertools import combinations, count, pairwise
from pathlib import Path
from typing import Any, Final, Literal, cast

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Length
from pydantic import BaseModel, TypeAdapter, ValidationError

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.controller import (
    PresentationDeck,
    SlideDefinition,
    get_template_registry,
    render_standard_frame,
)
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableBorderSpec,
    TableCell,
    TableCellStyle,
    add_clean_slide,
    create_presentation,
    notify_layout,
    observe_layout,
    set_first_slide_number,
)
from slide_engine.core_charts import (
    MAX_CHART_SERIES,
    MAX_COMBO_BAR_SERIES,
    ChartStyle,
    ComboChartStyle,
    DecimalPlaces,
    add_chart,
    add_combo_chart,
    validate_chart_inputs,
    validate_combo_chart_inputs,
)
from slide_engine.models import (
    MAX_TEXT_LEN,
    AsciiText,
    BasePayload,
    FiniteFloat,
    SafeText,
    StrictIntLiteral,
    TemplateSpec,
    UnitText,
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
C_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/chart"
OOXML_NS: Final[dict[str, str]] = {"a": A_NS, "c": C_NS}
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


def _render_chart_xml(
    chart_type: XL_CHART_TYPE,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float]]],
    style: ChartStyle,
) -> ET.Element:
    prs = create_presentation()
    add_chart(
        add_clean_slide(prs),
        chart_type,
        SlideMaster.CONTENT_BOX,
        categories,
        series,
        style,
    )
    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(buf) as zf:
        chart_xml = next(n for n in zf.namelist() if n.startswith("ppt/charts/chart"))
        return ET.fromstring(zf.read(chart_xml))


def _assert_slide_ooxml_schema(prs: Any, ctx: str) -> None:
    """Verify fixed-box text frames omit autofit and tables follow ECMA-376 tcPr/tblPr rules."""
    pptx_buf = io.BytesIO()
    prs.save(pptx_buf)
    with zipfile.ZipFile(pptx_buf) as zf:
        for name in sorted(zf.namelist()):
            if not (name.startswith("ppt/slides/slide") and name.endswith(".xml")):
                continue
            root = ET.fromstring(zf.read(name))
            assert not root.findall(".//a:spAutoFit", OOXML_NS), ctx
            assert not root.findall(".//a:normAutofit", OOXML_NS), ctx
            for tbl in root.findall(".//a:tbl", OOXML_NS):
                tbl_pr = tbl.find("a:tblPr", OOXML_NS)
                assert tbl_pr is not None and tbl_pr.find("a:tableStyleId", OOXML_NS) is None, ctx
                for tc_pr in tbl.findall(".//a:tc/a:tcPr", OOXML_NS):
                    tags = [el.tag.removeprefix(f"{{{A_NS}}}") for el in tc_pr]
                    assert (
                        tags[:4] == ["lnL", "lnR", "lnT", "lnB"]
                        and len(tags) == 5
                        and tags[4] in {"noFill", "solidFill"}
                    ), ctx


def _assert_chart_ooxml_typography(prs: Any, ctx: str) -> None:
    """Verify every chart XML defRPr across the presentation enforces design font tokens."""
    pptx_buf = io.BytesIO()
    prs.save(pptx_buf)
    allowed_szs = {str(round(pt * 100)) for pt in SlideMaster.ALLOWED_FONT_PTS}
    with zipfile.ZipFile(pptx_buf) as zf:
        for name in sorted(zf.namelist()):
            if not (name.startswith("ppt/charts/chart") and name.endswith(".xml")):
                continue
            root = ET.fromstring(zf.read(name))
            for rpr in root.findall(".//a:defRPr", OOXML_NS):
                assert rpr.attrib.get("sz") in allowed_szs, (ctx, name)
                assert _xml_val(rpr, "a:latin", "typeface") == SlideMaster.FONT_FAMILY_SECONDARY, (
                    ctx,
                    name,
                )
                assert _xml_val(rpr, "a:ea", "typeface") == SlideMaster.FONT_FAMILY_PRIMARY, (
                    ctx,
                    name,
                )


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
# 2. Foundation Fail-Fast Boundary & OOXML Contracts
# ======================================================================


def test_foundation_fail_fast_contracts() -> None:
    """Verify core_base and core_charts primitives reject invalid inputs with one guard per contract."""
    cbox = SlideMaster.CONTENT_BOX
    prs = create_presentation()
    slide = add_clean_slide(prs)
    w_half = Length(int(cbox.width) // 2)
    w_other = Length(int(cbox.width) - int(w_half))
    rem_w = Length(int(cbox.width) - int(Inches(0.5)))
    col, line, s100 = (
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        XL_CHART_TYPE.LINE_MARKERS,
        XL_CHART_TYPE.COLUMN_STACKED_100,
    )
    cs = ChartStyle()
    ccs = ComboChartStyle("億円", "%")
    s1 = (("S1", (1.0,)),)
    cats2 = ("FY25", "FY26")
    bars1 = (("B1", (100.0, 120.0)),)
    lines1 = ("L1", (8.5, 10.2))
    too_many = tuple((f"S{i}", (float(i),)) for i in range(1, MAX_CHART_SERIES + 2))
    too_many_bars = tuple((f"B{i}", (1.0, 2.0)) for i in range(MAX_COMBO_BAR_SERIES + 1))
    b_pri, b_acc = TableBorderSpec("primary"), TableBorderSpec("accent")

    def _tbl(
        rows: Any, cw: Sequence[Length] = (cbox.width,), rh: Sequence[Length] = (cbox.height,)
    ) -> None:
        ShapeBuilder.add_table(slide, cbox, rows, col_widths=cw, row_heights=rh)

    for call in (
        lambda: BoundingBox(Length(-1), Length(0), Inches(1), Inches(1)),
        lambda: BoundingBox(Length(0), Length(0), Length(0), Inches(1)),
        lambda: BoundingBox(cast(Any, False), Length(0), Inches(1), Inches(1)),
        lambda: BoundingBox(Length(0), Length(0), cast(Any, 1.5), Inches(1)),
        lambda: cbox.sub_grid(0, 1, Inches(0)),
        lambda: cbox.sub_grid(cast(Any, True), 1, Inches(0)),
        lambda: cbox.center_vertical(Length(0)),
        lambda: cbox.align_right(Length(0)),
        lambda: cbox.inset((Length(-1), Length(0)), Length(0)),
        lambda: cbox.inset(cbox.width, Length(0)),
        lambda: cbox.split_horizontal_weights((), Inches(0)),
        lambda: cbox.split_horizontal_weights((cast(Any, True), 1), Inches(0)),
        lambda: cbox.split_horizontal_weights((1, 1), cbox.width),
        lambda: cbox.split_vertical_weights((), Inches(0)),
        lambda: cbox.split_vertical_weights((1, 1), cbox.height),
        lambda: ParagraphSpec("x", font_pt=11.5),
        lambda: ParagraphSpec("x", color_key=cast(Any, "invalid")),
        lambda: ParagraphSpec("x", is_heading=True, is_bullet=True),
        lambda: ParagraphSpec("x", space_after_pt=-1.0),
        lambda: ParagraphSpec("x", space_after_pt=float("nan")),
        lambda: ParagraphSpec("x", space_after_pt=cast(Any, True)),
        lambda: ParagraphSpec("x", max_lines=0),
        lambda: ParagraphSpec("x", alignment=cast(Any, "invalid")),
        lambda: TableBorderSpec("primary", width_pt=0.0),
        lambda: TableBorderSpec("primary", width_pt=float("nan")),
        lambda: TableBorderSpec(cast(Any, "invalid")),
        lambda: TableCellStyle(pad_y=Length(-1)),
        lambda: TableCellStyle(bg_color=cast(Any, "invalid")),
        lambda: TableCellStyle(vertical_anchor=cast(Any, "invalid")),
        lambda: TableCell(col_span=0),
        lambda: ShapeBuilder.add_shape(slide, cast(Any, "invalid"), cbox, "primary"),
        lambda: ShapeBuilder.add_shape(
            slide, MSO_SHAPE.CHEVRON, cbox, "primary", adjustment=float("nan")
        ),
        lambda: ShapeBuilder.add_shape(slide, MSO_SHAPE.CHEVRON, cbox, "primary", adjustment=1.5),
        lambda: ShapeBuilder.add_shape(slide, MSO_SHAPE.RECTANGLE, cbox, "primary", adjustment=0.2),
        lambda: ShapeBuilder.add_rect(slide, cbox, cast(Any, "invalid")),
        lambda: ShapeBuilder.add_textbox(slide, cbox, ()),
        lambda: ShapeBuilder.add_textbox(
            slide, cbox, ParagraphSpec("x"), vertical_anchor=cast(Any, "invalid")
        ),
        lambda: notify_layout(cbox, ()),
        lambda: set_first_slide_number(prs, -1),
        lambda: render_standard_frame(slide, "   ", "L"),
        lambda: render_standard_frame(slide, "T", ""),
        lambda: render_standard_frame(slide, "T", "L", "   "),
        lambda: render_standard_frame(slide, "T", "L", takeaway=" \t "),
        lambda: ChartStyle(data_label_mode=cast(Any, "invalid")),
        lambda: ChartStyle(unit="   "),
        lambda: ChartStyle(subtitle="   "),
        lambda: ChartStyle(highlight_series_index=0, highlight_category_index=0),
        lambda: ChartStyle(highlight_series_index=-1),
        lambda: ChartStyle(data_label_mode="highlight_only"),
        lambda: ChartStyle(decimal_places=cast(Any, 3)),
        lambda: ChartStyle(decimal_places=cast(Any, True)),
        lambda: ComboChartStyle("   ", "%"),
        lambda: ComboChartStyle("億円", "   "),
        lambda: ComboChartStyle("億円", "%", subtitle="   "),
        lambda: ComboChartStyle("億円", "%", data_label_mode=cast(Any, "invalid")),
        lambda: ComboChartStyle("億円", "%", line_decimal_places=cast(Any, True)),
        lambda: validate_chart_inputs(XL_CHART_TYPE.PIE, ("A",), s1, cs),
        lambda: validate_chart_inputs(col, (), (("S1", ()),), cs),
        lambda: validate_chart_inputs(col, ("   ",), s1, cs),
        lambda: validate_chart_inputs(col, ("A",), (), cs),
        lambda: validate_chart_inputs(col, ("A",), (("   ", (1.0,)),), cs),
        lambda: validate_chart_inputs(col, ("A",), too_many, cs),
        lambda: validate_chart_inputs(col, ("A", "B"), s1, cs),
        lambda: validate_chart_inputs(col, ("A",), (("S1", (float("nan"),)),), cs),
        lambda: validate_chart_inputs(col, ("A",), (("S1", (cast(Any, True),)),), cs),
        lambda: validate_chart_inputs(s100, ("A",), s1, ChartStyle(unit="億円")),
        lambda: validate_chart_inputs(s100, ("A",), (("S1", (-1.0,)),), cs),
        lambda: validate_chart_inputs(s100, ("A",), (("S1", (0.0,)),), cs),
        lambda: validate_chart_inputs(col, ("A",), s1, ChartStyle(highlight_series_index=0)),
        lambda: validate_chart_inputs(col, ("A",), s1, ChartStyle(highlight_series_index=1)),
        lambda: validate_chart_inputs(
            col, ("A",), (("S1", (1.0,)), ("S2", (2.0,))), ChartStyle(highlight_category_index=0)
        ),
        lambda: validate_chart_inputs(line, ("A",), s1, ChartStyle(highlight_category_index=0)),
        lambda: validate_chart_inputs(col, ("A",), s1, ChartStyle(highlight_category_index=1)),
        lambda: validate_chart_inputs(s100, ("A",), s1, ChartStyle(decimal_places=2)),
        lambda: validate_chart_inputs(
            col, ("A", "B"), (("S1", (1.0, 2.0)),), ChartStyle(data_label_mode="endpoints")
        ),
        lambda: validate_chart_inputs(line, ("A",), s1, ChartStyle(data_label_mode="endpoints")),
        lambda: validate_combo_chart_inputs(cats2, (), lines1, ccs),
        lambda: validate_combo_chart_inputs(cats2, too_many_bars, lines1, ccs),
        lambda: validate_combo_chart_inputs(cats2, (("B1", (1.0,)),), lines1, ccs),
        lambda: validate_combo_chart_inputs(("FY25",), bars1, ("L1", (1.0,)), ccs),
        lambda: add_chart(
            slide,
            col,
            BoundingBox(Length(0), Length(0), Inches(0.5), Inches(2)),
            ("A", "B"),
            (("S1", (1.0, 2.0)), ("S2", (3.0, 4.0))),
            cs,
        ),
        lambda: add_combo_chart(
            slide,
            BoundingBox(Length(0), Length(0), Inches(0.5), Inches(2)),
            cats2,
            bars1,
            lines1,
            ccs,
        ),
        lambda: _tbl(()),
        lambda: _tbl(((TableCell(),),), rh=(cbox.height, Inches(1))),
        lambda: _tbl(((TableCell(col_span=2),),)),
        lambda: _tbl(((TableCell(),),), cw=(Length(0),)),
        lambda: _tbl(((TableCell(),),), cw=(Length(int(cbox.width) - 10),)),
        lambda: _tbl(
            ((TableCell((), TableCellStyle(pad_x=Inches(0.30)), col_span=2), TableCell()),),
            cw=(Inches(0.25), Inches(0.25), rem_w),
        ),
        lambda: _tbl(
            (
                (
                    TableCell(style=TableCellStyle(border_right=b_pri)),
                    TableCell(style=TableCellStyle(border_left=b_acc)),
                ),
            ),
            cw=(w_half, w_other),
        ),
    ):
        with pytest.raises(ValueError):
            call()
    assert len(slide.shapes) == 0


def _xml_val(root: ET.Element, xpath: str, attr: str = "val") -> str | None:
    el = root.find(xpath, OOXML_NS)
    return el.attrib.get(attr) if el is not None else None


def test_chart_ooxml_schema_invariants() -> None:
    """Verify chart OOXML schema ordering and 100% stacked normalization."""
    hl_root = _render_chart_xml(
        XL_CHART_TYPE.BAR_CLUSTERED,
        ("Q1", "Q2"),
        (("売上", (-1.5, 3.0)),),
        ChartStyle(data_label_mode="highlight_only", highlight_category_index=0),
    )
    d_pt = hl_root.find(".//c:ser/c:dPt", OOXML_NS)
    assert d_pt is not None
    pt_tags = [el.tag.removeprefix(f"{{{C_NS}}}") for el in d_pt]
    assert pt_tags.index("idx") < pt_tags.index("invertIfNegative") < pt_tags.index("spPr")
    assert _xml_val(d_pt, "c:invertIfNegative") == "0"
    assert _xml_val(hl_root, ".//c:catAx/c:scaling/c:orientation") == "maxMin"
    assert _xml_val(hl_root, ".//c:catAx/c:crosses") == "max"
    assert _xml_val(hl_root, ".//c:valAx/c:crosses") == "autoZero"

    stk_root = _render_chart_xml(
        XL_CHART_TYPE.COLUMN_STACKED_100,
        ("C1", "C2"),
        (("S1", (1.0, 0.4)), ("S2", (2.0, 99.6))),
        ChartStyle(data_label_mode="all", decimal_places=0),
    )
    assert _xml_val(stk_root, ".//c:barChart/c:overlap") == "100"
    series_vals = [
        [float(v.text) for v in ser.findall("c:val//c:pt/c:v", OOXML_NS) if v.text]
        for ser in stk_root.findall(".//c:ser", OOXML_NS)
    ]
    assert all(pytest.approx(s1 + s2) == 1.0 for s1, s2 in zip(*series_vals, strict=True))


def test_combo_chart_ooxml_schema_invariants() -> None:
    """Verify dual-axis combo chart 4-axis wiring, synchronized scales, and white-backed labels."""
    prs = create_presentation()
    add_combo_chart(
        add_clean_slide(prs),
        SlideMaster.CONTENT_BOX,
        ("FY25", "FY26", "FY27"),
        (("成長事業", (120.0, 160.0, 210.0)), ("既存事業", (180.0, 170.0, 155.0))),
        ("営業利益率", (8.5, 11.2, 14.8)),
        ComboChartStyle("億円", "%", data_label_mode="line_endpoints"),
    )
    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(buf) as zf:
        assert any(n.startswith("ppt/embeddings/") and n.endswith(".xlsx") for n in zf.namelist())
        combo_root = ET.fromstring(zf.read("ppt/charts/chart1.xml"))
    assert combo_root.find(".//c:externalData", OOXML_NS) is not None
    plot_area = combo_root.find(".//c:plotArea", OOXML_NS)
    assert plot_area is not None
    pa_tags = [el.tag.removeprefix(f"{{{C_NS}}}") for el in plot_area]
    assert pa_tags.index("barChart") < pa_tags.index("lineChart") < pa_tags.index("catAx")
    cat_axes, val_axes = (
        plot_area.findall("c:catAx", OOXML_NS),
        plot_area.findall("c:valAx", OOXML_NS),
    )
    assert len(cat_axes) == 2 and len(val_axes) == 2
    for chart_tag, c_ax, v_ax in (
        ("c:barChart", cat_axes[0], val_axes[0]),
        ("c:lineChart", cat_axes[1], val_axes[1]),
    ):
        chart_el = plot_area.find(chart_tag, OOXML_NS)
        assert chart_el is not None
        ax_ids = [ax.attrib["val"] for ax in chart_el.findall("c:axId", OOXML_NS)]
        assert all(int(ax_id) > 0 for ax_id in ax_ids)
        assert ax_ids == [_xml_val(c_ax, "c:axId"), _xml_val(v_ax, "c:axId")]
        assert _xml_val(c_ax, "c:crossAx") == ax_ids[1]
        assert _xml_val(v_ax, "c:crossAx") == ax_ids[0]
    assert _xml_val(cat_axes[1], "c:axPos") == "t"
    assert _xml_val(cat_axes[1], "c:delete") == "1"
    assert _xml_val(cat_axes[1], "c:crosses") == "max"
    assert _xml_val(val_axes[1], "c:axPos") == "r"
    assert _xml_val(val_axes[1], "c:delete") == "0"
    assert _xml_val(val_axes[1], "c:crosses") == "max"
    divisions = []
    for v_ax in val_axes:
        assert _xml_val(v_ax, "c:scaling/c:min") == "0.0"
        raw_max, raw_unit = _xml_val(v_ax, "c:scaling/c:max"), _xml_val(v_ax, "c:majorUnit")
        assert raw_max is not None and raw_unit is not None
        ax_max, ax_unit = float(raw_max), float(raw_unit)
        assert ax_max > 0.0 and ax_unit > 0.0
        div = round(ax_max / ax_unit)
        assert ax_max == pytest.approx(ax_unit * div)
        divisions.append(div)
    assert divisions[0] == divisions[1] and divisions[0] in (4, 5)


def test_combo_chart_data_label_invariants() -> None:
    """Verify combo bar INSIDE_BASE zero-suppressing labels and semi-transparent line labels."""
    prs = create_presentation()
    add_combo_chart(
        add_clean_slide(prs),
        SlideMaster.CONTENT_BOX,
        ("FY25", "FY26", "FY27"),
        (("成長事業", (120.0, 160.0, 210.0)), ("既存事業", (180.0, 170.0, 155.0))),
        ("営業利益率", (8.5, 11.2, 14.8)),
        ComboChartStyle("億円", "%", data_label_mode="line_endpoints"),
    )
    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(buf) as zf:
        combo_root = ET.fromstring(zf.read("ppt/charts/chart1.xml"))
    plot_area = combo_root.find(".//c:plotArea", OOXML_NS)
    assert plot_area is not None
    bar_sers = plot_area.findall("c:barChart/c:ser", OOXML_NS)
    assert len(bar_sers) == 2
    for bar_ser in bar_sers:
        bar_dls = bar_ser.find("c:dLbls", OOXML_NS)
        assert bar_dls is not None
        assert _xml_val(bar_dls, "c:dLblPos") == "inBase"
        assert _xml_val(bar_dls, "c:showVal") == "1"
        bar_num_fmt = bar_dls.find("c:numFmt", OOXML_NS)
        assert bar_num_fmt is not None
        fmt_code = bar_num_fmt.attrib.get("formatCode", "")
        assert fmt_code.startswith("[>0]") and fmt_code.endswith(';""')
    pt_lbls = plot_area.findall("c:lineChart/c:ser/c:dLbls/c:dLbl", OOXML_NS)
    assert [_xml_val(lbl, "c:idx") for lbl in pt_lbls] == ["0", "2"]
    for lbl in pt_lbls:
        lbl_tags = [el.tag.removeprefix(f"{{{C_NS}}}") for el in lbl]
        fill_clr = lbl.find("c:spPr/a:solidFill/a:srgbClr", OOXML_NS)
        assert fill_clr is not None and fill_clr.attrib.get("val") == "FFFFFF"
        assert (
            lbl_tags.index("numFmt")
            < lbl_tags.index("spPr")
            < lbl_tags.index("txPr")
            < lbl_tags.index("dLblPos")
            < lbl_tags.index("showVal")
        )
        assert _xml_val(lbl, "c:showVal") == "1"


def test_combo_chart_tiny_major_unit_format() -> None:
    """Verify tiny-scale combo axes expand decimal precision beyond 2 places to avoid duplicate ticks."""
    prs = create_presentation()
    add_combo_chart(
        add_clean_slide(prs),
        SlideMaster.CONTENT_BOX,
        ("Q1", "Q2", "Q3"),
        (("件数", (10.0, 20.0, 30.0)),),
        ("微小指標", (0.005, 0.012, 0.020)),
        ComboChartStyle("件", "%"),
    )
    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(buf) as zf:
        combo_root = ET.fromstring(zf.read("ppt/charts/chart1.xml"))
    sec_val_ax = combo_root.findall(".//c:plotArea/c:valAx", OOXML_NS)[1]
    num_fmt = sec_val_ax.find("c:numFmt", OOXML_NS)
    assert num_fmt is not None and num_fmt.attrib.get("formatCode") == "#,##0.000"


def test_chart_single_series_omits_legend_layout_notification() -> None:
    """Verify observe_layout omits series names for single-series charts without legends."""
    prs = create_presentation()
    seen: list[str] = []
    with observe_layout(lambda _box, specs: seen.extend(s.text or "" for s in specs)):
        for series, expected in (
            ((("S1", (1.0, 2.0)),), ["C1", "C2"]),
            ((("S1", (1.0, 2.0)), ("S2", (3.0, 4.0))), ["C1", "C2", "S1", "S2"]),
        ):
            seen.clear()
            add_chart(
                add_clean_slide(prs),
                XL_CHART_TYPE.COLUMN_CLUSTERED,
                SlideMaster.CONTENT_BOX,
                ("C1", "C2"),
                series,
                ChartStyle(data_label_mode="all"),
            )
            assert seen == expected


@pytest.mark.parametrize(
    ("chart_type", "values", "decimal_places", "expected_axis_fmt"),
    [
        (XL_CHART_TYPE.LINE_MARKERS, (1000.0, 1005.0), None, "#,##0.0"),
        (XL_CHART_TYPE.LINE_MARKERS, (1000.0, 1000.0), None, "#,##0"),
        (XL_CHART_TYPE.COLUMN_CLUSTERED, (1.0, 3.0), None, "General"),
        (XL_CHART_TYPE.COLUMN_CLUSTERED, (0.0, 950.0), None, "#,##0"),
        (XL_CHART_TYPE.LINE_MARKERS, (99.1, 99.9), 1, "#,##0.0"),
        (XL_CHART_TYPE.LINE_MARKERS, (99.1, 99.3), 1, "#,##0.00"),
        (XL_CHART_TYPE.LINE_MARKERS, (0.12, 0.85), 2, "#,##0.00"),
    ],
)
def test_chart_axis_number_format_invariants(
    chart_type: XL_CHART_TYPE,
    values: tuple[float, float],
    decimal_places: DecimalPlaces | None,
    expected_axis_fmt: str,
) -> None:
    """Verify value axis number formats avoid comma loss and duplicate integer ticks across spans."""
    root = _render_chart_xml(
        chart_type,
        ("C1", "C2"),
        (("S1", values),),
        ChartStyle(data_label_mode="none", decimal_places=decimal_places),
    )
    assert _xml_val(root, ".//c:valAx/c:numFmt", "formatCode") == expected_axis_fmt


@pytest.mark.parametrize(
    "case",
    [
        lambda: ChartStyle(unit="億円(連結)"),
        lambda: ChartStyle(unit="億円（連結）"),
        lambda: ComboChartStyle("億円(連結)", "%"),
        lambda: ComboChartStyle("億円", "%（対売上）"),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A", "A"),
            (("S1", (1.0, 2.0)),),
            ChartStyle(),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A", " A "),
            (("S1", (1.0, 2.0)),),
            ChartStyle(),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A", "B"),
            (("S1", (1.0, 2.0)), (" S1 ", (3.0, 4.0))),
            ChartStyle(),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("FY26", "ＦＹ２６"),
            (("S1", (1.0, 2.0)),),
            ChartStyle(),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A", "B"),
            (("Sales", (1.0, 2.0)), ("sales", (3.0, 4.0))),
            ChartStyle(),
        ),
        lambda: validate_combo_chart_inputs(
            ("Q1", " Q1 ", "Q3"),
            (("B1", (1.0, 2.0, 3.0)),),
            ("L1", (1.0, 2.0, 3.0)),
            ComboChartStyle("億円", "%"),
        ),
        lambda: validate_combo_chart_inputs(
            ("FY26", "ｆｙ２６", "FY28"),
            (("B1", (1.0, 2.0, 3.0)),),
            ("L1", (1.0, 2.0, 3.0)),
            ComboChartStyle("億円", "%"),
        ),
        lambda: validate_combo_chart_inputs(
            ("Q1", "Q2", "Q3"),
            (("B1", (1.0, 2.0, 3.0)), (" B1 ", (2.0, 3.0, 4.0))),
            ("L1", (1.0, 2.0, 3.0)),
            ComboChartStyle("億円", "%"),
        ),
        lambda: validate_combo_chart_inputs(
            ("Q1", "Q2", "Q3"),
            (("Rev", (1.0, 2.0, 3.0)), ("ＲＥＶ", (2.0, 3.0, 4.0))),
            ("L1", (1.0, 2.0, 3.0)),
            ComboChartStyle("億円", "%"),
        ),
        lambda: validate_combo_chart_inputs(
            ("Q1", "Q2", "Q3"),
            (("共通名", (1.0, 2.0, 3.0)),),
            ("共通名", (1.0, 2.0, 3.0)),
            ComboChartStyle("億円", "%"),
        ),
        lambda: validate_combo_chart_inputs(
            ("Q1", "Q2", "Q3"),
            (("B1", (-0.1, 2.0, 3.0)),),
            ("L1", (1.0, 2.0, 3.0)),
            ComboChartStyle("億円", "%"),
        ),
        lambda: validate_combo_chart_inputs(
            ("Q1", "Q2", "Q3"),
            (("B1", (1.0, 2.0, 3.0)), ("B2", (2.0, 3.0, 4.0))),
            ("L1", (1.0, 2.0, 3.0)),
            ComboChartStyle("億円", "%", data_label_mode="line_all"),
        ),
        lambda: ComboChartStyle("億円", "%", data_label_mode=cast(Any, "bar_all")),
        lambda: ComboChartStyle("億円", "億円"),
        lambda: ComboChartStyle(" % ", "％"),
        lambda: ComboChartStyle("ms", "MS"),
        lambda: ComboChartStyle("億円", "%", data_label_mode=cast(Any, "none")),
        lambda: validate_combo_chart_inputs(
            ("Q1", "Q2", "Q3"),
            (("B1", (1.0, 2.0, 3.0)),),
            ("L1", (-0.1, 2.0, 3.0)),
            ComboChartStyle("億円", "%"),
        ),
    ],
)
def test_chart_uniqueness_unit_and_combo_fail_fast_contracts(case: Callable[[], Any]) -> None:
    """Verify uniqueness, unit parentheses, and combo sign/label contracts reject invalid inputs."""
    with pytest.raises(ValueError):
        case()


def test_zero_only_bar_chart_pins_minimum_scale() -> None:
    """Verify all-zero bar charts pin minimum_scale=0.0 and non-positive bars pin maximum_scale=0.0."""
    cats = ("Q1", "Q2", "Q3")
    zeros = (0.0, 0.0, 0.0)
    for chart_type in (XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED):
        slide = add_clean_slide(create_presentation())
        add_chart(slide, chart_type, SlideMaster.CONTENT_BOX, cats, (("S1", zeros),), ChartStyle())
        chart = next(cast(Any, s).chart for s in slide.shapes if s.has_chart)
        assert chart.value_axis.minimum_scale == 0.0
        assert chart.value_axis.maximum_scale is None

    combo_prs = create_presentation()
    add_combo_chart(
        add_clean_slide(combo_prs),
        SlideMaster.CONTENT_BOX,
        cats,
        (("B1", zeros),),
        ("L1", (1.0, 2.0, 3.0)),
        ComboChartStyle("億円", "%"),
    )
    buf = io.BytesIO()
    combo_prs.save(buf)
    with zipfile.ZipFile(buf) as zf:
        combo_root = ET.fromstring(zf.read("ppt/charts/chart1.xml"))
    combo_val_axes = combo_root.findall(".//c:plotArea/c:valAx", OOXML_NS)
    assert len(combo_val_axes) == 2
    zero_divs = []
    for ax in combo_val_axes:
        assert _xml_val(ax, "c:scaling/c:min") == "0.0"
        raw_max, raw_unit = _xml_val(ax, "c:scaling/c:max"), _xml_val(ax, "c:majorUnit")
        assert raw_max is not None and raw_unit is not None
        ax_max, ax_unit = float(raw_max), float(raw_unit)
        assert ax_max > 0.0 and ax_unit > 0.0
        zero_divs.append(round(ax_max / ax_unit))
    assert zero_divs[0] == zero_divs[1] and zero_divs[0] in (4, 5)

    neg_slide = add_clean_slide(create_presentation())
    add_chart(
        neg_slide,
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        SlideMaster.CONTENT_BOX,
        cats,
        (("S1", (-3.0, 0.0, -1.0)),),
        ChartStyle(),
    )
    neg_chart = next(cast(Any, s).chart for s in neg_slide.shapes if s.has_chart)
    assert neg_chart.value_axis.maximum_scale == 0.0
    assert neg_chart.value_axis.minimum_scale is None


def test_shape_builder_table_and_slidenum_contracts() -> None:
    """Verify sub_grid/weight partition, merged-cell border schema, and UUIDv5 slide numbers."""
    cbox = SlideMaster.CONTENT_BOX
    grid_cells = cbox.sub_grid(3, 3, Inches(0.1))
    assert grid_cells[-1].right == cbox.right and grid_cells[-1].bottom == cbox.bottom
    raw_box = BoundingBox(cast(Any, 0), cast(Any, 0), cast(Any, 100), cast(Any, 100))
    v_hs = [int(b.height) for b in raw_box.split_vertical_weights((1, 1, 1), Length(0))]
    assert isinstance(raw_box.width, Length) and sum(v_hs) == 100 and max(v_hs) - min(v_hs) <= 1

    mutable_specs = [ParagraphSpec("セル")]
    frozen_cell = TableCell(mutable_specs)
    mutable_specs.clear()
    assert len(frozen_cell.specs) == 1

    prs = create_presentation()
    rem_w = Length(int(cbox.width) - int(Inches(0.5)))
    s1, s2 = add_clean_slide(prs), add_clean_slide(prs)
    merged_style = TableCellStyle(pad_x=Inches(0.18), border_right=TableBorderSpec("primary"))
    ShapeBuilder.add_table(
        s1,
        cbox,
        ((TableCell((), merged_style, col_span=2), TableCell()),),
        col_widths=(Inches(0.25), Inches(0.25), rem_w),
        row_heights=(cbox.height,),
    )
    _assert_slide_ooxml_schema(prs, "merged_narrow_cols")

    ShapeBuilder.add_slide_number(s1, cbox)
    ShapeBuilder.add_slide_number(s2, cbox)
    prs_dup = create_presentation()
    ShapeBuilder.add_slide_number(add_clean_slide(prs_dup), cbox)
    guid_re = re.compile(
        r"^\{[0-9A-F]{8}-[0-9A-F]{4}-5[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$"
    )

    def _slidenum_ids(target_prs: Any) -> tuple[list[str], ET.Element]:
        buf = io.BytesIO()
        target_prs.save(buf)
        with zipfile.ZipFile(buf) as zf:
            names = sorted(n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
            roots = [ET.fromstring(zf.read(name)) for name in names]
            ids = [
                fld.attrib["id"]
                for root in roots
                for fld in root.findall(".//a:fld[@type='slidenum']", OOXML_NS)
            ]
            return ids, roots[0]

    (slide_ids, s1_xml), (dup_ids, _) = _slidenum_ids(prs), _slidenum_ids(prs_dup)
    assert _xml_val(s1_xml, ".//a:tc[@gridSpan='2']/a:tcPr/a:lnR/a:solidFill/a:srgbClr") == str(
        SlideMaster.COLORS["primary"]
    )
    assert len(slide_ids) == 2 and slide_ids[0] != slide_ids[1]
    assert all(guid_re.match(gid) for gid in slide_ids)
    assert dup_ids == [slide_ids[0]]


def test_primitive_type_fail_fast_contracts() -> None:
    """Verify SafeText, FiniteFloat, and StrictIntLiteral boundary contracts."""
    adapter: TypeAdapter[str] = TypeAdapter(SafeText)
    for bad in (
        "\u2028\x85",
        "\t\t",
        "A" * (MAX_TEXT_LEN + 1),
        "\x00",
        "a\x0bb",
        "a\ud800b",
        "a\uffffb",
    ):
        with pytest.raises(ValidationError):
            adapter.validate_python(bad)
    assert adapter.validate_python("A\tB\t\tC") == "A B C"

    ff_adapter: TypeAdapter[float] = TypeAdapter(FiniteFloat)
    assert ff_adapter.validate_python(0) == 0.0
    assert isinstance(ff_adapter.validate_python(-10), float)
    for bad_num in (True, False, "10", float("nan"), float("inf"), 10**400, -(10**400)):
        with pytest.raises(ValidationError):
            ff_adapter.validate_python(bad_num)
    with pytest.raises(ValidationError):
        ff_adapter.validate_json("1" + "0" * 400)

    lit_adapter: TypeAdapter[int] = TypeAdapter(StrictIntLiteral[Literal[0, 1, 2]])
    for bad_bool in (True, False):
        with pytest.raises(ValidationError):
            lit_adapter.validate_python(bad_bool)
    for bad_json in ("true", "false"):
        with pytest.raises(ValidationError):
            lit_adapter.validate_json(bad_json)

    ascii_adapter: TypeAdapter[str] = TypeAdapter(AsciiText)
    for bad_ascii in ("億円", "１２", "10％", ""):
        with pytest.raises(ValidationError):
            ascii_adapter.validate_python(bad_ascii)
    assert ascii_adapter.validate_python("A\nB") == "A B"

    unit_adapter: TypeAdapter[str] = TypeAdapter(UnitText)
    for bad_unit in ("億円(連結)", "億円（連結）", "億\n(円)", "   "):
        with pytest.raises(ValidationError):
            unit_adapter.validate_python(bad_unit)
    assert unit_adapter.validate_python("億円") == "億円"


def test_slide_definition_fail_fast_contracts() -> None:
    """Verify SlideDefinition unknown template short-circuit and layout correlation contracts."""
    with pytest.raises(ValidationError) as unknown_tid_exc:
        SlideDefinition.model_validate(
            {"template_id": "UNKNOWN-99", "title": "T", "lead": "L", "payload": {"bad": 1}}
        )
    unknown_errs = unknown_tid_exc.value.errors()
    assert len(unknown_errs) == 1 and unknown_errs[0]["loc"] == ("template_id",)

    split_tids = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
    hdr_tid = split_tids[0]
    no_hdr_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.renders_header)
    no_split_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.supports_split)
    wide_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and not s.supports_narrow_pane
    )
    no_tk_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.renders_header and not s.supports_takeaway
    )
    tk_sp = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and s.supports_takeaway
    )
    no_tk_sp = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and not s.supports_takeaway
    )
    pri = {t: s.primary_payload.model_dump(mode="json") for t, s in TEMPLATE_SAMPLES.items()}
    sec = {
        t: s.effective_secondary_payload.model_dump(mode="json")
        for t, s in TEMPLATE_SAMPLES.items()
    }
    restricted_tid = next(
        t for t in split_tids if not _split_eligible(TEMPLATE_REGISTRY[t], pri[t])
    )
    single = {"template_id": hdr_tid, "title": "T", "lead": "L", "payload": pri[hdr_tid]}
    split = {
        "template_id": split_tids[0],
        "title": "分割タイトル",
        "lead": "分割リード",
        "payload": sec[split_tids[0]],
        "right_template_id": split_tids[-1],
        "right_payload": sec[split_tids[-1]],
    }
    for bad_slide in (
        {k: v for k, v in split.items() if k != "right_payload"},
        {k: v for k, v in split.items() if k != "right_template_id"},
        {k: v for k, v in single.items() if k != "title"},
        {k: v for k, v in single.items() if k != "lead"},
        *(
            {"template_id": no_hdr_tid, "payload": pri[no_hdr_tid], hdr: "H"}
            for hdr in ("title", "lead", "footnote", "takeaway")
        ),
        {**single, "template_id": no_tk_tid, "payload": pri[no_tk_tid], "takeaway": "示唆"},
        {
            **split,
            "template_id": tk_sp,
            "payload": sec[tk_sp],
            "right_template_id": no_tk_sp,
            "right_payload": sec[no_tk_sp],
            "takeaway": "示唆",
        },
        {
            **split,
            "template_id": no_tk_sp,
            "payload": sec[no_tk_sp],
            "right_template_id": tk_sp,
            "right_payload": sec[tk_sp],
            "takeaway": "示唆",
        },
        {**split, "template_id": no_split_tid, "payload": pri[no_split_tid]},
        {**split, "right_template_id": no_split_tid, "right_payload": pri[no_split_tid]},
        {**single, "split_ratio": "60:40"},
        {
            **split,
            "right_template_id": wide_tid,
            "right_payload": sec[wide_tid],
            "split_ratio": "60:40",
        },
        {**split, "template_id": wide_tid, "payload": sec[wide_tid], "split_ratio": "40:60"},
        {**split, "template_id": restricted_tid, "payload": pri[restricted_tid]},
        {**split, "right_template_id": restricted_tid, "right_payload": pri[restricted_tid]},
    ):
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(bad_slide)


def test_template_spec_and_sample_loader_fail_fast_contracts(tmp_path: Path) -> None:
    """Verify TemplateSpec flag correlations and external JSON sample loader fail-fast guards."""
    hdr_spec = next(s for s in TEMPLATE_REGISTRY.values() if s.supports_split)
    no_hdr_spec = next(s for s in TEMPLATE_REGISTRY.values() if not s.renders_header)
    no_split_spec = next(s for s in TEMPLATE_REGISTRY.values() if not s.supports_split)
    restricted_tid = next(
        t
        for t, s in TEMPLATE_REGISTRY.items()
        if s.supports_split and not _split_eligible(s, TEMPLATE_SAMPLES[t].primary_payload)
    )
    other_tid = next(t for t in TEMPLATE_REGISTRY if t != restricted_tid)

    for base_spec, overrides in (
        (hdr_spec, {"payload_type": BasePayload}),
        (hdr_spec, {"layout_type": "cover", "renders_header": True}),
        (no_hdr_spec, {"renders_header": False, "supports_takeaway": True}),
        (no_hdr_spec, {"renders_header": False, "supports_split": True}),
        (no_split_spec, {"supports_split": False, "supports_narrow_pane": True}),
    ):
        with pytest.raises(ValidationError):
            TemplateSpec.model_validate(
                {
                    "payload_type": base_spec.payload_type,
                    "description": "Bad",
                    "summary_ja": "不正",
                    **overrides,
                }
            )

    sp_set = TEMPLATE_SAMPLES[restricted_tid]
    sp_spec = TEMPLATE_REGISTRY[restricted_tid]
    pri_slide = sp_set.primary_slide
    sp_slide = next(s for s in sp_set.deck.slides[1:] if s.right_template_id is not None)
    other_slide = TEMPLATE_SAMPLES[other_tid].primary_slide
    no_sp_spec = sp_spec.model_copy(update={"supports_split": False, "supports_narrow_pane": False})
    sec_payload = sp_set.secondary_payload
    assert sec_payload is not None
    same_as_sp_pri = pri_slide.model_copy(update={"payload": sec_payload})

    for target_spec, bad_slides in (
        (sp_spec, (other_slide,)),
        (sp_spec, (sp_slide,)),
        (no_sp_spec, (pri_slide, sp_slide)),
        (sp_spec, (same_as_sp_pri, sp_slide)),
        (sp_spec, (pri_slide,)),
    ):
        with pytest.raises(ValueError):
            devtools.extract_template_samples(
                restricted_tid, target_spec, PresentationDeck(slides=bad_slides)
            )

    with pytest.raises(FileNotFoundError):
        devtools.load_template_samples(tmp_path / "missing")
    with pytest.raises(ValueError):
        devtools.load_template_samples(tmp_path)
    (tmp_path / "invalid.json").write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError):
        devtools.load_template_samples(tmp_path)
    (tmp_path / "invalid.json").unlink()
    for dup_name in ("core_01.json", "core_1.json"):
        (tmp_path / dup_name).write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError):
        devtools.load_template_samples(tmp_path)


def _find_width_shrinking_sample() -> tuple[str, SlideDefinition, SlideDefinition]:
    """Find a non-split template whose shortened primary sequence widens layout bounds."""
    for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key):
        spec = TEMPLATE_REGISTRY[tid]
        if spec.supports_split or not spec.renders_header:
            continue
        pri_slide = TEMPLATE_SAMPLES[tid].primary_slide
        raw = pri_slide.payload.model_dump()
        for name, val in raw.items():
            if not (isinstance(val, tuple) and len(val) >= 3):
                continue
            try:
                short_payload = spec.payload_type.model_validate({**raw, name: val[:-1]})
            except ValidationError:
                continue
            looser_slide = pri_slide.model_copy(update={"payload": short_payload})
            try:
                devtools.extract_template_samples(
                    tid, spec, PresentationDeck(slides=(looser_slide,))
                )
            except ValueError as exc:
                if "tighter limit" in str(exc):
                    return tid, pri_slide, looser_slide
    raise AssertionError("No template with capacity-sensitive primary sequence found.")


def test_sample_worst_case_envelope_contracts() -> None:
    """Verify extract_template_samples rejects under-capacity baselines and tighter variants."""
    tid, pri_slide, looser_slide = _find_width_shrinking_sample()
    spec = TEMPLATE_REGISTRY[tid]
    for bad_slides in ((looser_slide,), (looser_slide, pri_slide)):
        with pytest.raises(ValueError, match="tighter limit"):
            devtools.extract_template_samples(tid, spec, PresentationDeck(slides=bad_slides))

    tested_sub = False
    for sub_tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key):
        sub_spec = TEMPLATE_REGISTRY[sub_tid]
        sub_pri = TEMPLATE_SAMPLES[sub_tid].primary_slide
        raw_sub = sub_pri.payload.model_dump()
        mutated = {
            f: {
                k: (v[:1] if isinstance(v, tuple) and len(v) >= 2 else v)
                for k, v in raw_sub[f].items()
            }
            for f in sub_spec.payload_type.model_fields
            if isinstance(getattr(sub_pri.payload, f), BaseModel)
            and any(isinstance(v, tuple) and len(v) >= 2 for v in raw_sub[f].values())
        }
        if mutated:
            try:
                mutated_payload = sub_spec.payload_type.model_validate({**raw_sub, **mutated})
            except ValidationError:
                continue
            looser_sub = sub_pri.model_copy(update={"payload": mutated_payload})
            with pytest.raises(ValueError, match="tighter limit"):
                devtools.extract_template_samples(
                    sub_tid, sub_spec, PresentationDeck(slides=(looser_sub,))
                )
            tested_sub = True
            break
    assert tested_sub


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
# 4. Physical Geometry & Metamorphic Typography Invariants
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


def _unique_char_mapper() -> Callable[[str, str], str]:
    seq = count()
    base = len(_UNIQUE_ASCII_CHARS)
    return lambda _p, _v: (
        _UNIQUE_ASCII_CHARS[i]
        if (i := next(seq)) < base
        else f"{_UNIQUE_ASCII_CHARS[i // base - 1]}{_UNIQUE_ASCII_CHARS[i % base]}"
    )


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


def test_unified_examples_deck_coverage_and_geometry() -> None:
    """Verify examples/ holds only canonical JSONs, covers all (tid, mode), and renders cleanly."""
    examples_dir = REPO_ROOT / "examples"
    subdirs = [p.name for p in examples_dir.iterdir() if p.is_dir()]
    assert not subdirs, f"Unexpected subdirectories in examples/: {subdirs}"

    deck_path = examples_dir / "sample_deck.json"
    deck = PresentationDeck.model_validate_json(deck_path.read_bytes())
    observed_modes: set[tuple[str, devtools.LayoutMode]] = set()
    for sdef in deck.slides:
        left_mode, right_mode = devtools.slide_pane_modes(sdef)
        observed_modes.add((sdef.template_id, left_mode))
        if sdef.right_template_id is not None and right_mode is not None:
            observed_modes.add((sdef.right_template_id, right_mode))
    expected_modes = {
        (tid, mode)
        for tid, spec in TEMPLATE_REGISTRY.items()
        for mode in devtools.modes_for_spec(spec)
    }
    assert observed_modes == expected_modes

    prs, _ = controller.generate_presentation(deck)
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    for idx, (sdef, slide) in enumerate(zip(deck.slides, prs.slides, strict=True), start=1):
        slide_shapes = list(slide.shapes)
        _assert_geometry(slide_shapes, canvas, sdef.template_id, f"sample_deck.json#{idx}")
        _assert_typography(slide_shapes, sdef.template_id)
    _assert_slide_ooxml_schema(prs, "sample_deck.json")
    _assert_chart_ooxml_typography(prs, "sample_deck.json")


# ======================================================================
# 5. Reverse Calculation Invariants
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


def _contains_dict_key(node: Any, target_key: str) -> bool:
    if isinstance(node, dict):
        return target_key in node or any(_contains_dict_key(v, target_key) for v in node.values())
    if isinstance(node, list):
        return any(_contains_dict_key(v, target_key) for v in node)
    return False


def test_preflight_audit_actual_geometry_and_split_panes() -> None:
    """Verify audit_deck uses actual rendered geometry across single, frame, and split right panes."""
    sample_deck = PresentationDeck.model_validate_json(
        (REPO_ROOT / "examples" / "sample_deck.json").read_bytes()
    )
    sample_fields = devtools.audit_deck(sample_deck)
    assert sample_fields and all(f.status == "ok" for f in sample_fields)

    tid, pri_slide, looser_slide = _find_width_shrinking_sample()
    spec = TEMPLATE_REGISTRY[tid]
    worst_rules = {
        r.field_path: r.rec_chars
        for r in devtools.collect_all_rules()
        if r.template_id == tid and r.layout_mode == "single"
    }
    raw_looser = looser_slide.payload.model_dump(mode="json")
    over_floor_payload = spec.payload_type.model_validate(
        _map_text_fields(
            raw_looser, frozenset(worst_rules), lambda p, _v: "あ" * (worst_rules[p] + 1)
        )
    )
    looser_fields = devtools.audit_deck(
        PresentationDeck(slides=(looser_slide.model_copy(update={"payload": over_floor_payload}),))
    )
    assert looser_fields and all(f.status == "ok" for f in looser_fields)

    overflow_payload = spec.payload_type.model_validate(
        _map_text_fields(
            pri_slide.payload.model_dump(mode="json"),
            frozenset(worst_rules),
            lambda _p, _v: "あ" * 300,
        )
    )
    overflow_slide = pri_slide.model_copy(update={"title": "あ" * 200, "payload": overflow_payload})
    fields = devtools.audit_deck(PresentationDeck(slides=(overflow_slide,)))
    over = [f for f in fields if f.status == "over"]
    assert over
    assert all(
        not hasattr(f, "max_chars")
        and f.headroom < 0
        and abs(f.headroom - (f.rec_chars - f.used)) <= 0.1
        for f in over
    )
    assert any(
        f.pane == "frame" and f.field_path == "title" and f.status == "over" and f.fill_ratio > 1.0
        for f in over
    )
    assert any(
        f.pane == "left"
        and f.template_id == tid
        and "[" in f.field_path
        and f.used == 300.0
        and f.status == "over"
        for f in over
    )

    # Split right-pane audit: overflow on narrow right pane must report pane='right' and right mode.
    split_slide = next(
        s
        for s in sample_deck.slides
        if s.right_template_id is not None
        and s.right_payload is not None
        and s.split_ratio == "60:40"
    )
    assert split_slide.right_template_id is not None and split_slide.right_payload is not None
    r_tid = split_slide.right_template_id
    r_spec = TEMPLATE_REGISTRY[r_tid]
    r_paths = frozenset(
        r.field_path for r in devtools.collect_all_rules() if r.template_id == r_tid
    )
    r_over = r_spec.payload_type.model_validate(
        _map_text_fields(
            split_slide.right_payload.model_dump(mode="json"), r_paths, lambda _p, _v: "あ" * 300
        )
    )
    right_fields = devtools.audit_deck(
        PresentationDeck(slides=(split_slide.model_copy(update={"right_payload": r_over}),))
    )
    assert any(
        f.pane == "right"
        and f.template_id == r_tid
        and f.layout_mode == "split_narrow"
        and f.used == 300.0
        and f.status == "over"
        for f in right_fields
    )


def test_audit_east_asian_width_model() -> None:
    """Verify em width Fail-Fast, NFC/zero-width handling, and 0.6em ASCII vs 1.0em W/F/A auditing."""
    for bad_input in (None, ["a", "b"], 123):
        with pytest.raises(ValueError):
            devtools.text_width_em(cast(Any, bad_input))
    assert devtools.text_width_em(unicodedata.normalize("NFD", "が")) == 1.0
    assert devtools.text_width_em("⚠\ufe0f") == SlideMaster.FONT_WIDTH_RATIO_SECONDARY
    assert devtools.text_width_em("\u200b") == 0.0

    hdr_slide = next(
        s.primary_slide for t, s in TEMPLATE_SAMPLES.items() if TEMPLATE_REGISTRY[t].renders_header
    )
    title_lim = next(
        r
        for r in devtools.collect_all_rules()
        if r.template_id == "CORE-COMMON" and r.field_path == "title"
    )
    rec = title_lim.rec_chars
    ascii_cap = math.floor(rec / SlideMaster.FONT_WIDTH_RATIO_SECONDARY)
    ascii_fields = devtools.audit_deck(
        PresentationDeck(slides=(hdr_slide.model_copy(update={"title": "A" * ascii_cap}),))
    )
    ascii_title = next(f for f in ascii_fields if f.pane == "frame" and f.field_path == "title")
    assert ascii_title.unit == "em"
    assert ascii_title.status == "ok"
    assert ascii_title.headroom >= 0.0

    for ch in ("あ", "→"):
        over_fields = devtools.audit_deck(
            PresentationDeck(slides=(hdr_slide.model_copy(update={"title": ch * (rec + 1)}),))
        )
        over_title = next(f for f in over_fields if f.pane == "frame" and f.field_path == "title")
        assert over_title.status == "over"
        assert over_title.headroom == -1.0


def test_rules_json_self_contained_contract() -> None:
    """Verify ai_slide_rules.json self-containment, unit declarations, and zero secret leaks."""
    rules_doc = json.loads(
        (REPO_ROOT / "artifacts" / "ai_slide_rules.json").read_text(encoding="utf-8")
    )
    ordered_tids = sorted(TEMPLATE_REGISTRY, key=natural_sort_key)
    assert [entry["template_id"] for entry in rules_doc["catalog"]] == ordered_tids
    assert set(rules_doc["templates"]) == set(TEMPLATE_REGISTRY)
    assert rules_doc["deck_schema"]["$defs"]["TemplateId"]["enum"] == ordered_tids
    assert not _contains_dict_key(rules_doc["templates"], "quota")
    assert not _contains_dict_key(rules_doc["templates"], "max_chars")
    for t_id, t_spec in TEMPLATE_REGISTRY.items():
        entry = rules_doc["templates"][t_id]
        assert list(entry["limits"]) == list(devtools.modes_for_spec(t_spec))
        assert all(
            lim["unit"] in {"em", "char"}
            for mode_limits in entry["limits"].values()
            for lim in mode_limits.values()
        )
        defs = entry["payload_schema"].get("$defs", {})
        assert not any(k.startswith("SafeText_") for k in defs)
        assert all("pattern" in defs[k] for k in ("AsciiText", "UnitText") if k in defs)


def test_devtools_audit_cli(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
) -> None:
    """Verify devtools --audit handles ok, over_budget, STDIN, size/usage/validation/IO/engine errors."""
    sample_bytes = _minimal_deck_json()
    ok_file = tmp_path / "ok.json"
    ok_file.write_bytes(sample_bytes)
    monkeypatch.setattr(sys, "argv", ["slide-engine-devtools", "--audit", str(ok_file)])
    assert devtools.main() == 0
    ok_report = json.loads(capsys.readouterr().out.strip())
    assert ok_report["event"] == "deck_audit_report" and ok_report["status"] == "ok"
    assert (
        ok_report["over_budget_count"] == 0
        and ok_report["fields"]
        and all(f["status"] == "ok" for f in ok_report["fields"])
    )

    monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(sample_bytes), encoding="utf-8"))
    monkeypatch.setattr(sys, "argv", ["slide-engine-devtools", "--audit", "-"])
    assert devtools.main() == 0
    assert json.loads(capsys.readouterr().out.strip())["status"] == "ok"

    hdr_slide = next(
        s.primary_slide for t, s in TEMPLATE_SAMPLES.items() if TEMPLATE_REGISTRY[t].renders_header
    )
    over_file = tmp_path / "over.json"
    over_file.write_text(
        PresentationDeck(
            slides=(hdr_slide.model_copy(update={"title": "あ" * 200}),)
        ).model_dump_json(exclude_none=True),
        encoding="utf-8",
    )
    monkeypatch.setattr(sys, "argv", ["slide-engine-devtools", "--audit", str(over_file)])
    assert devtools.main() == 1
    over_report = json.loads(capsys.readouterr().out.strip())
    assert over_report["status"] == "over_budget" and over_report["over_budget_count"] >= 1
    assert over_report["fields"] and all(
        "max_chars" not in f and "headroom" in f and "unit" in f for f in over_report["fields"]
    )

    monkeypatch.setattr(
        sys, "argv", ["slide-engine-devtools", "--audit", str(over_file), "--over-only"]
    )
    assert devtools.main() == 1
    over_only_report = json.loads(capsys.readouterr().out.strip())
    assert over_only_report["over_budget_count"] == len(over_only_report["fields"]) >= 1
    assert all(f["status"] == "over" for f in over_only_report["fields"])


@pytest.mark.parametrize(
    ("error_kind", "expected_code", "expected_event"),
    [
        ("invalid_json", 1, "validation_error"),
        ("oversized_stdin", 1, "input_size_error"),
        ("cli_usage", 1, "cli_usage_error"),
        ("over_only_without_audit", 1, "cli_usage_error"),
        ("engine_error", 2, "fatal_engine_error"),
        ("missing_file", 3, "io_error"),
    ],
)
def test_devtools_audit_cli_errors(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    error_kind: str,
    expected_code: int,
    expected_event: str,
) -> None:
    """Verify devtools --audit returns deterministic exit codes and single-line JSON on all errors."""
    target = tmp_path / "target.json"
    argv = ["slide-engine-devtools", "--audit", str(target)]
    if error_kind == "invalid_json":
        target.write_text("{ bad }", encoding="utf-8")
    elif error_kind == "oversized_stdin":
        oversized = b" " * (controller.MAX_INPUT_BYTES + 1)
        monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(oversized), encoding="utf-8"))
        argv = ["slide-engine-devtools", "--audit", "-"]
    elif error_kind == "cli_usage":
        argv = ["slide-engine-devtools", "--audit"]
    elif error_kind == "over_only_without_audit":
        argv = ["slide-engine-devtools", "--over-only"]
    elif error_kind == "engine_error":
        target.write_bytes(_minimal_deck_json())
        monkeypatch.setattr(
            "slide_engine.devtools.audit_deck",
            lambda _deck: (_ for _ in ()).throw(RuntimeError("audit boom")),
        )

    monkeypatch.setattr(sys, "argv", argv)
    assert devtools.main() == expected_code
    lines = capsys.readouterr().out.strip().splitlines()
    assert len(lines) == 1
    assert json.loads(lines[0])["event"] == expected_event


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


def _run_cli_expect_error(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    argv: list[str],
    expected_code: int,
    expected_event: str,
) -> dict[str, Any]:
    """Run CLI with argv, assert deterministic exit code, and return parsed single-line JSON."""
    monkeypatch.setattr(sys, "argv", argv)
    with pytest.raises(SystemExit) as exc_cli:
        main()
    assert exc_cli.value.code == expected_code
    captured = capsys.readouterr()
    assert captured.out == ""
    stderr_text = captured.err
    assert "deck_generation_summary" not in stderr_text
    lines = stderr_text.strip().splitlines()
    assert len(lines) == 1
    payload = cast(dict[str, Any], json.loads(lines[0]))
    assert payload["event"] == expected_event
    return payload


@pytest.mark.parametrize(
    ("error_kind", "expected_event"),
    [
        ("invalid_json", "validation_error"),
        ("invalid_utf8", "validation_error"),
        ("cli_usage", "cli_usage_error"),
        ("oversized_file", "input_size_error"),
        ("oversized_stdin", "input_size_error"),
    ],
)
def test_cli_validation_error_exit_codes(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    error_kind: str,
    expected_event: str,
) -> None:
    """Verify CLI input/usage/size errors fail closed with Exit Code 1 and single-line JSON."""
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
    else:
        in_file.write_bytes(b" " * (controller.MAX_INPUT_BYTES + 1))

    payload = _run_cli_expect_error(monkeypatch, capsys, argv, 1, expected_event)
    if expected_event == "validation_error":
        assert isinstance(payload["errors"], list) and payload["errors"]
    elif expected_event == "input_size_error":
        assert payload["max_bytes"] == controller.MAX_INPUT_BYTES


@pytest.mark.parametrize(
    ("error_kind", "expected_code", "expected_event"),
    [
        ("engine_error", 2, "fatal_engine_error"),
        ("missing_input", 3, "io_error"),
        ("unwritable_output", 3, "io_error"),
    ],
)
def test_cli_runtime_and_io_error_exit_codes(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    error_kind: str,
    expected_code: int,
    expected_event: str,
) -> None:
    """Verify CLI engine and I/O errors fail closed with deterministic exit codes and JSON."""
    in_file, out_file = tmp_path / "in.json", tmp_path / "out.pptx"
    if error_kind == "engine_error":

        def _boom(_deck: PresentationDeck) -> Any:
            raise RuntimeError("engine boom")

        monkeypatch.setattr("slide_engine.__main__.generate_presentation", _boom)
        in_file.write_bytes(_minimal_deck_json())
    elif error_kind == "unwritable_output":
        in_file.write_bytes(_minimal_deck_json())
        out_file = tmp_path / "no_dir" / "nested" / "out.pptx"

    argv = ["slide-engine", "-i", str(in_file), "-o", str(out_file)]
    payload = _run_cli_expect_error(monkeypatch, capsys, argv, expected_code, expected_event)
    if error_kind == "engine_error":
        assert payload["error_type"] == "RuntimeError"
        assert payload["message"] == "engine boom"
        assert "Traceback" in payload["traceback"] and "_boom" in payload["traceback"]
    else:
        assert payload["stage"] == ("input" if error_kind == "missing_input" else "output")

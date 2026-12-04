"""Essential invariant and boundary contract test suite for Slide Engine."""

from __future__ import annotations

import ast
import io
import json
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Mapping, Sequence
from itertools import combinations, pairwise
from pathlib import Path
from typing import Any, Final, Literal, cast

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Length
from pydantic import TypeAdapter, ValidationError

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.controller import (
    SPLIT_RATIO_WEIGHTS,
    PresentationDeck,
    SlideDefinition,
    get_template_registry,
)
from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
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
    ChartStyle,
    DataLabelMode,
    add_chart,
    validate_chart_inputs,
)
from slide_engine.models import (
    MAX_TEXT_LEN,
    FiniteFloat,
    SafeText,
    StrictIntLiteral,
    TemplateSpec,
    natural_sort_key,
)

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()

EMU_TOL: Final[int] = 1
METAMORPHIC_LONG_TEXT_LEN: Final[int] = 300
A_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/chart"
OOXML_NS: Final[dict[str, str]] = {"a": A_NS, "c": C_NS}
MODE_SPLITS: Final[Mapping[devtools.LayoutMode, tuple[tuple[int, int], int] | None]] = {
    "single": None,
    "split_wide": (SPLIT_RATIO_WEIGHTS["60:40"], 0),
    "split_half": (SPLIT_RATIO_WEIGHTS["50:50"], 1),
    "split_narrow": (SPLIT_RATIO_WEIGHTS["60:40"], 1),
}
VARIANT_CASES: Final[tuple[tuple[str, int], ...]] = tuple(
    (tid, v_idx)
    for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key)
    for v_idx in range(len(TEMPLATE_REGISTRY[tid].variant_payloads))
)


# ======================================================================
# Shared Invariant Helpers
# ======================================================================


def _imports_from_import(node: ast.Import) -> list[str]:
    imports: list[str] = []
    for alias in node.names:
        if alias.name == "slide_engine" or alias.name.startswith("slide_engine."):
            imports.append(alias.name.removeprefix("slide_engine."))
        elif alias.name.startswith("importlib"):
            imports.append("importlib")
    return imports


def _imports_from_import_from(node: ast.ImportFrom) -> list[str]:
    mod = node.module or ""
    if mod.startswith("slide_engine."):
        return [mod.removeprefix("slide_engine.")]
    if mod.startswith("importlib"):
        return ["importlib"]
    if node.level > 0 and mod:
        return [mod]
    if mod == "slide_engine" or node.level > 0:
        return [alias.name for alias in node.names]
    return []


def _extract_internal_imports(tree: ast.AST) -> list[str]:
    imports: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            imports.extend(_imports_from_import(node))
        elif isinstance(node, ast.ImportFrom):
            imports.extend(_imports_from_import_from(node))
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


def _pane_box(
    spec: TemplateSpec, mode: devtools.LayoutMode, *, with_takeaway: bool = False
) -> BoundingBox:
    base = (
        SlideMaster.TAKEAWAY_CONTENT_BOX
        if with_takeaway
        else (SlideMaster.CONTENT_BOX if spec.renders_header else SlideMaster.FULL_CONTENT_BOX)
    )
    if (split_cfg := MODE_SPLITS[mode]) is None:
        return base
    weights, pane_idx = split_cfg
    return base.split_horizontal_weights(weights, SlideMaster.SPLIT_GAP)[pane_idx]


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


def _split_eligible(spec: TemplateSpec, raw: Mapping[str, Any]) -> bool:
    try:
        spec.payload_type.model_validate(raw).validate_split_payload()
    except ValueError:
        return False
    return True


def _render_shapes(
    prs: Any,
    spec: TemplateSpec,
    render_fn: Callable[..., None],
    raw: Mapping[str, Any],
    box: BoundingBox,
) -> list[Any]:
    slide = add_clean_slide(prs)
    render_fn(slide, spec.payload_type.model_validate(raw), box)
    return list(slide.shapes)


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


def _assert_table_ooxml_schema(prs: Any, ctx: str) -> None:
    """Verify table OpenXML omits default tableStyleId and keeps ECMA-376 tcPr child order."""
    pptx_buf = io.BytesIO()
    prs.save(pptx_buf)
    with zipfile.ZipFile(pptx_buf) as zf:
        for name in sorted(zf.namelist()):
            if not (name.startswith("ppt/slides/slide") and name.endswith(".xml")):
                continue
            root = ET.fromstring(zf.read(name))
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


def _minimal_deck_json() -> bytes:
    tid, spec = next(iter(TEMPLATE_REGISTRY.items()))
    slide: dict[str, Any] = {"template_id": tid, "payload": spec.sample_payload}
    if spec.renders_header:
        slide["title"] = "検証タイトル"
        slide["lead"] = "検証リード文"
    return (
        PresentationDeck.model_validate({"slides": [slide]})
        .model_dump_json(exclude_none=True)
        .encode("utf-8")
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
    half_w = Length(int(cbox.width) // 2)
    other_half_w = Length(int(cbox.width) - int(half_w))
    rem_w = Length(int(cbox.width) - int(Inches(0.5)))
    col, s100, cs = XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.COLUMN_STACKED_100, ChartStyle()
    too_many_series = tuple((f"S{i}", (float(i),)) for i in range(1, MAX_CHART_SERIES + 2))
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
        lambda: ParagraphSpec("x", font_pt=11.5),
        lambda: ParagraphSpec("x", color_key=cast(Any, "invalid")),
        lambda: ParagraphSpec("x", space_after_pt=-1.0),
        lambda: ParagraphSpec("x", space_after_pt=float("nan")),
        lambda: ParagraphSpec("x", space_after_pt=cast(Any, True)),
        lambda: ParagraphSpec("x", max_lines=0),
        lambda: CardStyle(pad_x=Length(-1)),
        lambda: CardStyle(bg_color=cast(Any, "invalid")),
        lambda: TableBorderSpec("primary", width_pt=0.0),
        lambda: TableBorderSpec("primary", width_pt=-1.0),
        lambda: TableBorderSpec("primary", width_pt=float("nan")),
        lambda: TableBorderSpec("primary", width_pt=cast(Any, True)),
        lambda: TableBorderSpec(cast(Any, "invalid")),
        lambda: TableCellStyle(pad_y=Length(-1)),
        lambda: TableCellStyle(bg_color=cast(Any, "invalid")),
        lambda: TableCell(col_span=0),
        lambda: ShapeBuilder.add_textbox(slide, cbox, ()),
        lambda: ShapeBuilder.add_styled_card(slide, cbox, (), style=CardStyle()),
        lambda: notify_layout(cbox, ()),
        lambda: set_first_slide_number(prs, -1),
        lambda: ChartStyle(data_label_mode=cast(Any, "invalid")),
        lambda: ChartStyle(unit="   "),
        lambda: ChartStyle(subtitle=""),
        lambda: ChartStyle(subtitle="   "),
        lambda: ChartStyle(highlight_series_index=0, highlight_category_index=0),
        lambda: ChartStyle(highlight_series_index=-1),
        lambda: ChartStyle(data_label_mode="highlight_only"),
        lambda: ChartStyle(decimal_places=cast(Any, 3)),
        lambda: ChartStyle(decimal_places=cast(Any, True)),
        lambda: validate_chart_inputs(XL_CHART_TYPE.PIE, ("A",), (("S1", (1.0,)),), cs),
        lambda: validate_chart_inputs(col, (), (("S1", ()),), cs),
        lambda: validate_chart_inputs(col, ("   ",), (("S1", (1.0,)),), cs),
        lambda: validate_chart_inputs(col, ("A",), (), cs),
        lambda: validate_chart_inputs(col, ("A",), (("   ", (1.0,)),), cs),
        lambda: validate_chart_inputs(col, ("A",), too_many_series, cs),
        lambda: validate_chart_inputs(col, ("A", "B"), (("S1", (1.0,)),), cs),
        lambda: validate_chart_inputs(col, ("A",), (("S1", (float("nan"),)),), cs),
        lambda: validate_chart_inputs(col, ("A",), (("S1", (cast(Any, True),)),), cs),
        lambda: validate_chart_inputs(s100, ("A",), (("S1", (1.0,)),), ChartStyle(unit="億円")),
        lambda: validate_chart_inputs(s100, ("A",), (("S1", (-1.0,)),), cs),
        lambda: validate_chart_inputs(s100, ("A",), (("S1", (0.0,)),), cs),
        lambda: validate_chart_inputs(
            col, ("A",), (("S1", (1.0,)),), ChartStyle(highlight_series_index=0)
        ),
        lambda: validate_chart_inputs(
            col, ("A",), (("S1", (1.0,)),), ChartStyle(highlight_series_index=1)
        ),
        lambda: validate_chart_inputs(
            col, ("A",), (("S1", (1.0,)), ("S2", (2.0,))), ChartStyle(highlight_category_index=0)
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.LINE_MARKERS,
            ("A",),
            (("S1", (1.0,)),),
            ChartStyle(highlight_category_index=0),
        ),
        lambda: validate_chart_inputs(
            col, ("A",), (("S1", (1.0,)),), ChartStyle(highlight_category_index=1)
        ),
        lambda: validate_chart_inputs(
            s100, ("A",), (("S1", (1.0,)),), ChartStyle(decimal_places=2)
        ),
        lambda: validate_chart_inputs(
            col, ("A", "B"), (("S1", (1.0, 2.0)),), ChartStyle(data_label_mode="endpoints")
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.LINE_MARKERS,
            ("A",),
            (("S1", (1.0,)),),
            ChartStyle(data_label_mode="endpoints"),
        ),
        lambda: ShapeBuilder.add_table(
            slide, cbox, (), col_widths=(cbox.width,), row_heights=(cbox.height,)
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            ((TableCell(),),),
            col_widths=(cbox.width,),
            row_heights=(cbox.height, Inches(1)),
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            ((TableCell(col_span=2),),),
            col_widths=(cbox.width,),
            row_heights=(cbox.height,),
        ),
        lambda: ShapeBuilder.add_table(
            slide, cbox, ((TableCell(),),), col_widths=(Length(0),), row_heights=(cbox.height,)
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            ((TableCell(),),),
            col_widths=(Length(int(cbox.width) - 10),),
            row_heights=(cbox.height,),
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            ((TableCell((), TableCellStyle(pad_x=Inches(0.30)), col_span=2), TableCell()),),
            col_widths=(Inches(0.25), Inches(0.25), rem_w),
            row_heights=(cbox.height,),
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            (
                (
                    TableCell(style=TableCellStyle(border_right=TableBorderSpec("primary"))),
                    TableCell(style=TableCellStyle(border_left=TableBorderSpec("accent"))),
                ),
            ),
            col_widths=(half_w, other_half_w),
            row_heights=(cbox.height,),
        ),
    ):
        with pytest.raises(ValueError):
            call()


@pytest.mark.parametrize(
    "chart_type", [XL_CHART_TYPE.COLUMN_CLUSTERED, XL_CHART_TYPE.BAR_CLUSTERED]
)
@pytest.mark.parametrize(("mode", "expected_ser_show_val"), [("highlight_only", "0"), ("all", "1")])
def test_chart_category_highlight_ooxml_contract(
    chart_type: XL_CHART_TYPE, mode: DataLabelMode, expected_ser_show_val: str
) -> None:
    """Verify category highlight keeps negative fill uninverted and sets explicit dLbl tags."""
    root = _render_chart_xml(
        chart_type,
        ("Q1", "Q2"),
        (("売上", (-1.5, 3.0)),),
        ChartStyle(data_label_mode=mode, highlight_category_index=0),
    )
    d_pt = root.find(".//c:ser/c:dPt", OOXML_NS)
    assert d_pt is not None
    pt_tags = [el.tag.removeprefix(f"{{{C_NS}}}") for el in d_pt]
    assert pt_tags.index("idx") < pt_tags.index("invertIfNegative") < pt_tags.index("spPr")
    assert _xml_val(d_pt, "c:invertIfNegative") == "0"
    d_lbls = root.find(".//c:ser/c:dLbls", OOXML_NS)
    assert d_lbls is not None
    ser_show_val = d_lbls.find("c:showVal", OOXML_NS)
    assert ser_show_val is not None and ser_show_val.attrib.get("val") == expected_ser_show_val
    pt_dl = d_lbls.find("c:dLbl", OOXML_NS)
    assert pt_dl is not None
    pt_idx = pt_dl.find("c:idx", OOXML_NS)
    pt_show_val = pt_dl.find("c:showVal", OOXML_NS)
    ser_num_fmt = d_lbls.find("c:numFmt", OOXML_NS)
    pt_rpr = pt_dl.find(".//a:defRPr", OOXML_NS)
    assert pt_idx is not None and pt_idx.attrib.get("val") == "0"
    assert pt_show_val is not None and pt_show_val.attrib.get("val") == "1"
    assert ser_num_fmt is not None and ser_num_fmt.attrib.get("formatCode") == "#,##0.0"
    assert _xml_val(pt_dl, "c:numFmt", "formatCode") == "#,##0.0"
    assert pt_rpr is not None and pt_rpr.attrib.get("b") == "1"
    assert _xml_val(pt_dl, ".//a:defRPr/a:solidFill/a:srgbClr") == str(SlideMaster.COLORS["accent"])
    if mode == "all":
        ser_rpr = d_lbls.find("c:txPr//a:defRPr", OOXML_NS)
        assert ser_rpr is not None and ser_rpr.attrib.get("b") == "0"
        assert _xml_val(d_lbls, "c:txPr//a:defRPr/a:solidFill/a:srgbClr") == str(
            SlideMaster.COLORS["text_muted"]
        )


def _xml_val(root: ET.Element, xpath: str, attr: str = "val") -> str | None:
    el = root.find(xpath, OOXML_NS)
    return el.attrib.get(attr) if el is not None else None


def test_chart_type_ooxml_contracts() -> None:
    """Verify BAR_CLUSTERED axis/format contract and COLUMN_STACKED_100 normalization."""
    bar_root = _render_chart_xml(
        XL_CHART_TYPE.BAR_CLUSTERED,
        ("A", "B"),
        (("売上", (15.2, 16.0)),),
        ChartStyle(data_label_mode="all", decimal_places=1),
    )
    assert _xml_val(bar_root, ".//c:catAx/c:scaling/c:orientation") == "maxMin"
    assert _xml_val(bar_root, ".//c:catAx/c:crosses") == "autoZero"
    assert _xml_val(bar_root, ".//c:valAx/c:crosses") == "max"
    assert _xml_val(bar_root, ".//c:ser/c:dLbls/c:numFmt", "formatCode") == "#,##0.0"
    assert _xml_val(bar_root, ".//c:valAx/c:numFmt", "formatCode") == "General"
    assert _xml_val(bar_root, ".//c:barChart/c:gapWidth") == "250"
    val_del = bar_root.find(".//c:valAx/c:delete", OOXML_NS)
    assert val_del is not None and val_del.attrib.get("val") in (None, "1")
    assert bar_root.find(".//c:valAx/c:majorGridlines", OOXML_NS) is None

    bar3_root = _render_chart_xml(
        XL_CHART_TYPE.BAR_CLUSTERED,
        ("A", "B", "C"),
        (("売上", (15.2, 16.0, 12.0)),),
        ChartStyle(data_label_mode="all", decimal_places=1),
    )
    assert _xml_val(bar3_root, ".//c:barChart/c:gapWidth") == "140"

    stk_root = _render_chart_xml(
        XL_CHART_TYPE.COLUMN_STACKED_100,
        ("C1", "C2"),
        (("S1", (1.0, 0.4)), ("S2", (2.0, 99.6))),
        ChartStyle(data_label_mode="all", decimal_places=0),
    )
    assert _xml_val(stk_root, ".//c:legend/c:overlay") == "0"
    assert _xml_val(stk_root, ".//c:barChart/c:gapWidth") == "200"
    assert _xml_val(stk_root, ".//c:barChart/c:overlap") == "100"
    assert _xml_val(stk_root, ".//c:ser/c:dLbls/c:numFmt", "formatCode") == '[>=0.05]0%;""'
    stk_val_del = stk_root.find(".//c:valAx/c:delete", OOXML_NS)
    assert stk_val_del is not None and stk_val_del.attrib.get("val") in (None, "1")
    assert stk_root.find(".//c:valAx/c:majorGridlines", OOXML_NS) is None
    series_vals = [
        [float(v.text) for v in ser.findall("c:val//c:pt/c:v", OOXML_NS) if v.text]
        for ser in stk_root.findall(".//c:ser", OOXML_NS)
    ]
    assert series_vals[0] == pytest.approx([1.0 / 3.0, 0.004])
    assert series_vals[1] == pytest.approx([2.0 / 3.0, 0.996])
    assert series_vals[0][1] > 0.0
    assert all(pytest.approx(s1 + s2) == 1.0 for s1, s2 in zip(*series_vals, strict=True))

    stk_none_root = _render_chart_xml(
        XL_CHART_TYPE.COLUMN_STACKED_100,
        ("C1", "C2", "C3"),
        (("S1", (20.0, 30.0, 40.0)), ("S2", (80.0, 70.0, 60.0))),
        ChartStyle(data_label_mode="none", decimal_places=1),
    )
    assert _xml_val(stk_none_root, ".//c:barChart/c:gapWidth") == "140"
    assert _xml_val(stk_none_root, ".//c:valAx/c:delete") == "0"
    assert _xml_val(stk_none_root, ".//c:valAx/c:numFmt", "formatCode") == "0%"
    assert _xml_val(stk_none_root, ".//c:valAx/c:scaling/c:min") == "0.0"
    assert _xml_val(stk_none_root, ".//c:valAx/c:scaling/c:max") == "1.0"
    assert _xml_val(stk_none_root, ".//c:valAx/c:majorUnit") == "0.2"
    assert stk_none_root.find(".//c:valAx/c:majorGridlines", OOXML_NS) is not None

    stk_dec1_root = _render_chart_xml(
        XL_CHART_TYPE.COLUMN_STACKED_100,
        ("C1", "C2"),
        (("S1", (1.0, 0.04)), ("S2", (2.0, 99.96))),
        ChartStyle(data_label_mode="all", decimal_places=1),
    )
    assert _xml_val(stk_dec1_root, ".//c:ser/c:dLbls/c:numFmt", "formatCode") == '[>=0.05]0.0%;""'


def test_chart_clustered_column_ooxml_contracts() -> None:
    """Verify multi-series clustered column gapWidth, overlap, spine removal, and label color."""
    col_root = _render_chart_xml(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        ("Q1", "Q2"),
        (("S1", (10.0, 20.0)), ("S2", (5.0, 8.0))),
        ChartStyle(data_label_mode="highlight_only", highlight_series_index=0),
    )
    assert _xml_val(col_root, ".//c:barChart/c:gapWidth") == "80"
    assert _xml_val(col_root, ".//c:barChart/c:overlap") == "-15"
    assert _xml_val(col_root, ".//c:valAx/c:delete") == "0"
    assert col_root.find(".//c:valAx/c:spPr/a:ln/a:noFill", OOXML_NS) is not None
    hl_ser = col_root.findall(".//c:ser", OOXML_NS)[0]
    assert _xml_val(hl_ser, "c:dLbls/c:txPr//a:defRPr", "b") == "1"
    assert _xml_val(hl_ser, "c:dLbls/c:txPr//a:defRPr/a:solidFill/a:srgbClr") == str(
        SlideMaster.COLORS["accent"]
    )


@pytest.mark.parametrize(
    ("chart_type", "values", "expected_dl_fmt", "expected_val_fmt", "expected_min", "expected_max"),
    [
        (XL_CHART_TYPE.COLUMN_CLUSTERED, (3380.0, 6420.0), "#,##0", "#,##0", "0.0", None),
        (XL_CHART_TYPE.BAR_CLUSTERED, (-30.0, -10.0), "#,##0", "General", None, "0.0"),
        (XL_CHART_TYPE.BAR_CLUSTERED, (-10.0, 0.0), "#,##0", "General", None, "0.0"),
        (XL_CHART_TYPE.BAR_CLUSTERED, (-3.5, 12.6), "#,##0.0", "General", None, None),
        (XL_CHART_TYPE.COLUMN_CLUSTERED, (0.0, 0.0), "#,##0", "General", None, None),
        (XL_CHART_TYPE.LINE_MARKERS, (1.4, 3.2), "#,##0.0", "#,##0.0", None, None),
        (XL_CHART_TYPE.LINE_MARKERS, (1.5, 1.125), "#,##0.00", "General", None, None),
        (XL_CHART_TYPE.LINE_MARKERS, (1000.1, 1000.3), "#,##0.0", "General", None, None),
    ],
)
def test_chart_number_format_and_zero_baseline_contracts(
    chart_type: XL_CHART_TYPE,
    values: tuple[float, float],
    expected_dl_fmt: str,
    expected_val_fmt: str,
    expected_min: str | None,
    expected_max: str | None,
) -> None:
    """Verify deterministic number formats and zero-baseline guards on bar/line charts."""
    root = _render_chart_xml(
        chart_type, ("A", "B"), (("S1", values),), ChartStyle(data_label_mode="all")
    )
    assert _xml_val(root, ".//c:ser/c:dLbls/c:numFmt", "formatCode") == expected_dl_fmt
    assert _xml_val(root, ".//c:valAx/c:numFmt", "formatCode") == expected_val_fmt
    assert _xml_val(root, ".//c:valAx/c:scaling/c:min") == expected_min
    assert _xml_val(root, ".//c:valAx/c:scaling/c:max") == expected_max
    if chart_type == XL_CHART_TYPE.BAR_CLUSTERED and min(values) < 0.0:
        expected_pos = "high" if max(values) < 0.0 else "low"
        assert _xml_val(root, ".//c:catAx/c:tickLblPos") == expected_pos
        has_cat_grid = root.find(".//c:catAx/c:majorGridlines", OOXML_NS) is not None
        assert has_cat_grid == (max(values) > 0.0)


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
    ("highlight_idx", "expected_sizes"),
    [(None, ["6", "6"]), (0, ["7", "5"])],
)
def test_chart_line_marker_ooxml_contracts(
    highlight_idx: int | None, expected_sizes: list[str]
) -> None:
    """Verify LINE_MARKERS fixes all series to circle markers with hierarchy-matched sizes."""
    root = _render_chart_xml(
        XL_CHART_TYPE.LINE_MARKERS,
        ("Q1", "Q2"),
        (("S1", (1.0, 2.0)), ("S2", (3.0, 4.0))),
        ChartStyle(data_label_mode="none", highlight_series_index=highlight_idx),
    )
    series_els = root.findall(".//c:ser", OOXML_NS)
    assert [_xml_val(ser, "c:marker/c:symbol") for ser in series_els] == ["circle", "circle"]
    assert [_xml_val(ser, "c:marker/c:size") for ser in series_els] == expected_sizes


@pytest.mark.parametrize(
    ("series", "highlight_idx"),
    [
        ((("S1", (1.0, 2.0, 3.0)),), None),
        ((("S1", (1.0, 2.0, 3.0)), ("S2", (4.0, 5.0, 6.0))), 0),
    ],
)
def test_chart_line_data_label_ooxml_contracts(
    series: tuple[tuple[str, tuple[float, ...]], ...], highlight_idx: int | None
) -> None:
    """Verify LINE_MARKERS emits white-backed labels for highlight_only and endpoints modes."""
    hl_root = _render_chart_xml(
        XL_CHART_TYPE.LINE_MARKERS,
        ("Q1", "Q2", "Q3"),
        (("S1", (1.0, 2.0, 3.0)), ("S2", (4.0, 5.0, 6.0))),
        ChartStyle(data_label_mode="highlight_only", highlight_series_index=0),
    )
    hl_ser0 = hl_root.findall(".//c:ser", OOXML_NS)[0]
    assert _xml_val(hl_ser0, "c:dLbls/c:spPr/a:solidFill/a:srgbClr") == str(
        SlideMaster.COLORS["bg_white"]
    )
    assert hl_ser0.find("c:dLbls/c:spPr/a:ln/a:noFill", OOXML_NS) is not None

    ep_root = _render_chart_xml(
        XL_CHART_TYPE.LINE_MARKERS,
        ("Q1", "Q2", "Q3"),
        series,
        ChartStyle(data_label_mode="endpoints", highlight_series_index=highlight_idx),
    )
    ep_ser_els = ep_root.findall(".//c:ser", OOXML_NS)
    assert _xml_val(ep_ser_els[0], "c:dLbls/c:showVal") == "0"
    pt_lbls = ep_ser_els[0].findall("c:dLbls/c:dLbl", OOXML_NS)
    assert [_xml_val(lbl, "c:idx") for lbl in pt_lbls] == ["0", "2"]
    assert all(_xml_val(lbl, "c:showVal") == "1" for lbl in pt_lbls)
    assert all(_xml_val(lbl, "c:numFmt", "formatCode") == "#,##0" for lbl in pt_lbls)
    assert all(
        _xml_val(lbl, "c:spPr/a:solidFill/a:srgbClr") == str(SlideMaster.COLORS["bg_white"])
        for lbl in pt_lbls
    )
    assert all(lbl.find("c:spPr/a:ln/a:noFill", OOXML_NS) is not None for lbl in pt_lbls)
    if len(ep_ser_els) > 1:
        assert ep_ser_els[1].find("c:dLbls/c:dLbl", OOXML_NS) is None


def test_chart_unit_header_uses_full_width() -> None:
    """Verify chart subtitle and unit headers span the full chart box width."""
    prs = create_presentation()
    slide = add_clean_slide(prs)
    add_chart(
        slide,
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        SlideMaster.CONTENT_BOX,
        ("C1", "C2"),
        (("S1", (1.0, 2.0)),),
        ChartStyle(data_label_mode="all", unit="百万円・前年比(%)", subtitle="国内市場"),
    )
    text_shapes = [s for s in slide.shapes if s.has_text_frame]
    assert len(text_shapes) == 2
    assert all(s.width == SlideMaster.CONTENT_BOX.width for s in text_shapes)
    assert [cast(Any, s).text_frame.text for s in text_shapes] == [
        "国内市場",
        "(単位: 百万円・前年比(%))",
    ]


def test_shape_builder_table_and_slidenum_contracts() -> None:
    """Verify sub_grid remainder absorption, merged-cell table schema, and UUIDv5 slide numbers."""
    cbox = SlideMaster.CONTENT_BOX
    grid_cells = cbox.sub_grid(3, 3, Inches(0.1))
    assert grid_cells[-1].right == cbox.right
    assert grid_cells[-1].bottom == cbox.bottom

    prs = create_presentation()
    rem_w = Length(int(cbox.width) - int(Inches(0.5)))
    s1, s2 = add_clean_slide(prs), add_clean_slide(prs)
    ShapeBuilder.add_table(
        s1,
        cbox,
        ((TableCell((), TableCellStyle(pad_x=Inches(0.18)), col_span=2), TableCell()),),
        col_widths=(Inches(0.25), Inches(0.25), rem_w),
        row_heights=(cbox.height,),
    )
    _assert_table_ooxml_schema(prs, "merged_narrow_cols")

    ShapeBuilder.add_slide_number(s1, cbox)
    ShapeBuilder.add_slide_number(s2, cbox)
    prs_dup = create_presentation()
    ShapeBuilder.add_slide_number(add_clean_slide(prs_dup), cbox)
    guid_re = re.compile(
        r"^\{[0-9A-F]{8}-[0-9A-F]{4}-5[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}\}$"
    )

    def _slidenum_ids(target_prs: Any) -> list[str]:
        buf = io.BytesIO()
        target_prs.save(buf)
        with zipfile.ZipFile(buf) as zf:
            names = sorted(n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
            return [
                fld.attrib["id"]
                for name in names
                for fld in ET.fromstring(zf.read(name)).findall(
                    ".//a:fld[@type='slidenum']", OOXML_NS
                )
            ]

    slide_ids, dup_ids = _slidenum_ids(prs), _slidenum_ids(prs_dup)
    assert len(slide_ids) == 2 and slide_ids[0] != slide_ids[1]
    assert all(guid_re.match(gid) for gid in slide_ids)
    assert dup_ids == [slide_ids[0]]


def test_primitive_type_fail_fast_contracts() -> None:
    """Verify SafeText, FiniteFloat, and StrictIntLiteral boundary contracts."""
    adapter: TypeAdapter[str] = TypeAdapter(SafeText)
    bad_texts = (
        "\u2028 \u2029 \x85",
        "\t\t",
        "A" * (MAX_TEXT_LEN + 1),
        "\x00",
        "a\x08b",
        "a\x0bb",
        "a\x0eb",
        "a\x1fb",
        "a\ud800b",
        "a\ufffeb",
        "a\uffffb",
    )
    for bad in bad_texts:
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
    hdr_payload = TEMPLATE_REGISTRY[hdr_tid].sample_payload
    no_hdr_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.renders_header)
    no_split_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.supports_split)
    wide_only_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and not s.supports_narrow_pane
    )
    no_tk_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.renders_header and not s.supports_takeaway
    )
    tk_split_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and s.supports_takeaway
    )
    no_tk_split_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and not s.supports_takeaway
    )
    split_restricted_tid = next(
        tid
        for tid in split_tids
        if not _split_eligible(TEMPLATE_REGISTRY[tid], TEMPLATE_REGISTRY[tid].sample_payload)
    )
    sec = {tid: s.effective_secondary_payload for tid, s in TEMPLATE_REGISTRY.items()}
    base_single = {"template_id": hdr_tid, "title": "T", "lead": "L", "payload": hdr_payload}
    base_split = {
        "template_id": split_tids[0],
        "title": "分割テストタイトル",
        "lead": "分割テストリード文",
        "payload": sec[split_tids[0]],
        "right_template_id": split_tids[-1],
        "right_payload": sec[split_tids[-1]],
    }
    bad_slides = [
        {k: v for k, v in base_split.items() if k != "right_payload"},
        {k: v for k, v in base_split.items() if k != "right_template_id"},
        {k: v for k, v in base_single.items() if k != "title"},
        {k: v for k, v in base_single.items() if k != "lead"},
        *(
            {
                "template_id": no_hdr_tid,
                "payload": TEMPLATE_REGISTRY[no_hdr_tid].sample_payload,
                hdr: "H",
            }
            for hdr in ("title", "lead", "footnote", "takeaway")
        ),
        {
            **base_single,
            "template_id": no_tk_tid,
            "payload": TEMPLATE_REGISTRY[no_tk_tid].sample_payload,
            "takeaway": "示唆",
        },
        {
            **base_split,
            "template_id": tk_split_tid,
            "payload": sec[tk_split_tid],
            "right_template_id": no_tk_split_tid,
            "right_payload": sec[no_tk_split_tid],
            "takeaway": "示唆",
        },
        {
            **base_split,
            "template_id": no_tk_split_tid,
            "payload": sec[no_tk_split_tid],
            "right_template_id": tk_split_tid,
            "right_payload": sec[tk_split_tid],
            "takeaway": "示唆",
        },
        {
            **base_split,
            "template_id": no_split_tid,
            "payload": TEMPLATE_REGISTRY[no_split_tid].sample_payload,
        },
        {
            **base_split,
            "right_template_id": no_split_tid,
            "right_payload": TEMPLATE_REGISTRY[no_split_tid].sample_payload,
        },
        {**base_single, "split_ratio": "60:40"},
        {
            **base_split,
            "right_template_id": wide_only_tid,
            "right_payload": sec[wide_only_tid],
            "split_ratio": "60:40",
        },
        {
            **base_split,
            "template_id": wide_only_tid,
            "payload": sec[wide_only_tid],
            "split_ratio": "40:60",
        },
        {
            **base_split,
            "template_id": split_restricted_tid,
            "payload": TEMPLATE_REGISTRY[split_restricted_tid].sample_payload,
        },
        {
            **base_split,
            "right_template_id": split_restricted_tid,
            "right_payload": TEMPLATE_REGISTRY[split_restricted_tid].sample_payload,
        },
    ]
    for bad_slide in bad_slides:
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(bad_slide)


def test_template_spec_fail_fast_contracts() -> None:
    """Verify TemplateSpec deep immutability, sample validation, and flag correlation contracts."""
    hdr_spec = next(s for s in TEMPLATE_REGISTRY.values() if s.supports_split)
    no_hdr_spec = next(s for s in TEMPLATE_REGISTRY.values() if not s.renders_header)
    no_split_spec = next(s for s in TEMPLATE_REGISTRY.values() if not s.supports_split)
    sec_spec = next(s for s in TEMPLATE_REGISTRY.values() if s.secondary_sample_payload is not None)
    split_restricted_spec = next(
        s
        for s in TEMPLATE_REGISTRY.values()
        if s.supports_split and not _split_eligible(s, s.sample_payload)
    )
    with pytest.raises(TypeError):
        hdr_spec.sample_payload["__mutated__"] = 1  # type: ignore[index]
    nested_map = next(
        v
        for s in TEMPLATE_REGISTRY.values()
        for seq in s.sample_payload.values()
        if isinstance(seq, tuple)
        for v in seq
        if isinstance(v, Mapping)
    )
    with pytest.raises(TypeError):
        nested_map["__mutated__"] = 1  # type: ignore[index]

    for base_spec, overrides in (
        (hdr_spec, {"layout_type": "cover", "renders_header": True}),
        (no_hdr_spec, {"renders_header": False, "supports_takeaway": True}),
        (no_hdr_spec, {"renders_header": False, "supports_split": True}),
        (no_hdr_spec, {"renders_header": False, "sample_footnote": "出典: テスト"}),
        (no_split_spec, {"supports_split": False, "supports_narrow_pane": True}),
        (no_split_spec, {"supports_split": False, "secondary_sample_payload": {"_alt": 1}}),
        (sec_spec, {"secondary_sample_payload": sec_spec.sample_payload}),
    ):
        raw_spec: dict[str, Any] = {
            "payload_type": base_spec.payload_type,
            "description": "Bad",
            "summary_ja": "不正スペック",
            "sample_payload": base_spec.sample_payload,
            **overrides,
        }
        with pytest.raises(ValidationError):
            TemplateSpec.model_validate(raw_spec)

    for exc_type, base_s, split_flag, sample_overrides in (
        (ValueError, split_restricted_spec, True, {}),
        (ValidationError, hdr_spec, False, {"sample_payload": {"__invalid_field__": 1}}),
        (ValidationError, hdr_spec, True, {"secondary_sample_payload": {"__invalid_field__": 1}}),
        (ValidationError, hdr_spec, False, {"variant_payloads": ({"__invalid_field__": 1},)}),
    ):
        bad_sample_spec: dict[str, Any] = {
            "payload_type": base_s.payload_type,
            "description": "Bad",
            "summary_ja": "不正サンプル",
            "sample_payload": base_s.sample_payload,
            "supports_split": split_flag,
            **sample_overrides,
        }
        with pytest.raises(exc_type):
            TemplateSpec.model_validate(bad_sample_spec).validate_samples()


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
def test_plugin_dual_validation(tid: str) -> None:
    """Verify per-field SafeText blank rejection and 1000-char passthrough across plugins."""
    spec = TEMPLATE_REGISTRY[tid]
    model_cls = spec.payload_type
    text_paths = frozenset(
        r.field_path for r in devtools.collect_all_rules() if r.template_id == tid
    )
    assert text_paths

    for target in sorted(text_paths):

        def _blank(p: str, v: str, t: str = target) -> str:
            return " \n " if p == t else v

        bad_blank = _map_text_fields(spec.sample_payload, text_paths, _blank)
        with pytest.raises(ValidationError):
            model_cls.model_validate(bad_blank)

    max_payload = _map_text_fields(
        spec.sample_payload, text_paths, lambda _p, _v: "A" * MAX_TEXT_LEN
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
        body_box = controller.render_standard_frame(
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

    bad_slide = add_clean_slide(prs)
    for bad_title, bad_lead, bad_footnote, bad_takeaway in (
        ("   ", "L", None, None),
        ("T", "", None, None),
        ("T", "L", "   ", None),
        ("T", "L", None, " \t "),
    ):
        with pytest.raises(ValueError):
            controller.render_standard_frame(
                bad_slide, bad_title, bad_lead, bad_footnote, takeaway=bad_takeaway
            )
    assert not bad_slide.shapes


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
def test_plugin_mode_geometry_and_font_invariance(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap, token typography, and font invariance per mode."""
    spec = TEMPLATE_REGISTRY[tid]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    prs = create_presentation()
    text_paths = frozenset(
        r.field_path for r in devtools.collect_all_rules() if r.template_id == tid
    )

    for mode in devtools.modes_for_spec(spec):
        box = _pane_box(spec, mode)
        raw_base = spec.sample_payload if mode == "single" else spec.effective_secondary_payload
        shapes = _render_shapes(prs, spec, render_fn, raw_base, box)
        _assert_geometry(shapes, box, tid, f"{mode}:base")
        _assert_typography(shapes, tid)

        char_1 = _map_text_fields(raw_base, text_paths, lambda _p, _v: "A")
        shapes_1 = _render_shapes(prs, spec, render_fn, char_1, box)
        _assert_typography(shapes_1, tid)
        char_300 = _map_text_fields(
            char_1, text_paths, lambda _p, ch: ch * METAMORPHIC_LONG_TEXT_LEN
        )
        shapes_300 = _render_shapes(prs, spec, render_fn, char_300, box)
        _assert_typography(shapes_300, tid)
        assert [f.size for f in _observe_fonts(shapes_1)] == [
            f.size for f in _observe_fonts(shapes_300)
        ], f"Font drift in {tid} ({mode})"

        if spec.supports_takeaway:
            tk_box = _pane_box(spec, mode, with_takeaway=True)
            tk_shapes = _render_shapes(prs, spec, render_fn, raw_base, tk_box)
            _assert_geometry(tk_shapes, tk_box, tid, f"{mode}:takeaway")
            _assert_typography(tk_shapes, tid)


@pytest.mark.parametrize(
    ("tid", "v_idx"),
    VARIANT_CASES,
    ids=[f"{tid}-v{v_idx}" for tid, v_idx in VARIANT_CASES],
)
def test_plugin_variant_geometry(tid: str, v_idx: int) -> None:
    """Verify 1 EMU containment, 2D non-overlap, and token typography per variant payload."""
    spec = TEMPLATE_REGISTRY[tid]
    raw_variant = spec.variant_payloads[v_idx]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    prs = create_presentation()

    v_modes: list[devtools.LayoutMode] = ["single"]
    if spec.supports_split and _split_eligible(spec, raw_variant):
        v_modes.append("split_half")
        if spec.supports_narrow_pane:
            v_modes.append("split_narrow")
    for v_mode in v_modes:
        box = _pane_box(spec, v_mode)
        shapes = _render_shapes(prs, spec, render_fn, raw_variant, box)
        _assert_geometry(shapes, box, tid, f"variant[{v_idx}]:{v_mode}")
        _assert_typography(shapes, tid)
        if spec.supports_takeaway:
            tk_box = _pane_box(spec, v_mode, with_takeaway=True)
            tk_shapes = _render_shapes(prs, spec, render_fn, raw_variant, tk_box)
            _assert_geometry(tk_shapes, tk_box, tid, f"variant[{v_idx}]:{v_mode}:takeaway")
            _assert_typography(tk_shapes, tid)


@pytest.mark.parametrize(
    "deck_path",
    sorted(p for p in (REPO_ROOT / "examples").glob("*.json") if p.name != "sample_deck.json"),
    ids=lambda p: p.name,
)
def test_example_decks_schema_validity(deck_path: Path) -> None:
    """Verify hand-crafted example decks remain valid and full pattern deck renders cleanly."""
    deck = PresentationDeck.model_validate_json(deck_path.read_bytes())
    if deck_path.name == "all_patterns_deck.json":
        prs, _ = controller.generate_presentation(deck)
        canvas = BoundingBox(
            Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT
        )
        for idx, (sdef, slide) in enumerate(zip(deck.slides, prs.slides, strict=True), start=1):
            slide_shapes = list(slide.shapes)
            _assert_geometry(slide_shapes, canvas, sdef.template_id, f"{deck_path.name}#{idx}")
            _assert_typography(slide_shapes, sdef.template_id)
        _assert_table_ooxml_schema(prs, deck_path.name)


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
    ("error_kind", "expected_code"),
    [
        ("invalid_json", 1),
        ("engine_error", 2),
        ("missing_input", 3),
        ("unwritable_output", 3),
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
    in_file, out_file = tmp_path / "in.json", tmp_path / "out.pptx"
    match error_kind:
        case "invalid_json":
            in_file.write_text("{ invalid json }", encoding="utf-8")
        case "engine_error":

            def _boom(_deck: PresentationDeck) -> Any:
                raise RuntimeError("engine boom")

            monkeypatch.setattr("slide_engine.__main__.generate_presentation", _boom)
            in_file.write_bytes(_minimal_deck_json())
        case "missing_input":
            pass
        case _:
            in_file.write_bytes(_minimal_deck_json())
            out_file = tmp_path / "no_dir" / "nested" / "out.pptx"

    monkeypatch.setattr(sys, "argv", ["slide-engine", "-i", str(in_file), "-o", str(out_file)])
    with pytest.raises(SystemExit) as exc_cli:
        main()
    assert exc_cli.value.code == expected_code
    stderr_text = capsys.readouterr().err
    assert "deck_generation_summary" not in stderr_text
    if error_kind == "engine_error":
        lines = stderr_text.strip().splitlines()
        assert len(lines) == 1
        err_payload = json.loads(lines[0])
        assert err_payload["event"] == "fatal_engine_error"
        assert err_payload["error_type"] == "RuntimeError"
        assert err_payload["message"] == "engine boom"
        assert "Traceback" in err_payload["traceback"] and "_boom" in err_payload["traceback"]

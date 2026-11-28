"""Essential invariant and boundary contract test suite for Slide Engine."""

from __future__ import annotations

import ast
import io
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping, Sequence
from itertools import combinations, pairwise
from pathlib import Path
from typing import Any, Final, TypeAliasType, cast, get_args

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Length, Pt
from pydantic import (
    AfterValidator,
    BaseModel,
    BeforeValidator,
    PlainValidator,
    TypeAdapter,
    ValidationError,
    WrapValidator,
)

from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ChartStyle,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableBorderSpec,
    TableCell,
    TableCellStyle,
    validate_chart_inputs,
)
from slide_engine.models import (
    MAX_TEXT_LEN,
    BasePayload,
    PresentationDeck,
    SafeText,
    SlideDefinition,
    TemplateSpec,
    get_template_registry,
    natural_sort_key,
)

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
SAMPLE_DECK_PATH: Final[Path] = REPO_ROOT / "examples" / "sample_deck.json"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()

EMU_TOL: Final[int] = 1
METAMORPHIC_LONG_TEXT_LEN: Final[int] = 300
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


def _collect_font_sizes(shapes: Sequence[Any], tid: str) -> list[Length]:
    tfs = [s.text_frame for s in shapes if s.has_text_frame]
    for s in shapes:
        if getattr(s, "has_table", False):
            tfs.extend(cell.text_frame for row in s.table.rows for cell in row.cells)
    sizes: list[Length] = []
    for tf in tfs:
        for p in tf.paragraphs:
            if p.text.strip():
                assert isinstance(p.font.size, Length) and p.font.size in ALLOWED_FONT_SIZES, tid
                assert p.font.name == SlideMaster.FONT_FAMILY_SECONDARY, tid
                for run in p.runs:
                    if run.text.strip() and (len(p.runs) > 1 or run.font.size is not None):
                        assert (
                            isinstance(run.font.size, Length)
                            and run.font.size in ALLOWED_FONT_SIZES
                        ), tid
                        assert run.font.name == SlideMaster.FONT_FAMILY_SECONDARY, tid
                sizes.append(p.font.size)
    return sizes


def _assert_shapes_and_typography(
    shapes: Sequence[Any],
    container: BoundingBox,
    tid: str,
    ctx: str,
) -> list[Length]:
    text_shapes, data_shapes, bg_shapes = [], [], []
    for idx, shape in enumerate(shapes):
        assert _contains(container, shape), f"Overhang in {tid} ({ctx}):{idx}"
        if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip():
            text_shapes.append(shape)
        elif getattr(shape, "has_chart", False) or getattr(shape, "has_table", False):
            data_shapes.append(shape)
        else:
            bg_shapes.append(shape)

    for group, label in ((text_shapes, "Textboxes"), (bg_shapes, "Background shapes")):
        for s1, s2 in combinations(group, 2):
            assert not _overlaps(s1, s2), f"{label} overlap in {tid} ({ctx})"
    for d in data_shapes:
        for other in shapes:
            assert other is d or not _overlaps(d, other), f"Data overlap in {tid} ({ctx})"
    for t in text_shapes:
        for bg in bg_shapes:
            if _overlaps(t, bg):
                assert _contains(bg, t), f"Textbox collides with card border in {tid} ({ctx})"

    return _collect_font_sizes(shapes, tid)


def _assert_pptx_openxml_invariants(prs: Any, ctx: str) -> None:
    pptx_buf = io.BytesIO()
    prs.save(pptx_buf)
    a_ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
    xml_ns = {
        "a": a_ns,
        "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
        "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    }
    allowed_fonts = {SlideMaster.FONT_FAMILY_PRIMARY, SlideMaster.FONT_FAMILY_SECONDARY}
    allowed_chart_sz = {str(int(round(pt * 100))) for pt in SlideMaster.ALLOWED_FONT_PTS}

    def _border_sig(tc_pr: ET.Element, tag: str) -> tuple[dict[str, str], list[str]]:
        el = tc_pr.find(f"a:{tag}", xml_ns)
        assert el is not None, ctx
        return dict(el.attrib), [ET.tostring(ch, encoding="unicode") for ch in el]

    with zipfile.ZipFile(pptx_buf) as zf:
        for name in sorted(zf.namelist()):
            if name.startswith("ppt/charts/chart") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                chart_rprs = (
                    *root.findall(".//a:defRPr", xml_ns),
                    *root.findall(".//a:rPr", xml_ns),
                )
                assert chart_rprs, ctx
                for chart_r_pr in chart_rprs:
                    assert chart_r_pr.attrib.get("sz") in allowed_chart_sz, ctx
                    latin_el = chart_r_pr.find("a:latin", xml_ns)
                    ea_el = chart_r_pr.find("a:ea", xml_ns)
                    cs_el = chart_r_pr.find("a:cs", xml_ns)
                    assert (
                        latin_el is not None
                        and latin_el.attrib.get("typeface") == SlideMaster.FONT_FAMILY_SECONDARY
                    ), ctx
                    assert (
                        ea_el is not None
                        and ea_el.attrib.get("typeface") == SlideMaster.FONT_FAMILY_PRIMARY
                    ), ctx
                    assert (
                        cs_el is not None
                        and cs_el.attrib.get("typeface") == SlideMaster.FONT_FAMILY_SECONDARY
                    ), ctx
                if (bar_chart := root.find(".//c:barChart", xml_ns)) is not None:
                    grouping = bar_chart.find("c:grouping", xml_ns)
                    if grouping is not None and grouping.attrib.get("val") == "percentStacked":
                        ser_vals = [
                            [
                                float(v.text)
                                for v in ser.findall("./c:val//c:pt/c:v", xml_ns)
                                if v.text
                            ]
                            for ser in bar_chart.findall("c:ser", xml_ns)
                        ]
                        assert ser_vals and all(
                            math.isclose(sum(col), 1.0, abs_tol=1e-9)
                            for col in zip(*ser_vals, strict=True)
                        ), ctx
            elif name.startswith("ppt/slides/slide") and name.endswith(".xml"):
                root = ET.fromstring(zf.read(name))
                for r_el in root.findall(".//a:r", xml_ns):
                    t_el = r_el.find("a:t", xml_ns)
                    if t_el is not None and t_el.text and t_el.text.strip():
                        r_pr = r_el.find("a:rPr", xml_ns)
                        assert r_pr is not None, ctx
                        ea_el = r_pr.find("a:ea", xml_ns)
                        assert (
                            ea_el is not None and ea_el.attrib.get("typeface") in allowed_fonts
                        ), ctx
                for gf in root.findall(".//p:graphicFrame", xml_ns):
                    if (tbl := gf.find(".//a:tbl", xml_ns)) is None:
                        continue
                    ext = gf.find("p:xfrm/a:ext", xml_ns)
                    assert ext is not None, ctx
                    assert (
                        abs(
                            sum(
                                int(gc.attrib["w"])
                                for gc in tbl.findall("a:tblGrid/a:gridCol", xml_ns)
                            )
                            - int(ext.attrib["cx"])
                        )
                        <= EMU_TOL
                    ), ctx
                    assert (
                        abs(
                            sum(int(tr.attrib["h"]) for tr in tbl.findall("a:tr", xml_ns))
                            - int(ext.attrib["cy"])
                        )
                        <= EMU_TOL
                    ), ctx
                    tbl_pr = tbl.find("a:tblPr", xml_ns)
                    assert tbl_pr is not None and tbl_pr.find("a:tableStyleId", xml_ns) is None, ctx
                    for attr in (
                        "firstRow",
                        "lastRow",
                        "firstCol",
                        "lastCol",
                        "bandRow",
                        "bandCol",
                    ):
                        assert tbl_pr.attrib.get(attr) in (None, "0"), ctx
                    tc_prs: list[list[ET.Element]] = []
                    for tr in tbl.findall("a:tr", xml_ns):
                        row_prs: list[ET.Element] = []
                        for tc in tr.findall("a:tc", xml_ns):
                            tc_pr = tc.find("a:tcPr", xml_ns)
                            assert tc_pr is not None, ctx
                            for attr in ("marL", "marR", "marT", "marB", "anchor"):
                                assert attr in tc_pr.attrib, ctx
                            tags = [el.tag.removeprefix(f"{{{a_ns}}}") for el in tc_pr]
                            assert (
                                tags[:4] == ["lnL", "lnR", "lnT", "lnB"]
                                and len(tags) == 5
                                and tags[4] in {"noFill", "solidFill"}
                            ), ctx
                            row_prs.append(tc_pr)
                        tc_prs.append(row_prs)
                    for r in range(len(tc_prs)):
                        for c in range(len(tc_prs[r]) - 1):
                            assert _border_sig(tc_prs[r][c], "lnR") == _border_sig(
                                tc_prs[r][c + 1], "lnL"
                            ), ctx
                    for r in range(len(tc_prs) - 1):
                        for c in range(len(tc_prs[r])):
                            assert _border_sig(tc_prs[r][c], "lnB") == _border_sig(
                                tc_prs[r + 1][c], "lnT"
                            ), ctx


# ======================================================================
# 1. Architecture, DAG & Registry Bijection
# ======================================================================


def test_architecture_dag_and_universal_purity() -> None:
    """Verify 4-layer DAG, zero CORE-XX leakage, and template registry bijection."""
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
    controller.build_dynamic_dispatch_table()
    assert set(TEMPLATE_REGISTRY) == expected_tids

    for py_file in sorted(PKG_DIR.glob("*.py")):
        is_plugin = py_file.stem.startswith("render_core_")
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
        for target_mod, imported_names in _extract_internal_imports(tree):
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
    prs = controller.create_presentation()
    slide = controller.add_clean_slide(prs)
    for call in (
        lambda: BoundingBox(Length(-1), Length(0), Inches(1), Inches(1)),
        lambda: BoundingBox(Length(0), Length(0), Length(0), Inches(1)),
        lambda: cbox.sub_grid(0, 1, Inches(0)),
        lambda: cbox.center_vertical(Length(0)),
        lambda: cbox.align_right(Length(0)),
        lambda: cbox.inset(cbox.width, Length(0)),
        lambda: cbox.inset(Length(0), cbox.height),
        lambda: cbox.inset((Length(-1), Length(0)), Length(0)),
        lambda: cbox.split_horizontal_weights((), Inches(0)),
        lambda: cbox.split_horizontal_weights((1, 0), Inches(0)),
        lambda: cbox.split_horizontal_weights((1, 1), cbox.width),
        lambda: ParagraphSpec("x", font_pt=11.5),
        lambda: ShapeBuilder.add_textbox(slide, cbox, ()),
        lambda: ShapeBuilder.add_styled_card(slide, cbox, (), style=CardStyle()),
        lambda: ShapeBuilder.add_styled_card(
            slide,
            cbox,
            (ParagraphSpec("x"),),
            style=CardStyle(pad_x=(Length(-1), Length(0))),
        ),
        lambda: ShapeBuilder.add_styled_card(
            slide,
            cbox,
            (ParagraphSpec("x"),),
            style=CardStyle(pad_y=Length(-1)),
        ),
        lambda: ShapeBuilder.add_styled_card(
            slide,
            BoundingBox(Length(0), Length(0), Inches(0.2), Inches(0.2)),
            (ParagraphSpec("x"),),
            style=CardStyle(),
        ),
        lambda: ShapeBuilder.set_first_slide_number(prs, -1),
        lambda: ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.PIE,
            cbox,
            ("A",),
            (("S1", (1.0,)),),
            ChartStyle(),
        ),
        lambda: ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            cbox,
            (),
            (("S1", ()),),
            ChartStyle(),
        ),
        lambda: ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            cbox,
            ("A",),
            (),
            ChartStyle(),
        ),
        lambda: ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            cbox,
            ("A", "B"),
            (("S1", (1.0,)),),
            ChartStyle(),
        ),
        lambda: ShapeBuilder.add_chart(
            slide,
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            cbox,
            ("A",),
            (("S1", (float("nan"),)),),
            ChartStyle(),
        ),
        lambda: CardStyle(pad_x=Length(-1)),
        lambda: ChartStyle(data_label_mode="highlight_only"),
        lambda: ChartStyle(highlight_series_index=-1),
        lambda: ChartStyle(percent_decimals=cast(Any, 2)),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_STACKED_100,
            ("A",),
            (("S1", (-1.0,)),),
            ChartStyle(),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_STACKED_100,
            ("A",),
            (("S1", (0.0,)),),
            ChartStyle(),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A",),
            (("S1", (1.0,)),),
            ChartStyle(highlight_series_index=1),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A",),
            (("S1", (1.0,)), ("S2", (2.0,)), ("S3", (3.0,)), ("S4", (4.0,)), ("S5", (5.0,))),
            ChartStyle(highlight_series_index=0),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A",),
            (("S1", (1.0,)), ("S2", (2.0,))),
            ChartStyle(highlight_category_index=0),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.LINE_MARKERS,
            ("A",),
            (("S1", (1.0,)),),
            ChartStyle(highlight_category_index=0),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_STACKED_100,
            ("A",),
            (("S1", (1.0,)),),
            ChartStyle(highlight_category_index=0),
        ),
        lambda: validate_chart_inputs(
            XL_CHART_TYPE.COLUMN_CLUSTERED,
            ("A",),
            (("S1", (1.0,)),),
            ChartStyle(highlight_category_index=1),
        ),
        lambda: TableCell(col_span=0),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            ((TableCell(col_span=2),),),
            col_widths=(cbox.width,),
            row_heights=(cbox.height,),
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            ((TableCell(),),),
            col_widths=(
                Length(int(cbox.width) // 2),
                Length(int(cbox.width) - int(cbox.width) // 2),
            ),
            row_heights=(cbox.height,),
        ),
        lambda: TableCellStyle(pad_x=Length(-1)),
        lambda: TableCellStyle(pad_x=(Length(-1), Length(0))),
        lambda: TableCellStyle(pad_x=(Length(0), Length(-1))),
        lambda: ShapeBuilder.add_table(
            slide, cbox, (), col_widths=(cbox.width,), row_heights=(cbox.height,)
        ),
        lambda: ShapeBuilder.add_table(
            slide, cbox, ((TableCell(),),), col_widths=(), row_heights=(cbox.height,)
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            ((TableCell(), TableCell()), (TableCell(),)),
            col_widths=(
                Length(int(cbox.width) // 2),
                Length(int(cbox.width) - int(cbox.width) // 2),
            ),
            row_heights=(
                Length(int(cbox.height) // 2),
                Length(int(cbox.height) - int(cbox.height) // 2),
            ),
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
            ((TableCell(),),),
            col_widths=(Length(0),),
            row_heights=(cbox.height,),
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
            ((TableCell((), TableCellStyle(pad_x=Inches(0.3))), TableCell()),),
            col_widths=(Inches(0.5), Length(int(cbox.width) - int(Inches(0.5)))),
            row_heights=(cbox.height,),
        ),
        lambda: ShapeBuilder.add_table(
            slide,
            cbox,
            (
                (
                    TableCell(
                        (),
                        TableCellStyle(pad_x=(Inches(0.3), Inches(0.2))),
                    ),
                    TableCell(),
                ),
            ),
            col_widths=(Inches(0.5), Length(int(cbox.width) - int(Inches(0.5)))),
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
            col_widths=(
                Length(int(cbox.width) // 2),
                Length(int(cbox.width) - int(cbox.width) // 2),
            ),
            row_heights=(cbox.height,),
        ),
    ):
        with pytest.raises(ValueError):
            call()


def test_safetext_fail_fast_bounds() -> None:
    """Verify SafeText rejects whitespace-only and over-length inputs."""
    adapter: TypeAdapter[str] = TypeAdapter(SafeText)
    for bad in ("\u2028 \u2029 \x85", "A" * (MAX_TEXT_LEN + 1)):
        with pytest.raises(ValidationError):
            adapter.validate_python(bad)


def test_slide_definition_and_deck_rejections() -> None:
    """Verify SlideDefinition and PresentationDeck reject invalid IDs, splits, and headers."""
    split_tids = [t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split]
    no_hdr_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.renders_header)
    no_split_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if not s.supports_split)
    no_split_payload = TEMPLATE_REGISTRY[no_split_tid].sample_payload
    wide_only_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and not s.supports_narrow_pane
    )
    wide_only_payload = TEMPLATE_REGISTRY[wide_only_tid].effective_secondary_payload
    no_tk_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.renders_header and not s.supports_takeaway
    )
    tk_split_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and s.supports_takeaway
    )
    no_tk_split_tid = next(
        t for t, s in TEMPLATE_REGISTRY.items() if s.supports_split and not s.supports_takeaway
    )
    split_restricted_tids = [
        tid for tid in split_tids if TEMPLATE_REGISTRY[tid].invalid_split_payloads
    ]
    assert split_restricted_tids
    base_split = {
        "template_id": split_tids[0],
        "title": "分割テストタイトル",
        "lead": "分割テストリード文",
        "payload": TEMPLATE_REGISTRY[split_tids[0]].effective_secondary_payload,
        "right_template_id": split_tids[-1],
        "right_payload": TEMPLATE_REGISTRY[split_tids[-1]].effective_secondary_payload,
    }
    hdr_tid = split_tids[0]
    hdr_payload = TEMPLATE_REGISTRY[hdr_tid].sample_payload
    bad_slides = [
        {"template_id": "UNKNOWN-99", "title": "T", "lead": "L", "payload": {"title": "OK"}},
        {
            "template_id": hdr_tid,
            "title": "T",
            "subtitle": "S",
            "lead": "L",
            "payload": hdr_payload,
        },
        {k: v for k, v in base_split.items() if k != "right_payload"},
        {k: v for k, v in base_split.items() if k != "right_template_id"},
        {"template_id": hdr_tid, "lead": "L", "payload": hdr_payload},
        {"template_id": hdr_tid, "title": "T", "payload": hdr_payload},
        {"template_id": hdr_tid, "payload": hdr_payload},
        *(
            {
                "template_id": no_hdr_tid,
                "payload": TEMPLATE_REGISTRY[no_hdr_tid].sample_payload,
                hdr: "H",
            }
            for hdr in ("title", "lead", "footnote", "takeaway")
        ),
        {
            "template_id": no_tk_tid,
            "title": "T",
            "lead": "L",
            "takeaway": "示唆テキスト",
            "payload": TEMPLATE_REGISTRY[no_tk_tid].sample_payload,
        },
        {
            **base_split,
            "template_id": tk_split_tid,
            "payload": TEMPLATE_REGISTRY[tk_split_tid].effective_secondary_payload,
            "right_template_id": no_tk_split_tid,
            "right_payload": TEMPLATE_REGISTRY[no_tk_split_tid].effective_secondary_payload,
            "takeaway": "示唆テキスト",
        },
        {
            **base_split,
            "template_id": no_tk_split_tid,
            "payload": TEMPLATE_REGISTRY[no_tk_split_tid].effective_secondary_payload,
            "right_template_id": tk_split_tid,
            "right_payload": TEMPLATE_REGISTRY[tk_split_tid].effective_secondary_payload,
            "takeaway": "示唆テキスト",
        },
        {**base_split, "template_id": no_split_tid, "payload": no_split_payload},
        {**base_split, "right_template_id": no_split_tid, "right_payload": no_split_payload},
        {
            "template_id": hdr_tid,
            "title": "T",
            "lead": "L",
            "payload": hdr_payload,
            "split_ratio": "60:40",
        },
        {
            "template_id": hdr_tid,
            "title": "T",
            "lead": "L",
            "payload": hdr_payload,
            "split_ratio": "50:50",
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
        *(
            {
                **base_split,
                "template_id": restricted_tid,
                "payload": TEMPLATE_REGISTRY[restricted_tid].invalid_split_payloads[0],
            }
            for restricted_tid in split_restricted_tids
        ),
        *(
            {
                **base_split,
                "right_template_id": restricted_tid,
                "right_payload": TEMPLATE_REGISTRY[restricted_tid].invalid_split_payloads[0],
            }
            for restricted_tid in split_restricted_tids
        ),
    ]
    for bad_slide in bad_slides:
        with pytest.raises(ValidationError):
            SlideDefinition.model_validate(bad_slide)

    with pytest.raises(ValidationError):
        TemplateSpec(
            payload_type=TEMPLATE_REGISTRY[no_hdr_tid].payload_type,
            description="Bad",
            summary_ja="不正スペック",
            sample_payload=TEMPLATE_REGISTRY[no_hdr_tid].sample_payload,
            renders_header=False,
            supports_takeaway=True,
        )
    with pytest.raises(ValidationError):
        TemplateSpec(
            payload_type=TEMPLATE_REGISTRY[no_hdr_tid].payload_type,
            description="BadFootnote",
            summary_ja="不正注記スペック",
            sample_payload=TEMPLATE_REGISTRY[no_hdr_tid].sample_payload,
            renders_header=False,
            sample_footnote="出典: テスト",
        )

    sec_spec = next(s for s in TEMPLATE_REGISTRY.values() if s.secondary_sample_payload is not None)
    for bad_variants in (
        (sec_spec.sample_payload,),
        (sec_spec.effective_secondary_payload,),
        (sec_spec.effective_secondary_payload, sec_spec.effective_secondary_payload),
    ):
        with pytest.raises(ValidationError):
            TemplateSpec(
                payload_type=sec_spec.payload_type,
                description="BadVariants",
                summary_ja="不正バリアント",
                sample_payload=sec_spec.sample_payload,
                secondary_sample_payload=sec_spec.secondary_sample_payload,
                supports_split=sec_spec.supports_split,
                supports_narrow_pane=sec_spec.supports_narrow_pane,
                supports_takeaway=sec_spec.supports_takeaway,
                renders_header=sec_spec.renders_header,
                layout_type=sec_spec.layout_type,
                variant_payloads=bad_variants,
            )

    with pytest.raises(ValidationError):
        TemplateSpec(
            payload_type=sec_spec.payload_type,
            description="DupInvalids",
            summary_ja="重複異常系",
            sample_payload=sec_spec.sample_payload,
            invalid_payloads=({}, {}),
        )
    with pytest.raises(ValidationError):
        TemplateSpec(
            payload_type=TEMPLATE_REGISTRY[no_split_tid].payload_type,
            description="SplitInvalidsOnNonSplit",
            summary_ja="非分割での分割異常系指定",
            sample_payload=no_split_payload,
            supports_split=False,
            invalid_split_payloads=({},),
        )
    with pytest.raises(ValidationError):
        TemplateSpec(
            payload_type=sec_spec.payload_type,
            description="DupSplitInvalids",
            summary_ja="重複分割異常系",
            sample_payload=sec_spec.sample_payload,
            supports_split=True,
            invalid_split_payloads=({}, {}),
        )

    with pytest.raises(ValidationError) as unknown_tid_exc:
        SlideDefinition.model_validate(
            {"template_id": "UNKNOWN-99", "title": "T", "lead": "L", "payload": {"bad": 1}}
        )
    unknown_errs = unknown_tid_exc.value.errors()
    assert len(unknown_errs) == 1 and unknown_errs[0]["loc"] == ("template_id",)

    with pytest.raises(ValidationError):
        PresentationDeck.model_validate({"slides": []})


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


def _has_custom_validators(model_cls: type[BaseModel]) -> bool:
    decs = model_cls.__pydantic_decorators__
    if decs.model_validators or decs.field_validators:
        return True
    for finfo in model_cls.model_fields.values():
        stack: list[Any] = [finfo.annotation, *finfo.metadata]
        seen: set[int] = set()
        while stack:
            item = stack.pop()
            if id(item) in seen:
                continue
            seen.add(id(item))
            if isinstance(
                item,
                AfterValidator | BeforeValidator | PlainValidator | WrapValidator,
            ):
                if (
                    item.func is not tuple
                    and getattr(item.func, "__module__", None) != "slide_engine.models"
                ):
                    return True
            elif isinstance(item, TypeAliasType):
                if item.__module__ != "slide_engine.models":
                    stack.append(item.__value__)
            elif isinstance(item, type) and issubclass(item, BaseModel):
                if _has_custom_validators(item):
                    return True
            else:
                stack.extend(get_args(item))
    return False


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_dual_validation(tid: str) -> None:
    """Verify per-field SafeText rejection, custom validator rejections, and 1000-char passthrough."""
    spec = TEMPLATE_REGISTRY[tid]
    model_cls = spec.payload_type
    metas = devtools.extract_field_metadata(model_cls)

    assert bool(spec.invalid_payloads) == _has_custom_validators(model_cls), (
        f"{tid} SPEC.invalid_payloads must match custom validator presence"
    )
    for bad_invalid in spec.invalid_payloads:
        with pytest.raises(ValidationError) as exc_info:
            model_cls.model_validate(bad_invalid)
        assert any(err["type"] == "value_error" for err in exc_info.value.errors()), (
            f"{tid} invalid_payloads entry must trigger a custom validator value_error"
        )
    has_split_validator = model_cls.validate_split_payload is not BasePayload.validate_split_payload
    assert bool(spec.invalid_split_payloads) == has_split_validator, (
        f"{tid} SPEC.invalid_split_payloads must match validate_split_payload override"
    )
    for bad_split in spec.invalid_split_payloads:
        valid_single = model_cls.model_validate(bad_split)
        with pytest.raises(ValueError):
            valid_single.validate_split_payload()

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


# ======================================================================
# 4. Physical Geometry & Metamorphic Typography Invariants
# ======================================================================


def test_standard_frame_geometry_and_typography() -> None:
    """Verify standard header/footer containment, non-overlap, page number field, and typography."""
    prs = controller.create_presentation()
    slide = controller.add_clean_slide(prs)
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    body_box = controller.render_standard_frame(
        slide,
        "現状分析と最適化方針",
        "クラウド統合により運用コストを40%削減し、意思決定リードタイムを半減する",
        "出典: 社内試算 (2026年11月)",
    )
    shapes: list[Any] = list(slide.shapes)
    assert _assert_shapes_and_typography(shapes, canvas, "CORE-COMMON", "frame")
    assert _contains(canvas, body_box)
    assert all(not _overlaps(shape, body_box) for shape in shapes)

    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(buf) as zf:
        slide_xml = ET.fromstring(zf.read("ppt/slides/slide1.xml"))
    fld_tag = "{http://schemas.openxmlformats.org/drawingml/2006/main}fld"
    assert any(el.attrib.get("type") == "slidenum" for el in slide_xml.iter(fld_tag))

    tk_slide = controller.add_clean_slide(prs)
    tk_body = controller.render_standard_frame(
        tk_slide,
        "現状分析と最適化方針",
        "クラウド統合により運用コストを40%削減し、意思決定リードタイムを半減する",
        "出典: 社内試算 (2026年11月)",
        takeaway="次アクション：クラウド基盤へ開発投資の60%を集中配分する",
    )
    tk_shapes: list[Any] = list(tk_slide.shapes)
    assert _assert_shapes_and_typography(tk_shapes, canvas, "CORE-COMMON", "frame_takeaway")
    assert _contains(canvas, tk_body)
    assert tk_body.height < body_box.height
    assert all(not _overlaps(shape, tk_body) for shape in tk_shapes)

    ws_slide = controller.add_clean_slide(prs)
    ws_body = controller.render_standard_frame(
        ws_slide,
        "現状分析と最適化方針",
        "クラウド統合により運用コストを40%削減し、意思決定リードタイムを半減する",
        "出典: 社内試算 (2026年11月)",
        takeaway="   ",
    )
    assert ws_body == SlideMaster.CONTENT_BOX
    assert len(ws_slide.shapes) == len(shapes)

    lead_slide = controller.add_clean_slide(prs)
    ShapeBuilder.add_textbox(
        lead_slide,
        body_box,
        (
            ParagraphSpec("注: 2026年時点の参考値", bold_lead_in=True),
            ParagraphSpec("要点：全角コロンのみ分割", bold_lead_in=True),
        ),
    )
    lead_shape: Any = lead_slide.shapes[0]
    lead_paras = lead_shape.text_frame.paragraphs
    assert len(lead_paras[0].runs) == 1 and not lead_paras[0].runs[0].font.bold
    assert [r.font.bold for r in lead_paras[1].runs] == [True, False]


def test_first_slide_number_for_cover_and_body_decks() -> None:
    """Verify firstSlideNum='0' is set iff the deck opens with a cover layout."""
    cover_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if s.layout_type == "cover")
    body_tid = next(t for t, s in TEMPLATE_REGISTRY.items() if s.layout_type == "body")

    for first_tid, expected in ((cover_tid, "0"), (body_tid, None)):
        slide_data: dict[str, Any] = {
            "template_id": first_tid,
            "payload": TEMPLATE_REGISTRY[first_tid].sample_payload,
        }
        if TEMPLATE_REGISTRY[first_tid].renders_header:
            slide_data["title"] = "検証タイトル"
            slide_data["lead"] = "検証リード文"
        deck = PresentationDeck(slides=[SlideDefinition.model_validate(slide_data)])
        prs, _ = controller.generate_presentation(deck)
        buf = io.BytesIO()
        prs.save(buf)
        with zipfile.ZipFile(buf) as zf:
            pres_xml = ET.fromstring(zf.read("ppt/presentation.xml"))
        assert pres_xml.attrib.get("firstSlideNum") == expected


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY.keys(), key=natural_sort_key))
def test_plugin_geometry_and_typography_invariants(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap, token-only typography, and font invariance."""
    spec = TEMPLATE_REGISTRY[tid]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    prs = controller.create_presentation()
    metas = devtools.extract_field_metadata(spec.payload_type)

    def _render_check(raw: Mapping[str, Any], box: BoundingBox, ctx: str) -> None:
        slide = controller.add_clean_slide(prs)
        render_fn(slide, spec.payload_type.model_validate(raw), box)
        _assert_shapes_and_typography(
            list(slide.shapes),
            box,
            tid,
            ctx,
        )

    def _render_font_sizes(raw: Mapping[str, Any], box: BoundingBox) -> list[Length]:
        slide = controller.add_clean_slide(prs)
        render_fn(slide, spec.payload_type.model_validate(raw), box)
        return _collect_font_sizes(list(slide.shapes), tid)

    configs: list[tuple[str, BoundingBox, Mapping[str, Any]]] = [
        (
            m,
            devtools.layout_box(spec, m),
            spec.sample_payload if m == "single" else spec.effective_secondary_payload,
        )
        for m in devtools.modes_for_spec(spec)
    ]
    if spec.supports_takeaway:
        configs.extend(
            (
                f"{m}:takeaway",
                devtools.layout_box(spec, m, with_takeaway=True),
                spec.sample_payload if m == "single" else spec.effective_secondary_payload,
            )
            for m in devtools.modes_for_spec(spec)
        )

    for mode_name, box, raw_base in configs:
        _render_check(raw_base, box, f"{mode_name}:raw_base")
        char_1 = devtools.transform_payload_strings(raw_base, metas, lambda _p, _: "A")
        if sizes_1 := _render_font_sizes(char_1, box):
            char_300 = devtools.transform_payload_strings(
                char_1, metas, lambda _p, ch: ch * METAMORPHIC_LONG_TEXT_LEN
            )
            sizes_300 = _render_font_sizes(char_300, box)
            assert sizes_1 == sizes_300, f"Font drift in {tid}"
        if mode_name in ("single", "single:takeaway"):
            std_obj = spec.payload_type.model_validate(raw_base)
            if (opt_none := _clear_optionals(raw_base, std_obj)) != raw_base:
                _render_check(opt_none, box, f"{mode_name}:opt_none")

    for v_idx, raw_variant in enumerate(spec.variant_payloads):
        v_box = devtools.layout_box(spec, "single")
        _render_check(raw_variant, v_box, f"variant[{v_idx}]:single")
        char_1 = devtools.transform_payload_strings(raw_variant, metas, lambda _p, _: "A")
        if sizes_1 := _render_font_sizes(char_1, v_box):
            char_300 = devtools.transform_payload_strings(
                char_1, metas, lambda _p, ch: ch * METAMORPHIC_LONG_TEXT_LEN
            )
            assert sizes_1 == _render_font_sizes(char_300, v_box), f"Font drift in {tid}"
        if spec.supports_takeaway:
            _render_check(
                raw_variant,
                devtools.layout_box(spec, "single", with_takeaway=True),
                f"variant[{v_idx}]:single:takeaway",
            )
        if spec.supports_split:
            v_obj = spec.payload_type.model_validate(raw_variant)
            try:
                v_obj.validate_split_payload()
            except ValueError:
                continue
            split_modes: list[devtools.LayoutMode] = ["split_half"]
            if spec.supports_narrow_pane:
                split_modes.append("split_narrow")
            for s_mode in split_modes:
                _render_check(
                    raw_variant,
                    devtools.layout_box(spec, s_mode),
                    f"variant[{v_idx}]:{s_mode}",
                )
                if spec.supports_takeaway:
                    _render_check(
                        raw_variant,
                        devtools.layout_box(spec, s_mode, with_takeaway=True),
                        f"variant[{v_idx}]:{s_mode}:takeaway",
                    )

    _assert_pptx_openxml_invariants(prs, tid)


@pytest.mark.parametrize(
    "deck_path",
    sorted((REPO_ROOT / "examples").glob("*.json")),
    ids=lambda p: p.name,
)
def test_example_decks_geometry_and_openxml_invariants(deck_path: Path) -> None:
    """Verify every tracked example deck satisfies schema, geometry, typography, and OpenXML invariants."""
    deck = PresentationDeck.model_validate_json(deck_path.read_bytes())
    prs, _ = controller.generate_presentation(deck)
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    for idx, (sdef, slide) in enumerate(zip(deck.slides, prs.slides, strict=True), start=1):
        _assert_shapes_and_typography(
            list(slide.shapes),
            canvas,
            sdef.template_id,
            f"{deck_path.name}#{idx}",
        )
    _assert_pptx_openxml_invariants(prs, deck_path.name)


# ======================================================================
# 5. Reverse Calculation Invariants
# ======================================================================


def test_reverse_calculation_invariants() -> None:
    """Verify reverse-calculated character limits are monotonic across narrower split widths."""
    metas_by_tid = {
        tid: devtools.extract_field_metadata(spec.payload_type)
        for tid, spec in TEMPLATE_REGISTRY.items()
    }
    rules = devtools.collect_all_rules()
    rules_by_key = {(r.template_id, r.layout_mode, r.field_path): r for r in rules}

    for tid, spec in TEMPLATE_REGISTRY.items():
        modes = devtools.modes_for_spec(spec)
        text_fields = [fp for fp, m in metas_by_tid[tid].items() if m.is_text]
        for wider, narrower in pairwise(modes):
            for fp in text_fields:
                wlim = rules_by_key[(tid, wider, fp)]
                nlim = rules_by_key[(tid, narrower, fp)]
                assert nlim.rec_chars <= wlim.rec_chars, (tid, wider, narrower, fp)
                assert nlim.max_chars <= wlim.max_chars, (tid, wider, narrower, fp)

    no_tk_spec = next(s for s in TEMPLATE_REGISTRY.values() if not s.supports_takeaway)
    with pytest.raises(ValueError):
        devtools.layout_box(no_tk_spec, "single", with_takeaway=True)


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
        case _:
            in_file = SAMPLE_DECK_PATH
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

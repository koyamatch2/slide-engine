"""Low-level OpenXML and python-pptx adapter (anti-corruption layer)."""

from __future__ import annotations

import copy
import re
import uuid
from collections.abc import Sequence
from typing import TYPE_CHECKING, Any, Final
from xml.sax.saxutils import quoteattr

from pptx.chart.axis import ValueAxis
from pptx.chart.data import ChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_AXIS_CROSSES
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.shapes.autoshape import AutoShapeType
from pptx.util import Centipoints, Length, Pt

if TYPE_CHECKING:
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import Slide
    from pptx.text.text import TextFrame

__all__ = [
    "OoxmlColor",
    "apply_native_bullet_xml",
    "apply_table_cell_tc_pr",
    "build_chart_data",
    "configure_d_lbl_xml",
    "configure_font",
    "disable_point_invert_if_negative",
    "insert_slidenum_field_xml",
    "pin_category_axis_crosses_max",
    "pt_length",
    "purge_slide_shapes",
    "reset_notes_text_frame",
    "rgb_color",
    "sanitize_xml_lines",
    "set_bar_plot_overlap",
    "set_first_slide_number_xml",
    "set_line_style",
    "set_solid_fill",
    "shape_supports_adjustment",
    "split_combo_bar_line_chart",
    "strip_table_style_id",
]

type OoxmlColor = RGBColor

_TAB_RUN_RE: Final[re.Pattern[str]] = re.compile(r"\t+")
_INVALID_XML_CHAR_RE: Final[re.Pattern[str]] = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]"
)

_OOXML_BULLET_SIZE_PCT: Final[str] = "100000"
_OOXML_LANG: Final[str] = "ja-JP"
_SLIDE_NUM_NAMESPACE: Final[uuid.UUID] = uuid.UUID("b6f15528-f159-4107-2d45-c7b5e268a3e5")
_P_PR_BULLET_TAGS: Final[tuple[str, ...]] = (
    "a:buNone",
    "a:buClr",
    "a:buSzPct",
    "a:buFont",
    "a:buChar",
    "a:buAutoNum",
)
_P_PR_POST_BULLET_TAGS: Final[tuple[str, ...]] = ("a:tabLst", "a:defRPr", "a:extLst")
_R_PR_POST_FONT_TAGS: Final[tuple[str, ...]] = (
    "a:sym",
    "a:hlinkClick",
    "a:hlinkMouseOver",
    "a:rtl",
    "a:extLst",
)
_D_PT_POST_INVERT_TAGS: Final[tuple[str, ...]] = (
    "c:marker",
    "c:bubble3D",
    "c:explosion",
    "c:spPr",
    "c:pictureOptions",
    "c:extLst",
)
_VAL_AX_POST_CROSS_BETWEEN_TAGS: Final[tuple[str, ...]] = (
    "c:majorUnit",
    "c:minorUnit",
    "c:dispUnits",
    "c:extLst",
)
_PRIMARY_CAT_AX_ID: Final[int] = 2068027336
_PRIMARY_VAL_AX_ID: Final[int] = 2113994440
_SECONDARY_CAT_AX_ID: Final[int] = 2068027337
_SECONDARY_VAL_AX_ID: Final[int] = 2113994441
_D_LBL_CHILD_ORDER: Final[tuple[str, ...]] = (
    "c:numFmt",
    "c:spPr",
    "c:txPr",
    "c:dLblPos",
    "c:showLegendKey",
    "c:showVal",
    "c:showCatName",
    "c:showSerName",
    "c:showPercent",
    "c:showBubbleSize",
    "c:separator",
    "c:showLeaderLines",
    "c:leaderLines",
    "c:extLst",
)


def rgb_color(r: int, g: int, b: int) -> OoxmlColor:
    """Create an immutable OpenXML RGB color token."""
    return RGBColor(r, g, b)  # type: ignore[no-untyped-call]


def pt_length(pt: float) -> Length:
    """Convert points to EMU Length."""
    return Pt(pt)


def set_line_style(line: Any, color: OoxmlColor, width_pt: float) -> None:
    """Apply solid color and point width to a shape or chart line."""
    line.color.rgb = color
    line.width = Pt(width_pt)


def set_solid_fill(fill: Any, color: OoxmlColor) -> None:
    """Apply solid RGB fill to a shape or chart fill object."""
    fill.solid()
    fill.fore_color.rgb = color


def configure_font(
    font: Any,
    font_pt: float,
    color: OoxmlColor,
    *,
    typefaces: tuple[str, str],
    bold: bool = False,
) -> None:
    """Apply East Asian/Latin font script separation, size, color, and bold weight."""
    primary_tf, secondary_tf = typefaces
    font.name = secondary_tf
    r_pr = font._element
    r_pr.set("lang", _OOXML_LANG)
    r_pr.remove_all("a:ea", "a:cs")
    for tag, typeface in (("ea", primary_tf), ("cs", secondary_tf)):
        r_pr.insert_element_before(
            parse_xml(f"<a:{tag} {nsdecls('a')} typeface={quoteattr(typeface)}/>"),
            *_R_PR_POST_FONT_TAGS,
        )
    font.size = Centipoints(round(font_pt * 100))
    font.color.rgb = color
    font.bold = bold


def apply_native_bullet_xml(
    paragraph: Any,
    indent_pt: float,
    color: OoxmlColor,
    bullet_typeface: str,
) -> None:
    """Apply hanging indent and OpenXML bullet properties before post-bullet paragraph elements."""
    indent_emu = int(Pt(indent_pt))
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.set("marL", str(indent_emu))
    p_pr.set("indent", str(-indent_emu))
    p_pr.remove_all(*_P_PR_BULLET_TAGS)
    for xml in (
        f'<a:buClr {nsdecls("a")}><a:srgbClr val="{color}"/></a:buClr>',
        f'<a:buSzPct {nsdecls("a")} val="{_OOXML_BULLET_SIZE_PCT}"/>',
        f"<a:buFont {nsdecls('a')} typeface={quoteattr(bullet_typeface)}/>",
        f'<a:buChar {nsdecls("a")} char="•"/>',
    ):
        p_pr.insert_element_before(parse_xml(xml), *_P_PR_POST_BULLET_TAGS)


def set_first_slide_number_xml(prs: PresentationType, first_num: int) -> None:
    """Set firstSlideNum on the presentation XML root."""
    prs._element.set("firstSlideNum", str(first_num))


def purge_slide_shapes(slide: Slide) -> None:
    """Remove all default placeholder shapes from a newly added slide."""
    for shape in list(slide.shapes):
        if (parent := shape.element.getparent()) is not None:
            parent.remove(shape.element)


def sanitize_xml_lines(text: str) -> list[str]:
    """Validate XML 1.0 safety, collapse runs of tabs, and return non-empty stripped lines."""
    if _INVALID_XML_CHAR_RE.search(text):
        raise ValueError("Text contains characters forbidden in XML 1.0.")
    return [
        stripped for line in text.splitlines() if (stripped := _TAB_RUN_RE.sub(" ", line).strip())
    ]


def reset_notes_text_frame(slide: Slide) -> TextFrame:
    """Return a cleared notesSlide TextFrame, failing fast when unavailable."""
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        raise ValueError("Slide notes text frame is unavailable.")
    tf.clear()  # type: ignore[no-untyped-call]
    return tf


def shape_supports_adjustment(shape_type: MSO_SHAPE) -> bool:
    """Return True when the OpenXML auto-shape geometry exposes adjustment handles."""
    return bool(AutoShapeType.default_adjustment_values(shape_type))


def insert_slidenum_field_xml(paragraph: Any, slide_id: int) -> None:
    """Insert a deterministic UUIDv5 native slidenum field into paragraph XML."""
    fld_rpr = copy.deepcopy(paragraph.font._element)
    fld_rpr.tag = qn("a:rPr")
    fld_id = f"{{{str(uuid.uuid5(_SLIDE_NUM_NAMESPACE, f'slidenum:{slide_id}')).upper()}}}"
    fld = parse_xml(f'<a:fld {nsdecls("a")} id="{fld_id}" type="slidenum"><a:t>‹#›</a:t></a:fld>')
    fld.insert(0, fld_rpr)
    paragraph._p.insert_element_before(fld, "a:endParaRPr")


def strip_table_style_id(table: Any) -> None:
    """Remove default PowerPoint theme tableStyleId so explicit borders/fills control appearance."""
    if (tbl_pr := table._tbl.tblPr) is not None:
        tbl_pr.remove_all("a:tableStyleId")


def _border_xml(tag: str, spec: tuple[float, OoxmlColor] | None) -> str:
    if spec is None:
        return f"<a:{tag} {nsdecls('a')}><a:noFill/></a:{tag}>"
    width_pt, rgb = spec
    w_emu = int(Pt(width_pt))
    return (
        f'<a:{tag} {nsdecls("a")} w="{w_emu}" cap="flat" cmpd="sng" algn="ctr">'
        f'<a:solidFill><a:srgbClr val="{rgb}"/></a:solidFill>'
        f'<a:prstDash val="solid"/></a:{tag}>'
    )


def apply_table_cell_tc_pr(
    cell: Any,
    *,
    left: tuple[float, OoxmlColor] | None,
    right: tuple[float, OoxmlColor] | None,
    top: tuple[float, OoxmlColor] | None,
    bottom: tuple[float, OoxmlColor] | None,
    fill_color: OoxmlColor | None,
) -> None:
    """Apply ECMA-376 ordered borders (lnL, lnR, lnT, lnB) and fill to a native table cell's tcPr element."""
    tc_pr = cell._tc.get_or_add_tcPr()
    del tc_pr[:]
    for tag, spec in (("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom)):
        tc_pr.append(parse_xml(_border_xml(tag, spec)))
    fill_xml = (
        f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{fill_color}"/></a:solidFill>'
        if fill_color is not None
        else f"<a:noFill {nsdecls('a')}/>"
    )
    tc_pr.append(parse_xml(fill_xml))


def build_chart_data(
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float], str]],
) -> Any:
    """Construct ChartData with per-series Excel number formats in a single embedded workbook."""
    chart_data = ChartData()  # type: ignore[no-untyped-call]
    chart_data.categories = list(categories)
    for name, values, number_format in series:
        chart_data.add_series(name, list(values), number_format=number_format)  # type: ignore[no-untyped-call]
    return chart_data


def split_combo_bar_line_chart(chart: Any, bar_series_count: int) -> tuple[Any, Any]:
    """Split trailing series into a secondary-axis <c:lineChart> with a 4-axis ECMA-376 pair."""
    plot_area: Any = chart._chartSpace.plotArea
    bar_chart: Any = plot_area.xCharts[0]
    total_series = len(bar_chart.sers)
    if isinstance(bar_series_count, bool) or not (1 <= bar_series_count < total_series):
        raise ValueError(
            f"bar_series_count must satisfy 1 <= bar_series_count < {total_series}, got {bar_series_count!r}."
        )
    cat_ax_1: Any = plot_area.catAx_lst[0]
    val_ax_1: Any = plot_area.valAx_lst[0]
    for ax_el, ax_id in zip(
        bar_chart.findall(qn("c:axId")), (_PRIMARY_CAT_AX_ID, _PRIMARY_VAL_AX_ID), strict=True
    ):
        ax_el.set("val", str(ax_id))
    for ax, tag, ax_id in (
        (cat_ax_1, "c:axId", _PRIMARY_CAT_AX_ID),
        (cat_ax_1, "c:crossAx", _PRIMARY_VAL_AX_ID),
        (val_ax_1, "c:axId", _PRIMARY_VAL_AX_ID),
        (val_ax_1, "c:crossAx", _PRIMARY_CAT_AX_ID),
    ):
        ax.find(qn(tag)).set("val", str(ax_id))
    val_ax_1.remove_all("c:crossBetween")
    val_ax_1.insert_element_before(
        parse_xml(f'<c:crossBetween {nsdecls("c")} val="between"/>'),
        *_VAL_AX_POST_CROSS_BETWEEN_TAGS,
    )

    line_chart: Any = parse_xml(
        f"<c:lineChart {nsdecls('c')}>"
        '<c:grouping val="standard"/>'
        '<c:varyColors val="0"/>'
        '<c:marker val="1"/>'
        '<c:smooth val="0"/>'
        f'<c:axId val="{_SECONDARY_CAT_AX_ID}"/>'
        f'<c:axId val="{_SECONDARY_VAL_AX_ID}"/>'
        "</c:lineChart>"
    )
    marker_el: Any = line_chart.find(qn("c:marker"))
    for ser in bar_chart.sers[bar_series_count:]:
        ser.remove_all("c:invertIfNegative", "c:pictureOptions", "c:shape")
        marker_el.addprevious(ser)
    bar_chart.addnext(line_chart)

    cat_ax_2: Any = parse_xml(
        f"<c:catAx {nsdecls('c')}>"
        f'<c:axId val="{_SECONDARY_CAT_AX_ID}"/>'
        '<c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="1"/>'
        '<c:axPos val="t"/>'
        '<c:majorTickMark val="none"/>'
        '<c:minorTickMark val="none"/>'
        '<c:tickLblPos val="none"/>'
        f'<c:crossAx val="{_SECONDARY_VAL_AX_ID}"/>'
        '<c:crosses val="max"/>'
        '<c:auto val="1"/>'
        '<c:lblAlgn val="ctr"/>'
        '<c:lblOffset val="100"/>'
        '<c:noMultiLvlLbl val="0"/>'
        "</c:catAx>"
    )
    val_ax_2: Any = parse_xml(
        f"<c:valAx {nsdecls('c')}>"
        f'<c:axId val="{_SECONDARY_VAL_AX_ID}"/>'
        '<c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/>'
        '<c:axPos val="r"/>'
        '<c:tickLblPos val="nextTo"/>'
        f'<c:crossAx val="{_SECONDARY_CAT_AX_ID}"/>'
        '<c:crosses val="max"/>'
        '<c:crossBetween val="between"/>'
        "</c:valAx>"
    )
    val_ax_1.addnext(cat_ax_2)
    cat_ax_2.addnext(val_ax_2)
    return ValueAxis(val_ax_1), ValueAxis(val_ax_2)  # type: ignore[no-untyped-call]


def pin_category_axis_crosses_max(cat_axis: Any) -> None:
    """Set <c:catAx>/<c:crosses val='max'/> so reversed horizontal-bar value axis stays at bottom."""
    cat_ax_el: Any = cat_axis._element
    cat_ax_el._remove_crossesAt()
    cat_ax_el.get_or_add_crosses().val = XL_AXIS_CROSSES.MAXIMUM


def set_bar_plot_overlap(plot: Any, overlap: int) -> None:
    """Explicitly write <c:overlap> on bar plot XML (preventing PowerPoint -27 fallback)."""
    plot_el: Any = plot._element
    plot_el.get_or_add_overlap().val = overlap


def disable_point_invert_if_negative(series: Any, point_idx: int) -> None:
    """Insert <c:invertIfNegative val='0'/> on a highlighted data point in schema order."""
    d_pt: Any = series._element.get_or_add_dPt_for_point(point_idx)
    d_pt.remove_all("c:invertIfNegative")
    d_pt.insert_element_before(
        parse_xml(f'<c:invertIfNegative {nsdecls("c")} val="0"/>'),
        *_D_PT_POST_INVERT_TAGS,
    )


def _insert_d_lbl_child(el: Any, tag: str, xml: str) -> None:
    """Insert a c:dLbl/c:dLbls child element preserving ECMA-376 schema order."""
    el.insert_element_before(
        parse_xml(xml),
        *_D_LBL_CHILD_ORDER[_D_LBL_CHILD_ORDER.index(tag) + 1 :],
    )


def configure_d_lbl_xml(
    d_lbl_obj: Any,
    *,
    number_format: str | None = None,
    white_color: OoxmlColor | None = None,
    show_val: bool = False,
) -> None:
    """Apply schema-ordered c:numFmt, white knockout c:spPr, and c:showVal on c:dLbl/c:dLbls."""
    el: Any = (
        d_lbl_obj._get_or_add_dLbl()
        if hasattr(d_lbl_obj, "_get_or_add_dLbl")
        else d_lbl_obj._element
    )
    updates: list[tuple[str, str]] = []
    if number_format is not None:
        updates.append(
            (
                "c:numFmt",
                f'<c:numFmt {nsdecls("c")} formatCode={quoteattr(number_format)} sourceLinked="0"/>',
            )
        )
    if white_color is not None:
        updates.append(
            (
                "c:spPr",
                f"<c:spPr {nsdecls('c', 'a')}>"
                f'<a:solidFill><a:srgbClr val="{white_color}"/></a:solidFill>'
                "<a:ln><a:noFill/></a:ln>"
                "</c:spPr>",
            )
        )
    if show_val:
        updates.append(("c:showVal", f'<c:showVal {nsdecls("c")} val="1"/>'))
    for tag, xml in updates:
        el.remove_all(tag)
        _insert_d_lbl_child(el, tag, xml)

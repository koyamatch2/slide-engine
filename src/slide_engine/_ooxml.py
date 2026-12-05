"""Low-level OpenXML and python-pptx adapter (anti-corruption layer)."""

from __future__ import annotations

import copy
import uuid
from collections.abc import Sequence
from typing import TYPE_CHECKING, Any, Final
from xml.sax.saxutils import quoteattr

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
    "append_paragraph",
    "apply_d_lbl_white_bg",
    "apply_native_bullet_xml",
    "apply_table_cell_tc_pr",
    "build_chart_data",
    "configure_font",
    "configure_point_d_lbl_xml",
    "disable_point_invert_if_negative",
    "insert_slidenum_field_xml",
    "pin_value_axis_crosses_max",
    "pt_length",
    "purge_slide_shapes",
    "rgb_color",
    "set_bar_plot_overlap",
    "set_first_slide_number_xml",
    "set_line_style",
    "set_solid_fill",
    "shape_supports_adjustment",
    "strip_table_style_id",
]

type OoxmlColor = RGBColor

_OOXML_BULLET_SIZE_PCT: Final[str] = "100000"
_OOXML_LANG: Final[str] = "ja-JP"
_SLIDE_NUM_NAMESPACE: Final[uuid.UUID] = uuid.UUID("b6f15528-f159-4107-2d45-c7b5e268a3e5")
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
            parse_xml(f'<a:{tag} {nsdecls("a")} typeface="{typeface}"/>'),
            *_R_PR_POST_FONT_TAGS,
        )
    font.size = Centipoints(round(font_pt * 100))
    font.color.rgb = color
    font.bold = bold


def append_paragraph(tf: TextFrame) -> Any:
    """Append and return a new paragraph inside a TextFrame."""
    return tf.add_paragraph()  # type: ignore[no-untyped-call]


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
    for xml in (
        f'<a:buClr {nsdecls("a")}><a:srgbClr val="{color}"/></a:buClr>',
        f'<a:buSzPct {nsdecls("a")} val="{_OOXML_BULLET_SIZE_PCT}"/>',
        f'<a:buFont {nsdecls("a")} typeface="{bullet_typeface}"/>',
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
    borders: Sequence[tuple[str, tuple[float, OoxmlColor] | None]],
    fill_color: OoxmlColor | None,
) -> None:
    """Apply ECMA-376 ordered borders and fill to a native table cell's tcPr element."""
    tc_pr = cell._tc.get_or_add_tcPr()
    del tc_pr[:]
    for tag, spec in borders:
        tc_pr.append(parse_xml(_border_xml(tag, spec)))
    fill_xml = (
        f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{fill_color}"/></a:solidFill>'
        if fill_color is not None
        else f"<a:noFill {nsdecls('a')}/>"
    )
    tc_pr.append(parse_xml(fill_xml))


def build_chart_data(
    number_format: str,
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float]]],
) -> Any:
    """Construct a python-pptx ChartData instance populated with categories and series."""
    chart_data = ChartData(number_format=number_format)  # type: ignore[no-untyped-call]
    chart_data.categories = list(categories)
    for name, values in series:
        chart_data.add_series(name, list(values))  # type: ignore[no-untyped-call]
    return chart_data


def pin_value_axis_crosses_max(val_axis: Any) -> None:
    """Set <c:valAx>/<c:crosses val='max'/> directly so horizontal bars keep bottom axis."""
    val_ax_el: Any = val_axis._element
    val_ax_el._remove_crossesAt()
    val_ax_el.get_or_add_crosses().val = XL_AXIS_CROSSES.MAXIMUM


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


def _apply_d_lbl_el_white_bg(el: Any, white_color: OoxmlColor) -> None:
    """Apply an opaque white knockout fill and zero border to a c:dLbl/c:dLbls element."""
    el.remove_all("c:spPr")
    _insert_d_lbl_child(
        el,
        "c:spPr",
        f"<c:spPr {nsdecls('c', 'a')}>"
        f'<a:solidFill><a:srgbClr val="{white_color}"/></a:solidFill>'
        "<a:ln><a:noFill/></a:ln>"
        "</c:spPr>",
    )


def apply_d_lbl_white_bg(data_labels: Any, white_color: OoxmlColor) -> None:
    """Apply an opaque white knockout fill and zero border to series data_labels."""
    _apply_d_lbl_el_white_bg(data_labels._element, white_color)


def configure_point_d_lbl_xml(
    pt_dl: Any,
    number_format: str,
    *,
    white_color: OoxmlColor | None = None,
) -> None:
    """Write explicit c:numFmt, optional white c:spPr, and c:showVal='1' on a point data label."""
    d_lbl: Any = pt_dl._get_or_add_dLbl()
    d_lbl.remove_all("c:numFmt", "c:showVal")
    _insert_d_lbl_child(
        d_lbl,
        "c:numFmt",
        f'<c:numFmt {nsdecls("c")} formatCode={quoteattr(number_format)} sourceLinked="0"/>',
    )
    if white_color is not None:
        _apply_d_lbl_el_white_bg(d_lbl, white_color)
    _insert_d_lbl_child(d_lbl, "c:showVal", f'<c:showVal {nsdecls("c")} val="1"/>')

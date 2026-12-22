"""Low-level OpenXML and python-pptx adapter (anti-corruption layer)."""

from __future__ import annotations

import copy
import uuid
from collections.abc import Sequence
from typing import TYPE_CHECKING, Any, Final

from pptx.chart.axis import ValueAxis
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.lang import MSO_LANGUAGE_ID
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Centipoints, Length, Pt

if TYPE_CHECKING:
    from pptx.chart.chart import Chart
    from pptx.chart.datalabel import DataLabel, DataLabels
    from pptx.chart.series import _BaseSeries
    from pptx.dml.fill import FillFormat
    from pptx.dml.line import LineFormat
    from pptx.presentation import Presentation as PresentationType
    from pptx.slide import Slide
    from pptx.table import Table, _Cell
    from pptx.text.text import Font, TextFrame, _Paragraph

__all__ = [
    "OoxmlColor",
    "add_text_paragraph",
    "apply_native_bullet_xml",
    "apply_table_cell_borders",
    "build_chart_data",
    "configure_font",
    "disable_point_invert_if_negative",
    "insert_slidenum_field_xml",
    "pt_length",
    "reset_notes_text_frame",
    "rgb_color",
    "set_d_lbls_fill_xml",
    "set_fill",
    "set_first_slide_number_xml",
    "set_line_style",
    "split_combo_bar_line_chart",
    "strip_table_style_id",
    "style_point_d_lbl_xml",
]

type OoxmlColor = RGBColor

_OOXML_BULLET_SIZE_PCT: Final[str] = "100000"
_SLIDE_NUM_NAMESPACE: Final[uuid.UUID] = uuid.UUID("b6f15528-f159-4107-2d45-c7b5e268a3e5")
_P_PR_BULLET_TAGS: Final[tuple[str, ...]] = (
    "a:buClrTx",
    "a:buClr",
    "a:buSzTx",
    "a:buSzPct",
    "a:buSzPts",
    "a:buFontTx",
    "a:buFont",
    "a:buNone",
    "a:buAutoNum",
    "a:buChar",
    "a:buBlip",
)
_P_PR_POST_BULLET_TAGS: Final[tuple[str, ...]] = ("a:tabLst", "a:defRPr", "a:extLst")
_R_PR_POST_FONT_TAGS: Final[tuple[str, ...]] = (
    "a:sym",
    "a:hlinkClick",
    "a:hlinkMouseOver",
    "a:rtl",
    "a:extLst",
)
_TC_PR_BORDER_TAGS: Final[tuple[str, ...]] = ("a:lnL", "a:lnR", "a:lnT", "a:lnB")
_TC_PR_POST_BORDER_TAGS: Final[tuple[str, ...]] = (
    "a:lnTlToBr",
    "a:lnBlToTr",
    "a:cell3D",
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
    "a:headers",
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
_SECONDARY_CAT_AX_ID: Final[int] = 2068027337
_SECONDARY_VAL_AX_ID: Final[int] = 2113994441
_D_LBL_POST_NUM_FMT_TAGS: Final[tuple[str, ...]] = (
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


def _el(tag: str, *children: Any, text: str | None = None, **attrs: str) -> Any:
    """Create an OpenXML element with optional child elements, text, and attributes."""
    node: Any = OxmlElement(tag)
    for k, v in attrs.items():
        node.set(k, v)
    if text is not None:
        node.text = text
    for child in children:
        node.append(child)
    return node


def rgb_color(r: int, g: int, b: int) -> OoxmlColor:
    """Create an immutable OpenXML RGB color token."""
    return RGBColor(r, g, b)  # type: ignore[no-untyped-call]


def pt_length(pt: float) -> Length:
    """Convert points to EMU Length."""
    return Pt(pt)


def set_line_style(line: LineFormat, color: OoxmlColor, width_pt: float) -> None:
    """Apply solid color and point width to a shape or chart line."""
    line.color.rgb = color
    line.width = Pt(width_pt)


def set_fill(fill: FillFormat, color: OoxmlColor | None = None) -> None:
    """Apply solid RGB fill when color is given, or clear fill to background/noFill."""
    if color is None:
        fill.background()  # type: ignore[no-untyped-call]
        return
    fill.solid()  # type: ignore[no-untyped-call]
    fill.fore_color.rgb = color


def add_text_paragraph(tf: TextFrame) -> _Paragraph:
    """Append a new paragraph to a TextFrame via python-pptx."""
    return tf.add_paragraph()  # type: ignore[no-any-return, no-untyped-call]


def configure_font(
    font: Font,
    font_pt: float,
    color: OoxmlColor,
    *,
    typefaces: tuple[str, str],
    bold: bool = False,
) -> None:
    """Apply East Asian/Latin font script separation, size, color, and bold weight."""
    ea_typeface, latin_typeface = typefaces
    font.name = latin_typeface
    font.language_id = MSO_LANGUAGE_ID.JAPANESE
    r_pr = font._element
    r_pr.remove_all("a:ea", "a:cs")
    for tag, typeface in (("a:ea", ea_typeface), ("a:cs", latin_typeface)):
        r_pr.insert_element_before(_el(tag, typeface=typeface), *_R_PR_POST_FONT_TAGS)
    font.size = Centipoints(round(font_pt * 100))
    font.color.rgb = color
    font.bold = bold


def apply_native_bullet_xml(
    paragraph: _Paragraph,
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
    for child in (
        _el("a:buClr", _el("a:srgbClr", val=str(color))),
        _el("a:buSzPct", val=_OOXML_BULLET_SIZE_PCT),
        _el("a:buFont", typeface=bullet_typeface),
        _el("a:buChar", char="•"),
    ):
        p_pr.insert_element_before(child, *_P_PR_POST_BULLET_TAGS)


def set_first_slide_number_xml(prs: PresentationType, first_num: int) -> None:
    """Set firstSlideNum on the presentation XML root."""
    prs._element.set("firstSlideNum", str(first_num))


def reset_notes_text_frame(slide: Slide) -> TextFrame:
    """Return a cleared notesSlide TextFrame, failing fast when unavailable."""
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        raise ValueError("Slide notes text frame is unavailable.")
    tf.clear()  # type: ignore[no-untyped-call]
    p0: Any = tf.paragraphs[0]
    p0._p._remove_pPr()
    return tf


def insert_slidenum_field_xml(paragraph: _Paragraph, slide_id: int) -> None:
    """Insert a deterministic UUIDv5 native slidenum field into paragraph XML."""
    fld_rpr = copy.deepcopy(paragraph.font._element)
    fld_rpr.tag = qn("a:rPr")
    fld_id = f"{{{str(uuid.uuid5(_SLIDE_NUM_NAMESPACE, f'slidenum:{slide_id}')).upper()}}}"
    fld = _el("a:fld", fld_rpr, _el("a:t", text="‹#›"), id=fld_id, type="slidenum")
    paragraph._p.insert_element_before(fld, "a:endParaRPr")


def strip_table_style_id(table: Table) -> None:
    """Remove default PowerPoint theme tableStyleId so explicit borders/fills control appearance."""
    table._tbl.get_or_add_tblPr().remove_all("a:tableStyleId")


def _border_el(tag: str, spec: tuple[float, OoxmlColor] | None) -> Any:
    if spec is None:
        return _el(f"a:{tag}", _el("a:noFill"))
    width_pt, rgb = spec
    return _el(
        f"a:{tag}",
        _el("a:solidFill", _el("a:srgbClr", val=str(rgb))),
        _el("a:prstDash", val="solid"),
        w=str(int(Pt(width_pt))),
        cap="flat",
        cmpd="sng",
        algn="ctr",
    )


def apply_table_cell_borders(
    cell: _Cell,
    *,
    left: tuple[float, OoxmlColor] | None,
    right: tuple[float, OoxmlColor] | None,
    top: tuple[float, OoxmlColor] | None,
    bottom: tuple[float, OoxmlColor] | None,
) -> None:
    """Apply ECMA-376 ordered borders (lnL, lnR, lnT, lnB) to a native table cell's tcPr element."""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_pr.remove_all(*_TC_PR_BORDER_TAGS)
    for tag, spec in (("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom)):
        tc_pr.insert_element_before(_border_el(tag, spec), *_TC_PR_POST_BORDER_TAGS)


def build_chart_data(
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float], str]],
) -> CategoryChartData:
    """Construct CategoryChartData with per-series Excel number formats in a single embedded workbook."""
    chart_data = CategoryChartData()  # type: ignore[no-untyped-call]
    chart_data.categories = categories
    for name, values, number_format in series:
        chart_data.add_series(name, values, number_format=number_format)  # type: ignore[no-untyped-call]
    return chart_data


def split_combo_bar_line_chart(chart: Chart, bar_series_count: int) -> tuple[ValueAxis, ValueAxis]:
    """Split trailing series into a secondary-axis <c:lineChart> with a 4-axis ECMA-376 pair."""
    plot_area: Any = chart._chartSpace.plotArea
    for tag in ("c:axId", "c:crossAx"):
        for node in plot_area.iter(qn(tag)):
            node.set("val", node.attrib["val"].removeprefix("-"))
    bar_chart: Any = plot_area.xCharts[0]
    cat_ax_1: Any = plot_area.catAx_lst[0]
    val_ax_1: Any = plot_area.valAx_lst[0]
    val_ax_1.remove_all("c:crossBetween")
    val_ax_1.insert_element_before(
        _el("c:crossBetween", val="between"), *_VAL_AX_POST_CROSS_BETWEEN_TAGS
    )

    line_chart: Any = _el(
        "c:lineChart",
        _el("c:grouping", val="standard"),
        _el("c:varyColors", val="0"),
        *bar_chart.sers[bar_series_count:],
        _el("c:marker", val="1"),
        _el("c:smooth", val="0"),
        _el("c:axId", val=str(_SECONDARY_CAT_AX_ID)),
        _el("c:axId", val=str(_SECONDARY_VAL_AX_ID)),
    )
    bar_chart.addnext(line_chart)

    cat_ax_2: Any = copy.deepcopy(cat_ax_1)
    for tag, val in (
        ("c:axId", str(_SECONDARY_CAT_AX_ID)),
        ("c:delete", "1"),
        ("c:axPos", "t"),
        ("c:majorTickMark", "none"),
        ("c:tickLblPos", "none"),
        ("c:crossAx", str(_SECONDARY_VAL_AX_ID)),
        ("c:crosses", "max"),
    ):
        cat_ax_2.find(qn(tag)).set("val", val)

    val_ax_2: Any = _el(
        "c:valAx",
        _el("c:axId", val=str(_SECONDARY_VAL_AX_ID)),
        _el("c:scaling", _el("c:orientation", val="minMax")),
        _el("c:delete", val="0"),
        _el("c:axPos", val="r"),
        _el("c:tickLblPos", val="nextTo"),
        _el("c:crossAx", val=str(_SECONDARY_CAT_AX_ID)),
        _el("c:crosses", val="max"),
        _el("c:crossBetween", val="between"),
    )
    val_ax_1.addnext(cat_ax_2)
    cat_ax_2.addnext(val_ax_2)
    return ValueAxis(val_ax_1), ValueAxis(val_ax_2)  # type: ignore[no-untyped-call]


def disable_point_invert_if_negative(series: _BaseSeries, point_idx: int) -> None:
    """Insert <c:invertIfNegative val='0'/> on a highlighted data point in schema order."""
    d_pt: Any = series._element.get_or_add_dPt_for_point(point_idx)
    d_pt.remove_all("c:invertIfNegative")
    d_pt.insert_element_before(_el("c:invertIfNegative", val="0"), *_D_PT_POST_INVERT_TAGS)


def _set_label_sp_pr(el: Any, fill_color: OoxmlColor) -> None:
    el.remove_all("c:spPr")
    el.insert_element_before(
        _el(
            "c:spPr",
            _el("a:solidFill", _el("a:srgbClr", val=str(fill_color))),
            _el("a:ln", _el("a:noFill")),
        ),
        *_D_LBL_POST_NUM_FMT_TAGS[1:],
    )


def style_point_d_lbl_xml(
    d_lbl: DataLabel,
    number_format: str,
    *,
    fill_color: OoxmlColor | None = None,
) -> None:
    """Apply schema-ordered c:numFmt and optional solid borderless c:spPr on c:dLbl."""
    el: Any = d_lbl._get_or_add_dLbl()  # type: ignore[no-untyped-call]
    el.remove_all("c:numFmt")
    el.insert_element_before(
        _el("c:numFmt", formatCode=number_format, sourceLinked="0"),
        *_D_LBL_POST_NUM_FMT_TAGS,
    )
    if fill_color is not None:
        _set_label_sp_pr(el, fill_color)


def set_d_lbls_fill_xml(d_lbls: DataLabels, fill_color: OoxmlColor) -> None:
    """Apply solid borderless c:spPr on series-level c:dLbls in ECMA-376 schema order."""
    _set_label_sp_pr(d_lbls._element, fill_color)

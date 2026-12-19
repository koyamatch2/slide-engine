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
from pptx.chart.datalabel import DataLabel, DataLabels
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_AXIS_CROSSES
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.shapes.autoshape import AutoShapeType
from pptx.util import Centipoints, Length, Pt

if TYPE_CHECKING:
    from pptx.chart.axis import CategoryAxis
    from pptx.chart.chart import Chart
    from pptx.chart.plot import BarPlot, _BasePlot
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
    "set_bar_plot_overlap",
    "set_first_slide_number_xml",
    "set_line_style",
    "set_solid_fill",
    "shape_supports_adjustment",
    "split_combo_bar_line_chart",
    "strip_table_style_id",
    "validate_xml_text",
]

type OoxmlColor = RGBColor

_INVALID_XML_CHAR_RE: Final[re.Pattern[str]] = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]"
)

_OOXML_BULLET_SIZE_PCT: Final[str] = "100000"
_OOXML_LANG: Final[str] = "ja-JP"
_MIN_BAR_OVERLAP: Final[int] = -100
_MAX_BAR_OVERLAP: Final[int] = 100
_MIN_COMBO_SERIES: Final[int] = 2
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
_TC_PR_FILL_TAGS: Final[tuple[str, ...]] = (
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
)
_TC_PR_POST_BORDER_TAGS: Final[tuple[str, ...]] = (
    "a:lnTlToBr",
    "a:lnBlToTr",
    "a:cell3D",
    *_TC_PR_FILL_TAGS,
    "a:headers",
    "a:extLst",
)
_TC_PR_POST_FILL_TAGS: Final[tuple[str, ...]] = ("a:headers", "a:extLst")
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


def _require_int_range(
    value: int,
    name: str,
    *,
    min_value: int,
    max_value: int | None = None,
) -> int:
    """Validate that value is an int (excluding bool) within [min_value, max_value]."""
    if max_value is not None and max_value < min_value:
        raise ValueError(
            f"Invalid range for {name}: min_value={min_value} > max_value={max_value}."
        )
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValueError(f"{name} must be an integer, got {value!r}.")
    if value < min_value or (max_value is not None and value > max_value):
        bound = f"{min_value}..{max_value}" if max_value is not None else f">= {min_value}"
        raise ValueError(f"{name} must be {bound}, got {value!r}.")
    return value


def _require_child(parent: Any, tag: str) -> Any:
    """Return a required XML child element or fail fast with ValueError."""
    child = parent.find(qn(tag))
    if child is None:
        raise ValueError(f"Expected required OpenXML child element <{tag}>.")
    return child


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


def set_solid_fill(fill: FillFormat, color: OoxmlColor) -> None:
    """Apply solid RGB fill to a shape or chart fill object."""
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
    ea_typeface: str,
    latin_typeface: str,
    bold: bool = False,
) -> None:
    """Apply East Asian/Latin font script separation, size, color, and bold weight."""
    font.name = latin_typeface
    r_pr = font._element
    r_pr.set("lang", _OOXML_LANG)
    r_pr.remove_all("a:ea", "a:cs")
    for tag, typeface in (("ea", ea_typeface), ("cs", latin_typeface)):
        r_pr.insert_element_before(
            parse_xml(f"<a:{tag} {nsdecls('a')} typeface={quoteattr(typeface)}/>"),
            *_R_PR_POST_FONT_TAGS,
        )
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
    for xml in (
        f'<a:buClr {nsdecls("a")}><a:srgbClr val="{color}"/></a:buClr>',
        f'<a:buSzPct {nsdecls("a")} val="{_OOXML_BULLET_SIZE_PCT}"/>',
        f"<a:buFont {nsdecls('a')} typeface={quoteattr(bullet_typeface)}/>",
        f'<a:buChar {nsdecls("a")} char="•"/>',
    ):
        p_pr.insert_element_before(parse_xml(xml), *_P_PR_POST_BULLET_TAGS)


def set_first_slide_number_xml(prs: PresentationType, first_num: int) -> None:
    """Set firstSlideNum on the presentation XML root."""
    validated = _require_int_range(first_num, "first_num", min_value=0)
    prs._element.set("firstSlideNum", str(validated))


def purge_slide_shapes(slide: Slide) -> None:
    """Remove all default placeholder shapes from a newly added slide."""
    for shape in list(slide.shapes):
        if (parent := shape.element.getparent()) is not None:
            parent.remove(shape.element)


def validate_xml_text(text: str) -> None:
    """Fail fast when text contains characters forbidden in XML 1.0."""
    if _INVALID_XML_CHAR_RE.search(text):
        raise ValueError("Text contains characters forbidden in XML 1.0.")


def reset_notes_text_frame(slide: Slide) -> TextFrame:
    """Return a cleared notesSlide TextFrame, failing fast when unavailable."""
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        raise ValueError("Slide notes text frame is unavailable.")
    tf.clear()  # type: ignore[no-untyped-call]
    p0 = tf.paragraphs[0]
    if (p_pr := p0._p.pPr) is not None:
        p0._p.remove(p_pr)
    return tf


def shape_supports_adjustment(shape_type: MSO_SHAPE) -> bool:
    """Return True when the OpenXML auto-shape geometry exposes adjustment handles."""
    return bool(AutoShapeType.default_adjustment_values(shape_type))


def insert_slidenum_field_xml(paragraph: _Paragraph, slide_id: int) -> None:
    """Insert a deterministic UUIDv5 native slidenum field into paragraph XML."""
    fld_rpr = copy.deepcopy(paragraph.font._element)
    fld_rpr.tag = qn("a:rPr")
    fld_id = f"{{{str(uuid.uuid5(_SLIDE_NUM_NAMESPACE, f'slidenum:{slide_id}')).upper()}}}"
    fld = parse_xml(f'<a:fld {nsdecls("a")} id="{fld_id}" type="slidenum"><a:t>‹#›</a:t></a:fld>')
    fld.insert(0, fld_rpr)
    paragraph._p.insert_element_before(fld, "a:endParaRPr")


def strip_table_style_id(table: Table) -> None:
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
    cell: _Cell,
    *,
    left: tuple[float, OoxmlColor] | None,
    right: tuple[float, OoxmlColor] | None,
    top: tuple[float, OoxmlColor] | None,
    bottom: tuple[float, OoxmlColor] | None,
    fill_color: OoxmlColor | None,
) -> None:
    """Apply ECMA-376 ordered borders (lnL, lnR, lnT, lnB) and fill to a native table cell's tcPr element."""
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_pr.remove_all(*_TC_PR_BORDER_TAGS, *_TC_PR_FILL_TAGS)
    for tag, spec in (("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom)):
        tc_pr.insert_element_before(parse_xml(_border_xml(tag, spec)), *_TC_PR_POST_BORDER_TAGS)
    fill_xml = (
        f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{fill_color}"/></a:solidFill>'
        if fill_color is not None
        else f"<a:noFill {nsdecls('a')}/>"
    )
    tc_pr.insert_element_before(parse_xml(fill_xml), *_TC_PR_POST_FILL_TAGS)


def build_chart_data(
    categories: Sequence[str],
    series: Sequence[tuple[str, Sequence[float], str]],
) -> ChartData:
    """Construct ChartData with per-series Excel number formats in a single embedded workbook."""
    chart_data = ChartData()  # type: ignore[no-untyped-call]
    chart_data.categories = list(categories)
    for name, values, number_format in series:
        chart_data.add_series(name, list(values), number_format=number_format)  # type: ignore[no-untyped-call]
    return chart_data


def _rebind_primary_axes(bar_chart: Any, cat_ax_1: Any, val_ax_1: Any) -> None:
    """Normalize primary bar-chart and axis ID pairs without relying on <c:axId> order."""
    old_cat_id = _require_child(cat_ax_1, "c:axId").get("val")
    old_val_id = _require_child(val_ax_1, "c:axId").get("val")
    id_map = {old_cat_id: str(_PRIMARY_CAT_AX_ID), old_val_id: str(_PRIMARY_VAL_AX_ID)}
    bar_ax_ids = bar_chart.findall(qn("c:axId"))
    if len(bar_ax_ids) != len(id_map):
        raise ValueError(f"Expected 2 <c:axId> elements on <c:barChart>, got {len(bar_ax_ids)}.")
    for ax_el in bar_ax_ids:
        mapped = id_map.get(ax_el.get("val"))
        if mapped is None:
            raise ValueError(f"Unexpected bar chart <c:axId> value: {ax_el.get('val')!r}.")
        ax_el.set("val", mapped)
    for ax, tag, ax_id in (
        (cat_ax_1, "c:axId", _PRIMARY_CAT_AX_ID),
        (cat_ax_1, "c:crossAx", _PRIMARY_VAL_AX_ID),
        (val_ax_1, "c:axId", _PRIMARY_VAL_AX_ID),
        (val_ax_1, "c:crossAx", _PRIMARY_CAT_AX_ID),
    ):
        _require_child(ax, tag).set("val", str(ax_id))
    val_ax_1.remove_all("c:crossBetween")
    val_ax_1.insert_element_before(
        parse_xml(f'<c:crossBetween {nsdecls("c")} val="between"/>'),
        *_VAL_AX_POST_CROSS_BETWEEN_TAGS,
    )


def split_combo_bar_line_chart(chart: Chart, bar_series_count: int) -> tuple[ValueAxis, ValueAxis]:
    """Split trailing series into a secondary-axis <c:lineChart> with a 4-axis ECMA-376 pair."""
    plot_area: Any = chart._chartSpace.plotArea
    if len(plot_area.xCharts) != 1 or plot_area.xCharts[0].tag != qn("c:barChart"):
        raise ValueError("Combo split requires a single primary <c:barChart> in plotArea.")
    if len(plot_area.catAx_lst) != 1 or len(plot_area.valAx_lst) != 1:
        raise ValueError(
            "Combo split requires a single primary <c:catAx> and <c:valAx> in plotArea."
        )
    bar_chart: Any = plot_area.xCharts[0]
    total_series = len(bar_chart.sers)
    if total_series < _MIN_COMBO_SERIES:
        raise ValueError(
            f"Combo split requires at least {_MIN_COMBO_SERIES} series, got {total_series}."
        )
    _require_int_range(
        bar_series_count, "bar_series_count", min_value=1, max_value=total_series - 1
    )
    cat_ax_1: Any = plot_area.catAx_lst[0]
    val_ax_1: Any = plot_area.valAx_lst[0]
    _rebind_primary_axes(bar_chart, cat_ax_1, val_ax_1)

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
    marker_el: Any = _require_child(line_chart, "c:marker")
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


def pin_category_axis_crosses_max(cat_axis: CategoryAxis) -> None:
    """Set <c:catAx>/<c:crosses val='max'/> so reversed horizontal-bar value axis stays at bottom."""
    cat_ax_el: Any = cat_axis._element
    cat_ax_el._remove_crossesAt()
    cat_ax_el.get_or_add_crosses().val = XL_AXIS_CROSSES.MAXIMUM


def set_bar_plot_overlap(plot: BarPlot | _BasePlot, overlap: int) -> None:
    """Explicitly write <c:overlap> on bar plot XML (preventing PowerPoint -27 fallback)."""
    validated = _require_int_range(
        overlap, "overlap", min_value=_MIN_BAR_OVERLAP, max_value=_MAX_BAR_OVERLAP
    )
    plot_el: Any = plot._element
    plot_el.get_or_add_overlap().val = validated


def disable_point_invert_if_negative(series: _BaseSeries, point_idx: int) -> None:
    """Insert <c:invertIfNegative val='0'/> on a highlighted data point in schema order."""
    validated_idx = _require_int_range(point_idx, "point_idx", min_value=0)
    d_pt: Any = series._element.get_or_add_dPt_for_point(validated_idx)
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
    d_lbl_obj: DataLabel | DataLabels,
    *,
    number_format: str | None = None,
    fill_color: OoxmlColor | None = None,
    show_val: bool | None = None,
) -> None:
    """Apply schema-ordered c:numFmt, solid borderless c:spPr, and c:showVal on c:dLbl/c:dLbls."""
    if isinstance(d_lbl_obj, DataLabel):
        el: Any = d_lbl_obj._get_or_add_dLbl()  # type: ignore[no-untyped-call]
    elif isinstance(d_lbl_obj, DataLabels):
        el = d_lbl_obj._element
    else:
        raise ValueError(f"Expected DataLabel or DataLabels, got {type(d_lbl_obj).__name__}.")
    updates: list[tuple[str, str]] = []
    if number_format is not None:
        updates.append(
            (
                "c:numFmt",
                f'<c:numFmt {nsdecls("c")} formatCode={quoteattr(number_format)} sourceLinked="0"/>',
            )
        )
    if fill_color is not None:
        updates.append(
            (
                "c:spPr",
                f"<c:spPr {nsdecls('c', 'a')}>"
                f'<a:solidFill><a:srgbClr val="{fill_color}"/></a:solidFill>'
                "<a:ln><a:noFill/></a:ln>"
                "</c:spPr>",
            )
        )
    if show_val is not None:
        val_flag = "1" if show_val else "0"
        updates.append(("c:showVal", f'<c:showVal {nsdecls("c")} val="{val_flag}"/>'))
    if updates:
        el.remove_all("c:delete")
    for tag, xml in updates:
        el.remove_all(tag)
        _insert_d_lbl_child(el, tag, xml)

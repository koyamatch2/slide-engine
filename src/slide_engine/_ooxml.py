"""Low-level OpenXML and python-pptx quarantine adapter (untyped calls, SLF001, TID251)."""

from __future__ import annotations

import math
import uuid
from typing import TYPE_CHECKING, Final, NamedTuple, cast

from pptx.chart.axis import ValueAxis
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.lang import MSO_LANGUAGE_ID
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.text.text import Font
from pptx.util import Centipoints, Pt

if TYPE_CHECKING:
    from collections.abc import Sequence

    from pptx.chart.chart import Chart
    from pptx.chart.datalabel import DataLabel, DataLabels
    from pptx.chart.series import _BaseSeries
    from pptx.dml.fill import FillFormat
    from pptx.dml.line import LineFormat
    from pptx.oxml.chart.axis import CT_ValAx
    from pptx.oxml.chart.chart import CT_ChartSpace, CT_PlotArea
    from pptx.oxml.chart.plot import CT_BarChart
    from pptx.oxml.text import CT_TextField
    from pptx.oxml.xmlchemy import BaseOxmlElement
    from pptx.presentation import Presentation as PresentationType
    from pptx.table import Table, _Cell
    from pptx.text.text import TextFrame, _Paragraph
    from pptx.util import Length

__all__ = [
    "OoxmlBorder",
    "OoxmlChartSeries",
    "OoxmlColor",
    "add_text_paragraph",
    "apply_native_bullet",
    "apply_table_cell_borders",
    "build_chart_data",
    "clear_fill",
    "configure_font",
    "disable_point_invert_if_negative",
    "insert_slidenum_field",
    "pt_length",
    "rgb_color",
    "set_d_lbls_fill",
    "set_fill",
    "set_first_slide_number",
    "set_line_style",
    "split_combo_bar_line_chart",
    "strip_table_style_id",
    "style_point_d_lbl",
]

type OoxmlColor = RGBColor


class OoxmlBorder(NamedTuple):
    """Immutable border stroke token for native OpenXML table cell borders."""

    color: OoxmlColor
    width_pt: float


class OoxmlChartSeries(NamedTuple):
    """Immutable chart series definition with Excel number format for embedded workbook."""

    name: str
    values: Sequence[float]
    number_format: str


_MIN_COMBO_SERIES: Final[int] = 2
_MIN_FONT_CENTIPOINTS: Final[int] = 100
_MAX_FONT_CENTIPOINTS: Final[int] = 400_000
_MAX_FONT_PT: Final[float] = 4000.0
_MAX_LINE_WIDTH_PT: Final[float] = 1584.0
_MAX_XSD_INT: Final[int] = 2_147_483_647
_MAX_UNSIGNED_INT: Final[int] = 4_294_967_295
_MAX_TEXT_MARGIN_PT: Final[float] = 4032.0
_MAX_COORD_PT: Final[float] = float(_MAX_XSD_INT)


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


def _int(val: int, lo: int = 0, hi: int | None = None) -> int:
    ok = not isinstance(val, bool) and isinstance(val, int) and val >= lo
    _require(
        ok and (hi is None or val <= hi),
        f"Expected int >= {lo}{'' if hi is None else f' and <= {hi}'}, got {val!r}.",
    )
    return val


def _check_pt(pt: float, *, positive: bool = False, max_pt: float = _MAX_COORD_PT) -> float:
    ok = not isinstance(pt, bool) and isinstance(pt, (int, float)) and math.isfinite(pt)
    _require(
        ok and (pt > 0.0 if positive else pt >= 0.0) and pt <= max_pt,
        f"Expected finite pt in {'(0' if positive else '[0'}, {max_pt}], got {pt!r}.",
    )
    return float(pt)


def _tags(spec: str) -> tuple[str, ...]:
    return tuple(spec.split())


_OOXML_BULLET_SIZE_PCT: Final[str] = "100000"
_SLIDE_NUM_NAMESPACE: Final[uuid.UUID] = uuid.UUID("b6f15528-f159-4107-2d45-c7b5e268a3e5")
_SECONDARY_CAT_AX_ID: Final[str] = "2068027337"
_SECONDARY_VAL_AX_ID: Final[str] = "2113994441"
_SECONDARY_AX_IDS: Final[frozenset[str]] = frozenset({_SECONDARY_CAT_AX_ID, _SECONDARY_VAL_AX_ID})
_BAR_ONLY_SER_TAGS: Final = _tags("c:invertIfNegative c:pictureOptions c:shape")

_P_PR_BULLET_TAGS: Final = _tags(
    "a:buClrTx a:buClr a:buSzTx a:buSzPct a:buSzPts a:buFontTx a:buFont a:buNone a:buAutoNum a:buChar a:buBlip"
)
_P_PR_POST_BULLET_TAGS: Final = _tags("a:tabLst a:defRPr a:extLst")
_R_PR_POST_FONT_TAGS: Final = _tags("a:sym a:hlinkClick a:hlinkMouseOver a:rtl a:extLst")
_TC_PR_BORDER_TAGS: Final = _tags("a:lnL a:lnR a:lnT a:lnB")
_TC_PR_POST_BORDER_TAGS: Final = _tags(
    "a:lnTlToBr a:lnBlToTr a:cell3D a:noFill a:solidFill a:gradFill a:blipFill a:pattFill a:grpFill a:headers a:extLst"
)
_D_PT_POST_INVERT_TAGS: Final = _tags(
    "c:marker c:bubble3D c:explosion c:spPr c:pictureOptions c:extLst"
)
_VAL_AX_POST_CROSS_BETWEEN_TAGS: Final = _tags("c:majorUnit c:minorUnit c:dispUnits c:extLst")
_D_LBL_TAIL: Final = _tags(
    "c:txPr c:dLblPos c:showLegendKey c:showVal c:showCatName c:showSerName c:showPercent c:showBubbleSize c:separator"
)
_D_LBL_POST_SP_PR_TAGS: Final = (*_D_LBL_TAIL, "c:extLst")
_D_LBLS_POST_SP_PR_TAGS: Final = (*_D_LBL_TAIL, "c:showLeaderLines", "c:leaderLines", "c:extLst")


def _el(tag: str, *children: BaseOxmlElement, **attrs: str) -> BaseOxmlElement:
    """Create an OpenXML element with optional child elements and attributes."""
    node = OxmlElement(tag)
    node.attrib.update(attrs)
    node.extend(children)
    return node


def _replace_children(
    parent: BaseOxmlElement,
    remove_tags: Sequence[str],
    children: Sequence[BaseOxmlElement],
    successors: Sequence[str],
) -> None:
    """Idempotently replace child elements in ECMA-376 schema order."""
    parent.remove_all(*remove_tags)
    for child in children:
        parent.insert_element_before(child, *successors)


def rgb_color(r: int, g: int, b: int) -> OoxmlColor:
    """Create an immutable OpenXML RGB color token."""
    return RGBColor(_int(r, 0, 255), _int(g, 0, 255), _int(b, 0, 255))


def pt_length(pt: float) -> Length:
    """Convert points to EMU Length."""
    return Pt(_check_pt(pt))


def set_line_style(line: LineFormat, color: OoxmlColor, width_pt: float) -> None:
    """Apply solid color and point width to a shape or chart line."""
    width = Pt(_check_pt(width_pt, positive=True, max_pt=_MAX_LINE_WIDTH_PT))
    line.color.rgb = color
    line.width = width


def set_fill(fill: FillFormat, color: OoxmlColor) -> None:
    """Apply solid RGB fill color."""
    fill.solid()
    fill.fore_color.rgb = color


def clear_fill(fill: FillFormat) -> None:
    """Clear fill to background/noFill."""
    fill.background()


def add_text_paragraph(tf: TextFrame) -> _Paragraph:
    """Append a new paragraph to a TextFrame via python-pptx."""
    return cast("_Paragraph", tf.add_paragraph())


def configure_font(
    font: Font,
    font_pt: float,
    color: OoxmlColor,
    *,
    typefaces: tuple[str, str],
    bold: bool = False,
) -> None:
    """Apply East Asian/Latin font script separation, size, color, and bold weight."""
    # Validate and compute exact centipoints upfront before mutating XML attributes/children.
    centipoints = round(_check_pt(font_pt, positive=True, max_pt=_MAX_FONT_PT) * 100)
    size = Centipoints(_int(centipoints, _MIN_FONT_CENTIPOINTS, _MAX_FONT_CENTIPOINTS))
    ea_typeface, latin_typeface = typefaces
    font.name = latin_typeface
    font.language_id = MSO_LANGUAGE_ID.JAPANESE
    _replace_children(
        font._element,
        ("a:ea", "a:cs"),
        (_el("a:ea", typeface=ea_typeface), _el("a:cs", typeface=latin_typeface)),
        _R_PR_POST_FONT_TAGS,
    )
    font.size = size
    font.color.rgb = color
    font.bold = bold


def apply_native_bullet(
    paragraph: _Paragraph, indent_pt: float, color: OoxmlColor, bullet_typeface: str
) -> None:
    """Apply hanging indent and OpenXML bullet properties before post-bullet paragraph elements."""
    indent_emu = Pt(_check_pt(indent_pt, max_pt=_MAX_TEXT_MARGIN_PT))
    p_pr = paragraph._p.get_or_add_pPr()
    p_pr.set("marL", str(indent_emu))
    p_pr.set("indent", str(-indent_emu))
    _replace_children(
        p_pr,
        _P_PR_BULLET_TAGS,
        (
            _el("a:buClr", _el("a:srgbClr", val=str(color))),
            _el("a:buSzPct", val=_OOXML_BULLET_SIZE_PCT),
            _el("a:buFont", typeface=bullet_typeface),
            _el("a:buChar", char="•"),
        ),
        _P_PR_POST_BULLET_TAGS,
    )


def set_first_slide_number(prs: PresentationType, first_num: int) -> None:
    """Set firstSlideNum on the presentation XML root."""
    prs.element.set("firstSlideNum", str(_int(first_num, 0, _MAX_XSD_INT)))


def insert_slidenum_field(paragraph: _Paragraph, slide_id: int) -> Font:
    """Insert a deterministic UUIDv5 native slidenum field and return its Font proxy."""
    clean_slide_id = _int(slide_id)
    root = paragraph._p.getroottree().getroot()
    ordinal = len(root.findall(f".//{qn('a:fld')}"))
    fld_id = (
        f"{{{uuid.uuid5(_SLIDE_NUM_NAMESPACE, f'slidenum:{clean_slide_id}:{ordinal}')}}}".upper()
    )
    fld = cast("CT_TextField", _el("a:fld", id=fld_id, type="slidenum"))
    fld_rpr = fld.get_or_add_rPr()
    fld.get_or_add_t().text = "‹#›"
    paragraph._p.insert_element_before(fld, "a:endParaRPr")
    return Font(fld_rpr)


def strip_table_style_id(table: Table) -> None:
    """Remove default PowerPoint theme tableStyleId so explicit borders/fills control appearance."""
    table._tbl.get_or_add_tblPr().remove_all("a:tableStyleId")


def _border_el(tag: str, border: OoxmlBorder | None) -> BaseOxmlElement:
    if border is None:
        return _el(f"a:{tag}", _el("a:noFill"))
    return _el(
        f"a:{tag}",
        _el("a:solidFill", _el("a:srgbClr", val=str(border.color))),
        _el("a:prstDash", val="solid"),
        w=str(Pt(_check_pt(border.width_pt, positive=True, max_pt=_MAX_LINE_WIDTH_PT))),
        cap="flat",
        cmpd="sng",
        algn="ctr",
    )


def apply_table_cell_borders(
    cell: _Cell,
    *,
    left: OoxmlBorder | None,
    right: OoxmlBorder | None,
    top: OoxmlBorder | None,
    bottom: OoxmlBorder | None,
) -> None:
    """Apply ECMA-376 ordered borders (lnL, lnR, lnT, lnB); None overwrites that side with <a:noFill/>."""
    sides = (("lnL", left), ("lnR", right), ("lnT", top), ("lnB", bottom))
    borders = [_border_el(tag, border) for tag, border in sides]
    _replace_children(
        cell._tc.get_or_add_tcPr(),
        _TC_PR_BORDER_TAGS,
        borders,
        _TC_PR_POST_BORDER_TAGS,
    )


def build_chart_data(
    categories: Sequence[str], series: Sequence[OoxmlChartSeries]
) -> CategoryChartData:
    """Construct CategoryChartData with per-series Excel number formats in a single embedded workbook."""
    chart_data = CategoryChartData()
    chart_data.categories = categories
    for item in series:
        chart_data.add_series(item.name, item.values, number_format=item.number_format)
    return chart_data


def split_combo_bar_line_chart(chart: Chart, bar_series_count: int) -> tuple[ValueAxis, ValueAxis]:
    """Split trailing series into a secondary-axis <c:lineChart> with a 4-axis ECMA-376 pair."""
    plot_area = cast("CT_PlotArea", cast("CT_ChartSpace", chart.element).plotArea)
    x_charts = plot_area.xCharts
    _require(
        len(x_charts) == 1 and x_charts[0].tag == qn("c:barChart"),
        "split_combo_bar_line_chart requires a single unsplit <c:barChart>.",
    )
    cat_axes, val_axes = plot_area.catAx_lst, plot_area.valAx_lst
    _require(
        len(cat_axes) == 1 and len(val_axes) == 1,
        "split_combo_bar_line_chart requires exactly one catAx and one valAx.",
    )
    bar_chart = cast("CT_BarChart", x_charts[0])
    sers = bar_chart.sers
    _require(
        len(sers) >= _MIN_COMBO_SERIES,
        "split_combo_bar_line_chart requires at least 2 series.",
    )
    split_idx = _int(bar_series_count, 1, len(sers) - 1)
    ax_updates = [
        (node, node.attrib["val"].removeprefix("-"))
        for tag in ("c:axId", "c:crossAx")
        for node in plot_area.iter(qn(tag))
    ]
    for _, val in ax_updates:
        _require(
            val not in _SECONDARY_AX_IDS,
            f"Primary axis ID {val!r} collides with secondary axis ID.",
        )
    for node, val in ax_updates:
        node.set("val", val)

    val_ax_1 = cast("CT_ValAx", val_axes[0])
    _replace_children(
        val_ax_1,
        ("c:crossBetween",),
        (_el("c:crossBetween", val="between"),),
        _VAL_AX_POST_CROSS_BETWEEN_TAGS,
    )
    line_sers = sers[split_idx:]
    for ser in line_sers:
        ser.remove_all(*_BAR_ONLY_SER_TAGS)
    line_chart = _el(
        "c:lineChart",
        _el("c:grouping", val="standard"),
        _el("c:varyColors", val="0"),
        *line_sers,
        _el("c:marker", val="1"),
        _el("c:smooth", val="0"),
        _el("c:axId", val=_SECONDARY_CAT_AX_ID),
        _el("c:axId", val=_SECONDARY_VAL_AX_ID),
    )
    bar_chart.addnext(line_chart)

    cat_ax_2 = _el(
        "c:catAx",
        _el("c:axId", val=_SECONDARY_CAT_AX_ID),
        _el("c:scaling", _el("c:orientation", val="minMax")),
        _el("c:delete", val="1"),
        _el("c:axPos", val="t"),
        _el("c:majorTickMark", val="none"),
        _el("c:minorTickMark", val="none"),
        _el("c:tickLblPos", val="none"),
        _el("c:crossAx", val=_SECONDARY_VAL_AX_ID),
        _el("c:crosses", val="max"),
        _el("c:auto", val="1"),
        _el("c:lblAlgn", val="ctr"),
        _el("c:lblOffset", val="100"),
        _el("c:noMultiLvlLbl", val="0"),
    )
    val_ax_2 = cast(
        "CT_ValAx",
        _el(
            "c:valAx",
            _el("c:axId", val=_SECONDARY_VAL_AX_ID),
            _el("c:scaling", _el("c:orientation", val="minMax")),
            _el("c:delete", val="0"),
            _el("c:axPos", val="r"),
            _el("c:majorTickMark", val="none"),
            _el("c:minorTickMark", val="none"),
            _el("c:tickLblPos", val="nextTo"),
            _el("c:crossAx", val=_SECONDARY_CAT_AX_ID),
            _el("c:crosses", val="max"),
            _el("c:crossBetween", val="between"),
        ),
    )
    val_ax_1.addnext(cat_ax_2)
    cat_ax_2.addnext(val_ax_2)
    return ValueAxis(val_ax_1), ValueAxis(val_ax_2)


def disable_point_invert_if_negative(series: _BaseSeries, point_idx: int) -> None:
    """Insert <c:invertIfNegative val='0'/> on a highlighted data point in schema order."""
    idx = _int(point_idx, 0, _MAX_UNSIGNED_INT)
    d_pt = cast("BaseOxmlElement", series._element.get_or_add_dPt_for_point(idx))
    _replace_children(
        d_pt, ("c:invertIfNegative",), (_el("c:invertIfNegative", val="0"),), _D_PT_POST_INVERT_TAGS
    )


def _label_sp_pr_el(fill_color: OoxmlColor | None) -> BaseOxmlElement:
    if fill_color is None:
        return _el("c:spPr")
    return _el(
        "c:spPr",
        _el("a:solidFill", _el("a:srgbClr", val=str(fill_color))),
        _el("a:ln", _el("a:noFill")),
    )


def style_point_d_lbl(
    d_lbl: DataLabel, number_format: str, *, fill_color: OoxmlColor | None = None
) -> None:
    """Apply schema-ordered c:numFmt and c:spPr (None writes empty <c:spPr/>) on c:dLbl."""
    el = cast("BaseOxmlElement", d_lbl._get_or_add_dLbl())
    _replace_children(
        el,
        ("c:delete", "c:numFmt", "c:spPr"),
        (_el("c:numFmt", formatCode=number_format, sourceLinked="0"), _label_sp_pr_el(fill_color)),
        _D_LBL_POST_SP_PR_TAGS,
    )


def set_d_lbls_fill(d_lbls: DataLabels, fill_color: OoxmlColor) -> None:
    """Apply solid borderless c:spPr on series-level c:dLbls in ECMA-376 schema order."""
    _replace_children(
        cast("BaseOxmlElement", d_lbls._element),
        ("c:delete", "c:spPr"),
        (_label_sp_pr_el(fill_color),),
        _D_LBLS_POST_SP_PR_TAGS,
    )

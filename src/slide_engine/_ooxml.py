"""Low-level OpenXML and python-pptx quarantine adapter."""

from __future__ import annotations

import math
import uuid
from collections.abc import Sequence
from typing import TYPE_CHECKING, Final, NamedTuple, cast

from pptx.chart.axis import ValueAxis
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.lang import MSO_LANGUAGE_ID
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import BaseOxmlElement, OxmlElement
from pptx.text.text import Font
from pptx.util import Centipoints, Length, Pt

if TYPE_CHECKING:
    from pptx.chart.chart import Chart
    from pptx.chart.datalabel import DataLabel, DataLabels
    from pptx.chart.series import _BaseSeries
    from pptx.dml.fill import FillFormat
    from pptx.dml.line import LineFormat
    from pptx.oxml.chart.axis import CT_ValAx
    from pptx.oxml.chart.chart import CT_ChartSpace, CT_PlotArea
    from pptx.oxml.chart.plot import CT_BarChart
    from pptx.oxml.text import CT_TextField
    from pptx.presentation import Presentation as PresentationType
    from pptx.table import Table, _Cell
    from pptx.text.text import TextFrame, _Paragraph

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

    width_pt: float
    color: OoxmlColor


class OoxmlChartSeries(NamedTuple):
    """Immutable chart series definition with Excel number format for embedded workbook."""

    name: str
    values: Sequence[float]
    number_format: str


def _require(condition: bool, message: str) -> None:
    if not condition:
        raise ValueError(message)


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
_D_LBL_POST_NUM_FMT_TAGS: Final = ("c:spPr", *_D_LBL_TAIL, "c:extLst")
_D_LBLS_POST_SP_PR_TAGS: Final = (*_D_LBL_TAIL, "c:showLeaderLines", "c:leaderLines", "c:extLst")


def _el(
    tag: str, *children: BaseOxmlElement, text: str | None = None, **attrs: str
) -> BaseOxmlElement:
    """Create an OpenXML element with optional child elements, text, and attributes."""
    node = OxmlElement(tag)
    node.attrib.update(attrs)
    if text is not None:
        node.text = text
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
    return RGBColor(r, g, b)


def pt_length(pt: float) -> Length:
    """Convert points to EMU Length."""
    return Pt(pt)


def set_line_style(line: LineFormat, color: OoxmlColor, width_pt: float) -> None:
    """Apply solid color and point width to a shape or chart line."""
    line.color.rgb = color
    line.width = Pt(width_pt)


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
    ea_typeface, latin_typeface = typefaces
    font.name = latin_typeface
    font.language_id = MSO_LANGUAGE_ID.JAPANESE
    _replace_children(
        font._element,
        ("a:ea", "a:cs"),
        (_el("a:ea", typeface=ea_typeface), _el("a:cs", typeface=latin_typeface)),
        _R_PR_POST_FONT_TAGS,
    )
    # Avoid Pt() EMU round-trip truncation so OOXML @sz equals exact centipoints.
    font.size = Centipoints(round(font_pt * 100))
    font.color.rgb = color
    font.bold = bold


def apply_native_bullet(
    paragraph: _Paragraph, indent_pt: float, color: OoxmlColor, bullet_typeface: str
) -> None:
    """Apply hanging indent and OpenXML bullet properties before post-bullet paragraph elements."""
    _require(
        math.isfinite(indent_pt) and indent_pt >= 0.0,
        f"indent_pt must be finite and >= 0, got {indent_pt!r}.",
    )
    indent_emu = int(Pt(indent_pt))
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
    _require(
        not isinstance(first_num, bool) and first_num >= 0,
        f"first_num must be int >= 0, got {first_num!r}.",
    )
    prs.element.set("firstSlideNum", str(first_num))


def insert_slidenum_field(paragraph: _Paragraph, slide_id: int) -> Font:
    """Insert a deterministic UUIDv5 native slidenum field and return its Font proxy."""
    root = paragraph._p.getroottree().getroot()
    ordinal = len(root.findall(f".//{qn('a:fld')}"))
    fld = cast("CT_TextField", OxmlElement("a:fld"))
    fld.set(
        "id",
        f"{{{uuid.uuid5(_SLIDE_NUM_NAMESPACE, f'slidenum:{slide_id}:{ordinal}')}}}".upper(),
    )
    fld.set("type", "slidenum")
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
    _require(
        math.isfinite(border.width_pt) and border.width_pt > 0.0,
        f"border.width_pt must be finite and > 0, got {border.width_pt!r}.",
    )
    return _el(
        f"a:{tag}",
        _el("a:solidFill", _el("a:srgbClr", val=str(border.color))),
        _el("a:prstDash", val="solid"),
        w=str(int(Pt(border.width_pt))),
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
    _replace_children(
        cell._tc.get_or_add_tcPr(),
        _TC_PR_BORDER_TAGS,
        [_border_el(tag, border) for tag, border in sides],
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
        1 <= bar_series_count < len(sers),
        f"bar_series_count ({bar_series_count}) must be in [1, {len(sers) - 1}].",
    )
    for tag in ("c:axId", "c:crossAx"):
        for node in plot_area.iter(qn(tag)):
            val = node.attrib["val"].removeprefix("-")
            _require(
                val not in _SECONDARY_AX_IDS,
                f"Primary axis ID {val!r} collides with secondary axis ID.",
            )
            node.set("val", val)

    val_ax_1 = cast("CT_ValAx", val_axes[0])
    _replace_children(
        val_ax_1,
        ("c:crossBetween",),
        (_el("c:crossBetween", val="between"),),
        _VAL_AX_POST_CROSS_BETWEEN_TAGS,
    )
    line_sers = sers[bar_series_count:]
    for ser in line_sers:
        ser.remove_all(*_BAR_ONLY_SER_TAGS)
    line_chart = _el("c:lineChart", _el("c:grouping", val="standard"), _el("c:varyColors", val="0"))
    line_chart.extend(
        (
            *line_sers,
            _el("c:marker", val="1"),
            _el("c:smooth", val="0"),
            _el("c:axId", val=_SECONDARY_CAT_AX_ID),
            _el("c:axId", val=_SECONDARY_VAL_AX_ID),
        )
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
    d_pt = cast(BaseOxmlElement, series._element.get_or_add_dPt_for_point(point_idx))
    _replace_children(
        d_pt, ("c:invertIfNegative",), (_el("c:invertIfNegative", val="0"),), _D_PT_POST_INVERT_TAGS
    )


def _set_label_sp_pr(
    parent: BaseOxmlElement, fill_color: OoxmlColor, successors: Sequence[str]
) -> None:
    sp_pr = _el(
        "c:spPr",
        _el("a:solidFill", _el("a:srgbClr", val=str(fill_color))),
        _el("a:ln", _el("a:noFill")),
    )
    _replace_children(parent, ("c:delete", "c:spPr"), (sp_pr,), successors)


def style_point_d_lbl(
    d_lbl: DataLabel, number_format: str, *, fill_color: OoxmlColor | None = None
) -> None:
    """Apply schema-ordered c:numFmt and optional solid borderless c:spPr on c:dLbl."""
    el = cast(BaseOxmlElement, d_lbl._get_or_add_dLbl())
    _replace_children(
        el,
        ("c:delete", "c:numFmt"),
        (_el("c:numFmt", formatCode=number_format, sourceLinked="0"),),
        _D_LBL_POST_NUM_FMT_TAGS,
    )
    if fill_color is not None:
        _set_label_sp_pr(el, fill_color, _D_LBL_POST_NUM_FMT_TAGS[1:])


def set_d_lbls_fill(d_lbls: DataLabels, fill_color: OoxmlColor) -> None:
    """Apply solid borderless c:spPr on series-level c:dLbls in ECMA-376 schema order."""
    _set_label_sp_pr(cast(BaseOxmlElement, d_lbls._element), fill_color, _D_LBLS_POST_SP_PR_TAGS)

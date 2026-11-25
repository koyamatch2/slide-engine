"""Renderer for Executive Summary slide (CORE-02)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableCell,
    TableCellStyle,
    clamp_length,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, StrictModel, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class SummaryItem(StrictModel):
    """Single storyline row with right-aligned quantitative impact anchor."""

    number: SafeText = Field(
        pattern=r"^[\x20-\x7e]+$",
        description="章番号 (例: '01'〜'05'、半角英数記号のみ)",
        json_schema_extra={"quota": [3, 2]},
    )
    title: SafeText = Field(description="主張見出し ('ラベル：結論' 形式、1行厳守)")
    description: SafeText | None = Field(
        default=None,
        description="根拠・補足説明 (原則1行厳守)",
    )
    impact: SafeText = Field(description="右端の定量インパクト・意思決定アンカー (1行厳守)")
    impact_label: SafeText | None = Field(
        default=None,
        description="右端アンカーの補足ラベル (1行厳守)",
    )


class Core02Payload(BasePayload):
    """Payload for Executive Summary slide (CORE-02)."""

    items: ImmutableSeq[SummaryItem] = Field(
        min_length=3,
        max_length=5,
        description="エグゼクティブサマリー構成行 (3〜5段: 課題→戦略→施策→投資対効果→実行計画)",
    )


_SUMMARY_ITEMS: Final[tuple[dict[str, Any], ...]] = (
    {
        "number": "01",
        "title": "現状課題：データ分断が年間12億円の機会損失を生む",
        "description": "事業部間のシステムサイロ化により意思決定が競合比で平均3週間遅延",
        "impact": "▲12億円/年",
        "impact_label": "年間機会損失額",
    },
    {
        "number": "02",
        "title": "基本戦略：全社統合データ基盤で意思決定を即時化",
        "description": "クラウド基盤への一本化により、全社の重要KPIをリアルタイムで可視化",
        "impact": "3週間→即日",
        "impact_label": "意思決定リードタイム",
    },
    {
        "number": "03",
        "title": "重点施策：顧客・供給・財務の3領域を優先刷新",
        "description": "高ROIの顧客・マーケティング領域を先行し、現場定着と業務変革を並行推進",
        "impact": "顧客等3領域",
        "impact_label": "最優先刷新対象",
    },
    {
        "number": "04",
        "title": "投資対効果：投資8億円に対し3年で26億円の利益改善",
        "description": "初期投資8億円の回収期間は1.4年を想定し、3年累計で26億円の利益を創出",
        "impact": "26億円",
        "impact_label": "3年累計利益改善",
    },
    {
        "number": "05",
        "title": "実行計画：18ヶ月・3フェーズ移行と横断PMOの設置",
        "description": "まずは3ヶ月で詳細設計と初期効果を出し、経営直下の横断体制で全社展開を加速",
        "impact": "今期Q2着手",
        "impact_label": "意思決定事項",
    },
)

SPEC: Final[TemplateSpec] = TemplateSpec(
    payload_type=Core02Payload,
    supports_split=False,
    description="Executive Summary",
    summary_ja="エグゼクティブサマリー・縦積みストーリーラインと定量インパクト (3〜5段)",
    sample_payload={"items": list(_SUMMARY_ITEMS)},
)

ACCENT_BAR_WIDTH: Final[Length] = Inches(0.140)
NUMBER_COL_WIDTH: Final[Length] = Inches(1.040)
IMPACT_WIDTH: Final[Length] = Inches(2.600)
CENTER_IMPACT_GAP: Final[Length] = Inches(0.320)

MAX_ROW_HEIGHT: Final[Length] = Inches(0.950)
MAX_ROW_GAP_RATIO: Final[float] = 0.025

ACCENT_BAR_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="primary",
    pad_x=Length(0),
    pad_y=Length(0),
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)

NUMBER_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)

CENTER_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=Length(0),
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)

SPACER_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=Length(0),
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)

IMPACT_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="border",
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)


def _render_summary_row(slide: Slide, item: SummaryItem, row_box: BoundingBox) -> None:
    """Render a single executive summary row as a 1x5 native table."""
    center_w = Length(
        int(row_box.width)
        - int(ACCENT_BAR_WIDTH)
        - int(NUMBER_COL_WIDTH)
        - int(CENTER_IMPACT_GAP)
        - int(IMPACT_WIDTH)
    )
    num_spec = ParagraphSpec(
        item.number,
        SlideMaster.FONT_PT_KPI_SPLIT,
        "primary",
        bold=True,
        alignment=PP_ALIGN.CENTER,
        font_family=SlideMaster.FONT_FAMILY_SECONDARY,
        max_lines=1,
    )
    center_specs = (
        ParagraphSpec(
            item.title,
            SlideMaster.FONT_PT_LEAD,
            "primary",
            bold=True,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT if item.description else None,
            is_heading=True,
        ),
        ParagraphSpec(
            item.description,
            SlideMaster.FONT_PT_BODY,
            "text_dark",
            max_lines=1,
        ),
    )
    impact_specs = (
        ParagraphSpec(
            item.impact,
            SlideMaster.FONT_PT_LEAD,
            "primary",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT if item.impact_label else None,
            max_lines=1,
        ),
        ParagraphSpec(
            item.impact_label,
            SlideMaster.FONT_PT_CAPTION,
            "text_dark",
            alignment=PP_ALIGN.CENTER,
            max_lines=1,
        ),
    )
    row_cells = (
        TableCell((), ACCENT_BAR_CELL_STYLE),
        TableCell((num_spec,), NUMBER_CELL_STYLE),
        TableCell(center_specs, CENTER_CELL_STYLE),
        TableCell((), SPACER_CELL_STYLE),
        TableCell(impact_specs, IMPACT_CELL_STYLE),
    )
    ShapeBuilder.add_table(
        slide,
        row_box,
        (row_cells,),
        col_widths=(ACCENT_BAR_WIDTH, NUMBER_COL_WIDTH, center_w, CENTER_IMPACT_GAP, IMPACT_WIDTH),
        row_heights=(row_box.height,),
    )


def render_core_02(slide: Slide, payload: Core02Payload, box: BoundingBox) -> None:
    """Render vertical executive summary storyline with right-aligned impact anchors."""
    num_items = len(payload.items)
    gap = clamp_length(SlideMaster.CARD_PADDING_Y, max_val=box.height * MAX_ROW_GAP_RATIO)
    list_box = box.center_vertical(
        Length(int(MAX_ROW_HEIGHT) * num_items + int(gap) * (num_items - 1))
    )
    row_boxes = list_box.sub_grid(num_items, 1, Length(0), gap)
    rule_offset_y = Length((int(gap) - int(SlideMaster.RULE_THICKNESS)) // 2)

    for idx, (item, row_box) in enumerate(zip(payload.items, row_boxes, strict=True)):
        _render_summary_row(slide, item, row_box)
        if idx < num_items - 1:
            rule_box = BoundingBox(
                row_box.left,
                Length(row_box.bottom + rule_offset_y),
                row_box.width,
                SlideMaster.RULE_THICKNESS,
            )
            ShapeBuilder.add_rect(slide, rule_box, "border")

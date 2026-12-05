"""Renderer for Executive Summary slide (CORE-02)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Final

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableBorderSpec,
    TableCell,
    TableCellStyle,
)
from slide_engine.models import (
    ASCII_PRINTABLE_PATTERN,
    BasePayload,
    ImmutableSeq,
    SafeText,
    StrictModel,
    TemplateSpec,
)

if TYPE_CHECKING:
    from pptx.slide import Slide


class SummaryItem(StrictModel):
    """Single storyline row with right-aligned quantitative impact anchor."""

    number: SafeText = Field(
        pattern=ASCII_PRINTABLE_PATTERN,
        description="章番号 (例: '01'〜'05'、半角英数記号のみ)",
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


SPEC: Final[TemplateSpec] = TemplateSpec(
    payload_type=Core02Payload,
    supports_split=False,
    description="Executive Summary",
    summary_ja="エグゼクティブサマリー・縦積みストーリーラインと定量インパクト (3〜5段)",
)

ACCENT_BAR_WIDTH: Final[Length] = Inches(0.140)
NUMBER_COL_WIDTH: Final[Length] = Inches(1.040)
IMPACT_WIDTH: Final[Length] = Inches(2.600)
CENTER_IMPACT_GAP: Final[Length] = Inches(0.320)

MAX_ROW_HEIGHT: Final[Length] = Inches(1.020)

ROW_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.BORDER_WIDTH_GAP_PT
)
COL_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
)


def _row_styles(
    r_idx: int, num_items: int
) -> tuple[TableCellStyle, TableCellStyle, TableCellStyle, TableCellStyle]:
    """Build per-column cell styles for row r_idx with white row/column separators."""
    b_top = ROW_SEP_BORDER if r_idx > 0 else None
    b_bot = ROW_SEP_BORDER if r_idx < num_items - 1 else None
    return (
        TableCellStyle(
            bg_color="primary",
            border_top=b_top,
            border_bottom=b_bot,
            pad_x=Length(0),
            pad_y=Length(0),
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
        TableCellStyle(
            bg_color="bg_light",
            border_top=b_top,
            border_bottom=b_bot,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=SlideMaster.CARD_PADDING_Y,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
        TableCellStyle(
            bg_color="bg_light",
            border_top=b_top,
            border_bottom=b_bot,
            border_right=COL_SEP_BORDER,
            pad_x=(Length(0), CENTER_IMPACT_GAP),
            pad_y=SlideMaster.CARD_PADDING_Y,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
        TableCellStyle(
            bg_color="highlight_bg",
            border_top=b_top,
            border_bottom=b_bot,
            border_left=COL_SEP_BORDER,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=SlideMaster.CARD_PADDING_Y,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
    )


def _build_summary_row(
    item: SummaryItem, r_idx: int, num_items: int
) -> tuple[TableCell, TableCell, TableCell, TableCell]:
    """Build a single executive summary row inside the unified N x 4 table."""
    accent_style, num_style, center_style, impact_style = _row_styles(r_idx, num_items)
    num_spec = ParagraphSpec(
        item.number,
        SlideMaster.FONT_PT_KPI_SPLIT,
        "primary",
        bold=True,
        alignment=PP_ALIGN.CENTER,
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
    return (
        TableCell((), accent_style),
        TableCell((num_spec,), num_style),
        TableCell(center_specs, center_style),
        TableCell(impact_specs, impact_style),
    )


def render_core_02(slide: Slide, payload: Core02Payload, box: BoundingBox) -> None:
    """Render vertical executive summary storyline as a single unified native table."""
    num_items = len(payload.items)
    list_box = box.center_vertical(Length(int(MAX_ROW_HEIGHT) * num_items))
    center_w = Length(
        int(list_box.width) - int(ACCENT_BAR_WIDTH) - int(NUMBER_COL_WIDTH) - int(IMPACT_WIDTH)
    )
    row_heights = tuple(
        b.height for b in list_box.split_vertical_weights((1,) * num_items, Length(0))
    )
    table_rows = [
        _build_summary_row(item, r_idx, num_items) for r_idx, item in enumerate(payload.items)
    ]
    ShapeBuilder.add_table(
        slide,
        list_box,
        table_rows,
        col_widths=(ACCENT_BAR_WIDTH, NUMBER_COL_WIDTH, center_w, IMPACT_WIDTH),
        row_heights=row_heights,
    )

"""Renderer for Comparison slide (CORE-70)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Final, Literal

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableBorderSpec,
    TableCell,
    TableCellStyle,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, StrictModel, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide

type ComparisonMode = Literal["before_after", "highlight_right", "highlight_left", "neutral"]
type HighlightSide = Literal["none", "left", "right"]
type HeaderRole = Literal["accent", "muted", "neutral"]


class ComparisonRow(StrictModel):
    """Single horizontally aligned comparison row paired by evaluation axis."""

    axis: SafeText = Field(description="比較観点ラベル")
    left_text: SafeText = Field(description="比較左列（現状・案A等）の記述")
    right_text: SafeText = Field(description="比較右列（理想・案B等）の記述")


class Core70Payload(BasePayload):
    """Payload for Comparison / Before-After slide (CORE-70)."""

    axis_header: SafeText | None = Field(default=None, description="左端の比較観点列ヘッダー見出し")
    left_header: SafeText = Field(description="比較左列のメイン見出し")
    right_header: SafeText = Field(description="比較右列のメイン見出し")
    rows: ImmutableSeq[ComparisonRow] = Field(
        min_length=2, max_length=5, description="観点別の対比行リスト (2〜5観点)"
    )
    comparison_mode: ComparisonMode = Field(
        default="before_after",
        description="対比表現モード (before_after: 右強調＋遷移矢印, highlight_right: 右強調・矢印なし, highlight_left: 左強調・矢印なし, neutral: 中立比較・矢印なし)",
    )


SPEC = TemplateSpec(
    payload_type=Core70Payload,
    supports_split=False,
    description="Comparison Box",
    summary_ja="観点軸で水平アラインされた Before/After・As-Is/To-Be 対比表 (2〜5観点)",
    sample_payload={
        "axis_header": "比較観点",
        "left_header": "現状課題 (As-Is)",
        "right_header": "理想姿 (To-Be)",
        "rows": [
            {
                "axis": "データ連携方式",
                "left_text": "手動バッチ：部門ごとの夜間処理により集計が翌朝以降に遅延",
                "right_text": "リアルタイム：イベント駆動APIによる全社自動連携の確立",
            },
            {
                "axis": "基盤保守コスト",
                "left_text": "個別最適：オンプレミス環境維持に年間保守工数の7割を消費",
                "right_text": "クラウド統合：マネージド化により運用・保守コストを40%削減",
            },
            {
                "axis": "ガバナンス統制",
                "left_text": "権限分散：部署別の定義分断により全社監査追跡が困難",
                "right_text": "一元管理：統合カタログと共通権限によるリアルタイム監査対応",
            },
            {
                "axis": "スケーラビリティ",
                "left_text": "帯域逼迫：ピーク時に処理が遅延し新規施策展開を阻害",
                "right_text": "弾力確保：オートスケール構成により需要変動へ即応する基盤",
            },
            {
                "axis": "AI活用基盤",
                "left_text": "データ分断：非構造データと業務マスタが乖離し前処理が停滞",
                "right_text": "レイク直結：整備済み統合基盤から新規AIユースケースを即時展開",
            },
        ],
        "comparison_mode": "before_after",
    },
    variant_payloads=(
        {
            "axis_header": "比較軸",
            "left_header": "推奨案 (内製)",
            "right_header": "比較案 (外注)",
            "rows": [
                {
                    "axis": "改修速度",
                    "left_text": "週次：2週間で反映",
                    "right_text": "四半期：2ヶ月要す",
                },
                {
                    "axis": "知見蓄積",
                    "left_text": "資産化：社内に定着",
                    "right_text": "依存：外部固定化",
                },
                {
                    "axis": "総コスト",
                    "left_text": "8億円：3年目以降減",
                    "right_text": "11億円：保守費増加",
                },
            ],
            "comparison_mode": "highlight_left",
        },
        {
            "left_header": "マルチAZ構成",
            "right_header": "マルチリージョン",
            "rows": [
                {
                    "axis": "目標復旧時間",
                    "left_text": "15分：同一都市圏切替",
                    "right_text": "1分未満：東西常時稼働",
                },
                {
                    "axis": "月額運用費",
                    "left_text": "標準：転送料を抑制",
                    "right_text": "1.6倍：同期費用追加",
                },
            ],
            "comparison_mode": "neutral",
        },
    ),
)

AXIS_COL_WIDTH: Final[Length] = Inches(2.000)
ARROW_GAP: Final[Length] = Inches(0.360)
MAX_ROW_HEIGHT: Final[Length] = Inches(1.250)
AXIS_MAX_LINES: Final[int] = 2
CELL_MAX_LINES: Final[int] = 2

_MODE_CONFIG: Final[Mapping[ComparisonMode, tuple[HighlightSide, bool]]] = MappingProxyType(
    {
        "before_after": ("right", True),
        "highlight_right": ("right", False),
        "highlight_left": ("left", False),
        "neutral": ("none", False),
    }
)

BOOKTABS_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "border", SlideMaster.BORDER_WIDTH_THIN_PT
)
MUTED_HDR_BOTTOM: Final[TableBorderSpec] = TableBorderSpec("primary", SlideMaster.RULE_THICKNESS.pt)
HEADER_SEP_WIDTH_PT: Final[float] = 2.25
HEADER_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec("bg_white", HEADER_SEP_WIDTH_PT)
HEADER_ROLE_TOKENS: Final[
    Mapping[HeaderRole, tuple[ColorKey, ColorKey, TableBorderSpec | None]]
] = MappingProxyType(
    {
        "accent": ("accent", "text_light", None),
        "muted": ("bg_light", "text_dark", MUTED_HDR_BOTTOM),
        "neutral": ("primary", "text_light", None),
    }
)
CORNER_HEADER_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    border_bottom=BOOKTABS_BORDER,
    border_right=HEADER_SEP_BORDER,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
CORNER_EMPTY_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    border_right=HEADER_SEP_BORDER,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
ARROW_HEADER_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=Length(0),
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
ARROW_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=Length(0),
    pad_y=SlideMaster.CARD_PADDING_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
AXIS_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    border_bottom=BOOKTABS_BORDER,
    border_right=HEADER_SEP_BORDER,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.CARD_PADDING_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)


def _side_cell_style(is_hl: bool, *, is_left: bool, show_arrow: bool) -> TableCellStyle:
    """Build comparison body cell style aligned with header column separators."""
    return TableCellStyle(
        bg_color="accent_bg" if is_hl else None,
        border_bottom=BOOKTABS_BORDER,
        border_left=HEADER_SEP_BORDER if (is_left or not show_arrow) else None,
        border_right=HEADER_SEP_BORDER if (is_left and not show_arrow) else None,
        pad_x=SlideMaster.CARD_PADDING_X,
        pad_y=SlideMaster.CARD_PADDING_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )


def _header_role(highlight_side: HighlightSide, side: Literal["left", "right"]) -> HeaderRole:
    if highlight_side == "none":
        return "neutral"
    return "accent" if highlight_side == side else "muted"


def _build_header_cells(
    payload: Core70Payload, highlight_side: HighlightSide, *, show_arrow: bool
) -> list[TableCell]:
    """Build native TableCell definitions for the comparison header row."""
    corner_cell = (
        TableCell(
            (
                ParagraphSpec(
                    payload.axis_header,
                    SlideMaster.FONT_PT_BODY,
                    "text_muted",
                    bold=True,
                    is_heading=True,
                ),
            ),
            CORNER_HEADER_STYLE,
        )
        if payload.axis_header is not None
        else TableCell((), CORNER_EMPTY_STYLE)
    )
    cells: list[TableCell] = [corner_cell]
    for side, text in (("left", payload.left_header), ("right", payload.right_header)):
        role = _header_role(highlight_side, "left" if side == "left" else "right")
        bg_color, text_color, border_bottom = HEADER_ROLE_TOKENS[role]
        border_left = HEADER_SEP_BORDER if (side == "left" or not show_arrow) else None
        border_right = HEADER_SEP_BORDER if (side == "left" and not show_arrow) else None
        style = TableCellStyle(
            bg_color=bg_color,
            border_bottom=border_bottom,
            border_left=border_left,
            border_right=border_right,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        spec = ParagraphSpec(
            text,
            SlideMaster.FONT_PT_CARD_TITLE,
            text_color,
            bold=True,
            alignment=PP_ALIGN.CENTER,
            is_heading=True,
        )
        cells.append(TableCell((spec,), style))
        if side == "left" and show_arrow:
            cells.append(TableCell((), ARROW_HEADER_STYLE))
    return cells


def _build_data_row(
    row: ComparisonRow, highlight_side: HighlightSide, *, show_arrow: bool
) -> list[TableCell]:
    """Build a single comparison row of native TableCells with optional arrow column."""
    axis_cell = TableCell(
        (
            ParagraphSpec(
                row.axis,
                SlideMaster.FONT_PT_BODY,
                "primary",
                bold=True,
                max_lines=AXIS_MAX_LINES,
                is_heading=True,
            ),
        ),
        AXIS_CELL_STYLE,
    )
    left_cell = TableCell(
        (
            ParagraphSpec(
                row.left_text,
                SlideMaster.FONT_PT_BODY,
                "text_dark",
                bold_lead_in=True,
                max_lines=CELL_MAX_LINES,
            ),
        ),
        _side_cell_style(highlight_side == "left", is_left=True, show_arrow=show_arrow),
    )
    right_cell = TableCell(
        (
            ParagraphSpec(
                row.right_text,
                SlideMaster.FONT_PT_BODY,
                "text_dark",
                bold_lead_in=True,
                max_lines=CELL_MAX_LINES,
            ),
        ),
        _side_cell_style(highlight_side == "right", is_left=False, show_arrow=show_arrow),
    )
    if show_arrow:
        arrow_cell = TableCell(
            (
                ParagraphSpec(
                    "▶",
                    SlideMaster.FONT_PT_BODY,
                    "text_muted",
                    alignment=PP_ALIGN.CENTER,
                    max_lines=1,
                ),
            ),
            ARROW_CELL_STYLE,
        )
        return [axis_cell, left_cell, arrow_cell, right_cell]
    return [axis_cell, left_cell, right_cell]


def render_core_70(slide: Slide, payload: Core70Payload, box: BoundingBox) -> None:
    """Render horizontally aligned comparison rows as a native OpenXML table."""
    highlight_side, show_arrow = _MODE_CONFIG[payload.comparison_mode]
    num_rows = len(payload.rows)
    total_h = Length(int(SlideMaster.HEADER_BAND_HEIGHT) + int(MAX_ROW_HEIGHT) * num_rows)
    table_box = box.center_vertical(total_h)
    header_h = SlideMaster.HEADER_BAND_HEIGHT
    avail_data_h = int(table_box.height) - int(header_h)
    data_h = Length(avail_data_h // num_rows)
    last_h = Length(avail_data_h - int(data_h) * (num_rows - 1))
    row_heights = (header_h, *(data_h for _ in range(num_rows - 1)), last_h)

    rem_w = int(table_box.width) - int(AXIS_COL_WIDTH) - (int(ARROW_GAP) if show_arrow else 0)
    left_w = Length(rem_w // 2)
    right_w = Length(rem_w - int(left_w))
    col_widths: tuple[Length, ...] = (
        (AXIS_COL_WIDTH, left_w, ARROW_GAP, right_w)
        if show_arrow
        else (AXIS_COL_WIDTH, left_w, right_w)
    )
    table_rows = [
        _build_header_cells(payload, highlight_side, show_arrow=show_arrow),
        *[_build_data_row(row, highlight_side, show_arrow=show_arrow) for row in payload.rows],
    ]
    ShapeBuilder.add_table(
        slide, table_box, table_rows, col_widths=col_widths, row_heights=row_heights
    )

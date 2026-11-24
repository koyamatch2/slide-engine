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
    CardStyle,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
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
)

AXIS_COL_WIDTH: Final[Length] = Inches(2.000)
AXIS_COL_GAP: Final[Length] = Inches(0.140)
ARROW_GAP: Final[Length] = Inches(0.360)
MAX_ROW_HEIGHT: Final[Length] = Inches(1.250)
ARROW_W: Final[Length] = Inches(0.180)
ARROW_H: Final[Length] = Inches(0.280)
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

CORNER_HEADER_STYLE: Final[CardStyle] = CardStyle(
    bg_color=None,
    border_color=None,
    bottom_rule_color="border",
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)
HEADER_STYLES: Final[Mapping[HeaderRole, tuple[CardStyle, ColorKey]]] = MappingProxyType(
    {
        "accent": (
            CardStyle(
                bg_color="accent",
                border_color=None,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=SlideMaster.CARD_PADDING_X,
                pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            ),
            "text_light",
        ),
        "muted": (
            CardStyle(
                bg_color="bg_light",
                border_color=None,
                bottom_rule_color="primary",
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=SlideMaster.CARD_PADDING_X,
                pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            ),
            "text_dark",
        ),
        "neutral": (
            CardStyle(
                bg_color="primary",
                border_color=None,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=SlideMaster.CARD_PADDING_X,
                pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            ),
            "text_light",
        ),
    }
)
AXIS_CARD_STYLE: Final[CardStyle] = CardStyle(
    bg_color=None,
    border_color=None,
    bottom_rule_color="border",
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
SIDE_CARD_STYLES: Final[Mapping[bool, CardStyle]] = MappingProxyType(
    {
        True: CardStyle(
            bg_color="accent_bg",
            border_color=None,
            bottom_rule_color="border",
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
        False: CardStyle(
            bg_color=None,
            border_color=None,
            bottom_rule_color="border",
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
    }
)


def _render_header_row(
    slide: Slide, header_box: BoundingBox, payload: Core70Payload, col_gap: Length
) -> None:
    """Render top axis corner header and left/right comparison column headers."""
    highlight_side, _ = _MODE_CONFIG[payload.comparison_mode]
    corner_box, hdr_pair = header_box.split_horizontal_left(AXIS_COL_WIDTH, AXIS_COL_GAP)
    hdr_left, hdr_right = hdr_pair.sub_grid(1, 2, col_gap)
    if payload.axis_header is not None:
        ShapeBuilder.add_styled_card(
            slide,
            corner_box,
            (
                ParagraphSpec(
                    payload.axis_header,
                    SlideMaster.FONT_PT_BODY,
                    "text_muted",
                    bold=True,
                    is_heading=True,
                ),
            ),
            style=CORNER_HEADER_STYLE,
        )
    for hdr_box, text, side in (
        (hdr_left, payload.left_header, "left"),
        (hdr_right, payload.right_header, "right"),
    ):
        role: HeaderRole = (
            "neutral"
            if highlight_side == "none"
            else ("accent" if highlight_side == side else "muted")
        )
        card_style, text_color = HEADER_STYLES[role]
        ShapeBuilder.add_styled_card(
            slide,
            hdr_box,
            (
                ParagraphSpec(
                    text,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    text_color,
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    is_heading=True,
                ),
            ),
            style=card_style,
        )


def render_core_70(slide: Slide, payload: Core70Payload, box: BoundingBox) -> None:
    """Render horizontally aligned comparison rows paired by evaluation axis."""
    highlight_side, show_arrow = _MODE_CONFIG[payload.comparison_mode]
    num_rows = len(payload.rows)
    total_h = Length(int(SlideMaster.HEADER_BAND_HEIGHT) + int(MAX_ROW_HEIGHT) * num_rows)
    table_box = box.center_vertical(total_h)
    header_box, rows_area = table_box.split_vertical_top(SlideMaster.HEADER_BAND_HEIGHT, Length(0))
    col_gap = ARROW_GAP if show_arrow else AXIS_COL_GAP
    _render_header_row(slide, header_box, payload, col_gap)

    for row, row_box in zip(
        payload.rows, rows_area.sub_grid(num_rows, 1, Length(0), Length(0)), strict=True
    ):
        axis_area, pair_area = row_box.split_horizontal_left(AXIS_COL_WIDTH, AXIS_COL_GAP)
        ShapeBuilder.add_styled_card(
            slide,
            axis_area,
            [
                ParagraphSpec(
                    row.axis,
                    SlideMaster.FONT_PT_BODY,
                    "primary",
                    bold=True,
                    max_lines=AXIS_MAX_LINES,
                    is_heading=True,
                ),
            ],
            style=AXIS_CARD_STYLE,
        )
        left_card, right_card = pair_area.sub_grid(1, 2, col_gap)
        for card_box, text, side in (
            (left_card, row.left_text, "left"),
            (right_card, row.right_text, "right"),
        ):
            ShapeBuilder.add_styled_card(
                slide,
                card_box,
                [
                    ParagraphSpec(
                        text,
                        SlideMaster.FONT_PT_BODY,
                        "text_dark",
                        bold_lead_in=True,
                        max_lines=CELL_MAX_LINES,
                    ),
                ],
                style=SIDE_CARD_STYLES[highlight_side == side],
            )
        if show_arrow:
            arrow_box = BoundingBox(
                Length(int(left_card.right + (right_card.left - left_card.right - ARROW_W) / 2)),
                Length(int(row_box.top + (row_box.height - ARROW_H) / 2)),
                ARROW_W,
                ARROW_H,
            )
            ShapeBuilder.add_arrow(slide, arrow_box, "text_muted", direction="right")

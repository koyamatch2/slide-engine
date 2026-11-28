"""Renderer for Visual Guide Frame slide (CORE-50).

Non-native charts (waterfall bridges and dual-axis combo charts) are routed to
CORE-50 + external Excel rather than pseudo-shape drawing or transparent-base
stacked-column workarounds, so post-export value edits in PowerPoint never
break hidden base series or connector geometry.
"""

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
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class Core50Payload(BasePayload):
    """Payload for Visual Guide Frame slide (CORE-50)."""

    placeholder_label: SafeText = Field(
        description="仮設ガイド枠の図主題ラベル (枠ごと削除・2行以内)"
    )
    brief: SafeText | None = Field(
        default=None, description="仮設ガイド枠内の作図・撮影指示メモ (枠ごと削除・3行以内)"
    )
    caption: SafeText | None = Field(
        default=None, description="下部図タイトル・キャプション (貼付後も残存・1行厳守)"
    )


SPEC = TemplateSpec(
    payload_type=Core50Payload,
    supports_narrow_pane=True,
    supports_takeaway=True,
    description="Visual Guide Frame",
    summary_ja="手動図解・スクショ・外部Excel複合/ブリッジチャート貼付用 WIP ガイド枠（作図指示メモ付き）＋下部キャプション",
    sample_payload={
        "placeholder_label": "ハイブリッドクラウド冗長化構成図",
        "brief": "東西リージョン間の同期矢印と障害時の自動切替経路、主要コンポーネントの配置を明示",
        "caption": "図1：東西リージョン間アクティブ・アクティブ構成",
    },
    prompt_rules=(
        "**非ネイティブ複合・ブリッジチャートの受け皿運用:** 2軸複合グラフ（売上高×利益率など異単位の重ね合わせ）やウォーターフォール（増減ブリッジ）は、まず左右分割（`CORE-30`×`CORE-32` 等）や `CORE-10`（表）での自動描画を優先検討し、単一プロット上での重ね合わせ・段階接続が不可欠な場合のみ本テンプレート（外部Excel作成→手動貼付枠）を選択せよ。",
        "**チャート代替時の配置幅と `brief` 執筆様式:** 外部Excelチャート貼付用途で本テンプレートを使用する場合は軸・数値ラベルの可読性確保のため 40%狭幅ペイン配置（`60:40` の右・`40:60` の左）を避け、単体全幅または `50:50`／`60%` 広幅ペインに配置せよ（画面キャプチャや簡易構成図用途では 40% 狭幅可）。`brief` にはグラフ種別・対象期間・主要数値（期首/増減/期末や左右軸の単位）を上限文字数内で簡潔に要約せよ。",
    ),
)

CAPTION_HEIGHT: Final[Length] = Inches(0.300)
BRIEF_MAX_LINES: Final[int] = 3
WIP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "text_muted", SlideMaster.BORDER_WIDTH_DEFAULT_PT
)
WIP_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="bg_light",
    border_top=WIP_BORDER,
    border_bottom=WIP_BORDER,
    border_left=WIP_BORDER,
    border_right=WIP_BORDER,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)


def render_core_50(slide: Slide, payload: Core50Payload, box: BoundingBox) -> None:
    """Render visual guide frame for manual screenshot/diagram paste."""
    if payload.caption:
        frame_box, caption_box = box.split_vertical_bottom(CAPTION_HEIGHT, SlideMaster.FOOTNOTE_GAP)
    else:
        frame_box = box
        caption_box = None
    specs: list[ParagraphSpec] = [
        ParagraphSpec(
            "[ 未完成 / 画像・図解配置エリア ]",
            SlideMaster.FONT_PT_CAPTION,
            "accent",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
            is_heading=True,
        ),
        ParagraphSpec(
            payload.placeholder_label,
            SlideMaster.FONT_PT_CARD_TITLE,
            "text_dark",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            space_after_pt=SlideMaster.SPACE_AFTER_BODY_PT if payload.brief else None,
            max_lines=2,
            is_heading=True,
        ),
    ]
    if payload.brief:
        specs.append(
            ParagraphSpec(
                payload.brief,
                SlideMaster.FONT_PT_BODY,
                "text_dark",
                alignment=PP_ALIGN.CENTER,
                max_lines=BRIEF_MAX_LINES,
            )
        )
    ShapeBuilder.add_table(
        slide,
        frame_box,
        ((TableCell(specs, WIP_CELL_STYLE),),),
        col_widths=(frame_box.width,),
        row_heights=(frame_box.height,),
    )
    if caption_box is not None and payload.caption:
        ShapeBuilder.add_textbox(
            slide,
            caption_box,
            ParagraphSpec(
                payload.caption,
                SlideMaster.FONT_PT_LABEL,
                "text_dark",
                bold=True,
                alignment=PP_ALIGN.LEFT,
                max_lines=1,
            ),
        )

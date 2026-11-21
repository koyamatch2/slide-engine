"""Renderer for Visual Guide Frame slide (CORE-50)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Final

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import BoundingBox, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class Core50Payload(BasePayload):
    """Payload for Visual Guide Frame slide (CORE-50)."""

    placeholder_label: SafeText = Field(description="ガイド枠中央指示ラベル (2行以内)")
    caption: SafeText | None = Field(default=None, description="下部キャプション注釈 (1行厳守)")


SPEC = TemplateSpec(
    payload_type=Core50Payload,
    supports_narrow_pane=True,
    description="Visual Guide Frame",
    summary_ja="手動図解・スクショ貼付用ガイド枠＋下部キャプション",
    sample_payload={
        "placeholder_label": "ハイブリッドクラウド冗長化構成図",
        "caption": "東西リージョン間アクティブ・アクティブ構成",
    },
)

CAPTION_HEIGHT: Final[Length] = Inches(0.300)
CAPTION_GAP: Final[Length] = Inches(0.150)


def render_core_50(slide: Slide, payload: Core50Payload, box: BoundingBox) -> None:
    """Render visual guide frame for manual screenshot/diagram paste."""
    if payload.caption:
        frame_box, caption_box = box.split_vertical_bottom(CAPTION_HEIGHT, CAPTION_GAP)
    else:
        frame_box = box
        caption_box = None
    ShapeBuilder.add_rect(
        slide,
        frame_box,
        "bg_light",
        "border",
        border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
        dashed=True,
    )
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        frame_box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y),
        [
            ParagraphSpec(
                "[ 画像・図解配置エリア ]",
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                is_heading=True,
            ),
            ParagraphSpec(
                payload.placeholder_label,
                SlideMaster.FONT_PT_CARD_TITLE,
                "text_muted",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                max_lines=2,
            ),
        ],
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    if caption_box is not None:
        ShapeBuilder.add_styled_textbox(
            slide,
            caption_box,
            ParagraphSpec(
                f"※ {payload.caption}",
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                alignment=PP_ALIGN.LEFT,
                max_lines=1,
            ),
        )

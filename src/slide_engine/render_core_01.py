"""Renderer for Cover slide (CORE-01)."""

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
    clamp_length,
)
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class Core01Payload(BasePayload):
    """Payload for Cover slide (CORE-01)."""

    title: SafeText = Field(
        description="表紙メインタイトル (1行厳守)",
    )
    subtitle: SafeText | None = Field(
        default=None,
        description="表紙サブタイトル・対象スコープ (1行厳守)",
    )
    presenter: SafeText | None = Field(
        default=None,
        description="発表者・所属部署名 (1行厳守)",
        json_schema_extra={"quota": [36, 28]},
    )
    date_str: SafeText | None = Field(
        default=None,
        description="発表日付・版数表記 (1行厳守)",
        json_schema_extra={"quota": [30, 24]},
    )
    confidentiality: SafeText | None = Field(
        default=None,
        description="機密区分・配布制限表記 (社外秘等・1行厳守)",
        json_schema_extra={"quota": [25, 20]},
    )


_SAMPLE_CORE01: dict[str, Any] = {
    "title": "次世代統合データ基盤刷新計画",
    "subtitle": "中期経営計画における基幹系データベース統合設計書",
    "presenter": "デジタル変革推進本部",
    "date_str": "2026年11月1日  Ver.1.2",
    "confidentiality": "社外秘 / CONFIDENTIAL",
}

SPEC = TemplateSpec(
    payload_type=Core01Payload,
    supports_split=False,
    description="Cover Slide",
    summary_ja="プレゼンテーション表紙タイトル・サブタイトル・発表者・日付・機密区分",
    sample_payload=_SAMPLE_CORE01,
    renders_header=False,
    layout_type="cover",
)

COVER_INSET_X: Final[Length] = Inches(1.300)
COVER_ACCENT_WIDTH: Final[Length] = Inches(0.200)
COVER_ACCENT_GAP: Final[Length] = Inches(0.350)
TITLE_HEIGHT: Final[Length] = Inches(1.300)
META_HEIGHT: Final[Length] = Inches(0.600)
DIVIDER_WIDTH: Final[Length] = Inches(5.500)
COVER_BLOCK_HEIGHT: Final[Length] = Length(
    TITLE_HEIGHT
    + SlideMaster.GRID_GAP
    + SlideMaster.RULE_THICKNESS
    + SlideMaster.GRID_GAP
    + META_HEIGHT
)


def render_core_01(slide: Slide, payload: Core01Payload, box: BoundingBox) -> None:
    """Render presentation cover slide elements within the target bounding box."""
    if payload.confidentiality:
        conf_box = BoundingBox(box.left, box.top, box.width, SlideMaster.FOOTNOTE_HEIGHT)
        ShapeBuilder.add_styled_textbox(
            slide,
            conf_box,
            ParagraphSpec(
                payload.confidentiality,
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                alignment=PP_ALIGN.RIGHT,
                max_lines=1,
            ),
        )
    block_box = box.inset(COVER_INSET_X, Length(0)).center_vertical(COVER_BLOCK_HEIGHT)
    accent_bar, content_col = block_box.split_horizontal_left(COVER_ACCENT_WIDTH, COVER_ACCENT_GAP)

    title_box, lower_area = content_col.split_vertical_top(TITLE_HEIGHT, SlideMaster.GRID_GAP)
    title_accent_bar = BoundingBox(
        accent_bar.left, title_box.top, accent_bar.width, title_box.height
    )
    ShapeBuilder.add_rect(slide, title_accent_bar, "primary")
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        title_box,
        [
            ParagraphSpec(
                payload.title,
                SlideMaster.FONT_PT_COVER_TITLE,
                "primary",
                bold=True,
                space_after_pt=SlideMaster.SPACE_AFTER_COVER_PT if payload.subtitle else None,
                max_lines=1,
                is_heading=True,
            ),
            ParagraphSpec(
                payload.subtitle,
                SlideMaster.FONT_PT_COVER_SUB,
                "text_dark",
                bold=True,
                max_lines=1,
            ),
        ],
        vertical_anchor=MSO_ANCHOR.BOTTOM,
    )
    if payload.presenter or payload.date_str:
        div_row, meta_area = lower_area.split_vertical_top(
            SlideMaster.RULE_THICKNESS, SlideMaster.GRID_GAP
        )
        divider_box = BoundingBox(
            div_row.left,
            div_row.top,
            clamp_length(DIVIDER_WIDTH, max_val=div_row.width),
            SlideMaster.RULE_THICKNESS,
        )
        ShapeBuilder.add_rect(slide, divider_box, "border")
        ShapeBuilder.add_styled_paragraph_stack(
            slide,
            meta_area,
            [
                ParagraphSpec(
                    payload.presenter,
                    SlideMaster.FONT_PT_LEAD,
                    "text_dark",
                    bold=True,
                    space_after_pt=(SlideMaster.SPACE_AFTER_TITLE_PT if payload.date_str else None),
                    max_lines=1,
                ),
                ParagraphSpec(
                    payload.date_str,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "text_muted",
                    max_lines=1,
                ),
            ],
            vertical_anchor=MSO_ANCHOR.TOP,
        )

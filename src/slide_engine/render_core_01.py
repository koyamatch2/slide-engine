"""Renderer for Cover slide (CORE-01)."""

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
)
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class Core01Payload(BasePayload):
    """Payload for Cover slide (CORE-01)."""

    title: SafeText = Field(
        description="表紙メインタイトル (2行以内)",
    )
    subtitle: SafeText | None = Field(
        default=None,
        description="表紙サブタイトル・対象スコープ (1行厳守)",
    )
    presenter: SafeText | None = Field(
        default=None,
        description="発表者・所属部署名 (1行厳守)",
    )
    date_str: SafeText | None = Field(
        default=None,
        description="発表日付・版数表記 (1行厳守)",
    )
    confidentiality: SafeText | None = Field(
        default=None,
        description="機密区分・配布制限表記 (社外秘等・1行厳守)",
    )


SPEC = TemplateSpec(
    payload_type=Core01Payload,
    supports_split=False,
    description="Cover Slide",
    summary_ja="プレゼンテーション表紙タイトル・サブタイトル・発表者・日付・機密区分",
    layout_type="cover",
)

COVER_INSET_X: Final[Length] = Inches(1.300)
COVER_ACCENT_WIDTH: Final[Length] = Inches(0.200)
COVER_ACCENT_GAP: Final[Length] = Inches(0.350)
TITLE_HEIGHT: Final[Length] = Inches(2.100)
TITLE_ONLY_HEIGHT: Final[Length] = Inches(1.300)
META_HEIGHT: Final[Length] = Inches(0.600)
DIVIDER_WIDTH: Final[Length] = Inches(5.500)
CONFIDENTIALITY_WIDTH: Final[Length] = Inches(3.500)
SPACE_AFTER_COVER_PT: Final[float] = 14.0


def render_core_01(slide: Slide, payload: Core01Payload, box: BoundingBox) -> None:
    """Render presentation cover slide elements within the target bounding box."""
    if payload.confidentiality:
        conf_box = box.split_vertical_top(SlideMaster.FOOTNOTE_HEIGHT, Length(0))[0].align_right(
            CONFIDENTIALITY_WIDTH
        )
        ShapeBuilder.add_textbox(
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
    has_meta = bool(payload.presenter or payload.date_str)
    eff_title_h = TITLE_HEIGHT if payload.subtitle else TITLE_ONLY_HEIGHT
    block_h = (
        Length(
            eff_title_h
            + SlideMaster.GRID_GAP
            + SlideMaster.RULE_THICKNESS
            + SlideMaster.GRID_GAP
            + META_HEIGHT
        )
        if has_meta
        else eff_title_h
    )
    block_box = box.inset(COVER_INSET_X, Length(0)).center_vertical(block_h)
    accent_bar, content_col = block_box.split_horizontal_left(COVER_ACCENT_WIDTH, COVER_ACCENT_GAP)

    if has_meta:
        title_box, lower_area = content_col.split_vertical_top(eff_title_h, SlideMaster.GRID_GAP)
    else:
        title_box, lower_area = content_col, None
    title_accent_bar = BoundingBox(
        accent_bar.left, title_box.top, accent_bar.width, title_box.height
    )
    ShapeBuilder.add_rect(slide, title_accent_bar, "primary")
    ShapeBuilder.add_textbox(
        slide,
        title_box,
        [
            ParagraphSpec(
                payload.title,
                SlideMaster.FONT_PT_COVER_TITLE,
                "primary",
                bold=True,
                space_after_pt=SPACE_AFTER_COVER_PT if payload.subtitle else None,
                max_lines=2,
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
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    if lower_area is not None:
        div_row, meta_area = lower_area.split_vertical_top(
            SlideMaster.RULE_THICKNESS, SlideMaster.GRID_GAP
        )
        divider_box = BoundingBox(
            div_row.left,
            div_row.top,
            DIVIDER_WIDTH,
            SlideMaster.RULE_THICKNESS,
        )
        ShapeBuilder.add_rect(slide, divider_box, "border")
        ShapeBuilder.add_textbox(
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

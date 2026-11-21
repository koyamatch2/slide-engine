"""Renderer for Cover slide (CORE-01)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import MSO_ANCHOR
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

    title: SafeText = Field(description="表紙メインタイトル")
    subtitle: SafeText | None = Field(
        default=None, description="表紙サブタイトル", json_schema_extra={"quota": [50, 40]}
    )
    presenter: SafeText | None = Field(default=None, description="発表者・所属部署名")
    date_str: SafeText | None = Field(
        default=None, description="発表日付・版数表記", json_schema_extra={"quota": [20, 14]}
    )


_SAMPLE_CORE01: dict[str, Any] = {
    "title": "次世代統合データ基盤刷新計画",
    "subtitle": "中期経営計画における基幹系データベース統合設計書",
    "presenter": "デジタル変革推進本部",
    "date_str": "2026年11月1日",
}

SPEC = TemplateSpec(
    payload_type=Core01Payload,
    supports_split=False,
    description="Cover Slide",
    summary_ja="プレゼンテーション表紙タイトル・サブタイトル・発表者・日付",
    sample_payload=_SAMPLE_CORE01,
    renders_header=False,
    layout_type="cover",
)

COVER_BLOCK_HEIGHT: Final[Length] = Inches(3.200)
COVER_ACCENT_WIDTH: Final[Length] = Inches(0.100)
COVER_ACCENT_GAP: Final[Length] = Inches(0.350)
TITLE_HEIGHT: Final[Length] = Inches(2.050)
DIVIDER_GAP_TOP: Final[Length] = Inches(0.200)
DIVIDER_WIDTH: Final[Length] = Inches(1.600)
DIVIDER_HEIGHT: Final[Length] = Inches(0.035)
DIVIDER_GAP_BOTTOM: Final[Length] = Inches(0.220)


def render_core_01(slide: Slide, payload: Core01Payload, box: BoundingBox) -> None:
    """Render presentation cover slide elements within the target bounding box."""
    block_h = clamp_length(COVER_BLOCK_HEIGHT, max_val=box.height)
    block_box = BoundingBox(
        box.left, Length(int(box.top + (box.height - block_h) / 2)), box.width, block_h
    )
    accent_bar, content_col = block_box.split_horizontal_left(COVER_ACCENT_WIDTH, COVER_ACCENT_GAP)
    ShapeBuilder.add_rect(slide, accent_bar, "primary")

    title_box, lower_area = content_col.split_vertical_top(TITLE_HEIGHT, DIVIDER_GAP_TOP)
    div_row, meta_area = lower_area.split_vertical_top(DIVIDER_HEIGHT, DIVIDER_GAP_BOTTOM)
    divider_box = BoundingBox(
        div_row.left,
        div_row.top,
        clamp_length(DIVIDER_WIDTH, max_val=div_row.width),
        DIVIDER_HEIGHT,
    )
    ShapeBuilder.add_rect(slide, divider_box, "accent")

    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        title_box,
        [
            ParagraphSpec(
                payload.title,
                SlideMaster.FONT_PT_COVER_TITLE,
                "primary",
                bold=True,
                space_after_pt=SlideMaster.SPACE_AFTER_COVER_PT,
                max_lines=2,
                is_heading=True,
            ),
            ParagraphSpec(
                payload.subtitle,
                SlideMaster.FONT_PT_COVER_SUB,
                "secondary",
                max_lines=2,
            ),
        ],
        vertical_anchor=MSO_ANCHOR.BOTTOM,
    )
    if meta_parts := [p for p in (payload.presenter, payload.date_str) if p]:
        ShapeBuilder.add_styled_paragraph_stack(
            slide,
            meta_area,
            [
                ParagraphSpec(
                    "  |  ".join(meta_parts),
                    SlideMaster.FONT_PT_SUBTITLE,
                    "text_muted",
                    bold=True,
                    max_lines=1,
                )
            ],
        )

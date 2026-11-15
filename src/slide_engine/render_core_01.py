"""Renderer for Cover slide (CORE-01)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final

from pptx.util import Inches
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
    subtitle: SafeText | None = Field(default=None, description="表紙サブタイトル")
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

COVER_PAD = Inches(0.400)
TITLE_HEIGHT = Inches(2.550)
TITLE_META_GAP = Inches(0.150)
META_HEIGHT = Inches(1.200)
MAX_TITLE_HEIGHT_RATIO: Final[float] = 0.60
MAX_META_GAP_RATIO: Final[float] = 0.05
TITLE_SPACE_AFTER_PT: Final[float] = 14.0


def render_core_01(slide: Slide, payload: Core01Payload, box: BoundingBox) -> None:
    """Render presentation cover slide elements within the target bounding box."""
    inner = box.inset(COVER_PAD, COVER_PAD)
    title_h = clamp_length(TITLE_HEIGHT, max_val=inner.height * MAX_TITLE_HEIGHT_RATIO)
    gap = clamp_length(TITLE_META_GAP, max_val=inner.height * MAX_META_GAP_RATIO)
    title_box, meta_area = inner.split_vertical_top(title_h, gap)
    meta_box = BoundingBox(
        meta_area.left,
        meta_area.top,
        meta_area.width,
        clamp_length(META_HEIGHT, max_val=meta_area.height),
    )

    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        title_box,
        [
            ParagraphSpec(
                payload.title,
                SlideMaster.FONT_PT_COVER_TITLE,
                "primary",
                bold=True,
                space_after_pt=TITLE_SPACE_AFTER_PT,
                max_lines=2,
            ),
            ParagraphSpec(
                payload.subtitle,
                SlideMaster.FONT_PT_COVER_SUB,
                "secondary",
                max_lines=2,
            ),
        ],
    )
    if meta_parts := [p for p in (payload.presenter, payload.date_str) if p]:
        ShapeBuilder.add_styled_textbox(
            slide,
            meta_box,
            ParagraphSpec(
                "  |  ".join(meta_parts),
                SlideMaster.FONT_PT_SUBTITLE,
                "text_muted",
                bold=True,
                max_lines=1,
                is_heading=False,
            ),
        )

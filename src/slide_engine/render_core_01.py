"""Renderer for Cover slide (CORE-01)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.util import Inches
from pydantic import Field

from slide_engine.core_base import BoundingBox, ParagraphSpec, ShapeBuilder, SlideMaster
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

TITLE_BOX = BoundingBox(Inches(1.200), Inches(2.200), Inches(10.933), Inches(2.550))
META_BOX = BoundingBox(Inches(1.200), Inches(4.900), Inches(10.933), Inches(1.200))


def render_core_01(slide: Slide, payload: Core01Payload, box: BoundingBox) -> None:
    """Render presentation cover slide elements."""
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        TITLE_BOX,
        [
            ParagraphSpec(
                payload.title,
                SlideMaster.FONT_PT_COVER_TITLE,
                "primary",
                bold=True,
                space_after_pt=14.0,
            ),
            ParagraphSpec(payload.subtitle, SlideMaster.FONT_PT_COVER_SUB, "secondary"),
        ],
    )
    if meta_parts := [p for p in (payload.presenter, payload.date_str) if p]:
        ShapeBuilder.add_styled_textbox(
            slide,
            META_BOX,
            "  |  ".join(meta_parts),
            font_pt=SlideMaster.FONT_PT_SUBTITLE,
            color_key="text_muted",
            bold=True,
        )

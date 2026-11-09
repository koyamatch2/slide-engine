"""Renderer for 2x2 Matrix slide (CORE-40).

Renders a four-quadrant positioning map with custom X/Y axis labels,
distinct card backgrounds, and category badges.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, SafeText, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class MatrixQuadrant(BasePayload):
    """Quadrant definition for 2x2 Matrix."""

    title: ShortText = Field(description="象限タイトル見出し")
    description: SafeText = Field(description="象限詳細説明文")
    badge: ShortText | None = Field(
        default=None,
        description="象限識別バッジ (P0等)",
        json_schema_extra=dict[str, Any](quota=(6, 4)),
    )


class Core40Payload(BasePayload):
    """Payload for 2x2 Matrix slide (CORE-40)."""

    x_axis_label: ShortText = Field(description="横軸（X軸）評価軸ラベル")
    y_axis_label: ShortText = Field(description="縦軸（Y軸）評価軸ラベル")
    top_left: MatrixQuadrant = Field(
        description="左上象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )
    top_right: MatrixQuadrant = Field(
        description="右上象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )
    bottom_left: MatrixQuadrant = Field(
        description="左下象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )
    bottom_right: MatrixQuadrant = Field(
        description="右下象限データ",
        json_schema_extra=dict[str, Any](rule_group="quadrants"),
    )


_SAMPLE_CORE40: dict[str, Any] = {
    "x_axis_label": "業務定着コスト・移行難易度",
    "y_axis_label": "全社財務インパクト・戦略貢献度",
    "top_left": {
        "title": "重点投資領域",
        "badge": "P1",
        "description": "中長期的な競争優位性を確立するための次世代AIプラットフォーム投資。",
    },
    "top_right": {
        "title": "最優先推進（コア）",
        "badge": "P0",
        "description": "直ちに全社展開し収益拡大を牽引するミッションクリティカル施策。",
    },
    "bottom_left": {
        "title": "段階的縮退・廃止",
        "badge": "P3",
        "description": "保守コストが高止まりしている老朽化オンプレミス資産の計画的廃棄。",
    },
    "bottom_right": {
        "title": "クイックウィン",
        "badge": "P2",
        "description": "既存業務プロセスの自動化により短期で投資回収が可能な改善施策。",
    },
}

_INVALID_SAMPLES_CORE40: list[dict[str, Any]] = [
    {k: v for k, v in _SAMPLE_CORE40.items() if k != "top_left"},  # Missing required 'top_left' field
]

SPEC = TemplateSpec(
    payload_type=Core40Payload,
    supports_split=True,
    description="2x2 Matrix",
    summary_ja="縦軸・横軸ラベル付き4象限ポジショニングマップ",
    sample_payload=_SAMPLE_CORE40,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE40,
)

# Matrix Geometry Constants
AXIS_LABEL_SIZE = Inches(0.350)
AXIS_TOP_OFFSET = Inches(0.080)
QUAD_HEADER_SPACE_PT = 4.0


def _render_quadrant_card(
    slide: Slide,
    quadrant: MatrixQuadrant,
    box: BoundingBox,
) -> None:
    """Render a single quadrant card with title, badge, and description."""
    ShapeBuilder.add_card(
        slide,
        box,
        bg_color=SlideMaster.COLORS["bg_light"],
        border_color=SlideMaster.COLORS["border"],
        border_width_pt=1.0,
    )

    inner_box = box.inset(
        SlideMaster.CARD_PADDING_X,
        SlideMaster.CARD_PADDING_Y,
        max_ratio_x=0.08,
        max_ratio_y=0.08,
    )
    header_text = f"[{quadrant.badge}] {quadrant.title}" if quadrant.badge else quadrant.title
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        inner_box,
        [
            ParagraphSpec(
                text=header_text,
                font_pt=SlideMaster.FONT_PT_CARD_TITLE,
                color_key="primary",
                bold=True,
                space_after_pt=QUAD_HEADER_SPACE_PT,
            ),
            ParagraphSpec(
                text=quadrant.description,
                font_pt=SlideMaster.FONT_PT_BODY,
                color_key="text_dark",
            ),
        ],
    )


def render_core_40(slide: Slide, payload: Core40Payload, box: BoundingBox) -> None:
    """Render 2x2 matrix with axis headers.

    Args:
        slide: Target slide.
        payload: Core40Payload instance.
        box: Content BoundingBox.
    """
    axis_h = clamp_length(AXIS_LABEL_SIZE, max_val=box.height * 0.10)
    axis_box = BoundingBox(box.left, box.top, box.width, axis_h)
    ShapeBuilder.add_styled_textbox(
        slide,
        axis_box,
        f"◀ {payload.x_axis_label}  |  {payload.y_axis_label} ▶",
        font_pt=SlideMaster.FONT_PT_SUBTITLE,
        color_key="secondary",
        bold=True,
        alignment=PP_ALIGN.CENTER,
    )

    gap_x = clamp_length(SlideMaster.GRID_GAP, max_val=box.width * 0.04)
    gap_y = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * 0.04)
    top_offset = clamp_length(AXIS_TOP_OFFSET, max_val=box.height * 0.02)

    quad_top = Length(box.top + axis_h + top_offset)
    quad_area_h = Length(box.height - axis_h - top_offset)
    quad_area = BoundingBox(box.left, quad_top, box.width, quad_area_h)
    grid = quad_area.sub_grid(2, 2, gap_x, gap_y)

    quadrants = [payload.top_left, payload.top_right, payload.bottom_left, payload.bottom_right]
    for quad_data, cell_box in zip(quadrants, grid, strict=True):
        _render_quadrant_card(slide, quad_data, cell_box)

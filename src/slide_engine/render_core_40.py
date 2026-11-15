"""Renderer for 2x2 Matrix slide (CORE-40)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import PP_ALIGN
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


class MatrixQuadrant(BasePayload):
    """Quadrant definition for 2x2 Matrix."""

    title: SafeText = Field(description="象限タイトル見出し")
    description: SafeText = Field(description="象限詳細説明文")
    badge: SafeText | None = Field(
        default=None, description="象限識別バッジ (P0等)", json_schema_extra={"quota": [6, 4]}
    )


class Core40Payload(BasePayload):
    """Payload for 2x2 Matrix slide (CORE-40)."""

    x_axis_label: SafeText = Field(description="横軸（X軸）評価軸ラベル")
    y_axis_label: SafeText = Field(description="縦軸（Y軸）評価軸ラベル")
    top_left: MatrixQuadrant = Field(
        description="左上象限データ", json_schema_extra={"rule_group": "quadrants"}
    )
    top_right: MatrixQuadrant = Field(
        description="右上象限データ", json_schema_extra={"rule_group": "quadrants"}
    )
    bottom_left: MatrixQuadrant = Field(
        description="左下象限データ", json_schema_extra={"rule_group": "quadrants"}
    )
    bottom_right: MatrixQuadrant = Field(
        description="右下象限データ", json_schema_extra={"rule_group": "quadrants"}
    )


_SAMPLE_CORE40: dict[str, Any] = {
    "x_axis_label": "移行難易度",
    "y_axis_label": "戦略貢献度",
    "top_left": {
        "title": "重点投資",
        "badge": "P1",
        "description": "中長期の競争優位性を確立する基盤投資",
    },
    "top_right": {
        "title": "最優先推進",
        "badge": "P0",
        "description": "直ちに全社展開するコア施策",
    },
    "bottom_left": {
        "title": "段階的縮退",
        "badge": "P3",
        "description": "老朽化オンプレミス資産の計画的廃棄",
    },
    "bottom_right": {
        "title": "クイックウィン",
        "badge": "P2",
        "description": "短期で投資回収が可能な改善施策",
    },
}

SPEC = TemplateSpec(
    payload_type=Core40Payload,
    supports_split=False,
    description="2x2 Matrix",
    summary_ja="縦軸・横軸ラベル付き4象限ポジショニングマップ",
    sample_payload=_SAMPLE_CORE40,
)

AXIS_LABEL_SIZE = Inches(0.350)
AXIS_TOP_OFFSET = Inches(0.080)
MAX_GAP_Y_RATIO: Final[float] = 0.04
TITLE_SPACE_AFTER_PT: Final[float] = 4.0


def render_core_40(slide: Slide, payload: Core40Payload, box: BoundingBox) -> None:
    """Render 2x2 matrix with axis headers."""
    axis_box, quad_area = box.split_vertical_top(AXIS_LABEL_SIZE, AXIS_TOP_OFFSET)
    ShapeBuilder.add_styled_textbox(
        slide,
        axis_box,
        ParagraphSpec(
            f"◀ {payload.x_axis_label}  |  {payload.y_axis_label} ▶",
            SlideMaster.FONT_PT_SUBTITLE,
            "secondary",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=1,
            is_heading=False,
        ),
    )

    gap_y = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * MAX_GAP_Y_RATIO)
    quadrants = (payload.top_left, payload.top_right, payload.bottom_left, payload.bottom_right)
    for quad, cell_box in zip(
        quadrants, quad_area.sub_grid(2, 2, SlideMaster.GRID_GAP, gap_y), strict=True
    ):
        header_text = f"[{quad.badge}] {quad.title}" if quad.badge else quad.title
        ShapeBuilder.add_styled_card(
            slide,
            cell_box,
            [
                ParagraphSpec(
                    header_text,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "primary",
                    bold=True,
                    space_after_pt=TITLE_SPACE_AFTER_PT,
                ),
                ParagraphSpec(quad.description, SlideMaster.FONT_PT_BODY, "text_dark"),
            ],
        )

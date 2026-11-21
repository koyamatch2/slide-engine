"""Renderer for 2x2 Matrix slide (CORE-40)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class MatrixQuadrant(BasePayload):
    """Quadrant definition for 2x2 Matrix."""

    title: SafeText = Field(description="象限タイトル見出し")
    points: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=3, description="象限の箇条書きポイント (1〜3点)"
    )
    badge: SafeText | None = Field(
        default=None, description="象限識別バッジ (P0等)", json_schema_extra={"quota": [6, 4]}
    )
    is_highlighted: bool = Field(default=False, description="最重要象限の強調表示フラグ")


class Core40Payload(BasePayload):
    """Payload for 2x2 Matrix slide (CORE-40)."""

    x_axis_label: SafeText = Field(description="横軸（X軸）評価軸ラベル")
    y_axis_label: SafeText = Field(description="縦軸（Y軸）評価軸ラベル")
    top_left: MatrixQuadrant = Field(description="左上象限データ")
    top_right: MatrixQuadrant = Field(description="右上象限データ")
    bottom_left: MatrixQuadrant = Field(description="左下象限データ")
    bottom_right: MatrixQuadrant = Field(description="右下象限データ")


_SAMPLE_CORE40: dict[str, Any] = {
    "x_axis_label": "実現容易性",
    "y_axis_label": "戦略貢献度",
    "top_left": {
        "title": "重点投資",
        "badge": "P1",
        "points": [
            "基盤投資：中長期の競争優位性を確立する基盤構築",
            "データ統合：全社共通データモデルの段階的整備",
            "人材育成：専門人材の採用と育成ロードマップ策定",
        ],
    },
    "top_right": {
        "title": "最優先推進",
        "badge": "P0",
        "points": [
            "全社展開：直ちに実行するコア施策の推進",
            "リアルタイム化：主要業務KPIの即時可視化",
            "リードタイム半減：意思決定の50%短縮達成",
        ],
        "is_highlighted": True,
    },
    "bottom_left": {
        "title": "段階的縮退",
        "badge": "P3",
        "points": [
            "資産廃棄：老朽化オンプレミス資産の計画的整理",
            "保守費圧縮：重複機能の統廃合によるコスト削減",
            "バッチ移行：レガシー処理の順次停止・刷新",
        ],
    },
    "bottom_right": {
        "title": "クイックウィン",
        "badge": "P2",
        "points": [
            "短期回収：即効性の高い業務改善施策の着手",
            "自動化試行：定型レポート作成のパイロット導入",
            "ライセンス最適化：既存BIツールの権限見直し",
        ],
    },
}

_EXTRA_COMPACT_CORE40: dict[str, Any] = {
    "x_axis_label": _SAMPLE_CORE40["x_axis_label"],
    "y_axis_label": _SAMPLE_CORE40["y_axis_label"],
    **{
        quad_key: {**_SAMPLE_CORE40[quad_key], "points": _SAMPLE_CORE40[quad_key]["points"][:2]}
        for quad_key in ("top_left", "top_right", "bottom_left", "bottom_right")
    },
}

SPEC = TemplateSpec(
    payload_type=Core40Payload,
    supports_split=False,
    description="2x2 Matrix",
    summary_ja="縦軸・横軸ラベル付き4象限ポジショニングマップ (各象限1〜3点箇条書き)",
    sample_payload=_SAMPLE_CORE40,
    extra_sample_payloads=[_EXTRA_COMPACT_CORE40],
)

Y_AXIS_WIDTH: Final[Length] = Inches(1.000)
Y_CAP_HEIGHT: Final[Length] = Inches(0.320)
X_AXIS_HEIGHT: Final[Length] = Inches(0.400)
AXIS_GAP: Final[Length] = Inches(0.100)
AXIS_LINE_THICKNESS: Final[Length] = Inches(0.025)
AXIS_LINE_GAP: Final[Length] = Inches(0.060)
Y_AXIS_MAX_LINES: Final[int] = 3
QUADRANT_STYLES: Final[Mapping[bool, CardStyle]] = MappingProxyType(
    {
        True: CardStyle(
            border_color="accent",
            border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
            header_bg="accent",
        ),
        False: CardStyle(),
    }
)


def render_core_40(slide: Slide, payload: Core40Payload, box: BoundingBox) -> None:
    """Render 2x2 matrix with separated Y/X axes and headed quadrant cards."""
    y_axis_col, right_col = box.split_horizontal_left(Y_AXIS_WIDTH, AXIS_GAP)
    quad_area, x_axis_area = right_col.split_vertical_bottom(X_AXIS_HEIGHT, AXIS_GAP)

    y_area = BoundingBox(y_axis_col.left, quad_area.top, y_axis_col.width, quad_area.height)
    y_label_w = Length(int(y_area.width - AXIS_LINE_THICKNESS - AXIS_LINE_GAP))
    y_label_box, y_line_box = y_area.split_horizontal_left(y_label_w, AXIS_LINE_GAP)
    ShapeBuilder.add_rect(slide, y_line_box, "secondary")
    y_top_cap, y_rest = y_label_box.split_vertical_top(Y_CAP_HEIGHT, Length(0))
    y_mid_box, y_bot_cap = y_rest.split_vertical_bottom(Y_CAP_HEIGHT, Length(0))
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        y_top_cap,
        [
            ParagraphSpec(
                "▲ 高",
                SlideMaster.FONT_PT_SUBTITLE,
                "secondary",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                is_heading=True,
            )
        ],
        vertical_anchor=MSO_ANCHOR.TOP,
    )
    ShapeBuilder.add_styled_textbox(
        slide,
        y_mid_box,
        ParagraphSpec(
            payload.y_axis_label,
            SlideMaster.FONT_PT_SUBTITLE,
            "secondary",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=Y_AXIS_MAX_LINES,
        ),
    )
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        y_bot_cap,
        [
            ParagraphSpec(
                "▼ 低",
                SlideMaster.FONT_PT_SUBTITLE,
                "secondary",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                is_heading=True,
            )
        ],
        vertical_anchor=MSO_ANCHOR.BOTTOM,
    )

    x_line_box, x_label_box = x_axis_area.split_vertical_top(AXIS_LINE_THICKNESS, AXIS_LINE_GAP)
    ShapeBuilder.add_rect(slide, x_line_box, "secondary")
    ShapeBuilder.add_styled_textbox(
        slide,
        x_label_box,
        ParagraphSpec(
            f"低 ◀  {payload.x_axis_label}  ▶ 高",
            SlideMaster.FONT_PT_SUBTITLE,
            "secondary",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=1,
        ),
    )

    gap_y = clamp_length(
        SlideMaster.GRID_GAP, max_val=quad_area.height * SlideMaster.MAX_GAP_Y_RATIO
    )
    quadrants = (payload.top_left, payload.top_right, payload.bottom_left, payload.bottom_right)
    for quad, cell_box in zip(
        quadrants, quad_area.sub_grid(2, 2, SlideMaster.GRID_GAP, gap_y), strict=True
    ):
        header_text = f"[{quad.badge}] {quad.title}" if quad.badge else quad.title
        last_idx = len(quad.points) - 1
        ShapeBuilder.add_headed_card(
            slide,
            cell_box,
            [
                ParagraphSpec(
                    header_text,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "text_light",
                    bold=True,
                    is_heading=True,
                ),
            ],
            [
                ParagraphSpec(
                    f"•  {pt}",
                    SlideMaster.FONT_PT_BODY,
                    "text_dark",
                    bold_lead_in=True,
                    space_after_pt=None if idx == last_idx else SlideMaster.SPACE_AFTER_BODY_PT,
                    hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
                )
                for idx, pt in enumerate(quad.points)
            ],
            style=QUADRANT_STYLES[quad.is_highlighted],
        )

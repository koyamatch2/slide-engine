"""Renderer for 2x2 Matrix slide (CORE-40)."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, model_validator

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    build_bullet_specs,
    clamp_length,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide

MAX_HIGHLIGHTED_QUADRANTS: Final[int] = 1


class MatrixQuadrant(BasePayload):
    """Quadrant definition for 2x2 Matrix."""

    title: SafeText = Field(description="象限タイトル見出し")
    points: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=3, description="象限の箇条書きポイント (1〜3点)"
    )
    badge: SafeText | None = Field(
        default=None,
        description="象限識別バッジ (P0等・設定する場合は全4象限で統一必須)",
        json_schema_extra={"quota": [6, 4]},
    )
    is_highlighted: bool = Field(
        default=False,
        description="最重要象限の強調表示フラグ (1スライド内で最大1象限のみTrue許容)",
    )


class Core40Payload(BasePayload):
    """Payload for 2x2 Matrix slide (CORE-40)."""

    x_axis_label: SafeText = Field(
        description="横軸（X軸）評価軸ラベル",
        json_schema_extra={"quota": [20, 18]},
    )
    x_axis_low: SafeText = Field(
        default="低",
        description="横軸（X軸）左端の極性ラベル (例: 低, 短期, 守り)",
        json_schema_extra={"quota": [6, 5]},
    )
    x_axis_high: SafeText = Field(
        default="高",
        description="横軸（X軸）右端の極性ラベル (例: 高, 中長期, 攻め)",
        json_schema_extra={"quota": [6, 5]},
    )
    y_axis_label: SafeText = Field(
        description="縦軸（Y軸）評価軸ラベル",
        json_schema_extra={"quota": [20, 18]},
    )
    y_axis_low: SafeText = Field(
        default="低",
        description="縦軸（Y軸）下端の極性ラベル (例: 低, 短期, 守り)",
        json_schema_extra={"quota": [6, 5]},
    )
    y_axis_high: SafeText = Field(
        default="高",
        description="縦軸（Y軸）上端の極性ラベル (例: 高, 中長期, 攻め)",
        json_schema_extra={"quota": [6, 5]},
    )
    top_left: MatrixQuadrant = Field(description="左上象限データ")
    top_right: MatrixQuadrant = Field(description="右上象限データ")
    bottom_left: MatrixQuadrant = Field(description="左下象限データ")
    bottom_right: MatrixQuadrant = Field(description="右下象限データ")

    @model_validator(mode="after")
    def validate_matrix_integrity(self) -> Self:
        """Enforce single-quadrant highlight cap and all-or-nothing badge consistency."""
        quadrants = (self.top_left, self.top_right, self.bottom_left, self.bottom_right)
        highlight_count = sum(1 for q in quadrants if q.is_highlighted)
        if highlight_count > MAX_HIGHLIGHTED_QUADRANTS:
            raise ValueError(
                f"Only up to {MAX_HIGHLIGHTED_QUADRANTS} quadrant can be highlighted, "
                f"found {highlight_count}."
            )
        badge_flags = {q.badge is not None for q in quadrants}
        if len(badge_flags) > 1:
            raise ValueError(
                "Quadrant 'badge' must be either present on all 4 quadrants or omitted on all 4."
            )
        return self


_SAMPLE_CORE40: dict[str, Any] = {
    "x_axis_label": "実現容易性",
    "x_axis_low": "低",
    "x_axis_high": "高",
    "y_axis_label": "戦略貢献度",
    "y_axis_low": "低",
    "y_axis_high": "高",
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
            "業務標準化：意思決定プロセスの統一",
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

SPEC = TemplateSpec(
    payload_type=Core40Payload,
    supports_split=False,
    description="2x2 Matrix",
    summary_ja="縦軸・横軸（両極ラベル可変）付き4象限マトリクス (各象限1〜3点箇条書き・強調は最大1象限)",
    sample_payload=_SAMPLE_CORE40,
)

Y_AXIS_WIDTH: Final[Length] = Inches(1.180)
Y_CAP_HEIGHT: Final[Length] = Inches(0.320)
X_AXIS_HEIGHT: Final[Length] = Inches(0.400)
AXIS_GAP: Final[Length] = Inches(0.100)
AXIS_LINE_THICKNESS: Final[Length] = Inches(0.025)
AXIS_LINE_GAP: Final[Length] = Inches(0.060)
X_POLARITY_RATIO: Final[float] = 0.20
Y_AXIS_MAX_LINES: Final[int] = 3
HEADER_PAD_Y: Final[Length] = Inches(0.050)


@dataclass(frozen=True, slots=True)
class _QuadrantStyle:
    """Visual style tokens for standard vs. highlighted matrix quadrant cards."""

    header_style: CardStyle
    body_style: CardStyle
    header_text_color: ColorKey


QUADRANT_STYLES: Final[Mapping[bool, _QuadrantStyle]] = MappingProxyType(
    {
        True: _QuadrantStyle(
            header_style=CardStyle(
                bg_color="accent",
                border_color="accent",
                border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=SlideMaster.CARD_PADDING_X,
                pad_y=HEADER_PAD_Y,
            ),
            body_style=CardStyle(
                bg_color="bg_white",
                border_color="accent",
                border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
            ),
            header_text_color="text_light",
        ),
        False: _QuadrantStyle(
            header_style=CardStyle(
                bg_color="bg_light",
                border_color="border",
                border_width_pt=SlideMaster.BORDER_WIDTH_THIN_PT,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=SlideMaster.CARD_PADDING_X,
                pad_y=HEADER_PAD_Y,
            ),
            body_style=CardStyle(
                bg_color="bg_white",
                border_color="border",
                border_width_pt=SlideMaster.BORDER_WIDTH_THIN_PT,
            ),
            header_text_color="primary",
        ),
    }
)


def _render_y_axis(
    slide: Slide, payload: Core40Payload, y_area: BoundingBox, line_bottom: Length
) -> Length:
    """Render vertical axis line extending to L-junction and right-aligned axis/polarity labels."""
    y_label_w = Length(int(y_area.width - AXIS_LINE_THICKNESS - AXIS_LINE_GAP))
    y_label_box, y_line_col = y_area.split_horizontal_left(y_label_w, AXIS_LINE_GAP)
    y_line_box = BoundingBox(
        y_line_col.left,
        y_line_col.top,
        y_line_col.width,
        Length(int(line_bottom - y_line_col.top)),
    )
    ShapeBuilder.add_rect(slide, y_line_box, "secondary")

    y_top_cap, y_rest = y_label_box.split_vertical_top(Y_CAP_HEIGHT, Length(0))
    y_mid_box, y_bot_cap = y_rest.split_vertical_bottom(Y_CAP_HEIGHT, Length(0))
    y_items: tuple[tuple[BoundingBox, str, MSO_ANCHOR, int | None], ...] = (
        (y_top_cap, payload.y_axis_high, MSO_ANCHOR.TOP, None),
        (y_mid_box, payload.y_axis_label, MSO_ANCHOR.MIDDLE, Y_AXIS_MAX_LINES),
        (y_bot_cap, payload.y_axis_low, MSO_ANCHOR.BOTTOM, None),
    )
    for box, text, anchor, max_lines in y_items:
        ShapeBuilder.add_styled_paragraph_stack(
            slide,
            box,
            (
                ParagraphSpec(
                    text,
                    SlideMaster.FONT_PT_LABEL,
                    "secondary",
                    bold=True,
                    alignment=PP_ALIGN.RIGHT,
                    max_lines=max_lines,
                    is_heading=True,
                ),
            ),
            vertical_anchor=anchor,
        )
    return y_line_box.right


def _render_x_axis(
    slide: Slide, payload: Core40Payload, x_axis_area: BoundingBox, line_left: Length
) -> None:
    """Render horizontal axis line connected to Y-axis and 3-part axis/polarity labels."""
    x_line_band, x_label_box = x_axis_area.split_vertical_top(AXIS_LINE_THICKNESS, AXIS_LINE_GAP)
    x_line_box = BoundingBox(
        line_left,
        x_line_band.top,
        Length(int(x_axis_area.right - line_left)),
        AXIS_LINE_THICKNESS,
    )
    ShapeBuilder.add_rect(slide, x_line_box, "secondary")

    side_w = Length(int(x_label_box.width * X_POLARITY_RATIO))
    x_low_box, x_rest = x_label_box.split_horizontal_left(side_w, AXIS_GAP)
    x_mid_w = Length(int(x_rest.width - side_w - AXIS_GAP))
    x_mid_box, x_high_box = x_rest.split_horizontal_left(x_mid_w, AXIS_GAP)
    x_items: tuple[tuple[BoundingBox, str, PP_ALIGN], ...] = (
        (x_low_box, payload.x_axis_low, PP_ALIGN.LEFT),
        (x_mid_box, payload.x_axis_label, PP_ALIGN.CENTER),
        (x_high_box, payload.x_axis_high, PP_ALIGN.RIGHT),
    )
    for box, text, align in x_items:
        ShapeBuilder.add_styled_textbox(
            slide,
            box,
            ParagraphSpec(
                text,
                SlideMaster.FONT_PT_LABEL,
                "secondary",
                bold=True,
                alignment=align,
                is_heading=True,
            ),
        )


def _render_quadrant(slide: Slide, quad: MatrixQuadrant, cell_box: BoundingBox) -> None:
    """Render a single matrix quadrant card with symmetrical header and top-aligned body."""
    q_style = QUADRANT_STYLES[quad.is_highlighted]
    header_box, body_box = cell_box.split_vertical_top(SlideMaster.HEADER_BAND_HEIGHT, Length(0))
    header_text = f"【{quad.badge}】{quad.title}" if quad.badge else quad.title
    ShapeBuilder.add_styled_card(
        slide,
        header_box,
        (
            ParagraphSpec(
                header_text,
                SlideMaster.FONT_PT_CARD_TITLE,
                q_style.header_text_color,
                bold=True,
                is_heading=True,
            ),
        ),
        style=q_style.header_style,
    )
    ShapeBuilder.add_styled_card(
        slide,
        body_box,
        build_bullet_specs(quad.points),
        style=q_style.body_style,
    )


def render_core_40(slide: Slide, payload: Core40Payload, box: BoundingBox) -> None:
    """Render 2x2 matrix with L-joined Y/X axes and contrast-layered quadrant cards."""
    y_axis_col, right_col = box.split_horizontal_left(Y_AXIS_WIDTH, AXIS_GAP)
    quad_area, x_axis_area = right_col.split_vertical_bottom(X_AXIS_HEIGHT, AXIS_GAP)

    y_area = BoundingBox(y_axis_col.left, quad_area.top, y_axis_col.width, quad_area.height)
    x_line_bottom = Length(int(x_axis_area.top + AXIS_LINE_THICKNESS))
    junction_x = _render_y_axis(slide, payload, y_area, x_line_bottom)
    _render_x_axis(slide, payload, x_axis_area, junction_x)

    gap_y = clamp_length(
        SlideMaster.GRID_GAP, max_val=quad_area.height * SlideMaster.MAX_GAP_Y_RATIO
    )
    quadrants = (payload.top_left, payload.top_right, payload.bottom_left, payload.bottom_right)
    for quad, cell_box in zip(
        quadrants, quad_area.sub_grid(2, 2, SlideMaster.GRID_GAP, gap_y), strict=True
    ):
        _render_quadrant(slide, quad, cell_box)

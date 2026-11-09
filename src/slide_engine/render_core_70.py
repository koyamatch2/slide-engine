"""Renderer for Comparison slide (CORE-70).

Renders two contrasting columns (Before/After, Pros/Cons, Current/Target)
with distinct headers, bullets, and optional highlight accents. Automatically
switches to vertical top/bottom stacking inside narrow split panes.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, SafeText, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ComparisonColumn(BasePayload):
    """Column definition for Comparison slide."""

    header: ShortText = Field(description="比較列メイン見出し")
    sub_header: ShortText | None = Field(default=None, description="比較列サブ見出し")
    points: list[SafeText] = Field(
        min_length=1,
        max_length=6,
        description="箇条書きポイント文",
    )
    is_highlighted: bool = Field(default=False, description="強調表示フラグ")


class Core70Payload(BasePayload):
    """Payload for Comparison / Before-After slide (CORE-70)."""

    left_column: ComparisonColumn = Field(
        description="比較左列データ",
        json_schema_extra=dict[str, Any](rule_group="column"),
    )
    right_column: ComparisonColumn = Field(
        description="比較右列データ",
        json_schema_extra=dict[str, Any](rule_group="column"),
    )


_SAMPLE_CORE70: dict[str, Any] = {
    "left_column": {
        "header": "現状課題 (As-Is)",
        "sub_header": "サイロ化された個別最適システム",
        "points": [f"部門間でのデータ連携が手動バッチに依存し遅延が発生 (課題{i})" for i in range(1, 5)],
        "is_highlighted": False,
    },
    "right_column": {
        "header": "理想姿 (To-Be)",
        "sub_header": "イベント駆動型リアルタイム統合基盤",
        "points": [f"ゼロトラストセキュリティ下での全社リアルタイムAPI連携の実現 (施策{i})" for i in range(1, 5)],
        "is_highlighted": True,
    },
}

_SAMPLE_CORE70_SPLIT: dict[str, Any] = {
    "left_column": {
        "header": "現状課題 (As-Is)",
        "sub_header": "サイロ化された個別最適",
        "points": [f"部門間データ連携が手動バッチに依存 (課題{i})" for i in range(1, 7)],
        "is_highlighted": False,
    },
    "right_column": {
        "header": "理想姿 (To-Be)",
        "sub_header": "リアルタイム統合基盤",
        "points": [f"全社リアルタイムAPI連携の実現 (施策{i})" for i in range(1, 7)],
        "is_highlighted": True,
    },
}

_INVALID_SAMPLES_CORE70: list[dict[str, Any]] = [
    {
        "left_column": {"header": "H", "points": []},  # Violates min_length=1
        "right_column": {"header": "H", "points": ["P"]},
    },
    {
        "left_column": {
            "header": "H",
            "points": [f"P{i}" for i in range(1, 8)],
        },  # Violates max_length=6
        "right_column": {"header": "H", "points": ["P"]},
    },
]

SPEC = TemplateSpec(
    payload_type=Core70Payload,
    supports_split=True,
    description="Comparison Box",
    summary_ja="Before/After・As-Is/To-Be 比較ボックス (各列1〜6ポイント)",
    sample_payload=_SAMPLE_CORE70,
    split_sample_payload=_SAMPLE_CORE70_SPLIT,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE70,
)

MIN_SIDE_BY_SIDE_WIDTH = Inches(4.200)


def _render_comparison_column(
    slide: Slide,
    column: ComparisonColumn,
    box: BoundingBox,
) -> None:
    """Render a single comparison column card with uniform typography."""
    bg_color = (
        SlideMaster.COLORS["bg_white"]
        if column.is_highlighted
        else SlideMaster.COLORS["bg_light"]
    )
    border_color = (
        SlideMaster.COLORS["accent"]
        if column.is_highlighted
        else SlideMaster.COLORS["border"]
    )
    border_width = 1.5 if column.is_highlighted else 1.0

    ShapeBuilder.add_card(
        slide,
        box,
        bg_color=bg_color,
        border_color=border_color,
        border_width_pt=border_width,
    )

    inner_box = box.inset(
        SlideMaster.CARD_PADDING_X,
        SlideMaster.CARD_PADDING_Y,
        max_ratio_x=0.08,
        max_ratio_y=0.08,
    )
    header_col_key: ColorKey = "accent" if column.is_highlighted else "primary"

    specs: list[ParagraphSpec] = [
        ParagraphSpec(
            text=column.header,
            font_pt=SlideMaster.FONT_PT_CARD_TITLE,
            color_key=header_col_key,
            bold=True,
            space_after_pt=2.0 if column.sub_header else 4.0,
        ),
    ]

    if column.sub_header:
        specs.append(
            ParagraphSpec(
                text=column.sub_header,
                font_pt=SlideMaster.FONT_PT_SUBTITLE,
                color_key="text_muted",
                bold=True,
                space_after_pt=4.0,
            )
        )

    for idx, point in enumerate(column.points):
        is_last = idx == len(column.points) - 1
        specs.append(
            ParagraphSpec(
                text=f"•  {point}",
                font_pt=SlideMaster.FONT_PT_BODY,
                color_key="text_dark",
                space_after_pt=None if is_last else 3.0,
            )
        )

    ShapeBuilder.add_styled_paragraph_stack(slide, inner_box, specs)


def render_core_70(slide: Slide, payload: Core70Payload, box: BoundingBox) -> None:
    """Render dual-column or vertically stacked comparison boxes.

    Args:
        slide: Target slide.
        payload: Core70Payload instance.
        box: Content BoundingBox.
    """
    gap = clamp_length(SlideMaster.GRID_GAP, max_val=min(box.width, box.height) * 0.05)
    if box.width >= MIN_SIDE_BY_SIDE_WIDTH:
        col_width = Length(int((box.width - gap) / 2))
        first_box = BoundingBox(box.left, box.top, col_width, box.height)
        second_box = BoundingBox(
            Length(box.left + col_width + gap), box.top, col_width, box.height
        )
    else:
        row_height = Length(int((box.height - gap) / 2))
        first_box = BoundingBox(box.left, box.top, box.width, row_height)
        second_box = BoundingBox(
            box.left, Length(box.top + row_height + gap), box.width, row_height
        )

    _render_comparison_column(slide, payload.left_column, first_box)
    _render_comparison_column(slide, payload.right_column, second_box)

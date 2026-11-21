"""Renderer for Comparison slide (CORE-70)."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import replace
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Literal

from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ComparisonColumn(BasePayload):
    """Column definition for Comparison slide."""

    header: SafeText = Field(
        description="比較列メイン見出し", json_schema_extra={"quota": [28, 25]}
    )
    sub_header: SafeText | None = Field(
        default=None,
        description="比較列サブ見出し",
        json_schema_extra={"quota": [36, 32]},
    )
    points: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=5, description="箇条書きポイント文"
    )
    is_highlighted: bool = Field(default=False, description="強調表示フラグ")


class Core70Payload(BasePayload):
    """Payload for Comparison / Before-After slide (CORE-70)."""

    left_column: ComparisonColumn = Field(description="比較左列データ")
    right_column: ComparisonColumn = Field(description="比較右列データ")
    show_transition_arrow: bool = Field(
        default=True,
        description="中央の遷移矢印を表示するか (Falseで中立な案A vs 案B比較)",
    )


def _comparison_sample(num_points: int) -> dict[str, Any]:
    return {
        "left_column": {
            "header": "現状課題 (As-Is)",
            "sub_header": "サイロ化された個別最適",
            "points": [
                f"手動バッチ依存によるデータ連携遅延 (課題{i})" for i in range(1, num_points + 1)
            ],
            "is_highlighted": False,
        },
        "right_column": {
            "header": "理想姿 (To-Be)",
            "sub_header": "リアルタイム統合基盤",
            "points": [
                f"全社リアルタイムAPI連携の実現 (施策{i})" for i in range(1, num_points + 1)
            ],
            "is_highlighted": True,
        },
    }


SPEC = TemplateSpec(
    payload_type=Core70Payload,
    description="Comparison Box",
    summary_ja="Before/After・As-Is/To-Be 比較ボックス (各列1〜5ポイント)",
    sample_payload=_comparison_sample(5),
    extra_sample_payloads=[
        _comparison_sample(3),
        {**_comparison_sample(3), "show_transition_arrow": False},
    ],
)

MIN_SIDE_BY_SIDE_WIDTH: Final[Length] = Inches(7.500)
WIDE_ARROW_GAP: Final[Length] = Inches(0.360)
STACKED_ARROW_GAP: Final[Length] = Inches(0.240)
WIDE_HEADER_HEIGHT: Final[Length] = Inches(0.420)
STACKED_HEADER_HEIGHT: Final[Length] = Inches(0.380)
WIDE_ARROW_W: Final[Length] = Inches(0.200)
WIDE_ARROW_H: Final[Length] = Inches(0.340)
STACKED_ARROW_W: Final[Length] = Inches(0.320)
STACKED_ARROW_H: Final[Length] = Inches(0.140)

COLUMN_STYLES: Final[Mapping[bool, CardStyle]] = MappingProxyType(
    {
        True: CardStyle(
            border_color="accent",
            border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
            header_bg="accent",
        ),
        False: CardStyle(header_bg="secondary"),
    }
)


def render_core_70(slide: Slide, payload: Core70Payload, box: BoundingBox) -> None:
    """Render headed comparison boxes with a directional transition arrow."""
    columns = (payload.left_column, payload.right_column)
    is_wide = box.width >= MIN_SIDE_BY_SIDE_WIDTH
    hdr_h = WIDE_HEADER_HEIGHT if is_wide else STACKED_HEADER_HEIGHT
    bullet_gap = SlideMaster.SPACE_AFTER_BODY_PT if is_wide else None
    direction: Literal["right", "down"]
    if is_wide:
        grid = box.sub_grid(1, 2, WIDE_ARROW_GAP)
        arrow_x = int(grid[0].right + (WIDE_ARROW_GAP - WIDE_ARROW_W) / 2)
        arrow_y = int(box.top + (box.height - WIDE_ARROW_H) / 2)
        arrow_w, arrow_h, direction = WIDE_ARROW_W, WIDE_ARROW_H, "right"
    else:
        grid = box.sub_grid(2, 1, Inches(0), STACKED_ARROW_GAP)
        arrow_x = int(box.left + (box.width - STACKED_ARROW_W) / 2)
        arrow_y = int(grid[0].bottom + (STACKED_ARROW_GAP - STACKED_ARROW_H) / 2)
        arrow_w, arrow_h, direction = STACKED_ARROW_W, STACKED_ARROW_H, "down"
    arrow_box = BoundingBox(Length(arrow_x), Length(arrow_y), arrow_w, arrow_h)
    if payload.show_transition_arrow:
        ShapeBuilder.add_arrow(slide, arrow_box, "accent", direction=direction)

    for col, col_box in zip(columns, grid, strict=True):
        last_idx = len(col.points) - 1
        style = replace(COLUMN_STYLES[col.is_highlighted], header_height=hdr_h)
        ShapeBuilder.add_headed_card(
            slide,
            col_box,
            [
                ParagraphSpec(
                    col.header,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "text_light",
                    bold=True,
                    is_heading=True,
                ),
            ],
            [
                ParagraphSpec(
                    col.sub_header,
                    SlideMaster.FONT_PT_SUBTITLE,
                    style.header_bg,
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                    is_heading=True,
                ),
                *[
                    ParagraphSpec(
                        f"•  {pt}",
                        SlideMaster.FONT_PT_BODY,
                        "text_dark",
                        space_after_pt=None if idx == last_idx else bullet_gap,
                        hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
                    )
                    for idx, pt in enumerate(col.points)
                ],
            ],
            style=style,
        )

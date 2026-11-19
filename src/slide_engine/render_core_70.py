"""Renderer for Comparison slide (CORE-70)."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final

from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import BoundingBox, ColorKey, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ComparisonColumn(BasePayload):
    """Column definition for Comparison slide."""

    header: SafeText = Field(description="比較列メイン見出し")
    sub_header: SafeText | None = Field(default=None, description="比較列サブ見出し")
    points: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=6, description="箇条書きポイント文"
    )
    is_highlighted: bool = Field(default=False, description="強調表示フラグ")


class Core70Payload(BasePayload):
    """Payload for Comparison / Before-After slide (CORE-70)."""

    left_column: ComparisonColumn = Field(
        description="比較左列データ", json_schema_extra={"rule_group": "column"}
    )
    right_column: ComparisonColumn = Field(
        description="比較右列データ", json_schema_extra={"rule_group": "column"}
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
    summary_ja="Before/After・As-Is/To-Be 比較ボックス (各列1〜6ポイント)",
    sample_payload=_comparison_sample(4),
    secondary_sample_payload=_comparison_sample(6),
)

MIN_SIDE_BY_SIDE_WIDTH: Final[Length] = Inches(6.000)


@dataclass(frozen=True, slots=True)
class _ColumnStyle:
    """Cohesive color and border styling for highlighted vs. standard comparison columns."""

    header_color: ColorKey
    bg_color: ColorKey
    border_color: ColorKey
    border_width_pt: float


COLUMN_STYLES: Final[Mapping[bool, _ColumnStyle]] = MappingProxyType(
    {
        True: _ColumnStyle("accent", "bg_white", "accent", SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT),
        False: _ColumnStyle("primary", "bg_light", "border", SlideMaster.BORDER_WIDTH_DEFAULT_PT),
    }
)


def render_core_70(slide: Slide, payload: Core70Payload, box: BoundingBox) -> None:
    """Render side-by-side comparison boxes or stack vertically inside narrow split panes."""
    columns = (payload.left_column, payload.right_column)
    is_wide = box.width >= MIN_SIDE_BY_SIDE_WIDTH
    rows, cols = (1, 2) if is_wide else (2, 1)
    grid = box.sub_grid(rows, cols, SlideMaster.GRID_GAP)
    for col, col_box in zip(columns, grid, strict=True):
        last_idx = len(col.points) - 1
        style = COLUMN_STYLES[col.is_highlighted]
        ShapeBuilder.add_styled_card(
            slide,
            col_box,
            [
                ParagraphSpec(
                    col.header,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    style.header_color,
                    bold=True,
                    space_after_pt=(
                        SlideMaster.SPACE_AFTER_COMPACT_PT
                        if col.sub_header
                        else SlideMaster.SPACE_AFTER_TITLE_PT
                    ),
                    is_heading=True,
                ),
                ParagraphSpec(
                    col.sub_header,
                    SlideMaster.FONT_PT_SUBTITLE,
                    "text_muted",
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                    is_heading=True,
                ),
                *[
                    ParagraphSpec(
                        f"•  {pt}",
                        SlideMaster.FONT_PT_BODY,
                        "text_dark",
                        space_after_pt=None if idx == last_idx else SlideMaster.SPACE_AFTER_BODY_PT,
                        hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
                    )
                    for idx, pt in enumerate(col.points)
                ],
            ],
            bg_color=style.bg_color,
            border_color=style.border_color,
            border_width_pt=style.border_width_pt,
        )

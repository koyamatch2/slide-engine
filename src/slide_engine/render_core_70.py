"""Renderer for Comparison slide (CORE-70)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final

from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import BoundingBox, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ComparisonColumn(BasePayload):
    """Column definition for Comparison slide."""

    header: SafeText = Field(description="比較列メイン見出し")
    sub_header: SafeText | None = Field(default=None, description="比較列サブ見出し")
    points: list[SafeText] = Field(min_length=1, max_length=6, description="箇条書きポイント文")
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
HEADER_SPACE_AFTER_PT: Final[float] = 4.0
SUB_HEADER_SPACE_AFTER_PT: Final[float] = 2.0
POINT_SPACE_AFTER_PT: Final[float] = 3.0
HIGHLIGHT_BORDER_WIDTH_PT: Final[float] = 1.5
DEFAULT_BORDER_WIDTH_PT: Final[float] = 1.0


def render_core_70(slide: Slide, payload: Core70Payload, box: BoundingBox) -> None:
    """Render side-by-side comparison boxes or stack vertically inside narrow split panes."""
    columns = (payload.left_column, payload.right_column)
    is_wide = box.width >= MIN_SIDE_BY_SIDE_WIDTH
    grid = box.sub_grid(1 if is_wide else 2, 2 if is_wide else 1, SlideMaster.GRID_GAP)
    for col, col_box in zip(columns, grid, strict=True):
        last_idx = len(col.points) - 1
        ShapeBuilder.add_styled_card(
            slide,
            col_box,
            [
                ParagraphSpec(
                    col.header,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "accent" if col.is_highlighted else "primary",
                    bold=True,
                    space_after_pt=(
                        SUB_HEADER_SPACE_AFTER_PT if col.sub_header else HEADER_SPACE_AFTER_PT
                    ),
                ),
                ParagraphSpec(
                    col.sub_header,
                    SlideMaster.FONT_PT_SUBTITLE,
                    "text_muted",
                    bold=True,
                    space_after_pt=HEADER_SPACE_AFTER_PT,
                ),
                *[
                    ParagraphSpec(
                        f"•  {pt}",
                        SlideMaster.FONT_PT_BODY,
                        "text_dark",
                        space_after_pt=None if idx == last_idx else POINT_SPACE_AFTER_PT,
                        hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
                    )
                    for idx, pt in enumerate(col.points)
                ],
            ],
            bg_color="bg_white" if col.is_highlighted else "bg_light",
            border_color="accent" if col.is_highlighted else "border",
            border_width_pt=(
                HIGHLIGHT_BORDER_WIDTH_PT if col.is_highlighted else DEFAULT_BORDER_WIDTH_PT
            ),
        )

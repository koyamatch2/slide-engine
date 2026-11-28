"""Renderer for Structured Takeaways slide (CORE-90)."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import MSO_ANCHOR
from pptx.util import Length
from pydantic import Field, model_validator

from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableBorderSpec,
    TableCell,
    TableCellStyle,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, StrictModel, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide

MAX_POINTS_PER_BLOCK: Final[int] = 2
MAX_HIGHLIGHTED_BLOCKS: Final[int] = 1


class TakeawayBlock(StrictModel):
    """Single structured key message block with heading and bullet points."""

    heading: SafeText = Field(description="論点・示唆のブロック見出し")
    points: ImmutableSeq[SafeText] = Field(
        min_length=1,
        max_length=MAX_POINTS_PER_BLOCK,
        description="根拠・補足ポイント (1〜2点・ボールドリードイン適用)",
    )
    is_highlighted: bool = Field(
        default=False,
        description="最重要示唆の強調表示フラグ (1スライド最大1件)",
    )


class Core90Payload(BasePayload):
    """Payload for Structured Takeaways slide (CORE-90)."""

    blocks: ImmutableSeq[TakeawayBlock] = Field(
        min_length=2, max_length=3, description="構造化キーメッセージブロック (2〜3項目)"
    )

    @model_validator(mode="after")
    def validate_block_highlights(self) -> Self:
        """Ensure at most one takeaway block is highlighted per slide."""
        highlight_count = sum(1 for b in self.blocks if b.is_highlighted)
        if highlight_count > MAX_HIGHLIGHTED_BLOCKS:
            raise ValueError(
                f"Only up to {MAX_HIGHLIGHTED_BLOCKS} block can be highlighted, "
                f"found {highlight_count}."
            )
        return self


_SAMPLE_BLOCKS: Final[tuple[dict[str, Any], ...]] = (
    {
        "heading": "構造課題の特定とボトルネック解消",
        "points": [
            "連携遅延：部門間のデータ分断が意思決定を平均3週間遅延",
            "二重入力：手作業集計に月間1,200時間以上の工数を消費",
        ],
        "is_highlighted": True,
    },
    {
        "heading": "データ基盤統合による意思決定迅速化",
        "points": [
            "即時可視化：全社共通KPI基盤により経営判断を即日化",
            "統制強化：権限管理とデータ定義の一元化で監査対応を効率化",
        ],
        "is_highlighted": False,
    },
    {
        "heading": "段階的移行による現場負荷の極小化",
        "points": [
            "先行導入：高ROI領域から段階展開し初期効果を早期創出",
            "定着支援：業務マニュアル整備と研修で現場移行を円滑化",
        ],
        "is_highlighted": False,
    },
)


_SPLIT_SAMPLE_BLOCKS: Final[tuple[dict[str, Any], ...]] = (
    {
        "heading": "構造課題の特定",
        "points": [
            "連携遅延：データ分断で判断が遅延",
            "二重入力：手作業集計に工数を消費",
        ],
        "is_highlighted": False,
    },
    {
        "heading": "統合データ基盤整備",
        "points": [
            "即時可視化：共通KPIをリアルタイム化",
            "統制強化：権限一元化で監査を効率化",
        ],
        "is_highlighted": False,
    },
    {
        "heading": "高ROI領域先行展開",
        "points": [
            "先行導入：優先領域から早期効果創出",
            "定着支援：マニュアル整備で円滑移行",
        ],
        "is_highlighted": True,
    },
)


SPEC = TemplateSpec(
    payload_type=Core90Payload,
    supports_narrow_pane=True,
    description="Structured Takeaways",
    summary_ja="事実に対する示唆・論点整理ブロック (2〜3項目×各1〜2ポイント、単体全幅2カラム／左右分割縦積み対応)",
    sample_payload={"blocks": list(_SAMPLE_BLOCKS)},
    secondary_sample_payload={"blocks": list(_SPLIT_SAMPLE_BLOCKS)},
    invalid_payloads=(
        {
            "blocks": [
                {**block, "is_highlighted": idx in (0, 1)}
                for idx, block in enumerate(_SAMPLE_BLOCKS)
            ]
        },
    ),
)

WIDE_COL_WEIGHTS: Final[tuple[int, int]] = (3, 7)
WIDE_HEADING_MAX_LINES: Final[int] = 2
POINT_MAX_LINES: Final[int] = 2
ROW_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.ACCENT_BAR_WIDTH.pt
)


@dataclass(frozen=True, slots=True)
class _BlockStyle:
    """Visual style tokens for standard vs. highlighted takeaway block tables."""

    heading_color: ColorKey
    accent_color: ColorKey
    bg_color: ColorKey


BLOCK_STYLES: Final[Mapping[bool, _BlockStyle]] = MappingProxyType(
    {
        True: _BlockStyle("accent", "accent", "accent_bg"),
        False: _BlockStyle("primary", "primary", "bg_light"),
    }
)


def _build_block_row(
    block: TakeawayBlock,
    r_idx: int,
    num_blocks: int,
    *,
    is_full_width: bool,
) -> tuple[TableCell, ...]:
    """Build a single takeaway block row inside the unified native table."""
    style = BLOCK_STYLES[block.is_highlighted]
    b_top = ROW_SEP_BORDER if r_idx > 0 else None
    b_bot = ROW_SEP_BORDER if r_idx < num_blocks - 1 else None
    accent_style = TableCellStyle(
        bg_color=style.accent_color,
        border_top=b_top,
        border_bottom=b_bot,
        pad_x=Length(0),
        pad_y=Length(0),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    content_style = TableCellStyle(
        bg_color=style.bg_color,
        border_top=b_top,
        border_bottom=b_bot,
        pad_x=SlideMaster.CARD_PADDING_X,
        pad_y=SlideMaster.CARD_PADDING_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    bullet_specs = [
        ParagraphSpec(pt, bold_lead_in=True, is_bullet=True, max_lines=POINT_MAX_LINES)
        for pt in block.points
    ]
    if is_full_width:
        heading_spec = ParagraphSpec(
            block.heading,
            SlideMaster.FONT_PT_CARD_TITLE,
            style.heading_color,
            bold=True,
            max_lines=WIDE_HEADING_MAX_LINES,
            is_heading=True,
        )
        return (
            TableCell((), accent_style),
            TableCell((heading_spec,), content_style),
            TableCell(bullet_specs, content_style),
        )
    stacked_specs = (
        ParagraphSpec(
            block.heading,
            SlideMaster.FONT_PT_CARD_TITLE,
            style.heading_color,
            bold=True,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
            is_heading=True,
        ),
        *bullet_specs,
    )
    return (
        TableCell((), accent_style),
        TableCell(stacked_specs, content_style),
    )


def render_core_90(slide: Slide, payload: Core90Payload, box: BoundingBox) -> None:
    """Render vertically stacked key message blocks as a single unified native table."""
    num_blocks = len(payload.blocks)
    is_full_width = box.width >= SlideMaster.CONTENT_BOX.width
    accent_box, body_box = box.split_horizontal_left(SlideMaster.ACCENT_BAR_WIDTH, Length(0))
    col_widths: tuple[Length, ...] = (
        (
            accent_box.width,
            *(b.width for b in body_box.split_horizontal_weights(WIDE_COL_WEIGHTS, Length(0))),
        )
        if is_full_width
        else (accent_box.width, body_box.width)
    )
    base_h = int(box.height) // num_blocks
    last_h = int(box.height) - base_h * (num_blocks - 1)
    row_heights = (*(Length(base_h) for _ in range(num_blocks - 1)), Length(last_h))
    table_rows = [
        _build_block_row(block, r_idx, num_blocks, is_full_width=is_full_width)
        for r_idx, block in enumerate(payload.blocks)
    ]
    ShapeBuilder.add_table(
        slide,
        box,
        table_rows,
        col_widths=col_widths,
        row_heights=row_heights,
    )

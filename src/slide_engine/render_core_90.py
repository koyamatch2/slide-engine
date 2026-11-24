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
    CardStyle,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    build_bullet_specs,
    clamp_length,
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
)

WIDE_COL_WEIGHTS: Final[tuple[int, int]] = (3, 7)
WIDE_HEADING_MAX_LINES: Final[int] = 2


@dataclass(frozen=True, slots=True)
class _BlockStyle:
    """Visual style tokens for standard vs. highlighted takeaway blocks."""

    accent_bg: ColorKey
    heading_color: ColorKey
    card_style: CardStyle


def _standard_block_style(bottom_rule_color: ColorKey | None) -> _BlockStyle:
    return _BlockStyle(
        accent_bg="primary",
        heading_color="primary",
        card_style=CardStyle(
            bg_color=None,
            border_color=None,
            bottom_rule_color=bottom_rule_color,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
    )


BLOCK_STYLES: Final[Mapping[tuple[bool, bool], _BlockStyle]] = MappingProxyType(
    {
        (True, False): _BlockStyle(
            accent_bg="accent",
            heading_color="accent",
            card_style=CardStyle(
                bg_color="accent_bg",
                border_color=None,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            ),
        ),
        (False, True): _standard_block_style("border"),
        (False, False): _standard_block_style(None),
    }
)


def _render_wide_block(
    slide: Slide, block: TakeawayBlock, card_box: BoundingBox, style: _BlockStyle
) -> None:
    """Render a full-width takeaway block as a two-column left-heading / right-bullets row."""
    inner = ShapeBuilder.add_card_frame(slide, card_box, style=style.card_style)
    heading_box, body_pane_box = inner.split_horizontal_weights(
        WIDE_COL_WEIGHTS, SlideMaster.GRID_GAP
    )
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        heading_box,
        (
            ParagraphSpec(
                block.heading,
                SlideMaster.FONT_PT_CARD_TITLE,
                style.heading_color,
                bold=True,
                max_lines=WIDE_HEADING_MAX_LINES,
                is_heading=True,
            ),
        ),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        body_pane_box,
        build_bullet_specs(block.points),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )


def render_core_90(slide: Slide, payload: Core90Payload, box: BoundingBox) -> None:
    """Render vertically stacked key message blocks with left accent bars."""
    gap_y = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * SlideMaster.MAX_GAP_Y_RATIO)
    rows = box.sub_grid(len(payload.blocks), 1, Length(0), gap_y)
    is_full_width = box.width >= SlideMaster.CONTENT_BOX.width

    for idx, (block, row_box) in enumerate(zip(payload.blocks, rows, strict=True)):
        has_bottom_rule = (
            not block.is_highlighted
            and idx + 1 < len(payload.blocks)
            and not payload.blocks[idx + 1].is_highlighted
        )
        style = BLOCK_STYLES[(block.is_highlighted, has_bottom_rule)]
        accent_box, card_box = row_box.split_horizontal_left(
            SlideMaster.ACCENT_BAR_WIDTH, Length(0)
        )
        ShapeBuilder.add_rect(slide, accent_box, style.accent_bg)
        if is_full_width:
            _render_wide_block(slide, block, card_box, style)
            continue
        ShapeBuilder.add_styled_card(
            slide,
            card_box,
            [
                ParagraphSpec(
                    block.heading,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    style.heading_color,
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                    is_heading=True,
                ),
                *build_bullet_specs(block.points),
            ],
            style=style.card_style,
        )

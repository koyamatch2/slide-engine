"""Renderer for Structured Takeaways slide (CORE-90)."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class TakeawayBlock(BasePayload):
    """Single structured key message block with heading and bullet points."""

    heading: SafeText = Field(description="論点・示唆のブロック見出し")
    points: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=3, description="根拠・補足ポイント (1〜3点)"
    )
    is_highlighted: bool = Field(default=False, description="最重要示唆の強調表示フラグ")


class Core90Payload(BasePayload):
    """Payload for Structured Takeaways slide (CORE-90)."""

    blocks: ImmutableSeq[TakeawayBlock] = Field(
        min_length=2, max_length=3, description="構造化キーメッセージブロック (2〜3項目)"
    )


def _takeaway_sample(num_blocks: int, num_points: int) -> dict[str, Any]:
    return {
        "blocks": [
            {
                "heading": f"主要示唆 {i}: 構造課題の特定",
                "points": [
                    f"構造ボトルネック：部門間の連携遅延を特定 (根拠{i}-{p})"
                    for p in range(1, num_points + 1)
                ],
                "is_highlighted": i == 1,
            }
            for i in range(1, num_blocks + 1)
        ]
    }


SPEC = TemplateSpec(
    payload_type=Core90Payload,
    supports_narrow_pane=True,
    description="Structured Takeaways",
    summary_ja="事実に対する示唆・論点整理ブロック (2〜3項目、単体全幅2カラム／左右分割縦積み対応)",
    sample_payload=_takeaway_sample(3, 3),
    extra_sample_payloads=[_takeaway_sample(2, 3)],
)

BLOCK_ACCENT_WIDTH: Final[Length] = Inches(0.070)
BLOCK_GAP_Y: Final[Length] = Inches(0.085)
DENSE_POINT_THRESHOLD: Final[int] = 3
WIDE_HEADING_WIDTH: Final[Length] = Inches(3.640)
WIDE_COL_GAP: Final[Length] = Inches(0.300)
WIDE_HEADING_MAX_LINES: Final[int] = 2


@dataclass(frozen=True, slots=True)
class _BlockStyle:
    """Visual style tokens for standard vs. highlighted takeaway blocks."""

    accent_bg: ColorKey
    heading_color: ColorKey
    card_style: CardStyle


BLOCK_STYLES: Final[Mapping[bool, _BlockStyle]] = MappingProxyType(
    {
        True: _BlockStyle(
            accent_bg="accent",
            heading_color="accent",
            card_style=CardStyle(
                bg_color="highlight_bg",
                border_color=None,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            ),
        ),
        False: _BlockStyle(
            accent_bg="primary",
            heading_color="primary",
            card_style=CardStyle(
                bg_color=None,
                border_color=None,
                bottom_rule_color="border",
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            ),
        ),
    }
)


def _bullet_specs(points: Sequence[str]) -> list[ParagraphSpec]:
    """Build bulleted paragraph specs with density-aware inter-bullet spacing."""
    last_idx = len(points) - 1
    bullet_gap = None if len(points) >= DENSE_POINT_THRESHOLD else SlideMaster.SPACE_AFTER_BODY_PT
    return [
        ParagraphSpec(
            f"•  {pt}",
            SlideMaster.FONT_PT_BODY,
            "text_dark",
            bold_lead_in=True,
            space_after_pt=None if idx == last_idx else bullet_gap,
            hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
        )
        for idx, pt in enumerate(points)
    ]


def _render_wide_block(
    slide: Slide, block: TakeawayBlock, card_box: BoundingBox, style: _BlockStyle
) -> None:
    """Render a full-width takeaway block as a two-column left-heading / right-bullets row."""
    card_style = style.card_style
    body_box = card_box
    if card_style.bottom_rule_color is not None:
        body_box, rule_box = card_box.split_vertical_bottom(SlideMaster.RULE_THICKNESS, Length(0))
        ShapeBuilder.add_rect(slide, rule_box, card_style.bottom_rule_color)
    elif card_style.bg_color is not None:
        ShapeBuilder.add_rect(slide, body_box, card_style.bg_color)
    inner = body_box.inset(SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y)
    heading_box, body_pane_box = inner.split_horizontal_left(WIDE_HEADING_WIDTH, WIDE_COL_GAP)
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
        _bullet_specs(block.points),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )


def render_core_90(slide: Slide, payload: Core90Payload, box: BoundingBox) -> None:
    """Render vertically stacked key message blocks with left accent bars."""
    gap_y = clamp_length(BLOCK_GAP_Y, max_val=box.height * SlideMaster.MAX_GAP_Y_RATIO)
    rows = box.sub_grid(len(payload.blocks), 1, Inches(0), gap_y)
    is_full_width = box.width >= SlideMaster.CONTENT_BOX.width

    for block, row_box in zip(payload.blocks, rows, strict=True):
        style = BLOCK_STYLES[block.is_highlighted]
        accent_box, card_box = row_box.split_horizontal_left(BLOCK_ACCENT_WIDTH, Length(0))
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
                *_bullet_specs(block.points),
            ],
            style=style.card_style,
        )

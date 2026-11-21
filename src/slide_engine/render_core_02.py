"""Renderer for Agenda and Section Divider slide (CORE-02)."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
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


class AgendaItem(BasePayload):
    """Item for Agenda slide."""

    number: SafeText = Field(
        description="アジェンダ番号バッジ", json_schema_extra={"quota": [3, 2]}
    )
    title: SafeText = Field(description="アジェンダ項目見出し")
    description: SafeText | None = Field(default=None, description="アジェンダ項目説明文 (1行厳守)")
    is_active: bool = Field(default=False, description="アクティブ項目フラグ")


class Core02Payload(BasePayload):
    """Payload for Agenda / Section slide (CORE-02)."""

    items: ImmutableSeq[AgendaItem] = Field(
        min_length=1, max_length=5, description="アジェンダ項目リスト (1〜5項目)"
    )


_AGENDA_ITEMS: list[dict[str, Any]] = [
    {
        "number": f"0{i}",
        "title": f"戦略フェーズ {i}: 全社データ基盤の統合",
        "description": "クラウドネイティブ基盤への段階的移行",
        "is_active": i == 1,
    }
    for i in range(1, 6)
]

SPEC = TemplateSpec(
    payload_type=Core02Payload,
    supports_split=False,
    description="Agenda / Section",
    summary_ja="目次・セクション中扉・現在地ハイライト (1〜5項目)",
    sample_payload={"items": _AGENDA_ITEMS},
)

BADGE_WIDTH: Final[Length] = Inches(0.650)
BADGE_GAP: Final[Length] = Inches(0.140)
MAX_ROW_HEIGHT: Final[Length] = Inches(0.950)
DEFAULT_MAX_GAP_RATIO: Final[float] = 0.03
DENSE_GAP_THRESHOLD: Final[int] = 5
DENSE_MAX_GAP_RATIO: Final[float] = 0.015


@dataclass(frozen=True, slots=True)
class _AgendaRowStyle:
    """Cohesive color palette for active vs. inactive agenda rows."""

    badge_style: CardStyle
    badge_text: ColorKey
    card_style: CardStyle
    title: ColorKey
    description: ColorKey


AGENDA_ROW_STYLES: Final[Mapping[bool, _AgendaRowStyle]] = MappingProxyType(
    {
        True: _AgendaRowStyle(
            badge_style=CardStyle(
                bg_color="accent",
                border_color=None,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=Length(0),
                pad_y=Length(0),
            ),
            badge_text="text_light",
            card_style=CardStyle(
                bg_color="highlight_bg",
                border_color=None,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            ),
            title="primary",
            description="text_dark",
        ),
        False: _AgendaRowStyle(
            badge_style=CardStyle(
                bg_color="bg_light",
                border_color=None,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=Length(0),
                pad_y=Length(0),
            ),
            badge_text="text_muted",
            card_style=CardStyle(
                bg_color=None,
                border_color=None,
                bottom_rule_color="border",
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            ),
            title="text_dark",
            description="text_muted",
        ),
    }
)


def render_core_02(slide: Slide, payload: Core02Payload, box: BoundingBox) -> None:
    """Render numbered agenda items with separated square badges and active highlighting."""
    num_items = len(payload.items)
    gap_ratio = DENSE_MAX_GAP_RATIO if num_items >= DENSE_GAP_THRESHOLD else DEFAULT_MAX_GAP_RATIO
    gap = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * gap_ratio)
    list_box = box.center_vertical(
        Length(int(MAX_ROW_HEIGHT) * num_items + int(gap) * (num_items - 1))
    )

    for item, row_box in zip(
        payload.items, list_box.sub_grid(num_items, 1, Inches(0), gap), strict=True
    ):
        style = AGENDA_ROW_STYLES[item.is_active]
        badge_box, card_box = row_box.split_horizontal_left(BADGE_WIDTH, BADGE_GAP)
        ShapeBuilder.add_styled_card(
            slide,
            badge_box,
            (
                ParagraphSpec(
                    item.number,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    style.badge_text,
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    max_lines=1,
                ),
            ),
            style=style.badge_style,
        )
        ShapeBuilder.add_styled_card(
            slide,
            card_box,
            [
                ParagraphSpec(
                    item.title,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    style.title,
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                    is_heading=True,
                ),
                ParagraphSpec(
                    item.description, SlideMaster.FONT_PT_BODY, style.description, max_lines=1
                ),
            ],
            style=style.card_style,
        )

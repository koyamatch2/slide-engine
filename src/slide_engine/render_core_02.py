"""Renderer for Agenda and Section Divider slide (CORE-02)."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import PP_ALIGN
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
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class AgendaItem(BasePayload):
    """Item for Agenda slide."""

    number: SafeText = Field(
        description="アジェンダ番号バッジ", json_schema_extra={"quota": [6, 4]}
    )
    title: SafeText = Field(description="アジェンダ項目見出し")
    description: SafeText | None = Field(default=None, description="アジェンダ項目説明文")
    is_active: bool = Field(default=False, description="アクティブ項目フラグ")


class Core02Payload(BasePayload):
    """Payload for Agenda / Section slide (CORE-02)."""

    items: list[AgendaItem] = Field(
        min_length=1, max_length=8, description="アジェンダ項目リスト (1〜8項目)"
    )


_AGENDA_ITEMS: list[dict[str, Any]] = [
    {
        "number": f"0{i}",
        "title": f"戦略フェーズ {i}: 全社データ基盤の統合",
        "description": "クラウドネイティブ基盤への段階的移行",
        "is_active": i == 1,
    }
    for i in range(1, 9)
]

SPEC = TemplateSpec(
    payload_type=Core02Payload,
    supports_split=False,
    description="Agenda / Section",
    summary_ja="目次・セクション中扉・現在地ハイライト (1〜8項目)",
    sample_payload={"items": _AGENDA_ITEMS[:4]},
    secondary_sample_payload={"items": _AGENDA_ITEMS},
    layout_type="agenda",
    secondary_mode_label="高密度 (8項目)",
)

BADGE_WIDTH = Inches(0.850)
BADGE_HEIGHT = Inches(0.420)
DEFAULT_MAX_GAP_RATIO: Final[float] = 0.03
GAP_RATIO_THRESHOLDS: Final[tuple[tuple[int, float], ...]] = (
    (7, 0.008),
    (5, 0.015),
)


@dataclass(frozen=True, slots=True)
class _AgendaRowStyle:
    """Cohesive color palette for active vs. inactive agenda rows."""

    card_bg: ColorKey
    card_border: ColorKey
    badge: ColorKey
    title: ColorKey
    description: ColorKey


AGENDA_ROW_STYLES: Final[Mapping[bool, _AgendaRowStyle]] = {
    True: _AgendaRowStyle(
        card_bg="primary",
        card_border="primary",
        badge="accent",
        title="text_light",
        description="bg_light",
    ),
    False: _AgendaRowStyle(
        card_bg="bg_light",
        card_border="border",
        badge="secondary",
        title="text_dark",
        description="text_muted",
    ),
}


def _resolve_max_gap_ratio(num_items: int) -> float:
    """Resolve vertical gap ratio ceiling from descending item-count thresholds."""
    for min_items, ratio in GAP_RATIO_THRESHOLDS:
        if num_items >= min_items:
            return ratio
    return DEFAULT_MAX_GAP_RATIO


def render_core_02(slide: Slide, payload: Core02Payload, box: BoundingBox) -> None:
    """Render numbered agenda items with active highlighting."""
    num_items = len(payload.items)
    gap = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * _resolve_max_gap_ratio(num_items))

    for item, row_box in zip(
        payload.items, box.sub_grid(num_items, 1, Inches(0), gap), strict=True
    ):
        style = AGENDA_ROW_STYLES[item.is_active]
        ShapeBuilder.add_card(
            slide,
            row_box,
            bg_color=style.card_bg,
            border_color=style.card_border,
        )
        inner = row_box.inset(
            SlideMaster.CARD_PADDING_X, SlideMaster.CARD_PADDING_Y, max_ratio_y=0.15
        )
        badge_area, content_box = inner.split_horizontal_left(BADGE_WIDTH, SlideMaster.GRID_GAP)
        badge_h = clamp_length(BADGE_HEIGHT, max_val=inner.height)
        badge_box = BoundingBox(
            badge_area.left,
            Length(int(row_box.top + (row_box.height - badge_h) / 2)),
            BADGE_WIDTH,
            badge_h,
        )
        ShapeBuilder.add_styled_textbox(
            slide,
            badge_box,
            str(item.number),
            font_pt=SlideMaster.FONT_PT_CARD_TITLE,
            color_key=style.badge,
            bold=True,
            alignment=PP_ALIGN.CENTER,
        )
        ShapeBuilder.add_styled_paragraph_stack(
            slide,
            content_box,
            [
                ParagraphSpec(item.title, SlideMaster.FONT_PT_CARD_TITLE, style.title, bold=True),
                ParagraphSpec(item.description, SlideMaster.FONT_PT_BODY, style.description),
            ],
        )

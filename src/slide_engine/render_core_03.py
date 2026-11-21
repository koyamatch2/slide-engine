"""Renderer for Executive Summary / Pillar Summary slide (CORE-03)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final

from pptx.enum.text import MSO_ANCHOR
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


class SummaryPillar(BasePayload):
    """Single parallel pillar supporting the executive conclusion."""

    badge: SafeText | None = Field(
        default=None,
        description="柱識別ラベル (PILLAR 01等)",
        json_schema_extra={"quota": [10, 8]},
    )
    title: SafeText = Field(description="柱メイン見出し")
    points: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=3, description="根拠・施策の箇条書きポイント (1〜3点)"
    )
    is_highlighted: bool = Field(default=False, description="最重要ピラー強調表示フラグ")


class Core03Payload(BasePayload):
    """Payload for Executive Summary / Pillar Summary slide (CORE-03)."""

    conclusion_label: SafeText | None = Field(
        default=None,
        description="統括結論バナー見出し (結論・提言等)",
        json_schema_extra={"quota": [12, 10]},
    )
    conclusion: SafeText = Field(description="ピラミッド頂点の統括結論・キーメッセージ")
    pillars: ImmutableSeq[SummaryPillar] = Field(
        min_length=2, max_length=4, description="結論を支えるMECE並列ピラー (2〜4本)"
    )


def _pillar_sample(num_pillars: int) -> dict[str, Any]:
    return {
        "conclusion_label": "統括結論・提言",
        "conclusion": "基幹データ基盤のクラウド統合とガバナンス刷新により、意思決定リードタイムを半減する",
        "pillars": [
            {
                "badge": f"PILLAR {i}",
                "title": f"戦略の柱 {i}: 領域最適化",
                "points": [
                    f"サイロ化された部門データの統合連携 (根拠{i}-1)",
                    f"運用自動化による保守工数30%削減 (根拠{i}-2)",
                    f"全社共通KPIダッシュボードの整備 (根拠{i}-3)",
                ],
                "is_highlighted": i == 1,
            }
            for i in range(1, num_pillars + 1)
        ],
    }


SPEC = TemplateSpec(
    payload_type=Core03Payload,
    supports_split=False,
    description="Executive Summary",
    summary_ja="統括結論バナー＋MECE並列ピラー構成 (2〜4本、各1〜3ポイント)",
    sample_payload=_pillar_sample(4),
    extra_sample_payloads=[_pillar_sample(2)],
)

CONCLUSION_HEIGHT: Final[Length] = Inches(1.000)
CONCLUSION_GAP: Final[Length] = Inches(0.220)
CONCLUSION_ACCENT_WIDTH: Final[Length] = Inches(0.080)
PILLAR_HEADER_HEIGHT: Final[Length] = Inches(0.820)

CONCLUSION_CARD_STYLE: Final[CardStyle] = CardStyle(
    bg_color="highlight_bg",
    border_color="primary",
    border_width_pt=SlideMaster.BORDER_WIDTH_DEFAULT_PT,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
PILLAR_STYLES: Final[Mapping[bool, CardStyle]] = MappingProxyType(
    {
        True: CardStyle(
            border_color="accent",
            border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
            header_bg="accent",
            header_height=PILLAR_HEADER_HEIGHT,
        ),
        False: CardStyle(
            header_bg="primary",
            header_height=PILLAR_HEADER_HEIGHT,
        ),
    }
)


def render_core_03(slide: Slide, payload: Core03Payload, box: BoundingBox) -> None:
    """Render top conclusion banner and parallel MECE pillar cards."""
    banner_box, pillars_area = box.split_vertical_top(CONCLUSION_HEIGHT, CONCLUSION_GAP)
    accent_box, conclusion_box = banner_box.split_horizontal_left(
        CONCLUSION_ACCENT_WIDTH, Length(0)
    )
    ShapeBuilder.add_rect(slide, accent_box, "accent")
    ShapeBuilder.add_styled_card(
        slide,
        conclusion_box,
        [
            ParagraphSpec(
                payload.conclusion_label,
                SlideMaster.FONT_PT_SUBTITLE,
                "accent",
                bold=True,
                space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                is_heading=True,
            ),
            ParagraphSpec(
                payload.conclusion,
                SlideMaster.FONT_PT_CARD_TITLE,
                "primary",
                bold=True,
                max_lines=2,
            ),
        ],
        style=CONCLUSION_CARD_STYLE,
    )

    grid = pillars_area.sub_grid(1, len(payload.pillars), SlideMaster.GRID_GAP)
    for pillar, col_box in zip(payload.pillars, grid, strict=True):
        last_idx = len(pillar.points) - 1
        ShapeBuilder.add_headed_card(
            slide,
            col_box,
            [
                ParagraphSpec(
                    pillar.badge,
                    SlideMaster.FONT_PT_CAPTION,
                    "text_light",
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                    is_heading=True,
                ),
                ParagraphSpec(
                    pillar.title,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "text_light",
                    bold=True,
                    max_lines=2,
                    is_heading=True,
                ),
            ],
            [
                ParagraphSpec(
                    f"•  {pt}",
                    SlideMaster.FONT_PT_BODY,
                    "text_dark",
                    space_after_pt=None if idx == last_idx else SlideMaster.SPACE_AFTER_BODY_PT,
                    hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
                )
                for idx, pt in enumerate(pillar.points)
            ],
            style=PILLAR_STYLES[pillar.is_highlighted],
        )

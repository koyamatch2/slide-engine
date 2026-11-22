"""Renderer for Parallel Pillars slide (CORE-03)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, model_validator

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    build_bullet_specs,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class SummaryPillar(BasePayload):
    """Single parallel pillar representing a MECE component of a topic."""

    title: SafeText = Field(
        description="柱のメイン見出し (1〜2行。序列を示す番号・バッジ類の混入は厳禁)"
    )
    points: ImmutableSeq[SafeText] = Field(
        min_length=1,
        max_length=3,
        description="柱の根拠・具体施策の箇条書き (1〜3点・ボールドリードイン適用)",
    )
    is_highlighted: bool = Field(
        default=False,
        description="最重要ピラーとしての強調表示フラグ (1スライド内で最大1点のみTrue許容)",
    )


class Core03Payload(BasePayload):
    """Payload for Parallel Pillars slide (CORE-03)."""

    pillars: ImmutableSeq[SummaryPillar] = Field(
        min_length=2,
        max_length=4,
        description="共通テーマを並列分解するMECEな柱 (2〜4本)",
    )

    @model_validator(mode="after")
    def validate_pillar_integrity(self) -> Self:
        """Ensure at most one pillar is highlighted per slide."""
        highlight_count = sum(1 for p in self.pillars if p.is_highlighted)
        if highlight_count > 1:
            raise ValueError(
                f"Only up to 1 pillar can be highlighted, found {highlight_count}. "
                "Simultaneous multi-highlighting is forbidden to preserve visual hierarchy."
            )
        return self


def _pillar_sample(num_pillars: int) -> dict[str, Any]:
    titles = (
        "業務プロセスの徹底的な自動化",
        "顧客接点デジタル化と新体験創出",
        "データ・AI基盤の統合と活用",
        "DX人材育成と組織変革・体制",
    )
    points_grid = (
        (
            "RPA/AI導入：定型業務の自動化により年間10万時間の創出を目指す",
            "ペーパーレス：ペーパーレス化率100%を全社規模で推進する",
            "業務可視化：ワークフローの全面デジタル化で意思決定を迅速化",
        ),
        (
            "オンライン移行：既存の対面サービスをオンラインへ全面的に移行",
            "UX/UI刷新：顧客ニーズを反映したモバイルアプリUIを全面的に刷新",
            "データ駆動：データ分析に基づいた個別最適な提案・マーケティングを実施",
        ),
        (
            "基盤統合：部門ごとのデータサイロを解消し共通データ基盤を構築",
            "セキュリティ：ゼロトラスト環境の構築でデータ安全性を確保",
            "クラウド移行：オンプレ環境からの移行により運用コストを低減",
        ),
        (
            "人材育成：全社員向けのDX研修とリスキリングを全社で推進",
            "組織変革：内製化開発体制の構築と俊敏なチーム編成を行う",
            "変革浸透：全社的な変革マインドの醸成とDXプロジェクトの加速",
        ),
    )
    return {
        "pillars": [
            {
                "title": titles[i],
                "points": list(points_grid[i]),
                "is_highlighted": i == 1,
            }
            for i in range(num_pillars)
        ],
    }


SPEC = TemplateSpec(
    payload_type=Core03Payload,
    supports_split=False,
    description="Parallel Pillars",
    summary_ja="時系列・評価軸なしで共通テーマを2〜4本の対等なMECE柱へ横並列分解 (単体全幅専用・各1〜3ポイント・番号/バッジ禁止)",
    sample_payload=_pillar_sample(4),
)

PILLAR_HEADER_HEIGHT: Final[Length] = Inches(0.700)

PILLAR_CARD_STYLES: Final[Mapping[bool, CardStyle]] = MappingProxyType(
    {
        True: CardStyle(
            bg_color="highlight_bg",
            border_color="accent",
            border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
            header_bg="accent",
            header_height=PILLAR_HEADER_HEIGHT,
        ),
        False: CardStyle(
            bg_color="bg_white",
            border_color="border",
            border_width_pt=SlideMaster.BORDER_WIDTH_THIN_PT,
            header_bg="primary",
            header_height=PILLAR_HEADER_HEIGHT,
        ),
    }
)


def render_core_03(slide: Slide, payload: Core03Payload, box: BoundingBox) -> None:
    """Render horizontal MECE parallel pillar cards without numbers or badges."""
    grid = box.sub_grid(1, len(payload.pillars), SlideMaster.GRID_GAP)
    for pillar, col_box in zip(payload.pillars, grid, strict=True):
        ShapeBuilder.add_headed_card(
            slide,
            col_box,
            [
                ParagraphSpec(
                    pillar.title,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "text_light",
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    max_lines=2,
                    is_heading=True,
                ),
            ],
            build_bullet_specs(pillar.points),
            style=PILLAR_CARD_STYLES[pillar.is_highlighted],
        )

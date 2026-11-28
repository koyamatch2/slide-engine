"""Renderer for Parallel Pillars slide (CORE-03)."""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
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


class SummaryPillar(StrictModel):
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


_SAMPLE_CORE03 = _pillar_sample(4)

SPEC = TemplateSpec(
    payload_type=Core03Payload,
    supports_split=False,
    description="Parallel Pillars",
    summary_ja="時系列・評価軸なしで共通テーマを2〜4本の対等なMECE柱へ横並列分解 (単体全幅専用・各1〜3ポイント・番号/バッジ禁止)",
    sample_payload=_SAMPLE_CORE03,
    invalid_payloads=(
        {
            "pillars": [
                {**pillar, "is_highlighted": idx in (0, 1)}
                for idx, pillar in enumerate(_SAMPLE_CORE03["pillars"])
            ]
        },
    ),
)


@dataclass(frozen=True, slots=True)
class _PillarStyle:
    """Table cell style tokens for standard vs. highlighted parallel pillar cards."""

    header_style: TableCellStyle
    body_style: TableCellStyle


def _make_pillar_style(
    header_bg: ColorKey,
    body_bg: ColorKey,
    border_color: ColorKey,
    border_width_pt: float,
) -> _PillarStyle:
    header_border = TableBorderSpec(header_bg, border_width_pt)
    body_border = TableBorderSpec(border_color, border_width_pt)
    return _PillarStyle(
        header_style=TableCellStyle(
            bg_color=header_bg,
            border_top=header_border,
            border_bottom=header_border,
            border_left=header_border,
            border_right=header_border,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        ),
        body_style=TableCellStyle(
            bg_color=body_bg,
            border_top=None,
            border_bottom=body_border,
            border_left=body_border,
            border_right=body_border,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=SlideMaster.CARD_PADDING_Y,
            vertical_anchor=MSO_ANCHOR.TOP,
        ),
    )


PILLAR_CARD_STYLES: Final[Mapping[bool, _PillarStyle]] = MappingProxyType(
    {
        True: _make_pillar_style(
            "accent", "accent_bg", "accent", SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
        ),
        False: _make_pillar_style(
            "primary", "bg_white", "border", SlideMaster.BORDER_WIDTH_THIN_PT
        ),
    }
)


HEADER_HEIGHT: Final[Length] = Inches(0.720)


def render_core_03(slide: Slide, payload: Core03Payload, box: BoundingBox) -> None:
    """Render horizontal MECE parallel pillar cards without numbers or badges."""
    grid = box.sub_grid(1, len(payload.pillars), SlideMaster.GRID_GAP)
    for pillar, col_box in zip(payload.pillars, grid, strict=True):
        p_style = PILLAR_CARD_STYLES[pillar.is_highlighted]
        header_spec = ParagraphSpec(
            pillar.title,
            SlideMaster.FONT_PT_CARD_TITLE,
            "text_light",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=2,
            is_heading=True,
        )
        bullet_specs = [
            ParagraphSpec(pt, bold_lead_in=True, is_bullet=True) for pt in pillar.points
        ]
        body_h = Length(int(col_box.height) - int(HEADER_HEIGHT))
        ShapeBuilder.add_table(
            slide,
            col_box,
            (
                (TableCell((header_spec,), p_style.header_style),),
                (TableCell(bullet_specs, p_style.body_style),),
            ),
            col_widths=(col_box.width,),
            row_heights=(HEADER_HEIGHT, body_h),
        )

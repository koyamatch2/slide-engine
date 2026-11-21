"""Renderer for KPI Summary Cards slide (CORE-60)."""

from __future__ import annotations

from collections.abc import Mapping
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


class KpiMetric(BasePayload):
    """Metric item for KPI summary card."""

    value: SafeText = Field(
        pattern=r"^[\x20-\x7e]+$",
        description="KPI実績数値 (ビッグナンバー・半角英数記号のみ)",
        json_schema_extra={"quota": [10, 8]},
    )
    unit: SafeText | None = Field(
        default=None,
        description="数値単位表記 (億円, %等)",
        json_schema_extra={"quota": [6, 4]},
    )
    label: SafeText = Field(description="KPI指標名ラベル", json_schema_extra={"quota": [16, 14]})
    trend: SafeText | None = Field(
        default=None,
        description="トレンド比較ラベル (前年比等)",
        json_schema_extra={"quota": [15, 12]},
    )
    is_positive: bool | None = Field(
        default=None,
        description="トレンド極性（True: 好転/青緑, False: 悪化/赤, None: 中立/灰）",
    )
    note: SafeText | None = Field(
        default=None,
        description="要因・補足コメント (2行以内)",
        json_schema_extra={"quota": [36, 28]},
    )


class Core60Payload(BasePayload):
    """Payload for KPI Summary Cards slide (CORE-60)."""

    metrics: ImmutableSeq[KpiMetric] = Field(
        min_length=2, max_length=4, description="KPIカードリスト (2〜4枚)"
    )


_KPI_PRESETS: Final[tuple[tuple[str, bool | None], ...]] = (
    ("+5%", True),
    ("-4%", False),
    ("横ばい", None),
    ("+20%", True),
)

_KPI_METRICS: list[dict[str, Any]] = [
    {
        "label": f"重要業績評価指標 {i}",
        "value": f"{i * 120}",
        "unit": "億円",
        "trend": f"前年同期比 {delta}",
        "is_positive": is_pos,
        "note": f"クラウド統合による基盤効率改善 ({i})",
    }
    for i, (delta, is_pos) in enumerate(_KPI_PRESETS, start=1)
]

SPEC = TemplateSpec(
    payload_type=Core60Payload,
    description="KPI Summary Cards",
    summary_ja="重要指標ビッグナンバー並列カード (2〜4枚、定例ダッシュボードは50:50左右分割を標準推奨)",
    sample_payload={"metrics": _KPI_METRICS},
    extra_sample_payloads=[{"metrics": _KPI_METRICS[:3]}, {"metrics": _KPI_METRICS[:2]}],
    invalid_sample_payloads=[
        {"metrics": [{**_KPI_METRICS[0], "value": "全角１２０"}, *_KPI_METRICS[1:3]]},
    ],
)

MIN_KPI_COL_WIDTH: Final[Length] = Inches(2.400)
KPI_COMPACT_COUNT: Final[int] = 3
MAX_KPI_CARD_HEIGHT: Final[Length] = Inches(2.500)
MAX_KPI_CARD_HEIGHT_SINGLE: Final[Length] = Inches(2.900)
KPI_ACCENT_HEIGHT: Final[Length] = Inches(0.070)
KPI_CARD_STYLE: Final[CardStyle] = CardStyle(
    bg_color="bg_light", border_color=None, vertical_anchor=MSO_ANCHOR.MIDDLE
)
TREND_COLOR_MAP: Final[Mapping[bool | None, ColorKey]] = MappingProxyType(
    {
        True: "status_positive",
        False: "status_negative",
        None: "text_muted",
    }
)


def render_core_60(slide: Slide, payload: Core60Payload, box: BoundingBox) -> None:
    """Render KPI cards with polarity top accent bars and vertically centered typography."""
    is_split = box.width < SlideMaster.CONTENT_BOX.width
    val_pt = (
        SlideMaster.FONT_PT_KPI_SPLIT
        if len(payload.metrics) > KPI_COMPACT_COUNT or is_split
        else SlideMaster.FONT_PT_KPI_VALUE
    )
    max_card_h = MAX_KPI_CARD_HEIGHT if is_split else MAX_KPI_CARD_HEIGHT_SINGLE
    grid = box.adaptive_grid(
        len(payload.metrics), MIN_KPI_COL_WIDTH, SlideMaster.GRID_GAP, balance_rows=True
    )
    for metric, card_box in zip(payload.metrics, grid, strict=True):
        trend_col = TREND_COLOR_MAP[metric.is_positive]
        card_h = clamp_length(card_box.height, max_val=max_card_h)
        fitted_box = BoundingBox(
            card_box.left,
            Length(int(card_box.top + (card_box.height - card_h) / 2)),
            card_box.width,
            card_h,
        )
        accent_box, body_box = fitted_box.split_vertical_top(KPI_ACCENT_HEIGHT, Length(0))
        ShapeBuilder.add_rect(slide, accent_box, trend_col)
        ShapeBuilder.add_styled_card(
            slide,
            body_box,
            [
                ParagraphSpec(
                    metric.label,
                    SlideMaster.FONT_PT_SUBTITLE,
                    "text_muted",
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                    is_heading=True,
                ),
                ParagraphSpec(
                    metric.value,
                    val_pt,
                    "primary",
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    font_family=SlideMaster.FONT_FAMILY_SECONDARY,
                    space_after_pt=0.0,
                    max_lines=1,
                ),
                ParagraphSpec(
                    metric.unit,
                    SlideMaster.FONT_PT_BODY,
                    "text_muted",
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                    max_lines=1,
                ),
                ParagraphSpec(
                    metric.trend,
                    SlideMaster.FONT_PT_BODY,
                    trend_col,
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT if metric.note else None,
                    max_lines=1,
                ),
                ParagraphSpec(
                    metric.note,
                    SlideMaster.FONT_PT_CAPTION,
                    "text_muted",
                    alignment=PP_ALIGN.CENTER,
                    max_lines=2,
                ),
            ],
            style=KPI_CARD_STYLE,
        )

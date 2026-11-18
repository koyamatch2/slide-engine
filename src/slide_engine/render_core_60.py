"""Renderer for KPI Summary Cards slide (CORE-60)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final

from pptx.util import Inches, Length
from pydantic import Field

from slide_engine.core_base import BoundingBox, ColorKey, ParagraphSpec, ShapeBuilder, SlideMaster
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
    label: SafeText = Field(description="KPI指標名ラベル")
    trend: SafeText | None = Field(default=None, description="トレンド比較ラベル (前年比等)")
    is_positive: bool | None = Field(
        default=None,
        description="トレンド極性（True: 好転/青, False: 悪化/オレンジ, None: 中立/灰）",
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
    }
    for i, (delta, is_pos) in enumerate(_KPI_PRESETS, start=1)
]

SPEC = TemplateSpec(
    payload_type=Core60Payload,
    description="KPI Summary Cards",
    summary_ja="重要指標ビッグナンバー並列カード (2〜4枚)",
    sample_payload={"metrics": _KPI_METRICS[:3]},
    secondary_sample_payload={"metrics": _KPI_METRICS},
    invalid_sample_payloads=[
        {"metrics": [{**_KPI_METRICS[0], "value": "全角１２０"}, *_KPI_METRICS[1:3]]},
    ],
)

MIN_KPI_COL_WIDTH: Final[Length] = Inches(1.850)
TREND_COLOR_MAP: Final[Mapping[bool | None, ColorKey]] = MappingProxyType(
    {
        True: "secondary",
        False: "accent",
        None: "text_muted",
    }
)


def render_core_60(slide: Slide, payload: Core60Payload, box: BoundingBox) -> None:
    """Render KPI cards dynamically using single-row or grid layout."""
    val_pt = (
        SlideMaster.FONT_PT_KPI_SPLIT
        if box.width < SlideMaster.CONTENT_BOX.width
        else SlideMaster.FONT_PT_KPI_VALUE
    )
    grid = box.adaptive_grid(
        len(payload.metrics), MIN_KPI_COL_WIDTH, SlideMaster.GRID_GAP, balance_rows=True
    )
    for metric, card_box in zip(payload.metrics, grid, strict=True):
        trend_col = TREND_COLOR_MAP[metric.is_positive]
        ShapeBuilder.add_styled_card(
            slide,
            card_box,
            [
                ParagraphSpec(
                    metric.label,
                    SlideMaster.FONT_PT_CAPTION,
                    "text_muted",
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                ),
                ParagraphSpec(
                    metric.value,
                    val_pt,
                    "primary",
                    bold=True,
                    font_family=SlideMaster.FONT_FAMILY_SECONDARY,
                    space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                    max_lines=1,
                    is_heading=False,
                ),
                ParagraphSpec(
                    metric.unit,
                    SlideMaster.FONT_PT_BODY,
                    "text_muted",
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                    max_lines=1,
                    is_heading=False,
                ),
                ParagraphSpec(metric.trend, SlideMaster.FONT_PT_BODY, trend_col, max_lines=1),
            ],
            bg_color="bg_white",
        )

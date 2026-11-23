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
        description="KPI実績数値 (ビッグナンバー・半角英数記号のみ、マイナスは半角-を使用・単位はunitへ分離)",
        json_schema_extra={"quota": [8, 7]},
    )
    unit: SafeText | None = Field(
        default=None,
        description="数値単位表記 (億円, %等・指標名へ括弧書きで統合)",
        json_schema_extra={"quota": [4, 3]},
    )
    label: SafeText = Field(
        description="KPI指標名ラベル (2行以内)",
        json_schema_extra={"quota": [16, 14]},
    )
    trend: SafeText | None = Field(
        default=None,
        description="トレンド比較ラベル (前年比等)",
        json_schema_extra={"quota": [15, 12]},
    )
    is_positive: bool | None = Field(
        default=None,
        description="トレンド極性（True: 好転/青緑, False: 悪化/赤・左バー強調, None: 中立/灰）",
    )
    note: SafeText = Field(
        description="要因・補足コメント (必須・3行以内・左揃え・要点：根拠形式で冒頭太字可)",
        json_schema_extra={"quota": [48, 38]},
    )


class Core60Payload(BasePayload):
    """Payload for KPI Summary Cards slide (CORE-60)."""

    metrics: ImmutableSeq[KpiMetric] = Field(
        min_length=2,
        max_length=3,
        description="KPIカードリスト (2〜3枚・縦積み横長カード)",
    )


_KPI_METRICS: list[dict[str, Any]] = [
    {
        "label": "連結売上高",
        "value": "482.5",
        "unit": "億円",
        "trend": "前年比 +12.4%",
        "is_positive": True,
        "note": "大型案件獲得：クラウド主力製品が牽引し、全社売上目標を上回る進捗",
    },
    {
        "label": "営業利益",
        "value": "-18.4",
        "unit": "億円",
        "trend": "計画比 -4.2pt",
        "is_positive": False,
        "note": "一時移行費用：データ基盤刷新に伴う計上により短期的に利益率が低下",
    },
    {
        "label": "年間解約率",
        "value": "1.8",
        "unit": "%",
        "trend": "前期比 横ばい",
        "is_positive": None,
        "note": "専任支援定着：大企業向けサポート体制の強化で低解約率を安定維持",
    },
]

SPEC = TemplateSpec(
    payload_type=Core60Payload,
    description="KPI Summary Cards",
    summary_ja="重要指標ビッグナンバー縦積み横長カード (2〜3枚、2枚は左右分割・3枚は全幅推奨／左バー異常値強調・単位統合・要因解説必須)",
    sample_payload={"metrics": _KPI_METRICS},
)

KPI_ACCENT_WIDTH: Final[Length] = Inches(0.070)
QUANT_WIDTH_RATIO: Final[float] = 0.38
MIN_QUANT_WIDTH: Final[Length] = Inches(2.760)
MAX_QUANT_WIDTH: Final[Length] = Inches(3.000)
LABEL_MAX_LINES: Final[int] = 2
NOTE_MAX_LINES: Final[int] = 3

KPI_CARD_STYLE: Final[CardStyle] = CardStyle(
    bg_color="bg_light",
    border_color=None,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
TREND_COLOR_MAP: Final[Mapping[bool | None, ColorKey]] = MappingProxyType(
    {
        True: "status_positive",
        False: "status_negative",
        None: "text_muted",
    }
)


def _build_quant_specs(metric: KpiMetric) -> list[ParagraphSpec]:
    """Build left-aligned typography stack for metric label(+unit), value, and trend."""
    heading_text = f"{metric.label}（{metric.unit}）" if metric.unit else metric.label
    return [
        ParagraphSpec(
            heading_text,
            SlideMaster.FONT_PT_BODY,
            "primary",
            bold=True,
            alignment=PP_ALIGN.LEFT,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
            max_lines=LABEL_MAX_LINES,
            is_heading=True,
        ),
        ParagraphSpec(
            metric.value,
            SlideMaster.FONT_PT_KPI_VALUE,
            "text_dark",
            bold=True,
            alignment=PP_ALIGN.LEFT,
            font_family=SlideMaster.FONT_FAMILY_SECONDARY,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT if metric.trend else None,
            max_lines=1,
            is_heading=True,
        ),
        ParagraphSpec(
            metric.trend,
            SlideMaster.FONT_PT_LABEL,
            TREND_COLOR_MAP[metric.is_positive],
            bold=True,
            alignment=PP_ALIGN.LEFT,
            max_lines=1,
        ),
    ]


def _render_kpi_card(slide: Slide, metric: KpiMetric, card_box: BoundingBox) -> None:
    """Render a horizontal KPI card with left accent bar, inset divider, and rationale column."""
    accent_box, body_box = card_box.split_horizontal_left(KPI_ACCENT_WIDTH, Length(0))
    accent_color: ColorKey = "status_negative" if metric.is_positive is False else "primary"
    ShapeBuilder.add_rect(slide, accent_box, accent_color)

    quant_w = clamp_length(
        int(body_box.width * QUANT_WIDTH_RATIO),
        min_val=MIN_QUANT_WIDTH,
        max_val=MAX_QUANT_WIDTH,
    )
    quant_box, rest_box = body_box.split_horizontal_left(quant_w, Length(0))
    rule_col, note_box = rest_box.split_horizontal_left(SlideMaster.RULE_THICKNESS, Length(0))
    top_cap, rest_rule = rule_col.split_vertical_top(SlideMaster.CARD_PADDING_Y, Length(0))
    rule_box, bot_cap = rest_rule.split_vertical_bottom(SlideMaster.CARD_PADDING_Y, Length(0))
    ShapeBuilder.add_rect(slide, top_cap, "bg_light")
    ShapeBuilder.add_rect(slide, rule_box, "border")
    ShapeBuilder.add_rect(slide, bot_cap, "bg_light")

    ShapeBuilder.add_styled_card(slide, quant_box, _build_quant_specs(metric), style=KPI_CARD_STYLE)
    note_spec = ParagraphSpec(
        metric.note,
        SlideMaster.FONT_PT_BODY,
        "text_dark",
        bold_lead_in=True,
        alignment=PP_ALIGN.LEFT,
        max_lines=NOTE_MAX_LINES,
    )
    ShapeBuilder.add_styled_card(slide, note_box, (note_spec,), style=KPI_CARD_STYLE)


def render_core_60(slide: Slide, payload: Core60Payload, box: BoundingBox) -> None:
    """Render vertically stacked horizontal KPI cards with full-height alignment."""
    eff_gy = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * SlideMaster.MAX_GAP_Y_RATIO)
    grid = box.sub_grid(len(payload.metrics), 1, Length(0), eff_gy)
    for metric, card_box in zip(payload.metrics, grid, strict=True):
        _render_kpi_card(slide, metric, card_box)

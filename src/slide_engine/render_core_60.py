"""Renderer for KPI Summary Cards slide (CORE-60)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Length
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
    clamp_length,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, StrictModel, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class KpiMetric(StrictModel):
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
    )

    @model_validator(mode="after")
    def validate_trend_polarity(self) -> Self:
        """Reject non-null polarity when trend label is omitted."""
        if self.trend is None and self.is_positive is not None:
            raise ValueError("is_positive cannot be set when trend is None.")
        return self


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
    summary_ja="重要指標ビッグナンバー縦積み横長カード (2〜3枚／左バー異常値強調・単位統合・要因解説必須)",
    sample_payload={"metrics": _KPI_METRICS},
)

WIDE_QUANT_NOTE_WEIGHTS: Final[tuple[int, int]] = (1, 3)
SPLIT_QUANT_NOTE_WEIGHTS: Final[tuple[int, int]] = (8, 9)
LABEL_MAX_LINES: Final[int] = 2
NOTE_MAX_LINES: Final[int] = 3

DIVIDER_BORDER: Final[TableBorderSpec] = TableBorderSpec("border", SlideMaster.BORDER_WIDTH_THIN_PT)
QUANT_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="bg_light",
    border_right=DIVIDER_BORDER,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
NOTE_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="bg_light",
    border_left=DIVIDER_BORDER,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
)
TREND_COLOR_MAP: Final[Mapping[bool | None, ColorKey]] = MappingProxyType(
    {
        True: "status_positive",
        False: "status_negative",
        None: "text_muted",
    }
)


def _build_quant_specs(metric: KpiMetric, *, is_split: bool) -> list[ParagraphSpec]:
    """Build left-aligned typography stack for metric label(+unit), value, and trend."""
    heading_text = f"{metric.label}（{metric.unit}）" if metric.unit else metric.label
    value_pt = SlideMaster.FONT_PT_KPI_SPLIT if is_split else SlideMaster.FONT_PT_KPI_VALUE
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
            value_pt,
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


def _render_kpi_card(
    slide: Slide, metric: KpiMetric, card_box: BoundingBox, *, is_split: bool
) -> None:
    """Render a horizontal KPI card as a single 1x3 native table with left accent column."""
    accent_color: ColorKey = "status_negative" if metric.is_positive is False else "primary"
    accent_style = TableCellStyle(
        bg_color=accent_color,
        pad_x=Length(0),
        pad_y=Length(0),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    note_spec = ParagraphSpec(
        metric.note,
        SlideMaster.FONT_PT_BODY,
        "text_dark",
        bold_lead_in=True,
        alignment=PP_ALIGN.LEFT,
        max_lines=NOTE_MAX_LINES,
    )
    accent_box, body_box = card_box.split_horizontal_left(SlideMaster.ACCENT_BAR_WIDTH, Length(0))
    weights = SPLIT_QUANT_NOTE_WEIGHTS if is_split else WIDE_QUANT_NOTE_WEIGHTS
    body_col_widths = tuple(b.width for b in body_box.split_horizontal_weights(weights, Length(0)))
    row_cells = (
        TableCell((), accent_style),
        TableCell(_build_quant_specs(metric, is_split=is_split), QUANT_CELL_STYLE),
        TableCell((note_spec,), NOTE_CELL_STYLE),
    )
    ShapeBuilder.add_table(
        slide,
        card_box,
        (row_cells,),
        col_widths=(accent_box.width, *body_col_widths),
        row_heights=(card_box.height,),
    )


def render_core_60(slide: Slide, payload: Core60Payload, box: BoundingBox) -> None:
    """Render vertically stacked horizontal KPI cards with full-height alignment."""
    is_split = box.width < SlideMaster.CONTENT_BOX.width
    eff_gy = clamp_length(SlideMaster.GRID_GAP, max_val=box.height * SlideMaster.MAX_GAP_Y_RATIO)
    grid = box.sub_grid(len(payload.metrics), 1, Length(0), eff_gy)
    for metric, card_box in zip(payload.metrics, grid, strict=True):
        _render_kpi_card(slide, metric, card_box, is_split=is_split)

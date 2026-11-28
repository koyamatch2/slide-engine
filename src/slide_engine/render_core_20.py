"""Renderer for Process Flow slide (CORE-20)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, model_validator

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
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


MIN_STEPS: Final[int] = 2
MAX_STEPS: Final[int] = 5
MAX_POINTS_PER_STEP: Final[int] = 3
MAX_HIGHLIGHTED_STEPS: Final[int] = 1


class ProcessStep(StrictModel):
    """Step definition for Process Flow."""

    title: SafeText = Field(
        description="プロセスステップ見出し (矢羽根内メイン見出し)",
    )
    period: SafeText | None = Field(
        default=None,
        description="フェーズ期間・目安時期ラベル (例: 1〜2ヶ月目)",
    )
    sub_heading: SafeText | None = Field(
        default=None,
        description="下部詳細エリアの成果物・小見出し (例: 業務可視化書)",
    )
    is_highlighted: bool = Field(
        default=False,
        description="最重要ステップ（関門・ボトルネック等）の強調表示フラグ (1スライド最大1点)",
    )
    points: ImmutableSeq[SafeText] = Field(
        min_length=1,
        max_length=MAX_POINTS_PER_STEP,
        description="プロセスステップ詳細ポイント (1〜3点)",
    )


class Core20Payload(BasePayload):
    """Payload for Process Flow slide (CORE-20)."""

    steps: ImmutableSeq[ProcessStep] = Field(
        min_length=MIN_STEPS,
        max_length=MAX_STEPS,
        description="プロセスステップリスト (2〜5ステップ)",
    )

    @model_validator(mode="after")
    def validate_step_highlights(self) -> Self:
        """Ensure at most one step is highlighted per slide."""
        highlight_count = sum(1 for step in self.steps if step.is_highlighted)
        if highlight_count > MAX_HIGHLIGHTED_STEPS:
            raise ValueError(
                f"Only up to {MAX_HIGHLIGHTED_STEPS} step can be highlighted, "
                f"found {highlight_count}."
            )
        return self


_SAMPLE_STEPS: Final[tuple[dict[str, Any], ...]] = (
    {
        "title": "準備・現状分析",
        "period": "1〜2ヶ月目",
        "sub_heading": "業務可視化書",
        "points": [
            "業務棚卸：現行プロセスの可視化と課題抽出",
            "連携整理：対象システムとデータ要件の定義",
            "方針合意：変革グランドデザインの承認取得",
        ],
    },
    {
        "title": "要件定義・設計",
        "period": "3〜4ヶ月目",
        "sub_heading": "要件定義書",
        "points": [
            "将来像策定：新業務フロー（To-Be）の確定",
            "詳細設計：システム機能・データ移行の設計",
            "効果精査：投資対効果（ROI）の最終確定",
        ],
    },
    {
        "title": "システム移行",
        "period": "5〜7ヶ月目",
        "sub_heading": "移行完了報告書",
        "is_highlighted": True,
        "points": [
            "関門判定：業務移行判定会議の最終承認",
            "基盤構築：新環境構築と本番データ移行完了",
            "障害対策：移行リハーサルと切戻し訓練実施",
        ],
    },
    {
        "title": "トレーニング・導入",
        "period": "8〜9ヶ月目",
        "sub_heading": "導入完了報告書",
        "points": [
            "操作研修：全社・各拠点向けの展開教育",
            "標準周知：業務マニュアルの整備と全社展開",
            "初期支援：現場サポート体制の立ち上げ",
        ],
    },
    {
        "title": "定着・高度化",
        "period": "10〜12ヶ月目",
        "sub_heading": "評価報告書",
        "points": [
            "定着監視：運用モニタリングと継続改善",
            "高度化試行：AI活用による意思決定の加速",
            "次期計画：変革効果測定と次期施策の策定",
        ],
    },
)

_VARIANT_PARTIAL_STEPS: Final[dict[str, Any]] = {
    "steps": [
        {
            "title": "現状調査",
            "period": "1〜2ヶ月目",
            "sub_heading": "調査報告書",
            "points": [
                "業務棚卸：現行プロセスの可視化",
                "課題抽出：ボトルネックの特定",
            ],
        },
        {
            "title": "設計・構築",
            "points": [
                "要件定義：新業務フローの確定",
                "基盤構築：クラウド環境への移行",
            ],
        },
        {
            "title": "定着・運用",
            "sub_heading": "運用手順書",
            "points": [
                "展開研修：現場担当者への教育",
                "定常監視：KPI達成状況の追跡",
            ],
        },
    ],
}

SPEC = TemplateSpec(
    payload_type=Core20Payload,
    supports_split=False,
    description="Process Flow",
    summary_ja="時系列・業務ステップ・フェーズ移行 (2〜5段階、矢羽根フロー＋オープン詳細列)",
    sample_payload={"steps": list(_SAMPLE_STEPS)},
    variant_payloads=(_VARIANT_PARTIAL_STEPS,),
    invalid_payloads=(
        {
            "steps": [
                {**step, "is_highlighted": idx in (0, 1)}
                for idx, step in enumerate(_SAMPLE_STEPS[:3])
            ]
        },
    ),
)

STEP_GAP_X: Final[Length] = Inches(0.140)

CHEVRON_HEIGHT: Final[Length] = Inches(1.050)
CHEVRON_CONTENT_GAP: Final[Length] = Inches(0.220)
CHEVRON_ADJUSTMENT: Final[float] = 0.22
CHEVRON_PAD_Y: Final[Length] = Inches(0.080)
PENTAGON_PAD_LEFT: Final[Length] = Inches(0.120)
CHEVRON_PAD_SIDE: Final[Length] = Inches(0.280)
STEP_TITLE_MAX_LINES: Final[int] = 2

SUB_HEADING_HEIGHT: Final[Length] = Inches(0.320)
SUB_HEADING_RULE_GAP: Final[Length] = Inches(0.040)
SUB_HEADING_ROW_HEIGHT: Final[Length] = Length(
    int(SUB_HEADING_HEIGHT) + int(SUB_HEADING_RULE_GAP) * 2
)

EMPTY_SUB_HEADING_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=Length(0),
    pad_y=Length(0),
    vertical_anchor=MSO_ANCHOR.TOP,
)
BULLET_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=Length(0),
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
    vertical_anchor=MSO_ANCHOR.TOP,
)


def _render_step_chevron(
    slide: Slide,
    idx: int,
    step: ProcessStep,
    box: BoundingBox,
) -> None:
    """Render step pentagon/chevron card with centered white title/period text."""
    bg_color: ColorKey = "accent" if step.is_highlighted else "primary"
    specs: list[ParagraphSpec] = [
        ParagraphSpec(
            step.title,
            SlideMaster.FONT_PT_CARD_TITLE,
            "text_light",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT if step.period else None,
            max_lines=STEP_TITLE_MAX_LINES,
            is_heading=True,
        ),
    ]
    if step.period:
        specs.append(
            ParagraphSpec(
                step.period,
                SlideMaster.FONT_PT_CAPTION,
                "text_light",
                alignment=PP_ALIGN.CENTER,
                is_heading=True,
            )
        )
    style = CardStyle(
        bg_color=bg_color,
        border_color=None,
        pad_x=(PENTAGON_PAD_LEFT if idx == 0 else CHEVRON_PAD_SIDE, CHEVRON_PAD_SIDE),
        pad_y=CHEVRON_PAD_Y,
        shape_type=MSO_SHAPE.PENTAGON if idx == 0 else MSO_SHAPE.CHEVRON,
        adjustment=CHEVRON_ADJUSTMENT,
    )
    ShapeBuilder.add_styled_card(slide, box, specs, style=style)


def _build_sub_heading_cell(step: ProcessStep) -> TableCell:
    """Build a sub-heading table cell with optional step-colored bottom underline."""
    if not step.sub_heading:
        return TableCell((), EMPTY_SUB_HEADING_STYLE)
    headline_color: ColorKey = "accent" if step.is_highlighted else "primary"
    style = TableCellStyle(
        bg_color=None,
        border_bottom=TableBorderSpec(headline_color, SlideMaster.RULE_THICKNESS.pt),
        pad_x=Length(0),
        pad_y=SUB_HEADING_RULE_GAP,
        vertical_anchor=MSO_ANCHOR.BOTTOM,
    )
    spec = ParagraphSpec(
        step.sub_heading,
        SlideMaster.FONT_PT_CARD_TITLE,
        headline_color,
        bold=True,
        alignment=PP_ALIGN.LEFT,
        is_heading=True,
    )
    return TableCell((spec,), style)


def _render_step_detail_table(
    slide: Slide,
    step: ProcessStep,
    table_box: BoundingBox,
    *,
    row_heights: tuple[Length, ...],
    has_sub_heading_row: bool,
) -> None:
    """Render an independent single-column detail table for a process step."""
    bullet_cell = TableCell(
        [ParagraphSpec(pt, bold_lead_in=True, is_bullet=True) for pt in step.points],
        BULLET_CELL_STYLE,
    )
    table_rows = (
        ((_build_sub_heading_cell(step),), (bullet_cell,))
        if has_sub_heading_row
        else ((bullet_cell,),)
    )
    ShapeBuilder.add_table(
        slide,
        table_box,
        table_rows,
        col_widths=(table_box.width,),
        row_heights=row_heights,
    )


def render_core_20(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render full-width horizontal pentagon/chevron flow with independent step detail tables."""
    arrow_lane, content_box = box.split_vertical_top(CHEVRON_HEIGHT, CHEVRON_CONTENT_GAP)
    num_steps = len(payload.steps)
    arrow_grid = arrow_lane.sub_grid(1, num_steps, STEP_GAP_X)
    has_sub_heading_row = any(step.sub_heading for step in payload.steps)
    row_heights: tuple[Length, ...] = (
        (
            SUB_HEADING_ROW_HEIGHT,
            Length(int(content_box.height) - int(SUB_HEADING_ROW_HEIGHT)),
        )
        if has_sub_heading_row
        else (content_box.height,)
    )
    for idx, (step, a_box) in enumerate(zip(payload.steps, arrow_grid, strict=True)):
        _render_step_chevron(slide, idx, step, a_box)
        table_box = BoundingBox(a_box.left, content_box.top, a_box.width, content_box.height)
        _render_step_detail_table(
            slide,
            step,
            table_box,
            row_heights=row_heights,
            has_sub_heading_row=has_sub_heading_row,
        )

"""Renderer for Process Flow slide (CORE-20)."""

from __future__ import annotations

from collections.abc import Sequence
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, PositiveInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    build_bullet_specs,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


MAX_STEP_NUMBER: Final[int] = 10
MIN_STEPS: Final[int] = 2
MAX_STEPS: Final[int] = 5
MAX_POINTS_PER_STEP: Final[int] = 3
MAX_HIGHLIGHTED_STEPS: Final[int] = 1


class ProcessStep(BasePayload):
    """Step definition for Process Flow."""

    step_number: PositiveInt = Field(le=MAX_STEP_NUMBER, description="ステップ番号 (1〜10)")
    title: SafeText = Field(
        description="プロセスステップ見出し (矢羽根内メイン見出し)",
        json_schema_extra={"quota": [18, 16]},
    )
    period: SafeText | None = Field(
        default=None,
        description="フェーズ期間・目安時期ラベル (例: 1〜2ヶ月目)",
        json_schema_extra={"quota": [12, 10]},
    )
    sub_heading: SafeText | None = Field(
        default=None,
        description="下部詳細エリアの成果物・小見出し (例: 業務可視化書)",
        json_schema_extra={"quota": [12, 10]},
    )
    is_highlighted: bool = Field(
        default=False,
        description="最重要ステップ（関門・ボトルネック等）の強調表示フラグ (1スライド最大1点)",
    )
    points: ImmutableSeq[SafeText] = Field(
        min_length=1,
        max_length=MAX_POINTS_PER_STEP,
        description="プロセスステップ詳細ポイント (1〜3点・分割時は1〜2点推奨)",
    )


class Core20Payload(BasePayload):
    """Payload for Process Flow slide (CORE-20)."""

    steps: ImmutableSeq[ProcessStep] = Field(
        min_length=MIN_STEPS,
        max_length=MAX_STEPS,
        description="プロセスステップリスト (2〜5ステップ・分割時は2〜4ステップ推奨)",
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
        "step_number": 1,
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
        "step_number": 2,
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
        "step_number": 3,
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
        "step_number": 4,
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
        "step_number": 5,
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

_SPLIT_SAMPLE_STEPS: Final[tuple[dict[str, Any], ...]] = (
    {
        "step_number": 1,
        "title": "現状分析",
        "period": "1〜2ヶ月目",
        "sub_heading": "業務可視化書",
        "points": [
            "業務棚卸：現行課題の抽出",
            "連携整理：データ要件の定義",
        ],
    },
    {
        "step_number": 2,
        "title": "要件定義・設計",
        "period": "3〜4ヶ月目",
        "sub_heading": "要件定義書",
        "points": [
            "将来像策定：新フローの確定",
            "詳細設計：移行計画の策定",
        ],
    },
    {
        "step_number": 3,
        "title": "システム移行",
        "period": "5〜7ヶ月目",
        "sub_heading": "移行完了報告書",
        "is_highlighted": True,
        "points": [
            "関門判定：移行会議での承認",
            "本番切替：データ移行の実施",
        ],
    },
    {
        "step_number": 4,
        "title": "定着・運用評価",
        "period": "8〜10ヶ月目",
        "sub_heading": "評価報告書",
        "points": [
            "定着監視：運用指標の追跡",
            "効果測定：ROI達成状況の総括",
        ],
    },
)


SPEC = TemplateSpec(
    payload_type=Core20Payload,
    description="Process Flow",
    summary_ja="時系列・業務ステップ・フェーズ移行 (2〜5段階、矢羽根フロー＋オープン詳細列／分割時は縦積み)",
    sample_payload={"steps": list(_SAMPLE_STEPS)},
    secondary_sample_payload={"steps": list(_SPLIT_SAMPLE_STEPS)},
)

STEP_GAP_X: Final[Length] = Inches(0.140)

CHEVRON_HEIGHT: Final[Length] = Inches(1.050)
CHEVRON_CONTENT_GAP: Final[Length] = Inches(0.220)
CHEVRON_ADJUSTMENT: Final[float] = 0.22
CHEVRON_PAD_TOP: Final[Length] = Inches(0.080)
PENTAGON_PAD_LEFT: Final[Length] = Inches(0.120)
CHEVRON_PAD_SIDE: Final[Length] = Inches(0.280)
STEP_TITLE_MAX_LINES: Final[int] = 2

SUB_HEADING_HEIGHT: Final[Length] = Inches(0.320)
SUB_HEADING_RULE_GAP: Final[Length] = Inches(0.040)
RULE_BULLET_GAP: Final[Length] = Inches(0.100)

STACKED_ARROW_GAP: Final[Length] = Inches(0.160)
STACKED_ARROW_W: Final[Length] = Inches(0.320)
STACKED_ARROW_H: Final[Length] = Inches(0.120)
STACKED_HEADER_HEIGHT: Final[Length] = Inches(0.360)
STACKED_HEADER_PAD_Y: Final[Length] = Inches(0.040)
STACKED_BODY_PAD_Y: Final[Length] = Inches(0.060)

_EDGE_PAIR: Final[int] = 2
_MIDPOINT_DIVISOR: Final[int] = 2


def _add_background_shape(
    slide: Slide,
    shape_type: MSO_SHAPE,
    box: BoundingBox,
    bg_color: ColorKey,
    *,
    adjustment: float | None = None,
) -> None:
    """Render an unstyled-text background shape with solid fill and no outline."""
    shape = slide.shapes.add_shape(shape_type, box.left, box.top, box.width, box.height)
    shape.shadow.inherit = False
    shape.fill.solid()
    shape.fill.fore_color.rgb = SlideMaster.COLORS[bg_color]
    shape.line.fill.background()
    if adjustment is not None:
        shape.adjustments[0] = adjustment


def _render_step_chevron(
    slide: Slide,
    idx: int,
    step: ProcessStep,
    box: BoundingBox,
) -> None:
    """Render step background pentagon/chevron and centered white title/period text."""
    shape_type = MSO_SHAPE.PENTAGON if idx == 0 else MSO_SHAPE.CHEVRON
    bg_color: ColorKey = "accent" if step.is_highlighted else "primary"
    _add_background_shape(slide, shape_type, box, bg_color, adjustment=CHEVRON_ADJUSTMENT)

    pad_left = PENTAGON_PAD_LEFT if idx == 0 else CHEVRON_PAD_SIDE
    text_box = BoundingBox(
        Length(int(box.left + pad_left)),
        Length(int(box.top + CHEVRON_PAD_TOP)),
        Length(int(box.width - pad_left - CHEVRON_PAD_SIDE)),
        Length(int(box.height - CHEVRON_PAD_TOP * _EDGE_PAIR)),
    )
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
    ShapeBuilder.add_styled_paragraph_stack(
        slide, text_box, specs, vertical_anchor=MSO_ANCHOR.MIDDLE
    )


def _render_step_details(
    slide: Slide,
    step: ProcessStep,
    box: BoundingBox,
    *,
    reserve_heading_lane: bool,
) -> None:
    """Render open left-aligned sub-heading, underline rule, and bullet points."""
    bullets_box = box
    if reserve_heading_lane:
        sub_box, after_sub = box.split_vertical_top(SUB_HEADING_HEIGHT, SUB_HEADING_RULE_GAP)
        rule_box, bullets_box = after_sub.split_vertical_top(
            SlideMaster.RULE_THICKNESS, RULE_BULLET_GAP
        )
        if step.sub_heading:
            headline_color: ColorKey = "accent" if step.is_highlighted else "primary"
            ShapeBuilder.add_styled_paragraph_stack(
                slide,
                sub_box,
                (
                    ParagraphSpec(
                        step.sub_heading,
                        SlideMaster.FONT_PT_CARD_TITLE,
                        headline_color,
                        bold=True,
                        alignment=PP_ALIGN.LEFT,
                        is_heading=True,
                    ),
                ),
                vertical_anchor=MSO_ANCHOR.BOTTOM,
            )
            ShapeBuilder.add_rect(slide, rule_box, headline_color)

    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        bullets_box,
        build_bullet_specs(step.points, space_after_pt=SlideMaster.SPACE_AFTER_BODY_PT),
    )


def _render_horizontal_flow(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render full-width horizontal pentagon/chevron flow with open detail columns."""
    arrow_lane, content_box = box.split_vertical_top(CHEVRON_HEIGHT, CHEVRON_CONTENT_GAP)
    num_steps = len(payload.steps)
    arrow_grid = arrow_lane.sub_grid(1, num_steps, STEP_GAP_X)
    content_grid = content_box.sub_grid(1, num_steps, STEP_GAP_X)
    has_sub_heading = any(step.sub_heading for step in payload.steps)

    for idx, (step, a_box, c_box) in enumerate(
        zip(payload.steps, arrow_grid, content_grid, strict=True)
    ):
        _render_step_chevron(slide, idx, step, a_box)
        _render_step_details(slide, step, c_box, reserve_heading_lane=has_sub_heading)


def _render_stacked_flow(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render split-pane stacked vertical process steps with downward arrows."""
    steps = payload.steps
    grid = box.sub_grid(len(steps), 1, Length(0), STACKED_ARROW_GAP)
    for idx, (step, step_box) in enumerate(zip(steps, grid, strict=True)):
        accent_color: ColorKey = "accent" if step.is_highlighted else "primary"
        header_box, body_box = step_box.split_vertical_top(STACKED_HEADER_HEIGHT, Length(0))

        hdr_style = CardStyle(
            bg_color=accent_color,
            border_color=None,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=STACKED_HEADER_PAD_Y,
        )
        title_specs: Sequence[ParagraphSpec] = (
            ParagraphSpec(
                step.title,
                SlideMaster.FONT_PT_CARD_TITLE,
                "text_light",
                bold=True,
                is_heading=True,
            ),
        )
        ShapeBuilder.add_styled_card(slide, header_box, title_specs, style=hdr_style)

        body_specs: list[ParagraphSpec] = []
        meta_text = (
            f"{step.sub_heading}  ({step.period})"
            if step.sub_heading and step.period
            else (step.sub_heading if step.sub_heading is not None else step.period)
        )
        if meta_text:
            body_specs.append(
                ParagraphSpec(
                    meta_text,
                    SlideMaster.FONT_PT_LABEL,
                    accent_color,
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT,
                    is_heading=True,
                )
            )
        body_specs.extend(build_bullet_specs(step.points, space_after_pt=None))

        body_style = CardStyle(
            bg_color=None,
            border_color=None,
            bottom_rule_color="accent" if step.is_highlighted else "border",
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=STACKED_BODY_PAD_Y,
        )
        ShapeBuilder.add_styled_card(slide, body_box, body_specs, style=body_style)

        if idx + 1 < len(grid):
            gap_h = int(grid[idx + 1].top - step_box.bottom)
            arrow_left = Length(
                int(step_box.left + (step_box.width - STACKED_ARROW_W) / _MIDPOINT_DIVISOR)
            )
            arrow_top = Length(int(step_box.bottom + (gap_h - STACKED_ARROW_H) / _MIDPOINT_DIVISOR))
            arrow_box = BoundingBox(arrow_left, arrow_top, STACKED_ARROW_W, STACKED_ARROW_H)
            ShapeBuilder.add_arrow(slide, arrow_box, "secondary", direction="down")


def render_core_20(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render sequential steps as horizontal flow pentagons/chevrons or stacked split flow."""
    if box.width < SlideMaster.CONTENT_BOX.width:
        _render_stacked_flow(slide, payload, box)
        return
    _render_horizontal_flow(slide, payload, box)

"""Renderer for Process Flow slide (CORE-20)."""

from __future__ import annotations

from collections.abc import Sequence
from typing import TYPE_CHECKING, Final, override

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field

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
        description="下部詳細エリアの成果物・小見出し (例: 業務可視化書・設定する場合は全ステップで統一必須)",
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

    @override
    def lint_payload(self, *, is_split: bool = False) -> tuple[str, ...]:
        """Warn on multi-step highlighting or inconsistent sub_heading presence across steps."""
        _ = is_split
        issues: list[str] = []
        highlight_count = sum(1 for step in self.steps if step.is_highlighted)
        if highlight_count > MAX_HIGHLIGHTED_STEPS:
            issues.append(
                f"Only up to {MAX_HIGHLIGHTED_STEPS} step should be highlighted, "
                f"found {highlight_count}."
            )
        if len({step.sub_heading is not None for step in self.steps}) > 1:
            issues.append(
                "Step 'sub_heading' should be either present on all steps or omitted on all steps."
            )
        return tuple(issues)


SPEC = TemplateSpec(
    payload_type=Core20Payload,
    supports_split=False,
    description="Process Flow",
    summary_ja="時系列・業務ステップ・フェーズ移行 (2〜5段階、矢羽根フロー＋オープン詳細列)",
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

EMPTY_CELL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color=None,
    pad_x=Length(0),
    pad_y=Length(0),
    vertical_anchor=MSO_ANCHOR.TOP,
)
EMPTY_CELL: Final[TableCell] = TableCell((), EMPTY_CELL_STYLE)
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
    """Render step pentagon/chevron shape with centered white title/period text."""
    bg_color: ColorKey = "accent" if step.is_highlighted else "primary"
    shape_type = MSO_SHAPE.PENTAGON if idx == 0 else MSO_SHAPE.CHEVRON
    pad_x = (PENTAGON_PAD_LEFT if idx == 0 else CHEVRON_PAD_SIDE, CHEVRON_PAD_SIDE)
    specs = (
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
        ParagraphSpec(
            step.period,
            SlideMaster.FONT_PT_CAPTION,
            "text_light",
            alignment=PP_ALIGN.CENTER,
            is_heading=True,
        ),
    )
    ShapeBuilder.add_shape(slide, shape_type, box, bg_color, adjustment=CHEVRON_ADJUSTMENT)
    ShapeBuilder.add_textbox(slide, box.inset(pad_x, CHEVRON_PAD_Y), specs)


def _build_sub_heading_cell(step: ProcessStep) -> TableCell:
    """Build a sub-heading table cell with optional step-colored bottom underline."""
    if not step.sub_heading:
        return EMPTY_CELL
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


def _interleave_gap(cells: Sequence[TableCell]) -> tuple[TableCell, ...]:
    return tuple(
        cell
        for idx, step_cell in enumerate(cells)
        for cell in ((EMPTY_CELL, step_cell) if idx else (step_cell,))
    )


def render_core_20(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render full-width horizontal pentagon/chevron flow with a unified step detail table."""
    arrow_lane, content_box = box.split_vertical_top(CHEVRON_HEIGHT, CHEVRON_CONTENT_GAP)
    num_steps = len(payload.steps)
    arrow_grid = arrow_lane.sub_grid(1, num_steps, STEP_GAP_X)
    for idx, (step, a_box) in enumerate(zip(payload.steps, arrow_grid, strict=True)):
        _render_step_chevron(slide, idx, step, a_box)

    has_sub_heading_row = any(step.sub_heading for step in payload.steps)
    row_heights: tuple[Length, ...] = (
        (
            SUB_HEADING_ROW_HEIGHT,
            Length(int(content_box.height) - int(SUB_HEADING_ROW_HEIGHT)),
        )
        if has_sub_heading_row
        else (content_box.height,)
    )
    col_widths = tuple(
        w
        for idx, a_box in enumerate(arrow_grid)
        for w in ((STEP_GAP_X, a_box.width) if idx else (a_box.width,))
    )
    bullet_row = _interleave_gap(
        [
            TableCell(
                [ParagraphSpec(pt, bold_lead_in=True, is_bullet=True) for pt in step.points],
                BULLET_CELL_STYLE,
            )
            for step in payload.steps
        ]
    )
    table_rows = (
        (_interleave_gap([_build_sub_heading_cell(step) for step in payload.steps]), bullet_row)
        if has_sub_heading_row
        else (bullet_row,)
    )
    ShapeBuilder.add_table(
        slide,
        content_box,
        table_rows,
        col_widths=col_widths,
        row_heights=row_heights,
    )

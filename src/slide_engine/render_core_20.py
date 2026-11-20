"""Renderer for Process Flow slide (CORE-20)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final

from pptx.util import Inches, Length
from pydantic import Field, PositiveInt

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ProcessStep(BasePayload):
    """Step definition for Process Flow."""

    step_number: PositiveInt = Field(le=10, description="ステップ番号 (1〜10)")
    title: SafeText = Field(description="プロセスステップ見出し")
    description: SafeText = Field(description="プロセスステップ説明本文")


class Core20Payload(BasePayload):
    """Payload for Process Flow slide (CORE-20)."""

    steps: ImmutableSeq[ProcessStep] = Field(
        min_length=2, max_length=5, description="プロセスステップリスト (2〜5ステップ)"
    )


_PROCESS_STEPS: list[dict[str, Any]] = [
    {
        "step_number": i,
        "title": f"工程 {i}: 基盤構築",
        "description": f"第{i}群の自動デプロイと監視確立",
    }
    for i in range(1, 6)
]

SPEC = TemplateSpec(
    payload_type=Core20Payload,
    description="Process Flow",
    summary_ja="時系列・業務ステップ・フェーズ移行 (2〜5段階)",
    sample_payload={"steps": _PROCESS_STEPS[:4]},
    secondary_sample_payload={"steps": _PROCESS_STEPS},
    extra_sample_payloads=[{"steps": _PROCESS_STEPS}],
)

MIN_STEP_COL_WIDTH: Final[Length] = Inches(1.650)
STEP_GAP_X: Final[Length] = Inches(0.260)
STEP_HEADER_HEIGHT: Final[Length] = Inches(0.340)
ARROW_HEIGHT: Final[Length] = Inches(0.280)
ARROW_WIDTH_RATIO: Final[float] = 0.55
STEP_CARD_STYLE: Final[CardStyle] = CardStyle(header_bg="primary", header_height=STEP_HEADER_HEIGHT)


def render_core_20(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render sequential steps with headed cards and intra-row flow arrows."""
    grid = box.adaptive_grid(len(payload.steps), MIN_STEP_COL_WIDTH, STEP_GAP_X, balance_rows=False)
    for idx, (step, step_box) in enumerate(zip(payload.steps, grid, strict=True)):
        ShapeBuilder.add_headed_card(
            slide,
            step_box,
            [
                ParagraphSpec(
                    f"STEP {step.step_number:02d}",
                    SlideMaster.FONT_PT_CAPTION,
                    "text_light",
                    bold=True,
                    is_heading=True,
                ),
            ],
            [
                ParagraphSpec(
                    step.title,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "primary",
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                    is_heading=True,
                ),
                ParagraphSpec(step.description, SlideMaster.FONT_PT_BODY, "text_dark"),
            ],
            style=STEP_CARD_STYLE,
        )
        if idx + 1 < len(grid) and grid[idx + 1].top == step_box.top:
            gap_w = int(grid[idx + 1].left - step_box.right)
            arrow_w = Length(int(gap_w * ARROW_WIDTH_RATIO))
            arrow_h = clamp_length(ARROW_HEIGHT, max_val=step_box.height)
            arrow_box = BoundingBox(
                Length(int(step_box.right + (gap_w - int(arrow_w)) / 2)),
                Length(int(step_box.top + (step_box.height - arrow_h) / 2)),
                arrow_w,
                arrow_h,
            )
            ShapeBuilder.add_arrow(slide, arrow_box, "secondary", direction="right")

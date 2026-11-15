"""Renderer for Process Flow slide (CORE-20)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final

from pptx.util import Inches
from pydantic import Field, StrictInt

from slide_engine.core_base import BoundingBox, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import BasePayload, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ProcessStep(BasePayload):
    """Step definition for Process Flow."""

    step_number: StrictInt = Field(ge=1, le=10, description="ステップ番号 (1〜10)")
    title: SafeText = Field(description="プロセスステップ見出し")
    description: SafeText = Field(description="プロセスステップ説明本文")


class Core20Payload(BasePayload):
    """Payload for Process Flow slide (CORE-20)."""

    steps: list[ProcessStep] = Field(
        min_length=2, max_length=6, description="プロセスステップリスト (2〜6ステップ)"
    )


_PROCESS_STEPS: list[dict[str, Any]] = [
    {
        "step_number": i,
        "title": f"工程 {i}: 基盤構築",
        "description": f"第{i}群の自動デプロイと監視確立",
    }
    for i in range(1, 7)
]

SPEC = TemplateSpec(
    payload_type=Core20Payload,
    description="Process Flow",
    summary_ja="時系列・業務ステップ・フェーズ移行 (2〜6段階)",
    sample_payload={"steps": _PROCESS_STEPS[:4]},
    secondary_sample_payload={"steps": _PROCESS_STEPS},
)

MIN_STEP_COL_WIDTH = Inches(1.650)
STEP_LABEL_SPACE_AFTER_PT: Final[float] = 2.0
TITLE_SPACE_AFTER_PT: Final[float] = 4.0


def render_core_20(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render sequential steps using adaptive row/column grid layout."""
    grid = box.adaptive_grid(
        len(payload.steps), MIN_STEP_COL_WIDTH, SlideMaster.GRID_GAP, balance_rows=False
    )
    for step, step_box in zip(payload.steps, grid, strict=True):
        ShapeBuilder.add_styled_card(
            slide,
            step_box,
            [
                ParagraphSpec(
                    f"STEP {step.step_number:02d}",
                    SlideMaster.FONT_PT_CAPTION,
                    "secondary",
                    bold=True,
                    space_after_pt=STEP_LABEL_SPACE_AFTER_PT,
                ),
                ParagraphSpec(
                    step.title,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "primary",
                    bold=True,
                    space_after_pt=TITLE_SPACE_AFTER_PT,
                ),
                ParagraphSpec(step.description, SlideMaster.FONT_PT_BODY, "text_dark"),
            ],
        )

"""Renderer for Process Flow slide (CORE-20).

Renders sequential timeline or procedural steps with badges
and cards. Automatically adapts from single-row horizontal flow
to multi-row grid when rendered inside narrow split panes.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pptx.util import Inches
from pydantic import Field

from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
)
from slide_engine.models import BasePayload, SafeText, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class ProcessStep(BasePayload):
    """Step definition for Process Flow."""

    step_number: int = Field(ge=1, le=10, description="ステップ番号 (1〜10)")
    title: ShortText = Field(description="プロセスステップ見出し")
    description: SafeText = Field(description="プロセスステップ説明本文")


class Core20Payload(BasePayload):
    """Payload for Process Flow slide (CORE-20)."""

    steps: list[ProcessStep] = Field(
        min_length=2,
        max_length=6,
        description="プロセスステップリスト (2〜6ステップ)",
    )


_SAMPLE_CORE20: dict[str, Any] = {
    "steps": [
        {
            "step_number": i,
            "title": f"工程 {i}: 基盤構築",
            "description": f"マイクロサービス第{i}群の自動デプロイと統合監視の確立",
        }
        for i in range(1, 5)
    ]
}

_SAMPLE_CORE20_SPLIT: dict[str, Any] = {
    "steps": [
        {
            "step_number": i,
            "title": f"工程 {i}: 基盤構築",
            "description": f"マイクロサービス第{i}群の自動デプロイと統合監視の確立",
        }
        for i in range(1, 7)
    ]
}

_INVALID_SAMPLES_CORE20: list[dict[str, Any]] = [
    {"steps": [{"step_number": 1, "title": "A", "description": "B"}]},  # Violates min_length=2
    {
        "steps": [
            {"step_number": i, "title": f"Step {i}", "description": "Desc"}
            for i in range(1, 8)  # Violates max_length=6
        ]
    },
    {
        "steps": [
            {"step_number": 0, "title": "工程 1", "description": "説明 1"},
            {"step_number": 2, "title": "工程 2", "description": "説明 2"},
        ]
    },  # Violates ge=1 for step_number
    {
        "steps": [
            {"step_number": 1, "title": "工程 1", "description": "説明 1"},
            {"step_number": 11, "title": "工程 2", "description": "説明 2"},
        ]
    },  # Violates le=10 for step_number
]

SPEC = TemplateSpec(
    payload_type=Core20Payload,
    supports_split=True,
    description="Process Flow",
    summary_ja="時系列・業務ステップ・フェーズ移行 (2〜6段階)",
    sample_payload=_SAMPLE_CORE20,
    split_sample_payload=_SAMPLE_CORE20_SPLIT,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE20,
)


# Process Flow Layout Constants
MIN_STEP_COL_WIDTH = Inches(1.650)


def _render_process_step_card(
    slide: Slide,
    step: ProcessStep,
    step_box: BoundingBox,
) -> None:
    """Render an individual process step card and its typography stack."""
    ShapeBuilder.add_card(
        slide,
        step_box,
        bg_color=SlideMaster.COLORS["bg_light"],
        border_color=SlideMaster.COLORS["border"],
        border_width_pt=1.0,
    )

    inner_box = step_box.inset(
        SlideMaster.CARD_PADDING_X,
        SlideMaster.CARD_PADDING_Y,
    )

    ShapeBuilder.add_styled_paragraph_stack(
        slide,
        inner_box,
        [
            ParagraphSpec(
                text=f"STEP {step.step_number:02d}",
                font_pt=SlideMaster.FONT_PT_CAPTION,
                color_key="secondary",
                bold=True,
                space_after_pt=2.0,
            ),
            ParagraphSpec(
                text=step.title,
                font_pt=SlideMaster.FONT_PT_CARD_TITLE,
                color_key="primary",
                bold=True,
                space_after_pt=4.0,
            ),
            ParagraphSpec(
                text=step.description,
                font_pt=SlideMaster.FONT_PT_BODY,
                color_key="text_dark",
            ),
        ],
    )


def render_core_20(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render sequential steps using adaptive row/column grid layout.

    Args:
        slide: Target slide.
        payload: Core20Payload instance.
        box: Content BoundingBox.
    """
    grid = box.adaptive_grid(
        num_items=len(payload.steps),
        min_col_width=MIN_STEP_COL_WIDTH,
        gap_x=SlideMaster.GRID_GAP,
        gap_y=SlideMaster.GRID_GAP,
        balance_rows=False,
    )

    for step, step_box in zip(payload.steps, grid, strict=False):
        _render_process_step_card(slide, step, step_box)

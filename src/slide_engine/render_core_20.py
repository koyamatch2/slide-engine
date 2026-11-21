"""Renderer for Process Flow slide (CORE-20)."""

from __future__ import annotations

from collections.abc import Sequence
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
    title: SafeText = Field(
        description="プロセスステップ見出し", json_schema_extra={"quota": [18, 16]}
    )
    points: ImmutableSeq[SafeText] = Field(
        min_length=1,
        max_length=3,
        description="プロセスステップ詳細ポイント (1〜3点・分割時は1〜2点推奨)",
    )


class Core20Payload(BasePayload):
    """Payload for Process Flow slide (CORE-20)."""

    steps: ImmutableSeq[ProcessStep] = Field(
        min_length=2,
        max_length=5,
        description="プロセスステップリスト (2〜5ステップ・分割時は2〜4ステップ推奨)",
    )


def _process_steps(num_steps: int, num_points: int) -> dict[str, Any]:
    return {
        "steps": [
            {
                "step_number": i,
                "title": f"工程 {i}: 基盤構築",
                "points": [
                    f"自動配備：第{i}群の監視確立 (項目{p})" for p in range(1, num_points + 1)
                ],
            }
            for i in range(1, num_steps + 1)
        ]
    }


SPEC = TemplateSpec(
    payload_type=Core20Payload,
    description="Process Flow",
    summary_ja="時系列・業務ステップ・フェーズ移行 (2〜5段階)",
    sample_payload=_process_steps(5, 3),
    secondary_sample_payload=_process_steps(4, 2),
    extra_sample_payloads=[_process_steps(3, 2)],
)

STEP_GAP_X: Final[Length] = Inches(0.260)
STEP_HEADER_HEIGHT: Final[Length] = Inches(0.340)
ARROW_HEIGHT: Final[Length] = Inches(0.280)
ARROW_WIDTH_RATIO: Final[float] = 0.55
STACKED_ARROW_GAP: Final[Length] = Inches(0.200)
STACKED_ARROW_W: Final[Length] = Inches(0.320)
STACKED_ARROW_H: Final[Length] = Inches(0.120)
WIDE_CARD_STYLE: Final[CardStyle] = CardStyle(header_bg="primary", header_height=STEP_HEADER_HEIGHT)
STACKED_CARD_STYLE: Final[CardStyle] = CardStyle(
    header_bg="primary", header_height=SlideMaster.HEADER_BAND_HEIGHT
)


def _bullet_specs(points: Sequence[str], *, bullet_gap: float | None) -> list[ParagraphSpec]:
    last_idx = len(points) - 1
    return [
        ParagraphSpec(
            f"•  {pt}",
            SlideMaster.FONT_PT_BODY,
            "text_dark",
            bold_lead_in=True,
            space_after_pt=None if idx == last_idx else bullet_gap,
            hanging_indent_pt=SlideMaster.BULLET_HANGING_INDENT_PT,
        )
        for idx, pt in enumerate(points)
    ]


def _draw_step_arrow(
    slide: Slide, curr_box: BoundingBox, next_box: BoundingBox, *, is_split: bool
) -> None:
    if is_split:
        gap_h = int(next_box.top - curr_box.bottom)
        arrow_box = BoundingBox(
            Length(int(curr_box.left + (curr_box.width - STACKED_ARROW_W) / 2)),
            Length(int(curr_box.bottom + (gap_h - STACKED_ARROW_H) / 2)),
            STACKED_ARROW_W,
            STACKED_ARROW_H,
        )
        ShapeBuilder.add_arrow(slide, arrow_box, "secondary", direction="down")
        return
    gap_w = int(next_box.left - curr_box.right)
    arrow_w = Length(int(gap_w * ARROW_WIDTH_RATIO))
    arrow_h = clamp_length(ARROW_HEIGHT, max_val=curr_box.height)
    arrow_box = BoundingBox(
        Length(int(curr_box.right + (gap_w - int(arrow_w)) / 2)),
        Length(int(curr_box.top + (curr_box.height - arrow_h) / 2)),
        arrow_w,
        arrow_h,
    )
    ShapeBuilder.add_arrow(slide, arrow_box, "secondary", direction="right")


def render_core_20(slide: Slide, payload: Core20Payload, box: BoundingBox) -> None:
    """Render sequential steps as horizontal flow or stacked split flow."""
    is_split = box.width < SlideMaster.CONTENT_BOX.width
    grid = (
        box.sub_grid(len(payload.steps), 1, Inches(0), STACKED_ARROW_GAP)
        if is_split
        else box.sub_grid(1, len(payload.steps), STEP_GAP_X)
    )
    card_style = STACKED_CARD_STYLE if is_split else WIDE_CARD_STYLE
    for idx, (step, step_box) in enumerate(zip(payload.steps, grid, strict=True)):
        if is_split:
            header_specs = [
                ParagraphSpec(
                    f"STEP {step.step_number:02d}  {step.title}",
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "text_light",
                    bold=True,
                    is_heading=True,
                ),
            ]
            body_specs = _bullet_specs(step.points, bullet_gap=None)
        else:
            header_specs = [
                ParagraphSpec(
                    f"STEP {step.step_number:02d}",
                    SlideMaster.FONT_PT_BODY,
                    "text_light",
                    bold=True,
                    is_heading=True,
                ),
            ]
            body_specs = [
                ParagraphSpec(
                    step.title,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    "primary",
                    bold=True,
                    space_after_pt=SlideMaster.SPACE_AFTER_TITLE_PT,
                    max_lines=2,
                    is_heading=True,
                ),
                *_bullet_specs(step.points, bullet_gap=SlideMaster.SPACE_AFTER_BODY_PT),
            ]
        ShapeBuilder.add_headed_card(slide, step_box, header_specs, body_specs, style=card_style)
        if idx + 1 < len(grid):
            _draw_step_arrow(slide, step_box, grid[idx + 1], is_split=is_split)

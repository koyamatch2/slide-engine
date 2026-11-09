"""Renderer for Data Table slide (CORE-10).

Renders dynamic, structured tables with automated column distribution,
row highlighting, and cell typography scaling.
"""

from __future__ import annotations

from typing import TYPE_CHECKING, Any

from pydantic import Field, model_validator

from slide_engine.core_base import BoundingBox, ShapeBuilder
from slide_engine.models import BasePayload, SafeText, ShortText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class Core10Payload(BasePayload):
    """Payload for Data Table slide (CORE-10)."""

    headers: list[ShortText] = Field(
        min_length=1,
        max_length=8,
        description="テーブル列ヘッダー ({num_cols}列)",
    )
    rows: list[list[SafeText]] = Field(
        min_length=1,
        max_length=15,
        description="テーブルデータセル ({num_cols}列 × {num_rows}行)",
    )
    highlight_row_index: int | None = Field(
        default=None,
        ge=0,
        description="強調表示する行インデックス (0始まり)",
    )

    @model_validator(mode="after")
    def validate_table_integrity(self) -> Core10Payload:
        """Validate column count consistency and highlight index."""
        col_count = len(self.headers)
        for r_idx, row in enumerate(self.rows):
            if len(row) != col_count:
                raise ValueError(
                    f"Row {r_idx} column count ({len(row)}) does not match headers count ({col_count})."
                )
        if self.highlight_row_index is not None and self.highlight_row_index >= len(self.rows):
            raise ValueError(
                f"highlight_row_index ({self.highlight_row_index}) exceeds total row count ({len(self.rows)})."
            )
        return self


_SAMPLE_CORE10: dict[str, Any] = {
    "headers": [f"指標 {c}" for c in range(1, 5)],
    "rows": [[f"値{r}-{c}" for c in range(1, 5)] for r in range(1, 7)],
    "highlight_row_index": 0,
}

_SAMPLE_CORE10_SPLIT: dict[str, Any] = {
    "headers": [f"評価指標 {c}" for c in range(1, 7)],
    "rows": [[f"データ {r}-{c}" for c in range(1, 7)] for r in range(1, 11)],
    "highlight_row_index": 0,
}

_INVALID_SAMPLES_CORE10: list[dict[str, Any]] = [
    {"headers": [], "rows": [["1"]]},  # Violates min_length=1 for headers
    {"headers": ["A"], "rows": []},  # Violates min_length=1 for rows
    {"headers": ["A", "B"], "rows": [["1"]]},  # Row column count mismatch
    {"headers": ["A"], "rows": [["1"]], "highlight_row_index": 5},  # Highlight index out of bounds
    {
        "headers": [f"指標 {c}" for c in range(1, 10)],
        "rows": [[f"値 {c}" for c in range(1, 10)]],
    },  # Violates max_length=8 for headers
    {
        "headers": ["指標 1"],
        "rows": [[f"値 {r}"] for r in range(1, 17)],
    },  # Violates max_length=15 for rows
]

SPEC = TemplateSpec(
    payload_type=Core10Payload,
    supports_split=True,
    description="Data Table",
    summary_ja="可変構造化表 (1〜8列 × 1〜15行)・特定行ハイライト",
    sample_payload=_SAMPLE_CORE10,
    split_sample_payload=_SAMPLE_CORE10_SPLIT,
    invalid_sample_payloads=_INVALID_SAMPLES_CORE10,
)


def render_core_10(slide: Slide, payload: Core10Payload, box: BoundingBox) -> None:
    """Render structured data table matching bounding box dimensions.

    Args:
        slide: Target slide.
        payload: Core10Payload instance.
        box: Content BoundingBox.
    """
    ShapeBuilder.add_styled_table(
        slide=slide,
        box=box,
        headers=payload.headers,
        rows=payload.rows,
        highlight_row_index=payload.highlight_row_index,
    )

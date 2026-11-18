"""Renderer for Data Table slide (CORE-10)."""

from __future__ import annotations

from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import PP_ALIGN
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import BoundingBox, ColorKey, ParagraphSpec, ShapeBuilder, SlideMaster
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide


class Core10Payload(BasePayload):
    """Payload for Data Table slide (CORE-10)."""

    headers: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=6, description="テーブル列ヘッダー ({num_headers}列)"
    )
    rows: ImmutableSeq[ImmutableSeq[SafeText]] = Field(
        min_length=1,
        max_length=10,
        description="テーブルデータセル ({num_headers}列 × {num_rows}行)",
    )
    highlight_row_index: NonNegativeInt | None = Field(
        default=None, description="強調表示する行インデックス (0始まり)"
    )

    @model_validator(mode="after")
    def validate_table_integrity(self) -> Self:
        """Validate column count consistency and highlight index."""
        col_count = len(self.headers)
        for r_idx, row in enumerate(self.rows):
            if len(row) != col_count:
                raise ValueError(f"Row {r_idx} column count ({len(row)}) != headers ({col_count}).")
        if self.highlight_row_index is not None and self.highlight_row_index >= len(self.rows):
            raise ValueError(f"highlight_row_index ({self.highlight_row_index}) out of bounds.")
        return self


def _table_sample(cols: int, rows: int) -> dict[str, Any]:
    return {
        "headers": [f"指標 {c}" for c in range(1, cols + 1)],
        "rows": [[f"値{r}-{c}" for c in range(1, cols + 1)] for r in range(1, rows + 1)],
        "highlight_row_index": 0,
    }


SPEC = TemplateSpec(
    payload_type=Core10Payload,
    description="Data Table",
    summary_ja="可変構造化表 (1〜6列 × 1〜10行)・特定行ハイライト",
    sample_payload=_table_sample(4, 6),
    secondary_sample_payload=_table_sample(6, 10),
    invalid_sample_payloads=[
        {"headers": ["A", "B"], "rows": [["1"]]},
        {"headers": ["A"], "rows": [["1"]], "highlight_row_index": 5},
    ],
)

COMPACT_ROW_THRESHOLD: Final[int] = 8
COMPACT_COL_THRESHOLD: Final[int] = 4
HIGHLIGHT_ROW_COLORS: Final[tuple[ColorKey, ColorKey]] = ("primary", "fallback_bg")
STRIPE_ROW_COLORS: Final[tuple[tuple[ColorKey, ColorKey], tuple[ColorKey, ColorKey]]] = (
    ("text_dark", "bg_white"),
    ("text_dark", "bg_light"),
)


def render_core_10(slide: Slide, payload: Core10Payload, box: BoundingBox) -> None:
    """Render structured data table matching bounding box dimensions."""
    is_compact = (
        len(payload.rows) > COMPACT_ROW_THRESHOLD
        or len(payload.headers) > COMPACT_COL_THRESHOLD
        or box.width < SlideMaster.CONTENT_BOX.width
    )
    cell_pt = SlideMaster.FONT_PT_TABLE_COMPACT if is_compact else SlideMaster.FONT_PT_TABLE_CELL
    header_row: list[tuple[ParagraphSpec, ColorKey]] = [
        (
            ParagraphSpec(
                h,
                SlideMaster.FONT_PT_TABLE_HEADER,
                "text_light",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                max_lines=1,
                is_heading=True,
            ),
            "primary",
        )
        for h in payload.headers
    ]
    data_rows: list[list[tuple[ParagraphSpec, ColorKey]]] = []
    for r_idx, row_data in enumerate(payload.rows):
        is_hl = payload.highlight_row_index == r_idx
        fg, bg = HIGHLIGHT_ROW_COLORS if is_hl else STRIPE_ROW_COLORS[r_idx % 2]
        data_rows.append(
            [
                (ParagraphSpec(val, cell_pt, fg, bold=is_hl, is_heading=False), bg)
                for val in row_data
            ]
        )
    ShapeBuilder.add_table(slide, box, [header_row, *data_rows])

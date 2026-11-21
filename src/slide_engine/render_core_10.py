"""Renderer for Data Table slide (CORE-10)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Annotated, Any, Final, Literal, Self

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide

MIN_COL_WIDTH_WEIGHT: Final[int] = 1
MAX_COL_WIDTH_WEIGHT: Final[int] = 4
MIN_COL_RATIO_DENOM: Final[int] = 5
MAX_TABLE_ROW_HEIGHT: Final[Length] = Inches(0.720)
type TableAlignment = Literal["left", "center", "right"]
type ColWidthWeight = Annotated[int, Field(ge=MIN_COL_WIDTH_WEIGHT, le=MAX_COL_WIDTH_WEIGHT)]


class Core10Payload(BasePayload):
    """Payload for Data Table slide (CORE-10)."""

    headers: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=5, description="テーブル列ヘッダー"
    )
    rows: ImmutableSeq[ImmutableSeq[SafeText]] = Field(
        min_length=1,
        max_length=8,
        description="テーブルデータセル",
    )
    highlight_row_index: NonNegativeInt | None = Field(
        default=None, description="強調表示する行インデックス (0始まり・highlight_col_indexと排他)"
    )
    highlight_col_index: NonNegativeInt | None = Field(
        default=None, description="強調表示する列インデックス (0始まり・highlight_row_indexと排他)"
    )
    col_alignments: ImmutableSeq[TableAlignment] | None = Field(
        default=None,
        description="列ごとの文字揃え指定 (left, center, right・列数一致必須)",
    )
    col_widths: ImmutableSeq[ColWidthWeight] | None = Field(
        default=None,
        description="列ごとの幅比率ウェイト (1〜4の整数・列数一致・最小比率20%以上／2〜4列向け、幅広列は幅比に応じ推奨文字数拡張可)",
    )

    @model_validator(mode="after")
    def validate_table_integrity(self) -> Self:
        """Validate column count consistency, alignment/width lengths, ratio, and highlight indices."""
        col_count = len(self.headers)
        for r_idx, row in enumerate(self.rows):
            if len(row) != col_count:
                raise ValueError(f"Row {r_idx} column count ({len(row)}) != headers ({col_count}).")
        if self.highlight_row_index is not None and self.highlight_col_index is not None:
            raise ValueError("Cannot specify both highlight_row_index and highlight_col_index.")
        for idx, limit, name in (
            (self.highlight_row_index, len(self.rows), "highlight_row_index"),
            (self.highlight_col_index, col_count, "highlight_col_index"),
        ):
            if idx is not None and idx >= limit:
                raise ValueError(f"{name} ({idx}) out of bounds.")
        for seq, name in (
            (self.col_alignments, "col_alignments"),
            (self.col_widths, "col_widths"),
        ):
            if seq is not None and len(seq) != col_count:
                raise ValueError(f"{name} length ({len(seq)}) != headers ({col_count}).")
        if self.col_widths is not None and min(self.col_widths) * MIN_COL_RATIO_DENOM < sum(
            self.col_widths
        ):
            raise ValueError("col_widths minimum column ratio must be >= 20%.")
        return self


def _table_sample(cols: int, rows: int) -> dict[str, Any]:
    return {
        "headers": [f"指標 {c}" for c in range(1, cols + 1)],
        "rows": [[f"値{r}-{c}" for c in range(1, cols + 1)] for r in range(1, rows + 1)],
        "highlight_row_index": 0,
    }


_COMPARISON_MATRIX_SAMPLE: dict[str, Any] = {
    "headers": ["評価軸", "案A (現行延長)", "案B (推奨: 統合)", "案C (全面刷新)"],
    "rows": [
        ["導入コスト", "○", "◎", "△"],
        ["開発期間", "◎", "○", "×"],
        ["拡張性", "×", "◎", "◎"],
        ["運用負荷", "△", "◎", "○"],
    ],
    "highlight_col_index": 2,
    "col_alignments": ["left", "center", "center", "center"],
    "col_widths": [3, 3, 4, 4],
}

SPEC = TemplateSpec(
    payload_type=Core10Payload,
    description="Data Table",
    summary_ja="可変構造化表・評価比較マトリクス (1〜5列 × 1〜8行)・行/列ハイライト・列揃え・列幅比率",
    sample_payload=_table_sample(5, 8),
    extra_sample_payloads=[_table_sample(4, 6), _COMPARISON_MATRIX_SAMPLE],
    invalid_sample_payloads=[
        {"headers": ["A", "B"], "rows": [["1"]]},
        {"headers": ["A"], "rows": [["1"]], "highlight_row_index": 5},
        {
            "headers": ["A", "B"],
            "rows": [["1", "2"]],
            "highlight_row_index": 0,
            "highlight_col_index": 1,
        },
        {"headers": ["A"], "rows": [["1"]], "highlight_col_index": 2},
        {"headers": ["A", "B"], "rows": [["1", "2"]], "col_alignments": ["left"]},
        {"headers": ["A", "B"], "rows": [["1", "2"]], "col_widths": [1, 1, 1]},
        {"headers": ["A", "B", "C"], "rows": [["1", "2", "3"]], "col_widths": [1, 2, 3]},
        {"headers": ["A", "B"], "rows": [["1", "2"]], "col_widths": [2, 5]},
    ],
)

COMPACT_ROW_THRESHOLD: Final[int] = 6
COMPACT_COL_THRESHOLD: Final[int] = 4
ALIGNMENT_MAP: Final[Mapping[TableAlignment, PP_ALIGN]] = MappingProxyType(
    {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
    }
)
HIGHLIGHT_CELL_COLORS: Final[tuple[ColorKey, ColorKey]] = ("primary", "highlight_bg")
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
                is_heading=True,
            ),
            "accent" if c_idx == payload.highlight_col_index else "primary",
        )
        for c_idx, h in enumerate(payload.headers)
    ]
    alignments = (
        tuple(ALIGNMENT_MAP[a] for a in payload.col_alignments)
        if payload.col_alignments is not None
        else None
    )
    data_rows: list[list[tuple[ParagraphSpec, ColorKey]]] = []
    for r_idx, row_data in enumerate(payload.rows):
        row_cells: list[tuple[ParagraphSpec, ColorKey]] = []
        for c_idx, val in enumerate(row_data):
            is_hl = payload.highlight_row_index == r_idx or payload.highlight_col_index == c_idx
            fg, bg = HIGHLIGHT_CELL_COLORS if is_hl else STRIPE_ROW_COLORS[r_idx % 2]
            align = alignments[c_idx] if alignments is not None else None
            row_cells.append((ParagraphSpec(val, cell_pt, fg, bold=is_hl, alignment=align), bg))
        data_rows.append(row_cells)
    table_h = clamp_length(int(MAX_TABLE_ROW_HEIGHT) * (len(payload.rows) + 1), max_val=box.height)
    table_box = BoundingBox(box.left, box.top, box.width, table_h)
    ShapeBuilder.add_table(
        slide, table_box, [header_row, *data_rows], col_weights=payload.col_widths
    )

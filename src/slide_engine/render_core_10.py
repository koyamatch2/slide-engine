"""Renderer for Data Table slide (CORE-10)."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from types import MappingProxyType
from typing import TYPE_CHECKING, Annotated, Final, Literal, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, NonNegativeInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
)
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide

MIN_COL_WIDTH_WEIGHT: Final[int] = 1
MAX_COL_WIDTH_WEIGHT: Final[int] = 4
MIN_COL_RATIO_DENOM: Final[int] = 5
type TableAlignment = Literal["left", "center", "right"]
type ColWidthWeight = Annotated[int, Field(ge=MIN_COL_WIDTH_WEIGHT, le=MAX_COL_WIDTH_WEIGHT)]


class Core10Payload(BasePayload):
    """Payload for Data Table slide (CORE-10)."""

    unit: SafeText | None = Field(
        default=None,
        description="テーブル右上の単位表記 (例: 億円、%)",
        json_schema_extra={"quota": [18, 14]},
    )
    headers: ImmutableSeq[SafeText] = Field(
        min_length=1, max_length=5, description="テーブル列ヘッダー"
    )
    rows: ImmutableSeq[ImmutableSeq[SafeText]] = Field(
        min_length=1,
        max_length=5,
        description="テーブルデータセル",
    )
    has_row_header: bool = Field(
        default=True,
        description="1列目を行見出し (Row Header: 淡色背景・太字) として扱うか (2列以上の表で有効)",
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
            raise ValueError(
                f"col_widths minimum column ratio must be >= {100 / MIN_COL_RATIO_DENOM:g}%."
            )
        return self


SPEC = TemplateSpec(
    payload_type=Core10Payload,
    supports_split=False,
    description="Data Table",
    summary_ja="可変構造化表・評価比較マトリクス (1〜5列 × 1〜5行・単体全幅専用)・単位表記・行見出し・行/列ハイライト・列揃え・列幅比率",
    sample_payload={
        "unit": "億円、満足度は5段階評価",
        "headers": [
            "評価項目",
            "A案 (現行踏襲)",
            "B案 (中規模改修)",
            "C案 (フルスクラッチ)",
            "D案 (SaaS導入)",
        ],
        "rows": [
            ["初期投資", "3.2", "5.5", "12.0 ★", "4.0"],
            ["移行期間", "なし", "約3ヶ月", "約6ヶ月", "約4ヶ月"],
            ["業務適合度", "低 (適合率55%)", "中 (適合率75%)", "高 (適合率95%)", "中 (適合率70%)"],
            ["運用保守費", "0.8 /年", "1.0 /年", "0.6 /年", "1.4 /年"],
            ["総合評価", "▲ 慎重", "○ 妥協可", "◎ 推奨", "△ 制約有"],
        ],
        "has_row_header": True,
        "highlight_col_index": 3,
        "col_alignments": ["center", "center", "center", "center", "center"],
    },
)

HEADER_MAX_LINES: Final[int] = 2
HEADER_COL_GAP: Final[Length] = Inches(0.020)
HEADER_PAD_Y: Final[Length] = Inches(0.050)
ROW_HEADER_ACCENT_WIDTH: Final[Length] = Inches(0.060)
ALIGNMENT_MAP: Final[Mapping[TableAlignment, PP_ALIGN]] = MappingProxyType(
    {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
    }
)
COL_HIGHLIGHT_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("accent_dark", "accent_bg")
ROW_HIGHLIGHT_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("primary", "highlight_bg")
ROW_HEADER_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("primary", "bg_light")
PLAIN_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("text_dark", None)
STRIPE_ROW_COLORS: Final[
    tuple[tuple[ColorKey, ColorKey | None], tuple[ColorKey, ColorKey | None]]
] = (
    ("text_dark", None),
    ("text_dark", "bg_light"),
)


def _split_columns(
    row_box: BoundingBox,
    num_cols: int,
    col_weights: Sequence[int] | None,
    gap_x: Length,
) -> list[BoundingBox]:
    """Split row_box horizontally into num_cols boxes separated by gap_x."""
    gx = int(gap_x)
    avail_w = int(row_box.width) - gx * (num_cols - 1)
    if col_weights is None:
        col_ws = [avail_w // num_cols] * num_cols
    else:
        w_sum = sum(col_weights)
        col_ws = [(avail_w * w) // w_sum for w in col_weights]
    col_ws[-1] += avail_w - sum(col_ws)
    boxes: list[BoundingBox] = []
    x_cur = int(row_box.left)
    for cw in col_ws:
        boxes.append(BoundingBox(Length(x_cur), row_box.top, Length(cw), row_box.height))
        x_cur += cw + gx
    return boxes


def _resolve_cell_style(
    r_idx: int,
    c_idx: int,
    payload: Core10Payload,
    *,
    use_row_header: bool,
) -> tuple[ColorKey, ColorKey | None, bool]:
    """Resolve foreground color, background color, and bold flag for a data cell."""
    if payload.highlight_col_index == c_idx:
        fg, bg = COL_HIGHLIGHT_CELL_COLORS
        return fg, bg, True
    if payload.highlight_row_index == r_idx:
        fg, bg = ROW_HIGHLIGHT_CELL_COLORS
        return fg, bg, True
    if use_row_header and c_idx == 0:
        fg, bg = ROW_HEADER_CELL_COLORS
        return fg, bg, True
    fg, bg = PLAIN_CELL_COLORS if use_row_header else STRIPE_ROW_COLORS[r_idx % 2]
    return fg, bg, False


def _render_header_row(slide: Slide, header_band_box: BoundingBox, payload: Core10Payload) -> None:
    """Render column header cards separated by narrow vertical white gaps."""
    header_cols = _split_columns(
        header_band_box, len(payload.headers), payload.col_widths, HEADER_COL_GAP
    )
    for c_idx, (col_box, h) in enumerate(zip(header_cols, payload.headers, strict=True)):
        is_hl = c_idx == payload.highlight_col_index
        style = CardStyle(
            bg_color="accent" if is_hl else "primary",
            border_color="accent" if is_hl else None,
            border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
            if is_hl
            else SlideMaster.BORDER_WIDTH_THIN_PT,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=HEADER_PAD_Y,
        )
        spec = ParagraphSpec(
            h,
            SlideMaster.FONT_PT_TABLE_HEADER,
            "text_light",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=HEADER_MAX_LINES,
            is_heading=True,
        )
        ShapeBuilder.add_styled_card(slide, col_box, (spec,), style=style)


def _render_data_rows(slide: Slide, rows_area_box: BoundingBox, payload: Core10Payload) -> None:
    """Render data row cells as open booktabs cards, framing any highlighted column in accent."""
    num_cols = len(payload.headers)
    if (hl_col := payload.highlight_col_index) is not None:
        hl_col_box = _split_columns(rows_area_box, num_cols, payload.col_widths, HEADER_COL_GAP)[
            hl_col
        ]
        ShapeBuilder.add_rect(
            slide,
            hl_col_box,
            "accent_bg",
            "accent",
            border_width_pt=SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT,
        )
    alignments = (
        tuple(ALIGNMENT_MAP[a] for a in payload.col_alignments)
        if payload.col_alignments is not None
        else None
    )
    use_row_header = payload.has_row_header and num_cols > 1
    row_boxes = rows_area_box.sub_grid(len(payload.rows), 1, Length(0), Length(0))
    for r_idx, (row_box, row_data) in enumerate(zip(row_boxes, payload.rows, strict=True)):
        col_boxes = _split_columns(row_box, num_cols, payload.col_widths, HEADER_COL_GAP)
        for c_idx, (cell_box, val) in enumerate(zip(col_boxes, row_data, strict=True)):
            is_hl_col = c_idx == hl_col
            if (
                use_row_header
                and c_idx == 0
                and not is_hl_col
                and payload.highlight_row_index != r_idx
            ):
                accent_box, cell_box = cell_box.split_horizontal_left(
                    ROW_HEADER_ACCENT_WIDTH, Length(0)
                )
                ShapeBuilder.add_rect(slide, accent_box, "primary")
            fg, bg, is_bold = _resolve_cell_style(
                r_idx, c_idx, payload, use_row_header=use_row_header
            )
            style = CardStyle(
                bg_color=None if is_hl_col else bg,
                border_color=None,
                bottom_rule_color=None if is_hl_col else "border",
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )
            spec = ParagraphSpec(
                val,
                SlideMaster.FONT_PT_TABLE_CELL,
                fg,
                bold=is_bold,
                bold_lead_in=True,
                alignment=alignments[c_idx] if alignments is not None else None,
            )
            ShapeBuilder.add_styled_card(slide, cell_box, (spec,), style=style)


def render_core_10(slide: Slide, payload: Core10Payload, box: BoundingBox) -> None:
    """Render structured data table matching bounding box dimensions."""
    table_box = ShapeBuilder.add_unit_header(slide, box, payload.unit)
    num_data_rows = len(payload.rows)
    header_h = Length(
        min(int(table_box.height) // (num_data_rows + 1), int(SlideMaster.TABLE_HEADER_MAX_HEIGHT))
    )
    data_h = Length(
        min(
            (int(table_box.height) - int(header_h)) // num_data_rows,
            int(SlideMaster.TABLE_ROW_MAX_HEIGHT),
        )
    )
    header_band_box, rest = table_box.split_vertical_top(header_h, Length(0))
    rows_area_box = BoundingBox(
        rest.left, rest.top, rest.width, Length(int(data_h) * num_data_rows)
    )

    _render_header_row(slide, header_band_box, payload)
    _render_data_rows(slide, rows_area_box, payload)

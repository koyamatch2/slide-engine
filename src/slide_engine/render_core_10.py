"""Renderer for Data Table slide (CORE-10)."""

from __future__ import annotations

from collections.abc import Mapping
from types import MappingProxyType
from typing import TYPE_CHECKING, Annotated, Any, Final, Literal, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, NonNegativeInt, model_validator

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


_SAMPLE_CORE10: dict[str, Any] = {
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
}

SPEC = TemplateSpec(
    payload_type=Core10Payload,
    supports_split=False,
    supports_takeaway=True,
    description="Data Table",
    summary_ja="可変構造化表・評価比較マトリクス (1〜5列 × 1〜5行・単体全幅専用)・単位表記・行見出し・行/列ハイライト・列揃え・列幅比率",
    sample_payload=_SAMPLE_CORE10,
    variant_payloads=(
        {
            "unit": "億円",
            "headers": ["項目", "現行", "目標", "評価"],
            "rows": [
                ["売上高", "120.5", "185.0", "◎ 達成見込"],
                ["営業利益", "18.2", "32.0", "○ 順調"],
                ["投資額", "4.0", "8.5", "△ 要精査"],
            ],
            "has_row_header": False,
            "highlight_row_index": 1,
            "col_alignments": ["left", "right", "right", "center"],
            "col_widths": [1, 1, 2, 1],
        },
        {
            "headers": ["重点アクション項目"],
            "rows": [
                ["基盤統合：全社データレイクの構築完了"],
                ["業務標準化：主要プロセスの統一運用開始"],
                ["人材育成：社内データアナリストの配置"],
            ],
            "has_row_header": True,
        },
    ),
    invalid_payloads=(
        {**_SAMPLE_CORE10, "rows": [_SAMPLE_CORE10["rows"][0][:-1], *_SAMPLE_CORE10["rows"][1:]]},
        {**_SAMPLE_CORE10, "highlight_row_index": 0},
        {**_SAMPLE_CORE10, "highlight_col_index": None, "highlight_row_index": 5},
        {**_SAMPLE_CORE10, "highlight_col_index": 5},
        {**_SAMPLE_CORE10, "col_alignments": ["center", "center"]},
        {**_SAMPLE_CORE10, "col_widths": [1, 1, 1]},
        {**_SAMPLE_CORE10, "col_widths": [1, 1, 1, 1, 2]},
    ),
)

HEADER_MAX_LINES: Final[int] = 2
DATA_MAX_LINES: Final[int] = 2
UNIT_WIDTH: Final[Length] = Inches(3.400)
TABLE_HEADER_MAX_HEIGHT: Final[Length] = Inches(0.720)
TABLE_ROW_MAX_HEIGHT: Final[Length] = Inches(0.820)
ALIGNMENT_MAP: Final[Mapping[TableAlignment, PP_ALIGN]] = MappingProxyType(
    {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
    }
)
COL_HIGHLIGHT_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("accent", "accent_bg")
ROW_HIGHLIGHT_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("primary", "highlight_bg")
ROW_HEADER_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("primary", "bg_light")
PLAIN_CELL_COLORS: Final[tuple[ColorKey, ColorKey | None]] = ("text_dark", None)
STRIPE_ROW_COLORS: Final[
    tuple[tuple[ColorKey, ColorKey | None], tuple[ColorKey, ColorKey | None]]
] = (
    ("text_dark", None),
    ("text_dark", "bg_light"),
)
HEADER_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
)
BOOKTABS_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "border", SlideMaster.BORDER_WIDTH_THIN_PT
)
ROW_HEADER_LEFT_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "primary", SlideMaster.ACCENT_BAR_WIDTH.pt
)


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


def _build_header_cells(payload: Core10Payload) -> list[TableCell]:
    """Build native TableCell definitions for the column header row."""
    num_cols = len(payload.headers)
    hl_col = payload.highlight_col_index
    cells: list[TableCell] = []
    for c_idx, heading in enumerate(payload.headers):
        is_hl = c_idx == hl_col
        style = TableCellStyle(
            bg_color="accent" if is_hl else "primary",
            border_left=None if c_idx == 0 else HEADER_SEP_BORDER,
            border_right=None if c_idx == num_cols - 1 else HEADER_SEP_BORDER,
            pad_x=SlideMaster.CARD_PADDING_X,
            pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        spec = ParagraphSpec(
            heading,
            SlideMaster.FONT_PT_BODY,
            "text_light",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=HEADER_MAX_LINES,
            is_heading=True,
        )
        cells.append(TableCell((spec,), style))
    return cells


def _build_data_cell(
    r_idx: int,
    c_idx: int,
    val: SafeText,
    payload: Core10Payload,
    alignment: PP_ALIGN | None,
) -> TableCell:
    """Build a single styled data TableCell including booktabs borders."""
    num_cols = len(payload.headers)
    use_row_header = payload.has_row_header and num_cols > 1
    is_hl_col = c_idx == payload.highlight_col_index
    is_hl_row = payload.highlight_row_index == r_idx
    is_row_hdr = use_row_header and c_idx == 0 and not is_hl_col and not is_hl_row

    fg, bg, is_bold = _resolve_cell_style(r_idx, c_idx, payload, use_row_header=use_row_header)
    style = TableCellStyle(
        bg_color=bg,
        border_top=None,
        border_bottom=BOOKTABS_BORDER,
        border_left=ROW_HEADER_LEFT_BORDER if is_row_hdr else None,
        border_right=None,
        pad_x=SlideMaster.CARD_PADDING_X,
        pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    spec = ParagraphSpec(
        val,
        SlideMaster.FONT_PT_LABEL,
        fg,
        bold=is_bold,
        bold_lead_in=True,
        alignment=alignment,
        max_lines=DATA_MAX_LINES,
    )
    return TableCell((spec,), style)


def render_core_10(slide: Slide, payload: Core10Payload, box: BoundingBox) -> None:
    """Render structured data table as a native OpenXML table within bounding box."""
    if payload.unit:
        unit_row, table_box = box.split_vertical_top(
            SlideMaster.UNIT_HEADER_HEIGHT, SlideMaster.UNIT_HEADER_GAP
        )
        ShapeBuilder.add_textbox(
            slide,
            unit_row.align_right(UNIT_WIDTH),
            ParagraphSpec(
                f"(単位: {payload.unit})",
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                alignment=PP_ALIGN.RIGHT,
                max_lines=1,
            ),
        )
    else:
        table_box = box
    num_cols = len(payload.headers)
    num_data_rows = len(payload.rows)
    weights = payload.col_widths or (1,) * num_cols
    col_widths = tuple(b.width for b in table_box.split_horizontal_weights(weights, Length(0)))
    header_h = Length(
        min(int(table_box.height) // (num_data_rows + 1), int(TABLE_HEADER_MAX_HEIGHT))
    )
    data_h = Length(
        min(
            (int(table_box.height) - int(header_h)) // num_data_rows,
            int(TABLE_ROW_MAX_HEIGHT),
        )
    )
    row_heights = (header_h, *(data_h for _ in range(num_data_rows)))
    actual_box = BoundingBox(
        table_box.left,
        table_box.top,
        table_box.width,
        Length(int(header_h) + int(data_h) * num_data_rows),
    )
    alignments = (
        tuple(ALIGNMENT_MAP[a] for a in payload.col_alignments)
        if payload.col_alignments is not None
        else None
    )
    table_rows = [
        _build_header_cells(payload),
        *[
            [
                _build_data_cell(
                    r_idx,
                    c_idx,
                    val,
                    payload,
                    alignments[c_idx] if alignments is not None else None,
                )
                for c_idx, val in enumerate(row_data)
            ]
            for r_idx, row_data in enumerate(payload.rows)
        ],
    ]
    ShapeBuilder.add_table(
        slide, actual_box, table_rows, col_widths=col_widths, row_heights=row_heights
    )

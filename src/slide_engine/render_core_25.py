"""Renderer for Timeline / Roadmap slide (CORE-25)."""

from __future__ import annotations

from collections.abc import Sequence
from itertools import pairwise
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, PositiveInt, model_validator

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

MIN_PERIODS: Final[int] = 3
MAX_PERIODS: Final[int] = 6
MIN_TRACKS: Final[int] = 2
MAX_TRACKS: Final[int] = 5
MAX_ITEMS_PER_TRACK: Final[int] = 4


class RoadmapItem(StrictModel):
    """Single scheduled bar placed across one or more discrete period slots."""

    label: SafeText = Field(description="施策・タスク名称")
    start_period: PositiveInt = Field(le=MAX_PERIODS, description="開始期間インデックス (1始まり)")
    end_period: PositiveInt = Field(
        le=MAX_PERIODS, description="終了期間インデックス (1始まり・start_period以上)"
    )
    is_highlighted: bool = Field(default=False, description="重要施策・クリティカルパス強調フラグ")

    @model_validator(mode="after")
    def validate_period_order(self) -> Self:
        """Ensure start_period does not exceed end_period."""
        if self.start_period > self.end_period:
            raise ValueError(
                f"Item '{self.label}' start_period ({self.start_period}) "
                f"> end_period ({self.end_period})."
            )
        return self


class RoadmapMilestone(StrictModel):
    """Single milestone or decision gate marker placed in a specific period column."""

    label: SafeText = Field(description="節目・意思決定ゲート名称")
    period: PositiveInt = Field(le=MAX_PERIODS, description="対象期間インデックス (1始まり)")


class RoadmapTrack(StrictModel):
    """Single horizontal workstream lane containing non-overlapping schedule bars."""

    name: SafeText = Field(description="ワークストリーム・担当領域名")
    subtitle: SafeText | None = Field(
        default=None, description="担当部門・到達目標等の1行補足 (任意)"
    )
    items: ImmutableSeq[RoadmapItem] = Field(
        min_length=1,
        max_length=MAX_ITEMS_PER_TRACK,
        description="トラック内のスケジュールバー (1〜4件・期間重複不可)",
    )

    @model_validator(mode="after")
    def validate_no_overlapping_items(self) -> Self:
        """Ensure schedule bars within the same track do not overlap."""
        ordered = sorted(self.items, key=lambda item: (item.start_period, item.end_period))
        for prev, curr in pairwise(ordered):
            if curr.start_period <= prev.end_period:
                raise ValueError(
                    f"Track '{self.name}' has overlapping items: "
                    f"'{prev.label}' ({prev.start_period}-{prev.end_period}) and "
                    f"'{curr.label}' ({curr.start_period}-{curr.end_period})."
                )
        return self


class Core25Payload(BasePayload):
    """Payload for Timeline / Roadmap slide (CORE-25)."""

    track_header: SafeText | None = Field(
        default=None, description="左列ヘッダー見出し (領域・テーマ等)"
    )
    highlight_legend: SafeText | None = Field(
        default=None,
        description="強調バー（オレンジ）の意味を示す任意凡例ラベル",
    )
    periods: ImmutableSeq[SafeText] = Field(
        min_length=MIN_PERIODS,
        max_length=MAX_PERIODS,
        description="横軸の期間スロット見出し (3〜6期間: Q1〜Q4, FY26〜FY30等)",
    )
    tracks: ImmutableSeq[RoadmapTrack] = Field(
        min_length=MIN_TRACKS,
        max_length=MAX_TRACKS,
        description="縦軸のワークストリーム行 (2〜5行)",
    )
    milestones: ImmutableSeq[RoadmapMilestone] | None = Field(
        default=None,
        min_length=1,
        max_length=MAX_PERIODS,
        description="最下部のマイルストーン専用行 (任意・期間重複不可)",
    )

    @model_validator(mode="after")
    def validate_item_period_bounds(self) -> Self:
        """Ensure every bar and milestone period stays valid within declared periods."""
        num_periods = len(self.periods)
        for track in self.tracks:
            for item in track.items:
                if item.end_period > num_periods:
                    raise ValueError(
                        f"Item '{item.label}' in track '{track.name}' end_period "
                        f"({item.end_period}) exceeds periods count ({num_periods})."
                    )
        if self.milestones is not None:
            seen_periods: set[int] = set()
            for ms in self.milestones:
                if ms.period > num_periods:
                    raise ValueError(
                        f"Milestone '{ms.label}' period ({ms.period}) "
                        f"exceeds periods count ({num_periods})."
                    )
                if ms.period in seen_periods:
                    raise ValueError(f"Duplicate milestone period ({ms.period}): '{ms.label}'.")
                seen_periods.add(ms.period)
        if self.highlight_legend is not None and not any(
            item.is_highlighted for track in self.tracks for item in track.items
        ):
            raise ValueError("highlight_legend requires at least one highlighted item.")
        return self


_SAMPLE_CORE25: dict[str, Any] = {
    "track_header": "領域 / テーマ",
    "highlight_legend": "重点施策・クリティカルパス",
    "periods": ["FY26上期", "FY26下期", "FY27上期", "FY27下期", "FY28上期", "FY28下期"],
    "tracks": [
        {
            "name": "データ基盤刷新",
            "subtitle": "IT基盤部",
            "items": [
                {"label": "要件定義", "start_period": 1, "end_period": 1, "is_highlighted": False},
                {
                    "label": "クラウド統合基盤の構築・移行",
                    "start_period": 2,
                    "end_period": 4,
                    "is_highlighted": True,
                },
                {
                    "label": "全社運用最適化",
                    "start_period": 5,
                    "end_period": 6,
                    "is_highlighted": False,
                },
            ],
        },
        {
            "name": "データ統制整備",
            "subtitle": "データ推進室",
            "items": [
                {
                    "label": "標準ルール策定",
                    "start_period": 1,
                    "end_period": 2,
                    "is_highlighted": False,
                },
                {
                    "label": "データカタログ全社展開",
                    "start_period": 3,
                    "end_period": 5,
                    "is_highlighted": False,
                },
            ],
        },
        {
            "name": "業務アプリ連携",
            "subtitle": "業務システム部",
            "items": [
                {"label": "現行棚卸", "start_period": 1, "end_period": 1, "is_highlighted": False},
                {
                    "label": "基幹API連携開発",
                    "start_period": 2,
                    "end_period": 3,
                    "is_highlighted": False,
                },
                {
                    "label": "段階カットオーバー",
                    "start_period": 4,
                    "end_period": 6,
                    "is_highlighted": True,
                },
            ],
        },
        {
            "name": "AI活用基盤構築",
            "subtitle": "AI推進部",
            "items": [
                {"label": "PoC検証", "start_period": 2, "end_period": 2, "is_highlighted": False},
                {
                    "label": "業務AIエージェント本番展開",
                    "start_period": 3,
                    "end_period": 6,
                    "is_highlighted": False,
                },
            ],
        },
        {
            "name": "組織・人材育成",
            "subtitle": "人事・教育部門",
            "items": [
                {"label": "体制発足", "start_period": 1, "end_period": 1, "is_highlighted": False},
                {
                    "label": "育成計画策定",
                    "start_period": 2,
                    "end_period": 3,
                    "is_highlighted": False,
                },
                {
                    "label": "内製化研修展開",
                    "start_period": 4,
                    "end_period": 5,
                    "is_highlighted": False,
                },
                {"label": "自走移行", "start_period": 6, "end_period": 6, "is_highlighted": False},
            ],
        },
    ],
    "milestones": [
        {"label": "基盤設計承認", "period": 2},
        {"label": "移行判定会議", "period": 4},
        {"label": "全社本番稼働", "period": 6},
    ],
}

_VARIANT_MILESTONE_BOUNDARIES: dict[str, Any] = {
    "periods": ["Q1", "Q2", "Q3", "Q4"],
    "tracks": [
        {
            "name": "基盤整備",
            "subtitle": "IT基盤部",
            "items": [
                {"label": "要件定義", "start_period": 1, "end_period": 1},
                {"label": "構築移行", "start_period": 2, "end_period": 4, "is_highlighted": True},
            ],
        },
        {
            "name": "業務標準化",
            "items": [
                {"label": "業務整理", "start_period": 1, "end_period": 2},
                {"label": "運用展開", "start_period": 3, "end_period": 4},
            ],
        },
        {
            "name": "人材育成",
            "items": [
                {"label": "研修設計", "start_period": 2, "end_period": 2},
                {"label": "全社教育", "start_period": 3, "end_period": 4},
            ],
        },
    ],
    "milestones": [
        {"label": "計画承認", "period": 1},
        {"label": "設計確定", "period": 2},
        {"label": "本番稼働", "period": 4},
    ],
}

SPEC = TemplateSpec(
    payload_type=Core25Payload,
    supports_split=False,
    description="Timeline / Roadmap",
    summary_ja="横軸期間スロット×縦軸ワークストリームの並行ロードマップ (3〜6期間 × 2〜5行、任意のマイルストーン行・領域補足・強調凡例対応)",
    sample_payload=_SAMPLE_CORE25,
    variant_payloads=(_VARIANT_MILESTONE_BOUNDARIES,),
    invalid_payloads=(
        {
            **_VARIANT_MILESTONE_BOUNDARIES,
            "tracks": [
                {
                    "name": "基盤整備",
                    "items": [{"label": "逆転期間", "start_period": 3, "end_period": 2}],
                },
                *_VARIANT_MILESTONE_BOUNDARIES["tracks"][1:],
            ],
        },
        {
            **_VARIANT_MILESTONE_BOUNDARIES,
            "tracks": [
                {
                    "name": "期間境界重複",
                    "items": [
                        {"label": "施策A", "start_period": 1, "end_period": 2},
                        {"label": "施策B", "start_period": 2, "end_period": 4},
                    ],
                },
                *_VARIANT_MILESTONE_BOUNDARIES["tracks"][1:],
            ],
        },
        {
            **_VARIANT_MILESTONE_BOUNDARIES,
            "tracks": [
                {
                    "name": "期間超過",
                    "items": [{"label": "超過施策", "start_period": 1, "end_period": 5}],
                },
                *_VARIANT_MILESTONE_BOUNDARIES["tracks"][1:],
            ],
        },
        {
            **_VARIANT_MILESTONE_BOUNDARIES,
            "milestones": [{"label": "期間外ゲート", "period": 5}],
        },
        {
            **_VARIANT_MILESTONE_BOUNDARIES,
            "milestones": [
                {"label": "ゲートA", "period": 2},
                {"label": "ゲートB", "period": 2},
            ],
        },
        {
            **_VARIANT_MILESTONE_BOUNDARIES,
            "highlight_legend": "強調凡例のみ",
            "tracks": [
                {
                    **track,
                    "items": [{**it, "is_highlighted": False} for it in track["items"]],
                }
                for track in _VARIANT_MILESTONE_BOUNDARIES["tracks"]
            ],
        },
    ),
)

TRACK_LABEL_WIDTH: Final[Length] = Inches(2.200)
BAR_TEXT_PAD_X: Final[Length] = Inches(0.080)
TRACK_ROW_MAX_HEIGHT: Final[Length] = Inches(0.920)
MILESTONE_ROW_HEIGHT: Final[Length] = Inches(0.480)
LEGEND_HEIGHT: Final[Length] = Inches(0.240)
LEGEND_LABEL_WIDTH: Final[Length] = Inches(3.600)
SWATCH_SIZE: Final[Length] = Inches(0.110)
_HALF_DIVISOR: Final[int] = 2
TRACK_NAME_MAX_LINES: Final[int] = 2
BAR_MAX_LINES: Final[int] = 2
MILESTONE_MAX_LINES: Final[int] = 2

ROW_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.ACCENT_BAR_WIDTH.pt
)
COL_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
)
TRACK_ACCENT_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "primary", SlideMaster.ACCENT_BAR_WIDTH.pt
)
MILESTONE_ACCENT_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "accent", SlideMaster.ACCENT_BAR_WIDTH.pt
)


def _render_highlight_legend(slide: Slide, legend_box: BoundingBox, legend_text: str) -> None:
    """Render flush-left highlight swatch and legend label above the period header."""
    swatch_top = Length(
        int(legend_box.top) + (int(legend_box.height) - int(SWATCH_SIZE)) // _HALF_DIVISOR
    )
    ShapeBuilder.add_rect(
        slide,
        BoundingBox(legend_box.left, swatch_top, SWATCH_SIZE, SWATCH_SIZE),
        "accent",
    )
    label_left = Length(
        int(legend_box.left) + int(SWATCH_SIZE) + int(SlideMaster.HEADER_BAND_PAD_Y)
    )
    label_box = BoundingBox(
        label_left,
        legend_box.top,
        LEGEND_LABEL_WIDTH,
        legend_box.height,
    )
    ShapeBuilder.add_textbox(
        slide,
        label_box,
        ParagraphSpec(
            legend_text,
            SlideMaster.FONT_PT_CAPTION,
            "text_muted",
            alignment=PP_ALIGN.LEFT,
            max_lines=1,
            is_heading=True,
        ),
    )


def _build_header_row(track_header: str | None, periods: Sequence[str]) -> list[TableCell]:
    """Build native table header row with optional corner title and period columns."""
    num_periods = len(periods)
    corner_style = TableCellStyle(
        bg_color="bg_light" if track_header is not None else None,
        border_bottom=ROW_SEP_BORDER,
        border_right=COL_SEP_BORDER,
        pad_x=BAR_TEXT_PAD_X,
        pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    corner_specs: tuple[ParagraphSpec, ...] = (
        (
            ParagraphSpec(
                track_header,
                SlideMaster.FONT_PT_LABEL,
                "text_muted",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                is_heading=True,
            ),
        )
        if track_header is not None
        else ()
    )
    cells: list[TableCell] = [TableCell(corner_specs, corner_style)]
    for idx, label in enumerate(periods):
        period_style = TableCellStyle(
            bg_color="primary",
            border_bottom=ROW_SEP_BORDER,
            border_left=COL_SEP_BORDER,
            border_right=COL_SEP_BORDER if idx < num_periods - 1 else None,
            pad_x=BAR_TEXT_PAD_X,
            pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        cells.append(
            TableCell(
                (
                    ParagraphSpec(
                        label,
                        SlideMaster.FONT_PT_LABEL,
                        "text_light",
                        bold=True,
                        alignment=PP_ALIGN.CENTER,
                        is_heading=True,
                    ),
                ),
                period_style,
            )
        )
    return cells


def _empty_slot_cell(
    period_idx: int, num_periods: int, bottom_border: TableBorderSpec | None
) -> TableCell:
    """Build a single unscheduled swimlane cell for period_idx."""
    style = TableCellStyle(
        bg_color="bg_light",
        border_top=ROW_SEP_BORDER,
        border_bottom=bottom_border,
        border_left=COL_SEP_BORDER,
        border_right=COL_SEP_BORDER if period_idx < num_periods else None,
        pad_x=BAR_TEXT_PAD_X,
        pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    return TableCell((), style)


def _schedule_bar_cell(
    item: RoadmapItem, num_periods: int, bottom_border: TableBorderSpec | None
) -> TableCell:
    """Build a horizontally spanned schedule bar cell inside the roadmap table."""
    bg_color: ColorKey = "accent" if item.is_highlighted else "secondary"
    style = TableCellStyle(
        bg_color=bg_color,
        border_top=ROW_SEP_BORDER,
        border_bottom=bottom_border,
        border_left=COL_SEP_BORDER,
        border_right=COL_SEP_BORDER if item.end_period < num_periods else None,
        pad_x=BAR_TEXT_PAD_X,
        pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    spec = ParagraphSpec(
        item.label,
        SlideMaster.FONT_PT_LABEL,
        "text_light",
        bold=True,
        alignment=PP_ALIGN.CENTER,
        max_lines=BAR_MAX_LINES,
    )
    return TableCell((spec,), style, col_span=item.end_period - item.start_period + 1)


def _build_track_row(
    track: RoadmapTrack,
    num_periods: int,
    *,
    is_last_row: bool,
) -> list[TableCell]:
    """Build one workstream label cell followed by merged bar and swimlane cells."""
    bottom_border = None if is_last_row else ROW_SEP_BORDER
    label_specs: list[ParagraphSpec] = [
        ParagraphSpec(
            track.name,
            SlideMaster.FONT_PT_LABEL,
            "primary",
            bold=True,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT if track.subtitle else None,
            max_lines=TRACK_NAME_MAX_LINES,
            is_heading=True,
        ),
    ]
    if track.subtitle is not None:
        label_specs.append(
            ParagraphSpec(
                track.subtitle,
                SlideMaster.FONT_PT_CAPTION,
                "text_muted",
                max_lines=1,
            )
        )
    label_style = TableCellStyle(
        bg_color="bg_light",
        border_top=ROW_SEP_BORDER,
        border_bottom=bottom_border,
        border_left=TRACK_ACCENT_BORDER,
        border_right=COL_SEP_BORDER,
        pad_x=SlideMaster.CARD_PADDING_X,
        pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    cells: list[TableCell] = [TableCell(label_specs, label_style)]
    cursor = 1
    for item in sorted(track.items, key=lambda it: it.start_period):
        while cursor < item.start_period:
            cells.append(_empty_slot_cell(cursor, num_periods, bottom_border))
            cursor += 1
        cells.append(_schedule_bar_cell(item, num_periods, bottom_border))
        cursor = item.end_period + 1
    while cursor <= num_periods:
        cells.append(_empty_slot_cell(cursor, num_periods, bottom_border))
        cursor += 1
    return cells


def _build_milestone_row(
    milestones: Sequence[RoadmapMilestone], num_periods: int
) -> list[TableCell]:
    """Build bottom milestone gate row aligned to discrete period columns."""
    ms_by_period = {ms.period: ms for ms in milestones}
    label_style = TableCellStyle(
        bg_color="bg_light",
        border_top=ROW_SEP_BORDER,
        border_bottom=None,
        border_left=MILESTONE_ACCENT_BORDER,
        border_right=COL_SEP_BORDER,
        pad_x=SlideMaster.CARD_PADDING_X,
        pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    cells: list[TableCell] = [
        TableCell(
            (
                ParagraphSpec(
                    "マイルストーン",
                    SlideMaster.FONT_PT_CAPTION,
                    "accent",
                    bold=True,
                    is_heading=True,
                ),
            ),
            label_style,
        )
    ]
    for period_idx in range(1, num_periods + 1):
        right_border = COL_SEP_BORDER if period_idx < num_periods else None
        if (ms := ms_by_period.get(period_idx)) is not None:
            ms_style = TableCellStyle(
                bg_color="accent_bg",
                border_top=ROW_SEP_BORDER,
                border_bottom=None,
                border_left=COL_SEP_BORDER,
                border_right=right_border,
                pad_x=BAR_TEXT_PAD_X,
                pad_y=SlideMaster.HEADER_BAND_PAD_Y,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )
            cells.append(
                TableCell(
                    (
                        ParagraphSpec(
                            f"◆ {ms.label}",
                            SlideMaster.FONT_PT_CAPTION,
                            "accent",
                            bold=True,
                            alignment=PP_ALIGN.CENTER,
                            max_lines=MILESTONE_MAX_LINES,
                        ),
                    ),
                    ms_style,
                )
            )
        else:
            empty_style = TableCellStyle(
                bg_color=None,
                border_top=ROW_SEP_BORDER,
                border_bottom=None,
                border_left=COL_SEP_BORDER,
                border_right=right_border,
                pad_x=Length(0),
                pad_y=Length(0),
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )
            cells.append(TableCell((), empty_style))
    return cells


def render_core_25(slide: Slide, payload: Core25Payload, box: BoundingBox) -> None:
    """Render roadmap as a single unified native table with merged schedule bar cells."""
    num_tracks = len(payload.tracks)
    num_periods = len(payload.periods)
    legend_block_h = (
        int(LEGEND_HEIGHT) + int(SlideMaster.HEADER_BAND_PAD_Y)
        if payload.highlight_legend is not None
        else 0
    )
    has_milestones = payload.milestones is not None
    milestone_h = int(MILESTONE_ROW_HEIGHT) if has_milestones else 0
    total_desired_h = Length(
        legend_block_h
        + int(SlideMaster.HEADER_BAND_HEIGHT)
        + int(TRACK_ROW_MAX_HEIGHT) * num_tracks
        + milestone_h
    )
    work_box = box.center_vertical(total_desired_h)

    if payload.highlight_legend is not None:
        legend_box, table_box = work_box.split_vertical_top(
            LEGEND_HEIGHT, SlideMaster.HEADER_BAND_PAD_Y
        )
        _render_highlight_legend(slide, legend_box, payload.highlight_legend)
    else:
        table_box = work_box

    _, timeline_area = table_box.split_horizontal_left(TRACK_LABEL_WIDTH, Length(0))
    period_cols = timeline_area.split_horizontal_weights((1,) * num_periods, Length(0))
    col_widths = (TRACK_LABEL_WIDTH, *(col.width for col in period_cols))

    header_h = SlideMaster.HEADER_BAND_HEIGHT
    avail_tracks_h = int(table_box.height) - int(header_h) - milestone_h
    base_track_h = avail_tracks_h // num_tracks
    last_track_h = avail_tracks_h - base_track_h * (num_tracks - 1)
    track_heights = (*(Length(base_track_h) for _ in range(num_tracks - 1)), Length(last_track_h))
    row_heights: tuple[Length, ...] = (
        (header_h, *track_heights, MILESTONE_ROW_HEIGHT)
        if has_milestones
        else (header_h, *track_heights)
    )

    table_rows: list[list[TableCell]] = [
        _build_header_row(payload.track_header, payload.periods),
        *[
            _build_track_row(
                track,
                num_periods,
                is_last_row=(not has_milestones and idx == num_tracks - 1),
            )
            for idx, track in enumerate(payload.tracks)
        ],
    ]
    if payload.milestones is not None:
        table_rows.append(_build_milestone_row(payload.milestones, num_periods))

    ShapeBuilder.add_table(
        slide,
        table_box,
        table_rows,
        col_widths=col_widths,
        row_heights=row_heights,
    )

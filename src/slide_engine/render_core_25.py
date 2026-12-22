"""Renderer for Timeline / Roadmap slide (CORE-25)."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import replace
from itertools import pairwise
from types import MappingProxyType
from typing import TYPE_CHECKING, Final, Self, override

from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, PositiveInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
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
        return self

    @override
    def lint_payload(self, *, is_split: bool = False) -> tuple[str, ...]:
        """Warn when highlight_legend is set without any highlighted roadmap item."""
        _ = is_split
        if self.highlight_legend is not None and not any(
            item.is_highlighted for track in self.tracks for item in track.items
        ):
            return ("highlight_legend requires at least one highlighted item.",)
        return ()


SPEC = TemplateSpec(
    payload_type=Core25Payload,
    supports_split=False,
    description="Timeline / Roadmap",
    summary_ja="横軸期間スロット×縦軸ワークストリームの並行ロードマップ (3〜6期間 × 2〜5行、任意のマイルストーン行・領域補足・強調凡例対応)",
)

TRACK_LABEL_WIDTH: Final[Length] = Inches(2.200)
BAR_TEXT_PAD_X: Final[Length] = Inches(0.080)
TRACK_ROW_MAX_HEIGHT: Final[Length] = Inches(0.920)
MILESTONE_ROW_HEIGHT: Final[Length] = Inches(0.480)
LEGEND_HEIGHT: Final[Length] = Inches(0.240)
LEGEND_LABEL_WIDTH: Final[Length] = Inches(3.600)
SWATCH_SIZE: Final[Length] = Inches(0.110)
TRACK_NAME_MAX_LINES: Final[int] = 2
BAR_MAX_LINES: Final[int] = 2
MILESTONE_MAX_LINES: Final[int] = 2

ROW_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.BORDER_WIDTH_GAP_PT
)
COL_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.BORDER_WIDTH_HIGHLIGHT_PT
)
_SLOT_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="bg_light",
    border_top=ROW_SEP_BORDER,
    border_left=COL_SEP_BORDER,
    pad_x=BAR_TEXT_PAD_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)
_LABEL_STYLE: Final[TableCellStyle] = TableCellStyle(
    bg_color="bg_light",
    border_top=ROW_SEP_BORDER,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)
CORNER_HEADER_STYLES: Final[Mapping[bool, TableCellStyle]] = MappingProxyType(
    {
        has_hdr: TableCellStyle(
            bg_color="bg_light" if has_hdr else None,
            pad_x=BAR_TEXT_PAD_X,
            pad_y=SlideMaster.HEADER_BAND_PAD_Y,
        )
        for has_hdr in (False, True)
    }
)
PERIOD_HEADER_STYLE: Final[TableCellStyle] = replace(
    _SLOT_STYLE, bg_color="primary", border_top=None
)
TRACK_LABEL_STYLE: Final[TableCellStyle] = replace(
    _LABEL_STYLE, border_left=TableBorderSpec("primary", SlideMaster.ACCENT_BAR_WIDTH.pt)
)
EMPTY_SLOT_CELL: Final[TableCell] = TableCell((), _SLOT_STYLE)
BAR_CELL_STYLES: Final[Mapping[bool, TableCellStyle]] = MappingProxyType(
    {hl: replace(_SLOT_STYLE, bg_color="accent" if hl else "secondary") for hl in (False, True)}
)
MILESTONE_LABEL_CELL: Final[TableCell] = TableCell(
    (
        ParagraphSpec(
            "マイルストーン", SlideMaster.FONT_PT_CAPTION, "accent", bold=True, is_heading=True
        ),
    ),
    replace(_LABEL_STYLE, border_left=TableBorderSpec("accent", SlideMaster.ACCENT_BAR_WIDTH.pt)),
)
MILESTONE_CELL_STYLE: Final[TableCellStyle] = replace(_SLOT_STYLE, bg_color="accent_bg")
EMPTY_MILESTONE_CELL: Final[TableCell] = TableCell(
    (), replace(_SLOT_STYLE, bg_color=None, pad_x=Length(0), pad_y=Length(0))
)


def _render_highlight_legend(slide: Slide, legend_box: BoundingBox, legend_text: str) -> None:
    """Render flush-left highlight swatch and legend label above the period header."""
    swatch_col, rest = legend_box.split_horizontal_left(SWATCH_SIZE, SlideMaster.HEADER_BAND_PAD_Y)
    ShapeBuilder.add_rect(slide, swatch_col.center_vertical(SWATCH_SIZE), "accent")
    label_box, _ = rest.split_horizontal_left(LEGEND_LABEL_WIDTH, Length(0))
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
    corner_spec = ParagraphSpec(
        track_header,
        SlideMaster.FONT_PT_LABEL,
        "text_muted",
        bold=True,
        alignment=PP_ALIGN.CENTER,
        is_heading=True,
    )
    return [
        TableCell((corner_spec,), CORNER_HEADER_STYLES[track_header is not None]),
        *(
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
                PERIOD_HEADER_STYLE,
            )
            for label in periods
        ),
    ]


def _build_track_row(track: RoadmapTrack, num_periods: int) -> list[TableCell]:
    """Build one workstream label cell followed by merged bar and swimlane cells."""
    label_specs = (
        ParagraphSpec(
            track.name,
            SlideMaster.FONT_PT_LABEL,
            "primary",
            bold=True,
            space_after_pt=SlideMaster.SPACE_AFTER_COMPACT_PT if track.subtitle else None,
            max_lines=TRACK_NAME_MAX_LINES,
            is_heading=True,
        ),
        ParagraphSpec(
            track.subtitle,
            SlideMaster.FONT_PT_CAPTION,
            "text_muted",
            max_lines=1,
        ),
    )
    cells: list[TableCell] = [TableCell(label_specs, TRACK_LABEL_STYLE)]
    cursor = 1
    for item in sorted(track.items, key=lambda it: it.start_period):
        cells.extend((EMPTY_SLOT_CELL,) * (item.start_period - cursor))
        bar_spec = ParagraphSpec(
            item.label,
            SlideMaster.FONT_PT_LABEL,
            "text_light",
            bold=True,
            alignment=PP_ALIGN.CENTER,
            max_lines=BAR_MAX_LINES,
        )
        cells.append(
            TableCell(
                (bar_spec,),
                BAR_CELL_STYLES[item.is_highlighted],
                col_span=item.end_period - item.start_period + 1,
            )
        )
        cursor = item.end_period + 1
    cells.extend((EMPTY_SLOT_CELL,) * (num_periods - cursor + 1))
    return cells


def _build_milestone_row(
    milestones: Sequence[RoadmapMilestone], num_periods: int
) -> list[TableCell]:
    """Build bottom milestone gate row aligned to discrete period columns."""
    ms_by_period = {ms.period: ms for ms in milestones}
    return [
        MILESTONE_LABEL_CELL,
        *(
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
                MILESTONE_CELL_STYLE,
            )
            if (ms := ms_by_period.get(period_idx)) is not None
            else EMPTY_MILESTONE_CELL
            for period_idx in range(1, num_periods + 1)
        ),
    ]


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
    _, tracks_box = table_box.split_vertical_top(header_h, Length(0))
    if has_milestones:
        tracks_box, _ = tracks_box.split_vertical_bottom(MILESTONE_ROW_HEIGHT, Length(0))
    track_heights = tuple(
        b.height for b in tracks_box.split_vertical_weights((1,) * num_tracks, Length(0))
    )
    row_heights: tuple[Length, ...] = (
        (header_h, *track_heights, MILESTONE_ROW_HEIGHT)
        if has_milestones
        else (header_h, *track_heights)
    )

    table_rows: list[list[TableCell]] = [
        _build_header_row(payload.track_header, payload.periods),
        *(_build_track_row(track, num_periods) for track in payload.tracks),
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

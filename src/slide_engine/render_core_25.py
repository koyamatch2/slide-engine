"""Renderer for Timeline / Roadmap slide (CORE-25)."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from itertools import pairwise
from types import MappingProxyType
from typing import TYPE_CHECKING, Any, Final, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, PositiveInt, model_validator

from slide_engine.core_base import (
    BoundingBox,
    CardStyle,
    ColorKey,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    clamp_length,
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
        json_schema_extra={"quota": [24, 20]},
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

SPEC = TemplateSpec(
    payload_type=Core25Payload,
    supports_split=False,
    description="Timeline / Roadmap",
    summary_ja="横軸期間スロット×縦軸ワークストリームの並行ロードマップ (3〜6期間 × 2〜5行、任意のマイルストーン行・領域補足・強調凡例対応)",
    sample_payload=_SAMPLE_CORE25,
)

TRACK_LABEL_WIDTH: Final[Length] = Inches(2.200)
SLOT_GAP_X: Final[Length] = Inches(0.080)
BAR_TEXT_PAD_X: Final[Length] = Inches(0.080)
BAR_HEIGHT_RATIO: Final[float] = 0.72
MIN_BAR_HEIGHT: Final[Length] = Inches(0.490)
MILESTONE_ROW_HEIGHT: Final[Length] = Inches(0.480)
LEGEND_HEIGHT: Final[Length] = Inches(0.240)
LEGEND_LABEL_WIDTH: Final[Length] = Inches(3.600)
SWATCH_SIZE: Final[Length] = Inches(0.110)
_HALF_DIVISOR: Final[int] = 2
TRACK_NAME_MAX_LINES: Final[int] = 2
BAR_MAX_LINES: Final[int] = 2
MILESTONE_MAX_LINES: Final[int] = 2


@dataclass(frozen=True, slots=True)
class _BarStyle:
    """Visual style tokens for standard vs. highlighted roadmap schedule bars."""

    card_style: CardStyle
    text_color: ColorKey
    bold: bool


TRACK_CARD_STYLE: Final[CardStyle] = CardStyle(
    bg_color=None,
    border_color=None,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=Length(0),
)
CORNER_CELL_STYLE: Final[CardStyle] = CardStyle(
    bg_color="bg_light",
    border_color=None,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    pad_x=BAR_TEXT_PAD_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)
PERIOD_HEADER_STYLE: Final[CardStyle] = CardStyle(
    bg_color="primary",
    border_color=None,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    pad_x=BAR_TEXT_PAD_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)
MILESTONE_LABEL_STYLE: Final[CardStyle] = CardStyle(
    bg_color=None,
    border_color=None,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    pad_x=SlideMaster.CARD_PADDING_X,
    pad_y=Length(0),
)
MILESTONE_CELL_STYLE: Final[CardStyle] = CardStyle(
    bg_color="accent_bg",
    border_color="accent",
    border_width_pt=SlideMaster.BORDER_WIDTH_THIN_PT,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    pad_x=BAR_TEXT_PAD_X,
    pad_y=SlideMaster.HEADER_BAND_PAD_Y,
)
BAR_STYLES: Final[Mapping[bool, _BarStyle]] = MappingProxyType(
    {
        True: _BarStyle(
            card_style=CardStyle(
                bg_color="accent",
                border_color="accent",
                border_width_pt=SlideMaster.BORDER_WIDTH_DEFAULT_PT,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=BAR_TEXT_PAD_X,
                pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            ),
            text_color="text_light",
            bold=True,
        ),
        False: _BarStyle(
            card_style=CardStyle(
                bg_color="highlight_bg",
                border_color="secondary_light",
                border_width_pt=SlideMaster.BORDER_WIDTH_DEFAULT_PT,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
                pad_x=BAR_TEXT_PAD_X,
                pad_y=SlideMaster.HEADER_BAND_PAD_Y,
            ),
            text_color="primary",
            bold=False,
        ),
    }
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
    ShapeBuilder.add_styled_textbox(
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


def _render_header_row(
    slide: Slide,
    corner_box: BoundingBox,
    track_header: str | None,
    periods: Sequence[str],
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render optional muted top-left corner header and primary period header slots."""
    if track_header is not None:
        ShapeBuilder.add_styled_card(
            slide,
            corner_box,
            (
                ParagraphSpec(
                    track_header,
                    SlideMaster.FONT_PT_LABEL,
                    "text_muted",
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    is_heading=True,
                ),
            ),
            style=CORNER_CELL_STYLE,
        )
    for label, col in zip(periods, slot_cols, strict=True):
        cell_box = BoundingBox(col.left, corner_box.top, col.width, corner_box.height)
        ShapeBuilder.add_styled_card(
            slide,
            cell_box,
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
            style=PERIOD_HEADER_STYLE,
        )


def _render_vertical_guides(
    slide: Slide,
    row_box: BoundingBox,
    items: Sequence[RoadmapItem],
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render hairline vertical period guides inside gaps not crossed by any bar."""
    for idx, (left_col, right_col) in enumerate(pairwise(slot_cols), start=1):
        if any(item.start_period <= idx < item.end_period for item in items):
            continue
        gap_w = int(right_col.left) - int(left_col.right)
        guide_left = Length(
            int(left_col.right) + (gap_w - int(SlideMaster.RULE_THICKNESS)) // _HALF_DIVISOR
        )
        guide_box = BoundingBox(guide_left, row_box.top, SlideMaster.RULE_THICKNESS, row_box.height)
        ShapeBuilder.add_rect(slide, guide_box, "border")


def _render_track_row(
    slide: Slide,
    row_box: BoundingBox,
    track: RoadmapTrack,
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render one workstream label card, vertical period guides, and schedule bars."""
    label_area, _ = row_box.split_horizontal_left(TRACK_LABEL_WIDTH, SlideMaster.CARD_PADDING_Y)
    accent_box, card_box = label_area.split_horizontal_left(SlideMaster.ACCENT_BAR_WIDTH, Length(0))
    ShapeBuilder.add_rect(slide, accent_box, "primary")
    label_specs = [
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
    ShapeBuilder.add_styled_card(slide, card_box, label_specs, style=TRACK_CARD_STYLE)

    _render_vertical_guides(slide, row_box, track.items, slot_cols)

    bar_h = clamp_length(
        int(row_box.height * BAR_HEIGHT_RATIO),
        min_val=MIN_BAR_HEIGHT,
        max_val=row_box.height,
    )
    bar_top = Length(int(row_box.top) + (int(row_box.height) - int(bar_h)) // _HALF_DIVISOR)
    for item in track.items:
        start_col = slot_cols[item.start_period - 1]
        end_col = slot_cols[item.end_period - 1]
        bar_box = BoundingBox(
            start_col.left,
            bar_top,
            Length(int(end_col.right - start_col.left)),
            bar_h,
        )
        bar_style = BAR_STYLES[item.is_highlighted]
        ShapeBuilder.add_styled_card(
            slide,
            bar_box,
            (
                ParagraphSpec(
                    item.label,
                    SlideMaster.FONT_PT_LABEL,
                    bar_style.text_color,
                    bold=bar_style.bold,
                    alignment=PP_ALIGN.CENTER,
                    max_lines=BAR_MAX_LINES,
                ),
            ),
            style=bar_style.card_style,
        )


def _render_milestone_row(
    slide: Slide,
    row_box: BoundingBox,
    milestones: Sequence[RoadmapMilestone],
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render bottom milestone gate lane aligned to discrete period columns."""
    label_area, _ = row_box.split_horizontal_left(TRACK_LABEL_WIDTH, SlideMaster.CARD_PADDING_Y)
    accent_box, card_box = label_area.split_horizontal_left(SlideMaster.ACCENT_BAR_WIDTH, Length(0))
    ShapeBuilder.add_rect(slide, accent_box, "accent")
    ShapeBuilder.add_styled_card(
        slide,
        card_box,
        (
            ParagraphSpec(
                "マイルストーン",
                SlideMaster.FONT_PT_CAPTION,
                "accent_dark",
                bold=True,
                is_heading=True,
            ),
        ),
        style=MILESTONE_LABEL_STYLE,
    )
    for ms in milestones:
        col = slot_cols[ms.period - 1]
        ms_box = BoundingBox(col.left, row_box.top, col.width, row_box.height)
        ShapeBuilder.add_styled_card(
            slide,
            ms_box,
            (
                ParagraphSpec(
                    f"◆ {ms.label}",
                    SlideMaster.FONT_PT_CAPTION,
                    "accent_dark",
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    max_lines=MILESTONE_MAX_LINES,
                ),
            ),
            style=MILESTONE_CELL_STYLE,
        )


def _render_horizontal_divider(slide: Slide, top_box: BoundingBox, gap: Length) -> None:
    """Render a horizontal hairline divider centered inside the vertical gap below top_box."""
    offset_y = (int(gap) - int(SlideMaster.RULE_THICKNESS)) // _HALF_DIVISOR
    rule_box = BoundingBox(
        top_box.left,
        Length(int(top_box.bottom) + offset_y),
        top_box.width,
        SlideMaster.RULE_THICKNESS,
    )
    ShapeBuilder.add_rect(slide, rule_box, "border")


def render_core_25(slide: Slide, payload: Core25Payload, box: BoundingBox) -> None:
    """Render horizontal multi-track roadmap aligned to discrete period columns."""
    num_tracks = len(payload.tracks)
    legend_block_h = (
        int(LEGEND_HEIGHT) + int(SlideMaster.HEADER_BAND_PAD_Y)
        if payload.highlight_legend is not None
        else 0
    )
    header_block_h = int(SlideMaster.HEADER_BAND_HEIGHT) + int(SlideMaster.CARD_PADDING_Y)
    milestone_block_h = (
        int(MILESTONE_ROW_HEIGHT) + int(SlideMaster.CARD_PADDING_Y)
        if payload.milestones is not None
        else 0
    )
    max_tracks_h = int(SlideMaster.TABLE_ROW_MAX_HEIGHT) * num_tracks + int(
        SlideMaster.CARD_PADDING_Y
    ) * (num_tracks - 1)
    total_desired_h = Length(legend_block_h + header_block_h + max_tracks_h + milestone_block_h)
    work_box = box.center_vertical(total_desired_h)

    if payload.highlight_legend is not None:
        legend_box, work_box = work_box.split_vertical_top(
            LEGEND_HEIGHT, SlideMaster.HEADER_BAND_PAD_Y
        )
        _render_highlight_legend(slide, legend_box, payload.highlight_legend)

    header_box, tracks_area = work_box.split_vertical_top(
        SlideMaster.HEADER_BAND_HEIGHT, SlideMaster.CARD_PADDING_Y
    )
    corner_box, header_timeline = header_box.split_horizontal_left(
        TRACK_LABEL_WIDTH, SlideMaster.CARD_PADDING_Y
    )
    slot_cols = header_timeline.sub_grid(1, len(payload.periods), SLOT_GAP_X)
    _render_header_row(slide, corner_box, payload.track_header, payload.periods, slot_cols)

    milestone_box: BoundingBox | None = None
    if payload.milestones is not None:
        tracks_area, milestone_box = tracks_area.split_vertical_bottom(
            MILESTONE_ROW_HEIGHT, SlideMaster.CARD_PADDING_Y
        )

    row_gap = SlideMaster.CARD_PADDING_Y
    track_rows = tracks_area.sub_grid(num_tracks, 1, Length(0), row_gap)
    for idx, (track, row_box) in enumerate(zip(payload.tracks, track_rows, strict=True)):
        _render_track_row(slide, row_box, track, slot_cols)
        if idx < num_tracks - 1:
            _render_horizontal_divider(slide, row_box, row_gap)

    if milestone_box is not None and payload.milestones is not None:
        _render_horizontal_divider(slide, tracks_area, SlideMaster.CARD_PADDING_Y)
        _render_milestone_row(slide, milestone_box, payload.milestones, slot_cols)

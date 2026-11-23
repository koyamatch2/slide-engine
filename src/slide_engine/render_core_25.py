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
from slide_engine.models import BasePayload, ImmutableSeq, SafeText, TemplateSpec

if TYPE_CHECKING:
    from pptx.slide import Slide

MIN_PERIODS: Final[int] = 3
MAX_PERIODS: Final[int] = 6
MIN_TRACKS: Final[int] = 2
MAX_TRACKS: Final[int] = 5
MAX_ITEMS_PER_TRACK: Final[int] = 4


class RoadmapItem(BasePayload):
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


class RoadmapTrack(BasePayload):
    """Single horizontal workstream lane containing non-overlapping schedule bars."""

    name: SafeText = Field(description="ワークストリーム・担当領域名")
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

    @model_validator(mode="after")
    def validate_item_period_bounds(self) -> Self:
        """Ensure every bar end_period stays within the declared periods count."""
        num_periods = len(self.periods)
        for track in self.tracks:
            for item in track.items:
                if item.end_period > num_periods:
                    raise ValueError(
                        f"Item '{item.label}' in track '{track.name}' end_period "
                        f"({item.end_period}) exceeds periods count ({num_periods})."
                    )
        return self


_SAMPLE_CORE25: dict[str, Any] = {
    "track_header": "領域 / テーマ",
    "periods": ["FY26上期", "FY26下期", "FY27上期", "FY27下期", "FY28上期", "FY28下期"],
    "tracks": [
        {
            "name": "データ基盤刷新",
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
            "items": [
                {"label": "PoC検証", "start_period": 2, "end_period": 2, "is_highlighted": False},
                {
                    "label": "業務AIエージェント本番展開",
                    "start_period": 3,
                    "end_period": 6,
                    "is_highlighted": True,
                },
            ],
        },
        {
            "name": "組織・人材育成",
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
}

SPEC = TemplateSpec(
    payload_type=Core25Payload,
    supports_split=False,
    description="Timeline / Roadmap",
    summary_ja="横軸期間スロット×縦軸ワークストリームの並行ロードマップ (3〜6期間 × 2〜5行)",
    sample_payload=_SAMPLE_CORE25,
)

PERIOD_HEADER_HEIGHT: Final[Length] = Inches(0.420)
HEADER_ROW_GAP: Final[Length] = Inches(0.140)
TRACK_LABEL_WIDTH: Final[Length] = Inches(2.200)
TRACK_COL_GAP: Final[Length] = Inches(0.150)
TRACK_ACCENT_WIDTH: Final[Length] = Inches(0.060)
TRACK_ROW_GAP: Final[Length] = Inches(0.120)
SLOT_GAP_X: Final[Length] = Inches(0.080)
BAR_INSET_Y: Final[Length] = Inches(0.040)
BAR_TEXT_PAD_X: Final[Length] = Inches(0.080)
BAR_TEXT_PAD_Y: Final[Length] = Inches(0.050)
HEADER_TEXT_PAD_Y: Final[Length] = Inches(0.040)
TRACK_NAME_MAX_LINES: Final[int] = 2
BAR_MAX_LINES: Final[int] = 2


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
)
HEADER_CELL_STYLE: Final[CardStyle] = CardStyle(
    bg_color="primary",
    border_color=None,
    vertical_anchor=MSO_ANCHOR.MIDDLE,
    pad_x=BAR_TEXT_PAD_X,
    pad_y=HEADER_TEXT_PAD_Y,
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
                pad_y=BAR_TEXT_PAD_Y,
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
                pad_y=BAR_TEXT_PAD_Y,
            ),
            text_color="primary",
            bold=False,
        ),
    }
)


def _render_header_row(
    slide: Slide,
    corner_box: BoundingBox,
    track_header: str | None,
    periods: Sequence[str],
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render optional top-left corner header and horizontal period header slots."""
    header_cells: list[tuple[BoundingBox, str]] = [
        (BoundingBox(col.left, corner_box.top, col.width, corner_box.height), label)
        for label, col in zip(periods, slot_cols, strict=True)
    ]
    if track_header is not None:
        header_cells.insert(0, (corner_box, track_header))
    for cell_box, text in header_cells:
        ShapeBuilder.add_styled_card(
            slide,
            cell_box,
            (
                ParagraphSpec(
                    text,
                    SlideMaster.FONT_PT_LABEL,
                    "text_light",
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    is_heading=True,
                ),
            ),
            style=HEADER_CELL_STYLE,
        )


def _render_track_row(
    slide: Slide,
    row_box: BoundingBox,
    track: RoadmapTrack,
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render one workstream label card and non-overlapping schedule bars."""
    label_area, _ = row_box.split_horizontal_left(TRACK_LABEL_WIDTH, TRACK_COL_GAP)
    accent_box, card_box = label_area.split_horizontal_left(TRACK_ACCENT_WIDTH, Length(0))
    ShapeBuilder.add_rect(slide, accent_box, "primary")
    ShapeBuilder.add_styled_card(
        slide,
        card_box,
        [
            ParagraphSpec(
                track.name,
                SlideMaster.FONT_PT_LABEL,
                "primary",
                bold=True,
                max_lines=TRACK_NAME_MAX_LINES,
                is_heading=True,
            ),
        ],
        style=TRACK_CARD_STYLE,
    )

    bar_h = Length(int(row_box.height - BAR_INSET_Y * 2))
    bar_top = Length(int(row_box.top + (row_box.height - bar_h) / 2))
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


def render_core_25(slide: Slide, payload: Core25Payload, box: BoundingBox) -> None:
    """Render horizontal multi-track roadmap aligned to discrete period columns."""
    header_box, tracks_area = box.split_vertical_top(PERIOD_HEADER_HEIGHT, HEADER_ROW_GAP)
    corner_box, header_timeline = header_box.split_horizontal_left(TRACK_LABEL_WIDTH, TRACK_COL_GAP)
    slot_cols = header_timeline.sub_grid(1, len(payload.periods), SLOT_GAP_X)

    _render_header_row(slide, corner_box, payload.track_header, payload.periods, slot_cols)

    num_tracks = len(payload.tracks)
    row_gap = clamp_length(TRACK_ROW_GAP, max_val=tracks_area.height * SlideMaster.MAX_GAP_Y_RATIO)
    used_h = clamp_length(
        int(SlideMaster.TABLE_ROW_MAX_HEIGHT) * num_tracks + int(row_gap) * (num_tracks - 1),
        max_val=tracks_area.height,
    )
    active_tracks_area = BoundingBox(tracks_area.left, tracks_area.top, tracks_area.width, used_h)
    track_rows = active_tracks_area.sub_grid(num_tracks, 1, Length(0), row_gap)
    rule_offset_y = Length((int(row_gap) - int(SlideMaster.RULE_THICKNESS)) // 2)
    for idx, (track, row_box) in enumerate(zip(payload.tracks, track_rows, strict=True)):
        _render_track_row(slide, row_box, track, slot_cols)
        if idx < num_tracks - 1:
            rule_box = BoundingBox(
                row_box.left,
                Length(row_box.bottom + rule_offset_y),
                row_box.width,
                SlideMaster.RULE_THICKNESS,
            )
            ShapeBuilder.add_rect(slide, rule_box, "border")

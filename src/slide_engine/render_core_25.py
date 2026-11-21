"""Renderer for Timeline / Roadmap slide (CORE-25)."""

from __future__ import annotations

from collections.abc import Mapping, Sequence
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
    is_highlighted: bool = Field(
        default=False, description="重要マイルストーン・クリティカルパス強調フラグ"
    )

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

_EXTRA_QUARTERLY_SAMPLE: dict[str, Any] = {
    "track_header": "ワークストリーム",
    "periods": ["Q1", "Q2", "Q3", "Q4"],
    "tracks": [
        {
            "name": "基盤設計・構築",
            "items": [
                {"label": "基本設計", "start_period": 1, "end_period": 1, "is_highlighted": False},
                {
                    "label": "本番環境構築・結合試験",
                    "start_period": 2,
                    "end_period": 3,
                    "is_highlighted": True,
                },
                {"label": "本番稼働", "start_period": 4, "end_period": 4, "is_highlighted": True},
            ],
        },
        {
            "name": "ガバナンス整備",
            "items": [
                {
                    "label": "権限・監査規定の改定",
                    "start_period": 1,
                    "end_period": 2,
                    "is_highlighted": False,
                },
                {
                    "label": "全社統制運用開始",
                    "start_period": 3,
                    "end_period": 4,
                    "is_highlighted": False,
                },
            ],
        },
        {
            "name": "部門展開・定着",
            "items": [
                {
                    "label": "先行部門パイロット",
                    "start_period": 2,
                    "end_period": 3,
                    "is_highlighted": False,
                },
                {"label": "全社展開", "start_period": 4, "end_period": 4, "is_highlighted": False},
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
    extra_sample_payloads=[_EXTRA_QUARTERLY_SAMPLE],
    invalid_sample_payloads=[
        {
            "track_header": "領域",
            "periods": ["Q1", "Q2", "Q3", "Q4"],
            "tracks": [
                {
                    "name": "基盤刷新",
                    "items": [{"label": "逆転タスク", "start_period": 3, "end_period": 2}],
                },
                {
                    "name": "運用整備",
                    "items": [{"label": "正常タスク", "start_period": 1, "end_period": 2}],
                },
            ],
        },
        {
            "track_header": "領域",
            "periods": ["Q1", "Q2", "Q3", "Q4"],
            "tracks": [
                {
                    "name": "基盤刷新",
                    "items": [{"label": "範囲外タスク", "start_period": 3, "end_period": 5}],
                },
                {
                    "name": "運用整備",
                    "items": [{"label": "正常タスク", "start_period": 1, "end_period": 2}],
                },
            ],
        },
        {
            "track_header": "領域",
            "periods": ["Q1", "Q2", "Q3", "Q4"],
            "tracks": [
                {
                    "name": "基盤刷新",
                    "items": [
                        {"label": "先行タスク", "start_period": 1, "end_period": 3},
                        {"label": "重複タスク", "start_period": 3, "end_period": 4},
                    ],
                },
                {
                    "name": "運用整備",
                    "items": [{"label": "正常タスク", "start_period": 1, "end_period": 2}],
                },
            ],
        },
    ],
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

TRACK_CARD_STYLE: Final[CardStyle] = CardStyle(vertical_anchor=MSO_ANCHOR.MIDDLE)
BAR_COLOR_MAP: Final[Mapping[bool, ColorKey]] = MappingProxyType(
    {
        True: "accent",
        False: "secondary",
    }
)


def _render_header_row(
    slide: Slide,
    corner_box: BoundingBox,
    track_header: str | None,
    periods: Sequence[str],
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render top-left corner header and horizontal period header slots."""
    ShapeBuilder.add_rect(slide, corner_box, "primary")
    if track_header:
        ShapeBuilder.add_styled_textbox(
            slide,
            corner_box.inset(BAR_TEXT_PAD_X, HEADER_TEXT_PAD_Y),
            ParagraphSpec(
                track_header,
                SlideMaster.FONT_PT_TABLE_HEADER,
                "text_light",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                is_heading=True,
            ),
        )
    for label, col in zip(periods, slot_cols, strict=True):
        cell_box = BoundingBox(col.left, corner_box.top, col.width, corner_box.height)
        ShapeBuilder.add_rect(slide, cell_box, "primary")
        ShapeBuilder.add_styled_textbox(
            slide,
            cell_box.inset(BAR_TEXT_PAD_X, HEADER_TEXT_PAD_Y),
            ParagraphSpec(
                label,
                SlideMaster.FONT_PT_TABLE_HEADER,
                "text_light",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                is_heading=True,
            ),
        )


def _render_track_row(
    slide: Slide,
    row_box: BoundingBox,
    track: RoadmapTrack,
    slot_cols: Sequence[BoundingBox],
) -> None:
    """Render one workstream label card, empty period slots, and non-overlapping schedule bars."""
    label_area, _ = row_box.split_horizontal_left(TRACK_LABEL_WIDTH, TRACK_COL_GAP)
    accent_box, card_box = label_area.split_horizontal_left(TRACK_ACCENT_WIDTH, Length(0))
    ShapeBuilder.add_rect(slide, accent_box, "primary")
    ShapeBuilder.add_styled_card(
        slide,
        card_box,
        [
            ParagraphSpec(
                track.name,
                SlideMaster.FONT_PT_SUBTITLE,
                "primary",
                bold=True,
                max_lines=TRACK_NAME_MAX_LINES,
                is_heading=True,
            ),
        ],
        style=TRACK_CARD_STYLE,
    )

    occupied = {
        slot_idx
        for item in track.items
        for slot_idx in range(item.start_period - 1, item.end_period)
    }
    for slot_idx, col in enumerate(slot_cols):
        if slot_idx not in occupied:
            empty_box = BoundingBox(col.left, row_box.top, col.width, row_box.height)
            ShapeBuilder.add_rect(
                slide,
                empty_box,
                "bg_light",
                "border",
                border_width_pt=SlideMaster.BORDER_WIDTH_HAIRLINE_PT,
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
        ShapeBuilder.add_rect(slide, bar_box, BAR_COLOR_MAP[item.is_highlighted])
        ShapeBuilder.add_styled_textbox(
            slide,
            bar_box.inset(BAR_TEXT_PAD_X, BAR_TEXT_PAD_Y),
            ParagraphSpec(
                item.label,
                SlideMaster.FONT_PT_CAPTION,
                "text_light",
                bold=True,
                alignment=PP_ALIGN.CENTER,
                max_lines=BAR_MAX_LINES,
            ),
        )


def render_core_25(slide: Slide, payload: Core25Payload, box: BoundingBox) -> None:
    """Render horizontal multi-track roadmap aligned to discrete period columns."""
    header_box, tracks_area = box.split_vertical_top(PERIOD_HEADER_HEIGHT, HEADER_ROW_GAP)
    corner_box, header_timeline = header_box.split_horizontal_left(TRACK_LABEL_WIDTH, TRACK_COL_GAP)
    slot_cols = header_timeline.sub_grid(1, len(payload.periods), SLOT_GAP_X)

    _render_header_row(slide, corner_box, payload.track_header, payload.periods, slot_cols)

    row_gap = clamp_length(TRACK_ROW_GAP, max_val=tracks_area.height * SlideMaster.MAX_GAP_Y_RATIO)
    track_rows = tracks_area.sub_grid(len(payload.tracks), 1, Inches(0), row_gap)
    for track, row_box in zip(payload.tracks, track_rows, strict=True):
        _render_track_row(slide, row_box, track, slot_cols)

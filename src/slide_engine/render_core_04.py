"""Renderer for Section Divider / Agenda slide (CORE-04)."""

from __future__ import annotations

import unicodedata
from dataclasses import dataclass
from typing import TYPE_CHECKING, Final, Self

from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Length
from pydantic import Field, model_validator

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
from slide_engine.models import (
    AsciiText,
    BasePayload,
    ImmutableSeq,
    SafeText,
    StrictModel,
    TemplateSpec,
)

if TYPE_CHECKING:
    from pptx.slide import Slide

MIN_AGENDA_ITEMS: Final[int] = 2
MAX_AGENDA_ITEMS: Final[int] = 6
MAX_CURRENT_AGENDA_ITEMS: Final[int] = 1


class AgendaItem(StrictModel):
    """Single chapter row displayed in the right-hand agenda list."""

    number: AsciiText = Field(
        description="章番号 (例: '01'〜'06'、半角英数記号のみ)",
    )
    title: SafeText = Field(description="章タイトル (1行厳守)")
    is_current: bool = Field(
        default=False,
        description="現在進行中の章ハイライトフラグ (最大1件・全体目次時は全件False)",
    )


class Core04Payload(BasePayload):
    """Payload for Section Divider / Agenda slide (CORE-04)."""

    section_number: AsciiText = Field(
        description="章番号・セクションラベル (例: '01', 'SECTION 02', 'AGENDA'、半角英数記号のみ)",
    )
    title: SafeText = Field(
        description="章・セクション主題タイトル (2行以内・アジェンダ付き時は1行目安14字前後)"
    )
    subtitle: SafeText | None = Field(
        default=None,
        description="章の核心論点・対象スコープ補足 (2行以内)",
    )
    agenda_items: ImmutableSeq[AgendaItem] | None = Field(
        default=None,
        min_length=MIN_AGENDA_ITEMS,
        max_length=MAX_AGENDA_ITEMS,
        description=(
            f"アジェンダ一覧 (省略時はシンプル中扉、指定時は{MIN_AGENDA_ITEMS}〜{MAX_AGENDA_ITEMS}章の目次を右ペインに描画)"
        ),
    )

    def lint_payload(self, *, is_split: bool = False) -> tuple[str, ...]:
        """Warn when more than one agenda item is marked as current simultaneously."""
        _ = is_split
        current_count = (
            sum(1 for item in self.agenda_items if item.is_current)
            if self.agenda_items is not None
            else 0
        )
        if current_count > MAX_CURRENT_AGENDA_ITEMS:
            return (
                f"Only up to {MAX_CURRENT_AGENDA_ITEMS} agenda item should be marked current, "
                f"found {current_count}.",
            )
        return ()

    @model_validator(mode="after")
    def _validate_agenda_uniqueness(self) -> Self:
        """Reject duplicate chapter numbers or titles within agenda_items."""
        if self.agenda_items is None:
            return self
        seen_numbers: set[str] = set()
        seen_titles: set[str] = set()
        for item in self.agenda_items:
            norm_num = unicodedata.normalize("NFKC", item.number).casefold()
            if norm_num in seen_numbers:
                raise ValueError(f"Duplicate agenda_items.number: {item.number!r}.")
            seen_numbers.add(norm_num)
            norm_title = unicodedata.normalize("NFKC", item.title).casefold()
            if norm_title in seen_titles:
                raise ValueError(f"Duplicate agenda_items.title: {item.title!r}.")
            seen_titles.add(norm_title)
        return self


SPEC: Final[TemplateSpec] = TemplateSpec(
    payload_type=Core04Payload,
    supports_split=False,
    description="Section Divider / Agenda",
    summary_ja=(
        f"章扉・アジェンダ区切り (シンプル中扉／{MIN_AGENDA_ITEMS}〜{MAX_AGENDA_ITEMS}章アジェンダ一覧＋現在地ハイライト対応)"
    ),
    layout_type="section",
    prompt_rules=(
        "**全体目次と章扉の使い分け:** 冒頭の全体アジェンダでは `section_number='AGENDA'` とし全章を `is_current=false` にせよ。各章の開始スライド（中扉）では `agenda_items` を維持したまま該当章のみ `is_current=true` に切り替えるか、短尺デッキでは `agenda_items` を省略したシンプル中扉を用いよ。",
        "**章構成の一貫性と左右差別化:** デッキ内で複数の章扉を配置する場合、`agenda_items` の章番号は `'01'〜'06'` 等の2桁半角表記に統一し、右ペインの章番号・章タイトル一覧は全章で同一表記に統一せよ。一方、左ペインの `title`・`subtitle` では右ペイン章名の単なる反復を避け、該当章で解き明かす核心論点・対象スコープを具体化せよ。",
    ),
)

SECTION_COL_WEIGHTS: Final[tuple[int, int]] = (1, 1)
SIMPLE_INSET_X: Final[Length] = Inches(1.300)
SECTION_ACCENT_WIDTH: Final[Length] = Inches(0.180)
SECTION_ACCENT_GAP: Final[Length] = Inches(0.280)
SECTION_BLOCK_HEIGHT_WITH_SUBTITLE: Final[Length] = Inches(2.000)
SECTION_BLOCK_HEIGHT_NO_SUBTITLE: Final[Length] = Inches(1.320)
SIMPLE_BLOCK_HEIGHT_WITH_SUBTITLE: Final[Length] = Inches(2.350)
SIMPLE_BLOCK_HEIGHT_NO_SUBTITLE: Final[Length] = Inches(1.660)
SPACE_AFTER_SECTION_NUM_PT: Final[float] = 8.0
SPACE_AFTER_SECTION_TITLE_PT: Final[float] = 14.0
AGENDA_NUM_COL_WIDTH: Final[Length] = Inches(0.650)
AGENDA_NUM_PAD_X: Final[Length] = Inches(0.100)
AGENDA_MAX_ROW_HEIGHT: Final[Length] = Inches(0.880)
ROW_SEP_BORDER: Final[TableBorderSpec] = TableBorderSpec(
    "bg_white", SlideMaster.BORDER_WIDTH_GAP_PT
)


@dataclass(frozen=True, slots=True)
class _AgendaRowStyle:
    """Visual tokens for active, muted, or overview agenda rows."""

    accent_color: ColorKey
    bg_color: ColorKey
    number_color: ColorKey
    title_color: ColorKey
    title_bold: bool


_ACTIVE_ROW_STYLE: Final[_AgendaRowStyle] = _AgendaRowStyle(
    "accent", "accent_bg", "accent", "primary", True
)
_MUTED_ROW_STYLE: Final[_AgendaRowStyle] = _AgendaRowStyle(
    "border", "bg_light", "text_muted", "text_muted", False
)
_OVERVIEW_ROW_STYLE: Final[_AgendaRowStyle] = _AgendaRowStyle(
    "primary", "bg_light", "primary", "text_dark", False
)


def _render_section_header(
    slide: Slide,
    box: BoundingBox,
    payload: Core04Payload,
    *,
    is_simple: bool = False,
) -> None:
    """Render vertically centered section header as a 2-column table with attached accent bar."""
    if is_simple:
        title_font_pt = SlideMaster.FONT_PT_COVER_TITLE
        block_h = (
            SIMPLE_BLOCK_HEIGHT_WITH_SUBTITLE
            if payload.subtitle
            else SIMPLE_BLOCK_HEIGHT_NO_SUBTITLE
        )
    else:
        title_font_pt = SlideMaster.FONT_PT_SECTION_TITLE
        block_h = (
            SECTION_BLOCK_HEIGHT_WITH_SUBTITLE
            if payload.subtitle
            else SECTION_BLOCK_HEIGHT_NO_SUBTITLE
        )
    block_box = box.center_vertical(block_h)
    accent_col, content_col = block_box.split_horizontal_left(SECTION_ACCENT_WIDTH, Length(0))
    accent_style = TableCellStyle(
        bg_color="primary",
        pad_x=Length(0),
        pad_y=Length(0),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    content_style = TableCellStyle(
        bg_color=None,
        pad_x=(SECTION_ACCENT_GAP, Length(0)),
        pad_y=Length(0),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    content_specs = (
        ParagraphSpec(
            payload.section_number,
            SlideMaster.FONT_PT_LEAD,
            "accent",
            bold=True,
            space_after_pt=SPACE_AFTER_SECTION_NUM_PT,
            max_lines=1,
            is_heading=True,
        ),
        ParagraphSpec(
            payload.title,
            title_font_pt,
            "primary",
            bold=True,
            space_after_pt=SPACE_AFTER_SECTION_TITLE_PT if payload.subtitle else None,
            max_lines=2,
            is_heading=True,
        ),
        ParagraphSpec(
            payload.subtitle,
            SlideMaster.FONT_PT_CARD_TITLE,
            "text_muted",
            max_lines=2,
        ),
    )
    ShapeBuilder.add_table(
        slide,
        block_box,
        ((TableCell((), accent_style), TableCell(content_specs, content_style)),),
        col_widths=(accent_col.width, content_col.width),
        row_heights=(block_box.height,),
    )


def _build_agenda_row(
    item: AgendaItem,
    r_idx: int,
    num_items: int,
    *,
    has_current: bool,
) -> tuple[TableCell, TableCell, TableCell]:
    """Build one agenda row with accent indicator, chapter number, and chapter title."""
    style = (
        _ACTIVE_ROW_STYLE
        if item.is_current
        else (_MUTED_ROW_STYLE if has_current else _OVERVIEW_ROW_STYLE)
    )
    b_top = ROW_SEP_BORDER if r_idx > 0 else None
    b_bot = ROW_SEP_BORDER if r_idx < num_items - 1 else None
    accent_style = TableCellStyle(
        bg_color=style.accent_color,
        border_top=b_top,
        border_bottom=b_bot,
        pad_x=Length(0),
        pad_y=Length(0),
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    num_style = TableCellStyle(
        bg_color=style.bg_color,
        border_top=b_top,
        border_bottom=b_bot,
        pad_x=AGENDA_NUM_PAD_X,
        pad_y=SlideMaster.CARD_PADDING_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    title_style = TableCellStyle(
        bg_color=style.bg_color,
        border_top=b_top,
        border_bottom=b_bot,
        pad_x=SlideMaster.CARD_PADDING_X,
        pad_y=SlideMaster.CARD_PADDING_Y,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    return (
        TableCell((), accent_style),
        TableCell(
            (
                ParagraphSpec(
                    item.number,
                    SlideMaster.FONT_PT_LEAD,
                    style.number_color,
                    bold=True,
                    alignment=PP_ALIGN.CENTER,
                    max_lines=1,
                    is_heading=True,
                ),
            ),
            num_style,
        ),
        TableCell(
            (
                ParagraphSpec(
                    item.title,
                    SlideMaster.FONT_PT_CARD_TITLE,
                    style.title_color,
                    bold=style.title_bold,
                    max_lines=1,
                    is_heading=True,
                ),
            ),
            title_style,
        ),
    )


def _render_agenda_table(slide: Slide, box: BoundingBox, items: ImmutableSeq[AgendaItem]) -> None:
    """Render right-hand chapter agenda table centered vertically within box."""
    num_items = len(items)
    has_current = any(item.is_current for item in items)
    table_box = box.center_vertical(Length(int(AGENDA_MAX_ROW_HEIGHT) * num_items))
    accent_col, rest = table_box.split_horizontal_left(SlideMaster.ACCENT_BAR_WIDTH, Length(0))
    num_col, title_col = rest.split_horizontal_left(AGENDA_NUM_COL_WIDTH, Length(0))
    row_heights = tuple(
        b.height for b in table_box.split_vertical_weights((1,) * num_items, Length(0))
    )
    rows = [
        _build_agenda_row(item, r_idx, num_items, has_current=has_current)
        for r_idx, item in enumerate(items)
    ]
    ShapeBuilder.add_table(
        slide,
        table_box,
        rows,
        col_widths=(accent_col.width, num_col.width, title_col.width),
        row_heights=row_heights,
    )


def render_core_04(slide: Slide, payload: Core04Payload, box: BoundingBox) -> None:
    """Render a section divider slide with optional right-hand agenda overview."""
    if payload.agenda_items is None:
        _render_section_header(slide, box.inset(SIMPLE_INSET_X, Length(0)), payload, is_simple=True)
        return
    left_pane, right_pane = box.split_horizontal_weights(SECTION_COL_WEIGHTS, SlideMaster.SPLIT_GAP)
    _render_section_header(slide, left_pane, payload)
    _render_agenda_table(slide, right_pane, payload.agenda_items)

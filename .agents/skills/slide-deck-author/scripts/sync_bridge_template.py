"""Synchronize and verify Layer-3 Excel waterfall bridge template against SSOT design tokens.

Reads universal design tokens from ``artifacts/ai_slide_rules.json`` (never importing
``slide_engine`` directly) and deterministically updates or checks the bundled
Office-native (ChartEx) waterfall workbook using Python standard libraries only.

Outputs a single-line JSON report to STDOUT and exits with:
  0: success (synchronized or zero-drift verified)
  1: argument error, schema error, or drift detected under --check
  2: unexpected runtime error
  3: filesystem I/O error
"""

from __future__ import annotations

import argparse
import io
import json
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Final, NoReturn

__all__ = [
    "EXIT_IO_ERROR",
    "EXIT_OK",
    "EXIT_RUNTIME_ERROR",
    "EXIT_VALIDATION_ERROR",
    "BridgeSyncError",
    "sync_or_check_bridge_template",
    "main",
]

EXIT_OK: Final[int] = 0
EXIT_VALIDATION_ERROR: Final[int] = 1
EXIT_RUNTIME_ERROR: Final[int] = 2
EXIT_IO_ERROR: Final[int] = 3

EMU_PER_INCH: Final[int] = 914_400
EMU_PER_PT: Final[int] = 12_700
CM_PER_INCH: Final[float] = 2.54
CENTIPT_SCALE: Final[int] = 100
FIXED_ZIP_DATE: Final[tuple[int, int, int, int, int, int]] = (2026, 1, 1, 0, 0, 0)
FIXED_W3CDTF_TIMESTAMP: Final[str] = "2026-01-01T00:00:00Z"
CANONICAL_CREATOR: Final[str] = "Slide Engine"
MAX_ARCHIVE_BYTES: Final[int] = 10 * 1024 * 1024
MAX_UNCOMPRESSED_BYTES: Final[int] = 32 * 1024 * 1024
EXPECTED_DATA_START_ROW: Final[int] = 7
EXPECTED_ENDING_FORMULA: Final[str] = f"SUM(D{EXPECTED_DATA_START_ROW}:INDEX(D:D,ROW()-1))"

NS_MAIN: Final[str] = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_A: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R: Final[str] = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CS: Final[str] = "http://schemas.microsoft.com/office/drawing/2012/chartStyle"
NS_CX: Final[str] = "http://schemas.microsoft.com/office/drawing/2014/chartex"
NS_XDR: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_MC: Final[str] = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_CX1: Final[str] = "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex"
NS_A16: Final[str] = "http://schemas.microsoft.com/office/drawing/2014/main"
NS_X14: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
NS_X14AC: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
NS_X15: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
NS_X15AC: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"
NS_X16R2: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2015/02/main"
NS_XR: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
NS_XR2: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"
NS_XR3: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"
NS_XR6: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6"
NS_XR10: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10"
NS_XCALCF: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures"
NS_CP: Final[str] = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
NS_DC: Final[str] = "http://purl.org/dc/elements/1.1/"
NS_DCTERMS: Final[str] = "http://purl.org/dc/terms/"
NS_DCMITYPE: Final[str] = "http://purl.org/dc/dcmitype/"
NS_XSI: Final[str] = "http://www.w3.org/2001/XMLSchema-instance"

_GLOBAL_XML_NAMESPACES: Final[tuple[tuple[str, str], ...]] = (
    ("", NS_MAIN),
    ("a", NS_A),
    ("r", NS_R),
    ("cs", NS_CS),
    ("cx", NS_CX),
    ("xdr", NS_XDR),
    ("mc", NS_MC),
    ("cx1", NS_CX1),
    ("a16", NS_A16),
    ("x14", NS_X14),
    ("x14ac", NS_X14AC),
    ("x15", NS_X15),
    ("x15ac", NS_X15AC),
    ("x16r2", NS_X16R2),
    ("xr", NS_XR),
    ("xr2", NS_XR2),
    ("xr3", NS_XR3),
    ("xr6", NS_XR6),
    ("xr10", NS_XR10),
    ("xcalcf", NS_XCALCF),
    ("cp", NS_CP),
    ("dc", NS_DC),
    ("dcterms", NS_DCTERMS),
    ("dcmitype", NS_DCMITYPE),
    ("xsi", NS_XSI),
)
for _pfx, _uri in _GLOBAL_XML_NAMESPACES:
    ET.register_namespace(_pfx, _uri)

_ROOT_XMLNS_RE: Final[re.Pattern[bytes]] = re.compile(rb'\sxmlns:([A-Za-z0-9_.-]+)="([^"]+)"')

_CHART_FRAME_KEYS: Final[tuple[tuple[int, str, str], ...]] = (
    (1, "single", "単体全幅 CORE-50"),
    (2, "split_wide_left", "左右分割 60:40 広幅 CORE-50"),
    (3, "split_half_left", "左右分割 50:50 半幅 CORE-50"),
)
_SHEET4_FRAME_ROWS: Final[tuple[tuple[int, str], ...]] = (
    (12, "single"),
    (13, "split_wide_left"),
    (14, "split_wide_right"),
    (15, "split_half_left"),
    (16, "split_half_right"),
)
_SHEET4_COLOR_ROWS: Final[tuple[tuple[int, str], ...]] = (
    (19, "primary"),
    (20, "status_positive"),
    (21, "status_negative"),
    (22, "text_dark"),
    (23, "text_muted"),
    (24, "border"),
)
_HEX_COLOR_LEN: Final[int] = 6
_HEX_DIGITS: Final[frozenset[str]] = frozenset("0123456789ABCDEF")
_MIN_WATERFALL_SUBTOTALS: Final[int] = 2


class BridgeSyncError(RuntimeError):
    """Structured error carrying deterministic CLI exit code and event metadata."""

    def __init__(self, exit_code: int, event: str, message: str) -> None:
        super().__init__(message)
        self.exit_code = exit_code
        self.event = event
        self.message = message

    def to_dict(self) -> dict[str, Any]:
        """Serialize error payload for single-line JSON CLI reporting."""
        return {"status": "error", "event": self.event, "message": self.message}


@dataclass(frozen=True, slots=True)
class FrameGeometry:
    """Canonical bounding box coordinates in EMUs."""

    left: int
    top: int
    width: int
    height: int


@dataclass(frozen=True, slots=True)
class DesignTokens:
    """Validated subset of ``artifacts/ai_slide_rules.json['design_tokens']``."""

    font_ea: str
    font_latin: str
    caption_pt: float
    label_pt: float
    colors: Mapping[str, str]
    baseline_color: str
    baseline_width_pt: float
    gridline_width_pt: float
    standard_frames: Mapping[str, FrameGeometry]
    takeaway_frames: Mapping[str, FrameGeometry]


class _StrictArgumentParser(argparse.ArgumentParser):
    """ArgumentParser routing parse failures to BridgeSyncError (exit code 1)."""

    def error(self, message: str) -> NoReturn:
        raise BridgeSyncError(EXIT_VALIDATION_ERROR, "cli_usage_error", message)


def _q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def _require_hex(value: Any, label: str) -> str:
    if (
        not isinstance(value, str)
        or len(value) != _HEX_COLOR_LEN
        or any(ch not in _HEX_DIGITS for ch in value.upper())
    ):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_rules_json",
            f"Invalid 6-digit RGB hex for {label}: {value!r}",
        )
    return value.upper()


def _require_positive_float(value: Any, label: str) -> float:
    if (
        isinstance(value, bool)
        or not isinstance(value, (int, float))
        or not math.isfinite(val := float(value))
        or val <= 0.0
    ):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_rules_json",
            f"Expected finite positive number for {label}: {value!r}",
        )
    return val


def _require_positive_int(value: Any, label: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value <= 0:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_rules_json",
            f"Expected positive integer for {label}: {value!r}",
        )
    return value


def _parse_frame_map(raw_map: Any, variant: str) -> dict[str, FrameGeometry]:
    if not isinstance(raw_map, dict):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_rules_json",
            f"design_tokens.guide_frames_emu.{variant} must be an object.",
        )
    expected_keys = {key for _, key in _SHEET4_FRAME_ROWS}
    frames: dict[str, FrameGeometry] = {}
    for key in sorted(expected_keys):
        raw_box = raw_map.get(key)
        if not isinstance(raw_box, dict):
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_rules_json",
                f"Missing guide frame geometry '{variant}.{key}'.",
            )
        frames[key] = FrameGeometry(
            left=_require_positive_int(raw_box.get("left"), f"{variant}.{key}.left"),
            top=_require_positive_int(raw_box.get("top"), f"{variant}.{key}.top"),
            width=_require_positive_int(raw_box.get("width"), f"{variant}.{key}.width"),
            height=_require_positive_int(raw_box.get("height"), f"{variant}.{key}.height"),
        )
    return frames


def _load_design_tokens(rules_path: Path) -> DesignTokens:
    try:
        raw_data = json.loads(rules_path.read_text(encoding="utf-8"))
    except OSError as exc:
        raise BridgeSyncError(
            EXIT_IO_ERROR, "io_error", f"Failed to read rules JSON '{rules_path}': {exc}"
        ) from exc
    except json.JSONDecodeError as exc:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR, "invalid_rules_json", f"Invalid JSON in '{rules_path}': {exc}"
        ) from exc

    dt = raw_data.get("design_tokens") if isinstance(raw_data, dict) else None
    if not isinstance(dt, dict):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_rules_json",
            "Missing 'design_tokens' object in rules JSON.",
        )
    fonts = dt.get("fonts")
    colors_raw = dt.get("colors")
    chart = dt.get("chart")
    frames_raw = dt.get("guide_frames_emu")
    if not (
        isinstance(fonts, dict)
        and isinstance(colors_raw, dict)
        and isinstance(chart, dict)
        and isinstance(frames_raw, dict)
    ):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_rules_json",
            "Incomplete 'design_tokens' subsections in rules JSON.",
        )
    ea, latin = fonts.get("ea"), fonts.get("latin")
    if not (isinstance(ea, str) and ea.strip() and isinstance(latin, str) and latin.strip()):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR, "invalid_rules_json", "Invalid font family names."
        )
    required_colors = (
        "primary",
        "secondary",
        "accent",
        "status_positive",
        "status_negative",
        "text_dark",
        "text_light",
        "text_muted",
        "bg_light",
        "bg_white",
        "border",
        "highlight_bg",
    )
    colors = {key: _require_hex(colors_raw.get(key), f"colors.{key}") for key in required_colors}
    return DesignTokens(
        font_ea=ea,
        font_latin=latin,
        caption_pt=_require_positive_float(fonts.get("caption_pt"), "fonts.caption_pt"),
        label_pt=_require_positive_float(fonts.get("label_pt"), "fonts.label_pt"),
        colors=colors,
        baseline_color=_require_hex(chart.get("baseline_color"), "chart.baseline_color"),
        baseline_width_pt=_require_positive_float(
            chart.get("baseline_width_pt"), "chart.baseline_width_pt"
        ),
        gridline_width_pt=_require_positive_float(
            chart.get("gridline_width_pt"), "chart.gridline_width_pt"
        ),
        standard_frames=_parse_frame_map(frames_raw.get("standard"), "standard"),
        takeaway_frames=_parse_frame_map(frames_raw.get("with_takeaway"), "with_takeaway"),
    )


def _parse_xml(raw_xml: bytes, entry_name: str) -> ET.Element:
    try:
        return ET.fromstring(raw_xml)
    except ET.ParseError as exc:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Malformed XML in '{entry_name}': {exc}",
        ) from exc


def _root_tag_bounds(raw_xml: bytes) -> tuple[int, int] | None:
    after_decl = 0
    if raw_xml.startswith(b"<?xml"):
        decl_end = raw_xml.find(b"?>")
        if decl_end < 0:
            return None
        after_decl = decl_end + 2
    start = raw_xml.find(b"<", after_decl)
    if start < 0:
        return None
    end = raw_xml.find(b">", start + 1)
    return (start, end) if end >= 0 else None


def _extract_root_xmlns(raw_xml: bytes) -> dict[str, str]:
    bounds = _root_tag_bounds(raw_xml)
    if bounds is None:
        return {}
    root_tag = raw_xml[bounds[0] : bounds[1] + 1]
    return {
        m.group(1).decode("ascii"): m.group(2).decode("utf-8")
        for m in _ROOT_XMLNS_RE.finditer(root_tag)
    }


def _ensure_root_xmlns(raw_xml: bytes, declarations: Mapping[str, str]) -> bytes:
    """Ensure namespace declarations on the root start tag only (handling self-closing roots)."""
    if not declarations:
        return raw_xml
    bounds = _root_tag_bounds(raw_xml)
    if bounds is None:
        return raw_xml
    root_start, root_end = bounds
    root_tag = raw_xml[root_start : root_end + 1]
    missing = [
        f' xmlns:{pfx}="{uri}"'.encode()
        for pfx, uri in declarations.items()
        if f"xmlns:{pfx}=".encode() not in root_tag
    ]
    if not missing:
        return raw_xml
    insert_pos = root_end - 1 if raw_xml[root_end - 1 : root_end + 1] == b"/>" else root_end
    return raw_xml[:insert_pos] + b"".join(missing) + raw_xml[insert_pos:]


def _serialize_xml(
    root: ET.Element,
    *,
    with_declaration: bool = True,
    preserve_xmlns_from: bytes | None = None,
) -> bytes:
    body = bytes(ET.tostring(root, encoding="utf-8", xml_declaration=False))
    out = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + body
        if with_declaration
        else body
    )
    if preserve_xmlns_from is not None:
        out = _ensure_root_xmlns(out, _extract_root_xmlns(preserve_xmlns_from))
    return out


def _emu_to_in(emu: int) -> float:
    return emu / EMU_PER_INCH


def _fmt_in_cm(emu: int) -> str:
    inches = _emu_to_in(emu)
    return f"{inches:.2f} in ({inches * CM_PER_INCH:.2f} cm)"


def _fmt_hex_rgb(hex_val: str) -> str:
    r = int(hex_val[0:2], 16)
    g = int(hex_val[2:4], 16)
    b = int(hex_val[4:6], 16)
    return f"#{hex_val} / RGB({r}, {g}, {b})"


def _sync_theme_xml(raw_xml: bytes, tokens: DesignTokens) -> bytes:
    root = _parse_xml(raw_xml, "xl/theme/theme1.xml")
    clr_scheme = root.find(f".//{_q(NS_A, 'clrScheme')}")
    if clr_scheme is None:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR, "invalid_template_xlsx", "Missing <a:clrScheme> in theme1.xml."
        )
    theme_map = {
        "dk1": tokens.colors["text_dark"],
        "lt1": tokens.colors["bg_white"],
        "dk2": tokens.colors["primary"],
        "lt2": tokens.colors["bg_light"],
        "accent1": tokens.colors["status_positive"],
        "accent2": tokens.colors["status_negative"],
        "accent3": tokens.colors["primary"],
        "accent4": tokens.colors["secondary"],
        "accent5": tokens.colors["accent"],
        "accent6": tokens.colors["text_muted"],
    }
    for slot, hex_val in theme_map.items():
        el = clr_scheme.find(_q(NS_A, slot))
        if el is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Missing <a:{slot}> in theme1.xml.",
            )
        el.clear()
        ET.SubElement(el, _q(NS_A, "srgbClr"), {"val": hex_val})

    for font_group in ("majorFont", "minorFont"):
        fg = root.find(f".//{_q(NS_A, font_group)}")
        if fg is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Missing <a:{font_group}> in theme1.xml.",
            )
        latin_el = fg.find(_q(NS_A, "latin"))
        ea_el = fg.find(_q(NS_A, "ea"))
        if latin_el is None or ea_el is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Missing <a:latin> or <a:ea> in theme1.xml/{font_group}.",
            )
        latin_el.set("typeface", tokens.font_latin)
        ea_el.set("typeface", tokens.font_ea)

    return _serialize_xml(root, preserve_xmlns_from=raw_xml)


def _sync_colors_xml(raw_xml: bytes, tokens: DesignTokens) -> bytes:
    root = _parse_xml(raw_xml, "xl/charts/colors.xml")
    palette = (
        tokens.colors["status_positive"],
        tokens.colors["status_negative"],
        tokens.colors["primary"],
        tokens.colors["secondary"],
        tokens.colors["accent"],
        tokens.colors["text_muted"],
    )
    color_els = [el for el in list(root) if el.tag in {_q(NS_A, "srgbClr"), _q(NS_A, "schemeClr")}]
    if len(color_els) < len(palette):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Expected at least {len(palette)} color entries in colors XML, found {len(color_els)}.",
        )
    for el, hex_val in zip(color_els, palette, strict=False):
        el.tag = _q(NS_A, "srgbClr")
        el.attrib.clear()
        el.set("val", hex_val)
    return _serialize_xml(root, with_declaration=False, preserve_xmlns_from=raw_xml)


def _set_style_text(
    node: ET.Element,
    *,
    size_pt: float,
    hex_color: str,
    bold: bool,
    tokens: DesignTokens,
) -> None:
    fref = node.find(_q(NS_CS, "fontRef"))
    if fref is not None:
        fref.clear()
        fref.set("idx", "minor")
        ET.SubElement(fref, _q(NS_A, "srgbClr"), {"val": hex_color})
    rpr = node.find(_q(NS_CS, "defRPr"))
    if rpr is None:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Missing <cs:defRPr> in style XML node '{node.tag}'.",
        )
    rpr.clear()
    rpr.set("sz", str(round(size_pt * CENTIPT_SCALE)))
    rpr.set("b", "1" if bold else "0")
    sf = ET.SubElement(rpr, _q(NS_A, "solidFill"))
    ET.SubElement(sf, _q(NS_A, "srgbClr"), {"val": hex_color})
    ET.SubElement(rpr, _q(NS_A, "latin"), {"typeface": tokens.font_latin})
    ET.SubElement(rpr, _q(NS_A, "ea"), {"typeface": tokens.font_ea})


def _set_style_line(
    node: ET.Element,
    *,
    width_pt: float | None,
    hex_color: str | None,
    no_fill_box: bool = False,
    cap_algn: bool = True,
) -> None:
    sp_pr = node.find(_q(NS_CS, "spPr"))
    if sp_pr is None:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Missing <cs:spPr> in style XML node '{node.tag}'.",
        )
    sp_pr.clear()
    if no_fill_box:
        ET.SubElement(sp_pr, _q(NS_A, "noFill"))
    if width_pt is None or hex_color is None:
        ln = ET.SubElement(sp_pr, _q(NS_A, "ln"))
        ET.SubElement(ln, _q(NS_A, "noFill"))
        return
    ln_attrs: dict[str, str] = {"w": str(round(width_pt * EMU_PER_PT)), "cap": "flat"}
    if cap_algn:
        ln_attrs["cmpd"] = "sng"
        ln_attrs["algn"] = "ctr"
    ln = ET.SubElement(sp_pr, _q(NS_A, "ln"), ln_attrs)
    sf = ET.SubElement(ln, _q(NS_A, "solidFill"))
    ET.SubElement(sf, _q(NS_A, "srgbClr"), {"val": hex_color})
    ET.SubElement(ln, _q(NS_A, "round"))


def _require_style_node(root: ET.Element, tag: str) -> ET.Element:
    node = root.find(_q(NS_CS, tag))
    if node is None:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR, "invalid_template_xlsx", f"Missing <cs:{tag}> in style XML."
        )
    return node


def _sync_style_xml(raw_xml: bytes, tokens: DesignTokens) -> bytes:
    root = _parse_xml(raw_xml, "xl/charts/style.xml")
    text_specs: tuple[tuple[str, float, str, bool], ...] = (
        ("chartArea", tokens.caption_pt, tokens.colors["text_dark"], False),
        ("categoryAxis", tokens.caption_pt, tokens.colors["text_dark"], False),
        ("valueAxis", tokens.caption_pt, tokens.colors["text_muted"], False),
        ("dataLabel", tokens.label_pt, tokens.colors["text_dark"], True),
        ("legend", tokens.caption_pt, tokens.colors["text_dark"], False),
        ("title", tokens.caption_pt, tokens.colors["text_muted"], False),
    )
    for tag, size_pt, hex_color, is_bold in text_specs:
        _set_style_text(
            _require_style_node(root, tag),
            size_pt=size_pt,
            hex_color=hex_color,
            bold=is_bold,
            tokens=tokens,
        )
    _set_style_line(
        _require_style_node(root, "chartArea"), width_pt=None, hex_color=None, no_fill_box=True
    )
    _set_style_line(
        _require_style_node(root, "categoryAxis"),
        width_pt=tokens.baseline_width_pt,
        hex_color=tokens.baseline_color,
    )
    _set_style_line(
        _require_style_node(root, "gridlineMajor"),
        width_pt=tokens.gridline_width_pt,
        hex_color=tokens.colors["border"],
    )
    _set_style_line(
        _require_style_node(root, "seriesLine"),
        width_pt=tokens.baseline_width_pt,
        hex_color=tokens.baseline_color,
        cap_algn=False,
    )
    return _serialize_xml(root, with_declaration=False, preserve_xmlns_from=raw_xml)


def _sync_drawing_xml(raw_xml: bytes, expected_box: FrameGeometry) -> bytes:
    root = _parse_xml(raw_xml, "xl/drawings/drawing.xml")
    anchor = root.find(_q(NS_XDR, "oneCellAnchor"))
    if anchor is None:
        anchor = root.find(_q(NS_XDR, "twoCellAnchor"))
    if anchor is None:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            "Missing chart anchor element in drawing XML.",
        )
    cx_str, cy_str = str(expected_box.width), str(expected_box.height)
    if anchor.tag == _q(NS_XDR, "twoCellAnchor"):
        anchor.tag = _q(NS_XDR, "oneCellAnchor")
        anchor.attrib.clear()
        to_el = anchor.find(_q(NS_XDR, "to"))
        if to_el is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                "Missing <xdr:to> inside <xdr:twoCellAnchor>.",
            )
        idx = list(anchor).index(to_el)
        anchor.remove(to_el)
        anchor.insert(idx, ET.Element(_q(NS_XDR, "ext"), {"cx": cx_str, "cy": cy_str}))
    else:
        existing_ext = anchor.find(_q(NS_XDR, "ext"))
        if existing_ext is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                "Missing <xdr:ext> inside <xdr:oneCellAnchor>.",
            )
        existing_ext.set("cx", cx_str)
        existing_ext.set("cy", cy_str)

    fallback_ext = anchor.find(f".//{_q(NS_MC, 'Fallback')}//{_q(NS_A, 'ext')}")
    if fallback_ext is not None:
        fallback_ext.set("cx", cx_str)
        fallback_ext.set("cy", cy_str)

    serialized = _serialize_xml(root, preserve_xmlns_from=raw_xml)
    return _ensure_root_xmlns(serialized, {"cx1": NS_CX1})


def _find_ending_formula(sheet_xml: bytes, entry_name: str = "worksheet") -> tuple[int, str] | None:
    s_root = _parse_xml(sheet_xml, entry_name)
    found: tuple[int, str] | None = None
    for row_el in s_root.findall(f".//{_q(NS_MAIN, 'sheetData')}/{_q(NS_MAIN, 'row')}"):
        r_num_str = row_el.attrib.get("r", "")
        if not r_num_str.isdigit():
            continue
        r_num = int(r_num_str)
        for cell in row_el.findall(_q(NS_MAIN, "c")):
            if cell.attrib.get("r") == f"D{r_num}":
                f_el = cell.find(_q(NS_MAIN, "f"))
                if f_el is not None and f_el.text:
                    found = (r_num, f_el.text.strip())
    return found


def _verify_chart_ex_and_formula(chart_xml: bytes, sheet_xml: bytes, chart_idx: int) -> list[str]:
    issues: list[str] = []
    c_root = _parse_xml(chart_xml, f"xl/charts/chartEx{chart_idx}.xml")
    series = c_root.find(f".//{_q(NS_CX, 'series')}")
    if series is None or series.attrib.get("layoutId") != "waterfall":
        issues.append(f"chartEx{chart_idx}: missing waterfall series layoutId.")
    vis = c_root.find(f".//{_q(NS_CX, 'layoutPr')}/{_q(NS_CX, 'visibility')}")
    if vis is None or vis.attrib.get("connectorLines") != "1":
        issues.append(f"chartEx{chart_idx}: connectorLines must be enabled.")
    subtotals = [
        int(el.attrib["val"])
        for el in c_root.findall(f".//{_q(NS_CX, 'subtotals')}/{_q(NS_CX, 'idx')}")
        if el.attrib.get("val", "").isdigit()
    ]
    ending = _find_ending_formula(sheet_xml, f"xl/worksheets/sheet{chart_idx}.xml")
    if ending is None:
        issues.append(f"sheet{chart_idx}: missing ending total SUM formula in column D.")
        return issues
    end_row, formula_text = ending
    if formula_text != EXPECTED_ENDING_FORMULA:
        issues.append(
            f"sheet{chart_idx}: D{end_row} formula {formula_text!r} != {EXPECTED_ENDING_FORMULA!r}."
        )
    expected_last_idx = end_row - EXPECTED_DATA_START_ROW
    if (
        len(subtotals) < _MIN_WATERFALL_SUBTOTALS
        or subtotals[0] != 0
        or subtotals[-1] != expected_last_idx
    ):
        issues.append(
            f"chartEx{chart_idx}: expected opening/closing subtotals [0, {expected_last_idx}], got {subtotals}."
        )
    return issues


def _sync_core_props_xml(raw_xml: bytes) -> bytes:
    """Scrub personal author metadata and normalize volatile timestamps in docProps/core.xml."""
    root = _parse_xml(raw_xml, "docProps/core.xml")
    if root.tag != _q(NS_CP, "coreProperties"):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            "Unexpected root element in docProps/core.xml.",
        )
    root.clear()
    creator = ET.SubElement(root, _q(NS_DC, "creator"))
    creator.text = CANONICAL_CREATOR
    modified_by = ET.SubElement(root, _q(NS_CP, "lastModifiedBy"))
    modified_by.text = CANONICAL_CREATOR
    w3c_type = {_q(NS_XSI, "type"): "dcterms:W3CDTF"}
    created = ET.SubElement(root, _q(NS_DCTERMS, "created"), w3c_type)
    created.text = FIXED_W3CDTF_TIMESTAMP
    modified = ET.SubElement(root, _q(NS_DCTERMS, "modified"), w3c_type)
    modified.text = FIXED_W3CDTF_TIMESTAMP
    out = _serialize_xml(root, preserve_xmlns_from=raw_xml)
    return _ensure_root_xmlns(out, {"dcmitype": NS_DCMITYPE})


def _sync_workbook_xml(raw_xml: bytes) -> bytes:
    """Strip machine-local <x15ac:absPath> directory metadata from xl/workbook.xml."""
    root = _parse_xml(raw_xml, "xl/workbook.xml")
    for child in list(root):
        if child.find(f".//{_q(NS_X15AC, 'absPath')}") is not None or child.tag == _q(
            NS_X15AC, "absPath"
        ):
            root.remove(child)
    return _serialize_xml(root, preserve_xmlns_from=raw_xml)


def _cell_xf_map(sheet_xml: bytes, entry_name: str) -> tuple[dict[str, int], set[int]]:
    s_root = _parse_xml(sheet_xml, entry_name)
    xf_by_ref: dict[str, int] = {}
    for cell in s_root.findall(f".//{_q(NS_MAIN, 'c')}"):
        ref = cell.attrib.get("r", "")
        raw_s = cell.attrib.get("s", "0")
        if not raw_s.isdigit():
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Non-numeric style index on {entry_name}!{ref}: {raw_s!r}",
            )
        if ref:
            xf_by_ref[ref] = int(raw_s)
    phonetic_ids = {
        int(el.attrib["fontId"])
        for el in s_root.findall(_q(NS_MAIN, "phoneticPr"))
        if el.attrib.get("fontId", "").isdigit()
    }
    return xf_by_ref, phonetic_ids


def _bind_role(role_map: dict[int, str], target_id: int, color_key: str, category: str) -> None:
    prev = role_map.get(target_id)
    if prev is not None and prev != color_key:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Conflicting {category}[{target_id}] color roles: '{prev}' vs '{color_key}'.",
        )
    role_map[target_id] = color_key


def _xf_attr_int(xfs: Sequence[ET.Element], xf_idx: int, attr: str) -> int:
    if not (0 <= xf_idx < len(xfs)):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Out-of-range cellXfs index: {xf_idx}.",
        )
    raw = xfs[xf_idx].attrib.get(attr, "0")
    if not raw.isdigit():
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Invalid {attr} on cellXfs[{xf_idx}]: {raw!r}.",
        )
    return int(raw)


def _require_ref_xf(xf_by_ref: Mapping[str, int], ref: str, sheet_label: str) -> int:
    if (xf_idx := xf_by_ref.get(ref)) is None:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Missing expected styled cell {sheet_label}!{ref}.",
        )
    return xf_idx


def _resolve_styles_roles(
    xfs: Sequence[ET.Element], entries: Mapping[str, bytes]
) -> tuple[dict[int, str], dict[int, str], dict[int, str], set[int]]:
    s1_xfs, ph1 = _cell_xf_map(entries["xl/worksheets/sheet1.xml"], "xl/worksheets/sheet1.xml")
    s4_xfs, ph4 = _cell_xf_map(entries["xl/worksheets/sheet4.xml"], "xl/worksheets/sheet4.xml")
    phonetic_ids = ph1 | ph4
    for idx in (2, 3):
        _, ph_extra = _cell_xf_map(
            entries[f"xl/worksheets/sheet{idx}.xml"], f"xl/worksheets/sheet{idx}.xml"
        )
        phonetic_ids |= ph_extra

    ending = _find_ending_formula(entries["xl/worksheets/sheet1.xml"], "xl/worksheets/sheet1.xml")
    if ending is None:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_structure",
            "sheet1: missing ending total SUM formula in column D.",
        )
    end_row = ending[0]

    font_bindings = (
        (0, "text_dark"),
        (_require_ref_xf(s1_xfs, "B2", "sheet1"), "text_light"),
        (_require_ref_xf(s1_xfs, "B3", "sheet1"), "text_muted"),
        (_require_ref_xf(s1_xfs, "B5", "sheet1"), "primary"),
        (_require_ref_xf(s1_xfs, "B6", "sheet1"), "text_light"),
        (_require_ref_xf(s1_xfs, "B7", "sheet1"), "primary"),
        (_require_ref_xf(s1_xfs, "C7", "sheet1"), "text_dark"),
        (_require_ref_xf(s1_xfs, "E7", "sheet1"), "text_muted"),
        (_require_ref_xf(s1_xfs, "B8", "sheet1"), "text_muted"),
        (_require_ref_xf(s1_xfs, "C8", "sheet1"), "text_dark"),
        (_require_ref_xf(s1_xfs, f"B{end_row + 2}", "sheet1"), "text_muted"),
        (_require_ref_xf(s1_xfs, f"B{end_row + 3}", "sheet1"), "primary"),
        (_require_ref_xf(s4_xfs, "B10", "sheet4"), "primary"),
    )
    fill_bindings = (
        (_require_ref_xf(s1_xfs, "B2", "sheet1"), "primary"),
        (_require_ref_xf(s1_xfs, "B3", "sheet1"), "bg_light"),
        (_require_ref_xf(s1_xfs, "C7", "sheet1"), "highlight_bg"),
        (_require_ref_xf(s1_xfs, "B8", "sheet1"), "bg_white"),
        *((_require_ref_xf(s4_xfs, f"C{r}", "sheet4"), key) for r, key in _SHEET4_COLOR_ROWS),
    )
    border_bindings = (
        (_require_ref_xf(s1_xfs, "B8", "sheet1"), "border"),
        (_require_ref_xf(s1_xfs, f"B{end_row}", "sheet1"), "primary"),
        (_require_ref_xf(s4_xfs, "B16", "sheet4"), "border"),
    )

    font_roles: dict[int, str] = {}
    for xf_idx, key in font_bindings:
        _bind_role(font_roles, _xf_attr_int(xfs, xf_idx, "fontId"), key, "font")
    fill_roles: dict[int, str] = {}
    for xf_idx, key in fill_bindings:
        _bind_role(fill_roles, _xf_attr_int(xfs, xf_idx, "fillId"), key, "fill")
    border_roles: dict[int, str] = {}
    for xf_idx, key in border_bindings:
        _bind_role(border_roles, _xf_attr_int(xfs, xf_idx, "borderId"), key, "border")
    return font_roles, fill_roles, border_roles, phonetic_ids


def _apply_styles_fonts(
    fonts: Sequence[ET.Element],
    font_roles: Mapping[int, str],
    phonetic_ids: set[int],
    tokens: DesignTokens,
) -> None:
    for idx, font_el in enumerate(fonts):
        if idx in phonetic_ids:
            continue
        role = font_roles.get(idx)
        if role is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Unmapped worksheet font[{idx}] in xl/styles.xml.",
            )
        name_el = font_el.find(_q(NS_MAIN, "name"))
        color_el = font_el.find(_q(NS_MAIN, "color"))
        if name_el is None or color_el is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Missing <name> or <color> on worksheet font[{idx}] in xl/styles.xml.",
            )
        name_el.set("val", tokens.font_ea)
        color_el.attrib.clear()
        color_el.set("rgb", f"FF{tokens.colors[role]}")


def _apply_styles_fills_and_borders(
    fills: Sequence[ET.Element],
    borders: Sequence[ET.Element],
    fill_roles: Mapping[int, str],
    border_roles: Mapping[int, str],
    tokens: DesignTokens,
) -> None:
    for idx, fill_el in enumerate(fills):
        pf = fill_el.find(_q(NS_MAIN, "patternFill"))
        if pf is None or pf.attrib.get("patternType") != "solid":
            continue
        role = fill_roles.get(idx)
        fg = pf.find(_q(NS_MAIN, "fgColor"))
        if role is None or fg is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Unmapped or malformed solid fill[{idx}] in xl/styles.xml.",
            )
        fg.attrib.clear()
        fg.set("rgb", f"FF{tokens.colors[role]}")

    for idx, border_el in enumerate(borders):
        color_els = border_el.findall(f".//{_q(NS_MAIN, 'color')}")
        if not color_els:
            continue
        role = border_roles.get(idx)
        if role is None:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Unmapped colored border[{idx}] in xl/styles.xml.",
            )
        for c_el in color_els:
            c_el.attrib.clear()
            c_el.set("rgb", f"FF{tokens.colors[role]}")


def _sync_styles_xml(raw_xml: bytes, entries: Mapping[str, bytes], tokens: DesignTokens) -> bytes:
    """Synchronize worksheet cell fonts, solid fills, and borders in xl/styles.xml."""
    root = _parse_xml(raw_xml, "xl/styles.xml")
    xfs = root.findall(f"{_q(NS_MAIN, 'cellXfs')}/{_q(NS_MAIN, 'xf')}")
    fonts = root.findall(f"{_q(NS_MAIN, 'fonts')}/{_q(NS_MAIN, 'font')}")
    fills = root.findall(f"{_q(NS_MAIN, 'fills')}/{_q(NS_MAIN, 'fill')}")
    borders = root.findall(f"{_q(NS_MAIN, 'borders')}/{_q(NS_MAIN, 'border')}")
    if not (xfs and fonts and fills and borders):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            "Incomplete cellXfs/fonts/fills/borders tables in xl/styles.xml.",
        )
    font_roles, fill_roles, border_roles, phonetic_ids = _resolve_styles_roles(xfs, entries)
    _apply_styles_fonts(fonts, font_roles, phonetic_ids, tokens)
    _apply_styles_fills_and_borders(fills, borders, fill_roles, border_roles, tokens)
    return _serialize_xml(root, preserve_xmlns_from=raw_xml)


def _expected_sheet_texts(tokens: DesignTokens) -> dict[str, dict[str, str]]:
    std = tokens.standard_frames
    tk = tokens.takeaway_frames
    per_sheet: dict[str, dict[str, str]] = {}
    for idx, frame_key, title_label in _CHART_FRAME_KEYS:
        box = std[frame_key]
        per_sheet[f"xl/worksheets/sheet{idx}.xml"] = {
            "B2": f"標準ウォーターフォール（{title_label}：{_emu_to_in(box.width):.2f} × {_emu_to_in(box.height):.2f} in）",
        }

    s4: dict[str, str] = {
        "C7": (
            "① PowerPointで CORE-50 スライドの上部仮設ガイド枠（テーブル）を削除（下部キャプションは残す）"
            " → ② 本ブックのグラフ枠を Ctrl+C"
            f" → ③ スライド上で通常の Ctrl+V（配色・{tokens.font_ea}/{tokens.font_latin} がそのまま維持されます）。"
        ),
        "B24": f"横補助線（{tokens.gridline_width_pt:g}pt）",
    }
    for row_num, frame_key in _SHEET4_FRAME_ROWS:
        sb = std[frame_key]
        tb = tk[frame_key]
        s_h_in, t_h_in = _emu_to_in(sb.height), _emu_to_in(tb.height)
        s4[f"D{row_num}"] = _fmt_in_cm(sb.left)
        s4[f"E{row_num}"] = _fmt_in_cm(sb.top)
        s4[f"F{row_num}"] = _fmt_in_cm(sb.width)
        s4[f"G{row_num}"] = (
            f"{s_h_in:.2f} in / {s_h_in * CM_PER_INCH:.2f} cm"
            f"（有: {t_h_in:.2f} in / {t_h_in * CM_PER_INCH:.2f} cm）"
        )
    for row_num, color_key in _SHEET4_COLOR_ROWS:
        s4[f"D{row_num}"] = _fmt_hex_rgb(tokens.colors[color_key])
    per_sheet["xl/worksheets/sheet4.xml"] = s4
    return per_sheet


def _resolve_cell_shared_string(
    cell: ET.Element,
    old_strings: Sequence[str],
    cell_overrides: Mapping[str, str],
    sheet_path: str,
) -> str | None:
    ref = cell.attrib.get("r", "")
    is_shared = cell.attrib.get("t") == "s"
    if not is_shared and ref not in cell_overrides:
        return None
    v_el = cell.find(_q(NS_MAIN, "v"))
    if not is_shared or v_el is None or v_el.text is None or not v_el.text.isdigit():
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Expected valid shared-string cell {sheet_path}!{ref}.",
        )
    if ref in cell_overrides:
        return cell_overrides[ref]
    cur_idx = int(v_el.text)
    if not (0 <= cur_idx < len(old_strings)):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Out-of-range sharedString index {cur_idx} in {sheet_path}!{ref}.",
        )
    return old_strings[cur_idx]


def _sync_shared_strings_and_sheets(
    entries: dict[str, bytes], tokens: DesignTokens
) -> dict[str, bytes]:
    """Deterministically sync sheet texts and rebuild garbage-collected sharedStrings.xml."""
    old_sst = _parse_xml(entries["xl/sharedStrings.xml"], "xl/sharedStrings.xml")
    old_strings = [
        "".join(t.text or "" for t in si.findall(f".//{_q(NS_MAIN, 't')}"))
        for si in old_sst.findall(_q(NS_MAIN, "si"))
    ]
    new_strings: list[str] = []
    new_index: dict[str, int] = {}
    total_refs = 0

    def _intern_fresh(text: str) -> int:
        if (idx := new_index.get(text)) is not None:
            return idx
        idx = len(new_strings)
        new_strings.append(text)
        new_index[text] = idx
        return idx

    updated = dict(entries)
    expected_by_sheet = _expected_sheet_texts(tokens)
    sheet_paths = sorted(
        name for name in updated if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
    )
    for sheet_path in sheet_paths:
        raw_sheet = updated[sheet_path]
        s_root = _parse_xml(raw_sheet, sheet_path)
        overrides = expected_by_sheet.get(sheet_path, {})
        found_refs: set[str] = set()
        for cell in s_root.findall(f".//{_q(NS_MAIN, 'c')}"):
            resolved = _resolve_cell_shared_string(cell, old_strings, overrides, sheet_path)
            if resolved is None:
                continue
            ref = cell.attrib.get("r", "")
            if ref in overrides:
                found_refs.add(ref)
            v_el = cell.find(_q(NS_MAIN, "v"))
            if v_el is not None:
                v_el.text = str(_intern_fresh(resolved))
            total_refs += 1
        missing_refs = sorted(set(overrides) - found_refs)
        if missing_refs:
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "invalid_template_xlsx",
                f"Missing expected text cell(s) in {sheet_path}: {', '.join(missing_refs)}",
            )
        updated[sheet_path] = _serialize_xml(s_root, preserve_xmlns_from=raw_sheet)

    new_sst = ET.Element(
        _q(NS_MAIN, "sst"),
        {"count": str(total_refs), "uniqueCount": str(len(new_strings))},
    )
    for text in new_strings:
        si_el = ET.SubElement(new_sst, _q(NS_MAIN, "si"))
        t_el = ET.SubElement(si_el, _q(NS_MAIN, "t"))
        t_el.text = text
    updated["xl/sharedStrings.xml"] = _serialize_xml(new_sst)
    return updated


def _build_synchronized_entries(
    raw_entries: Mapping[str, bytes], tokens: DesignTokens
) -> tuple[dict[str, bytes], list[str]]:
    entries = dict(raw_entries)
    issues: list[str] = []
    entries["docProps/core.xml"] = _sync_core_props_xml(entries["docProps/core.xml"])
    entries["xl/workbook.xml"] = _sync_workbook_xml(entries["xl/workbook.xml"])
    entries["xl/theme/theme1.xml"] = _sync_theme_xml(entries["xl/theme/theme1.xml"], tokens)
    for idx, frame_key, _ in _CHART_FRAME_KEYS:
        entries[f"xl/charts/colors{idx}.xml"] = _sync_colors_xml(
            entries[f"xl/charts/colors{idx}.xml"], tokens
        )
        entries[f"xl/charts/style{idx}.xml"] = _sync_style_xml(
            entries[f"xl/charts/style{idx}.xml"], tokens
        )
        entries[f"xl/drawings/drawing{idx}.xml"] = _sync_drawing_xml(
            entries[f"xl/drawings/drawing{idx}.xml"], tokens.standard_frames[frame_key]
        )
        issues.extend(
            _verify_chart_ex_and_formula(
                entries[f"xl/charts/chartEx{idx}.xml"],
                entries[f"xl/worksheets/sheet{idx}.xml"],
                idx,
            )
        )
    if issues:
        return entries, issues
    entries["xl/styles.xml"] = _sync_styles_xml(entries["xl/styles.xml"], entries, tokens)
    entries = _sync_shared_strings_and_sheets(entries, tokens)
    return entries, issues


def _pack_deterministic_zip(entries: Mapping[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(entries):
            info = zipfile.ZipInfo(filename=name, date_time=FIXED_ZIP_DATE)
            info.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(info, entries[name])
    return buf.getvalue()


def _read_xlsx_entries(template_path: Path) -> tuple[bytes, dict[str, bytes]]:
    try:
        file_size = template_path.stat().st_size
    except OSError as exc:
        raise BridgeSyncError(
            EXIT_IO_ERROR, "io_error", f"Failed to stat template '{template_path}': {exc}"
        ) from exc
    if file_size > MAX_ARCHIVE_BYTES:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Template exceeds maximum archive size ({MAX_ARCHIVE_BYTES} bytes): {file_size}",
        )
    try:
        raw_bytes = template_path.read_bytes()
    except OSError as exc:
        raise BridgeSyncError(
            EXIT_IO_ERROR, "io_error", f"Failed to read template '{template_path}': {exc}"
        ) from exc
    if not zipfile.is_zipfile(io.BytesIO(raw_bytes)):
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Template is not a valid .xlsx (ZIP) archive: {template_path}",
        )
    try:
        with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
            total_uncompressed = sum(info.file_size for info in zf.infolist())
            if total_uncompressed > MAX_UNCOMPRESSED_BYTES:
                raise BridgeSyncError(
                    EXIT_VALIDATION_ERROR,
                    "invalid_template_xlsx",
                    f"Template uncompressed size exceeds limit ({MAX_UNCOMPRESSED_BYTES} bytes).",
                )
            entries = {name: zf.read(name) for name in zf.namelist()}
    except zipfile.BadZipFile as exc:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Corrupted .xlsx ZIP archive '{template_path}': {exc}",
        ) from exc
    required = {
        "docProps/core.xml",
        "xl/workbook.xml",
        "xl/styles.xml",
        "xl/theme/theme1.xml",
        "xl/sharedStrings.xml",
        "xl/worksheets/sheet4.xml",
        *(f"xl/charts/colors{i}.xml" for i, _, _ in _CHART_FRAME_KEYS),
        *(f"xl/charts/style{i}.xml" for i, _, _ in _CHART_FRAME_KEYS),
        *(f"xl/charts/chartEx{i}.xml" for i, _, _ in _CHART_FRAME_KEYS),
        *(f"xl/drawings/drawing{i}.xml" for i, _, _ in _CHART_FRAME_KEYS),
        *(f"xl/worksheets/sheet{i}.xml" for i, _, _ in _CHART_FRAME_KEYS),
    }
    missing = sorted(required - set(entries))
    if missing:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_xlsx",
            f"Template archive missing required XML entries: {', '.join(missing)}",
        )
    return raw_bytes, entries


def sync_or_check_bridge_template(
    rules_path: Path,
    template_path: Path,
    *,
    check_only: bool = False,
) -> dict[str, Any]:
    """Synchronize or verify bridge template OpenXML tokens against SSOT rules JSON."""
    tokens = _load_design_tokens(rules_path)
    original_bytes, raw_entries = _read_xlsx_entries(template_path)
    synced_entries, structural_issues = _build_synchronized_entries(raw_entries, tokens)
    if structural_issues:
        raise BridgeSyncError(
            EXIT_VALIDATION_ERROR,
            "invalid_template_structure",
            "; ".join(structural_issues),
        )
    changed_entries = sorted(
        name for name, data in synced_entries.items() if raw_entries.get(name) != data
    )
    packed = _pack_deterministic_zip(synced_entries)
    bytes_differ = packed != original_bytes

    if check_only:
        if changed_entries or bytes_differ:
            detail = (
                f"XML drift in: {', '.join(changed_entries)}"
                if changed_entries
                else "Non-deterministic ZIP packaging drift detected."
            )
            raise BridgeSyncError(
                EXIT_VALIDATION_ERROR,
                "drift_detected",
                f"{detail}. Run sync_bridge_template.py to synchronize.",
            )
        return {
            "status": "ok",
            "event": "bridge_template_checked",
            "template": str(template_path),
            "charts_verified": len(_CHART_FRAME_KEYS),
            "drifted": False,
        }

    if bytes_differ:
        try:
            template_path.write_bytes(packed)
        except OSError as exc:
            raise BridgeSyncError(
                EXIT_IO_ERROR, "io_error", f"Failed to write template '{template_path}': {exc}"
            ) from exc

    return {
        "status": "ok",
        "event": "bridge_template_synced",
        "template": str(template_path),
        "charts_synced": len(_CHART_FRAME_KEYS),
        "changed_entries": changed_entries,
        "updated": bytes_differ,
    }


def _default_repo_root() -> Path:
    return Path(__file__).resolve().parents[4]


def _parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    repo_root = _default_repo_root()
    parser = _StrictArgumentParser(
        description="Synchronize and verify Layer-3 Excel waterfall bridge template against SSOT."
    )
    parser.add_argument(
        "--check",
        action="store_true",
        help="Verify zero drift without modifying disk (exit 1 on drift).",
    )
    parser.add_argument(
        "--rules",
        type=Path,
        default=repo_root / "artifacts" / "ai_slide_rules.json",
        help="Path to artifacts/ai_slide_rules.json.",
    )
    parser.add_argument(
        "--template",
        type=Path,
        default=Path(__file__).resolve().parents[1] / "assets" / "waterfall_bridge_template.xlsx",
        help="Path to waterfall_bridge_template.xlsx.",
    )
    return parser.parse_args(argv)


def _emit_json(payload: Mapping[str, Any]) -> None:
    sys.stdout.write(json.dumps(payload, ensure_ascii=False) + "\n")
    sys.stdout.flush()


def main(argv: Sequence[str] | None = None) -> NoReturn:
    """Run CLI entry point and exit with standardized status code."""
    try:
        args = _parse_args(argv)
        result = sync_or_check_bridge_template(
            args.rules, args.template, check_only=bool(args.check)
        )
    except BridgeSyncError as exc:
        _emit_json(exc.to_dict())
        raise SystemExit(exc.exit_code) from None
    except Exception as exc:
        _emit_json(
            {
                "status": "error",
                "event": "unexpected_error",
                "error_type": type(exc).__name__,
                "message": str(exc),
            }
        )
        raise SystemExit(EXIT_RUNTIME_ERROR) from None
    _emit_json(result)
    raise SystemExit(EXIT_OK)


if __name__ == "__main__":
    main()

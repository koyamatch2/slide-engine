"""Invariant test suite for Layer-3 auxiliary scripts (zero mocks)."""

from __future__ import annotations

import io
import json
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping
from pathlib import Path
from typing import Any, Final

SCRIPTS_DIR: Final[Path] = Path(__file__).resolve().parent
SKILL_DIR: Final[Path] = SCRIPTS_DIR.parent
REPO_ROOT: Final[Path] = SCRIPTS_DIR.parents[3]
CANONICAL_TEMPLATE: Final[Path] = SKILL_DIR / "assets" / "waterfall_bridge_template.xlsx"
CANONICAL_RULES: Final[Path] = REPO_ROOT / "artifacts" / "ai_slide_rules.json"

NS_MAIN: Final[str] = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_XDR: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"

EXIT_OK: Final[int] = 0
EXIT_VALIDATION_ERROR: Final[int] = 1
EXIT_IO_ERROR: Final[int] = 3
FIXED_ZIP_DATE: Final[tuple[int, int, int, int, int, int]] = (2026, 1, 1, 0, 0, 0)
DIRTY_ZIP_DATE: Final[tuple[int, int, int, int, int, int]] = (2025, 6, 15, 12, 0, 0)
CHART_FRAME_KEYS: Final[tuple[tuple[int, str], ...]] = (
    (1, "single"),
    (2, "split_wide_left"),
    (3, "split_half_left"),
)


def _q(ns: str, tag: str) -> str:
    return f"{{{ns}}}{tag}"


def _read_zip_entries(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path, "r") as zf:
        return {name: zf.read(name) for name in zf.namelist()}


def _write_zip_entries(
    path: Path,
    entries: Mapping[str, bytes],
    *,
    date_time: tuple[int, int, int, int, int, int] = FIXED_ZIP_DATE,
    reverse_order: bool = False,
) -> None:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(entries, reverse=reverse_order):
            info = zipfile.ZipInfo(filename=name, date_time=date_time)
            info.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(info, entries[name])
    path.write_bytes(buf.getvalue())


def _run_sync_cli(
    rules_path: Path,
    template_path: Path,
    *,
    check_only: bool = False,
) -> tuple[int, dict[str, Any]]:
    argv = ["--rules", str(rules_path), "--template", str(template_path)]
    if check_only:
        argv.insert(0, "--check")
    proc = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "sync_bridge_template.py"), *argv],
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=False,
    )
    assert proc.stderr == ""
    lines = proc.stdout.strip().splitlines()
    assert len(lines) == 1
    payload = json.loads(lines[0])
    assert isinstance(payload, dict)
    assert payload["status"] == ("ok" if proc.returncode == EXIT_OK else "error")
    return proc.returncode, payload


def _dirty_bridge_entries(entries: Mapping[str, bytes]) -> dict[str, bytes]:
    mutated = dict(entries)
    mutated["docProps/core.xml"] = (
        mutated["docProps/core.xml"]
        .replace(b"Slide Engine", b"Personal Author")
        .replace(b"2026-01-01T00:00:00Z", b"2099-12-31T23:59:59Z")
    )
    mutated["xl/workbook.xml"] = mutated["xl/workbook.xml"].replace(
        b"</workbook>",
        b'<x15ac:absPath xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac" url="C:\\Users\\local\\"/></workbook>',
    )
    d1 = mutated["xl/drawings/drawing1.xml"].replace(b"oneCellAnchor", b"twoCellAnchor")
    mutated["xl/drawings/drawing1.xml"] = re.sub(
        rb'<xdr:ext cx="\d+" cy="\d+" />',
        b"<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>",
        d1,
        count=1,
    )
    return mutated


def _assert_ooxml_invariants(
    entries: Mapping[str, bytes], design_tokens: Mapping[str, Any]
) -> None:
    for name, raw in entries.items():
        if name.endswith((".xml", ".rels")):
            ET.fromstring(raw)

    styles = ET.fromstring(entries["xl/styles.xml"])
    xfs = styles.findall(f"{_q(NS_MAIN, 'cellXfs')}/{_q(NS_MAIN, 'xf')}")
    font_cnt = len(styles.findall(f"{_q(NS_MAIN, 'fonts')}/{_q(NS_MAIN, 'font')}"))
    fill_cnt = len(styles.findall(f"{_q(NS_MAIN, 'fills')}/{_q(NS_MAIN, 'fill')}"))
    border_cnt = len(styles.findall(f"{_q(NS_MAIN, 'borders')}/{_q(NS_MAIN, 'border')}"))
    for xf in xfs:
        assert 0 <= int(xf.attrib.get("fontId", "0")) < font_cnt
        assert 0 <= int(xf.attrib.get("fillId", "0")) < fill_cnt
        assert 0 <= int(xf.attrib.get("borderId", "0")) < border_cnt

    sst = ET.fromstring(entries["xl/sharedStrings.xml"])
    unique_cnt = len(sst.findall(_q(NS_MAIN, "si")))
    assert int(sst.attrib["uniqueCount"]) == unique_cnt
    total_refs = 0
    for name, raw in entries.items():
        if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
            continue
        for cell in ET.fromstring(raw).findall(f".//{_q(NS_MAIN, 'c')}"):
            assert 0 <= int(cell.attrib.get("s", "0")) < len(xfs)
            if cell.attrib.get("t") == "s":
                v_el = cell.find(_q(NS_MAIN, "v"))
                assert v_el is not None and v_el.text is not None
                assert 0 <= int(v_el.text) < unique_cnt
                total_refs += 1
    assert int(sst.attrib["count"]) == total_refs

    standard_frames = design_tokens["guide_frames_emu"]["standard"]
    for idx, frame_key in CHART_FRAME_KEYS:
        drawing = ET.fromstring(entries[f"xl/drawings/drawing{idx}.xml"])
        assert drawing.find(_q(NS_XDR, "twoCellAnchor")) is None
        ext = drawing.find(f"{_q(NS_XDR, 'oneCellAnchor')}/{_q(NS_XDR, 'ext')}")
        assert ext is not None
        assert int(ext.attrib["cx"]) == standard_frames[frame_key]["width"]
        assert int(ext.attrib["cy"]) == standard_frames[frame_key]["height"]

    assert (
        ET.fromstring(entries["xl/workbook.xml"]).find(
            f".//{{{'http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac'}}}absPath"
        )
        is None
    )


def test_bridge_algebra_ooxml_and_cli_invariants(tmp_path: Path) -> None:
    """Verify non-destructive check, convergence, idempotence, ZIP determinism, OOXML integrity, and CLI exit codes."""
    canonical_rules = json.loads(CANONICAL_RULES.read_text(encoding="utf-8"))
    tpl_copy = tmp_path / "bridge.xlsx"
    _write_zip_entries(tpl_copy, _dirty_bridge_entries(_read_zip_entries(CANONICAL_TEMPLATE)))

    dirty_before = tpl_copy.read_bytes()
    code, payload = _run_sync_cli(CANONICAL_RULES, tpl_copy, check_only=True)
    assert code == EXIT_VALIDATION_ERROR and payload["event"] == "drift_detected"
    assert tpl_copy.read_bytes() == dirty_before

    code, sync_res = _run_sync_cli(CANONICAL_RULES, tpl_copy)
    assert code == EXIT_OK and sync_res["updated"] is True
    _assert_ooxml_invariants(_read_zip_entries(tpl_copy), canonical_rules["design_tokens"])

    code, check_res = _run_sync_cli(CANONICAL_RULES, tpl_copy, check_only=True)
    assert code == EXIT_OK and check_res["drifted"] is False

    synced_bytes = tpl_copy.read_bytes()
    code, again_res = _run_sync_cli(CANONICAL_RULES, tpl_copy)
    assert code == EXIT_OK and again_res["updated"] is False and again_res["changed_entries"] == []
    assert tpl_copy.read_bytes() == synced_bytes

    _write_zip_entries(
        tpl_copy, _read_zip_entries(tpl_copy), date_time=DIRTY_ZIP_DATE, reverse_order=True
    )
    zip_dirty_bytes = tpl_copy.read_bytes()
    code, zip_res = _run_sync_cli(CANONICAL_RULES, tpl_copy, check_only=True)
    assert code == EXIT_VALIDATION_ERROR and zip_res["event"] == "drift_detected"
    assert tpl_copy.read_bytes() == zip_dirty_bytes

    corrupt = tmp_path / "corrupt.xlsx"
    corrupt.write_bytes(b"not a zip archive")
    code, corrupt_res = _run_sync_cli(CANONICAL_RULES, corrupt)
    assert code == EXIT_VALIDATION_ERROR and corrupt_res["event"] == "invalid_template_xlsx"
    assert corrupt.read_bytes() == b"not a zip archive"

    code, missing_res = _run_sync_cli(CANONICAL_RULES, tmp_path / "missing.xlsx", check_only=True)
    assert code == EXIT_IO_ERROR and missing_res["event"] == "io_error"

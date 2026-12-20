"""Invariant test suite for Layer-3 auxiliary scripts (zero mocks)."""

from __future__ import annotations

import copy
import io
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Iterator, Mapping, Sequence
from functools import partial
from pathlib import Path
from typing import Any, Final

import pytest
from export_slides import (
    DEFAULT_TIMEOUT,
    DEFAULT_WIDTH,
    EXIT_OK,
    EXIT_VALIDATION_ERROR,
    MAX_WIDTH,
    MIN_WIDTH,
    SlideExportError,
    export_slides_to_png,
)
from export_slides import main as export_main
from sync_bridge_template import (
    EXIT_IO_ERROR as SYNC_EXIT_IO_ERROR,
)
from sync_bridge_template import (
    EXIT_OK as SYNC_EXIT_OK,
)
from sync_bridge_template import (
    EXIT_VALIDATION_ERROR as SYNC_EXIT_VALIDATION_ERROR,
)
from sync_bridge_template import (
    BridgeSyncError,
    sync_or_check_bridge_template,
)
from sync_bridge_template import (
    main as sync_main,
)

SCRIPTS_DIR: Final[Path] = Path(__file__).resolve().parent
SKILL_DIR: Final[Path] = SCRIPTS_DIR.parent
REPO_ROOT: Final[Path] = SCRIPTS_DIR.parents[3]
CANONICAL_TEMPLATE: Final[Path] = SKILL_DIR / "assets" / "waterfall_bridge_template.xlsx"
CANONICAL_RULES: Final[Path] = REPO_ROOT / "artifacts" / "ai_slide_rules.json"

NS_MAIN: Final[str] = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_XDR: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
NS_X15AC: Final[str] = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"
NS_CP: Final[str] = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
NS_DC: Final[str] = "http://purl.org/dc/elements/1.1/"
NS_DCTERMS: Final[str] = "http://purl.org/dc/terms/"

FIXED_ZIP_DATE: Final[tuple[int, int, int, int, int, int]] = (2026, 1, 1, 0, 0, 0)
DIRTY_ZIP_DATE: Final[tuple[int, int, int, int, int, int]] = (2025, 6, 15, 12, 0, 0)
EMU_PER_INCH: Final[int] = 914_400
OVERSIZED_ARCHIVE_BYTES: Final[int] = 10 * 1024 * 1024 + 1
ZIP_BOMB_PAYLOAD_BYTES: Final[int] = 33 * 1024 * 1024
CHART_FRAME_KEYS: Final[tuple[tuple[int, str], ...]] = (
    (1, "single"),
    (2, "split_wide_left"),
    (3, "split_half_left"),
)
UNPROJECTED_COLORS: Final[frozenset[str]] = frozenset({"accent_bg"})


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


def _parse_single_json_line(raw: str) -> dict[str, Any]:
    lines = raw.strip().splitlines()
    assert len(lines) == 1
    parsed = json.loads(lines[0])
    assert isinstance(parsed, dict)
    return parsed


def _load_canonical_rules() -> dict[str, Any]:
    loaded = json.loads(CANONICAL_RULES.read_text(encoding="utf-8"))
    assert isinstance(loaded, dict)
    return loaded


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


def _assert_styles_and_sst_integrity(entries: Mapping[str, bytes]) -> None:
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


def _assert_ooxml_invariants(
    entries: Mapping[str, bytes], design_tokens: Mapping[str, Any]
) -> None:
    for name, raw in entries.items():
        if name.endswith((".xml", ".rels")):
            ET.fromstring(raw)
    _assert_styles_and_sst_integrity(entries)

    standard_frames = design_tokens["guide_frames_emu"]["standard"]
    for idx, frame_key in CHART_FRAME_KEYS:
        drawing = ET.fromstring(entries[f"xl/drawings/drawing{idx}.xml"])
        assert drawing.find(_q(NS_XDR, "twoCellAnchor")) is None
        ext = drawing.find(f"{_q(NS_XDR, 'oneCellAnchor')}/{_q(NS_XDR, 'ext')}")
        assert ext is not None
        assert int(ext.attrib["cx"]) == standard_frames[frame_key]["width"]
        assert int(ext.attrib["cy"]) == standard_frames[frame_key]["height"]

    core = ET.fromstring(entries["docProps/core.xml"])
    assert core.findtext(_q(NS_DC, "creator")) == "Slide Engine"
    assert core.findtext(_q(NS_CP, "lastModifiedBy")) == "Slide Engine"
    assert core.findtext(_q(NS_DCTERMS, "created")) == "2026-01-01T00:00:00Z"
    assert core.findtext(_q(NS_DCTERMS, "modified")) == "2026-01-01T00:00:00Z"
    assert ET.fromstring(entries["xl/workbook.xml"]).find(f".//{_q(NS_X15AC, 'absPath')}") is None


def _alt_hex(hex_val: str) -> str:
    return f"{(int(hex_val, 16) ^ 0x112233):06X}"


def _set_token_field(rules: dict[str, Any], section: str, key: str, value: Any) -> None:
    rules["design_tokens"][section][key] = value


def _bump_frame_axis(
    rules: dict[str, Any], variants: tuple[str, ...], frame_key: str, axis: str
) -> None:
    for variant in variants:
        rules["design_tokens"]["guide_frames_emu"][variant][frame_key][axis] += EMU_PER_INCH


def _iter_projected_token_mutators(
    canonical_rules: Mapping[str, Any],
) -> Iterator[tuple[str, Callable[[dict[str, Any]], None]]]:
    dt = canonical_rules["design_tokens"]
    for key, val in dt["fonts"].items():
        new_val: Any = f"{val} Alt" if isinstance(val, str) else float(val) + 1.0
        yield f"fonts.{key}", partial(_set_token_field, section="fonts", key=key, value=new_val)
    for key, val in dt["colors"].items():
        if key not in UNPROJECTED_COLORS:
            yield (
                f"colors.{key}",
                partial(_set_token_field, section="colors", key=key, value=_alt_hex(val)),
            )
    for key, val in dt["chart"].items():
        new_val = _alt_hex(val) if isinstance(val, str) else float(val) + 0.5
        yield f"chart.{key}", partial(_set_token_field, section="chart", key=key, value=new_val)
    for frame_key in dt["guide_frames_emu"]["standard"]:
        for axis in ("left", "top", "width"):
            yield (
                f"guide_frames_emu.{frame_key}.{axis}",
                partial(
                    _bump_frame_axis,
                    variants=("standard", "with_takeaway"),
                    frame_key=frame_key,
                    axis=axis,
                ),
            )
        for variant in ("standard", "with_takeaway"):
            yield (
                f"guide_frames_emu.{variant}.{frame_key}.height",
                partial(_bump_frame_axis, variants=(variant,), frame_key=frame_key, axis="height"),
            )


def _set_nested(root: dict[str, Any], path: tuple[str, ...], value: Any, *, delete: bool) -> None:
    cur: dict[str, Any] = root
    for seg in path[:-1]:
        cur = cur[seg]
    if delete:
        del cur[path[-1]]
    else:
        cur[path[-1]] = value


def _invalid_leaf_values(path: tuple[str, ...], val: Any) -> tuple[Any, ...]:
    if isinstance(val, str):
        if "colors" in path or path[-1].endswith("_color"):
            return ("", "#112233", "11223G", 123456)
        return ("", "   ", None)
    if isinstance(val, int):
        return (0, -1, True, 1.5)
    return (0, -1.0, True, "1.0", float("nan"), float("inf"))


def _iter_schema_corruptions(
    canonical_rules: Mapping[str, Any],
) -> Iterator[tuple[str, dict[str, Any]]]:
    def _walk(node: Mapping[str, Any], prefix: tuple[str, ...]) -> Iterator[tuple[str, Any, bool]]:
        for key, val in node.items():
            path = (*prefix, key)
            yield (".".join(path), path, True)
            if isinstance(val, dict):
                yield (f"{'.'.join(path)}=[]", (path, []), False)
                yield from _walk(val, path)
            else:
                for bad in _invalid_leaf_values(path, val):
                    yield (f"{'.'.join(path)}={bad!r}", (path, bad), False)

    for label, payload, is_delete in _walk({"design_tokens": canonical_rules["design_tokens"]}, ()):
        mutated = copy.deepcopy(dict(canonical_rules))
        if is_delete:
            _set_nested(mutated, payload, None, delete=True)
        else:
            path, bad_val = payload
            _set_nested(mutated, path, bad_val, delete=False)
        yield label, mutated


def _assert_bridge_fails_nondestructively(
    xlsx_path: Path, expected_code: int, expected_event: str, *, check_only: bool = False
) -> None:
    before = xlsx_path.read_bytes() if xlsx_path.is_file() else None
    with pytest.raises(BridgeSyncError) as exc_info:
        sync_or_check_bridge_template(CANONICAL_RULES, xlsx_path, check_only=check_only)
    assert exc_info.value.exit_code == expected_code
    assert exc_info.value.event == expected_event
    if before is not None:
        assert xlsx_path.read_bytes() == before


# ======================================================================
# 1. sync_bridge_template.py Invariants
# ======================================================================


def test_bridge_algebra_and_ooxml_invariants(tmp_path: Path) -> None:
    """Verify non-destructive check, convergence, byte-level idempotence, ZIP determinism, and OOXML integrity."""
    canonical_rules = _load_canonical_rules()
    tpl_copy = tmp_path / "bridge.xlsx"
    _write_zip_entries(tpl_copy, _dirty_bridge_entries(_read_zip_entries(CANONICAL_TEMPLATE)))
    _assert_bridge_fails_nondestructively(
        tpl_copy, SYNC_EXIT_VALIDATION_ERROR, "drift_detected", check_only=True
    )

    sync_res = sync_or_check_bridge_template(CANONICAL_RULES, tpl_copy, check_only=False)
    assert sync_res["status"] == "ok" and sync_res["updated"] is True
    _assert_ooxml_invariants(_read_zip_entries(tpl_copy), canonical_rules["design_tokens"])
    assert (
        sync_or_check_bridge_template(CANONICAL_RULES, tpl_copy, check_only=True)["drifted"]
        is False
    )

    synced_bytes = tpl_copy.read_bytes()
    again_res = sync_or_check_bridge_template(CANONICAL_RULES, tpl_copy, check_only=False)
    assert again_res["updated"] is False and again_res["changed_entries"] == []
    assert tpl_copy.read_bytes() == synced_bytes

    _write_zip_entries(
        tpl_copy, _read_zip_entries(tpl_copy), date_time=DIRTY_ZIP_DATE, reverse_order=True
    )
    _assert_bridge_fails_nondestructively(
        tpl_copy, SYNC_EXIT_VALIDATION_ERROR, "drift_detected", check_only=True
    )


def test_bridge_token_bijective_propagation(tmp_path: Path) -> None:
    """Verify every projected token triggers drift detection and joint sync preserves OOXML integrity."""
    canonical_rules = _load_canonical_rules()
    rules_path = tmp_path / "perturbed_rules.json"
    all_mutated = copy.deepcopy(canonical_rules)
    count = 0
    for label, mutate in _iter_projected_token_mutators(canonical_rules):
        count += 1
        single_mutated = copy.deepcopy(canonical_rules)
        mutate(single_mutated)
        mutate(all_mutated)
        rules_path.write_text(json.dumps(single_mutated, ensure_ascii=False), encoding="utf-8")
        with pytest.raises(BridgeSyncError) as exc_info:
            sync_or_check_bridge_template(rules_path, CANONICAL_TEMPLATE, check_only=True)
        assert exc_info.value.exit_code == SYNC_EXIT_VALIDATION_ERROR, label
        assert exc_info.value.event == "drift_detected", label
    assert count > 0

    rules_path.write_text(json.dumps(all_mutated, ensure_ascii=False), encoding="utf-8")
    tpl_copy = tmp_path / "synced_all.xlsx"
    tpl_copy.write_bytes(CANONICAL_TEMPLATE.read_bytes())
    res = sync_or_check_bridge_template(rules_path, tpl_copy, check_only=False)
    assert res["status"] == "ok" and res["updated"] is True
    assert sync_or_check_bridge_template(rules_path, tpl_copy, check_only=True)["drifted"] is False
    _assert_ooxml_invariants(_read_zip_entries(tpl_copy), all_mutated["design_tokens"])


def test_bridge_rules_schema_total_fail_closed(tmp_path: Path) -> None:
    """Verify every design_tokens key/leaf corruption and syntax/IO error fails closed."""
    with pytest.raises(BridgeSyncError) as io_exc:
        sync_or_check_bridge_template(
            tmp_path / "missing.json", CANONICAL_TEMPLATE, check_only=True
        )
    assert io_exc.value.exit_code == SYNC_EXIT_IO_ERROR and io_exc.value.event == "io_error"

    rules_path = tmp_path / "bad_rules.json"
    for raw_text in ("{bad", "[]"):
        rules_path.write_text(raw_text, encoding="utf-8")
        with pytest.raises(BridgeSyncError) as syn_exc:
            sync_or_check_bridge_template(rules_path, CANONICAL_TEMPLATE, check_only=True)
        assert syn_exc.value.exit_code == SYNC_EXIT_VALIDATION_ERROR
        assert syn_exc.value.event == "invalid_rules_json"

    for label, bad_rules in _iter_schema_corruptions(_load_canonical_rules()):
        rules_path.write_text(json.dumps(bad_rules, allow_nan=True), encoding="utf-8")
        with pytest.raises(BridgeSyncError) as exc_info:
            sync_or_check_bridge_template(rules_path, CANONICAL_TEMPLATE, check_only=True)
        assert exc_info.value.exit_code == SYNC_EXIT_VALIDATION_ERROR, label
        assert exc_info.value.event == "invalid_rules_json", label


def test_bridge_archive_total_fail_closed_and_nondestructive(tmp_path: Path) -> None:
    """Verify missing/corrupted XML entries and size/ZIP violations fail closed without modifying disk."""
    _assert_bridge_fails_nondestructively(
        tmp_path / "missing.xlsx", SYNC_EXIT_IO_ERROR, "io_error", check_only=True
    )

    bad_xlsx = tmp_path / "bad.xlsx"
    bad_xlsx.write_bytes(b"not a zip archive")
    _assert_bridge_fails_nondestructively(
        bad_xlsx, SYNC_EXIT_VALIDATION_ERROR, "invalid_template_xlsx"
    )

    oversized = tmp_path / "oversized.xlsx"
    with oversized.open("wb") as fh:
        fh.truncate(OVERSIZED_ARCHIVE_BYTES)
    _assert_bridge_fails_nondestructively(
        oversized, SYNC_EXIT_VALIDATION_ERROR, "invalid_template_xlsx", check_only=True
    )

    canonical_entries = _read_zip_entries(CANONICAL_TEMPLATE)
    _write_zip_entries(
        bad_xlsx, {**canonical_entries, "xl/media/bomb.bin": b"\x00" * ZIP_BOMB_PAYLOAD_BYTES}
    )
    _assert_bridge_fails_nondestructively(
        bad_xlsx, SYNC_EXIT_VALIDATION_ERROR, "invalid_template_xlsx"
    )

    core_xmls = sorted(
        name
        for name in canonical_entries
        if name.endswith(".xml")
        and (name == "docProps/core.xml" or (name.startswith("xl/") and name != "xl/calcChain.xml"))
    )
    for entry_name in core_xmls:
        for mutated in (
            {k: v for k, v in canonical_entries.items() if k != entry_name},
            {**canonical_entries, entry_name: b"<broken"},
        ):
            _write_zip_entries(bad_xlsx, mutated)
            _assert_bridge_fails_nondestructively(
                bad_xlsx, SYNC_EXIT_VALIDATION_ERROR, "invalid_template_xlsx"
            )


# ======================================================================
# 2. export_slides.py Pre-flight & Shared CLI Stream Invariants
# ======================================================================


def test_export_preflight_fail_fast_and_zero_side_effects(tmp_path: Path) -> None:
    """Verify invalid pptx paths and options fail fast without creating or mutating output directories."""
    valid_pptx = tmp_path / "valid.pptx"
    _write_zip_entries(valid_pptx, {"[Content_Types].xml": b"<Types/>"})
    wrong_ext = tmp_path / "deck.txt"
    wrong_ext.write_bytes(b"text")
    non_zip = tmp_path / "corrupt.pptx"
    non_zip.write_bytes(b"not a zip")

    uncreated_out = tmp_path / "new_out"
    existing_out = tmp_path / "existing_out"
    existing_out.mkdir()
    sentinel = existing_out / "slide_01.png"
    sentinel.write_bytes(b"EXISTING_PNG")

    bad_calls: tuple[tuple[Path | str, Any, Any], ...] = (
        (tmp_path / "missing.pptx", DEFAULT_WIDTH, DEFAULT_TIMEOUT),
        ("   ", DEFAULT_WIDTH, DEFAULT_TIMEOUT),
        (tmp_path, DEFAULT_WIDTH, DEFAULT_TIMEOUT),
        (wrong_ext, DEFAULT_WIDTH, DEFAULT_TIMEOUT),
        (non_zip, DEFAULT_WIDTH, DEFAULT_TIMEOUT),
        (valid_pptx, MIN_WIDTH - 1, DEFAULT_TIMEOUT),
        (valid_pptx, MAX_WIDTH + 1, DEFAULT_TIMEOUT),
        (valid_pptx, True, DEFAULT_TIMEOUT),
        (valid_pptx, "1600", DEFAULT_TIMEOUT),
        (valid_pptx, DEFAULT_WIDTH, 0),
        (valid_pptx, DEFAULT_WIDTH, -1),
        (valid_pptx, DEFAULT_WIDTH, True),
    )
    for target, width, timeout in bad_calls:
        for out_dir in (uncreated_out, existing_out):
            with pytest.raises(SlideExportError) as exc_info:
                export_slides_to_png(target, out_dir, width=width, timeout=timeout)
            assert exc_info.value.exit_code == EXIT_VALIDATION_ERROR
            assert exc_info.value.event == "validation_error"

    assert not uncreated_out.exists()
    assert sentinel.read_bytes() == b"EXISTING_PNG"


def test_layer3_cli_stream_purity_and_exit_equivalence(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Verify both Layer-3 CLIs emit pure single-line STDOUT JSON, empty STDERR, and Exit 0 <=> ok."""
    valid_pptx = tmp_path / "deck.pptx"
    _write_zip_entries(valid_pptx, {"[Content_Types].xml": b"<Types/>"})
    dirty_xlsx = tmp_path / "dirty.xlsx"
    _write_zip_entries(dirty_xlsx, _dirty_bridge_entries(_read_zip_entries(CANONICAL_TEMPLATE)))

    cases: tuple[tuple[Callable[[Sequence[str] | None], int], list[str], int], ...] = (
        (
            sync_main,
            ["--check", "--rules", str(CANONICAL_RULES), "--template", str(CANONICAL_TEMPLATE)],
            SYNC_EXIT_OK,
        ),
        (
            sync_main,
            ["--check", "--rules", str(CANONICAL_RULES), "--template", str(dirty_xlsx)],
            SYNC_EXIT_VALIDATION_ERROR,
        ),
        (sync_main, ["--unknown-flag"], SYNC_EXIT_VALIDATION_ERROR),
        (sync_main, ["--check", "--rules", str(tmp_path / "missing.json")], SYNC_EXIT_IO_ERROR),
        (export_main, ["--unknown-flag"], EXIT_VALIDATION_ERROR),
        (export_main, [str(valid_pptx), "--width", str(MIN_WIDTH - 1)], EXIT_VALIDATION_ERROR),
        (export_main, [str(tmp_path / "missing.pptx")], EXIT_VALIDATION_ERROR),
    )
    for runner, argv, expected_code in cases:
        code = runner(argv)
        assert code == expected_code
        captured = capsys.readouterr()
        assert captured.err == ""
        payload = _parse_single_json_line(captured.out)
        if code == EXIT_OK:
            assert payload["status"] == "ok"
        else:
            assert payload["status"] == "error"
            assert isinstance(payload.get("event"), str) and payload["event"]
            assert isinstance(payload.get("message"), str) and payload["message"]

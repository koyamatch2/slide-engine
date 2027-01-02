"""Essential black-box invariant test suite for Slide Engine (zero production imports)."""

from __future__ import annotations

import ast
import io
import json
import math
import os
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Mapping, Sequence
from itertools import combinations, pairwise
from pathlib import Path
from typing import Any, Final, NamedTuple, cast

import anyio
from mcp.client.session import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client
from pptx import Presentation
from pptx.enum.chart import XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE_TYPE

# Independent frozen specification literals (never imported from src/)
SPEC_SLIDE_WIDTH_EMU: Final[int] = 12_192_000
SPEC_SLIDE_HEIGHT_EMU: Final[int] = 6_858_000
SPEC_FONT_EA: Final[str] = "BIZ UDPGothic"
SPEC_FONT_LATIN: Final[str] = "Arial"
SPEC_ALLOWED_FONT_SZS: Final[frozenset[str]] = frozenset(
    {"1000", "1100", "1200", "1400", "1600", "2200", "2400", "2600", "3600"}
)
SPEC_MAX_TEXT_LEN: Final[int] = 1000


class _Box(NamedTuple):
    left: int
    top: int
    width: int
    height: int


type _FontToken = tuple[str | None, str | None, str | None, str | None]

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
SAMPLE_RAW: Final[dict[str, Any]] = json.loads(
    (REPO_ROOT / "examples" / "sample_deck.json").read_text(encoding="utf-8")
)
RULES_RAW: Final[dict[str, Any]] = json.loads(
    (REPO_ROOT / "artifacts" / "ai_slide_rules.json").read_text(encoding="utf-8")
)
TEXT_PATHS_BY_TID: Final[Mapping[str, frozenset[str]]] = {
    tid: frozenset(t["limits"]["single"]) for tid, t in RULES_RAW["templates"].items()
}
HEADER_TIDS: Final[frozenset[str]] = frozenset(
    c["template_id"] for c in RULES_RAW["catalog"] if c["renders_header"]
)
HEADER_SLIDE_RAW: Final[dict[str, Any]] = next(
    s for s in SAMPLE_RAW["slides"] if s["template_id"] in HEADER_TIDS
)
MINIMAL_DECK_RAW: Final[dict[str, Any]] = {"slides": [SAMPLE_RAW["slides"][0]]}
OVER_BUDGET_DECK_RAW: Final[dict[str, Any]] = {
    "slides": [{**HEADER_SLIDE_RAW, "title": "あ" * 200}]
}

EMU_TOL: Final[int] = 1
A_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/chart"
OOXML_NS: Final[dict[str, str]] = {"a": A_NS, "c": C_NS}

_FORBIDDEN_FS_MODULES: Final[frozenset[str]] = frozenset({"os", "shutil", "tempfile"})
_PATH_ALLOWED_MODULES: Final[frozenset[str]] = frozenset({"controller", "__main__", "mcp_server"})


# ======================================================================
# Shared Subprocess & Invariant Helpers
# ======================================================================


def _json_bytes(obj: Any) -> bytes:
    return json.dumps(obj, ensure_ascii=False).encode("utf-8")


def _parse_single_json_line(text: str) -> dict[str, Any]:
    lines = text.strip().splitlines()
    assert len(lines) == 1
    return cast(dict[str, Any], json.loads(lines[0]))


def _subprocess_env() -> dict[str, str]:
    src_path = str(REPO_ROOT / "src")
    prev = os.environ.get("PYTHONPATH")
    return {**os.environ, "PYTHONPATH": f"{src_path}{os.pathsep}{prev}" if prev else src_path}


def _run_module(
    module: str, args: Sequence[str], *, stdin_bytes: bytes | None = None
) -> subprocess.CompletedProcess[bytes]:
    return subprocess.run(
        [sys.executable, "-m", module, *args],
        input=stdin_bytes,
        capture_output=True,
        env=_subprocess_env(),
        check=False,
    )


def _map_text_fields(
    data: Any,
    paths: frozenset[str],
    fn: Callable[[str, str], str],
    path: str = "",
) -> Any:
    prefix = f"{path}." if path else ""
    match data:
        case str():
            return fn(path, data) if path in paths else data
        case Mapping():
            return {k: _map_text_fields(v, paths, fn, f"{prefix}{k}") for k, v in data.items()}
        case list():
            return [_map_text_fields(item, paths, fn, path) for item in data]
        case _:
            return data


def _contains(outer: Any, inner: Any) -> bool:
    return bool(
        inner.left >= outer.left - EMU_TOL
        and inner.top >= outer.top - EMU_TOL
        and inner.left + inner.width <= outer.left + outer.width + EMU_TOL
        and inner.top + inner.height <= outer.top + outer.height + EMU_TOL
    )


def _overlaps(a: Any, b: Any) -> bool:
    sep_h = (a.left + a.width <= b.left + EMU_TOL) or (b.left + b.width <= a.left + EMU_TOL)
    sep_v = (a.top + a.height <= b.top + EMU_TOL) or (b.top + b.height <= a.top + EMU_TOL)
    return not (sep_h or sep_v)


def _table_geometry_signature(table: Any) -> tuple[Any, ...]:
    return (
        tuple(int(col.width) for col in table.columns),
        tuple(int(row.height) for row in table.rows),
        tuple(
            (
                int(cell.margin_left),
                int(cell.margin_right),
                int(cell.margin_top),
                int(cell.margin_bottom),
                cell.vertical_anchor,
                cell.span_height,
                cell.span_width,
                cell.is_spanned,
            )
            for row in table.rows
            for cell in row.cells
        ),
    )


def _shape_geometry_signature(shapes: Sequence[Any]) -> list[tuple[Any, ...]]:
    sigs: list[tuple[Any, ...]] = []
    for s in shapes:
        adj = tuple(s.adjustments) if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE else ()
        tf_sig = (
            (
                s.text_frame.auto_size,
                s.text_frame.word_wrap,
                s.text_frame.vertical_anchor,
                int(s.text_frame.margin_left),
                int(s.text_frame.margin_right),
                int(s.text_frame.margin_top),
                int(s.text_frame.margin_bottom),
            )
            if s.has_text_frame
            else ()
        )
        tbl_sig = _table_geometry_signature(s.table) if s.has_table else ()
        sigs.append(
            (
                s.shape_type,
                int(s.left),
                int(s.top),
                int(s.width),
                int(s.height),
                adj,
                tf_sig,
                tbl_sig,
            )
        )
    return sigs


def _assert_geometry(shapes: Sequence[Any], container: _Box, tid: str, ctx: str) -> None:
    for s in shapes:
        assert s.width > 0 and s.height > 0, f"Degenerate shape in {tid} ({ctx})"
        assert s.shape_type != MSO_SHAPE_TYPE.GROUP, f"Group shape unsupported in {tid} ({ctx})"
        assert getattr(s, "rotation", 0.0) == 0.0, f"Rotated shape unsupported in {tid} ({ctx})"
    overhangs = [idx for idx, s in enumerate(shapes) if not _contains(container, s)]
    assert not overhangs, f"Overhang in {tid} ({ctx}):{overhangs[0]}"
    text_shapes = [
        (i, s) for i, s in enumerate(shapes) if s.has_text_frame and s.text_frame.text.strip()
    ]
    data_shapes = [(i, s) for i, s in enumerate(shapes) if s.has_chart or s.has_table]
    non_bg = {i for i, _ in text_shapes} | {i for i, _ in data_shapes}
    bg_shapes = [(i, s) for i, s in enumerate(shapes) if i not in non_bg]

    for group, label in ((text_shapes, "Textboxes"), (bg_shapes, "Background shapes")):
        overlaps = [(i1, i2) for (i1, s1), (i2, s2) in combinations(group, 2) if _overlaps(s1, s2)]
        assert not overlaps, f"{label} overlap in {tid} ({ctx}): {overlaps}"
    data_overlaps = [
        (di, oi)
        for di, d in data_shapes
        for oi, other in enumerate(shapes)
        if oi != di and _overlaps(d, other)
    ]
    assert not data_overlaps, f"Data overlap in {tid} ({ctx}): {data_overlaps}"
    card_collisions = [
        (ti, bi)
        for ti, t in text_shapes
        for bi, bg in bg_shapes
        if _overlaps(t, bg) and not _contains(bg, t)
    ]
    assert not card_collisions, (
        f"Textbox collides with card border in {tid} ({ctx}): {card_collisions}"
    )


def _check_rpr_font(rpr: ET.Element | None, ctx: str) -> _FontToken:
    assert rpr is not None, ctx
    sz = rpr.attrib.get("sz")
    assert sz in SPEC_ALLOWED_FONT_SZS, ctx
    latin = rpr.find("a:latin", OOXML_NS)
    ea = rpr.find("a:ea", OOXML_NS)
    latin_face = latin.attrib.get("typeface") if latin is not None else None
    ea_face = ea.attrib.get("typeface") if ea is not None else None
    assert latin_face == SPEC_FONT_LATIN, ctx
    assert ea_face == SPEC_FONT_EA, ctx
    return (sz, rpr.attrib.get("b"), latin_face, ea_face)


def _assert_slide_xml_invariants(root: ET.Element, ctx: str) -> list[_FontToken]:
    assert not root.findall(".//a:spAutoFit", OOXML_NS), ctx
    assert not root.findall(".//a:normAutofit", OOXML_NS), ctx
    tokens: list[_FontToken] = []
    for p in root.findall(".//a:p", OOXML_NS):
        if not "".join(t.text or "" for t in p.findall(".//a:t", OOXML_NS)).strip():
            continue
        p_pr = p.find("a:pPr", OOXML_NS)
        tokens.append(
            _check_rpr_font(p_pr.find("a:defRPr", OOXML_NS) if p_pr is not None else None, ctx)
        )
        for el in (*p.findall("a:r", OOXML_NS), *p.findall("a:fld", OOXML_NS)):
            if "".join(t.text or "" for t in el.findall("a:t", OOXML_NS)).strip():
                tokens.append(_check_rpr_font(el.find("a:rPr", OOXML_NS), ctx))
    for tbl in root.findall(".//a:tbl", OOXML_NS):
        tbl_pr = tbl.find("a:tblPr", OOXML_NS)
        assert tbl_pr is not None and tbl_pr.find("a:tableStyleId", OOXML_NS) is None
        for tc_pr in tbl.findall(".//a:tc/a:tcPr", OOXML_NS):
            tags = [el.tag.removeprefix(f"{{{A_NS}}}") for el in tc_pr]
            assert tags[:4] == ["lnL", "lnR", "lnT", "lnB"] and len(tags) == 5
            assert tags[4] in {"noFill", "solidFill"}
    return tokens


def _assert_chart_xml_invariants(chart_root: ET.Element, ctx: str, name: str) -> list[_FontToken]:
    tokens = [_check_rpr_font(rpr, ctx) for rpr in chart_root.findall(".//a:defRPr", OOXML_NS)]
    codes = [
        *(
            el.attrib.get("formatCode", "")
            for el in chart_root.findall(".//c:valAx/c:numFmt", OOXML_NS)
        ),
        *(el.text or "" for el in chart_root.findall(".//c:numCache/c:formatCode", OOXML_NS)),
    ]
    assert codes and all(c.strip() and "[" not in c and '""' not in c for c in codes), (
        ctx,
        name,
        codes,
    )
    for val_ax in chart_root.findall(".//c:valAx", OOXML_NS):
        if (mu_el := val_ax.find("c:majorUnit", OOXML_NS)) is not None:
            mu = float(mu_el.attrib["val"])
            assert math.isfinite(mu) and mu > 0.0, (ctx, name, mu)
        min_el = val_ax.find("c:scaling/c:min", OOXML_NS)
        max_el = val_ax.find("c:scaling/c:max", OOXML_NS)
        if min_el is not None and max_el is not None:
            lo, hi = float(min_el.attrib["val"]), float(max_el.attrib["val"])
            assert math.isfinite(lo) and math.isfinite(hi) and lo < hi, (ctx, name, lo, hi)
    return tokens


def _assert_pptx_ooxml_invariants(pptx_bytes: bytes, ctx: str) -> dict[str, set[_FontToken]]:
    """Verify OOXML autofit omission, table schema, chart axes, and return per-part font token sets."""
    tokens_by_part: dict[str, set[_FontToken]] = {}
    with zipfile.ZipFile(io.BytesIO(pptx_bytes)) as zf:
        for name in sorted(zf.namelist()):
            if name.startswith(
                ("ppt/slides/slide", "ppt/notesSlides/notesSlide")
            ) and name.endswith(".xml"):
                tokens_by_part[name] = set(
                    _assert_slide_xml_invariants(ET.fromstring(zf.read(name)), ctx)
                )
            elif name.startswith("ppt/charts/chart") and name.endswith(".xml"):
                tokens_by_part[name] = set(
                    _assert_chart_xml_invariants(ET.fromstring(zf.read(name)), ctx, name)
                )
    return tokens_by_part


# ======================================================================
# 1. Architecture DAG, Runtime FS Purity & Layer-3 Isolation
# ======================================================================


def _static_exports(tree: ast.Module, filename: str) -> set[str]:
    assigns = [
        stmt.value
        for stmt in tree.body
        if isinstance(stmt, ast.Assign)
        and any(isinstance(t, ast.Name) and t.id == "__all__" for t in stmt.targets)
    ]
    assert len(assigns) == 1 and isinstance(assigns[0], (ast.List, ast.Tuple)), filename
    elts = assigns[0].elts
    names = [e.value for e in elts if isinstance(e, ast.Constant) and isinstance(e.value, str)]
    assert len(names) == len(elts) and not any(n.startswith("_") for n in names), filename
    return set(names)


def _record_import_from(
    node: ast.ImportFrom,
    pkg_stems: set[str],
    ext_roots: set[str],
    internal_mods: set[str],
    from_symbols: list[tuple[str, str]],
) -> None:
    if node.level > 0:
        ext_roots.add("__relative__")
        return
    mod = node.module or ""
    parts = mod.split(".") if mod else []
    if not parts:
        return
    ext_roots.add(parts[0])
    if parts[0] == "importlib":
        has_res = mod == "importlib.resources" or any(a.name == "resources" for a in node.names)
        internal_mods.add("importlib.resources" if has_res else "importlib")
        return
    if parts[0] != "slide_engine":
        return
    if len(parts) > 1:
        internal_mods.add(parts[1])
        if len(parts) > 2:
            from_symbols.append((parts[1], "__subpath__"))
        from_symbols.extend((parts[1], a.name) for a in node.names)
        return
    for alias in node.names:
        if alias.name in pkg_stems:
            internal_mods.add(alias.name)
        else:
            internal_mods.add("__init__")
            from_symbols.append(("__init__", alias.name))


def _imported_modules(
    tree: ast.Module, pkg_stems: set[str]
) -> tuple[set[str], set[str], list[tuple[str, str]]]:
    ext_roots: set[str] = set()
    internal_mods: set[str] = set()
    from_symbols: list[tuple[str, str]] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                parts = alias.name.split(".")
                ext_roots.add(parts[0])
                if parts[0] == "slide_engine":
                    internal_mods.add(parts[1] if len(parts) > 1 else "__init__")
                elif parts[0] == "importlib":
                    internal_mods.add(
                        "importlib.resources"
                        if alias.name == "importlib.resources"
                        else "importlib"
                    )
        elif isinstance(node, ast.ImportFrom):
            _record_import_from(node, pkg_stems, ext_roots, internal_mods, from_symbols)
    return ext_roots, internal_mods, from_symbols


def _assert_pkg_file(
    py_file: Path,
    tree: ast.Module,
    allowed: frozenset[str],
    exports: Mapping[str, set[str]],
    ctx: tuple[set[str], set[str]],
) -> None:
    pkg_stems, agent_stems = ctx
    ext_roots, internal_mods, from_symbols = _imported_modules(tree, pkg_stems)
    assert not (internal_mods - allowed), f"DAG violation in {py_file.name}: {internal_mods}"
    assert "__relative__" not in ext_roots, f"Relative import in {py_file.name}"
    assert not (ext_roots & ({"tests", "runpy"} | agent_stems)), f"Cross-layer: {py_file.name}"
    bad_exports = [(m, s) for m, s in from_symbols if m not in exports or s not in exports[m]]
    assert not bad_exports, f"Non-exported symbol import in {py_file.name}: {bad_exports}"
    if py_file.stem != "devtools":
        assert not (ext_roots & _FORBIDDEN_FS_MODULES), f"FS import in {py_file.name}"
        assert not ("pathlib" in ext_roots and py_file.stem not in _PATH_ALLOWED_MODULES), (
            f"pathlib import in {py_file.name}"
        )


def test_architecture_dag_and_layer_isolation() -> None:
    """Verify 4-layer unidirectional DAG, __all__ encapsulation, runtime FS purity, and Layer-3 isolation."""
    allowed_dag = {
        "_ooxml": frozenset(),
        "models": frozenset(),
        "core_base": frozenset({"_ooxml", "models"}),
        "core_charts": frozenset({"_ooxml", "core_base", "models"}),
        "controller": frozenset({"core_base", "models", "importlib"}),
        "cli": frozenset({"controller"}),
        "audit": frozenset({"core_base", "models", "controller"}),
        "devtools": frozenset({"core_base", "core_charts", "models", "controller", "audit", "cli"}),
        "mcp_server": frozenset({"controller", "audit", "cli", "importlib.resources"}),
        "__main__": frozenset({"controller", "cli"}),
        "__init__": frozenset({"controller", "audit"}),
    }
    pkg_files = sorted(PKG_DIR.rglob("*.py"))
    agent_files = sorted((REPO_ROOT / ".agents").rglob("*.py"))
    assert pkg_files and agent_files
    pkg_stems = {p.stem for p in pkg_files}
    pkg_non_dunder = {s for s in pkg_stems if not (s.startswith("__") and s.endswith("__"))}
    agent_stems = {p.stem for p in agent_files}
    trees = {p: ast.parse(p.read_text(encoding="utf-8"), filename=str(p)) for p in pkg_files}
    exports: dict[str, set[str]] = {}
    for py_file in pkg_files:
        if py_file.stem.startswith("render_core_"):
            continue
        assert py_file.stem in allowed_dag, f"Unregistered module: {py_file.name}"
        exports[py_file.stem] = _static_exports(trees[py_file], py_file.name)

    ctx = (pkg_stems, agent_stems)
    for py_file in pkg_files:
        allowed = (
            frozenset({"core_base", "core_charts", "models"})
            if py_file.stem.startswith("render_core_")
            else allowed_dag[py_file.stem]
        )
        _assert_pkg_file(py_file, trees[py_file], allowed, exports, ctx)

    forbidden_agent_roots = {"slide_engine", "tests", "__relative__"} | pkg_non_dunder
    for py_file in agent_files:
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
        ext_roots, internal_mods, _ = _imported_modules(tree, pkg_stems)
        assert not (ext_roots & forbidden_agent_roots), f"Layer-3 violation in {py_file.name}"
        assert not internal_mods, f"Layer-3 internal import in {py_file.name}"


# ======================================================================
# 2. XML 1.0 Safety Boundary (Black-Box CLI)
# ======================================================================


def test_xml_safety_boundary() -> None:
    """Verify valid XML 1.0 boundary characters render cleanly and forbidden ones fail closed."""
    valid_chars = ("\t", "\n", "\r", " ", "\ud7ff", "\ue000", "\ufffd")
    batch_deck = {
        "slides": [
            {**HEADER_SLIDE_RAW, "title": f"A{ch}B", "notes": f"N{ch}M"} for ch in valid_chars
        ]
    }
    ok_proc = _run_module("slide_engine", [], stdin_bytes=_json_bytes(batch_deck))
    assert ok_proc.returncode == 0
    with zipfile.ZipFile(io.BytesIO(ok_proc.stdout)) as zf:
        for name in zf.namelist():
            if name.endswith(".xml"):
                ET.fromstring(zf.read(name))
    slides = Presentation(io.BytesIO(ok_proc.stdout)).slides
    assert len(slides) == len(valid_chars)
    for ch, slide in zip(valid_chars, slides, strict=True):
        title_paras = [
            p.text
            for s in slide.shapes
            if s.has_text_frame
            for p in s.text_frame.paragraphs
            if p.text.startswith("A") and p.text.endswith("B")
        ]
        assert title_paras and all(
            "\r" not in t and "\n" not in t and "\t" not in t for t in title_paras
        ), repr(ch)

    bad_payloads = [
        _json_bytes({"slides": [{**HEADER_SLIDE_RAW, "title": f"A{ch}B"}]})
        for ch in (
            "\x00",
            "\x08",
            "\x0b",
            "\x0c",
            "\x1f",
            "\x7f",
            "\x80",
            "\x9f",
            "\u202e",
            "\ufffe",
            "\uffff",
        )
    ]
    bad_payloads.append(
        _json_bytes({"slides": [{**HEADER_SLIDE_RAW, "title": "SURROGATE_MARKER"}]}).replace(
            b"SURROGATE_MARKER", b"A\\ud800B"
        )
    )
    for raw in bad_payloads:
        proc = _run_module("slide_engine", [], stdin_bytes=raw)
        assert proc.returncode == 1 and proc.stdout == b""
        assert _parse_single_json_line(proc.stderr.decode("utf-8"))["event"] == "validation_error"


# ======================================================================
# 3. Physical Geometry, OOXML & Typography Invariants
# ======================================================================


def _repeat_to_long_text(_path: str, tok: str) -> str:
    return (tok * ((SPEC_MAX_TEXT_LEN // len(tok)) + 1))[:SPEC_MAX_TEXT_LEN]


def _long_text_deck_raw(deck_raw: dict[str, Any]) -> dict[str, Any]:
    raw = json.loads(json.dumps(deck_raw, ensure_ascii=False))
    for s in raw["slides"]:
        for key in ("title", "lead", "footnote", "takeaway", "notes"):
            if key in s:
                s[key] = _repeat_to_long_text("", s[key])
        s["payload"] = _map_text_fields(
            s["payload"], TEXT_PATHS_BY_TID[s["template_id"]], _repeat_to_long_text
        )
        if "right_payload" in s:
            s["right_payload"] = _map_text_fields(
                s["right_payload"], TEXT_PATHS_BY_TID[s["right_template_id"]], _repeat_to_long_text
            )
    return cast(dict[str, Any], raw)


def test_unified_examples_deck_geometry_and_ooxml() -> None:
    """Verify full sample_deck.json geometry, typography, notes, OOXML, and length-invariant layout via CLI."""
    ok_proc = _run_module("slide_engine", [], stdin_bytes=_json_bytes(SAMPLE_RAW))
    assert ok_proc.returncode == 0
    telemetry = _parse_single_json_line(ok_proc.stderr.decode("utf-8"))
    assert telemetry["event"] == "deck_generation_summary"
    assert telemetry["total_slides"] == len(SAMPLE_RAW["slides"])

    long_raw = _long_text_deck_raw(SAMPLE_RAW)
    assert long_raw != SAMPLE_RAW
    long_proc = _run_module("slide_engine", [], stdin_bytes=_json_bytes(long_raw))
    assert long_proc.returncode == 0

    prs = Presentation(io.BytesIO(ok_proc.stdout))
    prs_long = Presentation(io.BytesIO(long_proc.stdout))
    assert prs.slide_width is not None and prs.slide_height is not None
    assert (int(prs.slide_width), int(prs.slide_height)) == (
        SPEC_SLIDE_WIDTH_EMU,
        SPEC_SLIDE_HEIGHT_EMU,
    )

    canvas = _Box(0, 0, SPEC_SLIDE_WIDTH_EMU, SPEC_SLIDE_HEIGHT_EMU)
    for idx, (sdef, slide, long_slide) in enumerate(
        zip(SAMPLE_RAW["slides"], prs.slides, prs_long.slides, strict=True), start=1
    ):
        slide_shapes = list(slide.shapes)
        long_shapes = list(long_slide.shapes)
        _assert_geometry(slide_shapes, canvas, sdef["template_id"], f"sample_deck.json#{idx}")
        expected_notes = sdef.get("notes")
        assert slide.has_notes_slide is (expected_notes is not None)
        if expected_notes is not None:
            tf = slide.notes_slide.notes_text_frame
            assert tf is not None and tf.text == expected_notes
        assert _shape_geometry_signature(slide_shapes) == _shape_geometry_signature(long_shapes)
        for ch in (s.chart for s in slide_shapes if s.has_chart):
            if not ch.value_axis.visible:
                assert all(ser.data_labels.show_value is True for ser in ch.series)
            vals = [v for ser in ch.series for v in ser.values]
            if vals and min(vals) < 0.0:
                assert ch.category_axis.tick_label_position != XL_TICK_LABEL_POSITION.NEXT_TO_AXIS

    xml_fonts = _assert_pptx_ooxml_invariants(ok_proc.stdout, "sample_deck.json")
    xml_fonts_long = _assert_pptx_ooxml_invariants(long_proc.stdout, "sample_deck.json(long)")
    assert xml_fonts == xml_fonts_long


# ======================================================================
# 4. Reverse Calculation Monotonicity
# ======================================================================


def test_reverse_calculation_monotonicity() -> None:
    """Verify reverse-calculated character limits are monotonic across narrower split widths."""
    for entry in RULES_RAW["catalog"]:
        tid = entry["template_id"]
        limits = RULES_RAW["templates"][tid]["limits"]
        for wider, narrower in pairwise(entry["layout_modes"]):
            for fp in TEXT_PATHS_BY_TID[tid]:
                assert limits[narrower][fp]["rec_chars"] <= limits[wider][fp]["rec_chars"], (
                    tid,
                    wider,
                    narrower,
                    fp,
                )


# ======================================================================
# 5. CLI & Official MCP Server Stream / Exit-Code Contracts
# ======================================================================


def test_cli_subprocess_stream_and_exit_contracts(tmp_path: Path) -> None:
    """Verify CLI fail-closed exit codes 1/3, empty STDOUT, single-line JSON STDERR, and non-clobbering."""
    min_bytes = _json_bytes(MINIMAL_DECK_RAW)
    out_file, sentinel = tmp_path / "out.pptx", b"EXISTING_PPTX_SENTINEL"
    out_file.write_bytes(sentinel)
    for argv, stdin_data, expected_code, expected_event in (
        (["-o", str(out_file)], b"{ invalid json }", 1, "validation_error"),
        (["-o", str(out_file)], b"\xff\xfe\x00", 1, "validation_error"),
        (["--unknown-flag"], None, 1, "cli_usage_error"),
        (["-i", str(tmp_path / "missing.json"), "-o", str(out_file)], None, 3, "io_error"),
        (["-o", str(tmp_path / "no_dir" / "out.pptx")], min_bytes, 3, "io_error"),
    ):
        proc = _run_module("slide_engine", argv, stdin_bytes=stdin_data)
        assert proc.returncode == expected_code and proc.stdout == b""
        assert _parse_single_json_line(proc.stderr.decode("utf-8"))["event"] == expected_event
        assert out_file.read_bytes() == sentinel


def test_mcp_server_session_roundtrip_and_cli_errors(tmp_path: Path) -> None:
    """Verify FastMCP 3-tool JSON-RPC roundtrip over real stdio subprocess, schema titles, and CLI exit codes."""
    first_tid = MINIMAL_DECK_RAW["slides"][0]["template_id"]
    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "slide_engine.mcp_server", "--output-dir", str(tmp_path)],
        env=_subprocess_env(),
    )

    async def _roundtrip() -> None:
        async with (
            stdio_client(params) as (read_stream, write_stream),
            ClientSession(read_stream, write_stream) as session,
        ):
            await session.initialize()
            listed = await session.list_tools()
            tools_by_name = {t.name: t for t in listed.tools}
            assert set(tools_by_name) == {
                "get_slide_catalog",
                "get_template_contracts",
                "audit_and_render",
            }
            render_ann = tools_by_name["audit_and_render"].annotations
            assert render_ann is not None and render_ann.destructiveHint is True
            assert all(
                not str(t.inputSchema.get("title", "")).startswith("_") for t in listed.tools
            )
            for name, args, key, expected_val in (
                ("get_slide_catalog", {}, "status", "ok"),
                ("get_template_contracts", {"template_ids": [first_tid]}, "status", "ok"),
                (
                    "audit_and_render",
                    {"deck": MINIMAL_DECK_RAW, "output_path": "../escape.pptx"},
                    "event",
                    "output_path_error",
                ),
                (
                    "audit_and_render",
                    {"deck": OVER_BUDGET_DECK_RAW, "output_path": "gated.pptx"},
                    "rendered",
                    False,
                ),
                (
                    "audit_and_render",
                    {
                        "deck": OVER_BUDGET_DECK_RAW,
                        "output_path": "ungated.pptx",
                        "allow_tier2_warnings": True,
                    },
                    "rendered",
                    True,
                ),
                (
                    "audit_and_render",
                    {"deck": MINIMAL_DECK_RAW, "output_path": "via_mcp.pptx"},
                    "rendered",
                    True,
                ),
            ):
                res = await session.call_tool(name, args)
                assert not res.isError and res.structuredContent is not None
                assert res.structuredContent[key] == expected_val

    anyio.run(_roundtrip)
    assert not (tmp_path / "gated.pptx").exists()
    assert (tmp_path / "ungated.pptx").is_file()
    out_pptx = tmp_path / "via_mcp.pptx"
    assert out_pptx.is_file() and len(Presentation(str(out_pptx)).slides) == 1

    for argv, expected_code, expected_event in (
        (["--unknown-flag"], 1, "cli_usage_error"),
        (["--output-dir", str(tmp_path / "no_such_dir")], 3, "io_error"),
    ):
        proc = _run_module("slide_engine.mcp_server", argv)
        assert proc.returncode == expected_code and proc.stdout == b""
        assert _parse_single_json_line(proc.stderr.decode("utf-8"))["event"] == expected_event

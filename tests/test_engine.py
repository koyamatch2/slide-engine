"""Essential invariant test suite for Slide Engine."""

from __future__ import annotations

import ast
import io
import json
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Iterator, Mapping, Sequence
from itertools import combinations, count, pairwise, product
from pathlib import Path
from typing import Any, Final, cast

import pytest
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Length
from pydantic import BaseModel, TypeAdapter, ValidationError

import slide_engine
from slide_engine import controller, devtools
from slide_engine.__main__ import main
from slide_engine.controller import (
    PresentationDeck,
    SlideDefinition,
    SplitRatio,
    get_template_registry,
    render_standard_frame,
)
from slide_engine.core_base import (
    BoundingBox,
    ShapeBuilder,
    SlideMaster,
    add_clean_slide,
    create_presentation,
)
from slide_engine.core_charts import (
    ChartStyle,
    add_chart,
    validate_chart_inputs,
)
from slide_engine.models import (
    MAX_NOTES_LEN,
    MAX_TEXT_LEN,
    BasePayload,
    FiniteFloat,
    NotesText,
    SafeText,
    SlideLayoutType,
    TemplateSpec,
    natural_sort_key,
)

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()
TEMPLATE_SAMPLES: Final[Mapping[str, devtools.TemplateSamples]] = devtools.load_template_samples()

EMU_TOL: Final[int] = 1
METAMORPHIC_LONG_TEXT_LEN: Final[int] = 300
A_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/main"
OOXML_NS: Final[dict[str, str]] = {"a": A_NS}
VARIANT_CASES: Final[tuple[tuple[str, int], ...]] = tuple(
    (tid, v_idx)
    for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key)
    for v_idx in range(len(TEMPLATE_SAMPLES[tid].variants))
)


# ======================================================================
# Shared Invariant Helpers
# ======================================================================


def _extract_internal_imports(tree: ast.AST) -> list[str]:
    raw_names: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            raw_names.extend(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom):
            mod = node.module or ""
            if node.level > 0:
                raw_names.extend(
                    [f"slide_engine.{mod}"]
                    if mod
                    else [f"slide_engine.{a.name}" for a in node.names]
                )
            elif mod == "slide_engine":
                raw_names.extend(f"slide_engine.{a.name}" for a in node.names)
            else:
                raw_names.append(mod)
    imports = [
        name.removeprefix("slide_engine.")
        if (name == "slide_engine" or name.startswith("slide_engine."))
        else "importlib"
        for name in raw_names
        if name == "slide_engine" or name.startswith(("slide_engine.", "importlib"))
    ]
    if any(
        isinstance(n, ast.Call) and isinstance(n.func, ast.Name) and n.func.id == "__import__"
        for n in ast.walk(tree)
    ):
        imports.append("__import__")
    return imports


def _forbidden_tids(tree: ast.AST, own_tid: str | None) -> list[str]:
    pattern = re.compile(r"CORE-[A-Z0-9]+" if own_tid else r"^CORE-[A-Z0-9]+$")
    allowed = {"CORE-COMMON"} | ({own_tid} if own_tid else set())
    return [
        tid
        for n in ast.walk(tree)
        if isinstance(n, ast.Constant) and isinstance(n.value, str)
        for tid in pattern.findall(n.value)
        if tid not in allowed
    ]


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
        case list() | tuple():
            items = (_map_text_fields(item, paths, fn, path) for item in data)
            return tuple(items) if isinstance(data, tuple) else list(items)
        case _:
            return data


def _unique_token_mapper(recorded: list[str]) -> Callable[[str, str], str]:
    seq = count()

    def _next(_p: str, _v: str) -> str:
        tok = f"TK{next(seq):03d}"
        recorded.append(tok)
        return tok

    return _next


def _extract_rendered_texts(shapes: Sequence[Any]) -> str:
    parts: list[str] = []
    for s in shapes:
        if s.has_text_frame:
            parts.append(s.text_frame.text)
        if s.has_table:
            parts.extend(cell.text_frame.text for row in s.table.rows for cell in row.cells)
        elif s.has_chart:
            parts.extend(str(c) for plot in s.chart.plots for c in plot.categories)
            parts.extend(ser.name for ser in s.chart.series)
    return "\n".join(parts)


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


def _chart_fonts(chart: Any) -> list[Any]:
    fonts = [chart.font, chart.category_axis.tick_labels.font]
    if chart.value_axis.visible:
        fonts.append(chart.value_axis.tick_labels.font)
    if chart.has_legend:
        fonts.append(chart.legend.font)
    return fonts


def _text_frame_fonts(tf: Any) -> list[Any]:
    fonts: list[Any] = []
    for p in tf.paragraphs:
        if not p.text.strip():
            continue
        fonts.append(p.font)
        for run in p.runs:
            if run.text.strip():
                fonts.append(run.font)
    return fonts


def _observe_fonts(shapes: Sequence[Any]) -> list[Any]:
    fonts: list[Any] = []
    for s in shapes:
        if s.has_text_frame:
            fonts.extend(_text_frame_fonts(s.text_frame))
        if s.has_table:
            for row in s.table.rows:
                for cell in row.cells:
                    fonts.extend(_text_frame_fonts(cell.text_frame))
        elif s.has_chart:
            fonts.extend(_chart_fonts(s.chart))
    return fonts


def _is_valid_font_token(font: Any) -> bool:
    size = font.size
    return (
        isinstance(size, Length)
        and int(size) % 127 == 0
        and (size.centipoints / 100) in SlideMaster.ALLOWED_FONT_PTS
        and bool(font.name == SlideMaster.FONT_FAMILY_SECONDARY)
    )


def _assert_typography(shapes: Sequence[Any], tid: str) -> None:
    fonts = _observe_fonts(shapes)
    assert fonts, f"No typography observed in {tid}"
    bad = [(f.name, f.size) for f in fonts if not _is_valid_font_token(f)]
    assert not bad, f"Invalid font token in {tid}: {bad}"


def _assert_geometry(
    shapes: Sequence[Any],
    container: BoundingBox,
    tid: str,
    ctx: str,
) -> None:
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


def _split_eligible(spec: TemplateSpec, raw: BasePayload | Mapping[str, Any]) -> bool:
    try:
        obj = raw if isinstance(raw, BasePayload) else spec.payload_type.model_validate(raw)
        obj.validate_split_payload()
    except ValueError:
        return False
    return True


def _render_shapes(
    prs: Any,
    spec: TemplateSpec,
    render_fn: Callable[..., None],
    raw: BasePayload | Mapping[str, Any],
    box: BoundingBox,
) -> list[Any]:
    slide = add_clean_slide(prs)
    obj = raw if isinstance(raw, BasePayload) else spec.payload_type.model_validate(raw)
    render_fn(slide, obj, box)
    return list(slide.shapes)


def _assert_pane_render(
    prs: Any,
    tid: str,
    spec: TemplateSpec,
    raw: BasePayload | Mapping[str, Any],
    mode: devtools.LayoutMode,
    ctx: str,
) -> BoundingBox:
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    box = devtools.pane_box(spec, mode)
    shapes = _render_shapes(prs, spec, render_fn, raw, box)
    _assert_geometry(shapes, box, tid, ctx)
    _assert_typography(shapes, tid)
    if spec.supports_takeaway:
        tk_box = devtools.pane_box(spec, mode, with_takeaway=True)
        tk_shapes = _render_shapes(prs, spec, render_fn, raw, tk_box)
        _assert_geometry(tk_shapes, tk_box, tid, f"{ctx}:takeaway")
        _assert_typography(tk_shapes, tid)
    return box


def _assert_rpr_font_tokens(rpr: ET.Element | None, allowed_szs: set[str], ctx: str) -> None:
    assert rpr is not None, ctx
    assert rpr.attrib.get("sz") in allowed_szs, ctx
    latin = rpr.find("a:latin", OOXML_NS)
    ea = rpr.find("a:ea", OOXML_NS)
    assert (
        latin is not None and latin.attrib.get("typeface") == SlideMaster.FONT_FAMILY_SECONDARY
    ), ctx
    assert ea is not None and ea.attrib.get("typeface") == SlideMaster.FONT_FAMILY_PRIMARY, ctx


def _assert_slide_xml_fonts(root: ET.Element, allowed_szs: set[str], ctx: str) -> None:
    for p in root.findall(".//a:p", OOXML_NS):
        if not "".join(t.text or "" for t in p.findall(".//a:t", OOXML_NS)).strip():
            continue
        p_pr = p.find("a:pPr", OOXML_NS)
        _assert_rpr_font_tokens(
            p_pr.find("a:defRPr", OOXML_NS) if p_pr is not None else None, allowed_szs, ctx
        )
        for el in (*p.findall("a:r", OOXML_NS), *p.findall("a:fld", OOXML_NS)):
            if "".join(t.text or "" for t in el.findall("a:t", OOXML_NS)).strip():
                _assert_rpr_font_tokens(el.find("a:rPr", OOXML_NS), allowed_szs, ctx)


def _assert_slide_xml_invariants(root: ET.Element, allowed_szs: set[str], ctx: str) -> None:
    assert not root.findall(".//a:spAutoFit", OOXML_NS), ctx
    assert not root.findall(".//a:normAutofit", OOXML_NS), ctx
    _assert_slide_xml_fonts(root, allowed_szs, ctx)
    for tbl in root.findall(".//a:tbl", OOXML_NS):
        tbl_pr = tbl.find("a:tblPr", OOXML_NS)
        assert tbl_pr is not None and tbl_pr.find("a:tableStyleId", OOXML_NS) is None
        for tc_pr in tbl.findall(".//a:tc/a:tcPr", OOXML_NS):
            tags = [el.tag.removeprefix(f"{{{A_NS}}}") for el in tc_pr]
            assert tags[:4] == ["lnL", "lnR", "lnT", "lnB"] and len(tags) == 5
            assert tags[4] in {"noFill", "solidFill"}


def _assert_pptx_ooxml_invariants(prs: Any, ctx: str) -> None:
    """Verify fixed-box autofit omission, table tcPr/tblPr schema, and slide/notes/chart font tokens."""
    pptx_buf = io.BytesIO()
    prs.save(pptx_buf)
    allowed_szs = {str(round(pt * 100)) for pt in SlideMaster.ALLOWED_FONT_PTS}
    with zipfile.ZipFile(pptx_buf) as zf:
        for name in sorted(zf.namelist()):
            if name.startswith(
                ("ppt/slides/slide", "ppt/notesSlides/notesSlide")
            ) and name.endswith(".xml"):
                _assert_slide_xml_invariants(ET.fromstring(zf.read(name)), allowed_szs, ctx)
            elif name.startswith("ppt/charts/chart") and name.endswith(".xml"):
                for rpr in ET.fromstring(zf.read(name)).findall(".//a:defRPr", OOXML_NS):
                    _assert_rpr_font_tokens(rpr, allowed_szs, ctx)


def _minimal_deck_json() -> bytes:
    first_slide = next(iter(TEMPLATE_SAMPLES.values())).primary_slide
    return (
        PresentationDeck(slides=(first_slide,)).model_dump_json(exclude_none=True).encode("utf-8")
    )


# ======================================================================
# 1. Architecture, DAG & Registry Bijection
# ======================================================================


_FORBIDDEN_FS_MODULES: Final[frozenset[str]] = frozenset({"os", "shutil", "tempfile"})
_PATH_ALLOWED_MODULES: Final[frozenset[str]] = frozenset({"models", "controller", "__main__"})
_FORBIDDEN_WRITE_ATTRS: Final[frozenset[str]] = frozenset(
    {
        "write_text",
        "write_bytes",
        "mkdir",
        "unlink",
        "rmdir",
        "rename",
        "replace",
        "touch",
        "chmod",
    }
)
_FORBIDDEN_REPO_FILES: Final[frozenset[str]] = frozenset(
    {
        "pyproject.toml",
        "README.md",
        "AGENTS.md",
        "AI_SLIDE_RULES.md",
        "ai_slide_rules.json",
        "visual_check_deck.pptx",
        "sample_deck.json",
    }
)


def _forbidden_import_violations(tree: ast.AST, stem: str) -> list[str]:
    roots: set[str] = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            roots.update(a.name.split(".")[0] for a in node.names)
        elif isinstance(node, ast.ImportFrom) and node.level == 0 and node.module:
            roots.add(node.module.split(".")[0])
    bad = sorted(roots & _FORBIDDEN_FS_MODULES)
    if "pathlib" in roots and stem not in _PATH_ALLOWED_MODULES:
        bad.append("pathlib")
    return [f"import:{name}" for name in bad]


def _is_forbidden_open_call(node: ast.Call, stem: str) -> bool:
    if isinstance(node.func, ast.Name) and node.func.id == "open":
        return True
    if not (isinstance(node.func, ast.Attribute) and node.func.attr == "open"):
        return False
    if stem not in _PATH_ALLOWED_MODULES:
        return True
    if stem == "__main__":
        return False
    return not (node.args and isinstance(node.args[0], ast.Constant) and node.args[0].value == "rb")


def _forbidden_fs_violations(tree: ast.AST, stem: str) -> list[str]:
    if stem == "devtools":
        return []
    violations = _forbidden_import_violations(tree, stem)
    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and _is_forbidden_open_call(node, stem):
            violations.append("call:open")
        if (
            stem != "__main__"
            and isinstance(node, ast.Attribute)
            and node.attr in _FORBIDDEN_WRITE_ATTRS
        ):
            violations.append(f"write_attr:{node.attr}")
        if (
            isinstance(node, ast.Constant)
            and isinstance(node.value, str)
            and node.value in _FORBIDDEN_REPO_FILES
        ):
            violations.append(f"repo_file:{node.value}")
    return violations


def test_architecture_dag_and_universal_purity() -> None:
    """Verify 4-layer DAG, static runtime filesystem write purity, zero CORE-XX leakage, and bijection."""
    allowed_dag = {
        "_ooxml": frozenset(),
        "models": frozenset(),
        "core_base": frozenset({"_ooxml"}),
        "core_charts": frozenset({"_ooxml", "core_base"}),
        "controller": frozenset({"core_base", "models", "importlib"}),
        "audit": frozenset({"core_base", "models", "controller"}),
        "devtools": frozenset({"core_base", "core_charts", "models", "controller", "audit"}),
        "__main__": frozenset({"core_base", "models", "controller"}),
        "__init__": frozenset({"core_base", "models", "controller", "audit"}),
    }
    expected_tids = {
        f"CORE-{p.stem.removeprefix('render_core_').upper()}"
        for p in PKG_DIR.glob("render_core_*.py")
    }
    dispatch_table = controller.build_dynamic_dispatch_table()
    assert set(TEMPLATE_REGISTRY) == expected_tids
    assert set(dispatch_table) == expected_tids

    for py_file in sorted(PKG_DIR.rglob("*.py")):
        is_plugin = py_file.stem.startswith("render_core_")
        tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
        allowed = (
            frozenset({"core_base", "core_charts", "models"})
            if is_plugin
            else allowed_dag.get(py_file.stem, frozenset())
        )
        for target_mod in _extract_internal_imports(tree):
            assert target_mod in allowed, f"DAG violation in {py_file.name}: {target_mod}"
        own_tid = f"CORE-{py_file.stem.removeprefix('render_core_').upper()}" if is_plugin else None
        bad_tids = _forbidden_tids(tree, own_tid)
        assert not bad_tids, f"Forbidden CORE-XX in {py_file.name}: {bad_tids}"
        fs_bad = _forbidden_fs_violations(tree, py_file.stem)
        assert not fs_bad, f"Filesystem purity violation in {py_file.name}: {fs_bad}"


def _capability_representatives() -> list[tuple[str, TemplateSpec]]:
    seen: set[tuple[SlideLayoutType, bool, bool, bool, bool]] = set()
    reps: list[tuple[str, TemplateSpec]] = []
    for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key):
        spec = TEMPLATE_REGISTRY[tid]
        sig = (
            spec.layout_type,
            spec.renders_header,
            spec.supports_split,
            spec.supports_narrow_pane,
            spec.supports_takeaway,
        )
        if sig not in seen:
            seen.add(sig)
            reps.append((tid, spec))
    return reps


def test_template_spec_layout_type_contract() -> None:
    """Verify TemplateSpec enforces exact bijection between layout_type and renders_header."""
    sample_payload_type = next(iter(TEMPLATE_REGISTRY.values())).payload_type
    layouts: tuple[SlideLayoutType, ...] = ("cover", "section", "body")
    for layout_type, renders_header in product(layouts, (False, True)):
        expected_ok = (layout_type == "body") == renders_header
        kwargs: dict[str, Any] = {
            "payload_type": sample_payload_type,
            "description": "Spec Check",
            "summary_ja": "検証用スペック",
            "layout_type": layout_type,
            "renders_header": renders_header,
            "supports_split": False,
        }
        if expected_ok:
            spec = TemplateSpec(**kwargs)
            assert spec.layout_type == layout_type and spec.renders_header is renders_header
        else:
            with pytest.raises(ValidationError):
                TemplateSpec(**kwargs)


def _slide_validates(raw: Mapping[str, Any]) -> bool:
    try:
        SlideDefinition.model_validate(raw)
    except ValidationError:
        return False
    return True


def test_slide_definition_single_capability_truth_table() -> None:
    """Verify single-pane SlideDefinition validation matches TemplateSpec flags bi-directionally."""
    for tid, spec in _capability_representatives():
        pri = TEMPLATE_SAMPLES[tid].primary_payload.model_dump(mode="json")
        for has_t, has_l, has_f, has_tk, has_ratio, has_notes in product((False, True), repeat=6):
            raw: dict[str, Any] = {
                "template_id": tid,
                "payload": pri,
                **({"title": "主題"} if has_t else {}),
                **({"lead": "結論"} if has_l else {}),
                **({"footnote": "出典"} if has_f else {}),
                **({"takeaway": "示唆：行動"} if has_tk else {}),
                **({"split_ratio": "50:50"} if has_ratio else {}),
                **({"notes": "補足：口頭スクリプト"} if has_notes else {}),
            }
            expected = (not has_ratio) and (
                (not (has_t or has_l or has_f or has_tk))
                if not spec.renders_header
                else (has_t and has_l and (not has_tk or spec.supports_takeaway))
            )
            assert _slide_validates(raw) is expected, (tid, raw)


def test_slide_definition_split_capability_truth_table() -> None:
    """Verify split-pane SlideDefinition validation matches TemplateSpec flags bi-directionally."""
    reps = _capability_representatives()
    ratios: tuple[SplitRatio | None, ...] = (None, "50:50", "60:40", "40:60")
    for (ltid, lspec), (rtid, rspec) in product(reps, repeat=2):
        lpay = TEMPLATE_SAMPLES[ltid].effective_secondary_payload.model_dump(mode="json")
        rpay = TEMPLATE_SAMPLES[rtid].effective_secondary_payload.model_dump(mode="json")
        for ratio, has_tk, has_notes in product(ratios, (False, True), (False, True)):
            raw_split: dict[str, Any] = {
                "template_id": ltid,
                "title": "主題",
                "lead": "結論",
                "payload": lpay,
                "right_template_id": rtid,
                "right_payload": rpay,
                **({"split_ratio": ratio} if ratio is not None else {}),
                **({"takeaway": "示唆：行動"} if has_tk else {}),
                **({"notes": "補足：口頭スクリプト"} if has_notes else {}),
            }
            expected = (
                lspec.supports_split
                and rspec.supports_split
                and (ratio != "60:40" or rspec.supports_narrow_pane)
                and (ratio != "40:60" or lspec.supports_narrow_pane)
                and (not has_tk or (lspec.supports_takeaway and rspec.supports_takeaway))
            )
            assert _slide_validates(raw_split) is expected, (ltid, rtid, ratio, has_tk, has_notes)
    split_rep = next(t for t, s in reps if s.supports_split)
    sp_pay = TEMPLATE_SAMPLES[split_rep].effective_secondary_payload.model_dump(mode="json")
    for bad_pair in ({"right_template_id": split_rep}, {"right_payload": sp_pay}):
        assert not _slide_validates(
            {
                "template_id": split_rep,
                "title": "主題",
                "lead": "結論",
                "payload": sp_pay,
                **bad_pair,
            }
        )


def test_slide_definition_split_payload_eligibility_truth_table() -> None:
    """Verify SlideDefinition enforces validate_split_payload() on both left and right panes."""
    saw_ineligible = False
    for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key):
        spec = TEMPLATE_REGISTRY[tid]
        if not spec.supports_split:
            continue
        sample_set = TEMPLATE_SAMPLES[tid]
        partner = sample_set.effective_secondary_payload.model_dump(mode="json")
        for cand in (sample_set.primary_payload, *sample_set.variants):
            expected = _split_eligible(spec, cand)
            saw_ineligible |= not expected
            cand_raw = cand.model_dump(mode="json")
            for l_pay, r_pay in ((cand_raw, partner), (partner, cand_raw)):
                assert (
                    _slide_validates(
                        {
                            "template_id": tid,
                            "title": "主題",
                            "lead": "結論",
                            "payload": l_pay,
                            "right_template_id": tid,
                            "right_payload": r_pay,
                        }
                    )
                    is expected
                ), tid
    assert saw_ineligible


# ======================================================================
# 2. XML & Numeric Safety Invariants
# ======================================================================


def test_xml_and_numeric_safety_invariants() -> None:
    """Verify SafeText rejects XML-illegal/oversized strings and FiniteFloat rejects non-finite values."""
    safe: TypeAdapter[str] = TypeAdapter(SafeText)
    for sample in ("foo\nbar", "日本語\r\nテスト", "a\t\tb"):
        norm = safe.validate_python(sample)
        assert norm and not any(ch in norm for ch in "\n\r\t")
        assert safe.validate_python(norm) == norm
    for bad in ("\u2028\x85", "\t\t", "A" * (MAX_TEXT_LEN + 1), "\x00", "a\ud800b", "a\uffffb"):
        with pytest.raises(ValidationError):
            safe.validate_python(bad)

    notes: TypeAdapter[str] = TypeAdapter(NotesText)
    assert notes.validate_python("N" * MAX_NOTES_LEN) == "N" * MAX_NOTES_LEN
    assert notes.validate_python("  行1\t\t補足 \n\n  行2  ") == "行1 補足\n行2"
    for bad_note in (
        "\u2028\x85",
        " \n\t ",
        "N" * (MAX_NOTES_LEN + 1),
        "\x00",
        "a\ud800b",
        "a\uffffb",
    ):
        with pytest.raises(ValidationError):
            notes.validate_python(bad_note)

    ff: TypeAdapter[float] = TypeAdapter(FiniteFloat)
    for bad_num in (True, False, float("nan"), float("inf"), 10**400):
        with pytest.raises(ValidationError):
            ff.validate_python(bad_num)
    with pytest.raises(ValidationError):
        ff.validate_json("1" + "0" * 400)


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
def test_plugin_dual_validation(tid: str) -> None:
    """Verify per-field SafeText blank rejection and 1000-char passthrough across plugins."""
    spec = TEMPLATE_REGISTRY[tid]
    model_cls = spec.payload_type
    raw_sample = TEMPLATE_SAMPLES[tid].primary_payload.model_dump(mode="json")
    text_paths = frozenset(
        r.field_path for r in devtools.collect_all_rules() if r.template_id == tid
    )
    assert text_paths

    for target in sorted(text_paths):

        def _blank(p: str, v: str, t: str = target) -> str:
            return " \n " if p == t else v

        bad_blank = _map_text_fields(raw_sample, text_paths, _blank)
        with pytest.raises(ValidationError):
            model_cls.model_validate(bad_blank)

    seq = count()
    max_payload = _map_text_fields(
        raw_sample, text_paths, lambda _p, _v: f"{next(seq):04d}{'A' * (MAX_TEXT_LEN - 4)}"
    )
    model_cls.model_validate(max_payload)


# ======================================================================
# 4. Physical Geometry, OOXML & Metamorphic Typography Invariants
# ======================================================================


def test_standard_frame_geometry_and_typography() -> None:
    """Verify standard header/footer containment, non-overlap, takeaway shrink, and typography."""
    prs = create_presentation()
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)

    boxes: list[BoundingBox] = []
    for ctx, takeaway in (("frame", None), ("frame_takeaway", "次アクション：重点領域へ投資集中")):
        slide = add_clean_slide(prs)
        body_box = render_standard_frame(
            slide,
            "現状分析と最適化方針",
            "クラウド統合により運用コストを40%削減し、意思決定リードタイムを半減する",
            "出典: 社内試算 (2026年11月)",
            takeaway=takeaway,
        )
        shapes: list[Any] = list(slide.shapes)
        _assert_geometry(shapes, canvas, "CORE-COMMON", ctx)
        _assert_typography(shapes, "CORE-COMMON")
        assert _contains(canvas, body_box)
        assert all(not _overlaps(shape, body_box) for shape in shapes)
        boxes.append(body_box)
    assert boxes[1].height < boxes[0].height
    _assert_pptx_ooxml_invariants(prs, "CORE-COMMON:frame")


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
def test_plugin_mode_geometry_and_font_invariance(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap, token typography, render fidelity, and font invariance."""
    spec = TEMPLATE_REGISTRY[tid]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    prs = create_presentation()
    text_paths = frozenset(
        r.field_path for r in devtools.collect_all_rules() if r.template_id == tid
    )

    sample_set = TEMPLATE_SAMPLES[tid]
    for mode in devtools.modes_for_spec(spec):
        base_payload = (
            sample_set.primary_payload
            if mode == "single"
            else sample_set.effective_secondary_payload
        )
        raw_base = base_payload.model_dump(mode="json")
        box = _assert_pane_render(prs, tid, spec, base_payload, mode, f"{mode}:base")
        tokens: list[str] = []
        short_payload = _map_text_fields(raw_base, text_paths, _unique_token_mapper(tokens))
        assert tokens
        shapes_1 = _render_shapes(prs, spec, render_fn, short_payload, box)
        _assert_typography(shapes_1, tid)
        rendered = _extract_rendered_texts(shapes_1)
        missing = [t for t in tokens if t not in rendered]
        assert not missing, f"Missing rendered tokens in {tid} ({mode}): {missing}"
        char_300 = _map_text_fields(
            short_payload,
            text_paths,
            lambda _p, tok: (tok * ((METAMORPHIC_LONG_TEXT_LEN // len(tok)) + 1))[
                :METAMORPHIC_LONG_TEXT_LEN
            ],
        )
        shapes_300 = _render_shapes(prs, spec, render_fn, char_300, box)
        _assert_typography(shapes_300, tid)
        assert [f.size for f in _observe_fonts(shapes_1)] == [
            f.size for f in _observe_fonts(shapes_300)
        ], f"Font drift in {tid} ({mode})"
    _assert_pptx_ooxml_invariants(prs, f"{tid}:modes")


@pytest.mark.parametrize(
    ("tid", "v_idx"),
    VARIANT_CASES,
    ids=[f"{tid}-v{v_idx}" for tid, v_idx in VARIANT_CASES],
)
def test_plugin_variant_geometry(tid: str, v_idx: int) -> None:
    """Verify 1 EMU containment, 2D non-overlap, and token typography per variant payload."""
    spec = TEMPLATE_REGISTRY[tid]
    raw_variant = TEMPLATE_SAMPLES[tid].variants[v_idx]
    prs = create_presentation()

    v_modes: list[devtools.LayoutMode] = ["single"]
    if spec.supports_split and _split_eligible(spec, raw_variant):
        v_modes.append("split_half")
        if spec.supports_narrow_pane:
            v_modes.append("split_narrow")
    for v_mode in v_modes:
        _assert_pane_render(prs, tid, spec, raw_variant, v_mode, f"variant[{v_idx}]:{v_mode}")
    _assert_pptx_ooxml_invariants(prs, f"{tid}:variant[{v_idx}]")


def test_unified_examples_deck_geometry_and_ooxml() -> None:
    """Verify full sample_deck.json end-to-end geometry, typography, and OOXML invariants."""
    deck = PresentationDeck.model_validate_json(
        (REPO_ROOT / "examples" / "sample_deck.json").read_bytes()
    )
    prs, _ = controller.generate_presentation(deck)
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    for idx, (sdef, slide) in enumerate(zip(deck.slides, prs.slides, strict=True), start=1):
        slide_shapes = list(slide.shapes)
        _assert_geometry(slide_shapes, canvas, sdef.template_id, f"sample_deck.json#{idx}")
        _assert_typography(slide_shapes, sdef.template_id)
        assert slide.has_notes_slide is (sdef.notes is not None)
        if sdef.notes is not None:
            tf = slide.notes_slide.notes_text_frame
            assert tf is not None and tf.text == sdef.notes
    _assert_pptx_ooxml_invariants(prs, "sample_deck.json")


def _deref_schema(node: Mapping[str, Any], defs: Mapping[str, Any]) -> Mapping[str, Any]:
    cur = node
    while "$ref" in cur:
        cur = cast(Mapping[str, Any], defs[str(cur["$ref"]).removeprefix("#/$defs/")])
    return cur


def _set_all_bools(data: Any, target: bool) -> Any:
    if isinstance(data, bool):
        return target
    if isinstance(data, dict):
        return {k: _set_all_bools(v, target) for k, v in data.items()}
    if isinstance(data, list):
        return [_set_all_bools(v, target) for v in data]
    return data


def _iter_literal_and_int_neighbors(
    model_cls: type[BaseModel], raw: dict[str, Any]
) -> Iterator[dict[str, Any]]:
    schema = model_cls.model_json_schema()
    defs = cast(Mapping[str, Any], schema.get("$defs", {}))
    enum_fields: list[tuple[str, tuple[Any, ...]]] = []
    for name, prop in cast(Mapping[str, Any], schema.get("properties", {})).items():
        resolved = _deref_schema(prop, defs)
        sub_nodes = (_deref_schema(sub, defs) for sub in resolved.get("anyOf", ()))
        for cand in (resolved, *sub_nodes):
            if "enum" in cand:
                vals = tuple(cand["enum"])
                enum_fields.append((name, vals))
                for val in vals:
                    yield {**raw, name: val}
            elif cand.get("type") == "integer":
                for idx in range(4):
                    yield {**raw, name: idx}
    for (k1, vals1), (k2, vals2) in combinations(enum_fields, 2):
        for v1, v2 in product(vals1, vals2):
            yield {**raw, k1: v1, k2: v2}


def _iter_submodel_none_neighbors(raw: dict[str, Any]) -> Iterator[dict[str, Any]]:
    for key, val in raw.items():
        if isinstance(val, dict):
            for sub_k, sub_v in val.items():
                if sub_v is not None:
                    yield {**raw, key: {**val, sub_k: None}}
        elif isinstance(val, list) and val and isinstance(val[0], dict):
            for sub_k, sub_v in val[0].items():
                if sub_v is not None:
                    yield {**raw, key: [{**val[0], sub_k: None}, *val[1:]]}


def _iter_schema_neighbors(
    model_cls: type[BaseModel], raw: dict[str, Any]
) -> Iterator[dict[str, Any]]:
    yield _set_all_bools(raw, True)
    yield _set_all_bools(raw, False)
    yield from _iter_literal_and_int_neighbors(model_cls, raw)
    yield from _iter_submodel_none_neighbors(raw)
    str_keys = [k for k, v in raw.items() if isinstance(v, str)]
    for k1, k2 in combinations(str_keys, 2):
        yield {**raw, k2: raw[k1]}


@pytest.mark.parametrize("tid", sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
def test_tier2_non_vacuous_lint_and_total_rendering(tid: str) -> None:
    """Verify Tier 2 lint overrides fire on schema neighbors and render safely without crashing."""
    spec = TEMPLATE_REGISTRY[tid]
    render_fn = controller.build_dynamic_dispatch_table()[tid]
    sample_set = TEMPLATE_SAMPLES[tid]
    prs = create_presentation()
    triggered_lint = False

    seeds: list[tuple[devtools.LayoutMode, BasePayload]] = [("single", sample_set.primary_payload)]
    if spec.supports_split:
        seeds.append(("split_half", sample_set.effective_secondary_payload))

    for mode, base_payload in seeds:
        box = devtools.pane_box(spec, mode)
        raw = base_payload.model_dump(mode="json")
        for cand_raw in _iter_schema_neighbors(spec.payload_type, raw):
            try:
                cand = spec.payload_type.model_validate(cand_raw)
                if mode != "single":
                    cand.validate_split_payload()
            except (ValidationError, ValueError):
                continue
            if not cand.lint_payload(is_split=mode != "single"):
                continue
            triggered_lint = True
            shapes = _render_shapes(prs, spec, render_fn, cand, box)
            _assert_geometry(shapes, box, tid, f"tier2:{mode}")
            _assert_typography(shapes, tid)

    if spec.payload_type.lint_payload is not BasePayload.lint_payload:
        assert triggered_lint, f"{tid} overrides lint_payload but no Tier 1 neighbor triggered it."
        _assert_pptx_ooxml_invariants(prs, f"tier2:{tid}")


# ======================================================================
# 5. Reverse Calculation Monotonicity & Text Width Algebraic Laws
# ======================================================================


def test_reverse_calculation_monotonicity() -> None:
    """Verify reverse-calculated character limits are monotonic across narrower split widths."""
    rules_by_key = {
        (r.template_id, r.layout_mode, r.field_path): r for r in devtools.collect_all_rules()
    }
    paths_by_tid: dict[str, set[str]] = {}
    for tid, _mode, fp in rules_by_key:
        paths_by_tid.setdefault(tid, set()).add(fp)

    for tid, spec in TEMPLATE_REGISTRY.items():
        for wider, narrower in pairwise(devtools.modes_for_spec(spec)):
            for fp in paths_by_tid[tid]:
                wlim, nlim = rules_by_key[(tid, wider, fp)], rules_by_key[(tid, narrower, fp)]
                assert nlim.rec_chars <= wlim.rec_chars, (tid, wider, narrower, fp)
                assert nlim.max_chars <= wlim.max_chars, (tid, wider, narrower, fp)


def test_text_width_em_algebraic_laws() -> None:
    """Verify text_width_em algebraic laws (zero, NFD/NFC invariance, ordering, additivity)."""
    assert slide_engine.text_width_em("") == 0.0
    assert slide_engine.text_width_em(
        unicodedata.normalize("NFD", "がぱ")
    ) == slide_engine.text_width_em("がぱ")
    w_ascii = slide_engine.text_width_em("A")
    w_wide = slide_engine.text_width_em("あ")
    assert 0.0 < w_ascii < w_wide
    assert slide_engine.text_width_em("Aあ") == pytest.approx(w_ascii + w_wide)


# ======================================================================
# 6. CLI Binary Pipe & Symmetric Audit Fail-Closed Exit Codes
# ======================================================================


def test_cli_stdin_stdout_pipe_and_telemetry(monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify STDIN->STDOUT binary pipe produces reloadable PPTX and STDERR summary JSON."""
    raw_json = _minimal_deck_json()
    in_buf, out_buf, err_buf = io.BytesIO(raw_json), io.BytesIO(), io.BytesIO()
    for attr, buf in (("stdin", in_buf), ("stdout", out_buf), ("stderr", err_buf)):
        monkeypatch.setattr(sys, attr, io.TextIOWrapper(buf, encoding="utf-8"))
    monkeypatch.setattr(sys, "argv", ["slide-engine"])
    with pytest.raises(SystemExit) as exc_pipe:
        main()
    assert exc_pipe.value.code == 0
    out_buf.seek(0)
    out_prs = Presentation(out_buf)
    assert len(out_prs.slides) == 1
    assert (out_prs.slide_width, out_prs.slide_height) == (
        SlideMaster.SLIDE_WIDTH,
        SlideMaster.SLIDE_HEIGHT,
    )
    telemetry = json.loads(err_buf.getvalue().decode("utf-8").strip().splitlines()[-1])
    assert telemetry["event"] == "deck_generation_summary"
    assert telemetry["rendered_slides"] == 1


@pytest.mark.parametrize(
    ("error_kind", "expected_code", "expected_event"),
    [
        ("invalid_json", 1, "validation_error"),
        ("invalid_utf8", 1, "validation_error"),
        ("cli_usage", 1, "cli_usage_error"),
        ("oversized_stdin", 1, "input_size_error"),
        ("engine_error", 2, "fatal_engine_error"),
        ("missing_input", 3, "io_error"),
        ("unwritable_output", 3, "io_error"),
    ],
)
def test_cli_fail_closed_exit_codes(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    error_kind: str,
    expected_code: int,
    expected_event: str,
) -> None:
    """Verify CLI input, usage, engine, and I/O errors fail closed with single-line JSON."""
    in_file, out_file = tmp_path / "in.json", tmp_path / "out.pptx"
    argv = ["slide-engine", "-i", str(in_file), "-o", str(out_file)]
    if error_kind == "invalid_json":
        in_file.write_text("{ invalid json }", encoding="utf-8")
    elif error_kind == "invalid_utf8":
        in_file.write_bytes(b"\xff\xfe\x00")
    elif error_kind == "cli_usage":
        argv = ["slide-engine", "--unknown-flag"]
    elif error_kind == "oversized_stdin":
        oversized = b" " * (controller.MAX_INPUT_BYTES + 1)
        monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(oversized), encoding="utf-8"))
        argv = ["slide-engine"]
    elif error_kind == "engine_error":
        monkeypatch.setattr(
            "slide_engine.__main__.generate_presentation",
            lambda _deck: (_ for _ in ()).throw(RuntimeError("engine boom")),
        )
        in_file.write_bytes(_minimal_deck_json())
    elif error_kind == "unwritable_output":
        in_file.write_bytes(_minimal_deck_json())
        out_file = tmp_path / "no_dir" / "nested" / "out.pptx"
        argv = ["slide-engine", "-i", str(in_file), "-o", str(out_file)]

    monkeypatch.setattr(sys, "argv", argv)
    with pytest.raises(SystemExit) as exc_cli:
        main()
    assert exc_cli.value.code == expected_code
    captured = capsys.readouterr()
    assert captured.out == ""
    assert "deck_generation_summary" not in captured.err
    lines = captured.err.strip().splitlines()
    assert len(lines) == 1
    assert json.loads(lines[0])["event"] == expected_event


def _find_lint_triggering_slide() -> SlideDefinition:
    for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key):
        spec = TEMPLATE_REGISTRY[tid]
        if spec.payload_type.lint_payload is BasePayload.lint_payload:
            continue
        base_slide = TEMPLATE_SAMPLES[tid].primary_slide
        raw = base_slide.payload.model_dump(mode="json")
        for cand_raw in _iter_schema_neighbors(spec.payload_type, raw):
            try:
                cand = spec.payload_type.model_validate(cand_raw)
            except ValidationError:
                continue
            if cand.lint_payload(is_split=False):
                return base_slide.model_copy(update={"payload": cand})
    raise AssertionError("No Tier 2 lint-triggering slide found.")


def _read_audit_stdout_json(capsys: pytest.CaptureFixture[str]) -> dict[str, Any]:
    captured = capsys.readouterr()
    assert captured.err == ""
    lines = captured.out.strip().splitlines()
    assert len(lines) == 1
    return cast(dict[str, Any], json.loads(lines[0]))


@pytest.mark.parametrize("source_kind", ["file", "stdin"])
def test_devtools_audit_cli_ok(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    source_kind: str,
) -> None:
    """Verify devtools --audit returns ok JSON on stdout and empty stderr for file or STDIN."""
    ok_bytes = _minimal_deck_json()
    if source_kind == "file":
        ok_file = tmp_path / "ok.json"
        ok_file.write_bytes(ok_bytes)
        target = str(ok_file)
    else:
        monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(ok_bytes), encoding="utf-8"))
        target = "-"
    monkeypatch.setattr(sys, "argv", ["slide-engine-devtools", "--audit", target])
    assert devtools.main() == 0
    ok_rep = _read_audit_stdout_json(capsys)
    assert (
        ok_rep["status"] == "ok"
        and ok_rep["over_budget_count"] == 0
        and ok_rep["lint_issue_count"] == 0
    )


def test_devtools_audit_cli_over_budget(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
) -> None:
    """Verify devtools --audit --over-only reports exit 1 and only over-budget fields."""
    hdr_slide = next(
        s.primary_slide for t, s in TEMPLATE_SAMPLES.items() if TEMPLATE_REGISTRY[t].renders_header
    )
    over_file = tmp_path / "over.json"
    over_file.write_text(
        PresentationDeck(
            slides=(hdr_slide.model_copy(update={"title": "あ" * 200}),)
        ).model_dump_json(exclude_none=True),
        encoding="utf-8",
    )
    monkeypatch.setattr(
        sys, "argv", ["slide-engine-devtools", "--audit", str(over_file), "--over-only"]
    )
    assert devtools.main() == 1
    over_rep = _read_audit_stdout_json(capsys)
    assert over_rep["status"] == "over_budget" and over_rep["over_budget_count"] >= 1
    assert all(f["status"] == "over" for f in over_rep["fields"])


def test_devtools_audit_cli_lint_warning(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
) -> None:
    """Verify devtools --audit reports exit 1 and lint_warning on Tier 2 lint issues."""
    lint_file = tmp_path / "lint.json"
    lint_file.write_text(
        PresentationDeck(slides=(_find_lint_triggering_slide(),)).model_dump_json(
            exclude_none=True
        ),
        encoding="utf-8",
    )
    monkeypatch.setattr(sys, "argv", ["slide-engine-devtools", "--audit", str(lint_file)])
    assert devtools.main() == 1
    lint_rep = _read_audit_stdout_json(capsys)
    assert lint_rep["status"] == "lint_warning" and lint_rep["lint_issue_count"] >= 1


@pytest.mark.parametrize(
    ("error_kind", "expected_code", "expected_event"),
    [
        ("invalid_json", 1, "validation_error"),
        ("invalid_utf8", 1, "validation_error"),
        ("cli_usage", 1, "cli_usage_error"),
        ("oversized_stdin", 1, "input_size_error"),
        ("engine_error", 2, "fatal_engine_error"),
        ("missing_file", 3, "io_error"),
    ],
)
def test_devtools_audit_cli_fail_closed_exit_codes(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    error_kind: str,
    expected_code: int,
    expected_event: str,
) -> None:
    """Verify devtools --audit returns deterministic exit codes and single-line JSON on errors."""
    target = tmp_path / "target.json"
    argv = ["slide-engine-devtools", "--audit", str(target)]
    if error_kind == "invalid_json":
        target.write_text("{ bad }", encoding="utf-8")
    elif error_kind == "invalid_utf8":
        target.write_bytes(b"\xff\xfe\x00")
    elif error_kind == "cli_usage":
        argv = ["slide-engine-devtools", "--over-only"]
    elif error_kind == "oversized_stdin":
        oversized = b" " * (controller.MAX_INPUT_BYTES + 1)
        monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(oversized), encoding="utf-8"))
        argv = ["slide-engine-devtools", "--audit", "-"]
    elif error_kind == "engine_error":
        target.write_bytes(_minimal_deck_json())
        monkeypatch.setattr(
            "slide_engine.devtools.audit_deck",
            lambda _deck: (_ for _ in ()).throw(RuntimeError("audit boom")),
        )

    monkeypatch.setattr(sys, "argv", argv)
    assert devtools.main() == expected_code
    assert _read_audit_stdout_json(capsys)["event"] == expected_event


def test_speaker_notes_ooxml_and_audit_invariance() -> None:
    """Verify SlideDefinition.notes across all layout_types via Pydantic validation, OOXML, and audit."""
    base_raw_slides = tuple(
        {
            k: v
            for k, v in next(
                TEMPLATE_SAMPLES[tid].primary_slide.model_dump(mode="json", exclude_none=True)
                for tid in sorted(TEMPLATE_REGISTRY, key=natural_sort_key)
                if TEMPLATE_REGISTRY[tid].layout_type == lt
            ).items()
            if k != "notes"
        }
        for lt in ("cover", "section", "body")
    )
    plain_deck = PresentationDeck.model_validate({"slides": base_raw_slides})
    plain_prs, _ = controller.generate_presentation(plain_deck)
    plain_buf = io.BytesIO()
    plain_prs.save(plain_buf)
    with zipfile.ZipFile(plain_buf) as zf:
        assert not any(n.startswith("ppt/notesSlides/") for n in zf.namelist())

    raw_note = "  口頭導入：スライド面は結論のみを提示する。\t\t\n\n算定前提：為替145円固定のオーガニック試算。  "
    expected_note = (
        "口頭導入：スライド面は結論のみを提示する。\n算定前提：為替145円固定のオーガニック試算。"
    )
    noted_deck = PresentationDeck.model_validate(
        {"slides": [{**s, "notes": raw_note} for s in base_raw_slides]}
    )
    noted_prs, _ = controller.generate_presentation(noted_deck)
    for slide in noted_prs.slides:
        assert slide.has_notes_slide
        tf = slide.notes_slide.notes_text_frame
        assert tf is not None and tf.text == expected_note
    _assert_pptx_ooxml_invariants(noted_prs, "speaker_notes")
    assert slide_engine.audit_deck(noted_deck) == slide_engine.audit_deck(plain_deck)

    direct_prs = create_presentation()
    direct_slide = add_clean_slide(direct_prs)
    for bad in ("", " \n\t ", "a\x00b", "a\ud800b", "a\uffffb"):
        with pytest.raises(ValueError):
            ShapeBuilder.set_speaker_notes(direct_slide, bad)
    ShapeBuilder.set_speaker_notes(direct_slide, "見出し：A\t\tB\n補足：C")
    direct_tf = direct_slide.notes_slide.notes_text_frame
    assert direct_tf is not None and direct_tf.text == "見出し：A B\n補足：C"


def test_stacked_column_chart_contracts() -> None:
    """Verify COLUMN_STACKED Fail-Fast validation and OpenXML stacked/axis/zero-label invariants."""
    base_style = ChartStyle(data_label_mode="all", unit="億円")
    for bad_series in (
        [("単一系列", (10.0, 20.0))],
        [("A", (10.0, -1.0)), ("B", (5.0, 5.0))],
        [("A", (0.0, 10.0)), ("B", (0.0, 5.0))],
    ):
        with pytest.raises(ValueError):
            validate_chart_inputs(
                XL_CHART_TYPE.COLUMN_STACKED, ("FY25", "FY26"), bad_series, base_style
            )

    prs = create_presentation()
    slide = add_clean_slide(prs)
    add_chart(
        slide,
        XL_CHART_TYPE.COLUMN_STACKED,
        SlideMaster.CONTENT_BOX,
        ("FY25", "FY26"),
        [("クラウド", (100.0, 140.0)), ("AI支援", (0.0, 45.0))],
        base_style,
    )
    chart_shape: Any = next(s for s in slide.shapes if s.has_chart)
    assert chart_shape.chart.value_axis.visible
    assert chart_shape.chart.series[0].data_labels.number_format == '[>0]#,##0;""'
    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(buf) as zf:
        cxml = zf.read("ppt/charts/chart1.xml").decode("utf-8")
    assert '<c:grouping val="stacked"/>' in cxml
    assert '<c:overlap val="100"/>' in cxml
    _assert_pptx_ooxml_invariants(prs, "column_stacked")

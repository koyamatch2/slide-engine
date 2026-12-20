"""Essential invariant test suite for Slide Engine."""

from __future__ import annotations

import ast
import io
import json
import math
import re
import sys
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import replace
from functools import partial
from itertools import combinations, count, pairwise, product
from pathlib import Path
from typing import Any, Final, cast

import anyio
import pytest
from mcp.shared.memory import create_connected_server_and_client_session
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE, XL_TICK_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Length
from pydantic import BaseModel, Field, TypeAdapter, ValidationError

import slide_engine
from slide_engine import audit, controller, devtools, mcp_server
from slide_engine.__main__ import main
from slide_engine.controller import (
    PresentationDeck,
    SlideDefinition,
    SplitRatio,
    get_template_registry,
    natural_sort_key,
)
from slide_engine.core_base import (
    BoundingBox,
    ParagraphSpec,
    ShapeBuilder,
    SlideMaster,
    TableCell,
    TableCellStyle,
    add_clean_slide,
    create_presentation,
    observe_layout,
)
from slide_engine.core_charts import (
    ChartStyle,
    ComboChartStyle,
    add_chart,
    add_combo_chart,
    resolve_label_decimals,
    validate_chart_inputs,
    validate_combo_chart_inputs,
)
from slide_engine.models import (
    MAX_NOTES_LEN,
    MAX_TEXT_LEN,
    BasePayload,
    FiniteFloat,
    ImmutableSeq,
    NotesText,
    SafeText,
    SlideLayoutType,
    TemplateSpec,
    UnitText,
)

REPO_ROOT: Final[Path] = Path(__file__).resolve().parent.parent
PKG_DIR: Final[Path] = REPO_ROOT / "src" / "slide_engine"
TEMPLATE_REGISTRY: Final[Mapping[str, TemplateSpec]] = get_template_registry()
TEMPLATE_SAMPLES: Final[Mapping[str, devtools.TemplateSamples]] = devtools.load_template_samples()
SORTED_TIDS: Final[tuple[str, ...]] = tuple(sorted(TEMPLATE_REGISTRY, key=natural_sort_key))
DISPATCH_TABLE: Final[Mapping[str, Callable[..., None]]] = controller.build_dynamic_dispatch_table()
ALL_RULES: Final = tuple(devtools.collect_all_rules())
TEXT_PATHS_BY_TID: Final[Mapping[str, frozenset[str]]] = {
    tid: frozenset(r.field_path for r in ALL_RULES if r.template_id == tid) for tid in SORTED_TIDS
}
HEADER_SLIDE: Final[SlideDefinition] = next(
    s.primary_slide for t, s in TEMPLATE_SAMPLES.items() if TEMPLATE_REGISTRY[t].renders_header
)
MINIMAL_DECK: Final[PresentationDeck] = PresentationDeck(
    slides=(next(iter(TEMPLATE_SAMPLES.values())).primary_slide,)
)
OVER_BUDGET_DECK: Final[PresentationDeck] = PresentationDeck(
    slides=(HEADER_SLIDE.model_copy(update={"title": "あ" * 200}),)
)
SAMPLE_DECK: Final[PresentationDeck] = PresentationDeck.model_validate_json(
    (REPO_ROOT / "examples" / "sample_deck.json").read_bytes()
)

EMU_TOL: Final[int] = 1
METAMORPHIC_LONG_TEXT_LEN: Final[int] = 300
A_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS: Final[str] = "http://schemas.openxmlformats.org/drawingml/2006/chart"
OOXML_NS: Final[dict[str, str]] = {"a": A_NS, "c": C_NS}
_STRIPPED_INVISIBLE_CHARS: Final[frozenset[str]] = frozenset(
    {"\u00ad", "\u200b", "\u2060", "\ufeff"}
)

_FORBIDDEN_FS_MODULES: Final[frozenset[str]] = frozenset({"os", "shutil", "tempfile"})
_PATH_ALLOWED_MODULES: Final[frozenset[str]] = frozenset({"controller", "__main__", "mcp_server"})
_OPEN_WRITE_ALLOWED_MODULES: Final[frozenset[str]] = frozenset({"__main__", "mcp_server"})
_FORBIDDEN_WRITE_ATTRS: Final[frozenset[str]] = frozenset(
    {"write_text", "write_bytes", "mkdir", "unlink", "rmdir", "rename", "replace", "touch", "chmod"}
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


# ======================================================================
# Shared Invariant Helpers
# ======================================================================


def _is_private_name(name: str) -> bool:
    return name.startswith("_") and not (name.startswith("__") and name.endswith("__"))


def _extract_dunder_all(tree: ast.Module) -> set[str] | None:
    found: set[str] | None = None
    for stmt in tree.body:
        if isinstance(stmt, ast.Assign):
            targets, val = stmt.targets, stmt.value
        elif isinstance(stmt, ast.AnnAssign) and stmt.value is not None:
            targets, val = [stmt.target], stmt.value
        elif (
            isinstance(stmt, ast.AugAssign)
            and isinstance(stmt.target, ast.Name)
            and stmt.target.id == "__all__"
        ):
            return None
        else:
            continue
        if not any(isinstance(t, ast.Name) and t.id == "__all__" for t in targets):
            continue
        if found is not None or not isinstance(val, (ast.List, ast.Tuple)):
            return None
        strs = [
            elt.value
            for elt in val.elts
            if isinstance(elt, ast.Constant) and isinstance(elt.value, str)
        ]
        if len(strs) != len(val.elts):
            return None
        found = set(strs)
    return found


def _record_import(
    node: ast.Import,
    ext_roots: set[str],
    internal_mods: list[str],
    import_bad: list[str],
) -> None:
    for alias in node.names:
        parts = alias.name.split(".")
        root = parts[0]
        ext_roots.add(root)
        if root == "slide_engine":
            internal_mods.append(parts[1] if len(parts) > 1 else "__init__")
            if any(_is_private_name(seg) for seg in parts[2:]):
                import_bad.append(f"private_import:{alias.name}")
        elif root in {"importlib", "runpy"}:
            internal_mods.append(
                "importlib.resources" if alias.name == "importlib.resources" else root
            )
        elif any(_is_private_name(seg) for seg in parts):
            import_bad.append(f"private_import:{alias.name}")


def _record_from_aliases(
    node: ast.ImportFrom,
    target_sub: str | None,
    facts: tuple[set[str], list[str], list[tuple[str, str]], list[str]],
    pkg_stems: set[str] | None,
) -> None:
    _ext_roots, internal_mods, from_symbols, import_bad = facts
    mod = node.module or ""
    for alias in node.names:
        if alias.name == "*":
            import_bad.append(f"star_import:{mod}")
            continue
        if _is_private_name(alias.name):
            import_bad.append(f"private_symbol:{mod}:{alias.name}")
        if target_sub is not None:
            from_symbols.append((target_sub, alias.name))
        elif pkg_stems is not None:
            if alias.name in pkg_stems:
                internal_mods.append(alias.name)
            else:
                internal_mods.append("__init__")
                from_symbols.append(("__init__", alias.name))


def _record_import_from(
    node: ast.ImportFrom,
    facts: tuple[set[str], list[str], list[tuple[str, str]], list[str]],
    pkg_stems: set[str],
    *,
    in_pkg: bool,
) -> None:
    ext_roots, internal_mods, _from_symbols, import_bad = facts
    mod = node.module or ""
    if (not in_pkg and node.level > 0) or (in_pkg and node.level > 1):
        import_bad.append("relative_import")
        return
    if in_pkg and node.level == 1:
        ext_roots.add("slide_engine")
        target_sub: str | None = mod.split(".")[0] if mod else None
        sub_tail = mod.split(".")[1:]
        is_slide_engine = True
    else:
        parts = mod.split(".") if mod else []
        root = parts[0] if parts else ""
        if root:
            ext_roots.add(root)
        is_slide_engine = root == "slide_engine"
        target_sub = parts[1] if mod.startswith("slide_engine.") else None
        sub_tail = parts[2:]
        if not is_slide_engine:
            if root in {"importlib", "runpy"}:
                internal_mods.append(
                    "importlib.resources" if mod == "importlib.resources" else root
                )
            elif any(_is_private_name(seg) for seg in parts if seg):
                import_bad.append(f"private_from_mod:{mod}")
    if is_slide_engine and target_sub is not None:
        internal_mods.append(target_sub)
        if any(_is_private_name(seg) for seg in sub_tail):
            import_bad.append(f"private_from_mod:{mod}")
    _record_from_aliases(node, target_sub, facts, pkg_stems if is_slide_engine else None)


def _extract_import_facts(
    tree: ast.AST,
    pkg_stems: set[str],
    *,
    in_pkg: bool,
) -> tuple[set[str], list[str], list[tuple[str, str]], list[str]]:
    ext_roots: set[str] = set()
    internal_mods: list[str] = []
    from_symbols: list[tuple[str, str]] = []
    import_bad: list[str] = []
    facts = (ext_roots, internal_mods, from_symbols, import_bad)
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            _record_import(node, ext_roots, internal_mods, import_bad)
        elif isinstance(node, ast.ImportFrom):
            _record_import_from(node, facts, pkg_stems, in_pkg=in_pkg)
    return facts


_REFLECT_NAMES: Final[frozenset[str]] = frozenset({"getattr", "setattr", "delattr", "hasattr"})
_METHOD_SETATTR_NAMES: Final[frozenset[str]] = frozenset({"setattr", "delattr"})
_CORE_TID_RE: Final[re.Pattern[str]] = re.compile(r"CORE-[A-Z0-9]+")
_PLUGIN_FILE_RE: Final[re.Pattern[str]] = re.compile(r"render_core_(\d+)|core_(\d+)\.json")
_AGENT_SUBPATH_RE: Final[re.Pattern[str]] = re.compile(r"\.agents[/\\]")


def _dynamic_and_reflection_violations(tree: ast.AST) -> list[str]:
    violations: list[str] = []
    for node in ast.walk(tree):
        if not isinstance(node, ast.Call):
            continue
        func = node.func
        if (isinstance(func, ast.Name) and func.id == "__import__") or (
            isinstance(func, ast.Attribute) and func.attr == "__import__"
        ):
            violations.append("call:__import__")
        elif (
            isinstance(func, ast.Name)
            and func.id in _REFLECT_NAMES
            and len(node.args) >= 2
            and isinstance(node.args[1], ast.Constant)
            and isinstance(node.args[1].value, str)
            and _is_private_name(node.args[1].value)
        ):
            violations.append(f"reflect_private:{func.id}:{node.args[1].value}")
        elif isinstance(func, ast.Attribute) and func.attr in _METHOD_SETATTR_NAMES:
            if (
                len(node.args) >= 2
                and isinstance(node.args[1], ast.Constant)
                and isinstance(node.args[1].value, str)
                and _is_private_name(node.args[1].value)
            ):
                violations.append(f"reflect_private:{func.attr}:{node.args[1].value}")
            elif (
                node.args
                and isinstance(node.args[0], ast.Constant)
                and isinstance(node.args[0].value, str)
                and "." in node.args[0].value
                and any(_is_private_name(seg) for seg in node.args[0].value.split("."))
            ):
                violations.append(f"reflect_private:{func.attr}:{node.args[0].value}")
    return violations


def _docstring_and_field_desc_ids(tree: ast.AST) -> tuple[set[int], set[int]]:
    doc_ids: set[int] = set()
    desc_ids: set[int] = set()
    for node in ast.walk(tree):
        if (
            isinstance(node, (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef))
            and node.body
            and isinstance(node.body[0], ast.Expr)
            and isinstance(node.body[0].value, ast.Constant)
            and isinstance(node.body[0].value.value, str)
        ):
            doc_ids.add(id(node.body[0].value))
        elif (
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Name)
            and node.func.id == "Field"
        ):
            for kw in node.keywords:
                if (
                    kw.arg == "description"
                    and isinstance(kw.value, ast.Constant)
                    and isinstance(kw.value.value, str)
                ):
                    desc_ids.add(id(kw.value))
    return doc_ids, desc_ids


def _template_leak_violations(
    tree: ast.AST,
    registered_tids: set[str],
    *,
    own_tid: str | None,
    skip_doc_and_desc: bool,
) -> list[str]:
    own_num = own_tid.removeprefix("CORE-") if own_tid else None
    doc_ids, desc_ids = _docstring_and_field_desc_ids(tree)
    skip_ids = doc_ids | desc_ids if skip_doc_and_desc else set()
    violations: list[str] = []
    for node in ast.walk(tree):
        if not (isinstance(node, ast.Constant) and isinstance(node.value, (str, bytes))):
            continue
        text = (
            node.value
            if isinstance(node.value, str)
            else node.value.decode("utf-8", errors="ignore")
        )
        for match in _PLUGIN_FILE_RE.finditer(text):
            num = match.group(1) or match.group(2)
            if own_num is None or num != own_num:
                violations.append(f"plugin_ref:{match.group(0)}")
        if id(node) in skip_ids:
            continue
        for tid in _CORE_TID_RE.findall(text):
            if own_tid is not None:
                if tid not in {"CORE-COMMON", own_tid}:
                    violations.append(f"tid_ref:{tid}")
            elif tid in registered_tids:
                violations.append(f"tid_ref:{tid}")
    return violations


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


def _font_tokens(shapes: Sequence[Any]) -> list[tuple[Any, Any, Any]]:
    return [(f.name, f.size, f.bold) for f in _observe_fonts(shapes)]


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


type _ObservedLayout = tuple[tuple[BoundingBox, tuple[ParagraphSpec, ...]], ...]


def _observe_call[T](fn: Callable[[], T]) -> tuple[T, _ObservedLayout]:
    observed: list[tuple[BoundingBox, tuple[ParagraphSpec, ...]]] = []
    with observe_layout(
        lambda b, specs: observed.append((b, tuple(replace(sp, text=None) for sp in specs)))
    ):
        result = fn()
    return result, tuple(observed)


def _render_shapes(
    prs: Any,
    tid: str,
    raw: BasePayload | Mapping[str, Any],
    box: BoundingBox,
) -> list[Any]:
    slide = add_clean_slide(prs)
    obj = (
        raw
        if isinstance(raw, BasePayload)
        else TEMPLATE_REGISTRY[tid].payload_type.model_validate(raw)
    )
    DISPATCH_TABLE[tid](slide, obj, box)
    return list(slide.shapes)


def _assert_pane_render(
    prs: Any,
    tid: str,
    raw: BasePayload | Mapping[str, Any],
    mode: audit.LayoutMode,
    ctx: str,
) -> tuple[BoundingBox, list[Any], _ObservedLayout]:
    spec = TEMPLATE_REGISTRY[tid]
    boxes = [(audit.pane_box(spec, mode), ctx)]
    if spec.supports_takeaway:
        boxes.append((audit.pane_box(spec, mode, with_takeaway=True), f"{ctx}:takeaway"))
    primary_shapes, primary_obs = _observe_call(partial(_render_shapes, prs, tid, raw, boxes[0][0]))
    _assert_geometry(primary_shapes, boxes[0][0], tid, boxes[0][1])
    _assert_typography(primary_shapes, tid)
    for box, label in boxes[1:]:
        shapes = _render_shapes(prs, tid, raw, box)
        _assert_geometry(shapes, box, tid, label)
        _assert_typography(shapes, tid)
    return boxes[0][0], primary_shapes, primary_obs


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


def _assert_chart_xml_invariants(
    chart_root: ET.Element, allowed_szs: set[str], ctx: str, name: str
) -> None:
    for rpr in chart_root.findall(".//a:defRPr", OOXML_NS):
        _assert_rpr_font_tokens(rpr, allowed_szs, ctx)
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


def _assert_pptx_ooxml_invariants(prs: Any, ctx: str) -> None:
    """Verify fixed-box autofit omission, table tcPr/tblPr schema, and slide/notes/chart invariants."""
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
                _assert_chart_xml_invariants(ET.fromstring(zf.read(name)), allowed_szs, ctx, name)


def _accepts(fn: Callable[[], object]) -> bool:
    try:
        fn()
    except (ValidationError, ValueError):
        return False
    return True


def _deck_bytes(deck: PresentationDeck) -> bytes:
    return deck.model_dump_json(exclude_none=True).encode("utf-8")


def _deck_dict(deck: PresentationDeck) -> dict[str, Any]:
    return deck.model_dump(mode="json", exclude_none=True)


def _parse_single_json_line(text: str) -> dict[str, Any]:
    lines = text.strip().splitlines()
    assert len(lines) == 1
    return cast(dict[str, Any], json.loads(lines[0]))


# ======================================================================
# 1. Architecture, DAG, Runtime Purity & Capability Bijection
# ======================================================================


def _is_forbidden_open_call(node: ast.Call, stem: str) -> bool:
    if isinstance(node.func, ast.Name) and node.func.id == "open":
        return True
    if not (isinstance(node.func, ast.Attribute) and node.func.attr == "open"):
        return False
    if stem not in _PATH_ALLOWED_MODULES:
        return True
    allowed_modes = {"rb", "wb"} if stem in _OPEN_WRITE_ALLOWED_MODULES else {"rb"}
    return not (
        node.args and isinstance(node.args[0], ast.Constant) and node.args[0].value in allowed_modes
    )


def _safe_replace_attr_ids(tree: ast.AST) -> frozenset[int]:
    return frozenset(
        id(node.func)
        for node in ast.walk(tree)
        if isinstance(node, ast.Call)
        and isinstance(node.func, ast.Attribute)
        and node.func.attr == "replace"
        and len(node.args) >= 2
    )


def _forbidden_fs_violations(tree: ast.AST, stem: str, ext_roots: set[str]) -> list[str]:
    if stem == "devtools":
        return []
    violations = [f"import:{name}" for name in sorted(ext_roots & _FORBIDDEN_FS_MODULES)]
    if "pathlib" in ext_roots and stem not in _PATH_ALLOWED_MODULES:
        violations.append("import:pathlib")
    forbidden_files = (
        _FORBIDDEN_REPO_FILES - {"ai_slide_rules.json"}
        if stem == "mcp_server"
        else _FORBIDDEN_REPO_FILES
    )
    safe_replace_ids = _safe_replace_attr_ids(tree)
    for node in ast.walk(tree):
        if isinstance(node, ast.Call) and _is_forbidden_open_call(node, stem):
            violations.append("call:open")
        elif (
            isinstance(node, ast.Attribute)
            and node.attr in _FORBIDDEN_WRITE_ATTRS
            and id(node) not in safe_replace_ids
        ):
            violations.append(f"write_attr:{node.attr}")
        elif (
            isinstance(node, ast.Constant)
            and isinstance(node.value, str)
            and node.value in forbidden_files
        ):
            violations.append(f"repo_file:{node.value}")
    return violations


def _assert_pkg_module_boundaries(
    py_file: Path,
    allowed_dag: Mapping[str, frozenset[str]],
    exports: Mapping[str, set[str]],
    ctx: tuple[set[str], set[str], set[str], set[str]],
) -> None:
    pkg_stems, expected_tids, agent_stems, agent_filenames = ctx
    is_plugin = py_file.stem.startswith("render_core_")
    own_tid = f"CORE-{py_file.stem.removeprefix('render_core_').upper()}" if is_plugin else None
    allowed = (
        frozenset({"core_base", "core_charts", "models"})
        if is_plugin
        else allowed_dag[py_file.stem]
    )
    tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
    ext_roots, internal_mods, from_symbols, import_bad = _extract_import_facts(
        tree, pkg_stems, in_pkg=True
    )
    bad_dag = [mod for mod in internal_mods if mod not in allowed]
    assert not bad_dag, f"DAG violation in {py_file.name}: {bad_dag}"
    bad_cross = sorted(ext_roots & ({"tests", "runpy"} | agent_stems))
    assert not bad_cross, f"Cross-layer import in {py_file.name}: {bad_cross}"
    bad_exports = [(m, s) for m, s in from_symbols if m not in exports or s not in exports[m]]
    assert not bad_exports, f"Non-exported symbol import in {py_file.name}: {bad_exports}"
    filtered_import_bad = [
        v
        for v in import_bad
        if not (
            py_file.stem == "_ooxml"
            and v.startswith("private_symbol:")
            and not v.startswith("private_symbol:slide_engine")
        )
    ]
    assert not filtered_import_bad, (
        f"Import purity violation in {py_file.name}: {filtered_import_bad}"
    )
    refl_bad = _dynamic_and_reflection_violations(tree)
    assert not refl_bad, f"Dynamic/reflection violation in {py_file.name}: {refl_bad}"
    leak_bad = _template_leak_violations(
        tree, expected_tids, own_tid=own_tid, skip_doc_and_desc=not is_plugin
    )
    assert not leak_bad, f"Template leak in {py_file.name}: {leak_bad}"
    agent_refs = [
        n.value
        for n in ast.walk(tree)
        if isinstance(n, ast.Constant)
        and isinstance(n.value, str)
        and (".agents" in n.value or any(fn in n.value for fn in agent_filenames))
    ]
    assert not agent_refs, f"Layer-3 file reference in {py_file.name}: {agent_refs}"
    fs_bad = _forbidden_fs_violations(tree, py_file.stem, ext_roots)
    assert not fs_bad, f"Filesystem purity violation in {py_file.name}: {fs_bad}"


def _static_exports(py_file: Path) -> set[str]:
    tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
    dunder_all = _extract_dunder_all(tree)
    assert dunder_all is not None, f"Missing or non-static __all__ in {py_file.name}"
    priv_all = [name for name in dunder_all if _is_private_name(name)]
    assert not priv_all, f"Private symbol in __all__ of {py_file.name}: {priv_all}"
    return dunder_all


def _agent_purity_violations(tree: ast.AST, agent_exports: Mapping[str, set[str]]) -> list[str]:
    bad: list[str] = []
    for node in ast.walk(tree):
        if (
            isinstance(node, ast.ImportFrom)
            and node.module is not None
            and node.module in agent_exports
        ):
            bad.extend(
                f"non_exported:{node.module}.{a.name}"
                for a in node.names
                if a.name != "*" and a.name not in agent_exports[node.module]
            )
        elif (
            (isinstance(node, ast.arg) and node.arg == "monkeypatch")
            or (isinstance(node, ast.Name) and node.id in {"monkeypatch", "MonkeyPatch"})
            or (isinstance(node, ast.Attribute) and node.attr in {"monkeypatch", "MonkeyPatch"})
        ):
            bad.append("forbidden_mock:monkeypatch")
        elif (
            isinstance(node, ast.Attribute)
            and isinstance(node.value, ast.Name)
            and node.value.id == "sys"
            and node.attr == "modules"
        ):
            bad.append("forbidden_tamper:sys.modules")
        elif isinstance(node, ast.Call) and (
            (isinstance(node.func, ast.Name) and node.func.id in _METHOD_SETATTR_NAMES)
            or (isinstance(node.func, ast.Attribute) and node.func.attr in _METHOD_SETATTR_NAMES)
        ):
            bad.append("forbidden_tamper:setattr_or_delattr")
    return bad


def _assert_agent_boundaries(
    py_file: Path,
    pkg_stems: set[str],
    pkg_non_dunder_stems: set[str],
    agent_exports: Mapping[str, set[str]],
) -> None:
    tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
    ext_roots, internal_mods, _from_symbols, import_bad = _extract_import_facts(
        tree, pkg_stems, in_pkg=False
    )
    bad_roots = sorted(
        ext_roots
        & (
            {"slide_engine", "tests", "importlib", "runpy", "unittest", "mock"}
            | pkg_non_dunder_stems
        )
    )
    assert not bad_roots, f"Layer-3 import violation in {py_file.name}: {bad_roots}"
    assert not internal_mods, f"Layer-3 internal import in {py_file.name}: {internal_mods}"
    assert not import_bad, f"Layer-3 import purity violation in {py_file.name}: {import_bad}"
    refl_bad = _dynamic_and_reflection_violations(tree)
    assert not refl_bad, f"Layer-3 dynamic/reflection violation in {py_file.name}: {refl_bad}"
    purity_bad = _agent_purity_violations(tree, agent_exports)
    assert not purity_bad, f"Layer-3 purity/tamper violation in {py_file.name}: {purity_bad}"
    doc_ids, _ = _docstring_and_field_desc_ids(tree)
    str_refs = [
        n.value
        for n in ast.walk(tree)
        if isinstance(n, ast.Constant)
        and isinstance(n.value, str)
        and id(n) not in doc_ids
        and ("slide_engine" in n.value or "tests" in n.value)
    ]
    assert not str_refs, f"Layer-3 path/module string reference in {py_file.name}: {str_refs}"


def _assert_test_boundaries(
    py_file: Path,
    allowed_test_mods: set[str],
    exports: Mapping[str, set[str]],
    ctx: tuple[set[str], set[str], set[str], set[str]],
) -> None:
    pkg_stems, expected_tids, agent_stems, agent_filenames = ctx
    tree = ast.parse(py_file.read_text(encoding="utf-8"), filename=str(py_file))
    ext_roots, internal_mods, from_symbols, import_bad = _extract_import_facts(
        tree, pkg_stems, in_pkg=False
    )
    bad_mods = [mod for mod in internal_mods if mod not in allowed_test_mods]
    assert not bad_mods, f"Forbidden slide_engine module import in {py_file.name}: {bad_mods}"
    bad_exports = [(m, s) for m, s in from_symbols if m not in exports or s not in exports[m]]
    assert not bad_exports, f"Non-exported symbol import in {py_file.name}: {bad_exports}"
    bad_ext = sorted(ext_roots & ({"importlib", "runpy"} | agent_stems))
    assert not bad_ext, f"Forbidden import in {py_file.name}: {bad_ext}"
    assert not import_bad, f"Test import purity violation in {py_file.name}: {import_bad}"
    refl_bad = _dynamic_and_reflection_violations(tree)
    assert not refl_bad, f"Test dynamic/reflection violation in {py_file.name}: {refl_bad}"
    leak_bad = _template_leak_violations(tree, expected_tids, own_tid=None, skip_doc_and_desc=False)
    assert not leak_bad, f"Test template leak in {py_file.name}: {leak_bad}"
    agent_refs = [
        n.value
        for n in ast.walk(tree)
        if isinstance(n, ast.Constant)
        and isinstance(n.value, str)
        and (
            _AGENT_SUBPATH_RE.search(n.value) is not None
            or any(fn in n.value for fn in agent_filenames)
        )
    ]
    assert not agent_refs, f"Test Layer-3 file reference in {py_file.name}: {agent_refs}"


def test_architecture_dag_and_universal_purity() -> None:
    """Verify 4-layer DAG, encapsulation, static purity, zero leakage, and 3-layer isolation."""
    allowed_dag = {
        "_ooxml": frozenset(),
        "models": frozenset(),
        "core_base": frozenset({"_ooxml"}),
        "core_charts": frozenset({"_ooxml", "core_base"}),
        "controller": frozenset({"core_base", "models", "importlib"}),
        "audit": frozenset({"core_base", "models", "controller"}),
        "devtools": frozenset({"core_base", "core_charts", "models", "controller", "audit"}),
        "mcp_server": frozenset({"controller", "audit", "importlib.resources"}),
        "__main__": frozenset({"controller"}),
        "__init__": frozenset({"controller", "audit"}),
    }
    pkg_files = sorted(PKG_DIR.rglob("*.py"))
    agent_files = sorted((REPO_ROOT / ".agents").rglob("*.py"))
    test_files = sorted((REPO_ROOT / "tests").rglob("*.py"))
    assert pkg_files and agent_files and test_files

    expected_tids = {
        f"CORE-{p.stem.removeprefix('render_core_').upper()}"
        for p in PKG_DIR.glob("render_core_*.py")
    }
    assert set(TEMPLATE_REGISTRY) == expected_tids
    assert set(DISPATCH_TABLE) == expected_tids

    exports: dict[str, set[str]] = {}
    for py_file in pkg_files:
        if py_file.stem.startswith("render_core_"):
            continue
        assert py_file.stem in allowed_dag, f"Unregistered module in slide_engine: {py_file.name}"
        exports[py_file.stem] = _static_exports(py_file)

    pkg_stems = {p.stem for p in pkg_files}
    pkg_non_dunder_stems = {s for s in pkg_stems if not (s.startswith("__") and s.endswith("__"))}
    agent_stems = {p.stem for p in agent_files}
    agent_filenames = {
        p.name
        for p in (REPO_ROOT / ".agents").rglob("*")
        if p.is_file()
        and p.suffix in {".py", ".xlsx", ".md"}
        and p.name not in _FORBIDDEN_REPO_FILES
    }
    ctx = (pkg_stems, expected_tids, agent_stems, agent_filenames)
    agent_exports = {
        p.stem: _static_exports(p) for p in agent_files if not p.stem.startswith("test_")
    }
    for py_file in pkg_files:
        _assert_pkg_module_boundaries(py_file, allowed_dag, exports, ctx)
    for py_file in agent_files:
        _assert_agent_boundaries(py_file, pkg_stems, pkg_non_dunder_stems, agent_exports)
    allowed_test_mods = set(allowed_dag) - {"_ooxml"}
    for py_file in test_files:
        _assert_test_boundaries(py_file, allowed_test_mods, exports, ctx)


def _capability_representatives() -> list[tuple[str, TemplateSpec]]:
    seen: set[tuple[str, bool, bool, bool, bool]] = set()
    reps: list[tuple[str, TemplateSpec]] = []
    for tid in SORTED_TIDS:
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


def test_slide_definition_single_capability_truth_table() -> None:
    """Verify single-pane SlideDefinition validation matches TemplateSpec flags bi-directionally."""
    for tid, spec in _capability_representatives():
        pri = TEMPLATE_SAMPLES[tid].primary_payload.model_dump(mode="json")
        for has_t, has_l, has_f, has_tk, has_ratio in product((False, True), repeat=5):
            raw: dict[str, Any] = {
                "template_id": tid,
                "payload": pri,
                **({"title": "主題"} if has_t else {}),
                **({"lead": "結論"} if has_l else {}),
                **({"footnote": "出典"} if has_f else {}),
                **({"takeaway": "示唆：行動"} if has_tk else {}),
                **({"split_ratio": "50:50"} if has_ratio else {}),
            }
            expected = (not has_ratio) and (
                (not (has_t or has_l or has_f or has_tk))
                if not spec.renders_header
                else (has_t and has_l and (not has_tk or spec.supports_takeaway))
            )
            assert _accepts(partial(SlideDefinition.model_validate, raw)) is expected, (tid, raw)


def test_slide_definition_split_capability_truth_table() -> None:
    """Verify split-pane SlideDefinition validation matches TemplateSpec flags bi-directionally."""
    reps = _capability_representatives()
    ratios: tuple[SplitRatio | None, ...] = (None, "50:50", "60:40", "40:60")
    for (ltid, lspec), (rtid, rspec) in product(reps, repeat=2):
        lpay = TEMPLATE_SAMPLES[ltid].effective_secondary_payload.model_dump(mode="json")
        rpay = TEMPLATE_SAMPLES[rtid].effective_secondary_payload.model_dump(mode="json")
        for ratio, has_tk in product(ratios, (False, True)):
            raw_split: dict[str, Any] = {
                "template_id": ltid,
                "title": "主題",
                "lead": "結論",
                "payload": lpay,
                "right_template_id": rtid,
                "right_payload": rpay,
                **({"split_ratio": ratio} if ratio is not None else {}),
                **({"takeaway": "示唆：行動"} if has_tk else {}),
            }
            expected = (
                lspec.supports_split
                and rspec.supports_split
                and (ratio != "60:40" or rspec.supports_narrow_pane)
                and (ratio != "40:60" or lspec.supports_narrow_pane)
                and (not has_tk or (lspec.supports_takeaway and rspec.supports_takeaway))
            )
            assert _accepts(partial(SlideDefinition.model_validate, raw_split)) is expected, (
                ltid,
                rtid,
                ratio,
                has_tk,
            )
    split_rep = next(t for t, s in reps if s.supports_split)
    sp_pay = TEMPLATE_SAMPLES[split_rep].effective_secondary_payload.model_dump(mode="json")
    for bad_pair in ({"right_template_id": split_rep}, {"right_payload": sp_pay}):
        raw_half = {
            "template_id": split_rep,
            "title": "主題",
            "lead": "結論",
            "payload": sp_pay,
            **bad_pair,
        }
        assert not _accepts(partial(SlideDefinition.model_validate, raw_half))


def test_slide_definition_split_payload_eligibility_truth_table() -> None:
    """Verify SlideDefinition enforces validate_split_payload() on both left and right panes."""
    saw_ineligible = False
    for tid in SORTED_TIDS:
        spec = TEMPLATE_REGISTRY[tid]
        if not spec.supports_split:
            continue
        sample_set = TEMPLATE_SAMPLES[tid]
        partner = sample_set.effective_secondary_payload.model_dump(mode="json")
        for cand in (sample_set.primary_payload, sample_set.effective_secondary_payload):
            expected = _split_eligible(spec, cand)
            saw_ineligible |= not expected
            cand_raw = cand.model_dump(mode="json")
            for pane_label, l_pay, r_pay in (
                ("Left", cand_raw, partner),
                ("Right", partner, cand_raw),
            ):
                raw_slide: dict[str, Any] = {
                    "template_id": tid,
                    "title": "主題",
                    "lead": "結論",
                    "payload": l_pay,
                    "right_template_id": tid,
                    "right_payload": r_pay,
                }
                if expected:
                    SlideDefinition.model_validate(raw_slide)
                else:
                    with pytest.raises(ValidationError) as exc_info:
                        SlideDefinition.model_validate(raw_slide)
                    assert f"{pane_label} pane ({tid}):" in str(exc_info.value)
    assert saw_ineligible


def test_controller_validation_error_formatting_and_size_limit_contract() -> None:
    """Verify inner payload errors hide URLs/inputs, bad template IDs avoid extra_forbidden cascades, and max_bytes matches."""
    split_tid = next(tid for tid in SORTED_TIDS if TEMPLATE_REGISTRY[tid].supports_split)
    sample_pay = TEMPLATE_SAMPLES[split_tid].effective_secondary_payload.model_dump(mode="json")
    base_slide = {"template_id": split_tid, "title": "主題", "lead": "結論", "payload": sample_pay}

    bad_payload = {**sample_pay, "unexpected_sentinel_field": "RAW_SECRET_DUMP_VALUE"}
    with pytest.raises(ValidationError) as inner_exc:
        PresentationDeck.model_validate_json(
            json.dumps({"slides": [{**base_slide, "payload": bad_payload}]})
        )
    code, err_payload = controller.format_deck_load_error(inner_exc.value)
    serialized = json.dumps(err_payload, ensure_ascii=False)
    assert code == 1
    assert "unexpected_sentinel_field" in serialized
    assert "errors.pydantic.dev" not in serialized
    assert "RAW_SECRET_DUMP_VALUE" not in serialized
    assert "input_value" not in serialized

    for raw_slide in (
        {**base_slide, "template_id": "CORE-999999"},
        {**base_slide, "right_payload": sample_pay},
    ):
        with pytest.raises(ValidationError) as cascade_exc:
            SlideDefinition.model_validate(raw_slide)
        assert all(err["type"] != "extra_forbidden" for err in cascade_exc.value.errors())

    with pytest.raises(controller.InputSizeError) as size_exc:
        controller.load_deck_bounded(io.BytesIO(b"x" * 64), max_bytes=32)
    assert size_exc.value.max_bytes == 32
    size_code, size_payload = controller.format_deck_load_error(size_exc.value)
    assert size_code == 1
    assert size_payload["event"] == "input_size_error"
    assert size_payload["max_bytes"] == 32


# ======================================================================
# 2. XML & Numeric Safety Invariants
# ======================================================================


def test_xml_and_numeric_safety_invariants() -> None:
    """Verify SafeText/NotesText bounds, ImmutableSeq schema/rejection, FiniteFloat, and TemplateSpec axioms."""
    for adapter, limit in (
        (TypeAdapter(SafeText), MAX_TEXT_LEN),
        (TypeAdapter(NotesText), MAX_NOTES_LEN),
    ):
        for bad in ("\u2028\x85", "A" * (limit + 1), " " * (limit * 2) + "a"):
            with pytest.raises(ValidationError):
                adapter.validate_python(bad)

    seq: TypeAdapter[Sequence[int]] = TypeAdapter(ImmutableSeq[int])
    slides_schema = PresentationDeck.model_json_schema()["properties"]["slides"]
    assert "minItems" in slides_schema and "maxItems" in slides_schema
    for bad_seq in ({1, 2}, "12"):
        with pytest.raises(ValidationError):
            seq.validate_python(bad_seq)

    sample_payload_type = next(iter(TEMPLATE_REGISTRY.values())).payload_type
    assert not _accepts(
        partial(TemplateSpec, payload_type=BasePayload, description="Abstract", summary_ja="抽象")
    )
    default_spec = TemplateSpec(
        payload_type=sample_payload_type, description="Default", summary_ja="既定"
    )
    assert default_spec.layout_type == "body" and not any(
        (
            default_spec.supports_split,
            default_spec.supports_narrow_pane,
            default_spec.supports_takeaway,
            default_spec.uses_chart_rules,
        )
    )
    layout_types: tuple[SlideLayoutType, ...] = ("cover", "section", "body")
    for layout_type, split, narrow, takeaway, chart in product(
        layout_types, *(((False, True),) * 4)
    ):
        expected = (not narrow or split) and (
            layout_type == "body" or not (split or takeaway or chart)
        )
        ok = _accepts(
            partial(
                TemplateSpec,
                payload_type=sample_payload_type,
                description="Spec",
                summary_ja="仕様",
                layout_type=layout_type,
                supports_split=split,
                supports_narrow_pane=narrow,
                supports_takeaway=takeaway,
                uses_chart_rules=chart,
            )
        )
        assert ok is expected, (layout_type, split, narrow, takeaway, chart)

    ff: TypeAdapter[float] = TypeAdapter(FiniteFloat)
    for bad_num in (True, False, float("nan"), float("inf"), 10**400):
        with pytest.raises(ValidationError):
            ff.validate_python(bad_num)
    with pytest.raises(ValidationError):
        ff.validate_json("1" + "0" * 400)


def _visible_chars(text: str) -> list[str]:
    return [c for c in text if not c.isspace() and c not in _STRIPPED_INVISIBLE_CHARS]


def _assert_safe_normal_form(safe: TypeAdapter[str], raw: str) -> None:
    norm = safe.validate_python(raw)
    assert "\n" not in norm and "\r" not in norm and "\t" not in norm
    assert norm == norm.strip() and not any(ch in _STRIPPED_INVISIBLE_CHARS for ch in norm)
    assert safe.validate_python(norm) == norm
    assert _visible_chars(norm) == _visible_chars(raw)


def _assert_notes_normal_form(notes: TypeAdapter[str], raw_note: str, tf: Any) -> None:
    norm_note = notes.validate_python(raw_note)
    assert tf is not None and tf.text == norm_note, repr(raw_note)
    assert "\t" not in norm_note and "\n\n\n" not in norm_note
    assert norm_note == norm_note.strip("\n ")
    assert not any(ch in _STRIPPED_INVISIBLE_CHARS for ch in norm_note)
    assert notes.validate_python(norm_note) == norm_note
    assert _visible_chars(norm_note) == _visible_chars(raw_note)
    if re.search(r"\S.*\n[^\S\n]*\n.*\S", raw_note, flags=re.DOTALL):
        assert "\n\n" in norm_note, repr(raw_note)
    paras = list(tf.paragraphs)
    for idx, p in enumerate(paras):
        has_next_body = bool(p.text) and idx + 1 < len(paras) and bool(paras[idx + 1].text)
        assert (p.space_after is not None) is has_next_body, (repr(raw_note), idx)


def test_cross_layer_text_contract_equivalence() -> None:
    """Verify XML 1.0, normal-form/visible-char preservation, and unit contracts match across DAG layers."""
    safe: TypeAdapter[str] = TypeAdapter(SafeText)
    notes: TypeAdapter[str] = TypeAdapter(NotesText)
    unit_adapter: TypeAdapter[str] = TypeAdapter(UnitText)

    xml_cps = (
        *range(0x21),
        *range(0x7F, 0xA0),
        0xD7FF,
        0xD800,
        0xDFFF,
        0xE000,
        0xFFFD,
        0xFFFE,
        0xFFFF,
    )
    for cp in xml_cps:
        sample = f"A{chr(cp)}B"
        expected = cp in (0x09, 0x0A, 0x0D) or (0x20 <= cp <= 0xD7FF) or (0xE000 <= cp <= 0xFFFD)
        assert _accepts(partial(safe.validate_python, sample)) is expected, hex(cp)
        assert _accepts(partial(notes.validate_python, sample)) is expected, hex(cp)
        assert _accepts(partial(ParagraphSpec, sample)) is expected, hex(cp)
        if expected:
            _assert_safe_normal_form(safe, sample)

    for raw_safe in (
        "Hello,\nworld",
        "foo-\nbar",
        "  \tA\u200b\ufeffB\n\rC  ",
        "日本語\n改行\u00ad結合\u2060テスト",
    ):
        _assert_safe_normal_form(safe, raw_safe)

    prs = create_presentation()
    slide = add_clean_slide(prs)
    inv_chars = (
        "\u00ad",
        "\u200b",
        "\u200c",
        "\u200d",
        "\u2060",
        "\ufeff",
        "\u3000",
        "\t",
        "\n",
        "\r",
    )
    note_samples = (
        *inv_chars,
        *(f" {ch}\t\n " for ch in inv_chars),
        *(f"A{ch}B" for ch in inv_chars),
        "\n\n  Para\t\t1\u200b  \n\n\n\u00adPara 2\ufeff\n\n",
        "Line 1\nLine 2\n\nPara 2",
        "A\x00B",
    )
    for raw_note in note_samples:
        notes_ok = _accepts(partial(notes.validate_python, raw_note))
        assert _accepts(partial(safe.validate_python, raw_note)) is notes_ok, repr(raw_note)
        assert _accepts(partial(ShapeBuilder.set_speaker_notes, slide, raw_note)) is notes_ok, repr(
            raw_note
        )
        if notes_ok:
            _assert_notes_normal_form(notes, raw_note, slide.notes_slide.notes_text_frame)

    unit_chars = (*(chr(c) for c in range(0x21, 0x7F)), *"（）［］「」【】％億円")
    for ch in unit_chars:
        u = f"単位{ch}"
        u_ok = _accepts(partial(unit_adapter.validate_python, u))
        assert _accepts(partial(ChartStyle, unit=u)) is u_ok, repr(ch)


def _assert_chart_axis_invariants(
    chart: Any, values: Sequence[float], *, zero_baseline: bool
) -> None:
    val_axis = chart.value_axis
    if not val_axis.visible:
        assert all(
            ser.has_data_labels and ser.data_labels.show_value is True for ser in chart.series
        ), "Hidden value axis requires data labels on all series"
    bounds = (*values, 0.0) if zero_baseline else values
    span = (
        val_axis.maximum_scale - val_axis.minimum_scale
        if val_axis.minimum_scale is not None and val_axis.maximum_scale is not None
        else max(bounds) - min(bounds)
    )
    fmt = val_axis.tick_labels.number_format or ""
    if val_axis.visible and 0.0 < span < 1.0 and "%" not in fmt and fmt != "General":
        assert 10.0 ** (-len(fmt.partition(".")[2])) < span, (fmt, span)
    if min(values) < 0.0:
        pos = chart.category_axis.tick_label_position
        assert pos != XL_TICK_LABEL_POSITION.NEXT_TO_AXIS
        if zero_baseline and max(values) <= 0.0:
            assert pos == XL_TICK_LABEL_POSITION.HIGH


def _flatten_series(series: Sequence[tuple[str, Sequence[float]]]) -> tuple[float, ...]:
    return tuple(v for _, seq in series for v in seq)


def _try_observed_render(prs: Any, render_fn: Callable[[Any], None]) -> tuple[bool, list[Any]]:
    slide = add_clean_slide(prs)
    observed: list[BoundingBox] = []
    with observe_layout(lambda b, _s: observed.append(b)):
        ok = _accepts(partial(render_fn, slide))
    if not ok:
        assert len(slide.shapes) == 0 and not observed
    return ok, list(slide.shapes)


def test_core_charts_validation_render_equivalence() -> None:
    """Verify validate_* <-> add_* equivalence, zero-side-effect failures, and universal chart invariants."""
    col, stk, stk100, line_t = (
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        XL_CHART_TYPE.COLUMN_STACKED,
        XL_CHART_TYPE.COLUMN_STACKED_100,
        XL_CHART_TYPE.LINE_MARKERS,
    )
    none_s, all_s = ChartStyle(data_label_mode="none"), ChartStyle(data_label_mode="all")
    hl_s = ChartStyle(data_label_mode="highlight_only", highlight_series_index=0, decimal_places=0)
    combo_s = ComboChartStyle(unit="億円", secondary_unit="%", data_label_mode="line_all")
    single_specs: tuple[
        tuple[bool, XL_CHART_TYPE, list[str], list[tuple[str, list[float]]], ChartStyle], ...
    ] = (
        (False, col, ["A", "B"], [("S1", [-1e308, 1e308])], none_s),
        (False, line_t, ["A"], [("S1", [1.0])], all_s),
        (False, stk100, ["Q1", "Q2"], [("S1", [0.0, 1.0]), ("S2", [0.0, 1.0])], all_s),
        (False, stk, ["Q1", "Q2"], [("S1", [0.0, 0.0]), ("S2", [0.0, 0.0])], all_s),
        (False, col, ["A\x00B"], [("S1", [1.0])], none_s),
        (True, stk100, ["Q1", "Q2"], [("A", [1.0, 95.0]), ("B", [99.0, 5.0])], hl_s),
        (True, stk, ["Q1", "Q2"], [("S1", [0.0, 1.0]), ("S2", [0.0, 2.0])], all_s),
        (True, col, ["Q1", "Q2", "Q3"], [("S1", [-10.0, 0.0, -5.0])], none_s),
        (True, line_t, ["Q1", "Q2"], [("S1", [0.001, 0.005])], none_s),
        (True, line_t, ["Q1", "Q2"], [("S1", [100.001, 100.005])], none_s),
    )
    combo_specs: tuple[
        tuple[bool, list[str], list[tuple[str, list[float]]], tuple[str, list[float]]], ...
    ] = (
        (False, ["A"], [("B1", [1.0])], ("L1", [1.0])),
        (False, ["A", "B"], [("B1", [0.0, 1.6e308])], ("L1", [0.0, 10.0])),
        (False, ["A", "B"], [("B1", [0.0, 5e-324])], ("L1", [0.0, 10.0])),
        (True, ["Q1", "Q2", "Q3"], [("B1", [0.0, 1e-12, 2e-12])], ("L1", [0.0, 1e-12, 3e-12])),
    )
    box = SlideMaster.CONTENT_BOX
    cases: list[
        tuple[bool, Callable[[], object], Callable[[Any], None], tuple[float, ...], bool]
    ] = [
        *(
            (
                ok,
                partial(validate_chart_inputs, ct, cats, ser, st),
                partial(add_chart, chart_type=ct, box=box, categories=cats, series=ser, style=st),
                _flatten_series(ser),
                ct != line_t,
            )
            for ok, ct, cats, ser, st in single_specs
        ),
        *(
            (
                ok,
                partial(validate_combo_chart_inputs, cats, bars, line, combo_s),
                partial(
                    add_combo_chart,
                    box=box,
                    categories=cats,
                    bar_series=bars,
                    line_series=line,
                    style=combo_s,
                ),
                _flatten_series((*bars, line)),
                True,
            )
            for ok, cats, bars, line in combo_specs
        ),
    ]

    prs = create_presentation()
    for expected, validate_fn, render_fn, vals, zero_base in cases:
        assert _accepts(validate_fn) is expected
        rendered_ok, shapes = _try_observed_render(prs, render_fn)
        assert rendered_ok is expected
        if expected:
            _assert_typography(shapes, "CORE-COMMON")
            chart = next(s.chart for s in shapes if s.has_chart)
            _assert_chart_axis_invariants(chart, vals, zero_baseline=zero_base)
    _assert_pptx_ooxml_invariants(prs, "core_charts:equivalence")


def test_resolve_label_decimals_contract() -> None:
    """Verify resolve_label_decimals normal behavior and fail-fast boundary checks."""
    assert resolve_label_decimals([], None) == 0
    assert resolve_label_decimals([1.0, 2.5], None) == 1
    assert resolve_label_decimals([1.234], None) == 2
    assert resolve_label_decimals([1.234], 0) == 0
    for bad_dec in (True, False, -1, 3):
        with pytest.raises(ValueError, match="decimal_places"):
            resolve_label_decimals([1.0], bad_dec)  # type: ignore[arg-type]
    for bad_val in (True, float("nan"), float("inf")):
        with pytest.raises(ValueError, match="finite"):
            resolve_label_decimals([bad_val], None)


def test_primitive_geometry_failure_atomicity() -> None:
    """Verify failing chart/table primitives leave zero shapes and emit zero layout observations."""
    tiny = BoundingBox(Length(0), Length(0), Length(10), Length(10))
    for split_fn in (tiny.split_horizontal_weights, tiny.split_vertical_weights):
        with pytest.raises(ValueError, match="Available space is too small"):
            split_fn((1, 100), Length(0))

    prs = create_presentation()
    ok_cell = TableCell((ParagraphSpec("OK"),), TableCellStyle(pad_x=Length(0), pad_y=Length(0)))
    bad_cell = TableCell((ParagraphSpec("NG"),), TableCellStyle(pad_x=Length(100), pad_y=Length(0)))
    short_box = BoundingBox(
        SlideMaster.CONTENT_BOX.left,
        SlideMaster.CONTENT_BOX.top,
        SlideMaster.CONTENT_BOX.width,
        Length(SlideMaster.UNIT_HEADER_HEIGHT + 100),
    )
    failing_renders: tuple[Callable[[Any], None], ...] = (
        partial(
            add_chart,
            chart_type=XL_CHART_TYPE.COLUMN_CLUSTERED,
            box=short_box,
            categories=["Q1"],
            series=[("S1", [1.0])],
            style=ChartStyle(subtitle="Sub", unit="億円"),
        ),
        lambda s: ShapeBuilder.add_table(
            s,
            BoundingBox(Length(0), Length(0), Length(100), Length(20)),
            ((ok_cell,), (bad_cell,)),
            col_widths=(Length(100),),
            row_heights=(Length(10), Length(10)),
        ),
    )
    for render_fn in failing_renders:
        assert not _try_observed_render(prs, render_fn)[0]


# ======================================================================
# 3. Plugin Dual Validation Invariants
# ======================================================================


@pytest.mark.parametrize("tid", SORTED_TIDS)
def test_plugin_dual_validation(tid: str) -> None:
    """Verify per-field SafeText blank rejection and 1000-char passthrough across plugins."""
    model_cls = TEMPLATE_REGISTRY[tid].payload_type
    raw_sample = TEMPLATE_SAMPLES[tid].primary_payload.model_dump(mode="json")
    text_paths = TEXT_PATHS_BY_TID[tid]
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
# 4. Physical Geometry, OOXML, Typography & Tier 2 Invariants
# ======================================================================


def _variant_modes(spec: TemplateSpec, raw_variant: BasePayload) -> list[audit.LayoutMode]:
    modes: list[audit.LayoutMode] = ["single"]
    if spec.supports_split and _split_eligible(spec, raw_variant):
        modes.append("split_half")
        if spec.supports_narrow_pane:
            modes.append("split_narrow")
    return modes


def _repeat_to_long_text(_path: str, tok: str) -> str:
    return (tok * ((METAMORPHIC_LONG_TEXT_LEN // len(tok)) + 1))[:METAMORPHIC_LONG_TEXT_LEN]


def _short_and_long_payloads(
    tid: str,
    raw: Mapping[str, Any],
    mapper: Callable[[str, str], str],
) -> tuple[dict[str, Any], dict[str, Any]]:
    paths = TEXT_PATHS_BY_TID[tid]
    short_p = _map_text_fields(raw, paths, mapper)
    long_p = _map_text_fields(short_p, paths, _repeat_to_long_text)
    return cast(dict[str, Any], short_p), cast(dict[str, Any], long_p)


@pytest.mark.parametrize("tid", SORTED_TIDS)
def test_plugin_mode_geometry_and_font_invariance(tid: str) -> None:
    """Verify 1 EMU containment, 2D non-overlap, shape/table/observed-layout invariance, typography, and variants."""
    spec = TEMPLATE_REGISTRY[tid]
    prs = create_presentation()
    text_paths = TEXT_PATHS_BY_TID[tid]

    sample_set = TEMPLATE_SAMPLES[tid]
    for mode in audit.modes_for_spec(spec):
        base_payload = (
            sample_set.primary_payload
            if mode == "single"
            else sample_set.effective_secondary_payload
        )
        raw_base = base_payload.model_dump(mode="json")
        box, base_shapes, base_obs = _assert_pane_render(
            prs, tid, base_payload, mode, f"{mode}:base"
        )
        base_geo = _shape_geometry_signature(base_shapes)
        tokens: list[str] = []
        short_payload, char_300 = _short_and_long_payloads(
            tid, raw_base, _unique_token_mapper(tokens)
        )
        assert tokens and text_paths
        shapes_1, obs_1 = _observe_call(partial(_render_shapes, prs, tid, short_payload, box))
        _assert_typography(shapes_1, tid)
        rendered = _extract_rendered_texts(shapes_1)
        missing = [t for t in tokens if t not in rendered]
        assert not missing, f"Missing rendered tokens in {tid} ({mode}): {missing}"
        shapes_300, obs_300 = _observe_call(partial(_render_shapes, prs, tid, char_300, box))
        _assert_typography(shapes_300, tid)
        assert _shape_geometry_signature(shapes_1) == base_geo, (
            f"Geometry drift (short) in {tid} ({mode})"
        )
        assert _shape_geometry_signature(shapes_300) == base_geo, (
            f"Geometry drift (300) in {tid} ({mode})"
        )
        assert obs_1 == base_obs and obs_300 == base_obs, f"Observed layout drift in {tid} ({mode})"
        assert _font_tokens(shapes_1) == _font_tokens(shapes_300), f"Font drift in {tid} ({mode})"
    for v_idx, raw_variant in enumerate(sample_set.variants):
        for v_mode in _variant_modes(spec, raw_variant):
            _assert_pane_render(prs, tid, raw_variant, v_mode, f"variant[{v_idx}]:{v_mode}")
    _assert_pptx_ooxml_invariants(prs, f"{tid}:modes")


def test_common_frame_and_split_geometry_invariance() -> None:
    """Verify CORE-COMMON frame, takeaway, split orchestration, and speaker notes preserve geometry and layout observations."""
    tk_tid = next(t for t in SORTED_TIDS if TEMPLATE_REGISTRY[t].supports_takeaway)
    narrow_tid = next(t for t in SORTED_TIDS if TEMPLATE_REGISTRY[t].supports_narrow_pane)
    tokens: list[str] = []
    mapper = _unique_token_mapper(tokens)
    tk_short, tk_long = _short_and_long_payloads(
        tk_tid, TEMPLATE_SAMPLES[tk_tid].primary_payload.model_dump(mode="json"), mapper
    )
    narrow_raw = TEMPLATE_SAMPLES[narrow_tid].effective_secondary_payload.model_dump(mode="json")
    narrow_short_l, narrow_long_l = _short_and_long_payloads(narrow_tid, narrow_raw, mapper)
    narrow_short_r, narrow_long_r = _short_and_long_payloads(narrow_tid, narrow_raw, mapper)

    long_300 = "あ" * METAMORPHIC_LONG_TEXT_LEN
    long_tk = "要：" + "あ" * (METAMORPHIC_LONG_TEXT_LEN - 2)
    long_notes = "補足：口頭\n\n" + "あ" * METAMORPHIC_LONG_TEXT_LEN

    short_deck = PresentationDeck.model_validate(
        {
            "slides": [
                {
                    "template_id": tk_tid,
                    "title": "T",
                    "lead": "L",
                    "footnote": "F",
                    "takeaway": "要：短",
                    "payload": tk_short,
                },
                {
                    "template_id": narrow_tid,
                    "right_template_id": narrow_tid,
                    "split_ratio": "60:40",
                    "title": "T",
                    "lead": "L",
                    "footnote": "F",
                    "payload": narrow_short_l,
                    "right_payload": narrow_short_r,
                },
            ]
        }
    )
    long_deck = PresentationDeck.model_validate(
        {
            "slides": [
                {
                    "template_id": tk_tid,
                    "title": long_300,
                    "lead": long_300,
                    "footnote": long_300,
                    "takeaway": long_tk,
                    "notes": long_notes,
                    "payload": tk_long,
                },
                {
                    "template_id": narrow_tid,
                    "right_template_id": narrow_tid,
                    "split_ratio": "60:40",
                    "title": long_300,
                    "lead": long_300,
                    "footnote": long_300,
                    "notes": long_notes,
                    "payload": narrow_long_l,
                    "right_payload": narrow_long_r,
                },
            ]
        }
    )

    (prs_short, _), obs_short = _observe_call(partial(controller.generate_presentation, short_deck))
    (prs_long, _), obs_long = _observe_call(partial(controller.generate_presentation, long_deck))
    assert obs_short == obs_long
    for s_short, s_long in zip(prs_short.slides, prs_long.slides, strict=True):
        short_shapes, long_shapes = list(s_short.shapes), list(s_long.shapes)
        assert _shape_geometry_signature(short_shapes) == _shape_geometry_signature(long_shapes)
        assert _font_tokens(short_shapes) == _font_tokens(long_shapes)


def test_unified_examples_deck_geometry_and_ooxml() -> None:
    """Verify full sample_deck.json end-to-end geometry, typography, notes, and OOXML invariants."""
    prs, _ = controller.generate_presentation(SAMPLE_DECK)
    canvas = BoundingBox(Length(0), Length(0), SlideMaster.SLIDE_WIDTH, SlideMaster.SLIDE_HEIGHT)
    for idx, (sdef, slide) in enumerate(zip(SAMPLE_DECK.slides, prs.slides, strict=True), start=1):
        slide_shapes = list(slide.shapes)
        _assert_geometry(slide_shapes, canvas, sdef.template_id, f"sample_deck.json#{idx}")
        _assert_typography(slide_shapes, sdef.template_id)
        assert slide.has_notes_slide is (sdef.notes is not None)
        if sdef.notes is not None:
            tf = slide.notes_slide.notes_text_frame
            assert tf is not None and tf.text == sdef.notes
    _assert_pptx_ooxml_invariants(prs, "sample_deck.json")


def _deref_schema(node: Mapping[str, Any], defs: Mapping[str, Any]) -> Mapping[str, Any]:
    while "$ref" in node:
        node = cast(Mapping[str, Any], defs[str(node["$ref"]).removeprefix("#/$defs/")])
    return node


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
        for cand in (resolved, *(_deref_schema(sub, defs) for sub in resolved.get("anyOf", ()))):
            if "enum" in cand:
                vals = tuple(cand["enum"])
                enum_fields.append((name, vals))
                yield from ({**raw, name: val} for val in vals)
            elif cand.get("type") == "integer":
                yield from ({**raw, name: idx} for idx in range(4))
    for (k1, vals1), (k2, vals2) in combinations(enum_fields, 2):
        yield from ({**raw, k1: v1, k2: v2} for v1, v2 in product(vals1, vals2))


def _iter_schema_neighbors(
    model_cls: type[BaseModel], raw: dict[str, Any]
) -> Iterator[dict[str, Any]]:
    yield _set_all_bools(raw, True)
    yield _set_all_bools(raw, False)
    yield from _iter_literal_and_int_neighbors(model_cls, raw)
    for key, val in raw.items():
        if isinstance(val, dict):
            yield from ({**raw, key: {**val, sk: None}} for sk, sv in val.items() if sv is not None)
        elif isinstance(val, list) and val and isinstance(val[0], dict):
            yield from (
                {**raw, key: [{**val[0], sk: None}, *val[1:]]}
                for sk, sv in val[0].items()
                if sv is not None
            )
    str_keys = [k for k, v in raw.items() if isinstance(v, str)]
    yield from ({**raw, k2: raw[k1]} for k1, k2 in combinations(str_keys, 2))


def _iter_lint_neighbors(
    spec: TemplateSpec, raw: dict[str, Any], *, is_split: bool
) -> Iterator[BasePayload]:
    for cand_raw in _iter_schema_neighbors(spec.payload_type, raw):
        try:
            cand = spec.payload_type.model_validate(cand_raw)
            if is_split:
                cand.validate_split_payload()
        except (ValidationError, ValueError):
            continue
        if cand.lint_payload(is_split=is_split):
            yield cand


@pytest.mark.parametrize("tid", SORTED_TIDS)
def test_tier2_non_vacuous_lint_and_total_rendering(tid: str) -> None:
    """Verify Tier 2 lint overrides fire on schema neighbors and render safely without crashing."""
    spec = TEMPLATE_REGISTRY[tid]
    sample_set = TEMPLATE_SAMPLES[tid]
    prs = create_presentation()
    triggered_lint = False

    seeds: list[tuple[audit.LayoutMode, BasePayload]] = [("single", sample_set.primary_payload)]
    if spec.supports_split:
        seeds.append(("split_half", sample_set.effective_secondary_payload))

    for mode, base_payload in seeds:
        box = audit.pane_box(spec, mode)
        raw = base_payload.model_dump(mode="json")
        for cand in _iter_lint_neighbors(spec, raw, is_split=mode != "single"):
            triggered_lint = True
            shapes = _render_shapes(prs, tid, cand, box)
            _assert_geometry(shapes, box, tid, f"tier2:{mode}")
            _assert_typography(shapes, tid)

    if spec.payload_type.lint_payload is not BasePayload.lint_payload:
        assert triggered_lint, f"{tid} overrides lint_payload but no Tier 1 neighbor triggered it."


# ======================================================================
# 5. Reverse Calculation Monotonicity & Audit SDK Invariants
# ======================================================================


def test_reverse_calculation_monotonicity() -> None:
    """Verify reverse-calculated character limits are monotonic across narrower split widths."""
    rules_by_key = {(r.template_id, r.layout_mode, r.field_path): r for r in ALL_RULES}
    for tid, spec in TEMPLATE_REGISTRY.items():
        for wider, narrower in pairwise(audit.modes_for_spec(spec)):
            for fp in TEXT_PATHS_BY_TID[tid]:
                wlim, nlim = rules_by_key[(tid, wider, fp)], rules_by_key[(tid, narrower, fp)]
                assert nlim.rec_chars <= wlim.rec_chars, (tid, wider, narrower, fp)
                assert nlim.max_chars <= wlim.max_chars, (tid, wider, narrower, fp)


def test_audit_sdk_algebraic_invariants() -> None:
    """Verify text_width_em algebraic laws and speaker-notes audit non-interference."""
    assert slide_engine.text_width_em(
        unicodedata.normalize("NFD", "がぱ")
    ) == slide_engine.text_width_em("がぱ")
    w_ascii, w_wide = slide_engine.text_width_em("A"), slide_engine.text_width_em("あ")
    assert 0.0 < w_ascii < w_wide
    assert slide_engine.text_width_em("Aあ") == pytest.approx(w_ascii + w_wide)

    plain_deck = PresentationDeck(slides=(HEADER_SLIDE.model_copy(update={"notes": None}),))
    noted_deck = PresentationDeck(slides=(HEADER_SLIDE.model_copy(update={"notes": "口頭補足"}),))
    assert slide_engine.audit_deck(noted_deck) == slide_engine.audit_deck(plain_deck)


def test_audit_sdk_capacity_and_quota_invariants() -> None:
    """Verify quota lower bound axiom and FieldCapacity four-way equivalence across rounding boundaries."""

    class _QuotaOneModel(BaseModel):
        tag: str = Field(json_schema_extra={"quota": 1})

    class _QuotaTwoModel(BaseModel):
        tag: str = Field(json_schema_extra={"quota": 2})

    with pytest.raises(ValueError, match="Invalid quota"):
        audit.extract_field_metadata(_QuotaOneModel)
    assert audit.extract_field_metadata(_QuotaTwoModel)["tag"].quota == 2

    lead_rec = audit.observe_header_limits(create_presentation())["lead"].rec_chars
    for lead_text, expect_over in (
        ("あ" * lead_rec, False),
        ("あ" * (lead_rec - 1) + "AA", True),  # +0.2 em rounding boundary
        ("あ" * (lead_rec + 10), True),
    ):
        res = slide_engine.audit_deck(
            PresentationDeck(slides=(HEADER_SLIDE.model_copy(update={"lead": lead_text}),))
        )
        assert res.fields
        for f in res.fields:
            is_over = f.status == "over"
            assert (f.used > f.rec_chars) is is_over, f
            assert (f.headroom < 0.0) is is_over, f
            assert (f.fill_ratio > 1.0) is is_over, f
        lead_cap = next(f for f in res.fields if f.pane == "frame" and f.field_path == "lead")
        assert (lead_cap.status == "over") is expect_over


# ======================================================================
# 6. CLI, Audit CLI & Official MCP Server Stream / Exit-Code Contracts
# ======================================================================


def test_cli_stdin_stdout_pipe_and_telemetry(monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify STDIN->STDOUT binary pipe produces reloadable PPTX and STDERR summary JSON."""
    in_buf, out_buf, err_buf = io.BytesIO(_deck_bytes(MINIMAL_DECK)), io.BytesIO(), io.BytesIO()
    for attr, buf in (("stdin", in_buf), ("stdout", out_buf), ("stderr", err_buf)):
        monkeypatch.setattr(sys, attr, io.TextIOWrapper(buf, encoding="utf-8"))
    monkeypatch.setattr(sys, "argv", ["slide-engine"])
    with pytest.raises(SystemExit) as exc_pipe:
        main()
    assert exc_pipe.value.code == 0
    out_buf.seek(0)
    assert len(Presentation(out_buf).slides) == 1
    telemetry = _parse_single_json_line(err_buf.getvalue().decode("utf-8"))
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
        ("serialize_error", 2, "fatal_engine_error"),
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
    """Verify CLI errors fail closed with single-line JSON and never corrupt existing output files."""
    in_file, out_file = tmp_path / "in.json", tmp_path / "out.pptx"
    sentinel = b"EXISTING_PPTX_SENTINEL"
    if error_kind != "unwritable_output":
        out_file.write_bytes(sentinel)
    min_bytes = _deck_bytes(MINIMAL_DECK)
    raw_inputs = {
        "invalid_json": b"{ invalid json }",
        "invalid_utf8": b"\xff\xfe\x00",
        "engine_error": min_bytes,
        "serialize_error": min_bytes,
        "unwritable_output": min_bytes,
    }
    if error_kind in raw_inputs:
        in_file.write_bytes(raw_inputs[error_kind])
    argv = ["slide-engine", "-i", str(in_file), "-o", str(out_file)]
    if error_kind == "cli_usage":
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
    elif error_kind == "serialize_error":
        broken_prs = type(
            "_BrokenPrs",
            (),
            {"save": lambda _self, _buf: (_ for _ in ()).throw(RuntimeError("save boom"))},
        )()
        monkeypatch.setattr(
            "slide_engine.__main__.generate_presentation",
            lambda _deck: (broken_prs, {"event": "deck_generation_summary", "rendered_slides": 1}),
        )
    elif error_kind == "unwritable_output":
        argv = ["slide-engine", "-i", str(in_file), "-o", str(tmp_path / "no_dir" / "out.pptx")]

    monkeypatch.setattr(sys, "argv", argv)
    with pytest.raises(SystemExit) as exc_cli:
        main()
    assert exc_cli.value.code == expected_code
    captured = capsys.readouterr()
    assert captured.out == ""
    assert "deck_generation_summary" not in captured.err
    assert _parse_single_json_line(captured.err)["event"] == expected_event
    if error_kind != "unwritable_output":
        assert out_file.read_bytes() == sentinel


def _lint_warning_deck() -> PresentationDeck:
    for tid in SORTED_TIDS:
        spec = TEMPLATE_REGISTRY[tid]
        if spec.payload_type.lint_payload is BasePayload.lint_payload:
            continue
        base_slide = TEMPLATE_SAMPLES[tid].primary_slide
        cand = next(
            _iter_lint_neighbors(spec, base_slide.payload.model_dump(mode="json"), is_split=False),
            None,
        )
        if cand is not None:
            return PresentationDeck(slides=(base_slide.model_copy(update={"payload": cand}),))
    raise AssertionError("No Tier 2 lint-triggering slide found.")


@pytest.mark.parametrize(
    ("case", "expected_code", "expected_status_or_event"),
    [
        ("ok_file", 0, "ok"),
        ("ok_stdin", 0, "ok"),
        ("over_budget", 1, "over_budget"),
        ("lint_warning", 1, "lint_warning"),
        ("invalid_json", 1, "validation_error"),
        ("engine_error", 2, "fatal_engine_error"),
        ("missing_file", 3, "io_error"),
    ],
)
def test_devtools_audit_cli_stream_and_exit_codes(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
    tmp_path: Path,
    case: str,
    expected_code: int,
    expected_status_or_event: str,
) -> None:
    """Verify devtools --audit stream purity, exit codes, and over_budget/lint_warning reporting."""
    target = tmp_path / "deck.json"
    min_bytes = _deck_bytes(MINIMAL_DECK)
    file_inputs = {
        "ok_file": min_bytes,
        "engine_error": min_bytes,
        "over_budget": _deck_bytes(OVER_BUDGET_DECK),
        "lint_warning": _deck_bytes(_lint_warning_deck()),
        "invalid_json": b"{ bad }",
    }
    if case in file_inputs:
        target.write_bytes(file_inputs[case])
    argv = ["slide-engine-devtools", "--audit", str(target)]
    if case == "ok_stdin":
        monkeypatch.setattr(sys, "stdin", io.TextIOWrapper(io.BytesIO(min_bytes), encoding="utf-8"))
        argv[-1] = "-"
    elif case == "over_budget":
        argv.append("--over-only")
    elif case == "engine_error":
        monkeypatch.setattr(
            "slide_engine.devtools.audit_deck",
            lambda _deck: (_ for _ in ()).throw(RuntimeError("audit boom")),
        )

    monkeypatch.setattr(sys, "argv", argv)
    assert devtools.main() == expected_code
    captured = capsys.readouterr()
    assert captured.err == ""
    payload = _parse_single_json_line(captured.out)
    assert (payload.get("status") or payload.get("event")) == expected_status_or_event
    if case == "over_budget":
        assert all(f["status"] == "over" for f in payload["fields"])


def test_mcp_catalog_and_progressive_contracts() -> None:
    """Verify catalog bijection, cache isolation, contract caps, and conditional chart rules."""
    catalog = mcp_server.get_slide_catalog()
    assert catalog["status"] == "ok"
    assert (
        "templates" not in catalog
        and "deck_schema" not in catalog
        and "design_tokens" not in catalog
    )
    assert {entry["template_id"] for entry in catalog["catalog"]} == set(TEMPLATE_REGISTRY)
    catalog["catalog"].clear()
    assert len(mcp_server.get_slide_catalog()["catalog"]) == len(TEMPLATE_REGISTRY)

    for bad_ids in ([], SORTED_TIDS[0], cast(Any, [[SORTED_TIDS[0]]]), ["UNKNOWN-ID"]):
        assert mcp_server.get_template_contracts(bad_ids)["event"] == "invalid_template_ids"
    over_cap = list(SORTED_TIDS[: mcp_server.MAX_CONTRACT_TEMPLATES + 1])
    assert mcp_server.get_template_contracts(over_cap)["event"] == "too_many_templates"

    for tid in SORTED_TIDS:
        single_res = mcp_server.get_template_contracts([tid])
        assert single_res["status"] == "ok" and single_res["template_ids"] == [tid]
        assert "deck_schema" in single_res
        assert ("chart_prompt_rules" in single_res) is TEMPLATE_REGISTRY[tid].uses_chart_rules

    dedup_res = mcp_server.get_template_contracts(
        [SORTED_TIDS[-1], SORTED_TIDS[0], SORTED_TIDS[-1]]
    )
    assert dedup_res["status"] == "ok"
    assert dedup_res["template_ids"] == [SORTED_TIDS[0], SORTED_TIDS[-1]]


@pytest.mark.parametrize(
    ("bad_path", "expected_event"),
    [
        ("../escape.pptx", "output_path_error"),
        ("deck.txt", "output_path_error"),
        ("", "output_path_error"),
        ("bad\x00.pptx", "output_path_error"),
        ("{outside}", "output_path_error"),
        ("dir.pptx", "output_path_error"),
        ("missing_dir/out.pptx", "io_error"),
        ("a" * 300 + ".pptx", "io_error"),
    ],
)
def test_mcp_audit_and_render_output_path_jail(
    tmp_path: Path, bad_path: str, expected_event: str
) -> None:
    """Verify traversal, outside abs paths, dir targets, wrong extension, ENAMETOOLONG, and missing parent fail closed."""
    jail = tmp_path / "jail"
    (jail / "dir.pptx").mkdir(parents=True)
    before_tree = sorted(tmp_path.rglob("*"))
    target = bad_path.format(outside=tmp_path / "outside.pptx")
    res = mcp_server.audit_and_render(_deck_dict(MINIMAL_DECK), output_path=target, output_dir=jail)
    assert res["status"] == "error" and res["event"] == expected_event
    assert res["rendered"] is False
    assert sorted(tmp_path.rglob("*")) == before_tree


def test_mcp_audit_and_render_tier1_and_tier2_gates(tmp_path: Path) -> None:
    """Verify Tier 1 non-object/invalid blocking, Tier 2 write-gating, existing-file preservation, and opt-in."""
    out_file, existing_out = tmp_path / "deck.pptx", tmp_path / "existing.pptx"
    sentinel = b"EXISTING_MCP_PPTX"
    existing_out.write_bytes(sentinel)
    bad_inputs: tuple[Any, ...] = (
        None,
        True,
        42,
        [1, 2, 3],
        "{ broken }",
        {"slides": [{"x": float("nan")}]},
    )
    for bad_input in bad_inputs:
        bad_res = mcp_server.audit_and_render(
            bad_input, output_path="existing.pptx", output_dir=tmp_path
        )
        assert bad_res["status"] == "error" and bad_res["event"] == "validation_error"
        assert bad_res["rendered"] is False and "errors" in bad_res
    assert (
        mcp_server.audit_and_render(bad_inputs[0], output_path="deck.pptx", output_dir=tmp_path)[
            "rendered"
        ]
        is False
    )

    too_big = mcp_server.audit_and_render(
        " " * (controller.MAX_INPUT_BYTES + 1), output_path="existing.pptx", output_dir=tmp_path
    )
    assert too_big["status"] == "error" and too_big["event"] == "input_size_error"

    over_deck = _deck_dict(OVER_BUDGET_DECK)
    for target_name in ("deck.pptx", "existing.pptx"):
        gated = mcp_server.audit_and_render(over_deck, output_path=target_name, output_dir=tmp_path)
        assert gated["status"] == "over_budget" and gated["rendered"] is False
        assert gated["over_budget_fields"][0]["over_by"] > 0 and "fields" not in gated

    lint_gated = mcp_server.audit_and_render(
        _deck_dict(_lint_warning_deck()), output_path="deck.pptx", output_dir=tmp_path
    )
    assert lint_gated["status"] == "lint_warning" and lint_gated["rendered"] is False
    assert lint_gated["lint_issue_count"] >= 1
    assert not out_file.exists() and existing_out.read_bytes() == sentinel

    forced = mcp_server.audit_and_render(
        over_deck,
        output_path="deck.pptx",
        allow_tier2_warnings=True,
        include_all_fields=True,
        output_dir=tmp_path,
    )
    assert forced["rendered"] is True and out_file.is_file() and len(forced["fields"]) >= 1
    _assert_pptx_ooxml_invariants(Presentation(str(out_file)), "mcp:forced_tier2")


def test_mcp_audit_and_render_expansion_candidates() -> None:
    """Verify expansion_candidates vanishes across the entire deck when candidate cells become numeric."""
    res = mcp_server.audit_and_render(_deck_dict(SAMPLE_DECK))
    assert res["status"] == "ok" and res["rendered"] is False
    candidates = res["expansion_candidates"]
    assert candidates and "expansion_guidance" in res

    cand_keys = {(c["slide_index"], c["pane"], c["field_path"]) for c in candidates}
    seq = count(1)

    def _numerize_pane(slide_idx: int, pane: str, tid: str, payload: BasePayload) -> BasePayload:
        metas = audit.extract_field_metadata(TEMPLATE_REGISTRY[tid].payload_type)
        return cast(
            BasePayload,
            audit.walk_payload_strings(
                payload,
                metas,
                lambda _sp, ip, val: f"{next(seq)}%" if (slide_idx, pane, ip) in cand_keys else val,
            ),
        )

    numeric_slides = tuple(
        s.model_copy(
            update={
                "payload": _numerize_pane(idx, "left", s.template_id, s.payload),
                **(
                    {
                        "right_payload": _numerize_pane(
                            idx, "right", s.right_template_id, s.right_payload
                        )
                    }
                    if s.right_template_id is not None and s.right_payload is not None
                    else {}
                ),
            }
        )
        for idx, s in enumerate(SAMPLE_DECK.slides)
    )
    num_res = mcp_server.audit_and_render(_deck_dict(PresentationDeck(slides=numeric_slides)))
    assert num_res["status"] == "ok" and not num_res["expansion_candidates"]
    assert "expansion_guidance" not in num_res


def test_mcp_server_session_roundtrip_and_cli_errors(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    """Verify FastMCP 3-tool JSON-RPC roundtrip, schema titles, and CLI fail-closed exit codes."""
    with pytest.raises(FileNotFoundError):
        mcp_server.create_mcp_server(output_dir=tmp_path / "no_such_dir")

    server = mcp_server.create_mcp_server(output_dir=tmp_path)
    deck_dict = _deck_dict(MINIMAL_DECK)
    first_tid = deck_dict["slides"][0]["template_id"]

    async def _roundtrip() -> None:
        async with create_connected_server_and_client_session(server) as session:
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
                    {"deck": deck_dict, "output_path": "via_mcp.pptx"},
                    "rendered",
                    True,
                ),
            ):
                res = await session.call_tool(name, args)
                assert not res.isError and res.structuredContent is not None
                assert res.structuredContent[key] == expected_val

    anyio.run(_roundtrip)
    out_pptx = tmp_path / "via_mcp.pptx"
    assert out_pptx.is_file()
    _assert_pptx_ooxml_invariants(Presentation(str(out_pptx)), "mcp:roundtrip")

    for argv, expected_code, expected_event in (
        (["slide-engine-mcp", "--unknown-flag"], 1, "cli_usage_error"),
        (["slide-engine-mcp", "--output-dir", str(tmp_path / "no_such_dir")], 3, "io_error"),
    ):
        monkeypatch.setattr(sys, "argv", argv)
        with pytest.raises(SystemExit) as exc_info:
            mcp_server.main()
        assert exc_info.value.code == expected_code
        captured = capsys.readouterr()
        assert captured.out == ""
        assert _parse_single_json_line(captured.err)["event"] == expected_event

"""Compare font sizes across all template sample payloads between HEAD and current working tree.

Generates a detailed diff table reporting any font size changes caused by
metrics calibration and underestimation fixes.
"""

from __future__ import annotations

import json
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

from slide_engine.controller import generate_presentation
from slide_engine.models import TEMPLATE_REGISTRY, PresentationDeck


def _extract_shape_text_elements(shape: Any, s_idx: int, sh_idx: int) -> list[dict[str, Any]]:
    """Extract font sizes from text frames."""
    items: list[dict[str, Any]] = []
    if shape.has_text_frame and shape.text_frame.text.strip():
        for p_idx, p in enumerate(shape.text_frame.paragraphs):
            p_text = p.text.strip()
            if not p_text:
                continue
            pt_val = p.font.size.pt if p.font and p.font.size else None
            items.append({
                "slide_idx": s_idx,
                "shape_idx": sh_idx,
                "p_idx": p_idx,
                "type": "text",
                "font_pt": pt_val,
                "bold": bool(p.font.bold) if p.font else False,
                "text": p_text[:40].replace("\n", " "),
            })
    elif shape.has_table:
        for r_idx, row in enumerate(shape.table.rows):
            for c_idx, cell in enumerate(row.cells):
                for p_idx, p in enumerate(cell.text_frame.paragraphs):
                    p_text = p.text.strip()
                    if not p_text:
                        continue
                    pt_val = p.font.size.pt if p.font and p.font.size else None
                    items.append({
                        "slide_idx": s_idx,
                        "shape_idx": sh_idx,
                        "p_idx": f"table({r_idx},{c_idx}).p({p_idx})",
                        "type": "table_cell",
                        "font_pt": pt_val,
                        "bold": bool(p.font.bold) if p.font else False,
                        "text": p_text[:40].replace("\n", " "),
                    })
    return items


def _extract_slide_font_sizes(prs: Any) -> list[dict[str, Any]]:
    """Extract all text elements and their font point sizes from a presentation."""
    elements: list[dict[str, Any]] = []
    for s_idx, slide in enumerate(prs.slides):
        for sh_idx, shape in enumerate(slide.shapes):
            elements.extend(_extract_shape_text_elements(shape, s_idx, sh_idx))
    return elements


def _render_deck_with_current_engine() -> list[dict[str, Any]]:
    """Render all template sample payloads and sample_deck.json with current working tree."""
    slides: list[dict[str, Any]] = []
    for tid, spec in TEMPLATE_REGISTRY.items():
        if spec.is_fallback:
            continue
        slides.append({
            "template_id": tid,
            "title": f"Sample {tid}",
            "payload": spec.sample_payload,
        })

    deck = PresentationDeck.model_validate({
        "theme_name": "corporate_blue",
        "slides": slides,
    })
    prs, _ = generate_presentation(deck)
    return _extract_slide_font_sizes(prs)


def main() -> None:
    current_elements = _render_deck_with_current_engine()
    print(f"Total extracted text elements in current engine: {len(current_elements)}")

    # Load baseline HEAD core_base.py
    head_fixture = Path(__file__).parent.parent / "fixtures" / "head_core_base.py"
    if head_fixture.exists():
        head_code = head_fixture.read_text(encoding="utf-8").lstrip("\ufeff")
    else:
        try:
            head_code = subprocess.check_output(
                ["git", "show", "HEAD:src/slide_engine/core_base.py"],
                text=True,
                encoding="utf-8",
            ).lstrip("\ufeff")
        except Exception as e:
            print(f"Error fetching HEAD core_base.py: {e}", file=sys.stderr)
            return

    # Execute in temporary environment with HEAD core_base.py
    with tempfile.TemporaryDirectory():
        script = f"""
import json
import sys
sys.path.insert(0, {repr(str(Path(__file__).parent.parent.parent / "src"))})

# Monkey-patch or overwrite core_base with HEAD code
import slide_engine.core_base
exec({repr(head_code)}, slide_engine.core_base.__dict__)

from slide_engine.models import TEMPLATE_REGISTRY, PresentationDeck
from slide_engine.controller import generate_presentation
from tests.tools.compare_font_sizes import _extract_slide_font_sizes

slides = []
for tid, spec in TEMPLATE_REGISTRY.items():
    if spec.is_fallback:
        continue
    slides.append({{
        "template_id": tid,
        "title": f"Sample {{tid}}",
        "payload": spec.sample_payload,
    }})

deck = PresentationDeck.model_validate({{
    "theme_name": "corporate_blue",
    "slides": slides,
}})
prs, _ = generate_presentation(deck)
elements = _extract_slide_font_sizes(prs)
print(json.dumps(elements))
"""
        res = subprocess.run([sys.executable, "-c", script], capture_output=True, text=True)
        if res.returncode != 0:
            print("Subprocess stdout:\n", res.stdout, file=sys.stderr)
            print("Subprocess stderr:\n", res.stderr, file=sys.stderr)
            res.check_returncode()
        head_elements = json.loads(res.stdout)

    print(f"Total extracted text elements in HEAD engine: {len(head_elements)}")

    diffs: list[dict[str, Any]] = []
    assert len(current_elements) == len(head_elements), "Element count mismatch between HEAD and current"

    for cur, head in zip(current_elements, head_elements, strict=True):
        cur_pt = cur["font_pt"]
        head_pt = head["font_pt"]
        if cur_pt != head_pt:
            diffs.append({
                "slide_idx": cur["slide_idx"],
                "text": cur["text"],
                "head_pt": head_pt,
                "current_pt": cur_pt,
                "diff": (cur_pt - head_pt) if (cur_pt and head_pt) else None,
            })

    print("\n" + "=" * 80)
    print("FONT SIZE COMPARISON REPORT (HEAD vs CURRENT)")
    print("=" * 80)
    if not diffs:
        print("ZERO REGRESSION: All text elements maintained identical font sizes across all templates.")
    else:
        print(f"Total differences found: {len(diffs)}")
        print("| Slide | Text | HEAD (pt) | Current (pt) | Diff (pt) |")
        print("|---|---|---|---|---|")
        for d in diffs:
            print(f"| Slide {d['slide_idx']} | {d['text']!r} | {d['head_pt']} | {d['current_pt']} | {d['diff']:+.1f} |")
    print("=" * 80)


if __name__ == "__main__":
    main()

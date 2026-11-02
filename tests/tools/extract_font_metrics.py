"""Extract authentic typography metrics from genuine Windows system fonts.

Generates tests/fixtures/font_metrics.json directly from Meiryo UI and Arial.
Dynamically discovers TTC face indices and filters out unmapped characters via cmap.
"""

from __future__ import annotations

import hashlib
import json
import os
import struct
from pathlib import Path
from typing import Any

from PIL import ImageFont


def _find_font_dir() -> Path:
    candidates = [
        os.environ.get("SLIDE_ENGINE_ORACLE_FONT_DIR"),
        "/winfonts",
        "C:/Windows/Fonts",
        "c:/windows/fonts",
    ]
    for c in candidates:
        if c and Path(c).is_dir():
            return Path(c)
    raise FileNotFoundError("Could not locate Windows Fonts directory")


def _read_ttc_or_ttf_table_directory(font_bytes: bytes, face_index: int = 0) -> tuple[int, dict[str, tuple[int, int]]]:
    tag = font_bytes[:4]
    if tag == b"ttcf":
        _, num_fonts = struct.unpack(">II", font_bytes[4:12])
        offsets = struct.unpack(f">{num_fonts}I", font_bytes[12 : 12 + num_fonts * 4])
        offset = offsets[face_index]
    else:
        offset = 0

    (num_tables,) = struct.unpack(">H", font_bytes[offset + 4 : offset + 6])
    tables: dict[str, tuple[int, int]] = {}
    for i in range(num_tables):
        entry = offset + 12 + i * 16
        t_tag, _, t_off, t_len = struct.unpack(">4sIII", font_bytes[entry : entry + 16])
        tables[t_tag.decode("ascii", errors="ignore")] = (t_off, t_len)
    return offset, tables


def _parse_name_table(font_bytes: bytes, offset: int) -> dict[int, str]:
    _, tables = _read_ttc_or_ttf_table_directory(font_bytes, face_index=0)
    # If font is TTC, offset points to the face header
    (num_tables,) = struct.unpack(">H", font_bytes[offset + 4 : offset + 6])
    name_off = None
    for i in range(num_tables):
        entry = offset + 12 + i * 16
        tag, _, t_off, _ = struct.unpack(">4sIII", font_bytes[entry : entry + 16])
        if tag == b"name":
            name_off = t_off
            break
    if not name_off:
        return {}

    _, count, string_offset = struct.unpack(">HHH", font_bytes[name_off : name_off + 6])
    names: dict[int, str] = {}
    for i in range(count):
        p_id, _, _, n_id, length, offset_n = struct.unpack(
            ">HHHHHH", font_bytes[name_off + 6 + i * 12 : name_off + 18 + i * 12]
        )
        raw_str = font_bytes[
            name_off + string_offset + offset_n : name_off + string_offset + offset_n + length
        ]
        try:
            val = raw_str.decode("utf-16-be") if p_id in (0, 3) else raw_str.decode("latin1")
            names[n_id] = val
        except Exception:
            pass
    return names


def _discover_face_index(font_path: Path, font_bytes: bytes, target_family: str, target_subfamily: str) -> int:
    tag = font_bytes[:4]
    if tag == b"ttcf":
        _, num_fonts = struct.unpack(">II", font_bytes[4:12])
        for idx in range(num_fonts):
            try:
                img_font = ImageFont.truetype(str(font_path), size=12, index=idx)
                fam, style = img_font.getname()
                if (
                    fam
                    and style
                    and target_family.lower() == fam.lower()
                    and target_subfamily.lower() == style.lower()
                ):
                    return idx
            except Exception:
                pass
        raise ValueError(f"Face '{target_family} {target_subfamily}' not found in TTC {font_path}")
    return 0


def _parse_cmap_format_4(sub_data: bytes) -> set[int]:
    """Parse Format 4 subtable (standard 16-bit BMP mapping)."""
    _, _, seg_count_x2 = struct.unpack(">HHH", sub_data[2:8])
    seg_count = seg_count_x2 // 2
    end_codes = struct.unpack(f">{seg_count}H", sub_data[14 : 14 + seg_count * 2])
    start_codes = struct.unpack(f">{seg_count}H", sub_data[16 + seg_count * 2 : 16 + seg_count * 4])
    id_deltas = struct.unpack(f">{seg_count}h", sub_data[16 + seg_count * 4 : 16 + seg_count * 6])
    id_range_offsets = struct.unpack(f">{seg_count}H", sub_data[16 + seg_count * 6 : 16 + seg_count * 8])

    supported: set[int] = set()
    for s, e, delta, ro in zip(start_codes, end_codes, id_deltas, id_range_offsets, strict=True):
        if s == 0xFFFF:
            continue
        for cp in range(s, e + 1):
            gid = (cp + delta) & 0xFFFF if ro == 0 else 1
            if gid != 0:
                supported.add(cp)
    return supported


def _parse_cmap_format_12(sub_data: bytes) -> set[int]:
    """Parse Format 12 subtable (segmented 32-bit UCS-4 mapping)."""
    _, _, _, _, num_groups = struct.unpack(">HHIII", sub_data[:16])
    supported: set[int] = set()
    for g in range(num_groups):
        start_cp, end_cp, _ = struct.unpack(">III", sub_data[16 + g * 12 : 28 + g * 12])
        for cp in range(start_cp, end_cp + 1):
            supported.add(cp)
    return supported


def _get_supported_codepoints(font_bytes: bytes, face_offset: int) -> set[int]:
    (num_tables,) = struct.unpack(">H", font_bytes[face_offset + 4 : face_offset + 6])
    cmap_off = None
    for i in range(num_tables):
        entry = face_offset + 12 + i * 16
        tag, _, t_off, _ = struct.unpack(">4sIII", font_bytes[entry : entry + 16])
        if tag == b"cmap":
            cmap_off = t_off
            break
    if not cmap_off:
        return set()

    _, num_subtables = struct.unpack(">HH", font_bytes[cmap_off : cmap_off + 4])
    supported: set[int] = set()
    for i in range(num_subtables):
        _, _, sub_off = struct.unpack(">HHI", font_bytes[cmap_off + 4 + i * 8 : cmap_off + 12 + i * 8])
        sub_data = font_bytes[cmap_off + sub_off :]
        (format_num,) = struct.unpack(">H", sub_data[:2])
        if format_num == 4:
            supported.update(_parse_cmap_format_4(sub_data))
        elif format_num == 12:
            supported.update(_parse_cmap_format_12(sub_data))
    return supported


def _extract_font_header_metrics(font_bytes: bytes, face_offset: int) -> dict[str, Any]:
    (num_tables,) = struct.unpack(">H", font_bytes[face_offset + 4 : face_offset + 6])
    tables: dict[str, tuple[int, int]] = {}
    for i in range(num_tables):
        entry = face_offset + 12 + i * 16
        t_tag, _, t_off, t_len = struct.unpack(">4sIII", font_bytes[entry : entry + 16])
        tables[t_tag.decode("ascii", errors="ignore")] = (t_off, t_len)

    head_off, _ = tables["head"]
    (units_per_em,) = struct.unpack(">H", font_bytes[head_off + 18 : head_off + 20])

    hhea_off, _ = tables["hhea"]
    ascender, descender, line_gap = struct.unpack(">hhh", font_bytes[hhea_off + 4 : hhea_off + 10])

    os2_off, _ = tables["OS/2"]
    (
        sTypoAscender,
        sTypoDescender,
        sTypoLineGap,
    ) = struct.unpack(">hhh", font_bytes[os2_off + 68 : os2_off + 74])
    usWinAscent, usWinDescent = struct.unpack(">HH", font_bytes[os2_off + 74 : os2_off + 78])

    return {
        "units_per_em": units_per_em,
        "hhea": {"ascender": ascender, "descender": descender, "line_gap": line_gap},
        "os2": {
            "sTypoAscender": sTypoAscender,
            "sTypoDescender": sTypoDescender,
            "sTypoLineGap": sTypoLineGap,
            "usWinAscent": usWinAscent,
            "usWinDescent": usWinDescent,
            "typo_line_height_em": round((sTypoAscender - sTypoDescender + sTypoLineGap) / units_per_em, 4),
            "win_line_height_em": round((usWinAscent + usWinDescent) / units_per_em, 4),
        },
    }


def _build_character_corpus() -> list[str]:
    corpus: set[str] = set()

    # ASCII
    for code in range(32, 127):
        corpus.add(chr(code))

    # Fullwidth Latin & punctuation
    for code in range(0xFF01, 0xFF5F):
        corpus.add(chr(code))

    # CJK Symbols and Punctuation
    for code in range(0x3000, 0x3040):
        corpus.add(chr(code))

    # Hiragana
    for code in range(0x3041, 0x3097):
        corpus.add(chr(code))

    # Katakana
    for code in range(0x30A1, 0x30FB):
        corpus.add(chr(code))

    # Geometric Shapes & Arrows
    for code in range(0x25A0, 0x2600):
        corpus.add(chr(code))
    for code in range(0x2190, 0x2200):
        corpus.add(chr(code))

    # Extra symbols
    for s in "±×÷¥$€£¢§©®°℃~〜・：；？！）」』】〕〉》”’％‰ー―‐–—…‥◀▶▲▼|":
        corpus.add(s)

    # Core kanji used in test suite & sample deck
    kanji_sample = (
        "国日本語検証字計画設計構造論理物理指標評価目標現在実績差異"
        "担当工程期間状況概要課題対策分析比較見出工程進捗率売上高利益"
        "顧客満足度継続率解約率総数全体内訳展開段階移行方針組織事業"
        "戦略投資費用削減効果拡大向上改善向上完了未着手保留推進"
        "億千百千万円初期予算追加微小変動最終実績象限重点注力維持改革"
        "軸象限工程番号手順項目内容結果報告"
    )
    for k in kanji_sample:
        corpus.add(k)

    return sorted(corpus)


def extract_all() -> dict[str, Any]:
    font_dir = _find_font_dir()
    targets = [
        ("meiryo_ui_regular", "meiryo.ttc", "Meiryo UI", "Regular"),
        ("meiryo_ui_bold", "meiryob.ttc", "Meiryo UI", "Bold"),
        ("arial_regular", "arial.ttf", "Arial", "Regular"),
        ("arial_bold", "arialbd.ttf", "Arial", "Bold"),
    ]

    corpus = _build_character_corpus()
    result: dict[str, Any] = {
        "metadata": {
            "description": "Ground-truth typography metrics extracted directly from authentic Windows fonts with strict cmap mapping",
            "extracted_from_dir": str(font_dir),
        },
        "fonts": {},
    }

    test_size = 2048

    for key, file_name, target_fam, target_subfam in targets:
        font_path = font_dir / file_name
        if not font_path.exists():
            font_path = font_dir / file_name.lower()
        if not font_path.exists():
            raise FileNotFoundError(f"Missing required font file: {font_path}")

        font_bytes = font_path.read_bytes()
        sha256 = hashlib.sha256(font_bytes).hexdigest()

        # Dynamically discover face index from FreeType metadata (no hardcoding)
        face_idx = _discover_face_index(font_path, font_bytes, target_fam, target_subfam)
        face_offset, _ = _read_ttc_or_ttf_table_directory(font_bytes, face_idx)
        names = _parse_name_table(font_bytes, face_offset)
        font_version = names.get(5, "Unknown")
        postscript_name = names.get(6, names.get(4, "Unknown"))

        header_metrics = _extract_font_header_metrics(font_bytes, face_offset)
        supported_cps = _get_supported_codepoints(font_bytes, face_offset)

        img_font = ImageFont.truetype(str(font_path), size=test_size, index=face_idx)
        face_name = img_font.getname()

        glyph_widths: dict[str, float] = {}
        for ch in corpus:
            # STRICT FILTER: Only record if codepoint is truly supported in font cmap
            if ord(ch) in supported_cps:
                try:
                    advance = img_font.getlength(ch)
                    glyph_widths[ch] = round(advance / test_size, 4)
                except Exception:
                    pass

        ascii_lower = [glyph_widths[c] for c in "abcdefghijklmnopqrstuvwxyz" if c in glyph_widths]
        ascii_upper = [glyph_widths[c] for c in "ABCDEFGHIJKLMNOPQRSTUVWXYZ" if c in glyph_widths]
        ascii_digits = [glyph_widths[c] for c in "0123456789" if c in glyph_widths]
        cjk_kanji = [glyph_widths[c] for c in "国日本語検証字計画設計構造論理" if c in glyph_widths]
        cjk_hira = [glyph_widths[c] for c in "あいうえおかきくけこさしすせそ" if c in glyph_widths]

        summaries = {
            "ascii_lower_avg": round(sum(ascii_lower) / len(ascii_lower), 4) if ascii_lower else 0.0,
            "ascii_lower_max": max(ascii_lower) if ascii_lower else 0.0,
            "ascii_upper_avg": round(sum(ascii_upper) / len(ascii_upper), 4) if ascii_upper else 0.0,
            "ascii_upper_max": max(ascii_upper) if ascii_upper else 0.0,
            "ascii_digits_avg": round(sum(ascii_digits) / len(ascii_digits), 4) if ascii_digits else 0.0,
            "ascii_digits_max": max(ascii_digits) if ascii_digits else 0.0,
            "cjk_kanji_avg": round(sum(cjk_kanji) / len(cjk_kanji), 4) if cjk_kanji else 0.0,
            "cjk_hira_avg": round(sum(cjk_hira) / len(cjk_hira), 4) if cjk_hira else 0.0,
            "space_width": glyph_widths.get(" ", 0.28),
        }

        result["fonts"][key] = {
            "file_name": file_name,
            "face_index": face_idx,
            "face_name": face_name,
            "postscript_name": postscript_name,
            "font_version": font_version,
            "sha256": sha256,
            "supported_codepoint_count": len(supported_cps),
            "header": header_metrics,
            "summaries": summaries,
            "glyph_widths": glyph_widths,
        }

    return result


def main() -> None:
    data = extract_all()
    out_dir = Path(__file__).resolve().parent.parent / "fixtures"
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = out_dir / "font_metrics.json"
    out_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"Successfully extracted authentic font metrics to: {out_path}")
    print(f"Total fonts: {len(data['fonts'])}")
    for k, v in data["fonts"].items():
        print(
            f"  - {k}: {v['face_name']} index={v['face_index']} version={v['font_version']!r} "
            f"(mapped_glyphs={len(v['glyph_widths'])}, total_cmap={v['supported_codepoint_count']})"
        )


if __name__ == "__main__":
    main()

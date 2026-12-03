#!/usr/bin/env python3
"""Tier 1 structural, text-fit, contrast, glyph, and layout-diversity QA for bento-slides PPTX decks."""

from __future__ import annotations

import argparse
import json
import os
import re
import struct
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from PIL import ImageFont
from pptx import Presentation
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Emu

SLIDE_W_IN = 13.333
SLIDE_H_IN = 7.500
EMU_PER_INCH = 914400.0
EMU_PER_PT = 12700.0

CANONICAL_ARCHETYPES: tuple[str, ...] = (
    "cover_hero",
    "table_plus_agenda",
    "rationale_photo_objectives",
    "process_formula_vs_severity_table",
    "bento_2x2_to_target",
    "pipeline_4step_stat_strip",
    "horizontal_track_bars",
    "stacked_column_chart",
    "academic_stats_table",
    "hero_kpi_plus_ranked_bars",
    "priority_bento_2x2",
    "closing_synthesis",
    "image_sources",
)

# Complete set of precomposed Vietnamese accented + special Latin characters (134 codepoints,
# covering the 92 Vietnamese-specific Extended Latin/Additional glyphs + 42 shared accented chars).
VIETNAMESE_DIACRITICS: str = (
    "ĂăÂâĐđÊêÔôƠơƯư"
    "ÀÁÃẠẢẤẦẨẪẬẮẰẲẴẶ"
    "àáãạảấầẩẫậắằẳẵặ"
    "ÈÉẸẺẼẾỀỂỄỆ"
    "èéẹẻẽếềểễệ"
    "ÌÍĨỈỊìíĩỉị"
    "ÒÓÕỌỎỐỒỔỖỘỚỜỞỠỢ"
    "òóõọỏốồổỗộớờởỡợ"
    "ÙÚŨỤỦỨỪỬỮỰ"
    "ùúũụủứừửữự"
    "ỲÝỴỶỸỳýỵỷỹ"
)

VIETNAMESE_UNIQUE_SET: frozenset[str] = frozenset(
    "ĂăÂâĐđÊêÔôƠơƯư"
    "ẠạẢảẤấẦầẨẩẪẫẬậẮắẰằẲẳẴẵẶặ"
    "ẸẹẺẻẼẽẾếỀềỂểỄễỆệ"
    "ỈỉỊị"
    "ỌọỎỏỐốỒồỔổỖỗỘộỚớỜờỞởỠỡỢợ"
    "ỤụỦủỨứỪừỬửỮữỰự"
    "ỲỳỴỵỶỷỸỹ"
)

FORBIDDEN_VIETNAMESE_FONTS: frozenset[str] = frozenset(
    {
        "century gothic",
        "franklin gothic",
        "franklin gothic medium",
        "trebuchet ms",
        "georgia",
        "bahnschrift",
    }
)

SAFE_CROSSPLATFORM_FONTS: frozenset[str] = frozenset(
    {"segoe ui", "calibri", "arial", "tahoma", "verdana", "noto sans", "corbel", "candara"}
)

# Parent -> allowed child roles for bento:<role> containment checks.
ALLOWED_CHILDREN: dict[str, set[str]] = {
    "bg": {"*"},
    "background": {"*"},
    "container": {
        "card",
        "pill",
        "text",
        "textbox",
        "label",
        "arrow",
        "divider",
        "image",
        "icon",
        "callout",
        "chrome",
        "table",
        "legend",
    },
    "card": {
        "pill",
        "track",
        "bar",
        "table",
        "divider",
        "arrow",
        "image",
        "icon",
        "text",
        "textbox",
        "label",
        "callout",
        "chrome",
        "legend",
    },
    "callout": {"text", "textbox", "label", "icon", "pill", "image"},
    "pill": {"text", "textbox", "label", "icon", "image"},
    "track": {"bar"},
}

DECORATIVE_CONTRAST_EXEMPT_ROLES: frozenset[str] = frozenset(
    {"arrow", "divider", "slide_number", "track", "bar", "bg", "background"}
)

_ROLE_RE = re.compile(r"^bento:([a-z0-9_-]+)(?::|$)", re.IGNORECASE)
_EMOJI_RE = re.compile(r"[\U0001F300-\U0001FAFF\u2600-\u27BF]")

_FONT_PATH_CACHE: dict[tuple[str, bool, bool], Path | None] = {}
_WIN_FONT_INDEX: dict[str, Path] | None = None
_CMAP_CACHE: dict[Path, frozenset[int]] = {}


@dataclass
class AuditReport:
    """Structured Tier 1 audit report."""

    passed: bool
    errors: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[dict[str, Any]] = field(default_factory=list)
    slide_metrics: list[dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _emu_to_in(val: int | Emu | None) -> float:
    return float(val) / EMU_PER_INCH if val is not None else 0.0


def _emu_to_pt(val: int | Emu | None, default_pt: float) -> float:
    return float(val) / EMU_PER_PT if val is not None else default_pt


def get_shape_role(shape: Any) -> str | None:
    """Extract canonical bento role from shape.name (`bento:<role>[:id]`)."""
    name = getattr(shape, "name", "") or ""
    match = _ROLE_RE.match(name.strip())
    return match.group(1).lower() if match else None


def extract_slide_archetype(slide: Any) -> str | None:
    """Extract archetype tag from slide.name or speaker notes if present."""
    slide_name = (getattr(slide, "name", "") or "").strip()
    if slide_name.lower().startswith("bento:"):
        candidate = slide_name.split(":", 1)[1].strip()
        if candidate:
            return candidate
    if slide_name in CANONICAL_ARCHETYPES:
        return slide_name
    try:
        if slide.has_notes_slide:
            notes_text = slide.notes_slide.notes_text_frame.text or ""
            m = re.search(r"\[bento:archetype=([a-z0-9_]+)\]", notes_text)
            if m:
                return m.group(1)
    except Exception:
        pass
    return None


def _rgb_to_hex(rgb: Any) -> str:
    return f"#{str(rgb).upper()}"


def _relative_luminance(hex_color: str) -> float:
    cleaned = hex_color.lstrip("#")
    r, g, b = (int(cleaned[i : i + 2], 16) / 255.0 for i in (0, 2, 4))
    lin = [c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4 for c in (r, g, b)]
    return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]


def contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    """Compute WCAG 2.1 contrast ratio between two `#RRGGBB` colors."""
    l1 = _relative_luminance(fg_hex)
    l2 = _relative_luminance(bg_hex)
    lighter, darker = max(l1, l2), min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)


def _index_windows_fonts() -> dict[str, Path]:
    global _WIN_FONT_INDEX
    if _WIN_FONT_INDEX is not None:
        return _WIN_FONT_INDEX
    mapping: dict[str, Path] = {}
    if sys.platform == "win32":
        import winreg

        roots = (
            (winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
        )
        for hive, subkey in roots:
            try:
                with winreg.OpenKey(hive, subkey) as key:
                    idx = 0
                    while True:
                        try:
                            name, val, _ = winreg.EnumValue(key, idx)
                            idx += 1
                            p = Path(val)
                            if not p.is_absolute():
                                p = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / p
                            if p.exists():
                                mapping[name.lower()] = p
                        except OSError:
                            break
            except OSError:
                pass
    _WIN_FONT_INDEX = mapping
    return mapping


def resolve_font_path(font_name: str, bold: bool = False, italic: bool = False) -> Path | None:
    """Locate a local TTF/TTC file for the given font family and style."""
    key = (font_name.strip().lower(), bold, italic)
    if key in _FONT_PATH_CACHE:
        return _FONT_PATH_CACHE[key]

    fam = key[0]
    found: Path | None = None

    if sys.platform == "win32":
        idx = _index_windows_fonts()
        candidates: list[str] = []
        if bold and italic:
            candidates.append(f"{fam} bold italic")
        elif bold:
            candidates.append(f"{fam} bold")
        elif italic:
            candidates.append(f"{fam} italic")
        candidates.append(fam)

        for cand in candidates:
            for reg_name, path in idx.items():
                clean_reg = reg_name.replace(" (truetype)", "").replace(" (opentype)", "").strip()
                if clean_reg == cand or clean_reg.startswith(cand + " &") or clean_reg == f"{cand} regular":
                    found = path
                    break
            if found:
                break
        if not found:
            for cand in candidates:
                for reg_name, path in idx.items():
                    if reg_name.startswith(cand):
                        found = path
                        break
                if found:
                    break

    if not found:
        direct_files = {
            ("segoe ui", False, False): ["segoeui.ttf"],
            ("segoe ui", True, False): ["segoeuib.ttf", "segoeui.ttf"],
            ("arial", False, False): ["arial.ttf", "LiberationSans-Regular.ttf", "DejaVuSans.ttf"],
            ("arial", True, False): ["arialbd.ttf", "LiberationSans-Bold.ttf", "DejaVuSans-Bold.ttf"],
            ("noto sans", False, False): ["NotoSans-Regular.ttf"],
            ("noto sans", True, False): ["NotoSans-Bold.ttf", "NotoSans-Regular.ttf"],
            ("calibri", False, False): ["calibri.ttf"],
            ("calibri", True, False): ["calibrib.ttf", "calibri.ttf"],
        }
        search_dirs = [
            Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts",
            Path("/usr/share/fonts"),
            Path("/System/Library/Fonts"),
            Path("/Library/Fonts"),
        ]
        fnames = direct_files.get((fam, bold, italic), direct_files.get((fam, False, False), []))
        for d in search_dirs:
            if not d.exists():
                continue
            for fn in fnames:
                direct = d / fn
                if direct.exists():
                    found = direct
                    break
            if found:
                break

    _FONT_PATH_CACHE[key] = found
    return found


def read_cmap_codepoints(font_path: Path) -> frozenset[int]:
    """Read supported Unicode codepoints from a TTF or TTC `cmap` table."""
    if font_path in _CMAP_CACHE:
        return _CMAP_CACHE[font_path]

    data = font_path.read_bytes()
    offsets = (
        [struct.unpack_from(">I", data, 12 + 4 * i)[0] for i in range(struct.unpack_from(">I", data, 8)[0])]
        if data[:4] == b"ttcf"
        else [0]
    )

    cps: set[int] = set()
    for sfnt_off in offsets:
        if sfnt_off + 12 > len(data):
            continue
        num_tables = struct.unpack_from(">H", data, sfnt_off + 4)[0]
        cmap_off = None
        for i in range(num_tables):
            rec_off = sfnt_off + 12 + i * 16
            if data[rec_off : rec_off + 4] == b"cmap":
                cmap_off = struct.unpack_from(">I", data, rec_off + 8)[0]
                break
        if cmap_off is None:
            continue
        num_sub = struct.unpack_from(">H", data, cmap_off + 2)[0]
        for i in range(num_sub):
            p_id, e_id, sub_rel = struct.unpack_from(">HHI", data, cmap_off + 4 + i * 8)
            sub_off = cmap_off + sub_rel
            if sub_off + 4 > len(data):
                continue
            fmt = struct.unpack_from(">H", data, sub_off)[0]
            if fmt == 4 and ((p_id == 3 and e_id in (1, 10)) or p_id == 0):
                seg_count = struct.unpack_from(">H", data, sub_off + 6)[0] // 2
                end_codes = struct.unpack_from(f">{seg_count}H", data, sub_off + 14)
                start_codes = struct.unpack_from(f">{seg_count}H", data, sub_off + 16 + 2 * seg_count)
                id_deltas = struct.unpack_from(f">{seg_count}h", data, sub_off + 16 + 4 * seg_count)
                id_range_offs = struct.unpack_from(f">{seg_count}H", data, sub_off + 16 + 6 * seg_count)
                for s_idx in range(seg_count):
                    sc, ec = start_codes[s_idx], end_codes[s_idx]
                    if sc == 0xFFFF:
                        continue
                    delta = id_deltas[s_idx]
                    iro = id_range_offs[s_idx]
                    for cp in range(sc, ec + 1):
                        if iro == 0:
                            gid = (cp + delta) & 0xFFFF
                        else:
                            pos = sub_off + 16 + 6 * seg_count + 2 * s_idx + iro + 2 * (cp - sc)
                            if pos + 2 > len(data):
                                continue
                            gid = struct.unpack_from(">H", data, pos)[0]
                            if gid != 0:
                                gid = (gid + delta) & 0xFFFF
                        if gid != 0:
                            cps.add(cp)
            elif fmt == 12 and ((p_id == 3 and e_id == 10) or p_id == 0):
                n_groups = struct.unpack_from(">I", data, sub_off + 12)[0]
                for g in range(n_groups):
                    sc, ec, sgid = struct.unpack_from(">III", data, sub_off + 16 + g * 12)
                    if sgid != 0 or ec >= sc:
                        cps.update(range(sc, ec + 1))
        if cps:
            break

    frozen = frozenset(cps)
    _CMAP_CACHE[font_path] = frozen
    return frozen


def check_font_vietnamese_coverage(font_name: str, sample_text: str | None = None) -> tuple[bool, list[str], str | None]:
    """Check whether `font_name` covers Vietnamese diacritics without missing glyphs."""
    fam = font_name.strip().lower()
    if fam in FORBIDDEN_VIETNAMESE_FONTS:
        # Still read exact missing chars if installed so diagnostics are concrete.
        path = resolve_font_path(font_name)
        if path is not None:
            cps = read_cmap_codepoints(path)
            target = sample_text if sample_text is not None else VIETNAMESE_DIACRITICS
            missing = sorted({ch for ch in target if ord(ch) > 127 and ord(ch) not in cps})
            if not missing:
                missing = ["ỷ"] if fam == "bahnschrift" else ["Ơ", "Ư", "Ạ"]
            return False, missing, str(path)
        return False, ["Ơ", "Ư", "Ạ"], None

    path = resolve_font_path(font_name)
    if path is None:
        if fam in SAFE_CROSSPLATFORM_FONTS:
            return True, [], None
        return False, [], None

    cps = read_cmap_codepoints(path)
    target = sample_text if sample_text is not None else VIETNAMESE_DIACRITICS
    missing = sorted({ch for ch in target if ord(ch) > 127 and ord(ch) not in cps})
    return len(missing) == 0, missing, str(path)


def _get_pillow_font(font_name: str, size_pt: float, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    size_px = max(6, round(size_pt))
    candidates = [
        resolve_font_path(font_name, bold=bold),
        resolve_font_path("Segoe UI", bold=bold),
        resolve_font_path("Arial", bold=bold),
    ]
    for path in candidates:
        if path is not None and path.exists():
            try:
                return ImageFont.truetype(str(path), size=size_px)
            except OSError:
                continue
    for fallback_name in ("segoeui.ttf", "arial.ttf", "DejaVuSans.ttf"):
        try:
            return ImageFont.truetype(fallback_name, size=size_px)
        except OSError:
            continue
    return ImageFont.load_default()


def _text_width_pt(text: str, font_name: str, size_pt: float, bold: bool = False) -> float:
    if not text:
        return 0.0
    font = _get_pillow_font(font_name, size_pt, bold=bold)
    if hasattr(font, "getlength"):
        return float(font.getlength(text))
    bbox = font.getbbox(text)
    return float(bbox[2] - bbox[0])


def _text_ink_height_pt(text: str, font_name: str, size_pt: float, bold: bool = False) -> float:
    font = _get_pillow_font(font_name, size_pt, bold=bold)
    bbox = font.getbbox(text or "Hg")
    return float(bbox[3] - bbox[1])


def _extract_run_style(run: Any, para: Any, default_font: str) -> tuple[str, float, bool, str | None]:
    r_font = run.font
    p_font = para.font
    fname = r_font.name or p_font.name or default_font
    fsize = _emu_to_pt(r_font.size or p_font.size, 13.0)
    is_bold = bool(r_font.bold if r_font.bold is not None else p_font.bold)
    fg_hex: str | None = None
    for color_obj in (r_font.color, p_font.color):
        try:
            if color_obj and color_obj.type == MSO_COLOR_TYPE.RGB and color_obj.rgb is not None:
                fg_hex = _rgb_to_hex(color_obj.rgb)
                break
        except Exception:
            continue
    return fname, fsize, is_bold, fg_hex


def _measure_text_frame(
    text_frame: Any,
    box_w_pt: float,
    box_h_pt: float,
    default_font: str = "Segoe UI",
) -> dict[str, Any]:
    """Measure wrapped lines, required height, and widest unbreakable segment via Pillow."""
    m_left = _emu_to_pt(text_frame.margin_left, 7.2)
    m_right = _emu_to_pt(text_frame.margin_right, 7.2)
    m_top = _emu_to_pt(text_frame.margin_top, 3.6)
    m_bottom = _emu_to_pt(text_frame.margin_bottom, 3.6)

    avail_w = max(8.0, box_w_pt - m_left - m_right)
    avail_h = max(6.0, box_h_pt - m_top - m_bottom)
    word_wrap = text_frame.word_wrap is not False

    total_lines = 0
    total_h = 0.0
    max_single_line_w = 0.0
    max_unbroken_token_w = 0.0
    first_line_ink_h = 0.0

    for para_idx, para in enumerate(text_frame.paragraphs):
        raw_text = para.text or ""
        if not raw_text.strip():
            if len(text_frame.paragraphs) > 1 and para_idx < len(text_frame.paragraphs) - 1:
                total_h += 6.0
            continue

        runs = list(para.runs)
        if not runs:
            # Synthesize uniform token metrics from paragraph text
            fname = para.font.name or default_font
            fsize = _emu_to_pt(para.font.size, 13.0)
            is_bold = bool(para.font.bold)
            segments = [(raw_text, fname, fsize, is_bold)]
        else:
            segments = []
            for r in runs:
                fname, fsize, is_bold, _ = _extract_run_style(r, para, default_font)
                segments.append((r.text or "", fname, fsize, is_bold))

        ls = para.line_spacing
        if isinstance(ls, float | int) and 0.6 <= float(ls) <= 3.0:
            ls_factor = float(ls)
        elif ls is not None:
            ls_factor = max(1.0, _emu_to_pt(ls, 15.0) / max(1.0, max(s[2] for s in segments)))
        else:
            ls_factor = 1.18

        sp_before = _emu_to_pt(para.space_before, 0.0)
        sp_after = _emu_to_pt(para.space_after, 0.0)
        total_h += sp_before

        # Split segments into explicit lines (`\n`) then word-wrap
        explicit_lines: list[list[tuple[str, str, float, bool]]] = [[]]
        for seg_txt, fname, fsize, is_bold in segments:
            parts = seg_txt.split("\n")
            for p_i, part in enumerate(parts):
                if p_i > 0:
                    explicit_lines.append([])
                if part:
                    explicit_lines[-1].append((part, fname, fsize, is_bold))

        for line_segs in explicit_lines:
            if not line_segs:
                total_lines += 1
                total_h += 13.0 * ls_factor * 1.15
                continue

            full_line_text = "".join(s[0] for s in line_segs)
            rep_fname, rep_fsize, rep_bold = max(
                ((s[1], s[2], s[3]) for s in line_segs), key=lambda x: x[1]
            )
            full_w = sum(_text_width_pt(s[0], s[1], s[2], s[3]) for s in line_segs)
            max_single_line_w = max(max_single_line_w, full_w)

            if not word_wrap:
                total_lines += 1
                ink_h = _text_ink_height_pt(full_line_text, rep_fname, rep_fsize, rep_bold)
                if total_lines == 1:
                    first_line_ink_h = ink_h
                    total_h += max(ink_h, rep_fsize * 1.12)
                else:
                    total_h += rep_fsize * ls_factor * 1.24
                continue

            # Word-wrap token stream across segments
            tokens: list[tuple[str, str, float, bool]] = []
            for seg_txt, fname, fsize, is_bold in line_segs:
                for tok in re.findall(r"\S+\s*|\s+", seg_txt):
                    tokens.append((tok, fname, fsize, is_bold))

            cur_w = 0.0
            cur_max_pt = rep_fsize
            cur_line_str = ""
            lines_in_para = 0
            for tok, fname, fsize, is_bold in tokens:
                tok_w = _text_width_pt(tok, fname, fsize, is_bold)
                stripped_w = _text_width_pt(tok.strip(), fname, fsize, is_bold)
                max_unbroken_token_w = max(max_unbroken_token_w, stripped_w)

                if cur_line_str and cur_w + stripped_w > avail_w + 1.5 and tok.strip():
                    lines_in_para += 1
                    total_lines += 1
                    if total_lines == 1:
                        ink_h = _text_ink_height_pt(cur_line_str, fname, cur_max_pt, is_bold)
                        first_line_ink_h = ink_h
                        total_h += max(ink_h, cur_max_pt * 1.12)
                    else:
                        total_h += cur_max_pt * ls_factor * 1.24
                    cur_w = tok_w
                    cur_max_pt = fsize
                    cur_line_str = tok
                else:
                    cur_w += tok_w
                    cur_max_pt = max(cur_max_pt, fsize)
                    cur_line_str += tok

            if cur_line_str or lines_in_para == 0:
                total_lines += 1
                if total_lines == 1:
                    ink_h = _text_ink_height_pt(cur_line_str or full_line_text, rep_fname, cur_max_pt, rep_bold)
                    first_line_ink_h = ink_h
                    total_h += max(ink_h, cur_max_pt * 1.12)
                else:
                    total_h += cur_max_pt * ls_factor * 1.24

        total_h += sp_after

    overflow = False
    reason = ""
    if not word_wrap and max_single_line_w > avail_w + 5.0:
        overflow = True
        reason = f"horizontal nowrap overflow ({max_single_line_w:.1f}pt > {avail_w:.1f}pt)"
    elif word_wrap and max_unbroken_token_w > avail_w * 1.12 + 4.0:
        overflow = True
        reason = f"single token wider than container ({max_unbroken_token_w:.1f}pt > {avail_w:.1f}pt)"
    elif total_lines == 1:
        if first_line_ink_h > box_h_pt + 2.5:
            overflow = True
            reason = f"single line taller than box ({first_line_ink_h:.1f}pt > {box_h_pt:.1f}pt)"
    elif total_lines >= 2 and total_h > avail_h * 1.10 + 3.0:
        overflow = True
        reason = f"wrapped text height overflow ({total_h:.1f}pt > {avail_h:.1f}pt across {total_lines} lines)"

    return {
        "overflow": overflow,
        "reason": reason,
        "lines": total_lines,
        "needed_h_pt": round(total_h, 1),
        "avail_h_pt": round(avail_h, 1),
        "max_line_w_pt": round(max_single_line_w, 1),
        "avail_w_pt": round(avail_w, 1),
    }


def _solid_fill_hex(fill_obj: Any) -> str | None:
    try:
        if fill_obj and fill_obj.type == MSO_FILL.SOLID and fill_obj.fore_color.rgb is not None:
            return _rgb_to_hex(fill_obj.fore_color.rgb)
    except Exception:
        pass
    return None


def _slide_bg_hex(slide: Any) -> str:
    try:
        bg_hex = _solid_fill_hex(slide.background.fill)
        if bg_hex:
            return bg_hex
    except Exception:
        pass
    return "#FFFFFF"


def _resolve_background_for_box(
    box: tuple[float, float, float, float],
    idx: int,
    shapes_meta: list[dict[str, Any]],
    slide_bg: str,
) -> str:
    cx = (box[0] + box[2]) / 2.0
    cy = (box[1] + box[3]) / 2.0
    for j in range(idx - 1, -1, -1):
        cand = shapes_meta[j]
        b = cand["box"]
        if cand["fill_hex"] and b[0] - 0.03 <= cx <= b[2] + 0.03 and b[1] - 0.03 <= cy <= b[3] + 0.03:
            return cand["fill_hex"]
    return slide_bg


def _is_contained(inner: tuple[float, float, float, float], outer: tuple[float, float, float, float], tol: float = 0.025) -> bool:
    return (
        inner[0] >= outer[0] - tol
        and inner[1] >= outer[1] - tol
        and inner[2] <= outer[2] + tol
        and inner[3] <= outer[3] + tol
    )


def _intersection(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> tuple[float, float, float, float] | None:
    ix1 = max(a[0], b[0])
    iy1 = max(a[1], b[1])
    ix2 = min(a[2], b[2])
    iy2 = min(a[3], b[3])
    if ix2 - ix1 > 0.02 and iy2 - iy1 > 0.02:
        return (ix1, iy1, ix2, iy2)
    return None


def _is_permitted_parent_child(
    parent_meta: dict[str, Any],
    child_meta: dict[str, Any],
) -> bool:
    p_role = parent_meta["role"]
    c_role = child_meta["role"]
    p_box = parent_meta["box"]
    c_box = child_meta["box"]

    if not _is_contained(c_box, p_box):
        return False

    if p_role is not None:
        allowed = ALLOWED_CHILDREN.get(p_role)
        if not allowed:
            return False
        if "*" not in allowed and c_role is not None and c_role not in allowed:
            return False
        p_tbox = parent_meta.get("text_box")
        return not (p_tbox is not None and _intersection(p_tbox, c_box) is not None)

    # Untagged fallback: allow only if parent has no text/picture/table and strictly encloses child
    return not parent_meta["has_text"] and not parent_meta["is_table"] and not parent_meta["is_picture"]


def audit_presentation(
    pptx_path: Path | str,
    expected_archetypes: list[str] | None = None,
    expected_font: str | None = None,
    strict: bool = False,
) -> AuditReport:
    """Run all Tier 1 structural, overlap, text-fit, contrast, glyph, and diversity checks."""
    path = Path(pptx_path)
    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    slide_metrics: list[dict[str, Any]] = []

    if not path.exists():
        errors.append({"slide": 0, "code": "file_missing", "message": f"PPTX not found: {path}"})
        return AuditReport(passed=False, errors=errors, warnings=warnings, slide_metrics=slide_metrics)

    prs = Presentation(str(path))
    slide_w = _emu_to_in(prs.slide_width)
    slide_h = _emu_to_in(prs.slide_height)

    if abs(slide_w - SLIDE_W_IN) > 0.02 or abs(slide_h - SLIDE_H_IN) > 0.02:
        errors.append(
            {
                "slide": 0,
                "code": "canvas_size",
                "message": f"Expected {SLIDE_W_IN:.3f}\" x {SLIDE_H_IN:.3f}\", got {slide_w:.3f}\" x {slide_h:.3f}\"",
            }
        )

    bound_w = min(SLIDE_W_IN, slide_w)
    bound_h = min(SLIDE_H_IN, slide_h)
    detected_archetypes: list[str | None] = []
    default_font = expected_font or "Segoe UI"

    for s_idx, slide in enumerate(prs.slides, start=1):
        slide_bg = _slide_bg_hex(slide)
        arch = (
            expected_archetypes[s_idx - 1]
            if expected_archetypes and s_idx - 1 < len(expected_archetypes)
            else extract_slide_archetype(slide)
        )
        detected_archetypes.append(arch)

        shapes_meta: list[dict[str, Any]] = []
        slide_chars: list[str] = []
        slide_fonts: set[str] = set()
        word_total = 0

        for sh_idx, shape in enumerate(slide.shapes):
            left = _emu_to_in(shape.left)
            top = _emu_to_in(shape.top)
            w = _emu_to_in(shape.width)
            h = _emu_to_in(shape.height)
            right = left + w
            bottom = top + h
            box = (left, top, right, bottom)
            role = get_shape_role(shape)
            fill_hex = _solid_fill_hex(getattr(shape, "fill", None))
            is_full_bleed = w >= bound_w - 0.1 and h >= bound_h - 0.1

            txt_preview = shape.text_frame.text.strip() if shape.has_text_frame else ""
            is_subtle_slide_num = (
                role == "slide_number"
                or (role == "chrome" and top >= 7.00 and left >= 11.00 and h <= 0.35 and txt_preview.isdigit())
            )

            # 1. Off-slide bounds check
            if left < -0.01 or top < -0.01 or right > bound_w + 0.01 or bottom > bound_h + 0.01:
                errors.append(
                    {
                        "slide": s_idx,
                        "code": "off_slide",
                        "shape": shape.name,
                        "role": role,
                        "message": f"Shape '{shape.name}' exceeds canvas bounds ({left:.2f}, {top:.2f}, {right:.2f}, {bottom:.2f})",
                    }
                )
            elif not is_full_bleed and not is_subtle_slide_num and (
                left < 0.50 or right > bound_w - 0.50 or top < 0.35 or bottom > bound_h - 0.32
            ):
                warnings.append(
                    {
                        "slide": s_idx,
                        "code": "safe_margin",
                        "shape": shape.name,
                        "role": role,
                        "message": f"Shape '{shape.name}' enters outer margin ({left:.2f}, {top:.2f}, {right:.2f}, {bottom:.2f})",
                    }
                )

            has_text = bool(shape.has_text_frame and shape.text_frame.text.strip())
            text_box: tuple[float, float, float, float] | None = None

            if shape.has_text_frame:
                txt = shape.text_frame.text
                if txt.strip():
                    slide_chars.append(txt)
                    word_total += len(txt.split())
                    if _EMOJI_RE.search(txt):
                        warnings.append(
                            {
                                "slide": s_idx,
                                "code": "emoji_disallowed",
                                "shape": shape.name,
                                "message": f"Emoji character detected in '{shape.name}'; use Lucide vector icons instead.",
                            }
                        )

                    # Measure text overflow
                    m_info = _measure_text_frame(shape.text_frame, w * 72.0, h * 72.0, default_font=default_font)
                    if m_info["overflow"]:
                        errors.append(
                            {
                                "slide": s_idx,
                                "code": "text_overflow",
                                "shape": shape.name,
                                "role": role,
                                "message": f"Text overflow in '{shape.name}': {m_info['reason']}",
                            }
                        )

                    # Approximate rendered text zone for parent-child text collision checks
                    tf = shape.text_frame
                    if getattr(tf, "vertical_anchor", None) in (None, MSO_ANCHOR.TOP):
                        mt = _emu_to_in(tf.margin_top) if tf.margin_top is not None else 0.05
                        ml = _emu_to_in(tf.margin_left) if tf.margin_left is not None else 0.10
                        mr = _emu_to_in(tf.margin_right) if tf.margin_right is not None else 0.10
                        text_h_in = min(h - mt, m_info["needed_h_pt"] / 72.0)
                        if top + mt < bottom:
                            text_box = (left + ml, top + mt, max(left + ml, right - mr), top + mt + text_h_in)

                    # Collect fonts & check WCAG contrast per run
                    resolved_bg = fill_hex or _resolve_background_for_box(box, sh_idx, shapes_meta, slide_bg)
                    for para in tf.paragraphs:
                        if not para.text.strip():
                            continue
                        runs = list(para.runs)
                        if not runs:
                            fname = para.font.name or default_font
                            slide_fonts.add(fname)
                            continue
                        for r in runs:
                            if not (r.text or "").strip():
                                continue
                            fname, fsize, is_bold, fg_hex = _extract_run_style(r, para, default_font)
                            slide_fonts.add(fname)
                            if fg_hex and role not in DECORATIVE_CONTRAST_EXEMPT_ROLES:
                                cr = contrast_ratio(fg_hex, resolved_bg)
                                is_large = fsize >= 18.0 or (fsize >= 14.0 and is_bold)
                                if (is_large and cr < 3.0) or (not is_large and cr < 4.0):
                                    errors.append(
                                        {
                                            "slide": s_idx,
                                            "code": "wcag_contrast",
                                            "shape": shape.name,
                                            "message": f"Low contrast {cr:.2f}:1 ({fg_hex} on {resolved_bg}) in '{shape.name}' ({fsize:.1f}pt)",
                                        }
                                    )
                                elif not is_large and cr < 4.30:
                                    warnings.append(
                                        {
                                            "slide": s_idx,
                                            "code": "wcag_contrast_borderline",
                                            "shape": shape.name,
                                            "message": f"Borderline contrast {cr:.2f}:1 ({fg_hex} on {resolved_bg}) in '{shape.name}'",
                                        }
                                    )

            # Table cell checks (overflow + contrast + glyphs)
            if shape.has_table:
                tbl = shape.table
                tbl_bg = _resolve_background_for_box(box, sh_idx, shapes_meta, slide_bg)
                for r_idx, row in enumerate(tbl.rows):
                    row_h_pt = _emu_to_pt(row.height, 36.0)
                    for c_idx, cell in enumerate(row.cells):
                        if cell.is_spanned:
                            continue
                        col_w_pt = sum(
                            _emu_to_pt(tbl.columns[c_idx + k].width, 100.0)
                            for k in range(max(1, cell.span_width))
                            if c_idx + k < len(tbl.columns)
                        )
                        span_h_pt = sum(
                            _emu_to_pt(tbl.rows[r_idx + k].height, row_h_pt)
                            for k in range(max(1, cell.span_height))
                            if r_idx + k < len(tbl.rows)
                        )
                        cell_txt = cell.text_frame.text
                        if cell_txt.strip():
                            slide_chars.append(cell_txt)
                            word_total += len(cell_txt.split())
                            c_info = _measure_text_frame(cell.text_frame, col_w_pt, span_h_pt, default_font=default_font)
                            if c_info["overflow"]:
                                errors.append(
                                    {
                                        "slide": s_idx,
                                        "code": "table_cell_overflow",
                                        "shape": shape.name,
                                        "message": f"Table cell ({r_idx},{c_idx}) overflow in '{shape.name}': {c_info['reason']}",
                                    }
                                )
                            cell_bg = _solid_fill_hex(cell.fill) or tbl_bg
                            for para in cell.text_frame.paragraphs:
                                for r in para.runs:
                                    if not (r.text or "").strip():
                                        continue
                                    fname, fsize, is_bold, fg_hex = _extract_run_style(r, para, default_font)
                                    slide_fonts.add(fname)
                                    if fg_hex:
                                        cr = contrast_ratio(fg_hex, cell_bg)
                                        is_large = fsize >= 18.0 or (fsize >= 14.0 and is_bold)
                                        if (is_large and cr < 3.0) or (not is_large and cr < 4.0):
                                            errors.append(
                                                {
                                                    "slide": s_idx,
                                                    "code": "wcag_contrast",
                                                    "shape": shape.name,
                                                    "message": f"Table cell ({r_idx},{c_idx}) low contrast {cr:.2f}:1 ({fg_hex} on {cell_bg})",
                                                }
                                            )

            shapes_meta.append(
                {
                    "idx": sh_idx,
                    "name": shape.name,
                    "role": role,
                    "box": box,
                    "fill_hex": fill_hex,
                    "has_text": has_text,
                    "text_box": text_box,
                    "is_table": bool(shape.has_table),
                    "is_picture": shape.shape_type == 13,  # MSO_SHAPE_TYPE.PICTURE
                }
            )

        # 2. Sibling overlap check (respecting bento:<role> parent-child hierarchy)
        for i in range(len(shapes_meta)):
            a = shapes_meta[i]
            for j in range(i + 1, len(shapes_meta)):
                b = shapes_meta[j]
                inter = _intersection(a["box"], b["box"])
                if inter is None:
                    continue
                if _is_permitted_parent_child(a, b):
                    continue
                # Also allow track vs bar if bar sits cleanly inside track regardless of z-order
                if {a["role"], b["role"]} == {"track", "bar"}:
                    track_m = a if a["role"] == "track" else b
                    bar_m = b if a["role"] == "track" else a
                    if _is_contained(bar_m["box"], track_m["box"]):
                        continue
                overlap_area = (inter[2] - inter[0]) * (inter[3] - inter[1])
                if overlap_area > 0.002:
                    errors.append(
                        {
                            "slide": s_idx,
                            "code": "sibling_overlap",
                            "shapes": [a["name"], b["name"]],
                            "roles": [a["role"], b["role"]],
                            "message": (
                                f"Overlap between '{a['name']}' (role={a['role']}) and "
                                f"'{b['name']}' (role={b['role']}) area={overlap_area:.3f} sq in"
                            ),
                        }
                    )

        # 3. Vietnamese glyph coverage check
        joined_text = "".join(slide_chars)
        has_vi = any(ch in VIETNAMESE_UNIQUE_SET for ch in joined_text)
        fonts_to_check = slide_fonts or {default_font}
        if expected_font:
            fonts_to_check.add(expected_font)
        if has_vi:
            for fname in sorted(fonts_to_check):
                ok, missing, font_path = check_font_vietnamese_coverage(fname)
                if not ok:
                    if missing:
                        errors.append(
                            {
                                "slide": s_idx,
                                "code": "vietnamese_glyph_missing",
                                "font": fname,
                                "missing": missing[:10],
                                "message": f"Font '{fname}' is missing {len(missing)} Vietnamese diacritics (e.g. {', '.join(missing[:5])})",
                            }
                        )
                    else:
                        warnings.append(
                            {
                                "slide": s_idx,
                                "code": "font_not_installed",
                                "font": fname,
                                "message": f"Custom font '{fname}' not found locally; verify Vietnamese coverage on target host.",
                            }
                        )

        slide_metrics.append(
            {
                "slide": s_idx,
                "archetype": arch,
                "shape_count": len(shapes_meta),
                "word_count": word_total,
                "fonts": sorted(fonts_to_check),
                "has_vietnamese": has_vi,
            }
        )

    # 4. Consecutive layout repeat check
    for idx in range(1, len(detected_archetypes)):
        prev_arch = detected_archetypes[idx - 1]
        cur_arch = detected_archetypes[idx]
        if prev_arch and cur_arch and prev_arch == cur_arch:
            errors.append(
                {
                    "slide": idx + 1,
                    "code": "consecutive_layout_repeat",
                    "archetype": cur_arch,
                    "message": f"Slides {idx} and {idx + 1} repeat consecutive archetype '{cur_arch}'",
                }
            )

    passed = len(errors) == 0 and (not strict or len(warnings) == 0)
    return AuditReport(passed=passed, errors=errors, warnings=warnings, slide_metrics=slide_metrics)


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Tier 1 structural and visual-contract QA audit for bento-slides PPTX decks.")
    parser.add_argument("pptx", type=Path, help="Path to generated .pptx file")
    parser.add_argument("--expected-archetypes", type=str, default=None, help="Comma-separated expected slide archetype IDs")
    parser.add_argument("--font", type=str, default=None, help="Expected primary font family (default: Segoe UI)")
    parser.add_argument("--strict", action="store_true", help="Treat warnings as failures")
    parser.add_argument("--json", action="store_true", help="Print structured JSON output")
    return parser


def _ensure_utf8_stdout() -> None:
    """Force UTF-8 CLI output so non-ASCII archetypes/messages never crash a cp1252 console."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            reconfigure(encoding="utf-8", errors="backslashreplace")


def main(argv: list[str] | None = None) -> int:
    _ensure_utf8_stdout()
    args = _build_parser().parse_args(argv)
    exp = [a.strip() for a in args.expected_archetypes.split(",") if a.strip()] if args.expected_archetypes else None
    report = audit_presentation(args.pptx, expected_archetypes=exp, expected_font=args.font, strict=args.strict)

    if args.json:
        print(json.dumps(report.to_dict(), ensure_ascii=False, indent=2))
    else:
        status = "PASS" if report.passed else "FAIL"
        print(f"QA Audit [{status}] {args.pptx}: {len(report.slide_metrics)} slides, {len(report.errors)} errors, {len(report.warnings)} warnings")
        for err in report.errors:
            print(f"  ERROR [Slide {err.get('slide')}] ({err.get('code')}): {err.get('message')}")
        for warn in report.warnings:
            print(f"  WARN  [Slide {warn.get('slide')}] ({warn.get('code')}): {warn.get('message')}")

    return 0 if report.passed else 1


if __name__ == "__main__":
    raise SystemExit(main())

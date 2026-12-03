"""Design tokens, semantic accent pairs, WCAG contrast, and Vietnamese font validation."""

from __future__ import annotations

import os
import platform
import struct
from collections.abc import Iterator
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from PIL import ImageFont
from pptx.dml.color import RGBColor

# ---------------------------------------------------------------------------
# Canvas & Layout Geometry Constants (inches on 16:9 13.333" x 7.500" slide)
# ---------------------------------------------------------------------------

SLIDE_W_IN: float = 13.333
SLIDE_H_IN: float = 7.500

MARGIN_X: float = 0.667
CONTENT_W: float = 12.000
COVER_MARGIN_X: float = 0.750
COVER_CONTENT_W: float = 11.833

HEADER_BREADCRUMB_Y: float = 0.48
HEADER_TITLE_Y: float = 0.74
BODY_TOP_Y: float = 1.38
BODY_BOTTOM_Y: float = 7.05
DEFAULT_GUTTER: float = 0.300

# Physical Corner Radius Scale (inches)
RADIUS_LARGE: float = 0.165
RADIUS_MEDIUM: float = 0.130
RADIUS_PILL: float = 0.095
RADIUS_BAR_SLIM: float = 0.070
RADIUS_STACKED_TOP: float = 0.070
RADIUS_PHOTO: float = 0.130


# ---------------------------------------------------------------------------
# Hex & Color Helpers
# ---------------------------------------------------------------------------


def normalize_hex(hex_str: str) -> str:
    """Normalize a hex color string to uppercase ``#RRGGBB``."""
    raw = str(hex_str).strip().lstrip("#").upper()
    if len(raw) == 3:
        raw = "".join(ch * 2 for ch in raw)
    if len(raw) != 6 or any(ch not in "0123456789ABCDEF" for ch in raw):
        raise ValueError(f"Invalid hex color: {hex_str!r}")
    return f"#{raw}"


def hex_bare(hex_str: str) -> str:
    """Return uppercase ``RRGGBB`` without leading ``#`` for DrawingML attributes."""
    return normalize_hex(hex_str)[1:]


def rgb(hex_str: str) -> RGBColor:
    """Convert ``#RRGGBB`` or ``RRGGBB`` into a ``python-pptx`` ``RGBColor``."""
    bare = hex_bare(hex_str)
    return RGBColor(int(bare[0:2], 16), int(bare[2:4], 16), int(bare[4:6], 16))


def _hex_to_tuple(hex_str: str) -> tuple[int, int, int]:
    bare = hex_bare(hex_str)
    return int(bare[0:2], 16), int(bare[2:4], 16), int(bare[4:6], 16)


def _relative_luminance(rgb_tuple: tuple[int, int, int]) -> float:
    def _linearize(channel: int) -> float:
        s = channel / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    r, g, b = rgb_tuple
    return 0.2126 * _linearize(r) + 0.7152 * _linearize(g) + 0.0722 * _linearize(b)


def contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    """Compute WCAG 2.1 contrast ratio between foreground and background hex colors."""
    l1 = _relative_luminance(_hex_to_tuple(fg_hex))
    l2 = _relative_luminance(_hex_to_tuple(bg_hex))
    lighter, darker = max(l1, l2), min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)


# ---------------------------------------------------------------------------
# Surface & Typography Palette
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Palette:
    """Immutable design-token palette supporting both attribute and dict access."""

    CANVAS_ICE: str = "#F6FAFD"
    SURFACE_WHITE: str = "#FFFFFF"
    SURFACE_NAVY: str = "#1B2A4B"
    SURFACE_NAVY_CARD: str = "#24365E"
    TRACK_GRAY: str = "#F1F4F9"
    ZEBRA_GRAY: str = "#F9FAFC"
    BORDER_HAIRLINE: str = "#E2E8F0"
    BORDER_WHITE_CARD: str = "#E8EFF7"
    BORDER_NAVY_CARD: str = "#334876"
    BORDER_COVER_DIVIDER: str = "#2E416B"
    BORDER_WARM_DIVIDER: str = "#F3D9B1"
    ARROW_MUTED: str = "#94A3B8"
    AXIS_BASELINE: str = "#CBD5E1"
    INK_DARK: str = "#1E293B"
    INK_BODY: str = "#334155"
    INK_MUTED: str = "#64748B"
    INK_ON_DARK_HERO: str = "#F9FAFC"
    INK_ON_DARK_BLUE: str = "#A4D8FF"
    INK_ON_DARK_GOLD: str = "#FFD5A0"
    INK_ON_DARK_MINT: str = "#A8F2BF"
    INK_ON_DARK_BODY: str = "#CBD5E1"
    INK_ON_DARK_DATE: str = "#C6D8F0"
    INK_ON_DARK_CLOSING: str = "#B8CEE8"

    def __getitem__(self, key: str) -> str:
        if key in self.__dataclass_fields__:
            return getattr(self, key)
        raise KeyError(key)

    def get(self, key: str, default: str | None = None) -> str | None:
        return getattr(self, key, default) if key in self.__dataclass_fields__ else default

    def __contains__(self, key: object) -> bool:
        return isinstance(key, str) and key in self.__dataclass_fields__

    def keys(self) -> tuple[str, ...]:
        return tuple(self.__dataclass_fields__.keys())

    def values(self) -> tuple[str, ...]:
        return tuple(getattr(self, k) for k in self.__dataclass_fields__)

    def items(self) -> tuple[tuple[str, str], ...]:
        return tuple((k, getattr(self, k)) for k in self.__dataclass_fields__)

    def __iter__(self) -> Iterator[str]:
        return iter(self.__dataclass_fields__)


PALETTE = Palette()


# ---------------------------------------------------------------------------
# Semantic Pastel + Deep Accent + Chart Fill Pairs
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class SemanticPair:
    """Paired pastel card tint, deep foreground accent, and vivid chart fills."""

    name: str
    bg_hex: str
    fg_hex: str
    bar_hex: str
    bar_alt_hex: str


_BLUE = SemanticPair("blue", "#E7F5FE", "#1169B8", "#74C0FC", "#4DABF7")
_GREEN = SemanticPair("green", "#EBFBEE", "#1B7A3B", "#8CE99A", "#69DB7C")
_PEACH = SemanticPair("peach", "#FFF4E6", "#C9440D", "#FFA94D", "#FFC078")
_LAVENDER = SemanticPair("lavender", "#F3F1FF", "#5F3DC4", "#B197FC", "#9775FA")
_CORAL = SemanticPair("coral", "#FFE2E4", "#C92A2A", "#FF8787", "#FA5252")
_SLATE = SemanticPair("slate", "#F1F4F9", "#64748B", "#94A3BA", "#CBD5E1")

CANONICAL_SEMANTIC_NAMES: tuple[str, ...] = (
    "blue",
    "green",
    "peach",
    "lavender",
    "coral",
    "slate",
)

SEMANTIC_PAIRS: dict[str, SemanticPair] = {
    "blue": _BLUE,
    "green": _GREEN,
    "peach": _PEACH,
    "amber": _PEACH,
    "orange": _PEACH,
    "lavender": _LAVENDER,
    "purple": _LAVENDER,
    "violet": _LAVENDER,
    "coral": _CORAL,
    "red": _CORAL,
    "slate": _SLATE,
    "neutral": _SLATE,
}

_EXTRA_SEMANTIC_ALIASES: dict[str, SemanticPair] = {
    "ocean": _BLUE,
    "sky": _BLUE,
    "mint": _GREEN,
    "emerald": _GREEN,
    "warm": _PEACH,
    "gold": _PEACH,
    "indigo": _LAVENDER,
    "rose": _CORAL,
    "alert": _CORAL,
    "gray": _SLATE,
    "grey": _SLATE,
}

DEFAULT_SECTION_ORDER: list[str] = ["blue", "green", "peach", "lavender", "green"]


@dataclass
class ThemeConfig:
    """Deck-wide typography, section accent cycle, and footer chrome settings."""

    heading_font: str = "Segoe UI"
    body_font: str = "Segoe UI"
    section_colors: list[str] = field(default_factory=lambda: list(DEFAULT_SECTION_ORDER))
    show_slide_numbers: bool = False

    @classmethod
    def from_dict(cls, data: dict[str, Any] | None) -> ThemeConfig:
        """Build ``ThemeConfig`` from YAML/JSON deck theme dictionary."""
        if not data:
            return cls()
        default_font = data.get("font_family") or "Segoe UI"
        heading = str(data.get("heading_font") or default_font)
        body = str(data.get("body_font") or default_font)
        colors_raw = data.get("section_colors")
        if isinstance(colors_raw, (list, tuple)) and colors_raw:
            colors = [str(c) for c in colors_raw]
        else:
            colors = list(DEFAULT_SECTION_ORDER)
        show_nums = bool(data.get("show_slide_numbers", False))
        return cls(
            heading_font=heading,
            body_font=body,
            section_colors=colors,
            show_slide_numbers=show_nums,
        )


def resolve_semantic(name_or_index: str | int) -> SemanticPair:
    """Resolve a semantic color name, alias, or 0-based index into a ``SemanticPair``."""
    if isinstance(name_or_index, bool):
        raise TypeError("Semantic key cannot be bool")
    if isinstance(name_or_index, int):
        key = DEFAULT_SECTION_ORDER[name_or_index % len(DEFAULT_SECTION_ORDER)]
        return SEMANTIC_PAIRS[key]
    cleaned = str(name_or_index).strip().lower()
    if cleaned in SEMANTIC_PAIRS:
        return SEMANTIC_PAIRS[cleaned]
    if cleaned in _EXTRA_SEMANTIC_ALIASES:
        return _EXTRA_SEMANTIC_ALIASES[cleaned]
    if cleaned.isdigit():
        idx = int(cleaned)
        if idx >= 1:
            return resolve_semantic(DEFAULT_SECTION_ORDER[(idx - 1) % len(DEFAULT_SECTION_ORDER)])
        return _BLUE
    return _SLATE


def section_pair(section_num: int, theme: ThemeConfig | None = None) -> SemanticPair:
    """Return the paired semantic palette for a 1-based section index."""
    order = theme.section_colors if (theme and theme.section_colors) else DEFAULT_SECTION_ORDER
    idx = (max(1, int(section_num)) - 1) % len(order)
    return resolve_semantic(order[idx])


# ---------------------------------------------------------------------------
# Vietnamese Font Glyph Coverage Validator
# ---------------------------------------------------------------------------

VIETNAMESE_DIACRITICS: str = (
    "ÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚÝàáâãèéêìíòóôõùúý"
    "ĂăĐđĨĩŨũƠơƯư"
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

_WINDOWS_WELL_KNOWN_FONTS: dict[str, tuple[str, ...]] = {
    "segoe ui": ("segoeui.ttf", "Seguivar.ttf"),
    "segoe ui semibold": ("seguisb.ttf", "segoeui.ttf"),
    "segoe ui bold": ("segoeuib.ttf", "segoeui.ttf"),
    "arial": ("arial.ttf",),
    "calibri": ("calibri.ttf",),
    "tahoma": ("tahoma.ttf",),
    "verdana": ("verdana.ttf",),
    "corbel": ("corbel.ttf",),
    "candara": ("candara.ttf",),
    "bahnschrift": ("bahnschrift.ttf",),
    "century gothic": ("GOTHIC.TTF", "gothic.ttf"),
    "georgia": ("georgia.ttf",),
    "trebuchet ms": ("trebuc.ttf",),
    "franklin gothic medium": ("framd.ttf",),
    "noto sans": ("NotoSans-Regular.ttf", "NotoSans[wdth,wght].ttf"),
    "dejavu sans": ("DejaVuSans.ttf",),
    "liberation sans": ("LiberationSans-Regular.ttf",),
}


@dataclass(frozen=True)
class FontCheckResult:
    """Result of checking a font file's Vietnamese diacritic ``cmap`` coverage."""

    font_name: str
    resolved_path: str | None
    found: bool
    passed: bool
    missing_chars: list[str]
    missing_count: int
    message: str

    def __bool__(self) -> bool:
        return self.passed


def _system_font_dirs() -> list[Path]:
    dirs: list[Path] = []
    sys_name = platform.system()
    if sys_name == "Windows":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        dirs.append(Path(windir) / "Fonts")
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            dirs.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
    elif sys_name == "Darwin":
        dirs.extend(
            [
                Path("/System/Library/Fonts"),
                Path("/Library/Fonts"),
                Path.home() / "Library" / "Fonts",
            ]
        )
    else:
        dirs.extend(
            [
                Path("/usr/share/fonts"),
                Path("/usr/local/share/fonts"),
                Path.home() / ".local" / "share" / "fonts",
                Path.home() / ".fonts",
            ]
        )
    return [d for d in dirs if d.exists()]


def _lookup_windows_registry_font(font_name: str) -> Path | None:
    if platform.system() != "Windows":
        return None
    try:
        import winreg
    except ImportError:
        return None

    target = font_name.strip().lower()
    font_dirs = _system_font_dirs()
    candidates: list[tuple[int, str]] = []

    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(
                hive, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"
            ) as key:
                count = winreg.QueryInfoKey(key)[1]
                for i in range(count):
                    reg_name, reg_val, _ = winreg.EnumValue(key, i)
                    clean_reg = reg_name.split("(")[0].strip().lower()
                    if clean_reg == target:
                        candidates.append((0, str(reg_val)))
                    elif clean_reg.startswith(target + " "):
                        # Prefer regular/non-italic/non-light variants slightly lower priority
                        penalty = 1 if any(w in clean_reg for w in ("bold", "italic", "light")) else 0
                        candidates.append((1 + penalty, str(reg_val)))
        except OSError:
            continue

    for _, raw_val in sorted(candidates, key=lambda item: item[0]):
        p = Path(raw_val)
        if p.is_file():
            return p
        for fdir in font_dirs:
            cand = fdir / raw_val
            if cand.is_file():
                return cand
    return None


def find_font_file(font_name: str) -> Path | None:
    """Locate a local TTF/OTF/TTC font file for ``font_name`` across host font paths."""
    raw_path = Path(font_name)
    if raw_path.is_file():
        return raw_path

    font_dirs = _system_font_dirs()
    key = font_name.strip().lower()

    # 1. Exact well-known map first for deterministic matching
    for filename in _WINDOWS_WELL_KNOWN_FONTS.get(key, ()):
        for fdir in font_dirs:
            cand = fdir / filename
            if cand.is_file():
                return cand

    # 2. Windows Registry font table lookup
    reg_match = _lookup_windows_registry_font(font_name)
    if reg_match is not None:
        return reg_match

    # 3. Cross-platform directory scan matching normalized filename stem
    normalized_target = "".join(ch for ch in key if ch.isalnum())
    for fdir in font_dirs:
        for ext in ("*.ttf", "*.otf", "*.ttc"):
            for path in fdir.rglob(ext):
                stem_norm = "".join(ch for ch in path.stem.lower() if ch.isalnum())
                if stem_norm == normalized_target or stem_norm.startswith(normalized_target + "regular"):
                    return path
    return None


def _parse_sfnt_cmap(data: bytes, offset: int = 0) -> set[int]:
    """Parse OpenType/TrueType ``cmap`` subtables (format 4 & 12) into covered codepoints."""
    if offset + 12 > len(data):
        return set()
    num_tables = struct.unpack_from(">H", data, offset + 4)[0]
    cmap_off: int | None = None
    for i in range(num_tables):
        rec_off = offset + 12 + i * 16
        if rec_off + 16 > len(data):
            break
        if data[rec_off : rec_off + 4] == b"cmap":
            cmap_off = struct.unpack_from(">I", data, rec_off + 8)[0]
            break
    if cmap_off is None or cmap_off + 4 > len(data):
        return set()

    num_sub = struct.unpack_from(">H", data, cmap_off + 2)[0]
    subtables: list[tuple[int, int, int]] = []
    for i in range(num_sub):
        rec = cmap_off + 4 + i * 8
        if rec + 8 > len(data):
            break
        plat_id, enc_id, sub_rel = struct.unpack_from(">HHI", data, rec)
        sub_off = cmap_off + sub_rel
        if sub_off + 2 > len(data):
            continue
        fmt = struct.unpack_from(">H", data, sub_off)[0]
        if (plat_id == 3 and enc_id in (1, 10)) or plat_id == 0:
            prio = 0 if (plat_id == 3 and enc_id == 10) else 1
            subtables.append((prio, fmt, sub_off))

    covered: set[int] = set()
    for _, fmt, sub_off in sorted(subtables):
        if fmt == 4 and sub_off + 14 <= len(data):
            seg_count = struct.unpack_from(">H", data, sub_off + 6)[0] // 2
            end_codes_off = sub_off + 14
            start_codes_off = end_codes_off + seg_count * 2 + 2
            id_delta_off = start_codes_off + seg_count * 2
            id_range_off = id_delta_off + seg_count * 2
            if id_range_off + seg_count * 2 > len(data):
                continue
            for s in range(seg_count):
                end_c = struct.unpack_from(">H", data, end_codes_off + s * 2)[0]
                start_c = struct.unpack_from(">H", data, start_codes_off + s * 2)[0]
                if start_c == 0xFFFF:
                    continue
                id_delta = struct.unpack_from(">h", data, id_delta_off + s * 2)[0]
                id_range_val = struct.unpack_from(">H", data, id_range_off + s * 2)[0]
                upper = min(end_c + 1, 0x2500)
                for cp in range(start_c, upper):
                    if id_range_val == 0:
                        gid = (cp + id_delta) & 0xFFFF
                    else:
                        addr = id_range_off + s * 2 + id_range_val + (cp - start_c) * 2
                        if addr + 2 > len(data):
                            continue
                        gid = struct.unpack_from(">H", data, addr)[0]
                        if gid != 0:
                            gid = (gid + id_delta) & 0xFFFF
                    if gid != 0:
                        covered.add(cp)
        elif fmt == 12 and sub_off + 16 <= len(data):
            n_groups = struct.unpack_from(">I", data, sub_off + 12)[0]
            for g in range(n_groups):
                g_off = sub_off + 16 + g * 12
                if g_off + 12 > len(data):
                    break
                sc, ec, sg = struct.unpack_from(">III", data, g_off)
                if sc >= 0x2500:
                    continue
                for cp in range(sc, min(ec + 1, 0x2500)):
                    if sg + (cp - sc) != 0:
                        covered.add(cp)
    return covered


def extract_cmap_codepoints(font_path: Path, face_index: int = 0) -> set[int]:
    """Extract covered Unicode codepoints from a TTF/OTF/TTC font file."""
    # Optional fontTools fast-path if installed in user env
    try:
        from fontTools.ttLib import TTFont  # type: ignore

        with TTFont(str(font_path), fontNumber=face_index, lazy=True) as tt:
            cmap = tt.getBestCmap() or {}
            return set(cmap.keys())
    except ImportError:
        pass

    data = font_path.read_bytes()
    if data[:4] == b"ttcf":
        num_fonts = struct.unpack_from(">I", data, 8)[0]
        if face_index >= num_fonts:
            return set()
        sfnt_offset = struct.unpack_from(">I", data, 12 + face_index * 4)[0]
        return _parse_sfnt_cmap(data, sfnt_offset)
    return _parse_sfnt_cmap(data, 0)


def validate_font_vietnamese(font_name: str, strict: bool = False) -> FontCheckResult:
    """Validate that ``font_name`` exists locally and supports all 134 Vietnamese diacritics.

    Uses ``PIL.ImageFont.truetype`` to verify loadability and parses the font's ``cmap`` table
    (via ``fontTools`` if available or pure-Python SFNT/TTC parsing) so broken fonts fail fast.
    """
    font_path = find_font_file(font_name)
    if font_path is None:
        res = FontCheckResult(
            font_name=font_name,
            resolved_path=None,
            found=False,
            passed=False,
            missing_chars=[],
            missing_count=0,
            message=f"Font '{font_name}' was not found on local system font paths.",
        )
        if strict:
            raise ValueError(res.message)
        return res

    # Verify Pillow can actually load the font binary
    try:
        ImageFont.truetype(str(font_path), 16)
    except OSError as exc:
        res = FontCheckResult(
            font_name=font_name,
            resolved_path=str(font_path),
            found=False,
            passed=False,
            missing_chars=[],
            missing_count=0,
            message=f"Font '{font_name}' at '{font_path}' failed Pillow load: {exc}",
        )
        if strict:
            raise ValueError(res.message) from exc
        return res

    covered = extract_cmap_codepoints(font_path)
    missing = [ch for ch in VIETNAMESE_DIACRITICS if ord(ch) not in covered]
    passed = len(missing) == 0
    if passed:
        msg = f"Font '{font_name}' ({font_path.name}) covers all {len(VIETNAMESE_DIACRITICS)} Vietnamese diacritic glyphs."
    else:
        preview = "".join(missing[:12])
        msg = (
            f"Font '{font_name}' ({font_path.name}) is missing {len(missing)} "
            f"Vietnamese diacritic glyph(s): {preview}"
        )

    res = FontCheckResult(
        font_name=font_name,
        resolved_path=str(font_path),
        found=True,
        passed=passed,
        missing_chars=missing,
        missing_count=len(missing),
        message=msg,
    )
    if strict and not res.passed:
        raise ValueError(res.message)
    return res

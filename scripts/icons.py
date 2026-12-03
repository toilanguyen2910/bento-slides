"""Offline vector icon resolver and dual SVG+PNG embedder for PowerPoint."""

from __future__ import annotations

import io
import json
from functools import lru_cache
from pathlib import Path
from typing import Any

from PIL import Image
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches

from .theme import hex_bare, normalize_hex
from .xml_helpers import set_shape_role

_ICONS_ROOT = Path(__file__).resolve().parent.parent / "assets" / "icons"
_MANIFEST_PATH = _ICONS_ROOT / "manifest.json"
_ASVG_EXTENSION_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"


@lru_cache(maxsize=1)
def _load_manifest() -> dict[str, Any]:
    with _MANIFEST_PATH.open("r", encoding="utf-8") as fh:
        return json.load(fh)


@lru_cache(maxsize=1)
def _build_alias_index() -> tuple[list[str], dict[str, str], str]:
    manifest = _load_manifest()
    icons_map: dict[str, dict[str, Any]] = manifest.get("icons", {})
    ids = sorted(icons_map.keys())
    default_fallback = manifest.get("default_fallback", "sparkles")
    if default_fallback not in icons_map and ids:
        default_fallback = ids[0]

    alias_to_id: dict[str, str] = {}
    for icon_id in ids:
        alias_to_id[icon_id.lower()] = icon_id
        for alias in icons_map[icon_id].get("aliases", []):
            norm = str(alias).strip().lower()
            if norm:
                alias_to_id.setdefault(norm, icon_id)
                alias_to_id.setdefault(norm.replace(" ", "-"), icon_id)
                alias_to_id.setdefault(norm.replace("_", "-"), icon_id)
    return ids, alias_to_id, default_fallback


def AVAILABLE_ICONS() -> list[str]:
    """Return sorted canonical icon IDs bundled under ``assets/icons``."""
    ids, _, _ = _build_alias_index()
    return list(ids)


def resolve_icon_name(query: str) -> str:
    """Resolve an icon ID or English/Vietnamese keyword alias to a bundled icon ID."""
    ids, alias_to_id, fallback = _build_alias_index()
    if not query or not str(query).strip():
        return fallback

    raw = str(query).strip().lower()
    hyphenated = raw.replace("_", "-").replace(" ", "-")

    if raw in alias_to_id:
        return alias_to_id[raw]
    if hyphenated in alias_to_id:
        return alias_to_id[hyphenated]

    # Substring fallback matching across icon IDs and localized aliases
    for icon_id in ids:
        if icon_id in hyphenated or hyphenated in icon_id:
            return icon_id
    for alias, icon_id in alias_to_id.items():
        if len(alias) >= 3 and (alias in raw or raw in alias):
            return icon_id

    return fallback


def _tint_mask_png(mask_path: Path, color_hex: str) -> io.BytesIO:
    """Tint a 256x256 white alpha PNG mask to ``color_hex`` in memory via Pillow."""
    normalized = normalize_hex(color_hex)
    r = int(normalized[1:3], 16)
    g = int(normalized[3:5], 16)
    b = int(normalized[5:7], 16)

    with Image.open(mask_path) as mask_img:
        rgba = mask_img.convert("RGBA")
        alpha = rgba.getchannel("A")
        tinted = Image.merge(
            "RGBA",
            (
                Image.new("L", rgba.size, r),
                Image.new("L", rgba.size, g),
                Image.new("L", rgba.size, b),
                alpha,
            ),
        )
        buf = io.BytesIO()
        tinted.save(buf, format="PNG")
        buf.seek(0)
        return buf


def _get_or_create_svg_part(pkg: Any, icon_id: str, color_hex: str, svg_path: Path) -> Part:
    """Create or reuse an ``image/svg+xml`` part in the PPTX package for ``(icon_id, color_hex)``."""
    bare = hex_bare(color_hex)
    safe_id = icon_id.replace("-", "_")
    target_partname = PackURI(f"/ppt/media/bento_icon_{safe_id}_{bare}.svg")

    for existing in pkg.iter_parts():
        if str(existing.partname) == str(target_partname):
            return existing

    svg_text = svg_path.read_text(encoding="utf-8")
    tinted_svg = svg_text.replace("currentColor", f"#{bare}").encode("utf-8")
    return Part(target_partname, "image/svg+xml", pkg, tinted_svg)


def insert_vector_icon(
    slide: Any,
    icon_name: str,
    left_in: float,
    top_in: float,
    size_in: float,
    color_hex: str,
) -> Any:
    """Insert a Pillow-tinted `@4x` PNG icon with a dual-embedded ``<asvg:svgBlip>`` vector SVG."""
    manifest = _load_manifest()
    icon_id = resolve_icon_name(icon_name)
    entry = manifest["icons"][icon_id]

    mask_path = _ICONS_ROOT / entry["mask"]
    svg_path = _ICONS_ROOT / entry["svg"]

    png_stream = _tint_mask_png(mask_path, color_hex)
    pic = slide.shapes.add_picture(
        png_stream,
        Inches(left_in),
        Inches(top_in),
        Inches(size_in),
        Inches(size_in),
    )

    svg_part = _get_or_create_svg_part(slide.part.package, icon_id, color_hex, svg_path)
    r_id = slide.part.relate_to(svg_part, RT.IMAGE)

    blip = pic._element.blipFill.blip
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is None:
        ext_lst = parse_xml(f'<a:extLst {nsdecls("a")}/>')
        blip.append(ext_lst)

    ext = parse_xml(
        f'<a:ext {nsdecls("a")} uri="{_ASVG_EXTENSION_URI}">'
        f'<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" '
        f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        f'r:embed="{r_id}"/></a:ext>'
    )
    ext_lst.append(ext)

    set_shape_role(pic, "icon")
    return pic

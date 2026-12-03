"""Low-level DrawingML OOXML primitives for shadows, radii, clipping, roles, tables, and text runs."""

from __future__ import annotations

from typing import Any

from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from .theme import hex_bare, rgb

VALID_SHAPE_ROLES: frozenset[str] = frozenset(
    {
        "container",
        "card",
        "pill",
        "bar",
        "track",
        "arrow",
        "divider",
        "chrome",
        "table",
        "image",
        "icon",
        "textbox",
    }
)

_TC_BORDER_ORDER: tuple[str, ...] = (
    "a:lnL",
    "a:lnR",
    "a:lnT",
    "a:lnB",
    "a:lnTlToBr",
    "a:lnBlToTr",
    "a:cell3D",
    "a:noFill",
    "a:solidFill",
    "a:gradFill",
    "a:blipFill",
    "a:pattFill",
    "a:grpFill",
    "a:headers",
    "a:extLst",
)


def _strip_effect_elements(spPr: Any) -> None:
    """Remove any existing ``a:effectLst`` or ``a:effectDag`` from ``p:spPr``."""
    for tag in ("a:effectLst", "a:effectDag"):
        existing = spPr.find(qn(tag))
        if existing is not None:
            spPr.remove(existing)


def clear_shadow(shape: Any) -> None:
    """Disable theme shadow inheritance and write an explicit empty ``<a:effectLst/>``."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    _strip_effect_elements(spPr)
    spPr.get_or_add_effectLst()


def apply_ambient_shadow(
    shape: Any,
    blur_pt: float = 18.0,
    dist_pt: float = 4.0,
    color_hex: str = "0F172A",
    alpha_pct: float = 7.0,
) -> None:
    """Apply calibrated downward ambient outer shadow (default 7% slate-900, 18pt blur, 4pt dist)."""
    shape.shadow.inherit = False
    spPr = shape._element.spPr
    _strip_effect_elements(spPr)
    effectLst = spPr.get_or_add_effectLst()

    blur_emu = int(round(blur_pt * 12700))
    dist_emu = int(round(dist_pt * 12700))
    alpha_val = int(round(alpha_pct * 1000))
    bare_hex = hex_bare(color_hex)

    outer_shdw = parse_xml(
        f'<a:outerShdw {nsdecls("a")} '
        f'blurRad="{blur_emu}" dist="{dist_emu}" dir="5400000" algn="ctr" rotWithShape="0">'
        f'<a:srgbClr val="{bare_hex}"><a:alpha val="{alpha_val}"/></a:srgbClr>'
        f"</a:outerShdw>"
    )
    effectLst.append(outer_shdw)


def set_round_rect_radius(shape: Any, radius_in: float, width_in: float, height_in: float) -> None:
    """Calibrate ``roundRect`` corner adjustment relative to the shorter side."""
    min_dim = max(1e-6, min(float(width_in), float(height_in)))
    adj = min(0.5, max(0.0, float(radius_in) / min_dim))
    shape.adjustments[0] = adj


def set_top_round_rect_radius(
    shape: Any, radius_in: float, width_in: float, height_in: float
) -> None:
    """Calibrate ``ROUND_2_SAME_RECTANGLE`` with rounded top corners and sharp bottom corners."""
    min_dim = max(1e-6, min(float(width_in), float(height_in)))
    adj = min(0.5, max(0.0, float(radius_in) / min_dim))
    shape.adjustments[0] = adj
    shape.adjustments[1] = 0.0


def clip_picture_round_rect(
    pic_shape: Any, radius_in: float, width_in: float, height_in: float
) -> None:
    """Clip a ``<p:pic>`` picture shape to a calibrated ``roundRect`` preset geometry."""
    min_dim = max(1e-6, min(float(width_in), float(height_in)))
    adj = min(0.5, max(0.0, float(radius_in) / min_dim))
    adj_val = int(round(adj * 100000))

    spPr = pic_shape._element.spPr
    for tag in ("a:prstGeom", "a:custGeom"):
        old = spPr.find(qn(tag))
        if old is not None:
            spPr.remove(old)

    prst_geom = parse_xml(
        f'<a:prstGeom {nsdecls("a")} prst="roundRect">'
        f'<a:avLst><a:gd name="adj" fmla="val {adj_val}"/></a:avLst>'
        f"</a:prstGeom>"
    )
    spPr._insert_prstGeom(prst_geom)


def set_shape_role(shape: Any, role: str) -> None:
    """Tag shape non-visual name as ``bento:<role>:<shape_id>`` for structural QA."""
    clean_role = str(role).strip().lower()
    if not clean_role:
        raise ValueError("Shape role must be a non-empty string")
    shape.name = f"bento:{clean_role}:{shape.shape_id}"


def get_shape_role(shape: Any) -> str | None:
    """Extract the ``bento:<role>`` tag from ``shape.name`` if present."""
    name = getattr(shape, "name", "") or ""
    if not name.startswith("bento:"):
        return None
    parts = name.split(":")
    if len(parts) >= 2 and parts[1]:
        return parts[1]
    return None


def _insert_tc_element_ordered(tcPr: Any, tag_name: str, new_elem: Any) -> None:
    """Replace ``tag_name`` inside ``a:tcPr`` while preserving ECMA-376 child ordering."""
    old = tcPr.find(qn(tag_name))
    if old is not None:
        tcPr.remove(old)

    target_idx = _TC_BORDER_ORDER.index(tag_name)
    for child in list(tcPr):
        # Resolve qualified tag to 'a:localname'
        local = child.tag.split("}", 1)[-1]
        prefixed = f"a:{local}"
        if prefixed in _TC_BORDER_ORDER and _TC_BORDER_ORDER.index(prefixed) > target_idx:
            child.addprevious(new_elem)
            return
    tcPr.append(new_elem)


def set_cell_margins(
    cell: Any,
    left_in: float = 0.14,
    right_in: float = 0.14,
    top_in: float = 0.08,
    bottom_in: float = 0.08,
) -> None:
    """Set explicit table cell padding margins in inches."""
    cell.margin_left = Inches(left_in)
    cell.margin_right = Inches(right_in)
    cell.margin_top = Inches(top_in)
    cell.margin_bottom = Inches(bottom_in)


def clear_cell_borders(cell: Any) -> None:
    """Explicitly suppress all four borders on a table cell via ``<a:noFill/>``."""
    tcPr = cell._tc.get_or_add_tcPr()
    for side in ("lnL", "lnR", "lnT", "lnB"):
        el = parse_xml(f'<a:{side} {nsdecls("a")}><a:noFill/></a:{side}>')
        _insert_tc_element_ordered(tcPr, f"a:{side}", el)


def set_cell_bottom_border(
    cell: Any,
    hex_color: str = "E2E8F0",
    width_pt: float = 0.75,
) -> None:
    """Apply a crisp solid bottom hairline border on a table cell."""
    tcPr = cell._tc.get_or_add_tcPr()
    width_emu = int(round(width_pt * 12700))
    bare_hex = hex_bare(hex_color)
    lnB = parse_xml(
        f'<a:lnB {nsdecls("a")} w="{width_emu}" cap="flat" cmpd="sng" algn="ctr">'
        f'<a:solidFill><a:srgbClr val="{bare_hex}"/></a:solidFill>'
        f'<a:prstDash val="solid"/>'
        f"</a:lnB>"
    )
    _insert_tc_element_ordered(tcPr, "a:lnB", lnB)


def set_run_font(
    run: Any,
    font_name: str,
    size_pt: float,
    color_hex: str,
    bold: bool = False,
    italic: bool = False,
    letter_spacing_pt: float | None = None,
) -> None:
    """Configure font family, size, color, weight, italic, and optional tracking on a text run."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = rgb(color_hex)
    run.font.bold = bold
    run.font.italic = italic
    if letter_spacing_pt is not None:
        rPr = run._r.get_or_add_rPr()
        rPr.set("spc", str(int(round(letter_spacing_pt * 100))))

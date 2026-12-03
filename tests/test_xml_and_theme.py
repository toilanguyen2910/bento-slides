"""Unit tests for theme tokens, WCAG contrast, Vietnamese font validation, DrawingML XML helpers, and vector icons."""

from __future__ import annotations

import io
import json
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches

from scripts.icons import AVAILABLE_ICONS, insert_vector_icon, resolve_icon_name
from scripts.theme import (
    CONTENT_W,
    COVER_MARGIN_X,
    DEFAULT_SECTION_ORDER,
    MARGIN_X,
    PALETTE,
    SEMANTIC_PAIRS,
    SLIDE_H_IN,
    SLIDE_W_IN,
    ThemeConfig,
    contrast_ratio,
    resolve_semantic,
    rgb,
    section_pair,
    validate_font_vietnamese,
)
from scripts.xml_helpers import (
    apply_ambient_shadow,
    clear_cell_borders,
    clear_shadow,
    clip_picture_round_rect,
    get_shape_role,
    set_cell_bottom_border,
    set_cell_margins,
    set_round_rect_radius,
    set_run_font,
    set_shape_role,
    set_top_round_rect_radius,
)

REPO_ROOT = Path(__file__).resolve().parent.parent
ICONS_DIR = REPO_ROOT / "assets" / "icons"

REQUIRED_28_ICONS = [
    "globe",
    "monitor",
    "signpost",
    "zap",
    "users",
    "clock",
    "plane",
    "trending-up",
    "bar-chart-3",
    "check-circle-2",
    "alert-triangle",
    "layers",
    "database",
    "shield-check",
    "target",
    "sparkles",
    "file-text",
    "settings",
    "compass",
    "award",
    "arrow-right",
    "sliders",
    "activity",
    "cpu",
    "calendar",
    "filter",
    "search",
    "lightbulb",
]


def _blank_slide():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    return prs, slide


# ---------------------------------------------------------------------------
# Theme & Token Tests
# ---------------------------------------------------------------------------


def test_canvas_geometry_and_palette_access():
    assert pytest.approx(13.333) == SLIDE_W_IN
    assert pytest.approx(7.500) == SLIDE_H_IN
    assert pytest.approx(0.667) == MARGIN_X
    assert pytest.approx(12.000) == CONTENT_W
    assert pytest.approx(0.750) == COVER_MARGIN_X

    # Both attribute and mapping access must agree
    assert PALETTE.CANVAS_ICE == "#F6FAFD"
    assert PALETTE["CANVAS_ICE"] == "#F6FAFD"
    assert PALETTE.SURFACE_NAVY == "#1B2A4B"
    assert PALETTE.get("INK_DARK") == "#1E293B"
    assert "SURFACE_WHITE" in PALETTE


def test_semantic_pairs_and_section_resolution():
    for key in ("blue", "green", "peach", "amber", "orange", "lavender", "purple", "violet", "coral", "red", "slate", "neutral"):
        assert key in SEMANTIC_PAIRS

    assert resolve_semantic("amber") == SEMANTIC_PAIRS["peach"]
    assert resolve_semantic("PURPLE") == SEMANTIC_PAIRS["lavender"]
    assert resolve_semantic(0) == SEMANTIC_PAIRS[DEFAULT_SECTION_ORDER[0]]
    assert resolve_semantic(1) == SEMANTIC_PAIRS[DEFAULT_SECTION_ORDER[1]]
    assert resolve_semantic("unknown-key") == SEMANTIC_PAIRS["slate"]

    with pytest.raises(TypeError):
        resolve_semantic(True)  # type: ignore[arg-type]

    custom = ThemeConfig.from_dict({"font_family": "Arial", "section_colors": ["coral", "blue"]})
    assert custom.heading_font == "Arial"
    assert custom.body_font == "Arial"
    assert section_pair(1, custom) == SEMANTIC_PAIRS["coral"]
    assert section_pair(2, custom) == SEMANTIC_PAIRS["blue"]
    assert section_pair(3, custom) == SEMANTIC_PAIRS["coral"]


def test_rgb_and_wcag_contrast_math():
    assert tuple(rgb("#1B2A4B")) == (0x1B, 0x2A, 0x4B)
    assert tuple(rgb("f6fafd")) == (0xF6, 0xFA, 0xFD)
    assert tuple(rgb("#fff")) == (255, 255, 255)
    with pytest.raises(ValueError):
        rgb("not-a-color")

    assert contrast_ratio("#000000", "#FFFFFF") == pytest.approx(21.0, abs=0.01)
    assert contrast_ratio(PALETTE.INK_DARK, PALETTE.SURFACE_WHITE) >= 13.0
    assert contrast_ratio(PALETTE.INK_BODY, PALETTE.CANVAS_ICE) >= 9.0
    assert contrast_ratio(PALETTE.INK_ON_DARK_HERO, PALETTE.SURFACE_NAVY) >= 13.0
    assert contrast_ratio(SEMANTIC_PAIRS["blue"].fg_hex, SEMANTIC_PAIRS["blue"].bg_hex) >= 4.5
    assert contrast_ratio(SEMANTIC_PAIRS["green"].fg_hex, SEMANTIC_PAIRS["green"].bg_hex) >= 4.5
    assert contrast_ratio(SEMANTIC_PAIRS["lavender"].fg_hex, SEMANTIC_PAIRS["lavender"].bg_hex) >= 4.5


def test_vietnamese_font_validation_catches_broken_fonts():
    segoe = validate_font_vietnamese("Segoe UI")
    assert segoe.found is True
    assert segoe.passed is True
    assert segoe.missing_count == 0
    assert bool(segoe) is True

    arial = validate_font_vietnamese("Arial")
    assert arial.passed is True
    assert arial.missing_count == 0

    bahn = validate_font_vietnamese("Bahnschrift")
    assert bahn.found is True
    assert bahn.passed is False
    assert "ỷ" in bahn.missing_chars

    gothic = validate_font_vietnamese("Century Gothic")
    assert gothic.found is True
    assert gothic.passed is False
    assert gothic.missing_count == 92

    missing = validate_font_vietnamese("NonExistentFont_XYZ_999")
    assert missing.found is False
    assert missing.passed is False

    with pytest.raises(ValueError):
        validate_font_vietnamese("Georgia", strict=True)


# ---------------------------------------------------------------------------
# DrawingML XML Helpers Tests
# ---------------------------------------------------------------------------


def test_clear_and_ambient_shadow_xml():
    _, slide = _blank_slide()
    flat = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1), Inches(4), Inches(1))
    # First attach an ambient shadow, then clear it to prove clearing strips prior outerShdw
    apply_ambient_shadow(flat)
    eff_before = flat._element.spPr.find(qn("a:effectLst"))
    assert eff_before is not None
    assert eff_before.find(qn("a:outerShdw")) is not None

    clear_shadow(flat)
    assert flat.shadow.inherit is False
    eff_after = flat._element.spPr.find(qn("a:effectLst"))
    assert eff_after is not None
    assert len(eff_after) == 0

    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(2.5), Inches(6), Inches(3))
    apply_ambient_shadow(card)
    assert card.shadow.inherit is False
    outer = card._element.spPr.find(qn("a:effectLst")).find(qn("a:outerShdw"))
    assert outer is not None
    assert outer.get("blurRad") == "228600"
    assert outer.get("dist") == "50800"
    assert outer.get("dir") == "5400000"
    assert outer.get("algn") == "ctr"
    assert outer.get("rotWithShape") == "0"
    srgb = outer.find(qn("a:srgbClr"))
    assert srgb.get("val") == "0F172A"
    assert srgb.find(qn("a:alpha")).get("val") == "7000"


def test_round_rect_and_top_round_rect_radii():
    _, slide = _blank_slide()
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1), Inches(6.0), Inches(3.0))
    set_round_rect_radius(card, 0.165, 6.0, 3.0)
    assert card.adjustments[0] == pytest.approx(0.165 / 3.0)

    # Full pill clamping when radius exceeds half of min dimension
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(4.5), Inches(2.0), Inches(0.24))
    set_round_rect_radius(pill, 0.5, 2.0, 0.24)
    assert pill.adjustments[0] == pytest.approx(0.5)

    bar_top = slide.shapes.add_shape(MSO_SHAPE.ROUND_2_SAME_RECTANGLE, Inches(8), Inches(2), Inches(0.68), Inches(1.2))
    set_top_round_rect_radius(bar_top, 0.070, 0.68, 1.2)
    assert bar_top.adjustments[0] == pytest.approx(0.070 / 0.68, abs=1e-4)
    assert bar_top.adjustments[1] == pytest.approx(0.0, abs=1e-4)


def test_clip_picture_round_rect_and_roundtrip():
    prs, slide = _blank_slide()
    buf = io.BytesIO()
    Image.new("RGB", (320, 180), (40, 100, 160)).save(buf, format="PNG")
    buf.seek(0)

    pic = slide.shapes.add_picture(buf, Inches(0.667), Inches(4.48), Inches(6.08), Inches(2.34))
    clip_picture_round_rect(pic, 0.130, 6.08, 2.34)

    prst_geom = pic._element.spPr.find(qn("a:prstGeom"))
    assert prst_geom is not None
    assert prst_geom.get("prst") == "roundRect"
    gd = prst_geom.find(qn("a:avLst")).find(qn("a:gd"))
    assert gd.get("name") == "adj"
    expected_adj = int(round((0.130 / 2.34) * 100000))
    assert gd.get("fmla") == f"val {expected_adj}"

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)
    reloaded = Presentation(out)
    assert len(reloaded.slides[0].shapes) == 1


def test_shape_roles_table_borders_and_run_font():
    _, slide = _blank_slide()
    box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(2), Inches(1))
    assert get_shape_role(box) is None
    set_shape_role(box, "card")
    assert get_shape_role(box) == "card"
    assert box.name.startswith("bento:card:")

    tbl = slide.shapes.add_table(2, 2, Inches(1), Inches(2.5), Inches(4), Inches(1)).table
    cell = tbl.cell(0, 0)
    # Apply fill BEFORE borders to verify ECMA-376 tcPr order puts ln* before solidFill
    cell.fill.solid()
    cell.fill.fore_color.rgb = rgb("#E7F5FE")
    set_cell_margins(cell, 0.16, 0.16, 0.10, 0.10)
    clear_cell_borders(cell)
    set_cell_bottom_border(cell, "#E2E8F0", 0.75)

    tcPr = cell._tc.get_or_add_tcPr()
    child_tags = [c.tag.split("}", 1)[-1] for c in tcPr]
    assert child_tags.index("lnB") < child_tags.index("solidFill")
    assert tcPr.find(qn("a:lnL")).find(qn("a:noFill")) is not None
    assert tcPr.find(qn("a:lnB")).get("w") == str(int(round(0.75 * 12700)))

    tb = slide.shapes.add_textbox(Inches(1), Inches(4.5), Inches(3), Inches(0.5))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = "THANK YOU"
    set_run_font(run, "Segoe UI", 24.0, "#F9FAFC", bold=True, italic=False, letter_spacing_pt=1.44)
    rPr = run._r.get_or_add_rPr()
    assert rPr.get("spc") == "144"
    assert run.font.bold is True


# ---------------------------------------------------------------------------
# Bundled Icons & Dual SVG+PNG Embedding Tests
# ---------------------------------------------------------------------------


def test_icon_assets_manifest_and_resolution():
    available = AVAILABLE_ICONS()
    assert len(available) >= 28
    for req in REQUIRED_28_ICONS:
        assert req in available

    manifest = json.loads((ICONS_DIR / "manifest.json").read_text(encoding="utf-8"))
    for icon_id in available:
        entry = manifest["icons"][icon_id]
        svg_path = ICONS_DIR / entry["svg"]
        mask_path = ICONS_DIR / entry["mask"]
        assert svg_path.is_file()
        assert mask_path.is_file()
        ET.fromstring(svg_path.read_text(encoding="utf-8"))
        with Image.open(mask_path) as img:
            assert img.size == (256, 256)
            assert img.mode == "RGBA"
            assert img.getchannel("A").getextrema()[1] > 0

    assert resolve_icon_name("check-circle") == "check-circle-2"
    assert resolve_icon_name("chart-column") == "bar-chart-3"
    assert resolve_icon_name("hành khách") == "users"
    assert resolve_icon_name("thời gian chờ") == "clock"
    assert resolve_icon_name("nonexistent_icon_query_123") == "sparkles"


def test_insert_vector_icon_tints_png_and_embeds_svg_blip():
    prs, slide = _blank_slide()
    pic1 = insert_vector_icon(slide, "globe", 1.0, 1.0, 0.26, "#1169B8")
    pic2 = insert_vector_icon(slide, "globe", 2.0, 1.0, 0.26, "#1169B8")
    assert get_shape_role(pic1) == "icon"
    assert get_shape_role(pic2) == "icon"

    blip = pic1._element.blipFill.blip
    ext_lst = blip.find(qn("a:extLst"))
    assert ext_lst is not None
    svg_ext = next(
        (el for el in ext_lst if el.get("uri") == "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"),
        None,
    )
    assert svg_ext is not None
    svg_blip = svg_ext.find("{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip")
    assert svg_blip is not None
    assert svg_blip.get(qn("r:embed"))

    out = io.BytesIO()
    prs.save(out)
    out.seek(0)

    with zipfile.ZipFile(out, "r") as zf:
        svg_names = [n for n in zf.namelist() if n.endswith(".svg")]
        # Reused (globe, #1169B8) SVG part should appear exactly once
        assert len(svg_names) == 1
        svg_xml = zf.read(svg_names[0]).decode("utf-8")
        assert "#1169B8" in svg_xml
        assert "currentColor" not in svg_xml
        assert 'ContentType="image/svg+xml"' in zf.read("[Content_Types].xml").decode("utf-8")

        png_names = [n for n in zf.namelist() if n.endswith(".png")]
        assert len(png_names) >= 1
        with Image.open(io.BytesIO(zf.read(png_names[0]))) as rendered_png:
            # Verify opaque stroke pixels were tinted to #1169B8
            rgba = rendered_png.convert("RGBA")
            pixels = rgba.get_flattened_data() if hasattr(rgba, "get_flattened_data") else list(rgba.getdata())
            opaque = [(r, g, b) for (r, g, b, a) in pixels if a > 200]
            assert opaque
            assert (0x11, 0x69, 0xB8) in opaque

    out.seek(0)
    reloaded = Presentation(out)
    assert len(reloaded.slides[0].shapes) == 2

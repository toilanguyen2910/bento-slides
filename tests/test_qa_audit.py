from __future__ import annotations

from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from scripts.qa_audit import audit_presentation, check_font_vietnamese_coverage, contrast_ratio
from scripts.render_slides import _inspect_slide_pixels, build_contact_sheet


def _new_deck(w_in: float = 13.333, h_in: float = 7.500) -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(w_in)
    prs.slide_height = Inches(h_in)
    return prs


def _add_slide(prs: Presentation, bg_hex: str = "F6FAFD", archetype: str | None = None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor.from_string(bg_hex.lstrip("#"))
    if archetype:
        slide.name = f"bento:{archetype}"
    return slide


def _add_rect(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    role: str,
    fill_hex: str = "FFFFFF",
    text: str = "",
    fg_hex: str = "1E293B",
    font_name: str = "Segoe UI",
    font_pt: float = 13.0,
    bold: bool = False,
    shape_type=MSO_SHAPE.ROUNDED_RECTANGLE,
):
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.name = f"bento:{role}:{sh.shape_id}"
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(fill_hex.lstrip("#"))
    sh.line.fill.background()
    if text:
        tf = sh.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = text
        r.font.name = font_name
        r.font.size = Pt(font_pt)
        r.font.bold = bold
        r.font.color.rgb = RGBColor.from_string(fg_hex.lstrip("#"))
    return sh


def test_clean_deck_with_nested_roles_and_vietnamese_passes_strict(tmp_path: Path) -> None:
    prs = _new_deck()

    # Slide 1: dark navy cover
    s1 = _add_slide(prs, bg_hex="1B2A4B", archetype="cover_hero")
    _add_rect(
        s1, 0.75, 2.80, 11.2, 1.30, role="chrome", fill_hex="1B2A4B",
        text="Nghiên Cứu Thời Gian Chờ Tại Nhà Ga Quốc Nội",
        fg_hex="F9FAFC", font_pt=36.0, bold=True,
    )

    # Slide 2: container + nested pills (must NOT trigger parent-child overlap)
    s2 = _add_slide(prs, bg_hex="F6FAFD", archetype="table_plus_agenda")
    _add_rect(s2, 0.667, 0.74, 12.0, 0.48, role="chrome", fill_hex="F6FAFD",
              text="Cấu Trúc Nghiên Cứu Gồm 5 Phần Trọng Tâm", fg_hex="1E293B", font_pt=26.0, bold=True)
    _add_rect(s2, 7.30, 1.98, 5.36, 4.48, role="container", fill_hex="F3F1FF")
    _add_rect(s2, 7.62, 2.50, 4.72, 0.62, role="pill", fill_hex="FFFFFF",
              text="1. Mở đầu & Bối cảnh nghiên cứu", fg_hex="1169B8", font_pt=14.0, bold=True)
    _add_rect(s2, 7.62, 3.28, 4.72, 0.62, role="pill", fill_hex="FFFFFF",
              text="2. Mô hình hàng đợi M/M/c", fg_hex="1B7A3B", font_pt=14.0, bold=True)

    # Slide 3: card + track + bar + touching stacked segments
    s3 = _add_slide(prs, bg_hex="F6FAFD", archetype="horizontal_track_bars")
    _add_rect(s3, 0.667, 1.40, 12.0, 5.50, role="card", fill_hex="FFFFFF")
    _add_rect(s3, 4.00, 2.20, 6.45, 0.44, role="track", fill_hex="F1F4F9")
    _add_rect(s3, 4.00, 2.20, 3.80, 0.44, role="bar", fill_hex="74C0FC")
    # Touching stacked bars (zero intersection area)
    _add_rect(s3, 1.40, 4.20, 0.68, 1.10, role="bar", fill_hex="74C0FC", shape_type=MSO_SHAPE.RECTANGLE)
    _add_rect(s3, 1.40, 3.50, 0.68, 0.70, role="bar", fill_hex="FFC078", shape_type=MSO_SHAPE.ROUND_2_SAME_RECTANGLE)

    pptx_path = tmp_path / "clean.pptx"
    prs.save(str(pptx_path))

    report = audit_presentation(pptx_path, strict=True)
    assert report.passed, f"Expected clean pass, got errors={report.errors} warnings={report.warnings}"
    assert len(report.slide_metrics) == 3


def test_off_slide_and_canvas_size_fail(tmp_path: Path) -> None:
    prs = _new_deck(w_in=10.0, h_in=7.5)
    s = _add_slide(prs, archetype="cover_hero")
    _add_rect(s, 9.0, 2.0, 2.5, 1.0, role="card", fill_hex="FFFFFF", text="Off slide")
    pptx_path = tmp_path / "off_slide.pptx"
    prs.save(str(pptx_path))

    report = audit_presentation(pptx_path)
    codes = {e["code"] for e in report.errors}
    assert not report.passed
    assert "canvas_size" in codes
    assert "off_slide" in codes


def test_sibling_overlap_and_bar_overflow_fail(tmp_path: Path) -> None:
    prs = _new_deck()
    s = _add_slide(prs, archetype="priority_bento_2x2")
    # Two overlapping sibling cards
    _add_rect(s, 0.667, 2.0, 5.5, 1.8, role="card", fill_hex="E7F5FE", text="Card A")
    _add_rect(s, 4.50, 2.5, 5.5, 1.8, role="card", fill_hex="FFF4E6", text="Card B")
    # Bar exceeding track width
    _add_rect(s, 1.0, 5.0, 4.0, 0.4, role="track", fill_hex="F1F4F9")
    _add_rect(s, 1.0, 5.0, 5.0, 0.4, role="bar", fill_hex="FF8787")
    pptx_path = tmp_path / "overlap.pptx"
    prs.save(str(pptx_path))

    report = audit_presentation(pptx_path)
    overlap_errs = [e for e in report.errors if e["code"] == "sibling_overlap"]
    assert len(overlap_errs) >= 2


def test_text_overflow_and_table_overflow_fail(tmp_path: Path) -> None:
    prs = _new_deck()
    s = _add_slide(prs, archetype="academic_stats_table")
    _add_rect(
        s, 1.0, 1.5, 2.2, 0.55, role="card", fill_hex="FFFFFF",
        text="Đây là một đoạn văn bản rất dài cố tình nhồi vào bên trong một ô thẻ nhỏ hẹp để chắc chắn tràn dòng xuống phía dưới ngoài khung chứa.",
        fg_hex="1E293B", font_pt=14.0,
    )
    tbl_shape = s.shapes.add_table(1, 1, Inches(1.0), Inches(3.0), Inches(2.0), Inches(0.45))
    tbl_shape.name = f"bento:table:{tbl_shape.shape_id}"
    tbl_shape.table.rows[0].height = Inches(0.45)
    cell = tbl_shape.table.cell(0, 0)
    cell.text_frame.word_wrap = True
    r = cell.text_frame.paragraphs[0].add_run()
    r.text = "Nội dung bảng quá dài so với chiều cao hàng cố định 0.45 inch nên chắc chắn bị tràn nhiều dòng."
    r.font.name = "Segoe UI"
    r.font.size = Pt(13.0)
    r.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)

    pptx_path = tmp_path / "overflow.pptx"
    prs.save(str(pptx_path))

    report = audit_presentation(pptx_path)
    codes = {e["code"] for e in report.errors}
    assert "text_overflow" in codes
    assert "table_cell_overflow" in codes


def test_wcag_contrast_failure_detected(tmp_path: Path) -> None:
    assert contrast_ratio("#1169B8", "#E7F5FE") > 5.0
    prs = _new_deck()
    s = _add_slide(prs, bg_hex="1B2A4B", archetype="cover_hero")
    # Dark slate text directly on dark navy background (~1.27:1)
    _add_rect(s, 1.0, 2.0, 6.0, 1.0, role="chrome", fill_hex="1B2A4B",
              text="Low contrast dark text", fg_hex="1E293B", font_pt=13.0)
    pptx_path = tmp_path / "contrast.pptx"
    prs.save(str(pptx_path))

    report = audit_presentation(pptx_path)
    assert any(e["code"] == "wcag_contrast" for e in report.errors)


def test_vietnamese_glyph_check_flags_broken_fonts(tmp_path: Path) -> None:
    ok_segoe, missing_segoe, _ = check_font_vietnamese_coverage("Segoe UI")
    assert ok_segoe and missing_segoe == []

    ok_bahn, missing_bahn, _ = check_font_vietnamese_coverage("Bahnschrift")
    assert not ok_bahn and "ỷ" in missing_bahn

    prs = _new_deck()
    s = _add_slide(prs, archetype="cover_hero")
    _add_rect(s, 1.0, 2.0, 8.0, 1.2, role="chrome", fill_hex="F6FAFD",
              text="Tỷ lệ ùn tắc tại khu vực làm thủ tục", fg_hex="1E293B",
              font_name="Century Gothic", font_pt=20.0)
    pptx_path = tmp_path / "bad_font.pptx"
    prs.save(str(pptx_path))

    report = audit_presentation(pptx_path)
    assert any(e["code"] == "vietnamese_glyph_missing" for e in report.errors)


def test_consecutive_layout_repeat_detected(tmp_path: Path) -> None:
    prs = _new_deck()
    _add_slide(prs, archetype="horizontal_track_bars")
    _add_slide(prs, archetype="horizontal_track_bars")
    pptx_path = tmp_path / "repeat.pptx"
    prs.save(str(pptx_path))

    report = audit_presentation(pptx_path)
    assert any(e["code"] == "consecutive_layout_repeat" for e in report.errors)


def test_pixel_qa_and_contact_sheet_generation(tmp_path: Path) -> None:
    # Build synthetic clean slide PNG and edge-bleed slide PNG
    clean_png = tmp_path / "slide_01.png"
    img = Image.new("RGB", (640, 360), (246, 250, 253))
    draw = ImageDraw.Draw(img)
    draw.rectangle([80, 80, 560, 280], fill=(255, 255, 255))
    img.save(clean_png)

    m_ok, errs_ok = _inspect_slide_pixels(clean_png, 1, (246, 250, 253))
    assert errs_ok == []
    assert m_ok["border_pure"] is True

    # Edge-bleed PNG (bright red block touching top-left 16px border)
    bleed_png = tmp_path / "slide_02.png"
    arr = np.full((360, 640, 3), (246, 250, 253), dtype=np.uint8)
    arr[:16, :200] = (220, 38, 38)
    Image.fromarray(arr).save(bleed_png)

    m_bad, errs_bad = _inspect_slide_pixels(bleed_png, 2, (246, 250, 253))
    assert m_bad["border_pure"] is False
    assert any(e["code"] == "outer_border_bleed" for e in errs_bad)

    # Blank slide PNG
    blank_png = tmp_path / "slide_03.png"
    Image.new("RGB", (640, 360), (246, 250, 253)).save(blank_png)
    _, errs_blank = _inspect_slide_pixels(blank_png, 3, (246, 250, 253))
    assert any(e["code"] == "blank_slide" for e in errs_blank)

    # Contact sheet
    grid = build_contact_sheet([clean_png, bleed_png], tmp_path / "grid.png", cols=4, thumb_w=240, thumb_h=135)
    assert grid.exists()
    with Image.open(grid) as gim:
        assert gim.width > 480 and gim.height > 135

"""Reusable Bento Soft-Card PowerPoint UI components."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Any

from PIL import Image, ImageFont, ImageOps
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from scripts.icons import insert_vector_icon
from scripts.theme import CONTENT_W, MARGIN_X, PALETTE, ThemeConfig, resolve_semantic, rgb
from scripts.xml_helpers import (
    apply_ambient_shadow,
    clear_cell_borders,
    clear_shadow,
    clip_picture_round_rect,
    set_cell_bottom_border,
    set_cell_margins,
    set_round_rect_radius,
    set_run_font,
    set_shape_role,
)

_ALIGN_MAP = {
    "left": PP_ALIGN.LEFT,
    "center": PP_ALIGN.CENTER,
    "right": PP_ALIGN.RIGHT,
    "justify": PP_ALIGN.JUSTIFY,
}


def pal(key: str) -> str:
    """Read a color token from PALETTE regardless of dict or dataclass layout."""
    if isinstance(PALETTE, dict):
        return PALETTE[key]
    return getattr(PALETTE, key)


def resolve_align(align: str | PP_ALIGN | None, default: PP_ALIGN = PP_ALIGN.LEFT) -> PP_ALIGN:
    """Convert string alignment names to PP_ALIGN enums."""
    if isinstance(align, PP_ALIGN):
        return align
    if isinstance(align, str):
        return _ALIGN_MAP.get(align.lower(), default)
    return default


def set_slide_background(slide: Any, hex_color: str) -> None:
    """Apply a solid fill color to the slide background."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)


def _configure_text_frame(
    tf: Any,
    *,
    margins: tuple[float, float, float, float] = (0.06, 0.06, 0.04, 0.04),
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    word_wrap: bool = True,
) -> None:
    tf.word_wrap = word_wrap
    tf.vertical_anchor = valign
    tf.margin_left = Inches(margins[0])
    tf.margin_right = Inches(margins[1])
    tf.margin_top = Inches(margins[2])
    tf.margin_bottom = Inches(margins[3])


def add_textbox(
    slide: Any,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    text: str = "",
    *,
    font_name: str = "Segoe UI",
    size_pt: float = 13.0,
    color_hex: str | None = None,
    bold: bool = False,
    italic: bool = False,
    align: str | PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    line_spacing: float = 1.24,
    margins: tuple[float, float, float, float] = (0.06, 0.06, 0.04, 0.04),
    letter_spacing_pt: float | None = None,
    role: str = "text",
) -> Any:
    """Create a clean shadowless textbox with calibrated Vietnamese-safe metrics."""
    tb = slide.shapes.add_textbox(
        Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
    )
    clear_shadow(tb)
    set_shape_role(tb, role)
    tf = tb.text_frame
    _configure_text_frame(tf, margins=margins, valign=valign)

    ink = color_hex or pal("INK_BODY")
    lines = text.split("\n") if text else [""]
    for idx, line in enumerate(lines):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = resolve_align(align)
        p.line_spacing = line_spacing
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        run = p.add_run()
        run.text = line
        set_run_font(
            run,
            font_name=font_name,
            size_pt=size_pt,
            color_hex=ink,
            bold=bold,
            italic=italic,
            letter_spacing_pt=letter_spacing_pt,
        )
    return tb


def add_rich_textbox(
    slide: Any,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    paragraphs: list[dict[str, Any]],
    *,
    default_font: str = "Segoe UI",
    default_size_pt: float = 13.0,
    default_color_hex: str | None = None,
    valign: MSO_ANCHOR = MSO_ANCHOR.TOP,
    margins: tuple[float, float, float, float] = (0.06, 0.06, 0.04, 0.04),
    role: str = "text",
) -> Any:
    """Create a multi-paragraph, multi-run rich textbox with zero inherited shadows."""
    tb = slide.shapes.add_textbox(
        Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
    )
    clear_shadow(tb)
    set_shape_role(tb, role)
    tf = tb.text_frame
    _configure_text_frame(tf, margins=margins, valign=valign)

    fallback_ink = default_color_hex or pal("INK_BODY")
    for p_idx, p_spec in enumerate(paragraphs):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.alignment = resolve_align(p_spec.get("align"), PP_ALIGN.LEFT)
        p.line_spacing = p_spec.get("line_spacing", 1.24)
        p.space_before = Pt(p_spec.get("space_before_pt", 0.0))
        p.space_after = Pt(p_spec.get("space_after_pt", 0.0))

        runs = p_spec.get("runs")
        if runs is None:
            runs = [
                {
                    "text": p_spec.get("text", ""),
                    "bold": p_spec.get("bold", False),
                    "italic": p_spec.get("italic", False),
                    "size_pt": p_spec.get("size_pt", default_size_pt),
                    "color_hex": p_spec.get("color_hex", fallback_ink),
                    "font_name": p_spec.get("font_name", default_font),
                    "letter_spacing_pt": p_spec.get("letter_spacing_pt"),
                }
            ]

        for r_spec in runs:
            run = p.add_run()
            run.text = str(r_spec.get("text", ""))
            set_run_font(
                run,
                font_name=r_spec.get("font_name", default_font),
                size_pt=float(r_spec.get("size_pt", default_size_pt)),
                color_hex=str(r_spec.get("color_hex", fallback_ink)),
                bold=bool(r_spec.get("bold", False)),
                italic=bool(r_spec.get("italic", False)),
                letter_spacing_pt=r_spec.get("letter_spacing_pt"),
            )
    return tb


def _fit_single_line_title_pt(title: str, font_name: str, max_w_pt: float = 844.0) -> float:
    """Choose the largest headline size (28 -> 20pt) that fits on one crisp line."""
    for candidate in (28.0, 26.0, 24.0, 22.0, 20.0):
        # Fast Pillow check on Windows/Linux standard fonts; falls back to heuristic.
        width_pt: float | None = None
        for fname in (f"{font_name.lower().replace(' ', '')}b.ttf", "segoeuib.ttf", "arialbd.ttf"):
            try:
                pil_font = ImageFont.truetype(fname, size=round(candidate))
                width_pt = float(pil_font.getlength(title))
                break
            except OSError:
                continue
        if width_pt is None:
            width_pt = len(title) * candidate * 0.56
        if width_pt <= max_w_pt:
            return candidate
    return 19.0


def add_header_chrome(
    slide: Any,
    breadcrumb: str,
    title: str,
    section_fg_hex: str,
    theme: ThemeConfig,
    slide_num: int | None = None,
) -> tuple[Any, Any]:
    """Render the invariant top-left breadcrumb and 1-line assertion headline."""
    bc_shape = add_textbox(
        slide,
        MARGIN_X,
        0.46,
        CONTENT_W,
        0.26,
        breadcrumb,
        font_name=theme.body_font,
        size_pt=11.5,
        color_hex=section_fg_hex,
        bold=True,
        line_spacing=1.15,
        margins=(0.0, 0.0, 0.02, 0.02),
        role="chrome",
    )

    title_size = _fit_single_line_title_pt(title, theme.heading_font)

    title_shape = add_textbox(
        slide,
        MARGIN_X,
        0.74,
        CONTENT_W,
        0.52,
        title,
        font_name=theme.heading_font,
        size_pt=title_size,
        color_hex=pal("INK_DARK"),
        bold=True,
        line_spacing=1.14,
        margins=(0.0, 0.0, 0.02, 0.02),
        role="chrome",
    )

    if theme.show_slide_numbers and slide_num is not None:
        add_textbox(
            slide,
            11.90,
            7.12,
            0.767,
            0.24,
            f"{slide_num:02d}",
            font_name=theme.body_font,
            size_pt=10.0,
            color_hex=pal("INK_MUTED"),
            bold=False,
            align=PP_ALIGN.RIGHT,
            margins=(0.0, 0.0, 0.01, 0.01),
            role="chrome",
        )
    return bc_shape, title_shape


def add_elevated_card(
    slide: Any,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    radius_in: float = 0.165,
    fill_hex: str | None = None,
    border_hex: str = "#E8EFF7",
    border_pt: float = 0.5,
    role: str = "card",
) -> Any:
    """Create an elevated #FFFFFF card with calibrated ambient drop shadow."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill_hex or pal("SURFACE_WHITE"))
    shape.line.color.rgb = rgb(border_hex)
    shape.line.width = Pt(border_pt)
    set_round_rect_radius(shape, radius_in, width_in, height_in)
    apply_ambient_shadow(shape)
    set_shape_role(shape, role)
    return shape


def add_pastel_card(
    slide: Any,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    bg_hex: str,
    *,
    radius_in: float = 0.130,
    border_hex: str | None = None,
    border_pt: float = 0.75,
    role: str = "container",
) -> Any:
    """Create a flush pastel container card with zero unintended shadows or borders."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(bg_hex)
    if border_hex:
        shape.line.color.rgb = rgb(border_hex)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    set_round_rect_radius(shape, radius_in, width_in, height_in)
    clear_shadow(shape)
    set_shape_role(shape, role)
    return shape


def add_pill_box(
    slide: Any,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    paragraphs: str | list[dict[str, Any]],
    *,
    bg_hex: str = "#FFFFFF",
    fg_hex: str = "#1E293B",
    font_name: str = "Segoe UI",
    size_pt: float = 14.0,
    bold: bool = True,
    italic: bool = False,
    radius_in: float = 0.095,
    align: str | PP_ALIGN = PP_ALIGN.LEFT,
    valign: MSO_ANCHOR = MSO_ANCHOR.MIDDLE,
    shadow: bool = False,
    border_hex: str | None = None,
    border_pt: float = 0.5,
    margins: tuple[float, float, float, float] = (0.20, 0.20, 0.06, 0.06),
    role: str = "pill",
) -> Any:
    """Create a calibrated rounded pill / banner holding text directly."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(bg_hex)
    if border_hex:
        shape.line.color.rgb = rgb(border_hex)
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    set_round_rect_radius(shape, radius_in, width_in, height_in)
    if shadow:
        apply_ambient_shadow(shape)
    else:
        clear_shadow(shape)
    set_shape_role(shape, role)

    tf = shape.text_frame
    _configure_text_frame(tf, margins=margins, valign=valign)

    if isinstance(paragraphs, str):
        para_specs = [
            {
                "text": line,
                "bold": bold,
                "italic": italic,
                "size_pt": size_pt,
                "color_hex": fg_hex,
                "align": align,
                "line_spacing": 1.18,
            }
            for line in (paragraphs.split("\n") if paragraphs else [""])
        ]
    else:
        para_specs = paragraphs

    for p_idx, p_spec in enumerate(para_specs):
        p = tf.paragraphs[0] if p_idx == 0 else tf.add_paragraph()
        p.alignment = resolve_align(p_spec.get("align", align))
        p.line_spacing = p_spec.get("line_spacing", 1.18)
        p.space_before = Pt(p_spec.get("space_before_pt", 0.0))
        p.space_after = Pt(p_spec.get("space_after_pt", 0.0))

        runs = p_spec.get("runs")
        if runs is None:
            runs = [
                {
                    "text": p_spec.get("text", ""),
                    "bold": p_spec.get("bold", bold),
                    "italic": p_spec.get("italic", italic),
                    "size_pt": p_spec.get("size_pt", size_pt),
                    "color_hex": p_spec.get("color_hex", fg_hex),
                }
            ]
        for r_spec in runs:
            run = p.add_run()
            run.text = str(r_spec.get("text", ""))
            set_run_font(
                run,
                font_name=r_spec.get("font_name", font_name),
                size_pt=float(r_spec.get("size_pt", size_pt)),
                color_hex=str(r_spec.get("color_hex", fg_hex)),
                bold=bool(r_spec.get("bold", bold)),
                italic=bool(r_spec.get("italic", italic)),
                letter_spacing_pt=r_spec.get("letter_spacing_pt"),
            )
    return shape


def add_divider(
    slide: Any,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float = 0.015,
    color_hex: str | None = None,
    role: str = "divider",
) -> Any:
    """Add a crisp flat hairline divider with zero drop shadow."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color_hex or pal("BORDER_HAIRLINE"))
    shape.line.fill.background()
    clear_shadow(shape)
    set_shape_role(shape, role)
    return shape


def add_arrow_connector(
    slide: Any,
    cx_in: float,
    cy_in: float,
    size_in: float = 0.30,
    color_hex: str = "#94A3B8",
    role: str = "arrow",
) -> Any:
    """Add a crisp horizontal right arrow centered at (cx_in, cy_in)."""
    try:
        arrow = insert_vector_icon(
            slide,
            "arrow-right",
            cx_in - size_in / 2.0,
            cy_in - size_in / 2.0,
            size_in,
            color_hex,
        )
    except Exception:
        w = size_in
        h = size_in * 0.62
        arrow = slide.shapes.add_shape(
            MSO_SHAPE.RIGHT_ARROW,
            Inches(cx_in - w / 2.0),
            Inches(cy_in - h / 2.0),
            Inches(w),
            Inches(h),
        )
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = rgb(color_hex)
        arrow.line.fill.background()
    clear_shadow(arrow)
    set_shape_role(arrow, role)
    return arrow


def _strip_default_table_style(table: Any) -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    if tbl_pr is None:
        return
    for attr in ("firstRow", "firstCol", "lastRow", "lastCol", "bandRow", "bandCol"):
        tbl_pr.set(attr, "0")
    style_id = tbl_pr.find(qn("a:tableStyleId"))
    if style_id is not None:
        style_id.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"


def add_styled_table(
    slide: Any,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    columns: list[str],
    rows: list[dict[str, Any]],
    *,
    font_name: str = "Segoe UI",
    header_bg_hex: str = "#E7F5FE",
    header_fg_hex: str | None = None,
    header_size_pt: float = 13.0,
    cell_size_pt: float = 12.5,
    col_widths: list[float] | None = None,
    col_aligns: list[str] | None = None,
    zebra: bool = True,
    margins: tuple[float, float, float, float] = (0.12, 0.12, 0.06, 0.06),
    role: str = "table",
) -> Any:
    """Render a clean Bento table with horizontal hairlines only and semantic row styling."""
    num_rows = 1 + len(rows)
    num_cols = len(columns)
    table_shape = slide.shapes.add_table(
        num_rows, num_cols, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
    )
    set_shape_role(table_shape, role)
    table = table_shape.table
    _strip_default_table_style(table)

    # Set column widths proportionally if given
    if col_widths and len(col_widths) == num_cols:
        total_w = sum(col_widths) or 1.0
        for c_idx, cw in enumerate(col_widths):
            table.columns[c_idx].width = Inches(width_in * (cw / total_w))
    else:
        even_w = width_in / max(1, num_cols)
        for c_idx in range(num_cols):
            table.columns[c_idx].width = Inches(even_w)

    row_h = height_in / max(1, num_rows)
    for r_idx in range(num_rows):
        table.rows[r_idx].height = Inches(row_h)

    dark_ink = pal("INK_DARK")
    body_ink = pal("INK_BODY")
    hairline = pal("BORDER_HAIRLINE")
    zebra_bg = pal("ZEBRA_GRAY")
    white_bg = pal("SURFACE_WHITE")

    # Header row
    for c_idx, col_title in enumerate(columns):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(header_bg_hex)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.text_frame.word_wrap = True
        set_cell_margins(cell, *margins)
        clear_cell_borders(cell)
        set_cell_bottom_border(cell, hairline, width_pt=0.75)

        p = cell.text_frame.paragraphs[0]
        default_align = "left" if c_idx == 0 else "center"
        align_str = col_aligns[c_idx] if col_aligns and c_idx < len(col_aligns) else default_align
        p.alignment = resolve_align(align_str)
        p.line_spacing = 1.15
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        run = p.add_run()
        run.text = str(col_title)
        set_run_font(
            run,
            font_name=font_name,
            size_pt=header_size_pt,
            color_hex=header_fg_hex or dark_ink,
            bold=True,
        )

    # Data rows
    for r_idx, row_spec in enumerate(rows):
        cells_data = row_spec.get("cells", [])
        cell_colors = row_spec.get("cell_colors") or {}
        row_bg = row_spec.get("bg_hex")
        if not row_bg:
            if row_spec.get("highlight"):
                row_bg = "#FFF4E6"
            elif zebra and (r_idx % 2 == 1):
                row_bg = zebra_bg
            else:
                row_bg = white_bg
        is_last = r_idx == len(rows) - 1

        for c_idx in range(num_cols):
            cell = table.cell(r_idx + 1, c_idx)
            raw_cell = cells_data[c_idx] if c_idx < len(cells_data) else ""
            col_override = cell_colors.get(c_idx) or cell_colors.get(str(c_idx))
            override_fg = resolve_semantic(col_override).fg_hex if col_override else None
            if isinstance(raw_cell, dict):
                cell_text = str(raw_cell.get("text", ""))
                cell_fg = raw_cell.get("color_hex") or override_fg or row_spec.get("fg_hex") or body_ink
                cell_bold = bool(raw_cell.get("bold", bool(override_fg) or row_spec.get("bold", False)))
                cell_bg = raw_cell.get("bg_hex") or row_bg
                default_align = "left" if c_idx == 0 else "center"
                align_str = raw_cell.get(
                    "align",
                    col_aligns[c_idx] if col_aligns and c_idx < len(col_aligns) else default_align,
                )
            else:
                cell_text = str(raw_cell)
                cell_fg = override_fg or row_spec.get("fg_hex") or (
                    "#C9440D" if row_spec.get("highlight") and c_idx == 0 else body_ink
                )
                cell_bold = bool(
                    row_spec.get("bold", False)
                    or bool(override_fg)
                    or (row_spec.get("highlight") and c_idx == 0)
                )
                cell_bg = row_bg
                default_align = "left" if c_idx == 0 else "center"
                align_str = (
                    col_aligns[c_idx] if col_aligns and c_idx < len(col_aligns) else default_align
                )

            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(cell_bg)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.text_frame.word_wrap = True
            set_cell_margins(cell, *margins)
            clear_cell_borders(cell)
            if not is_last:
                set_cell_bottom_border(cell, hairline, width_pt=0.75)

            p = cell.text_frame.paragraphs[0]
            p.alignment = resolve_align(align_str)
            p.line_spacing = 1.16
            p.space_before = Pt(0)
            p.space_after = Pt(0)
            run = p.add_run()
            run.text = cell_text
            set_run_font(
                run,
                font_name=font_name,
                size_pt=cell_size_pt,
                color_hex=cell_fg,
                bold=cell_bold,
            )
    return table_shape


def add_rounded_photo(
    slide: Any,
    image_path: Path,
    left_in: float,
    top_in: float,
    width_in: float,
    height_in: float,
    *,
    radius_in: float = 0.130,
    role: str = "image",
) -> Any:
    """Aspect-fit crop an image with Pillow and apply OOXML roundRect picture clipping."""
    target_w = max(240, int(round(width_in * 220)))
    target_h = max(180, int(round(height_in * 220)))
    with Image.open(image_path) as img:
        mode = "RGBA" if img.mode in ("RGBA", "LA") else "RGB"
        converted = img.convert(mode)
        fitted = ImageOps.fit(converted, (target_w, target_h), method=Image.Resampling.LANCZOS)
        buf = BytesIO()
        fitted.save(buf, format="PNG")
        buf.seek(0)

    pic = slide.shapes.add_picture(
        buf, Inches(left_in), Inches(top_in), Inches(width_in), Inches(height_in)
    )
    clip_picture_round_rect(pic, radius_in, width_in, height_in)
    clear_shadow(pic)
    set_shape_role(pic, role)
    return pic

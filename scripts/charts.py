"""Native editable Bento charts: horizontal track bars and rounded-top stacked columns."""

from __future__ import annotations

from typing import Any

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches

from scripts.components import add_divider, add_rich_textbox, add_textbox, pal
from scripts.theme import ThemeConfig, resolve_semantic, rgb
from scripts.xml_helpers import (
    clear_shadow,
    set_round_rect_radius,
    set_shape_role,
    set_top_round_rect_radius,
)


def _format_num(value: float) -> str:
    """Format numeric value concisely without trailing .0."""
    if abs(value - round(value)) < 1e-6:
        return str(int(round(value)))
    return f"{value:.1f}"


def _normalize_pct(item: dict[str, Any]) -> float:
    """Accept percentages in 0..100 or fractions in 0..1."""
    raw = float(item.get("pct", 0.0))
    val_lbl = str(item.get("value_label", "")).strip()
    if 0.0 < raw <= 1.0 and not val_lbl.startswith(("0.", "0,", "1%", "1 ", "1.0%", "1,0%")):
        raw *= 100.0
    return max(0.0, min(100.0, raw))


def render_horizontal_track_bars(
    slide: Any,
    bars: list[dict[str, Any]],
    *,
    theme: ThemeConfig,
    mode: str = "inline",
    x_in: float = 1.05,
    y_in: float = 1.92,
    w_in: float = 11.23,
    h_in: float = 3.80,
) -> None:
    """Render proportional pill progress bars inside muted gray tracks.

    - `mode="inline"`: Category label left, pill track center, value label right (Archetype 07).
    - `mode="above"`: Split label/value header above a full-width slim track (Archetype 10).
    """
    if not bars:
        return

    count = len(bars)
    row_slot_h = h_in / count
    track_gray = pal("TRACK_GRAY")
    ink_dark = pal("INK_DARK")

    if mode == "inline":
        track_h = min(0.44, max(0.32, row_slot_h * 0.58))
        track_radius = 0.095
        label_w = min(2.85, w_in * 0.255)
        val_w = min(1.85, w_in * 0.165)
        gap_x = 0.18
        track_x = x_in + label_w + gap_x
        track_w = w_in - label_w - val_w - 2 * gap_x
        val_x = track_x + track_w + gap_x

        for idx, item in enumerate(bars):
            pair = resolve_semantic(item.get("color", "blue"))
            pct = _normalize_pct(item)
            cy = y_in + row_slot_h * (idx + 0.5)
            bar_y = cy - track_h / 2.0

            add_textbox(
                slide,
                x_in,
                bar_y - 0.04,
                label_w,
                track_h + 0.08,
                str(item.get("label", "")),
                font_name=theme.body_font,
                size_pt=13.5,
                color_hex=ink_dark,
                bold=True,
                align=PP_ALIGN.LEFT,
                valign=MSO_ANCHOR.MIDDLE,
                margins=(0.02, 0.04, 0.02, 0.02),
                role="text",
            )

            track = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(track_x),
                Inches(bar_y),
                Inches(track_w),
                Inches(track_h),
            )
            track.fill.solid()
            track.fill.fore_color.rgb = rgb(track_gray)
            track.line.fill.background()
            set_round_rect_radius(track, track_radius, track_w, track_h)
            clear_shadow(track)
            set_shape_role(track, "track")

            if pct > 0:
                fill_w = max(0.24, track_w * (pct / 100.0))
                fill_w = min(track_w, fill_w)
                bar_r = min(track_radius, fill_w / 2.0)
                fill_bar = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE,
                    Inches(track_x),
                    Inches(bar_y),
                    Inches(fill_w),
                    Inches(track_h),
                )
                fill_bar.fill.solid()
                fill_bar.fill.fore_color.rgb = rgb(pair.bar_hex)
                fill_bar.line.fill.background()
                set_round_rect_radius(fill_bar, bar_r, fill_w, track_h)
                clear_shadow(fill_bar)
                set_shape_role(fill_bar, "bar")

            add_textbox(
                slide,
                val_x,
                bar_y - 0.04,
                val_w,
                track_h + 0.08,
                str(item.get("value_label", f"{pct:.1f}%")),
                font_name=theme.body_font,
                size_pt=13.5,
                color_hex=pair.fg_hex,
                bold=True,
                align=PP_ALIGN.RIGHT,
                valign=MSO_ANCHOR.MIDDLE,
                margins=(0.02, 0.02, 0.02, 0.02),
                role="text",
            )
        return

    # mode == "above" (Archetype 10)
    track_h = 0.25
    track_radius = 0.065
    for idx, item in enumerate(bars):
        pair = resolve_semantic(item.get("color", "blue"))
        pct = _normalize_pct(item)
        row_y = y_in + idx * row_slot_h
        is_top = bool(item.get("highlight", idx == 0))
        label_color = pair.fg_hex if is_top else ink_dark

        left_w = w_in * 0.64
        right_w = w_in - left_w - 0.12
        add_textbox(
            slide,
            x_in,
            row_y,
            left_w,
            0.30,
            str(item.get("label", "")),
            font_name=theme.body_font,
            size_pt=13.0,
            color_hex=label_color,
            bold=True,
            align=PP_ALIGN.LEFT,
            valign=MSO_ANCHOR.BOTTOM,
            margins=(0.0, 0.04, 0.01, 0.01),
            role="text",
        )
        add_textbox(
            slide,
            x_in + left_w + 0.12,
            row_y,
            right_w,
            0.30,
            str(item.get("value_label", f"{pct:.1f}%")),
            font_name=theme.body_font,
            size_pt=13.0,
            color_hex=pair.fg_hex,
            bold=True,
            align=PP_ALIGN.RIGHT,
            valign=MSO_ANCHOR.BOTTOM,
            margins=(0.04, 0.0, 0.01, 0.01),
            role="text",
        )

        bar_y = row_y + 0.35
        track = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(x_in),
            Inches(bar_y),
            Inches(w_in),
            Inches(track_h),
        )
        track.fill.solid()
        track.fill.fore_color.rgb = rgb(track_gray)
        track.line.fill.background()
        set_round_rect_radius(track, track_radius, w_in, track_h)
        clear_shadow(track)
        set_shape_role(track, "track")

        if pct > 0:
            fill_w = min(w_in, max(0.18, w_in * (pct / 100.0)))
            bar_r = min(track_radius, fill_w / 2.0)
            fill_bar = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                Inches(x_in),
                Inches(bar_y),
                Inches(fill_w),
                Inches(track_h),
            )
            fill_bar.fill.solid()
            fill_bar.fill.fore_color.rgb = rgb(pair.bar_hex)
            fill_bar.line.fill.background()
            set_round_rect_radius(fill_bar, bar_r, fill_w, track_h)
            clear_shadow(fill_bar)
            set_shape_role(fill_bar, "bar")


def render_stacked_column_chart(
    slide: Any,
    columns: list[dict[str, Any]],
    *,
    theme: ThemeConfig,
    x_left_in: float = 1.05,
    x_right_in: float = 12.28,
    y_top_limit_in: float = 2.60,
    y_base_in: float = 5.16,
    series_a_hex: str = "#74C0FC",
    series_b_hex: str = "#FFC078",
    y_max: float | None = None,
) -> None:
    """Render native editable stacked columns with rounded top corners via ROUND_2_SAME_RECTANGLE."""
    if not columns:
        return

    chart_w = x_right_in - x_left_in
    chart_h = y_base_in - y_top_limit_in
    n = len(columns)

    # Baseline axis line
    add_divider(slide, x_left_in, y_base_in, chart_w, height_in=0.018, color_hex="#CBD5E1")

    totals = [
        max(0.0, float(col.get("series_a", 0.0))) + max(0.0, float(col.get("series_b", 0.0)))
        for col in columns
    ]
    max_val = float(y_max) if y_max else max(totals or [1.0]) * 1.12
    if max_val <= 0:
        max_val = 1.0

    slot_w = chart_w / n
    bar_w = min(0.76, max(0.38, slot_w * 0.48))
    top_radius = 0.070

    ink_dark = pal("INK_DARK")
    ink_body = pal("INK_BODY")

    for idx, col in enumerate(columns):
        val_a = max(0.0, float(col.get("series_a", 0.0)))
        val_b = max(0.0, float(col.get("series_b", 0.0)))
        h_a = chart_h * (val_a / max_val)
        h_b = chart_h * (val_b / max_val)
        total_h = h_a + h_b

        cx = x_left_in + slot_w * (idx + 0.5)
        bar_x = cx - bar_w / 2.0

        hl_name = col.get("highlight_color")
        hl_pair = resolve_semantic(hl_name) if hl_name else None
        color_a = hl_pair.bar_hex if hl_pair else series_a_hex
        color_b = series_b_hex
        label_fg = hl_pair.fg_hex if hl_pair else ink_dark
        sub_fg = hl_pair.fg_hex if hl_pair else ink_body

        # Bottom segment A
        if h_a > 0.01:
            seg_a_top = y_base_in - h_a
            if h_b <= 0.01:
                seg_a = slide.shapes.add_shape(
                    MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
                    Inches(bar_x),
                    Inches(seg_a_top),
                    Inches(bar_w),
                    Inches(h_a),
                )
                set_top_round_rect_radius(seg_a, top_radius, bar_w, h_a)
            else:
                seg_a = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    Inches(bar_x),
                    Inches(seg_a_top),
                    Inches(bar_w),
                    Inches(h_a),
                )
            seg_a.fill.solid()
            seg_a.fill.fore_color.rgb = rgb(color_a)
            seg_a.line.fill.background()
            clear_shadow(seg_a)
            set_shape_role(seg_a, "bar")

        # Top segment B (always rounded top corners)
        if h_b > 0.01:
            seg_b_top = y_base_in - h_a - h_b
            seg_b = slide.shapes.add_shape(
                MSO_SHAPE.ROUND_2_SAME_RECTANGLE,
                Inches(bar_x),
                Inches(seg_b_top),
                Inches(bar_w),
                Inches(h_b),
            )
            set_top_round_rect_radius(seg_b, top_radius, bar_w, h_b)
            seg_b.fill.solid()
            seg_b.fill.fore_color.rgb = rgb(color_b)
            seg_b.line.fill.background()
            clear_shadow(seg_b)
            set_shape_role(seg_b, "bar")

        # Total value label above bar
        total_str = str(col.get("total_label", _format_num(val_a + val_b)))
        label_w = max(bar_w + 0.34, slot_w * 0.92)
        y_col_top = y_base_in - total_h
        add_textbox(
            slide,
            cx - label_w / 2.0,
            max(2.04, y_col_top - 0.36),
            label_w,
            0.30,
            total_str,
            font_name=theme.body_font,
            size_pt=11.5,
            color_hex=label_fg,
            bold=True,
            align=PP_ALIGN.CENTER,
            valign=MSO_ANCHOR.BOTTOM,
            margins=(0.01, 0.01, 0.01, 0.01),
            role="text",
        )

        # 2-line X-axis label below baseline
        axis_title = str(col.get("label", ""))
        axis_sub = str(col.get("sublabel", ""))
        axis_paras = [
            {
                "text": axis_title,
                "bold": True,
                "size_pt": 11.5,
                "color_hex": label_fg,
                "align": "center",
                "line_spacing": 1.15,
            }
        ]
        if axis_sub:
            axis_paras.append(
                {
                    "text": axis_sub,
                    "bold": bool(hl_pair),
                    "size_pt": 10.5,
                    "color_hex": sub_fg,
                    "align": "center",
                    "line_spacing": 1.15,
                    "space_before_pt": 1.5,
                }
            )
        add_rich_textbox(
            slide,
            cx - slot_w * 0.48,
            y_base_in + 0.10,
            slot_w * 0.96,
            0.70,
            axis_paras,
            default_font=theme.body_font,
            margins=(0.02, 0.02, 0.02, 0.02),
            role="text",
        )

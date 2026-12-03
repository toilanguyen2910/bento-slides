"""Layout registry and renderers for all 13 Bento Soft-Card slide archetypes."""

from __future__ import annotations

from collections.abc import Callable
from pathlib import Path
from typing import Any

from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches

from scripts import charts
from scripts.components import (
    add_arrow_connector,
    add_divider,
    add_elevated_card,
    add_header_chrome,
    add_pastel_card,
    add_pill_box,
    add_rich_textbox,
    add_rounded_photo,
    add_styled_table,
    add_textbox,
    pal,
    set_slide_background,
)
from scripts.icons import insert_vector_icon
from scripts.theme import (
    COVER_MARGIN_X,
    MARGIN_X,
    ThemeConfig,
    resolve_semantic,
    rgb,
    section_pair,
)
from scripts.xml_helpers import clear_shadow, set_round_rect_radius, set_shape_role

ARCHETYPE_NAMES: tuple[str, ...] = (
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


def _resolve_asset(path_str: str | None, base_dir: Path | None) -> Path | None:
    if not path_str:
        return None
    raw = Path(path_str)
    if raw.is_absolute() and raw.exists():
        return raw
    candidates: list[Path] = []
    if base_dir is not None:
        candidates.append(base_dir / raw)
        candidates.append(base_dir.parent / raw)
    repo_root = Path(__file__).resolve().parent.parent
    candidates.append(repo_root / raw)
    candidates.append(Path.cwd() / raw)
    for cand in candidates:
        if cand.exists() and cand.is_file():
            return cand
    return None


def _build_breadcrumb(spec: dict[str, Any]) -> str:
    if spec.get("breadcrumb"):
        return str(spec["breadcrumb"])
    sec_label = str(spec.get("section_label", "")).strip()
    micro = str(spec.get("micro_topic", "")).strip()
    if sec_label and micro:
        return f"{sec_label} • {micro}"
    return sec_label or micro or "Presentation"


def _slide_section_pair(spec: dict[str, Any], theme: ThemeConfig) -> Any:
    if spec.get("section_color"):
        return resolve_semantic(spec["section_color"])
    sec_num = int(spec.get("section", 1) or 1)
    return section_pair(sec_num, theme)


def _parse_bullet_runs(item: str | dict[str, Any], dark_ink: str, body_ink: str) -> list[dict[str, Any]]:
    if isinstance(item, dict):
        lead = str(item.get("lead", item.get("bold", ""))).strip()
        detail = str(item.get("text", item.get("detail", ""))).strip()
        if lead and detail:
            sep = "" if lead.endswith((":", "—", "-")) else ": "
            return [
                {"text": f"• {lead}{sep}", "bold": True, "color_hex": dark_ink, "size_pt": 13.0},
                {"text": detail, "bold": False, "color_hex": body_ink, "size_pt": 13.0},
            ]
        return [{"text": f"• {lead or detail}", "bold": False, "color_hex": body_ink, "size_pt": 13.0}]

    raw = str(item).strip()
    if ":" in raw and raw.index(":") < 38:
        lead, rest = raw.split(":", 1)
        return [
            {"text": f"• {lead.strip()}: ", "bold": True, "color_hex": dark_ink, "size_pt": 13.0},
            {"text": rest.strip(), "bold": False, "color_hex": body_ink, "size_pt": 13.0},
        ]
    return [{"text": f"• {raw}", "bold": False, "color_hex": body_ink, "size_pt": 13.0}]


def render_cover_hero(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 01: Dark navy asymmetric hero cover."""
    set_slide_background(slide, pal("SURFACE_NAVY"))
    x0 = COVER_MARGIN_X

    if spec.get("top_left"):
        add_textbox(
            slide,
            x0,
            0.56,
            7.20,
            0.34,
            str(spec["top_left"]),
            font_name=theme.body_font,
            size_pt=12.5,
            color_hex=pal("INK_ON_DARK_BLUE"),
            bold=True,
            role="chrome",
        )
    if spec.get("top_right"):
        add_textbox(
            slide,
            8.15,
            0.56,
            4.433,
            0.34,
            str(spec["top_right"]),
            font_name=theme.body_font,
            size_pt=12.5,
            color_hex=pal("INK_ON_DARK_GOLD"),
            bold=True,
            align=PP_ALIGN.RIGHT,
            role="chrome",
        )

    if spec.get("eyebrow"):
        add_textbox(
            slide,
            x0,
            2.38,
            11.40,
            0.36,
            str(spec["eyebrow"]).upper(),
            font_name=theme.body_font,
            size_pt=13.5,
            color_hex=pal("INK_ON_DARK_MINT"),
            bold=True,
            letter_spacing_pt=0.7,
            role="text",
        )

    title_text = str(spec.get("title", ""))
    title_size = 42.0 if len(title_text) <= 78 else 36.0
    add_textbox(
        slide,
        x0,
        2.82,
        11.40,
        1.56,
        title_text,
        font_name=theme.heading_font,
        size_pt=title_size,
        color_hex=pal("INK_ON_DARK_HERO"),
        bold=True,
        line_spacing=1.15,
        role="text",
    )

    if spec.get("subtitle"):
        add_textbox(
            slide,
            x0,
            4.48,
            11.00,
            0.76,
            str(spec["subtitle"]),
            font_name=theme.body_font,
            size_pt=18.0,
            color_hex=pal("INK_ON_DARK_BLUE"),
            bold=False,
            line_spacing=1.25,
            role="text",
        )

    add_divider(slide, x0, 6.46, 11.833, height_in=0.015, color_hex="#2E416B")

    if spec.get("bottom_left"):
        add_textbox(
            slide,
            x0,
            6.66,
            7.20,
            0.34,
            str(spec["bottom_left"]),
            font_name=theme.body_font,
            size_pt=12.5,
            color_hex=pal("INK_ON_DARK_GOLD"),
            bold=True,
            role="chrome",
        )
    if spec.get("bottom_right"):
        add_textbox(
            slide,
            8.15,
            6.66,
            4.433,
            0.34,
            str(spec["bottom_right"]),
            font_name=theme.body_font,
            size_pt=12.5,
            color_hex="#C6D8F0",
            bold=False,
            align=PP_ALIGN.RIGHT,
            role="chrome",
        )


def render_table_plus_agenda(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 02: Left elevated table card + right pastel agenda pill stack."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    left_cfg = spec.get("left_card", {})
    left_pair = resolve_semantic(left_cfg.get("color", "blue"))
    add_elevated_card(slide, MARGIN_X, 2.04, 6.28, 4.30, radius_in=0.165, role="card")
    add_textbox(
        slide,
        0.98,
        2.28,
        5.65,
        0.38,
        str(left_cfg.get("title", "")),
        font_name=theme.heading_font,
        size_pt=16.5,
        color_hex=left_pair.fg_hex,
        bold=True,
        role="text",
    )
    tbl_cfg = left_cfg.get("table", {})
    raw_rows = tbl_cfg.get("rows", [])
    norm_rows = [
        r if isinstance(r, dict) else {"cells": list(r)}
        for r in raw_rows
    ]
    add_styled_table(
        slide,
        0.98,
        2.78,
        5.65,
        3.26,
        list(tbl_cfg.get("columns", [])),
        norm_rows,
        font_name=theme.body_font,
        header_bg_hex=left_pair.bg_hex,
        col_widths=tbl_cfg.get("col_widths"),
        col_aligns=tbl_cfg.get("col_aligns"),
        header_size_pt=12.5,
        cell_size_pt=12.0,
    )

    right_cfg = spec.get("right_agenda", {})
    right_pair = resolve_semantic(right_cfg.get("color", "lavender"))
    add_pastel_card(slide, 7.30, 1.92, 5.366, 4.54, right_pair.bg_hex, radius_in=0.150)
    add_textbox(
        slide,
        7.62,
        2.16,
        4.72,
        0.38,
        str(right_cfg.get("title", "")),
        font_name=theme.heading_font,
        size_pt=16.5,
        color_hex=right_pair.fg_hex,
        bold=True,
        role="text",
    )

    items = right_cfg.get("items", [])
    n_items = max(1, len(items))
    avail_h = 3.54
    gap = 0.14 if n_items <= 5 else 0.10
    pill_h = min(0.62, (avail_h - gap * max(0, n_items - 1)) / n_items)
    start_y = 2.68

    for idx, item in enumerate(items):
        if isinstance(item, dict):
            label = str(item.get("text", item.get("label", "")))
            p_color = resolve_semantic(item["color"]) if item.get("color") else section_pair(idx + 1, theme)
        else:
            label = str(item)
            p_color = section_pair(idx + 1, theme)

        py = start_y + idx * (pill_h + gap)
        add_pill_box(
            slide,
            7.62,
            py,
            4.72,
            pill_h,
            label,
            bg_hex=pal("SURFACE_WHITE"),
            fg_hex=p_color.fg_hex,
            font_name=theme.body_font,
            size_pt=13.5 if n_items <= 5 else 12.5,
            bold=True,
            radius_in=0.095,
            align=PP_ALIGN.LEFT,
            shadow=False,
        )


def render_rationale_photo_objectives(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 03: Left rationale + rounded photo vs right numbered objective pills."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    top_cfg = spec.get("left_top", {})
    top_pair = resolve_semantic(top_cfg.get("color", "peach"))
    add_pastel_card(slide, MARGIN_X, 1.54, 6.08, 2.74, top_pair.bg_hex, radius_in=0.130)
    add_textbox(
        slide,
        0.95,
        1.76,
        5.52,
        0.36,
        str(top_cfg.get("title", "")),
        font_name=theme.heading_font,
        size_pt=16.5,
        color_hex=top_pair.fg_hex,
        bold=True,
        role="text",
    )

    dark_ink = pal("INK_DARK")
    body_ink = pal("INK_BODY")
    bullets = top_cfg.get("bullets", [])
    bullet_paras = [
        {
            "runs": _parse_bullet_runs(b, dark_ink, body_ink),
            "line_spacing": 1.24,
            "space_after_pt": 6.0 if i < len(bullets) - 1 else 0.0,
        }
        for i, b in enumerate(bullets)
    ]
    if bullet_paras:
        add_rich_textbox(
            slide,
            0.95,
            2.18,
            5.52,
            1.96,
            bullet_paras,
            default_font=theme.body_font,
            role="text",
        )

    bot_cfg = spec.get("left_bottom", {})
    resolved_img = _resolve_asset(bot_cfg.get("image"), base_dir)
    if resolved_img is not None:
        add_rounded_photo(slide, resolved_img, MARGIN_X, 4.46, 6.08, 2.36, radius_in=0.130)
    else:
        fb_pair = resolve_semantic(bot_cfg.get("color", "green"))
        add_pastel_card(slide, MARGIN_X, 4.46, 6.08, 2.36, fb_pair.bg_hex, radius_in=0.130)
        stats = bot_cfg.get("fallback_stats", [])[:2]
        if stats:
            pill_w = 2.66
            for i, st in enumerate(stats):
                sp = resolve_semantic(st.get("color", "green" if i == 0 else "blue"))
                px = MARGIN_X + 0.28 + i * (pill_w + 0.20)
                add_pill_box(
                    slide,
                    px,
                    4.76,
                    pill_w,
                    1.76,
                    [
                        {
                            "text": str(st.get("value", "")),
                            "bold": True,
                            "size_pt": 28.0,
                            "color_hex": sp.fg_hex,
                            "align": "center",
                        },
                        {
                            "text": str(st.get("label", "")),
                            "bold": False,
                            "size_pt": 12.5,
                            "color_hex": body_ink,
                            "align": "center",
                            "space_before_pt": 4.0,
                        },
                    ],
                    bg_hex=pal("SURFACE_WHITE"),
                    radius_in=0.100,
                )

    right_cfg = spec.get("right_card", {})
    right_pair = resolve_semantic(right_cfg.get("color", "blue"))
    add_pastel_card(slide, 7.05, 1.82, 5.616, 4.70, right_pair.bg_hex, radius_in=0.140)
    add_textbox(
        slide,
        7.36,
        2.08,
        5.00,
        0.36,
        str(right_cfg.get("title", "")),
        font_name=theme.heading_font,
        size_pt=16.5,
        color_hex=right_pair.fg_hex,
        bold=True,
        role="text",
    )

    objs = right_cfg.get("objectives", right_cfg.get("items", []))
    n_objs = max(1, len(objs))
    avail_h = 3.70
    gap = 0.16
    pill_h = min(0.76, (avail_h - gap * max(0, n_objs - 1)) / n_objs)
    for idx, obj in enumerate(objs):
        text = str(obj.get("text", obj.get("title", "")) if isinstance(obj, dict) else obj).strip()
        if not (text[:2].isdigit() and text[1:2] in (".", ")")):
            text = f"{idx + 1}. {text}"
        add_pill_box(
            slide,
            7.36,
            2.58 + idx * (pill_h + gap),
            5.00,
            pill_h,
            text,
            bg_hex=pal("SURFACE_WHITE"),
            fg_hex=dark_ink,
            font_name=theme.body_font,
            size_pt=13.5,
            bold=True,
            radius_in=0.095,
            align=PP_ALIGN.LEFT,
        )


def render_process_formula_vs_severity_table(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 04: Process flow + equation pill vs full-row severity-tinted table."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    left_cfg = spec.get("left_card", {})
    left_pair = resolve_semantic(left_cfg.get("color", "green"))
    add_pastel_card(slide, MARGIN_X, 2.02, 5.60, 4.18, left_pair.bg_hex, radius_in=0.160)
    add_textbox(
        slide,
        0.98,
        2.26,
        4.98,
        0.36,
        str(left_cfg.get("title", "")),
        font_name=theme.heading_font,
        size_pt=16.5,
        color_hex=left_pair.fg_hex,
        bold=True,
        role="text",
    )

    nodes = left_cfg.get("nodes", [])[:3]
    node_defaults = [
        (pal("SURFACE_WHITE"), resolve_semantic("blue").fg_hex),
        (resolve_semantic("peach").bg_hex, resolve_semantic("peach").fg_hex),
        (resolve_semantic("blue").bg_hex, resolve_semantic("green").fg_hex),
    ]
    node_xs = [0.98, 2.76, 4.54]
    node_w = 1.42
    node_y = 2.78
    node_h = 0.96
    dark_ink = pal("INK_DARK")

    for idx, node in enumerate(nodes):
        def_bg, def_sub = node_defaults[idx]
        if node.get("color"):
            npair = resolve_semantic(node["color"])
            nbg = pal("SURFACE_WHITE") if node.get("color") == "white" else npair.bg_hex
            nsub = npair.fg_hex
        else:
            nbg, nsub = def_bg, def_sub
        add_pill_box(
            slide,
            node_xs[idx],
            node_y,
            node_w,
            node_h,
            [
                {
                    "text": str(node.get("title", node.get("label", ""))),
                    "bold": True,
                    "size_pt": 12.5,
                    "color_hex": dark_ink,
                    "align": "center",
                    "line_spacing": 1.12,
                },
                {
                    "text": str(node.get("subtitle", node.get("sublabel", ""))),
                    "bold": True,
                    "size_pt": 11.5,
                    "color_hex": nsub,
                    "align": "center",
                    "line_spacing": 1.12,
                    "space_before_pt": 3.0,
                },
            ],
            bg_hex=nbg,
            radius_in=0.100,
            margins=(0.08, 0.08, 0.06, 0.06),
        )
        if idx < len(nodes) - 1:
            gap_cx = (node_xs[idx] + node_w + node_xs[idx + 1]) / 2.0
            add_arrow_connector(
                slide, gap_cx, node_y + node_h / 2.0, size_in=0.24, color_hex=left_pair.fg_hex
            )

    if left_cfg.get("equation"):
        add_pill_box(
            slide,
            0.98,
            3.96,
            4.98,
            0.78,
            str(left_cfg["equation"]),
            bg_hex=pal("SURFACE_WHITE"),
            fg_hex=dark_ink,
            font_name=theme.body_font,
            size_pt=14.5,
            bold=True,
            italic=True,
            radius_in=0.100,
            align=PP_ALIGN.CENTER,
        )

    if left_cfg.get("caption"):
        add_textbox(
            slide,
            0.98,
            4.92,
            4.98,
            1.06,
            str(left_cfg["caption"]),
            font_name=theme.body_font,
            size_pt=12.5,
            color_hex=dark_ink,
            bold=False,
            line_spacing=1.24,
            role="text",
        )

    right_cfg = spec.get("right_card", {})
    add_elevated_card(slide, 6.60, 1.98, 6.066, 4.24, radius_in=0.165, role="card")
    add_textbox(
        slide,
        6.92,
        2.24,
        5.42,
        0.36,
        str(right_cfg.get("title", "")),
        font_name=theme.heading_font,
        size_pt=16.5,
        color_hex=dark_ink,
        bold=True,
        role="text",
    )

    sev_rows: list[dict[str, Any]] = []
    for raw_row in right_cfg.get("rows", []):
        sev = raw_row.get("severity")
        cells = list(raw_row.get("cells", []))
        if sev:
            sp = resolve_semantic(sev)
            styled_cells: list[Any] = []
            for c_i, c_val in enumerate(cells):
                if isinstance(c_val, dict):
                    styled_cells.append(c_val)
                elif c_i == 0:
                    styled_cells.append({"text": str(c_val), "color_hex": sp.fg_hex, "bold": True})
                else:
                    styled_cells.append({"text": str(c_val), "color_hex": dark_ink, "bold": False})
            sev_rows.append({"cells": styled_cells, "bg_hex": sp.bg_hex})
        else:
            sev_rows.append(raw_row)

    add_styled_table(
        slide,
        6.92,
        2.74,
        5.42,
        3.22,
        list(right_cfg.get("columns", [])),
        sev_rows,
        font_name=theme.body_font,
        header_bg_hex=pal("TRACK_GRAY"),
        col_widths=right_cfg.get("col_widths"),
        col_aligns=right_cfg.get("col_aligns"),
        header_size_pt=12.5,
        cell_size_pt=12.0,
        zebra=False,
    )


def render_bento_2x2_to_target(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 05: 2x2 icon bento grid -> arrow -> dark navy dependent variable card."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    cards = spec.get("cards", [])[:4]
    default_colors = ["blue", "green", "lavender", "peach"]
    positions = [
        (MARGIN_X, 2.30),
        (4.667, 2.30),
        (MARGIN_X, 4.26),
        (4.667, 4.26),
    ]
    card_w = 3.72
    card_h = 1.68
    dark_ink = pal("INK_DARK")
    body_ink = pal("INK_BODY")

    for idx, card in enumerate(cards):
        cx, cy = positions[idx]
        cpair = resolve_semantic(card.get("color", default_colors[idx]))
        add_pastel_card(slide, cx, cy, card_w, card_h, cpair.bg_hex, radius_in=0.130)

        icon_shape = insert_vector_icon(
            slide,
            str(card.get("icon", "sparkles")),
            cx + 0.24,
            cy + 0.24,
            0.28,
            cpair.fg_hex,
        )
        clear_shadow(icon_shape)
        set_shape_role(icon_shape, "icon")

        add_textbox(
            slide,
            cx + 0.62,
            cy + 0.20,
            2.88,
            0.56,
            str(card.get("title", "")),
            font_name=theme.heading_font,
            size_pt=14.0,
            color_hex=dark_ink,
            bold=True,
            line_spacing=1.16,
            margins=(0.02, 0.02, 0.02, 0.02),
            role="text",
        )
        add_textbox(
            slide,
            cx + 0.62,
            cy + 0.80,
            2.88,
            0.74,
            str(card.get("description", "")),
            font_name=theme.body_font,
            size_pt=12.0,
            color_hex=body_ink,
            bold=False,
            line_spacing=1.22,
            margins=(0.02, 0.02, 0.02, 0.02),
            role="text",
        )

    add_arrow_connector(slide, 8.813, 4.12, size_in=0.36, color_hex=resolve_semantic("blue").fg_hex)

    target = spec.get("target", {})
    add_pastel_card(
        slide,
        9.24,
        3.00,
        3.426,
        2.24,
        pal("SURFACE_NAVY"),
        radius_in=0.140,
        role="container",
    )
    target_paras: list[dict[str, Any]] = []
    if target.get("eyebrow"):
        target_paras.append(
            {
                "text": str(target["eyebrow"]).upper(),
                "bold": True,
                "size_pt": 10.5,
                "color_hex": pal("INK_ON_DARK_GOLD"),
                "letter_spacing_pt": 0.4,
                "line_spacing": 1.15,
            }
        )
    target_paras.append(
        {
            "text": str(target.get("title", "")),
            "bold": True,
            "size_pt": 19.0,
            "color_hex": pal("SURFACE_WHITE"),
            "line_spacing": 1.16,
            "space_before_pt": 8.0 if target_paras else 0.0,
        }
    )
    formula = target.get("formula", target.get("summary", ""))
    if formula:
        target_paras.append(
            {
                "text": str(formula),
                "bold": False,
                "size_pt": 12.0,
                "color_hex": pal("INK_ON_DARK_BODY"),
                "line_spacing": 1.24,
                "space_before_pt": 8.0,
            }
        )
    add_rich_textbox(
        slide,
        9.50,
        3.22,
        2.90,
        1.80,
        target_paras,
        default_font=theme.body_font,
        valign=MSO_ANCHOR.MIDDLE,
        role="text",
    )


def render_pipeline_4step_stat_strip(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 06: 4-step horizontal pastel pipeline + full-width bottom white stat strip."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    steps = spec.get("steps", [])[:4]
    default_colors = ["blue", "peach", "lavender", "green"]
    xs = [0.667, 3.800, 6.933, 10.067]
    card_w = 2.60
    card_y = 2.54
    card_h = 2.10
    dark_ink = pal("INK_DARK")
    body_ink = pal("INK_BODY")

    for idx, step in enumerate(steps):
        spair = resolve_semantic(step.get("color", default_colors[idx]))
        cx = xs[idx]
        add_pastel_card(slide, cx, card_y, card_w, card_h, spair.bg_hex, radius_in=0.130)

        paras: list[dict[str, Any]] = []
        if step.get("eyebrow"):
            paras.append(
                {
                    "text": str(step["eyebrow"]).upper(),
                    "bold": True,
                    "size_pt": 10.5,
                    "color_hex": spair.fg_hex,
                    "letter_spacing_pt": 0.4,
                    "line_spacing": 1.15,
                }
            )
        paras.append(
            {
                "text": str(step.get("title", "")),
                "bold": True,
                "size_pt": 15.0,
                "color_hex": dark_ink,
                "line_spacing": 1.18,
                "space_before_pt": 6.0 if paras else 0.0,
            }
        )
        if step.get("description"):
            paras.append(
                {
                    "text": str(step["description"]),
                    "bold": False,
                    "size_pt": 12.5,
                    "color_hex": body_ink,
                    "line_spacing": 1.24,
                    "space_before_pt": 6.0,
                }
            )
        add_rich_textbox(
            slide,
            cx + 0.22,
            card_y + 0.20,
            card_w - 0.44,
            card_h - 0.40,
            paras,
            default_font=theme.body_font,
            role="text",
        )
        if idx < len(steps) - 1:
            gap_cx = (cx + card_w + xs[idx + 1]) / 2.0
            add_arrow_connector(slide, gap_cx, card_y + card_h / 2.0, size_in=0.30, color_hex="#94A3B8")

    strip = spec.get("stat_strip", {})
    add_elevated_card(slide, MARGIN_X, 5.04, 12.00, 0.74, radius_in=0.100, role="card")
    add_divider(slide, 6.66, 5.18, 0.016, height_in=0.46, color_hex=pal("BORDER_HAIRLINE"))

    for side_key, tx, tw, def_color in (
        ("left", 0.92, 5.58, "blue"),
        ("right", 6.84, 5.58, "peach"),
    ):
        side = strip.get(side_key, {})
        if isinstance(side, str):
            prefix, val = (side.split(":", 1) + [""])[:2] if ":" in side else ("", side)
            side_pair = resolve_semantic(def_color)
        else:
            prefix = str(side.get("prefix", ""))
            val = str(side.get("value", ""))
            side_pair = resolve_semantic(side.get("color", def_color))
        runs: list[dict[str, Any]] = []
        if prefix:
            sep = "" if prefix.endswith(":") else ": "
            runs.append(
                {"text": f"{prefix}{sep}", "bold": True, "color_hex": side_pair.fg_hex, "size_pt": 13.0}
            )
        if val:
            runs.append({"text": val.strip(), "bold": False, "color_hex": dark_ink, "size_pt": 13.0})
        if runs:
            add_rich_textbox(
                slide,
                tx,
                5.13,
                tw,
                0.56,
                [{"runs": runs, "align": "center", "line_spacing": 1.18}],
                default_font=theme.body_font,
                valign=MSO_ANCHOR.MIDDLE,
                role="text",
            )


def render_horizontal_track_bars(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 07: Elevated white card with pill progress bars in gray tracks + split takeaway."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    add_elevated_card(slide, MARGIN_X, 1.44, 12.00, 5.52, radius_in=0.165, role="card")
    charts.render_horizontal_track_bars(
        slide,
        list(spec.get("bars", [])),
        theme=theme,
        mode="inline",
        x_in=1.05,
        y_in=1.84,
        w_in=11.23,
        h_in=3.82,
    )

    add_divider(slide, 1.05, 5.92, 11.23, height_in=0.014, color_hex=pal("BORDER_HAIRLINE"))

    footer_left = str(spec.get("footer_left", spec.get("takeaway_left", ""))).strip()
    footer_right = str(spec.get("footer_right", spec.get("takeaway_right", ""))).strip()
    right_pair = resolve_semantic(spec.get("footer_right_color", "peach"))

    if footer_left:
        add_textbox(
            slide,
            1.05,
            6.10,
            5.55,
            0.58,
            footer_left,
            font_name=theme.body_font,
            size_pt=13.0,
            color_hex="#475569",
            bold=False,
            valign=MSO_ANCHOR.MIDDLE,
            role="text",
        )
    if footer_right:
        add_textbox(
            slide,
            6.75,
            6.10,
            5.53,
            0.58,
            footer_right,
            font_name=theme.body_font,
            size_pt=13.5,
            color_hex=right_pair.fg_hex,
            bold=True,
            align=PP_ALIGN.RIGHT,
            valign=MSO_ANCHOR.MIDDLE,
            role="text",
        )


def render_stacked_column_chart(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 08: Elevated card with legend + KPI strip + rounded-top stacked columns + callout."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    add_elevated_card(slide, MARGIN_X, 1.40, 12.00, 5.62, radius_in=0.165, role="card")

    legend = spec.get("legend", [])
    def_a = resolve_semantic("blue").bar_hex
    def_b = resolve_semantic("peach").bar_alt_hex
    sw_a_hex = str(legend[0].get("color_hex") or resolve_semantic(legend[0].get("color", "blue")).bar_hex) if len(legend) > 0 else def_a
    sw_b_hex = str(legend[1].get("color_hex") or resolve_semantic(legend[1].get("color", "peach")).bar_alt_hex) if len(legend) > 1 else def_b

    dark_ink = pal("INK_DARK")
    legend_positions = [(1.05, sw_a_hex, legend[0].get("label", "Series A") if len(legend) > 0 else "Series A"),
                        (3.70, sw_b_hex, legend[1].get("label", "Series B") if len(legend) > 1 else "Series B")]
    for lx, lhex, ltext in legend_positions:
        sw = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(lx), Inches(1.74), Inches(0.18), Inches(0.18)
        )
        sw.fill.solid()
        sw.fill.fore_color.rgb = rgb(lhex)
        sw.line.fill.background()
        set_round_rect_radius(sw, 0.04, 0.18, 0.18)
        clear_shadow(sw)
        set_shape_role(sw, "legend")
        add_textbox(
            slide,
            lx + 0.25,
            1.67,
            2.30,
            0.32,
            str(ltext),
            font_name=theme.body_font,
            size_pt=12.5,
            color_hex=dark_ink,
            bold=True,
            valign=MSO_ANCHOR.MIDDLE,
            margins=(0.02, 0.02, 0.02, 0.02),
            role="text",
        )

    if spec.get("kpi_strip"):
        add_textbox(
            slide,
            6.35,
            1.67,
            5.93,
            0.34,
            str(spec["kpi_strip"]),
            font_name=theme.body_font,
            size_pt=12.5,
            color_hex=dark_ink,
            bold=True,
            align=PP_ALIGN.RIGHT,
            valign=MSO_ANCHOR.MIDDLE,
            margins=(0.02, 0.02, 0.02, 0.02),
            role="text",
        )

    charts.render_stacked_column_chart(
        slide,
        list(spec.get("columns", [])),
        theme=theme,
        x_left_in=1.05,
        x_right_in=12.28,
        y_top_limit_in=2.58,
        y_base_in=5.14,
        series_a_hex=sw_a_hex,
        series_b_hex=sw_b_hex,
        y_max=spec.get("y_max"),
    )

    callout = spec.get("callout", {})
    if callout:
        cpair = resolve_semantic(callout.get("color", "peach"))
        lead = str(callout.get("lead", "")).strip()
        text = str(callout.get("text", "")).strip()
        runs: list[dict[str, Any]] = []
        if lead:
            sep = "" if lead.endswith(":") else ": "
            runs.append({"text": f"{lead}{sep}", "bold": True, "color_hex": cpair.fg_hex, "size_pt": 12.5})
        if text:
            runs.append({"text": text, "bold": False, "color_hex": dark_ink, "size_pt": 12.5})
        add_pill_box(
            slide,
            1.05,
            6.14,
            11.23,
            0.58,
            [{"runs": runs, "align": "left", "line_spacing": 1.18}],
            bg_hex=cpair.bg_hex,
            font_name=theme.body_font,
            radius_in=0.090,
            margins=(0.22, 0.22, 0.06, 0.06),
            role="callout",
        )


def render_academic_stats_table(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 09: Elevated highlighted academic statistics table + outside bottom takeaway."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    add_elevated_card(slide, MARGIN_X, 1.90, 12.00, 4.54, radius_in=0.165, role="card")

    raw_rows = spec.get("rows", [])
    norm_rows: list[dict[str, Any]] = []
    muted_ink = pal("INK_MUTED")
    for row in raw_rows:
        if isinstance(row, dict):
            row_copy = dict(row)
            if row_copy.get("muted"):
                row_copy.setdefault("fg_hex", muted_ink)
            norm_rows.append(row_copy)
        else:
            norm_rows.append({"cells": list(row)})

    add_styled_table(
        slide,
        1.00,
        2.18,
        11.33,
        3.98,
        list(spec.get("columns", [])),
        norm_rows,
        font_name=theme.body_font,
        header_bg_hex=resolve_semantic("blue").bg_hex,
        col_widths=spec.get("col_widths"),
        col_aligns=spec.get("col_aligns"),
        header_size_pt=13.5,
        cell_size_pt=13.0,
    )

    caption = str(spec.get("caption", spec.get("takeaway", ""))).strip()
    if caption:
        add_textbox(
            slide,
            MARGIN_X,
            6.62,
            12.00,
            0.40,
            caption,
            font_name=theme.body_font,
            size_pt=13.5,
            color_hex=pal("INK_DARK"),
            bold=True,
            role="text",
        )


def render_hero_kpi_plus_ranked_bars(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 10: Left hero KPI pastel callout card + right ranked horizontal track card."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    hero = spec.get("hero_card", {})
    hero_pair = resolve_semantic(hero.get("color", "peach"))
    add_pastel_card(slide, MARGIN_X, 1.88, 4.667, 4.66, hero_pair.bg_hex, radius_in=0.150)

    dark_ink = pal("INK_DARK")
    body_ink = pal("INK_BODY")
    hero_paras: list[dict[str, Any]] = []
    if hero.get("eyebrow"):
        hero_paras.append(
            {
                "text": str(hero["eyebrow"]).upper(),
                "bold": True,
                "size_pt": 11.0,
                "color_hex": hero_pair.fg_hex,
                "letter_spacing_pt": 0.4,
                "line_spacing": 1.15,
            }
        )
    metric_str = str(hero.get("metric", ""))
    metric_lines = metric_str.split("\n")
    metric_size = 50.0 if len(metric_lines) <= 2 else 42.0
    for m_idx, m_line in enumerate(metric_lines):
        hero_paras.append(
            {
                "text": m_line,
                "bold": True,
                "size_pt": metric_size,
                "color_hex": hero_pair.fg_hex,
                "line_spacing": 1.02,
                "space_before_pt": 8.0 if (m_idx == 0 and hero_paras) else 0.0,
            }
        )
    if hero.get("headline"):
        hero_paras.append(
            {
                "text": str(hero["headline"]),
                "bold": True,
                "size_pt": 16.0,
                "color_hex": dark_ink,
                "line_spacing": 1.18,
                "space_before_pt": 10.0,
            }
        )
    if hero.get("substat"):
        hero_paras.append(
            {
                "text": str(hero["substat"]),
                "bold": False,
                "size_pt": 13.0,
                "color_hex": body_ink,
                "line_spacing": 1.22,
                "space_before_pt": 4.0,
            }
        )

    add_rich_textbox(
        slide,
        1.00,
        2.14,
        4.00,
        2.90,
        hero_paras,
        default_font=theme.heading_font,
        role="text",
    )

    add_divider(slide, 1.00, 5.20, 4.00, height_in=0.016, color_hex="#E8C99B")

    raw_diags = hero.get("diagnostics", [])
    diags = raw_diags.splitlines() if isinstance(raw_diags, str) else list(raw_diags)
    if diags:
        diag_paras = [
            {
                "text": str(line),
                "bold": True,
                "size_pt": 12.5,
                "color_hex": dark_ink,
                "line_spacing": 1.24,
                "space_after_pt": 4.0 if i < len(diags) - 1 else 0.0,
            }
            for i, line in enumerate(diags)
        ]
        add_rich_textbox(
            slide,
            1.00,
            5.34,
            4.00,
            0.96,
            diag_paras,
            default_font=theme.body_font,
            role="text",
        )

    ranked = spec.get("ranked_card", {})
    add_elevated_card(slide, 5.667, 2.08, 7.00, 4.26, radius_in=0.150, role="card")
    add_textbox(
        slide,
        6.00,
        2.34,
        6.34,
        0.38,
        str(ranked.get("title", "")),
        font_name=theme.heading_font,
        size_pt=16.0,
        color_hex=dark_ink,
        bold=True,
        role="text",
    )
    charts.render_horizontal_track_bars(
        slide,
        list(ranked.get("bars", [])),
        theme=theme,
        mode="above",
        x_in=6.00,
        y_in=2.88,
        w_in=6.34,
        h_in=3.16,
    )


def render_priority_bento_2x2(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 11: 2x2 actionable recommendation pastel grid."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    add_header_chrome(
        slide, _build_breadcrumb(spec), str(spec.get("title", "")), sec_pair.fg_hex, theme, slide_num
    )

    cards = spec.get("cards", [])[:4]
    default_colors = ["peach", "blue", "green", "lavender"]
    coords = [
        (MARGIN_X, 2.34),
        (6.817, 2.34),
        (MARGIN_X, 4.28),
        (6.817, 4.28),
    ]
    w, h = 5.85, 1.64
    dark_ink = pal("INK_DARK")
    body_ink = pal("INK_BODY")

    for idx, card in enumerate(cards):
        cx, cy = coords[idx]
        cpair = resolve_semantic(card.get("color", default_colors[idx]))
        add_pastel_card(slide, cx, cy, w, h, cpair.bg_hex, radius_in=0.130)

        paras: list[dict[str, Any]] = []
        if card.get("eyebrow"):
            paras.append(
                {
                    "text": str(card["eyebrow"]).upper(),
                    "bold": True,
                    "size_pt": 11.0,
                    "color_hex": cpair.fg_hex,
                    "letter_spacing_pt": 0.4,
                    "line_spacing": 1.15,
                }
            )
        paras.append(
            {
                "text": str(card.get("title", "")),
                "bold": True,
                "size_pt": 17.0,
                "color_hex": dark_ink,
                "line_spacing": 1.18,
                "space_before_pt": 6.0 if paras else 0.0,
            }
        )
        if card.get("impact"):
            paras.append(
                {
                    "text": str(card["impact"]),
                    "bold": False,
                    "size_pt": 13.0,
                    "color_hex": body_ink,
                    "line_spacing": 1.24,
                    "space_before_pt": 6.0,
                }
            )
        add_rich_textbox(
            slide,
            cx + 0.30,
            cy + 0.22,
            w - 0.60,
            h - 0.44,
            paras,
            default_font=theme.body_font,
            valign=MSO_ANCHOR.MIDDLE,
            role="text",
        )


def render_closing_synthesis(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 12: Dark navy 3-card synthesis + centered Thank You footer."""
    set_slide_background(slide, pal("SURFACE_NAVY"))
    x0 = COVER_MARGIN_X

    eyebrow = str(spec.get("eyebrow", spec.get("section_label", ""))).strip()
    if eyebrow:
        add_textbox(
            slide,
            x0,
            1.88,
            11.833,
            0.30,
            eyebrow,
            font_name=theme.body_font,
            size_pt=12.0,
            color_hex=pal("INK_ON_DARK_BLUE"),
            bold=True,
            align=PP_ALIGN.CENTER,
            role="chrome",
        )

    add_textbox(
        slide,
        x0,
        2.24,
        11.833,
        0.58,
        str(spec.get("title", "")),
        font_name=theme.heading_font,
        size_pt=30.0,
        color_hex=pal("SURFACE_WHITE"),
        bold=True,
        align=PP_ALIGN.CENTER,
        role="chrome",
    )

    cards = spec.get("cards", [])[:3]
    heading_hex_map = {
        "gold": pal("INK_ON_DARK_GOLD"),
        "amber": pal("INK_ON_DARK_GOLD"),
        "peach": pal("INK_ON_DARK_GOLD"),
        "blue": pal("INK_ON_DARK_BLUE"),
        "sky": pal("INK_ON_DARK_BLUE"),
        "mint": pal("INK_ON_DARK_MINT"),
        "green": pal("INK_ON_DARK_MINT"),
    }
    default_card_colors = ["gold", "blue", "mint"]
    xs = [0.750, 4.794, 8.838]
    cw, ch = 3.744, 1.46
    card_bg = pal("SURFACE_NAVY_CARD")
    card_border = pal("BORDER_NAVY_CARD")

    for idx, card in enumerate(cards):
        cx = xs[idx]
        c_key = str(card.get("color", default_card_colors[idx])).lower()
        h_hex = heading_hex_map.get(c_key, pal("INK_ON_DARK_BLUE"))
        add_pastel_card(
            slide,
            cx,
            3.08,
            cw,
            ch,
            card_bg,
            radius_in=0.140,
            border_hex=card_border,
            border_pt=0.75,
            role="container",
        )
        add_rich_textbox(
            slide,
            cx + 0.24,
            3.24,
            cw - 0.48,
            ch - 0.34,
            [
                {
                    "text": str(card.get("title", "")),
                    "bold": True,
                    "size_pt": 14.5,
                    "color_hex": h_hex,
                    "line_spacing": 1.18,
                },
                {
                    "text": str(card.get("body", "")),
                    "bold": False,
                    "size_pt": 13.0,
                    "color_hex": "#E2E8F0",
                    "line_spacing": 1.24,
                    "space_before_pt": 6.0,
                },
            ],
            default_font=theme.body_font,
            role="text",
        )

    thank_you = str(spec.get("thank_you", "THANK YOU FOR YOUR ATTENTION")).upper()
    add_textbox(
        slide,
        x0,
        4.96,
        11.833,
        0.46,
        thank_you,
        font_name=theme.heading_font,
        size_pt=24.0,
        color_hex=pal("SURFACE_WHITE"),
        bold=True,
        align=PP_ALIGN.CENTER,
        letter_spacing_pt=1.4,
        role="text",
    )
    if spec.get("closing_line"):
        add_textbox(
            slide,
            x0,
            5.50,
            11.833,
            0.40,
            str(spec["closing_line"]),
            font_name=theme.body_font,
            size_pt=13.5,
            color_hex="#B8CEE8",
            bold=False,
            align=PP_ALIGN.CENTER,
            role="text",
        )


def render_image_sources(
    slide: Any, spec: dict[str, Any], theme: ThemeConfig, base_dir: Path | None, slide_num: int
) -> None:
    """Archetype 13: Optional image attribution slide with thumbnail previews + source URLs."""
    set_slide_background(slide, pal("CANVAS_ICE"))
    sec_pair = _slide_section_pair(spec, theme)
    breadcrumb = spec.get("breadcrumb") or _build_breadcrumb(
        {
            "section_label": spec.get("section_label", "Sources"),
            "micro_topic": spec.get("micro_topic", "Image Attribution"),
        }
    )
    title = str(spec.get("title", "Image Sources & Attribution"))
    add_header_chrome(slide, breadcrumb, title, sec_pair.fg_hex, theme, slide_num)

    sources = spec.get("sources", [])[:4]
    has_card_title = bool(spec.get("card_title"))
    header_offset = 0.40 if has_card_title else 0.0
    row_step = 0.98
    n_src = max(1, len(sources))
    card_h = min(5.14, 1.32 + header_offset + n_src * row_step) if n_src <= 3 else 5.14
    add_elevated_card(slide, MARGIN_X, 1.54, 12.00, card_h, radius_in=0.165, role="card")

    start_y = 1.86
    if has_card_title:
        add_textbox(
            slide,
            1.02,
            1.78,
            11.28,
            0.36,
            str(spec["card_title"]),
            font_name=theme.heading_font,
            size_pt=16.0,
            color_hex=pal("INK_DARK"),
            bold=True,
            role="text",
        )
        start_y = 2.26
    dark_ink = pal("INK_DARK")
    body_ink = pal("INK_BODY")
    blue_fg = resolve_semantic("blue").fg_hex
    row_step = 0.98

    for idx, src in enumerate(sources):
        ry = start_y + idx * row_step
        resolved = _resolve_asset(src.get("image"), base_dir)
        if resolved is not None:
            add_rounded_photo(slide, resolved, 1.02, ry, 1.10, 0.70, radius_in=0.080)
        else:
            add_pill_box(
                slide,
                1.02,
                ry,
                1.10,
                0.70,
                "IMG",
                bg_hex=pal("TRACK_GRAY"),
                fg_hex=pal("INK_MUTED"),
                size_pt=11.0,
                radius_in=0.080,
                align=PP_ALIGN.CENTER,
                role="image",
            )

        paras: list[dict[str, Any]] = []
        if src.get("caption"):
            paras.append(
                {
                    "text": str(src["caption"]),
                    "bold": True,
                    "size_pt": 13.0,
                    "color_hex": dark_ink,
                    "line_spacing": 1.16,
                }
            )
        if src.get("url"):
            paras.append(
                {
                    "text": str(src["url"]),
                    "bold": False,
                    "size_pt": 11.5,
                    "color_hex": body_ink,
                    "line_spacing": 1.16,
                    "space_before_pt": 2.0 if paras else 0.0,
                }
            )
        if src.get("source"):
            paras.append(
                {
                    "text": f"Source: {src['source']}",
                    "bold": True,
                    "size_pt": 11.0,
                    "color_hex": blue_fg,
                    "line_spacing": 1.16,
                    "space_before_pt": 2.0 if paras else 0.0,
                }
            )
        if paras:
            add_rich_textbox(
                slide,
                2.34,
                ry - 0.02,
                9.96,
                0.78,
                paras,
                default_font=theme.body_font,
                valign=MSO_ANCHOR.MIDDLE,
                role="text",
            )
        if idx < len(sources) - 1:
            add_divider(slide, 1.02, ry + 0.84, 11.28, height_in=0.012, color_hex=pal("BORDER_HAIRLINE"))


LAYOUT_REGISTRY: dict[str, Callable[..., None]] = {
    "cover_hero": render_cover_hero,
    "table_plus_agenda": render_table_plus_agenda,
    "rationale_photo_objectives": render_rationale_photo_objectives,
    "process_formula_vs_severity_table": render_process_formula_vs_severity_table,
    "bento_2x2_to_target": render_bento_2x2_to_target,
    "pipeline_4step_stat_strip": render_pipeline_4step_stat_strip,
    "horizontal_track_bars": render_horizontal_track_bars,
    "stacked_column_chart": render_stacked_column_chart,
    "academic_stats_table": render_academic_stats_table,
    "hero_kpi_plus_ranked_bars": render_hero_kpi_plus_ranked_bars,
    "priority_bento_2x2": render_priority_bento_2x2,
    "closing_synthesis": render_closing_synthesis,
    "image_sources": render_image_sources,
}


def render_slide(
    slide: Any,
    spec: dict[str, Any],
    theme: ThemeConfig,
    base_dir: Path | None = None,
    slide_num: int = 1,
) -> None:
    """Dispatch a single slide spec to its registered archetype renderer."""
    archetype = str(spec.get("archetype") or spec.get("layout") or spec.get("type") or "").strip()
    if archetype not in LAYOUT_REGISTRY:
        raise ValueError(
            f"Unknown slide archetype '{archetype}'. Valid archetypes: {', '.join(ARCHETYPE_NAMES)}"
        )
    slide.name = f"bento:{archetype}"
    LAYOUT_REGISTRY[archetype](slide, spec, theme, base_dir, slide_num)
    if spec.get("notes"):
        slide.notes_slide.notes_text_frame.text = str(spec["notes"]).strip()

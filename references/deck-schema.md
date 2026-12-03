# Bento Slides Deck Schema & CLI Reference (`bento-slides`)

Declarative YAML or JSON input contract consumed by `scripts/deck_builder.py`.

---

## 1. Top-Level Structure

```yaml
theme:
  heading_font: "Segoe UI"          # Optional; default Segoe UI (0 missing VI glyphs)
  body_font: "Segoe UI"             # Optional; default Segoe UI
  section_colors:                   # Optional 5-section override
    - blue
    - green
    - peach
    - lavender
    - green
  show_slide_numbers: false         # Optional subtle bottom-right slide number

slides:
  - archetype: cover_hero           # Required canonical ID (aliases: layout, type)
    # ... archetype-specific payload ...
```

### Common Slide Fields (Content Slides `02–11, 13`)

| Field | Type | Purpose |
|---|---|---|
| `archetype` | `string` | One of the 13 canonical IDs (`cover_hero` .. `image_sources`). Aliases: `layout`, `type`. |
| `section` | `int` (`1..5`) | Maps header breadcrumb color to `theme.section_colors[section - 1]`. |
| `section_label` | `string` | Left portion of breadcrumb (e.g., `"Phần 4: Kết quả nghiên cứu (1/4)"`). |
| `micro_topic` | `string` | Right portion of breadcrumb joined by `" • "` (or supply explicit `breadcrumb`). |
| `section_color` | `string` | Optional explicit semantic color override (`blue`, `green`, `peach`, `lavender`, `coral`, `slate`). |
| `title` | `string` | 1-line insight assertion headline (`<= 12` words, `28 pt Bold`). |
| `notes` | `string` | Optional PowerPoint speaker notes text. |

---

## 2. Per-Archetype Payload Keys

### 1. `cover_hero`
- `top_left`, `top_right`, `eyebrow`, `title`, `subtitle`, `bottom_left`, `bottom_right`

### 2. `table_plus_agenda`
- `left_card`: `{ title, color, table: { columns: [str], col_widths: [float], rows: [{ cells: [str], highlight: bool }] } }`
- `right_agenda`: `{ title, color, items: [str | { text, color }] }`

### 3. `rationale_photo_objectives`
- `left_top`: `{ title, color, bullets: [{ lead, text } | str] }`
- `left_bottom`: `{ image: "path/to/img.png", caption: str, fallback_stats: [{ label, value, color }] }`
- `right_card`: `{ title, color, objectives: [str] }`

### 4. `process_formula_vs_severity_table`
- `left_card`: `{ title, color, nodes: [{ label, sublabel, color }], equation: str, caption: str }`
- `right_card`: `{ title, columns: [str], col_widths: [float], rows: [{ cells: [str], severity: "green"|"blue"|"peach"|"coral" }] }`

### 5. `bento_2x2_to_target`
- `cards`: 4 items `[{ title, description, icon, color }]`
- `target`: `{ eyebrow, title, formula }`

### 6. `pipeline_4step_stat_strip`
- `steps`: 4 items `[{ eyebrow, title, description, color }]`
- `stat_strip`: `{ left: { prefix, value }, right: { prefix, value } }`

### 7. `horizontal_track_bars`
- `bars`: 4–6 items `[{ label, pct, value_label, color }]` (`pct` in `0.0..1.0` or `0..100`)
- `footer_left`, `footer_right`, `footer_right_color`

### 8. `stacked_column_chart`
- `legend`: `[{ label, color }]` (2 series items)
- `kpi_strip`: `str`
- `y_max`: `float` (optional auto-scaled if omitted)
- `columns`: 5–9 items `[{ label, sublabel, series_a, series_b, total_label, highlight_color }]`
- `callout`: `{ lead, text, color }`

### 9. `academic_stats_table`
- `columns`: `[str]`, `col_widths`: `[float]`
- `rows`: `[{ cells: [str], highlight: bool, muted: bool, cell_colors: { col_idx: color } }]`
- `caption`: `str`

### 10. `hero_kpi_plus_ranked_bars`
- `hero_card`: `{ eyebrow, metric, headline, substat, diagnostics: [str] | str, color }`
- `ranked_card`: `{ title, bars: [{ label, pct, value_label, color }] }`

### 11. `priority_bento_2x2`
- `cards`: 4 items `[{ eyebrow, title, impact, color }]`

### 12. `closing_synthesis`
- `eyebrow`, `title`, `cards`: 3 items `[{ title, body, color }]`, `thank_you`, `closing_line`

### 13. `image_sources`
- `card_title`, `sources`: `[{ image, url, source, caption }]`

---

## 3. CLI Commands

Always invoke bundled scripts through the Python interpreter:

```bash
# Build editable .pptx and run Tier 1 QA automatically
python scripts/deck_builder.py examples/sample_check_in_deck.yaml -o out/deck.pptx

# Build without auto QA, or render slides immediately on build
python scripts/deck_builder.py examples/quickstart_en_deck.yaml -o out/en.pptx --no-qa
python scripts/deck_builder.py examples/quickstart_en_deck.yaml -o out/en.pptx --render out/slides_en

# Standalone Tier 1 structural, text-fit, WCAG contrast & Vietnamese glyph audit
python scripts/qa_audit.py out/deck.pptx --strict --json

# Standalone Tier 2 rasterization (PowerPoint COM on Windows, soffice+PyMuPDF on Linux/macOS) + border check + 4-col grid
python scripts/render_slides.py out/deck.pptx --out-dir out/slides_vi --grid docs/preview_grid.png --json
```

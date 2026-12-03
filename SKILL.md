---
name: bento-slides
description: |
  Create editable 16:9 PowerPoint (.pptx) decks with cool ice-white bento cards, semantic pastel accents, dark navy bookends, custom charts, and automated visual QA.
  Use when building research reports, academic defenses, project check-ins, analytics reviews, or Vietnamese/English slide decks as native .pptx files instead of static HTML or generic templates.
license: MIT
metadata:
  version: "1.0.0"
---

# Bento Slides

Generate native, 100% editable `13.333" × 7.500"` (`16:9`) PowerPoint (`.pptx`) presentations in the Soft-Bento Academic & Analytics style: dark navy bookends (`#1B2A4B`), cool ice-white content canvases (`#F6FAFD`), elevated `#FFFFFF` bento cards with calibrated soft `7%` ambient shadows, 5 semantic pastel pairs, rounded-top stacked column charts, horizontal pill progress tracks, Lucide vector icons, and verified Vietnamese diacritics.

## Non-Negotiable Visual Rules

1. **Native Editable Output Only:** Produce real PowerPoint shapes, text frames, native tables, and editable chart geometry via `python-pptx` + DrawingML XML. Never flatten slides or cards into images.
2. **Shadow Discipline:** Apply the calibrated `7%` `#0F172A` `<a:outerShdw>` exclusively to elevated `#FFFFFF` cards. Suppress inherited slide-master drop shadows (`<a:effectLst/>`) on all pastel cards, progress tracks, pill fills, stacked bar segments, and dividers.
3. **Vietnamese Font Safety:** Default to `Segoe UI` (`0` missing diacritics across all 92 Vietnamese characters; 1:1 `Pillow` bbox alignment). Never use `Century Gothic`, `Franklin Gothic`, `Trebuchet MS`, `Georgia`, or `Bahnschrift` for Vietnamese decks.
4. **Anti-Slop Rhythm:** Never repeat the same archetype on consecutive slides (`slide[i] != slide[i-1]`), write insight-assertion titles (`<= 12` words) instead of topic labels, and use bundled Lucide dual `<asvg:svgBlip>` + `@4x` PNG icons instead of Unicode emojis.

## 13 Canonical Layout Archetypes

Read [`references/layout-archetypes.md`](references/layout-archetypes.md) for coordinates and word budgets, and [`references/design-tokens.md`](references/design-tokens.md) for exact hex tokens and radii.

| # | Archetype | Structure | Best For |
|---|---|---|---|
| 01 | `cover_hero` | Dark navy bookend, asymmetric left title stack, corner meta + footer hairline | Opening title slide |
| 02 | `table_plus_agenda` | Left elevated white table card + right lavender container w/ section pills | Team roster + presentation roadmap |
| 03 | `rationale_photo_objectives` | Left stacked peach rationale card + clipped photo vs right numbered pills | Context, gap & study objectives |
| 04 | `process_formula_vs_severity_table` | Left green flow diagram + equation pill vs right severity-tinted table | Model theory vs SLA/LoS tiers |
| 05 | `bento_2x2_to_target` | Left 2×2 icon bento grid -> arrow -> right dark navy outcome card | 4 drivers converging on target KPI |
| 06 | `pipeline_4step_stat_strip` | 4 uniform pastel step cards w/ arrows + full-width white stat strip | Methodology pipeline & sample stats |
| 07 | `horizontal_track_bars` | Full-width white card w/ pill progress bars in gray tracks + takeaway split | Distribution & share comparisons |
| 08 | `stacked_column_chart` | White card w/ legend, KPI strip, rounded-top stacked columns + peach callout | Multi-period or zone bottlenecks |
| 09 | `academic_stats_table` | White card w/ highlighted top row, semantic cell accents + bottom caption | Regression, reliability & benchmarks |
| 10 | `hero_kpi_plus_ranked_bars` | Left hero KPI pastel card w/ diagnostics + right ranked horizontal track bars | Dominant driver (`β`, `R²`) & ranking |
| 11 | `priority_bento_2x2` | Equal 2×2 pastel grid w/ numbered priority eyebrows, action & impact | Actionable recommendations |
| 12 | `closing_synthesis` | Dark navy bookend, 3 translucent summary cards + tracked thank-you footer | Executive synthesis & closing |
| 13 | `image_sources` | White attribution card w/ clipped thumbnails, URLs & domain labels | Optional credits when photos are used |

## Build & Two-Tier QA Workflow

1. **Author Deck Spec:** Structure your slide deck in YAML or JSON following [`references/deck-schema.md`](references/deck-schema.md). Keep card copy within the per-slot word budgets in [`references/layout-archetypes.md`](references/layout-archetypes.md), and emit `image_sources` only when external or illustrative images are embedded.
2. **Generate `.pptx`:** Run the builder through Python (never by bare script path):

```bash
python scripts/deck_builder.py path/to/deck.yaml -o out/presentation.pptx
```

3. **Run Tier 1 Structural QA (`--strict`):** Validates `13.333" × 7.5"` bounds, `bento:<role>` sibling overlaps, `Pillow` `getbbox()` text overflow, WCAG 2.1 contrast, Vietnamese glyph coverage, and consecutive layout diversity:

```bash
python scripts/qa_audit.py out/presentation.pptx --strict --json
```

4. **Run Tier 2 Rasterization & Visual Inspection:** Exports `1920×1080` slide PNGs via Microsoft PowerPoint COM on Windows (or `soffice` + `PyMuPDF` on Linux/macOS), verifies non-blank renders and `16px` outer canvas borders, and builds a 4-column contact sheet:

```bash
python scripts/render_slides.py out/presentation.pptx --out-dir out/slides --grid out/preview_grid.png --json
```

5. **Inspect & Iterate:** Open `out/preview_grid.png` and individual slide PNGs to verify Vietnamese diacritics, soft white-card shadows, flat bars/tracks, rounded-top stacked columns, uniform row heights, and zero clipping. Adjust spec copy or layout params and re-run Steps 2–4 until both tiers pass cleanly.

## Examples & References

- Vietnamese 13-archetype academic showcase: [`examples/sample_check_in_deck.yaml`](examples/sample_check_in_deck.yaml)
- English 6-slide analytics showcase: [`examples/quickstart_en_deck.yaml`](examples/quickstart_en_deck.yaml)
- Design tokens & DrawingML rules: [`references/design-tokens.md`](references/design-tokens.md)
- Archetype blueprints & word caps: [`references/layout-archetypes.md`](references/layout-archetypes.md)
- Declarative YAML/JSON schema: [`references/deck-schema.md`](references/deck-schema.md)

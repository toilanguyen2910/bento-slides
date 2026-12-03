# Bento Slides Layout Archetypes (`bento-slides`)

Complete blueprint catalog for all 13 canonical slide archetypes (`13.333" × 7.500"` widescreen). Every content slide (`02–11, 13`) renders the shared header chrome at `x = 0.667", w = 12.000"` (breadcrumb at `y = 0.48"`, 1-line insight assertion title at `y = 0.74"`, max ~12 words / ~68 chars).

---

## 1. Canonical Archetype Catalog

### 1. `cover_hero`
- **Canvas:** `#1B2A4B` (Dark Navy Bookend)
- **Zones:** Top-left institution meta `(0.75, 0.56, 7.20, 0.30)` (`#A4D8FF`), top-right context meta `(8.20, 0.56, 4.38, 0.30)` right-aligned (`#FFD5A0`), left-aligned vertical title stack (eyebrow `13.5 pt` `#A8F2BF`, display title `42 pt` `#F9FAFC` max 2–3 lines, subtitle `18 pt` `#A4D8FF`), bottom hairline `y = 6.46"`, bottom-left team meta (`#FFD5A0`), bottom-right location/date (`#C6D8F0`).
- **Use for:** Title slide only.

### 2. `table_plus_agenda`
- **Canvas:** `#F6FAFD` | **Split:** Left Elevated White Card `(0.667, 2.25, 6.28, 3.85)` + Right Pastel Agenda Container `(7.30, 1.98, 5.366, 4.48)` (`#F3F1FF` default).
- **Zones:** Left card holds title + 3-column zebra/highlight table (`#E7F5FE` header, `#FFF4E6` optional top-row highlight). Right container holds title + 3–6 stacked `#FFFFFF` inner rounded pills (`r = 0.095"`) colored sequentially by section token.
- **Word budget:** Table cells `<= 6` words each; agenda pills `<= 7` words each.

### 3. `rationale_photo_objectives`
- **Canvas:** `#F6FAFD` | **Split:** Left stacked column `(x = 0.667, w = 6.08)` + Right Tall Objective Container `(7.05, 2.05, 5.616, 4.25)` (`#E7F5FE`).
- **Zones:** Left top pastel card (`#FFF4E6`, `h = 2.65"`) holds 3 bold-lead-in rationale bullets; left bottom `(y = 4.48, h = 2.34")` displays a `roundRect`-clipped `Pillow` center-cropped photograph (or a clean 2-stat KPI pastel fallback when no image is supplied). Right container holds 3–5 nested `#FFFFFF` numbered pills.
- **Word budget:** Each rationale bullet `<= 16` words; each objective pill `<= 12` words.

### 4. `process_formula_vs_severity_table`
- **Canvas:** `#F6FAFD` | **Split:** Left Pastel Process Container `(0.667, 2.28, 5.60, 3.60)` (`#EBFBEE`) + Right Elevated White Card `(6.60, 2.18, 6.066, 3.82)`.
- **Zones:** Left container holds 3 horizontal flow nodes (`#FFFFFF`, `#FFF4E6`, `#E7F5FE`) separated by `→` arrows, a white centered equation pill `(0.98, 4.18, 4.98, 0.72)`, and a 1-line bottom caption. Right card holds a 3-column severity-tinted table (`#EBFBEE`, `#E7F5FE`, `#FFF4E6`, `#FFE2E4` full row tints).
- **Use for:** Methodology equations paired with classification thresholds or SLAs.

### 5. `bento_2x2_to_target`
- **Canvas:** `#F6FAFD` | **Flow:** Left 2×2 Icon Bento Grid `(0.667..8.38, y = 2.45..5.95)` -> Centered Arrow `(x = 8.38..9.24)` -> Right Dark Contrast Card `(9.24, 3.08, 3.426, 2.22)` (`#1B2A4B`).
- **Zones:** Four equal pastel cards (`3.72" × 1.58"`, Blue/Mint/Lavender/Peach), each with a top-left Lucide dual-embedded vector icon (`0.26" × 0.26"`), `14 pt Bold` title, and 2-line description (`12 pt`). Dark navy card presents uppercase gold eyebrow, `19 pt Bold` dependent outcome title, and formula summary.
- **Word budget:** Card title `<= 6` words; description `<= 18` words (`<= 2` lines).

### 6. `pipeline_4step_stat_strip`
- **Canvas:** `#F6FAFD` | **Flow:** 4 Equal Pastel Cards `(y = 2.75, w = 2.60, h = 1.85)` linked by `#94A3B8` arrows + Bottom Full-Width White Stat Strip `(0.667, 5.05, 12.00, 0.62)`.
- **Zones:** Steps follow Blue -> Peach -> Lavender -> Mint (`10.5 pt` step eyebrow, `15 pt` title, `12.5 pt` 2-line detail). Bottom white strip splits two bold-prefixed dataset/metric summaries.
- **Word budget:** Step body `<= 16` words (`<= 2` lines); uniform row height invariant enforced.

### 7. `horizontal_track_bars`
- **Canvas:** `#F6FAFD` | **Main Card:** Single Elevated White Card `(0.667, 1.40, 12.00, 5.60)`.
- **Zones:** `4–6` evenly spaced rows inside `y = 2.05..5.65"`: left category label (`x = 1.05, w = 2.80`), `#F1F4F9` gray pill track (`x = 4.00, w = 6.45, h = 0.44`) holding a proportional semantic pill bar (`<a:effectLst/>`), and right-side bold value label (`x = 10.65`). Bottom `#E2E8F0` hairline divider + split benchmark note and highlighted verdict (`y = 6.18"`).
- **Use for:** Distribution comparisons, SLA breakdown, cohort shares.

### 8. `stacked_column_chart`
- **Canvas:** `#F6FAFD` | **Main Card:** Single Elevated White Card `(0.667, 1.38, 12.00, 5.64)`.
- **Zones:** Top legend squares + right-aligned KPI summary strip (`y = 1.65..2.00"`), baseline axis (`y = 5.18"`), `5–9` native stacked columns (`RECTANGLE` base + `ROUND_2_SAME_RECTANGLE` top segment with zero seam shadows and semantic standout overrides), centered data labels above bars, 2-line x-axis labels, and bottom `#FFF4E6` callout banner `(1.05, 6.22, 11.23, 0.50)`.
- **Use for:** Time-series, shift/zone breakdowns, stacked duration or cost decomposition.

### 9. `academic_stats_table`
- **Canvas:** `#F6FAFD` | **Main Card:** Elevated White Card `(0.667, 1.98, 12.00, 4.46)` + Outside-Card Bottom Caption `(0.667, 6.62, 12.00, 0.35)`.
- **Zones:** `4–6` column × `4–6` row statistical table with `#E7F5FE` header, optional `#FFF4E6` featured row highlight, semantic green/blue cell accents, `#64748B` muted reference rows, and `0.75 pt` horizontal `#E2E8F0` dividers only (no vertical grid lines).
- **Use for:** Reliability/Cronbach tables, regression tables, multi-metric benchmarks.

### 10. `hero_kpi_plus_ranked_bars`
- **Canvas:** `#F6FAFD` | **Split:** Left Hero KPI Pastel Card `(0.667, 1.90, 4.667, 4.62)` (`#FFF4E6`) + Right Elevated White Ranked Card `(5.667, 2.15, 7.00, 4.12)`.
- **Zones:** Left card features uppercase eyebrow, `52–58 pt` giant hero metric, driver headline + test statistic, warm divider, and 2-line diagnostics block (`R²`, `F`, `VIF`). Right card displays `3–5` label-above-track horizontal ranked bars (`w = 6.34, h = 0.25`) with split left variable label and right value text.
- **Use for:** Regression drivers, top feature importance, primary conversion impact.

### 11. `priority_bento_2x2`
- **Canvas:** `#F6FAFD` | **Grid:** Equal 2×2 Pastel Bento Cards `(x = 0.667..12.667, y = 2.55..5.88, 5.85" × 1.50", gutter 0.30")`.
- **Zones:** Default sequence TL Peach (`Priority 1`), TR Blue (`Priority 2`), BL Mint (`Priority 3`), BR Lavender (`Priority 4`). Each card holds a numbered uppercase priority eyebrow, `17 pt` 1-line bold action title (`<= 9` words), and 1-line concrete impact (`<= 12` words).
- **Use for:** Actionable recommendations, strategic roadmap priorities.

### 12. `closing_synthesis`
- **Canvas:** `#1B2A4B` (Dark Navy Bookend)
- **Zones:** Centered breadcrumb (`#A4D8FF`) + `30 pt` centered title (`#FFFFFF`), 3 equal translucent navy cards (`#24365E` fill, `#334876` stroke, `w = 3.744"`, gold/sky/mint card titles + 2-line summaries), centered tracked uppercase `THANK YOU FOR YOUR ATTENTION` (`24 pt`), and warm closing subtitle (`#B8CEE8`).
- **Use for:** Final content synthesis slide.

### 13. `image_sources`
- **Canvas:** `#F6FAFD` | **Main Card:** Single Elevated White Attribution Card `(0.667, 1.55, 12.00, 5.10)`.
- **Zones:** Clean rows pairing `1.10" × 0.70"` `roundRect` thumbnails (`r = 0.08"`) with caption, source URL (`11.5 pt` `#1E293B`), and `Source: domain` (`11 pt` `#1169B8`).
- **Rule:** Emit ONLY when external or illustrative photographs are embedded in the deck; omit for pure chart/vector decks.

---

## 2. Anti-Slop Invariants

1. **No Consecutive Repeats:** `slide[i].archetype != slide[i-1].archetype`. Multi-slide decks (`>= 8` slides) should use at least `6` distinct archetypes.
2. **Insight Assertion Titles:** Every data slide headline (`07–10`) states the quantitative takeaway, never a generic label.
3. **Zero Emoji Icons:** Always use Lucide icon IDs from `assets/icons/manifest.json` (never Unicode emoji symbols inside `.pptx` shapes).
4. **Uniform Row Heights:** Cards sharing a horizontal row (`05`, `06`, `11`, `12`) maintain identical `top` and `height`.

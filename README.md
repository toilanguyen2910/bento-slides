# Bento Slides

Create editable 16:9 PowerPoint (`.pptx`) decks with cool ice-white bento cards, semantic pastel accents, dark navy bookends, custom charts, and automated visual QA.

![Bento Slides Showcase](docs/preview_grid.png)

## Why Bento Slides

Most automated presentation tools either export static HTML/PNG canvases you cannot edit in PowerPoint, or generate boxy legacy `.pptx` slides with harsh borders, uncalibrated corner radii, broken Vietnamese diacritics, and default master drop shadows on flat bars.

`bento-slides` builds 100% native, editable `python-pptx` presentations calibrated to a clean Modern Soft-Bento aesthetic:

- **13 Non-Repeating Layout Archetypes:** Cover & closing dark navy bookends (`#1B2A4B`), cool ice-white canvases (`#F6FAFD`), 2×2 icon bento grids, 4-step pipelines, severity tables, horizontal pill tracks, rounded-top stacked column charts (`ROUND_2_SAME_RECTANGLE`), hero KPI regression cards, and optional attribution slides.
- **DrawingML Precision:** Suppresses PowerPoint's inherited `effectRef idx="2"` drop shadows on flat shapes (`<a:effectLst/>`), applies soft `7%` `#0F172A` ambient shadows exclusively to elevated `#FFFFFF` cards, calibrates physical corner radii dynamically by shape size, and dual-embeds MIT Lucide SVGs (`<asvg:svgBlip>`) + Pillow-tinted `@4x` PNG fallbacks offline.
- **Vietnamese-Safe Typography:** Defaults to `Segoe UI` (`0` missing glyphs across all 92 Vietnamese diacritics, matching `Pillow` text-bbox measurements 1:1 with PowerPoint) and validates custom fonts against TTF/TTC `cmap` tables.
- **Two-Tier Automated QA:** `scripts/qa_audit.py` catches off-slide shapes, `bento:<role>` sibling collisions, `Pillow` `getbbox()` text overflow, low WCAG contrast, missing Vietnamese glyphs, and consecutive layout repeats; `scripts/render_slides.py` rasterizes slides via PowerPoint COM (Windows) or LibreOffice + PyMuPDF (Linux/macOS) and checks `16px` outer margin purity.

## Installation

### Antigravity / Codex / Gemini CLI / Windsurf / Universal (`skills` CLI)

```bash
npx skills add toilanguyen2910/bento-slides --global --agent '*'
```

### Claude Code

```text
/plugin marketplace add toilanguyen2910/bento-slides
/plugin install bento-slides@bento-slides
```

### Cursor / pi

```bash
pi install git:github.com/toilanguyen2910/bento-slides
```

## CLI Usage

Install Python dependencies (`python-pptx`, `Pillow`, `lxml`, `PyYAML`, `pymupdf`, plus `pywin32` on Windows for PowerPoint COM rendering):

```bash
pip install -e .
```

Build a deck from YAML/JSON, audit structure, and render visual previews:

```bash
# Build editable .pptx (runs Tier 1 qa_audit automatically)
python scripts/deck_builder.py examples/sample_check_in_deck.yaml -o out/sample_vi.pptx
python scripts/deck_builder.py examples/quickstart_en_deck.yaml -o out/quickstart_en.pptx

# Strict Tier 1 structural, text-fit, contrast & Vietnamese glyph check
python scripts/qa_audit.py out/sample_vi.pptx --strict --json

# Tier 2 rasterization + 16px border check + 4-column contact sheet
python scripts/render_slides.py out/sample_vi.pptx --out-dir out/slides_vi --grid docs/preview_grid.png --json
```

## Render Prerequisites & Troubleshooting

Tier 2 rasterization (`scripts/render_slides.py`) needs exactly one backend: **Microsoft PowerPoint via COM** (Windows, `pip install -e ".[windows]"`) or **LibreOffice** as `soffice` / `libreoffice` on `PATH` plus `pymupdf`. If neither is present the renderer raises one explicit `RuntimeError` — it never retries and never silently re-run with a different backend.

The usual Windows failure is a **wedged PowerPoint automation instance**, not a bad deck. Its signature is `PowerPoint could not open the file` (or a hang) for *every* deck, including decks that were rendering successfully a moment earlier and render again after the stuck instance dies. When several different, valid decks fail with the same message, suspect the application instance first:

```bat
tasklist /FI "IMAGENAME eq POWERPNT.EXE"
taskkill /F /PID <pid_from_above>
```

Save and close any interactive PowerPoint windows before killing, and kill the single offending PID rather than all `POWERPNT.EXE` processes. Re-run the export on a small deck to confirm recovery. Because the renderer deliberately does not retry, a failure that persists across different decks and a fresh instance is a real deck or environment defect — read the reported error instead of looping.

## 13 Layout Archetypes

| # | Archetype | Role in Deck |
|---|---|---|
| 01 | `cover_hero` | Dark navy opening cover with corner metadata and footer hairline |
| 02 | `table_plus_agenda` | Elevated summary table paired with color-coded section agenda pills |
| 03 | `rationale_photo_objectives` | Stacked rationale card + clipped photo paired with numbered objective pills |
| 04 | `process_formula_vs_severity_table` | Flow nodes + equation pill paired with severity-tinted tier table |
| 05 | `bento_2x2_to_target` | 2×2 icon bento grid linked by arrow to a dark navy target card |
| 06 | `pipeline_4step_stat_strip` | 4-step uniform pastel pipeline paired with split dataset stat strip |
| 07 | `horizontal_track_bars` | Horizontal pill progress bars inside `#F1F4F9` tracks + takeaway split |
| 08 | `stacked_column_chart` | Native editable rounded-top stacked column chart + KPI strip + callout |
| 09 | `academic_stats_table` | Highlighted statistical table with semantic cell colors + bottom caption |
| 10 | `hero_kpi_plus_ranked_bars` | Hero KPI callout card + diagnostics paired with ranked horizontal bars |
| 11 | `priority_bento_2x2` | 2×2 numbered priority action cards with concrete impact line |
| 12 | `closing_synthesis` | Dark navy closing with 3 translucent synthesis cards + thank-you footer |
| 13 | `image_sources` | Optional thumbnail & domain attribution slide when images are embedded |

## License & Attribution

MIT License ([`LICENSE`](LICENSE)). Bundles 24×24 vector icons adapted from [Lucide](https://lucide.dev) (ISC / Feather MIT) and multi-platform packaging conventions adapted from [`academic-humanizer`](https://github.com/toilanguyen2910/academic-humanizer) (MIT). See [`NOTICE`](NOTICE) for details.

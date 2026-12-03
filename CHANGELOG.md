# Changelog

## 1.0.1

- Fixed the CLI crashing on non-UTF-8 console code pages: `scripts/deck_builder.py`, `scripts/qa_audit.py`, and `scripts/render_slides.py` now reconfigure stdout/stderr to UTF-8 before printing JSON, so a Vietnamese deck path or title no longer raises `UnicodeEncodeError: 'charmap' codec can't encode characters` *after* the `.pptx` has already been written.
- Fixed stale `16:9` slide-size metadata: `ppt/presentation.xml` no longer ships the inherited `type="screen4x3"` label on `12191695 x 6858000` EMU dimensions; the builder now labels the size `screen16x9` to match its geometry (or drops the label when no preset aspect matches).
- Added a render troubleshooting section to `README.md` and `scripts/render_slides.py`: Tier 2 needs PowerPoint COM or LibreOffice `soffice`, and identical `PowerPoint could not open the file` errors across several different valid decks usually mean a wedged automation instance, not a bad file. The renderer still does not retry.
- Added regression tests covering UTF-8 console output (`deck_builder`, `qa_audit`, `render_slides`) and slide-size label consistency.

## 1.0.0

- Initial release of `bento-slides` skill and native editable `.pptx` generation engine across 13 distinct bento soft-card layout archetypes.
- Implemented DrawingML precision helpers: calibrated physical corner radii, soft 7% `#0F172A` ambient drop shadows on elevated white cards, master drop-shadow suppression (`<a:effectLst/>`) on flat shapes/tracks/bars, rounded-top stacked column segments (`ROUND_2_SAME_RECTANGLE`), rounded-corner image clipping, and dual `<asvg:svgBlip>` + `@4x` tinted PNG Lucide icons.
- Added Vietnamese-safe typography defaults (`Segoe UI`, 0 missing diacritics) with TTF/TTC `cmap` glyph coverage verification and cross-platform fallbacks.
- Added Two-Tier QA pipeline: `scripts/qa_audit.py` (structural bounds, `bento:<role>` sibling overlap, Pillow `getbbox()` text overflow, WCAG contrast, Vietnamese glyph check, and consecutive layout diversity) and `scripts/render_slides.py` (Windows PowerPoint COM `DispatchEx` / Linux+macOS `soffice` + `PyMuPDF` rasterization, outer `16px` border purity check, and 4-column preview grid export).
- Packaged for Antigravity, Codex, Gemini CLI, Claude Code, Cursor, and pi (`SKILL.md`, `.claude-plugin/`, `.cursor-plugin/`, `agents/openai.yaml`, `package.json`, `scripts/validate-package.py`).

# Changelog

## 1.0.0

- Initial release of `bento-slides` skill and native editable `.pptx` generation engine across 13 distinct bento soft-card layout archetypes.
- Implemented DrawingML precision helpers: calibrated physical corner radii, soft 7% `#0F172A` ambient drop shadows on elevated white cards, master drop-shadow suppression (`<a:effectLst/>`) on flat shapes/tracks/bars, rounded-top stacked column segments (`ROUND_2_SAME_RECTANGLE`), rounded-corner image clipping, and dual `<asvg:svgBlip>` + `@4x` tinted PNG Lucide icons.
- Added Vietnamese-safe typography defaults (`Segoe UI`, 0 missing diacritics) with TTF/TTC `cmap` glyph coverage verification and cross-platform fallbacks.
- Added Two-Tier QA pipeline: `scripts/qa_audit.py` (structural bounds, `bento:<role>` sibling overlap, Pillow `getbbox()` text overflow, WCAG contrast, Vietnamese glyph check, and consecutive layout diversity) and `scripts/render_slides.py` (Windows PowerPoint COM `DispatchEx` / Linux+macOS `soffice` + `PyMuPDF` rasterization, outer `16px` border purity check, and 4-column preview grid export).
- Packaged for Antigravity, Codex, Gemini CLI, Claude Code, Cursor, and pi (`SKILL.md`, `.claude-plugin/`, `.cursor-plugin/`, `agents/openai.yaml`, `package.json`, `scripts/validate-package.py`).

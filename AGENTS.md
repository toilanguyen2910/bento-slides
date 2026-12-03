# Guide for agents

Maintainer guide for `bento-slides`. Keep the skill portable across Antigravity, Claude Code, Codex, Cursor, and pi.

## Key files

- `SKILL.md`: Primary skill prompt (`<= 3,500` words). Uses progressive disclosure pointing to `references/` and `scripts/`.
- `references/design-tokens.md`: Canvas geometry, surface/ink tokens, 5 semantic pastel pairs, soft ambient shadow XML, calibrated radii, typography scale, and Vietnamese font safety rules.
- `references/layout-archetypes.md`: Detailed coordinate blueprints and content word budgets for all 13 slide archetypes.
- `references/deck-schema.md`: Declarative YAML/JSON deck schema and CLI workflow flags.
- `scripts/theme.py`, `scripts/xml_helpers.py`, `scripts/icons.py`: Core palette tokens, DrawingML XML primitives, and offline dual SVG+PNG icon resolver.
- `scripts/components.py`, `scripts/charts.py`, `scripts/layouts.py`, `scripts/deck_builder.py`: Reusable bento cards, custom rounded-top stacked column & track bar charts, 13 archetype renderers, and YAML/JSON -> `.pptx` CLI.
- `scripts/qa_audit.py`: Tier 1 structural bounds, `bento:<role>` overlap, Pillow `getbbox()` text overflow, WCAG contrast, Vietnamese glyph, and layout diversity audit CLI.
- `scripts/render_slides.py`: Tier 2 PowerPoint COM (Windows) / LibreOffice + PyMuPDF (Linux/macOS) slide rasterizer, outer `16px` border purity check, and 4-column contact sheet generator.
- `scripts/validate-package.py`: Validates manifests, version/description parity, `SKILL.md` word budget, relative links, and 13-archetype table consistency across `SKILL.md` and `references/`.
- `.claude-plugin/`, `.cursor-plugin/`, `package.json`, `agents/openai.yaml`: Multi-agent distribution manifests.

## Rules for changes

- Keep `metadata.version` in `SKILL.md`, the top heading of `CHANGELOG.md`, `.claude-plugin/plugin.json`, and `.cursor-plugin/plugin.json` identical (`1.0.0`).
- Keep the first sentence of `SKILL.md`'s `description` identical across `.claude-plugin/plugin.json`, `.claude-plugin/marketplace.json`, `.cursor-plugin/plugin.json`, and `package.json`.
- Keep the second sentence of `SKILL.md`'s `description` starting with `"Use when..."` describing triggering conditions only (no workflow summary).
- Keep all 13 canonical archetype IDs synchronized across `scripts/layouts.py`, `SKILL.md`, `references/layout-archetypes.md`, and `references/deck-schema.md`.
- Before pushing, run:
  - `ruff check scripts tests`
  - `pytest tests -v`
  - `python scripts/validate-package.py`
  - `npx --yes skills add . --list`

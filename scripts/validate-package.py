#!/usr/bin/env python3
"""Validate bento-slides manifests, SKILL.md budget & triggers, relative links, and 13-archetype parity."""

from __future__ import annotations

import argparse
import json
import re
import sys
import tomllib
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
MAX_SKILL_WORDS = 3500
MAX_DESC_CHARS = 1024

CANONICAL_ARCHETYPES: tuple[str, ...] = (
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


def _read_text(path: Path, errors: list[str]) -> str:
    try:
        return path.read_text(encoding="utf-8")
    except OSError as exc:
        errors.append(f"Cannot read {path}: {exc}")
        return ""


def _load_json(path: Path, errors: list[str]) -> dict:
    raw = _read_text(path, errors)
    if not raw:
        return {}
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        errors.append(f"Invalid JSON in {path}: {exc}")
        return {}


def _split_first_sentence(text: str) -> tuple[str, str]:
    match = re.match(r"^(.*?\.)\s+(.*)$", text.strip())
    if not match:
        return text.strip(), ""
    return match.group(1).strip(), match.group(2).strip()


def validate_repo(root: Path = ROOT, require_preview: bool = False) -> list[str]:
    """Return a list of validation errors for the bento-slides repository."""
    errors: list[str] = []
    skill_path = root / "SKILL.md"
    skill_files = {p.relative_to(root) for p in root.rglob("SKILL.md")}
    expected_skills = {Path("SKILL.md")}
    if skill_path.is_symlink() or skill_files != expected_skills:
        errors.append(f"Expected SKILL.md files {sorted(map(str, expected_skills))}; found {sorted(map(str, skill_files))}")

    skill = _read_text(skill_path, errors)
    readme = _read_text(root / "README.md", errors)
    changelog = _read_text(root / "CHANGELOG.md", errors)
    design_tokens = _read_text(root / "references" / "design-tokens.md", errors)
    layout_arch_doc = _read_text(root / "references" / "layout-archetypes.md", errors)
    schema_doc = _read_text(root / "references" / "deck-schema.md", errors)
    openai_yaml = _read_text(root / "agents" / "openai.yaml", errors)
    pyproject_raw = _read_text(root / "pyproject.toml", errors)

    plugin = _load_json(root / ".claude-plugin" / "plugin.json", errors)
    marketplace = _load_json(root / ".claude-plugin" / "marketplace.json", errors)
    cursor_plugin = _load_json(root / ".cursor-plugin" / "plugin.json", errors)
    pkg = _load_json(root / "package.json", errors)

    if not skill:
        return errors

    fm_match = re.match(r"\A---\r?\n(.*?)\r?\n---\r?\n", skill, re.DOTALL)
    if not fm_match:
        errors.append("SKILL.md must begin with valid YAML frontmatter.")
        return errors
    yaml_meta = fm_match.group(1)

    for bad_key in ("version:", "compatibility:", "allowed-tools:"):
        if re.search(rf"(?m)^{re.escape(bad_key)}", yaml_meta):
            errors.append(f"Remove unsupported top-level YAML field '{bad_key[:-1]}' from SKILL.md.")

    name_match = re.search(r"(?m)^name:\s*([a-z0-9-]+)\s*$", yaml_meta)
    if not name_match or name_match.group(1) != "bento-slides":
        errors.append("SKILL.md frontmatter 'name' must be 'bento-slides'.")

    pyproject_ver = ""
    pyproject_desc = ""
    if pyproject_raw:
        try:
            py_data = tomllib.loads(pyproject_raw)
            pyproject_ver = str(py_data.get("project", {}).get("version", ""))
            pyproject_desc = str(py_data.get("project", {}).get("description", ""))
        except tomllib.TOMLDecodeError as exc:
            errors.append(f"Invalid TOML in pyproject.toml: {exc}")

    ver_match = re.search(r'(?m)^\s+version:\s*["\']?([0-9]+\.[0-9]+\.[0-9]+)["\']?\s*$', yaml_meta)
    ch_match = re.search(r"(?m)^## ([0-9]+\.[0-9]+\.[0-9]+)\r?$", changelog)
    versions = {
        ver_match.group(1) if ver_match else "",
        ch_match.group(1) if ch_match else "",
        str(plugin.get("version", "")),
        str(cursor_plugin.get("version", "")),
        pyproject_ver,
    }
    if "" in versions or len(versions) != 1:
        errors.append(f"Version mismatch across SKILL.md/CHANGELOG/manifests/pyproject: {sorted(versions)}")

    if plugin.get("skills") != ["./"]:
        errors.append("Set .claude-plugin/plugin.json 'skills' to ['./'].")
    if "skills" in cursor_plugin:
        errors.append("Omit 'skills' from .cursor-plugin/plugin.json.")
    if "version" in pkg:
        errors.append("Omit 'version' from package.json (pi installs from git).")
    if pkg.get("pi", {}).get("skills") != ["./"]:
        errors.append("Set package.json 'pi.skills' to ['./'].")
    if "$bento-slides" not in openai_yaml:
        errors.append("agents/openai.yaml must invoke $bento-slides in default_prompt.")

    desc_match = re.search(r"(?m)^description: \|\r?\n((?:  .*\r?\n)+)", yaml_meta + "\n")
    if not desc_match:
        errors.append("Write SKILL.md description as a multi-line indented block (description: |).")
    else:
        skill_desc = " ".join(desc_match.group(1).split())
        if len(skill_desc) > MAX_DESC_CHARS:
            errors.append(f"SKILL.md description is {len(skill_desc)} chars; limit is {MAX_DESC_CHARS}.")

        first_sentence, second_sentence = _split_first_sentence(skill_desc)
        if not second_sentence.startswith("Use when "):
            errors.append(
                "SKILL.md description second sentence must start with 'Use when ' listing triggering conditions only."
            )

        manifest_descs = {
            str(plugin.get("description", "")),
            str(cursor_plugin.get("description", "")),
            str(pkg.get("description", "")),
            pyproject_desc,
            *(str(p.get("description", "")) for p in marketplace.get("plugins", [])),
        }
        if len(manifest_descs) != 1 or first_sentence != next(iter(manifest_descs)):
            errors.append(
                f"Manifest descriptions must match first sentence of SKILL.md exactly: {sorted(manifest_descs)}"
            )

    word_count = len(skill.split())
    if word_count > MAX_SKILL_WORDS:
        errors.append(f"SKILL.md has {word_count} words; limit is {MAX_SKILL_WORDS:,} words.")

    # Check relative links in SKILL.md and references/*.md
    for doc_name, doc_text in (
        ("SKILL.md", skill),
        ("references/design-tokens.md", design_tokens),
        ("references/layout-archetypes.md", layout_arch_doc),
        ("references/deck-schema.md", schema_doc),
    ):
        for rel_path in sorted(
            set(re.findall(r"(?:references/[A-Za-z0-9._-]+|scripts/[A-Za-z0-9._-]+|examples/[A-Za-z0-9._/-]+)", doc_text))
        ):
            if not (root / rel_path).exists():
                errors.append(f"Broken file reference in {doc_name}: {rel_path}")

    # Check README showcase image declaration and optional existence gate
    if "![Bento Slides Showcase](docs/preview_grid.png)" not in readme:
        errors.append("README.md must embed '![Bento Slides Showcase](docs/preview_grid.png)'.")
    if require_preview and not (root / "docs" / "preview_grid.png").exists():
        errors.append("Missing docs/preview_grid.png showcase preview image.")

    # Check 13-archetype consistency across SKILL.md, references/, and README.md
    skill_arches = re.findall(r"(?m)^\|\s*0?([0-9]+)\s*\|\s*`([a-z0-9_]+)`\s*\|", skill)
    readme_arches = re.findall(r"(?m)^\|\s*0?([0-9]+)\s*\|\s*`([a-z0-9_]+)`\s*\|", readme)
    ref_arch_headings = re.findall(r"(?m)^###\s+([0-9]+)\.\s+`([a-z0-9_]+)`\s*$", layout_arch_doc)
    schema_arch_headings = re.findall(r"(?m)^###\s+([0-9]+)\.\s+`([a-z0-9_]+)`\s*$", schema_doc)

    expected_numbered = [(str(i), name) for i, name in enumerate(CANONICAL_ARCHETYPES, start=1)]
    for label, found in (
        ("SKILL.md", skill_arches),
        ("README.md", readme_arches),
        ("references/layout-archetypes.md", ref_arch_headings),
        ("references/deck-schema.md", schema_arch_headings),
    ):
        if found != expected_numbered:
            errors.append(f"13-archetype table mismatch in {label}: got {found}")

    # Also cross-check scripts/layouts.py ARCHETYPE_NAMES if present
    layouts_py = root / "scripts" / "layouts.py"
    if layouts_py.exists():
        layouts_txt = _read_text(layouts_py, errors)
        m_tup = re.search(r"ARCHETYPE_NAMES(?:\s*:\s*[^=]+)?\s*=\s*\((.*?)\)", layouts_txt, re.DOTALL)
        if m_tup:
            code_names = tuple(re.findall(r'["\']([a-z0-9_]+)["\']', m_tup.group(1)))
            if code_names != CANONICAL_ARCHETYPES:
                errors.append(f"scripts/layouts.py ARCHETYPE_NAMES mismatch: {code_names}")

    return errors


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Validate bento-slides packaging, manifests, links, and archetype parity.")
    parser.add_argument("--require-preview", action="store_true", help="Also require docs/preview_grid.png to exist on disk.")
    args = parser.parse_args(argv)

    errors = validate_repo(ROOT, require_preview=args.require_preview)
    if errors:
        for err in errors:
            print(f"ERROR: {err}", file=sys.stderr)
        return 1
    word_count = len((ROOT / "SKILL.md").read_text(encoding="utf-8").split())
    print(f"bento-slides package valid (SKILL.md: {word_count} words)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

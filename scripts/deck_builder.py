"""Declarative YAML/JSON -> editable 16:9 Bento Soft-Card .pptx builder and CLI."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

import yaml
from pptx import Presentation
from pptx.util import Inches

# Allow direct invocation (`python scripts/deck_builder.py ...`) without PYTHONPATH=.
_REPO_ROOT = Path(__file__).resolve().parent.parent
if str(_REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(_REPO_ROOT))

from scripts.layouts import ARCHETYPE_NAMES, LAYOUT_REGISTRY, render_slide  # noqa: E402
from scripts.theme import SLIDE_H_IN, SLIDE_W_IN, ThemeConfig  # noqa: E402

# 16:9 is 12192000 x 6858000 EMU; ECMA-376 preset label for that aspect is `screen16x9`.
_SCREEN_16X9_ASPECT_TOLERANCE = 0.005


def ensure_utf8_stdout() -> None:
    """Force UTF-8 CLI output so non-ASCII deck paths/names never crash a cp1252 console."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            reconfigure(encoding="utf-8", errors="backslashreplace")


def normalize_slide_size(prs: Presentation) -> None:
    """Label the 16:9 slide size consistently with its dimensions.

    `PRESENTATION()` reuses the bundled default template, whose `<p:sldSz>` carries a stale
    `type="screen4x3"` label. Dimensions are set separately by callers; this rewrites the label
    to match, or drops it when the aspect is not a known preset.
    """
    sld_sz = prs.part._element.sldSz  # noqa: SLF001 - python-pptx exposes no public sldSz API
    cx = int(sld_sz.get("cx") or 0)
    cy = int(sld_sz.get("cy") or 0)
    if not cx or not cy:
        return
    if abs(cx / cy - (16 / 9)) <= _SCREEN_16X9_ASPECT_TOLERANCE:
        sld_sz.set("type", "screen16x9")
    else:
        sld_sz.attrib.pop("type", None)


def load_spec(spec_or_path: dict[str, Any] | Path | str) -> tuple[dict[str, Any], Path | None]:
    """Load a deck specification from a dict, YAML file, or JSON file."""
    if isinstance(spec_or_path, dict):
        return spec_or_path, None

    path = Path(spec_or_path).resolve()
    raw_text = path.read_text(encoding="utf-8")
    data = json.loads(raw_text) if path.suffix.lower() == ".json" else yaml.safe_load(raw_text)
    if not isinstance(data, dict):
        raise ValueError(f"Deck spec at {path} must deserialize to a mapping/object.")
    return data, path.parent


def _build_theme(theme_dict: dict[str, Any] | None) -> ThemeConfig:
    return ThemeConfig.from_dict(theme_dict)


def _validate_spec_basics(spec: dict[str, Any]) -> list[str]:
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise ValueError("Deck spec must define a non-empty 'slides' list.")

    archetypes: list[str] = []
    for idx, slide_spec in enumerate(slides, start=1):
        if not isinstance(slide_spec, dict):
            raise ValueError(f"Slide #{idx} must be a mapping/object.")
        arch = str(
            slide_spec.get("archetype")
            or slide_spec.get("layout")
            or slide_spec.get("type")
            or ""
        ).strip()
        if arch not in LAYOUT_REGISTRY:
            raise ValueError(
                f"Slide #{idx} has invalid archetype '{arch}'. "
                f"Valid archetypes: {', '.join(ARCHETYPE_NAMES)}"
            )
        archetypes.append(arch)
    return archetypes


def build_deck(
    spec: dict[str, Any] | Path | str,
    output_pptx: Path | str,
    run_qa: bool = True,
    render_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Validate spec, generate editable 16:9 .pptx, optionally run Tier-1 QA and render PNGs."""
    spec_data, base_dir = load_spec(spec)
    archetypes = _validate_spec_basics(spec_data)
    theme = _build_theme(spec_data.get("theme"))

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)
    normalize_slide_size(prs)
    blank_layout = prs.slide_layouts[6]

    for idx, slide_spec in enumerate(spec_data["slides"], start=1):
        slide = prs.slides.add_slide(blank_layout)
        render_slide(slide, slide_spec, theme, base_dir=base_dir, slide_num=idx)

    out_path = Path(output_pptx).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))

    result: dict[str, Any] = {
        "output": str(out_path),
        "slide_count": len(archetypes),
        "archetypes": archetypes,
        "qa_passed": None,
        "qa_errors": [],
        "qa_warnings": [],
    }

    if run_qa:
        try:
            from scripts.qa_audit import audit_presentation

            report = audit_presentation(out_path, expected_archetypes=archetypes)
            result["qa_passed"] = bool(report.passed)
            result["qa_errors"] = list(report.errors)
            result["qa_warnings"] = list(report.warnings)
        except ImportError:
            result["qa_passed"] = None

    if render_dir is not None:
        from scripts.render_slides import render_pptx

        render_res = render_pptx(out_path, Path(render_dir).resolve())
        result["render"] = {
            "out_dir": str(Path(render_dir).resolve()),
            "slide_images": getattr(render_res, "slide_images", []),
        }

    return result


def main(argv: list[str] | None = None) -> int:
    ensure_utf8_stdout()
    parser = argparse.ArgumentParser(
        description="Build an editable 16:9 Bento Soft-Card PowerPoint deck from YAML/JSON."
    )
    parser.add_argument("spec", type=Path, help="Input YAML or JSON deck specification")
    parser.add_argument("-o", "--output", type=Path, required=True, help="Output .pptx file path")
    parser.add_argument("--no-qa", action="store_true", help="Skip Tier-1 structural QA audit")
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Return non-zero exit code if QA audit reports errors or warnings",
    )
    parser.add_argument(
        "--render",
        type=Path,
        default=None,
        help="Optional directory to render PNG slides via Tier-2 renderer",
    )
    args = parser.parse_args(argv)

    summary = build_deck(
        args.spec,
        args.output,
        run_qa=not args.no_qa,
        render_dir=args.render,
    )
    print(json.dumps(summary, ensure_ascii=False, indent=2))

    if not args.no_qa and summary["qa_passed"] is False:
        return 1
    if args.strict and summary["qa_warnings"]:
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

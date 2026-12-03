"""End-to-end tests for Bento Soft-Card deck builder and all 13 layout archetypes."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

from scripts.deck_builder import build_deck
from scripts.layouts import ARCHETYPE_NAMES
from scripts.xml_helpers import get_shape_role

REPO_ROOT = Path(__file__).resolve().parent.parent
VI_SAMPLE_YAML = REPO_ROOT / "examples" / "sample_check_in_deck.yaml"
EN_QUICKSTART_YAML = REPO_ROOT / "examples" / "quickstart_en_deck.yaml"


def test_build_vietnamese_13_archetype_deck(tmp_path: Path) -> None:
    """Build the 13-slide Vietnamese deck and verify all 13 archetypes, roles, shadows, and radii."""
    out_pptx = tmp_path / "sample_check_in.pptx"
    result = build_deck(VI_SAMPLE_YAML, out_pptx, run_qa=False)

    assert out_pptx.exists()
    assert result["slide_count"] == 13
    assert tuple(result["archetypes"]) == ARCHETYPE_NAMES

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 13
    assert round(prs.slide_width.inches, 3) == 13.333
    assert round(prs.slide_height.inches, 3) == 7.500

    for idx, slide in enumerate(prs.slides):
        assert slide.name == f"bento:{ARCHETYPE_NAMES[idx]}"
        for shape in slide.shapes:
            assert get_shape_role(shape) is not None, (
                f"Slide {idx + 1} shape '{shape.name}' missing bento:<role> tag"
            )
            if not getattr(shape, "has_table", False):
                assert shape.shadow.inherit is False, (
                    f"Slide {idx + 1} shape '{shape.name}' left shadow.inherit=True"
                )

    # Verify Slide 8 uses ROUND_2_SAME_RECTANGLE on top segments
    slide_8 = prs.slides[7]
    round2_shapes = [
        sh
        for sh in slide_8.shapes
        if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE
        and "ROUND_2_SAME" in str(sh.auto_shape_type)
    ]
    assert len(round2_shapes) == 7
    for sh in round2_shapes:
        assert sh.adjustments[0] > 0.0
        assert sh.adjustments[1] == 0.0


def test_build_english_quickstart_deck(tmp_path: Path) -> None:
    """Build the 6-slide English showcase deck and verify slide numbers and non-repeating layouts."""
    out_pptx = tmp_path / "quickstart_en.pptx"
    result = build_deck(EN_QUICKSTART_YAML, out_pptx, run_qa=False)

    assert out_pptx.exists()
    assert result["slide_count"] == 6
    archs = result["archetypes"]
    assert all(archs[i] != archs[i - 1] for i in range(1, len(archs)))

    prs = Presentation(str(out_pptx))
    assert len(prs.slides) == 6
    # Slide 3 (bento_2x2_to_target) should embed 4 icons + 1 arrow image/shape
    slide_3 = prs.slides[2]
    icons = [sh for sh in slide_3.shapes if get_shape_role(sh) == "icon"]
    assert len(icons) == 4


def test_optional_qa_integration_when_available(tmp_path: Path) -> None:
    """When qa_audit is installed, build_deck(run_qa=True) passes cleanly on both sample decks."""
    try:
        import scripts.qa_audit  # noqa: F401
    except ImportError:
        return

    vi_out = tmp_path / "vi_qa.pptx"
    en_out = tmp_path / "en_qa.pptx"
    vi_res = build_deck(VI_SAMPLE_YAML, vi_out, run_qa=True)
    en_res = build_deck(EN_QUICKSTART_YAML, en_out, run_qa=True)

    assert vi_res["qa_passed"] is True, f"VI QA errors: {vi_res['qa_errors']}"
    assert en_res["qa_passed"] is True, f"EN QA errors: {en_res['qa_errors']}"

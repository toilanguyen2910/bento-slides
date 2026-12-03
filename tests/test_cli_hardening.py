"""Regression tests for Windows console encoding safety and slide-size metadata consistency."""

from __future__ import annotations

import codecs
import io
import json
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

from scripts import deck_builder, qa_audit, render_slides
from scripts.deck_builder import build_deck
from scripts.theme import SLIDE_H_IN, SLIDE_W_IN

REPO_ROOT = Path(__file__).resolve().parent.parent
VI_SAMPLE_YAML = REPO_ROOT / "examples" / "sample_check_in_deck.yaml"
EN_QUICKSTART_YAML = REPO_ROOT / "examples" / "quickstart_en_deck.yaml"


class Cp1252Console(io.TextIOWrapper):
    """Stdout stand-in that behaves like a Windows cp1252 console: non-ASCII raises on write.

    `reconfigure()` mirrors CPython's `TextIOWrapper.reconfigure`, so a CLI that hardens its own
    output actually takes effect here instead of silently no-op'ing.
    """

    def __init__(self) -> None:
        super().__init__(io.BytesIO(), encoding="cp1252", errors="strict", newline="")

    def reconfigure(self, *args: object, **kwargs: object) -> None:
        super().reconfigure(*args, **kwargs)
        if self.encoding.lower().replace("-", "") != "utf8":
            raise AssertionError(f"expected a UTF-8 reconfigure, got encoding={self.encoding!r}")

    def text(self) -> str:
        self.flush()
        return self.buffer.getvalue().decode("utf-8")  # type: ignore[union-attr]


class console_capture:
    """Swap `sys.stdout`/`sys.stderr` for real during a call, then restore unconditionally.

    Deliberately avoids `monkeypatch.setattr`: that writes through the *global* `sys` module, which
    displaces pytest's capture object. Under that displacement an escaping `UnicodeEncodeError`
    unwinds into a dead stream and pytest reports a bogus PASS, which would hide the very
    regression these tests exist to catch.
    """

    def __init__(self, out: Cp1252Console, err: Cp1252Console | None = None) -> None:
        self.out = out
        self.err = err or Cp1252Console()

    def __enter__(self) -> tuple[Cp1252Console, Cp1252Console]:
        self._saved = (deck_builder.sys.stdout, deck_builder.sys.stderr)
        deck_builder.sys.stdout, deck_builder.sys.stderr = self.out, self.err
        return self.out, self.err

    def __exit__(self, *exc: object) -> None:
        deck_builder.sys.stdout, deck_builder.sys.stderr = self._saved


@pytest.mark.parametrize("module", [deck_builder, qa_audit, render_slides])
def test_every_cli_entry_point_hardens_stdout(module: object) -> None:
    """Each CLI module must expose a UTF-8 stdout hardening hook."""
    assert hasattr(module, "_ensure_utf8_stdout") or hasattr(module, "ensure_utf8_stdout")


def test_deck_builder_cli_survives_cp1252_console(tmp_path: Path) -> None:
    """REGRESSION: build_deck writes the .pptx, then the JSON summary crashed a cp1252 console."""
    # The output path must contain non-ASCII: it is echoed into the JSON summary, and ASCII-only
    # paths never reproduce the crash (which is why this test pins its own directory name).
    out_dir = tmp_path / "Đầu đường xó chợ"
    out_dir.mkdir()
    out_pptx = out_dir / "vi_out.pptx"
    assert not str(out_pptx).isascii()

    console = Cp1252Console()
    with console_capture(console):
        exit_code = deck_builder.main([str(VI_SAMPLE_YAML), "-o", str(out_pptx)])

    # Pre-fix: UnicodeEncodeError escaped main() while out_pptx already existed on disk.
    assert out_pptx.exists()
    assert exit_code in (0, 1)
    emitted = console.text()
    assert emitted.startswith("{")
    summary = json.loads(emitted)
    assert summary["slide_count"] == 13
    assert summary["output"].endswith("vi_out.pptx")
    assert not emitted.isascii()


def test_qa_audit_cli_survives_cp1252_console(tmp_path: Path) -> None:
    """qa_audit --json also prints ensure_ascii=False JSON and must not crash on cp1252."""
    out_dir = tmp_path / "Đầu đường xó chợ"
    out_dir.mkdir()
    out_pptx = out_dir / "vi_qa.pptx"
    build_deck(VI_SAMPLE_YAML, out_pptx, run_qa=False)
    assert not str(out_pptx).isascii()

    console = Cp1252Console()
    with console_capture(console):
        exit_code = qa_audit.main([str(out_pptx), "--json"])

    emitted = console.text()
    payload = json.loads(emitted)
    assert exit_code == (0 if payload["passed"] else 1)
    # The deck path itself is ASCII-safe JSON here; assert the flag path instead of isascii.
    assert payload["slide_metrics"]
    assert any(m["has_vietnamese"] for m in payload["slide_metrics"])


def test_ensure_utf8_stdout_is_a_noop_on_streams_without_reconfigure() -> None:
    """Older/redirected streams without `reconfigure` must not break the CLI entry point."""
    saved = deck_builder.sys.stdout, deck_builder.sys.stderr
    try:
        deck_builder.sys.stdout = io.StringIO()
        deck_builder.sys.stderr = io.StringIO()
        deck_builder.ensure_utf8_stdout()
    finally:
        deck_builder.sys.stdout, deck_builder.sys.stderr = saved


def test_cp1252_console_really_crashes_without_the_fix() -> None:
    """Guard the guard: prove the simulated console reproduces the original UnicodeEncodeError."""
    console = Cp1252Console()
    with pytest.raises(UnicodeEncodeError):
        console.write(json.dumps({"output": "Đầu đường xó chợ/deck.pptx"}, ensure_ascii=False))
    assert codecs.lookup("cp1252").name == "cp1252"


def _sld_sz(pptx_path: Path) -> tuple[str, int, int]:
    with zipfile.ZipFile(pptx_path) as zin:
        xml = zin.read("ppt/presentation.xml").decode("utf-8")
    start = xml.index("<p:sldSz")
    end = xml.index("/>", start) + 2
    tag = xml[start:end]
    cx = int(tag.split('cx="')[1].split('"')[0])
    cy = int(tag.split('cy="')[1].split('"')[0])
    sld_type = tag.split('type="')[1].split('"')[0] if 'type="' in tag else ""
    return sld_type, cx, cy


@pytest.mark.parametrize("spec_path", [VI_SAMPLE_YAML, EN_QUICKSTART_YAML], ids=["vi", "en"])
def test_generated_deck_does_not_claim_screen4x3_at_16x9(tmp_path: Path, spec_path: Path) -> None:
    """REGRESSION: python-pptx's default template left type="screen4x3" on 16:9 dimensions."""
    out_pptx = tmp_path / "deck.pptx"
    build_deck(spec_path, out_pptx, run_qa=False)

    sld_type, cx, cy = _sld_sz(out_pptx)
    # 13.3333in x 7.5in as python-pptx quantizes it; ~16:9 either way.
    assert (cx, cy) == (12191695, 6858000)
    assert abs(cx / cy - 16 / 9) < 0.005
    assert sld_type != "screen4x3"
    assert sld_type == "screen16x9"


def test_default_presentation_template_is_the_stale_source() -> None:
    """Document the root cause: a fresh python-pptx Presentation already carries the 4:3 label."""
    prs = Presentation()
    assert prs.part._element.sldSz.get("type") == "screen4x3"  # noqa: SLF001

    prs.slide_width = Inches(SLIDE_W_IN)
    prs.slide_height = Inches(SLIDE_H_IN)
    deck_builder.normalize_slide_size(prs)

    assert prs.part._element.sldSz.get("type") == "screen16x9"  # noqa: SLF001


def test_normalize_slide_size_drops_label_for_unusual_aspect() -> None:
    """A non-preset aspect ratio must not advertise a preset label at all."""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(10)
    deck_builder.normalize_slide_size(prs)

    assert "type" not in prs.part._element.sldSz.attrib  # noqa: SLF001

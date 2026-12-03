#!/usr/bin/env python3
"""Tier 2 slide rasterizer (PowerPoint COM on Windows, soffice + PyMuPDF fallback), pixel QA, and 4-column contact sheet.

Prerequisites and troubleshooting
---------------------------------
Tier 2 needs one of:

1. **Microsoft PowerPoint via COM** (Windows only, requires `pywin32`). A *wedged* automation
   instance is the most common failure mode: it raises `PowerPoint could not open the file` (or the
   COM call hangs) for every deck you hand it, including decks that opened fine minutes earlier and
   will open fine again once the stuck instance dies. Repeated identical failures across several
   different, valid decks point at the application instance, not at the file.
   Check and recover:

```text
tasklist /FI "IMAGENAME eq POWERPNT.EXE"     # note the PID
taskkill /F /PID <pid>                       # kill only a wedged automation instance
```

   Close any interactive PowerPoint windows first, save your work, and prefer killing the specific
   PID over `taskkill /IM POWERPNT.EXE`. Confirm recovery by exporting one small deck twice; if the
   second run succeeds, the instance was the problem.
2. **LibreOffice** (`soffice` or `libreoffice` on `PATH`) plus `pymupdf`. If neither tool is on
   `PATH`, Tier 2 cannot run at all; install LibreOffice or render on a Windows host with PowerPoint.

Missing prerequisites raise a single explicit `RuntimeError`. This module intentionally does **not**
retry or silently switch backends: a real defect (corrupt package, off-slide shape, missing font) must
stay visible instead of being masked by retries.
"""

from __future__ import annotations

import argparse
import contextlib
import json
import math
import shutil
import subprocess
import sys
import tempfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.enum.dml import MSO_FILL


@dataclass
class RenderResult:
    """Result returned by `render_pptx`."""

    backend: str
    slides: list[dict[str, Any]] = field(default_factory=list)
    contact_sheet: str | None = None
    passed: bool = True
    errors: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[dict[str, Any]] = field(default_factory=list)

    @property
    def slide_images(self) -> list[str]:
        return [str(s["path"]) for s in self.slides if "path" in s]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _extract_expected_slide_bgs(pptx_path: Path) -> list[tuple[int, int, int] | None]:
    prs = Presentation(str(pptx_path))
    bgs: list[tuple[int, int, int] | None] = []
    for slide in prs.slides:
        try:
            fill = slide.background.fill
            if fill.type == MSO_FILL.SOLID and fill.fore_color.rgb is not None:
                rgb_obj = fill.fore_color.rgb
                bgs.append((int(rgb_obj[0]), int(rgb_obj[1]), int(rgb_obj[2])))
                continue
        except Exception:
            pass
        bgs.append(None)
    return bgs


def _render_via_powerpoint_com(pptx_path: Path, out_dir: Path, width: int, height: int) -> list[Path]:
    import pythoncom
    import win32com.client

    abs_pptx = str(pptx_path.resolve())
    pythoncom.CoInitialize()
    app = None
    pres = None
    exported: list[Path] = []
    try:
        app = win32com.client.DispatchEx("PowerPoint.Application")
        pres = app.Presentations.Open(abs_pptx, ReadOnly=1, Untitled=0, WithWindow=0)
        count = int(pres.Slides.Count)
        for idx in range(1, count + 1):
            out_png = out_dir / f"slide_{idx:02d}.png"
            pres.Slides(idx).Export(str(out_png.resolve()), "PNG", width, height)
            exported.append(out_png)
    finally:
        if pres is not None:
            with contextlib.suppress(Exception):
                pres.Close()
        if app is not None:
            with contextlib.suppress(Exception):
                app.Quit()
        pythoncom.CoUninitialize()
    return exported


def _render_via_soffice_pymupdf(pptx_path: Path, out_dir: Path, width: int, height: int) -> list[Path]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("Neither PowerPoint COM nor LibreOffice ('soffice') is available for Tier 2 rendering.")

    import pymupdf

    exported: list[Path] = []
    with tempfile.TemporaryDirectory() as tmp_dir:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp_dir, str(pptx_path.resolve())],
            capture_output=True,
            text=True,
            timeout=120,
            check=False,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"soffice PDF conversion failed ({proc.returncode}): {proc.stderr.strip()}")
        pdfs = list(Path(tmp_dir).glob("*.pdf"))
        if not pdfs:
            raise RuntimeError("soffice succeeded but produced no PDF file.")
        doc = pymupdf.open(str(pdfs[0]))
        try:
            for idx, page in enumerate(doc, start=1):
                zx = width / max(1.0, page.rect.width)
                zy = height / max(1.0, page.rect.height)
                pix = page.get_pixmap(matrix=pymupdf.Matrix(zx, zy), alpha=False)
                out_png = out_dir / f"slide_{idx:02d}.png"
                pix.save(str(out_png))
                exported.append(out_png)
        finally:
            doc.close()
    return exported


def _inspect_slide_pixels(
    png_path: Path,
    slide_num: int,
    expected_bg: tuple[int, int, int] | None,
    border_px: int = 16,
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    im = Image.open(png_path).convert("RGB")
    arr = np.asarray(im, dtype=np.int16)
    h, w, _ = arr.shape
    errs: list[dict[str, Any]] = []

    std_val = float(np.std(arr))
    non_corner = float(np.mean(np.any(np.abs(arr - arr[0, 0]) > 4, axis=-1)))
    is_blank = std_val < 1.5 or non_corner < 0.004
    if is_blank:
        errs.append(
            {
                "slide": slide_num,
                "code": "blank_slide",
                "message": f"Rendered frame {png_path.name} appears blank (std={std_val:.2f}, active={non_corner:.4f})",
            }
        )

    # Sample outer border frame (16px on each side)
    b = min(border_px, h // 4, w // 4)
    top_strip = arr[:b, :, :].reshape(-1, 3)
    bot_strip = arr[-b:, :, :].reshape(-1, 3)
    left_strip = arr[b:-b, :b, :].reshape(-1, 3)
    right_strip = arr[b:-b, -b:, :].reshape(-1, 3)
    border_pixels = np.concatenate([top_strip, bot_strip, left_strip, right_strip], axis=0)

    ref_rgb = np.array(expected_bg, dtype=np.int16) if expected_bg is not None else np.median(border_pixels, axis=0).astype(np.int16)
    max_channel_diff = np.max(np.abs(border_pixels - ref_rgb), axis=1)
    impure_ratio = float(np.mean(max_channel_diff > 12))
    border_pure = impure_ratio <= 0.01

    if not border_pure:
        errs.append(
            {
                "slide": slide_num,
                "code": "outer_border_bleed",
                "message": (
                    f"Slide {slide_num} outer {b}px margin has {impure_ratio * 100:.2f}% impure pixels "
                    f"against expected RGB {tuple(int(x) for x in ref_rgb)}"
                ),
            }
        )

    metrics = {
        "slide": slide_num,
        "path": str(png_path),
        "width": w,
        "height": h,
        "std": round(std_val, 2),
        "active_pixel_ratio": round(non_corner, 4),
        "border_pure": border_pure,
        "border_impure_ratio": round(impure_ratio, 4),
        "expected_bg": [int(x) for x in ref_rgb],
    }
    return metrics, errs


def build_contact_sheet(
    slide_paths: list[Path],
    out_path: Path,
    cols: int = 4,
    thumb_w: int = 480,
    thumb_h: int = 270,
    gutter: int = 20,
) -> Path:
    """Arrange rendered slide PNGs into a crisp 4-column thumbnail contact sheet."""
    if not slide_paths:
        raise ValueError("Cannot build contact sheet from empty slide list.")

    n = len(slide_paths)
    cols = min(cols, max(1, n))
    rows = math.ceil(n / cols)
    canvas_w = gutter + cols * (thumb_w + gutter)
    canvas_h = gutter + rows * (thumb_h + gutter)

    sheet = Image.new("RGB", (canvas_w, canvas_h), (241, 245, 249))
    draw = ImageDraw.Draw(sheet)

    for idx, p in enumerate(slide_paths):
        r = idx // cols
        c = idx % cols
        x = gutter + c * (thumb_w + gutter)
        y = gutter + r * (thumb_h + gutter)

        thumb = Image.open(p).convert("RGB").resize((thumb_w, thumb_h), Image.Resampling.LANCZOS)
        sheet.paste(thumb, (x, y))
        draw.rectangle([x - 1, y - 1, x + thumb_w, y + thumb_h], outline=(203, 213, 225), width=1)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(str(out_path), format="PNG", optimize=True)
    return out_path


def render_pptx(
    pptx_path: Path | str,
    out_dir: Path | str,
    width: int = 1920,
    height: int = 1080,
    contact_sheet: Path | str | None = None,
    expected_outer_colors: list[tuple[int, int, int]] | None = None,
) -> RenderResult:
    """Render PPTX slides to PNG, run pixel QA checks, and optionally generate a 4-column contact sheet."""
    src = Path(pptx_path)
    target_dir = Path(out_dir)
    if not src.exists():
        return RenderResult(
            backend="none",
            passed=False,
            errors=[{"slide": 0, "code": "file_missing", "message": f"PPTX not found: {src}"}],
        )

    target_dir.mkdir(parents=True, exist_ok=True)
    expected_bgs = expected_outer_colors if expected_outer_colors is not None else _extract_expected_slide_bgs(src)

    backend = ""
    png_paths: list[Path] = []
    if sys.platform == "win32":
        try:
            png_paths = _render_via_powerpoint_com(src, target_dir, width, height)
            backend = "powerpoint_com"
        except Exception as com_exc:
            soffice = shutil.which("soffice") or shutil.which("libreoffice")
            if soffice:
                png_paths = _render_via_soffice_pymupdf(src, target_dir, width, height)
                backend = "soffice_pymupdf"
            else:
                raise RuntimeError(f"PowerPoint COM failed ({com_exc}) and 'soffice' is unavailable.") from com_exc
    else:
        png_paths = _render_via_soffice_pymupdf(src, target_dir, width, height)
        backend = "soffice_pymupdf"

    slides_info: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    for idx, p in enumerate(png_paths, start=1):
        exp_bg = expected_bgs[idx - 1] if idx - 1 < len(expected_bgs) else None
        metrics, slide_errs = _inspect_slide_pixels(p, idx, exp_bg)
        slides_info.append(metrics)
        errors.extend(slide_errs)

    grid_out: str | None = None
    if contact_sheet is not None and png_paths:
        grid_path = build_contact_sheet(png_paths, Path(contact_sheet))
        grid_out = str(grid_path)

    return RenderResult(
        backend=backend,
        slides=slides_info,
        contact_sheet=grid_out,
        passed=len(errors) == 0,
        errors=errors,
    )


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Render bento-slides PPTX slides to PNG and inspect outer margins.")
    parser.add_argument("pptx", type=Path, help="Path to generated .pptx file")
    parser.add_argument("--out-dir", type=Path, required=True, help="Directory to write slide_XX.png outputs")
    parser.add_argument("--grid", type=Path, default=None, help="Optional output path for 4-column preview grid PNG")
    parser.add_argument("--width", type=int, default=1920, help="Export width in pixels (default: 1920)")
    parser.add_argument("--height", type=int, default=1080, help="Export height in pixels (default: 1080)")
    parser.add_argument("--json", action="store_true", help="Print structured JSON result")
    return parser


def _ensure_utf8_stdout() -> None:
    """Force UTF-8 CLI output so non-ASCII deck paths never crash a cp1252 console."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            reconfigure(encoding="utf-8", errors="backslashreplace")


def main(argv: list[str] | None = None) -> int:
    _ensure_utf8_stdout()
    args = _build_parser().parse_args(argv)
    res = render_pptx(args.pptx, args.out_dir, width=args.width, height=args.height, contact_sheet=args.grid)
    if args.json:
        print(json.dumps(res.to_dict(), ensure_ascii=False, indent=2))
    else:
        status = "PASS" if res.passed else "FAIL"
        print(f"Render [{status}] via {res.backend}: {len(res.slides)} slides -> {args.out_dir}")
        if res.contact_sheet:
            print(f"  Grid: {res.contact_sheet}")
        for err in res.errors:
            print(f"  ERROR [Slide {err.get('slide')}] ({err.get('code')}): {err.get('message')}")
    return 0 if res.passed else 1


if __name__ == "__main__":
    raise SystemExit(main())

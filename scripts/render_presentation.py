#!/usr/bin/env python3
"""Render a .pptx to PDF and per-slide PNGs (plus an optional contact sheet) for visual QA.

Usage
  render_presentation.py deck.pptx [--outdir renders] [--pdf-only] [--dpi 80] [--sheet] [--timeout 180]
  render_presentation.py --check          # report which renderer was found

Renderer discovery (first hit wins):
  1. $PRESENTATION_SOFFICE_WRAPPER  (a script taking the usual soffice arguments)
  2. the Claude "pptx" skill's sandbox-safe wrapper, if installed (/mnt/skills/public/pptx/...)
  3. `soffice` / `libreoffice` on PATH, run with a private user profile
LibreOffice substitutes fonts it does not have, so layouts using non-safe fonts are approximate.
Transitions and animations are not drawn in PDF output (see references/QUALITY-CHECK.md).
Exit codes: 0 ok, 2 bad input, 3 no renderer / conversion failed.
"""
from __future__ import annotations

import argparse
import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

WRAPPER_CANDIDATES = ["/mnt/skills/public/pptx/scripts/office/soffice.py"]


def find_renderer():
    env = os.environ.get("PRESENTATION_SOFFICE_WRAPPER")
    if env and Path(env).exists():
        return ("wrapper", [sys.executable, env])
    for c in WRAPPER_CANDIDATES:
        if Path(c).exists():
            return ("wrapper", [sys.executable, c])
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return ("soffice", [p])
    return (None, None)


def to_pdf(pptx: Path, outdir: Path, timeout: int) -> Path:
    kind, base = find_renderer()
    if not kind:
        raise RuntimeError("no LibreOffice found (install LibreOffice, or set PRESENTATION_SOFFICE_WRAPPER)")
    outdir.mkdir(parents=True, exist_ok=True)
    cmd = list(base)
    if kind == "soffice":
        profile = Path(tempfile.gettempdir()) / "presentation_skill_lo_profile"
        cmd += [f"-env:UserInstallation=file://{profile}"]
    cmd += ["--headless", "--convert-to", "pdf", "--outdir", str(outdir), str(pptx)]
    try:
        r = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    except subprocess.TimeoutExpired:
        raise RuntimeError(f"LibreOffice timed out after {timeout}s") from None
    pdf = outdir / (pptx.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError(f"conversion produced no PDF. stderr: {r.stderr.strip()[:400]}")
    return pdf


def to_pngs(pdf: Path, outdir: Path, dpi: int) -> list[Path]:
    if not shutil.which("pdftoppm"):
        raise RuntimeError("pdftoppm (poppler-utils) not found; cannot rasterise slides")
    prefix = outdir / "slide"
    for old in outdir.glob("slide-*.png"):
        old.unlink()
    subprocess.run(["pdftoppm", "-png", "-r", str(dpi), str(pdf), str(prefix)], check=True, capture_output=True)
    return sorted(outdir.glob("slide-*.png"))


def contact_sheet(pngs: list[Path], dest: Path, cols: int = 3) -> Path:
    try:
        from PIL import Image
    except ImportError:
        raise RuntimeError("Pillow not installed (pip install pillow)") from None
    ims = [Image.open(p).convert("RGB") for p in pngs]
    w, h = ims[0].size
    scale = min(1.0, 520 / w)
    tw, th = int(w * scale), int(h * scale)
    rows = (len(ims) + cols - 1) // cols
    pad = 10
    sheet = Image.new("RGB", (cols * (tw + pad) + pad, rows * (th + pad) + pad), (225, 228, 230))
    for i, im in enumerate(ims):
        sheet.paste(im.resize((tw, th)), (pad + (i % cols) * (tw + pad), pad + (i // cols) * (th + pad)))
    sheet.save(dest)
    return dest


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx", nargs="?")
    ap.add_argument("--outdir", default="renders")
    ap.add_argument("--pdf-only", action="store_true")
    ap.add_argument("--dpi", type=int, default=80)
    ap.add_argument("--sheet", action="store_true", help="also write contact-sheet.png")
    ap.add_argument("--timeout", type=int, default=180)
    ap.add_argument("--check", action="store_true")
    a = ap.parse_args()
    if a.check:
        kind, cmd = find_renderer()
        print(f"renderer: {kind or 'NONE'} {' '.join(cmd) if cmd else ''}")
        print(f"pdftoppm: {shutil.which('pdftoppm') or 'NONE'}")
        return 0 if kind else 3
    if not a.pptx or not Path(a.pptx).exists():
        ap.error("an existing .pptx path is required")
    out = Path(a.outdir).resolve()
    try:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import fonts as _fonts
        missing = [r["family"] for r in _fonts.status(a.pptx) if r["kind"] != "system" and r["installed_here"] is False]
        if missing:
            print(f"WARN: fonts not installed on this machine: {', '.join(missing)}. The preview/PDF uses substitutes, so spacing "
                  f"and glyph shapes differ from PowerPoint with the fonts installed.", file=sys.stderr)
    except Exception:  # noqa: BLE001  (font audit must never block rendering)
        pass
    try:
        pdf = to_pdf(Path(a.pptx).resolve(), out, a.timeout)
        print(f"pdf: {pdf}")
        if not a.pdf_only:
            pngs = to_pngs(pdf, out, a.dpi)
            for p in pngs:
                print(f"png: {p}")
            if a.sheet and pngs:
                print(f"sheet: {contact_sheet(pngs, out / 'contact-sheet.png')}")
    except (RuntimeError, subprocess.CalledProcessError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 3
    return 0


if __name__ == "__main__":
    sys.exit(main())

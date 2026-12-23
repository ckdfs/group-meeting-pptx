#!/usr/bin/env python3
"""Render a PPTX to PDF and a contact sheet for visual QA against the reference.

A group-meeting deck is only "right" if it looks right. After building, run this
on the new deck (and once on the user's reference deck), then compare the two
contact sheets page by page: red bar, logo, tick motif, text density, formula
scale. Chrome should be identical by construction — this confirms it and catches
content-layout problems (overflow, collisions, blurry figures).

Usage:
    python qa_render.py 组会汇报-本次.pptx --output-dir qa
"""
from __future__ import annotations

import argparse
import shutil
import subprocess
import sys
from pathlib import Path

from PIL import Image


def to_pdf(pptx: Path, out_dir: Path) -> Path:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise SystemExit("LibreOffice (soffice) not found — needed to render PPTX to PDF.")
    subprocess.run(
        [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx)],
        check=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
    )
    pdf = out_dir / (pptx.stem + ".pdf")
    if not pdf.exists():
        raise SystemExit(f"PDF was not produced at {pdf}")
    return pdf


def pdf_to_pngs(pdf: Path, pages_dir: Path, dpi: int) -> list[Path]:
    pdftoppm = shutil.which("pdftoppm")
    if not pdftoppm:
        raise SystemExit("pdftoppm (poppler) not found — needed to render PDF pages.")
    subprocess.run([pdftoppm, "-png", "-r", str(dpi), str(pdf), str(pages_dir / "p")], check=True)
    return sorted(pages_dir.glob("p*.png"))


def contact_sheet(pngs: list[Path], out_path: Path, cols: int, thumb_w: int):
    thumbs = []
    for p in pngs:
        im = Image.open(p).convert("RGB")
        thumbs.append(im.resize((thumb_w, round(im.height * thumb_w / im.width))))
    th = max(t.height for t in thumbs)
    rows = (len(thumbs) + cols - 1) // cols
    pad = 8
    sheet = Image.new("RGB", (cols * thumb_w + (cols + 1) * pad,
                              rows * th + (rows + 1) * pad), "white")
    for i, t in enumerate(thumbs):
        r, c = divmod(i, cols)
        sheet.paste(t, (pad + c * (thumb_w + pad), pad + r * (th + pad)))
    sheet.save(out_path)
    return sheet


def main(argv: list[str]) -> int:
    ap = argparse.ArgumentParser(description="Render a PPTX to PDF + contact sheet for QA.")
    ap.add_argument("pptx", type=Path)
    ap.add_argument("--output-dir", type=Path, default=Path("qa"))
    ap.add_argument("--cols", type=int, default=4)
    ap.add_argument("--thumb-width", type=int, default=480)
    ap.add_argument("--page-dpi", type=int, default=120)
    args = ap.parse_args(argv)

    out = args.output_dir
    out.mkdir(parents=True, exist_ok=True)
    pages_dir = out / "pages"
    pages_dir.mkdir(exist_ok=True)
    if any(pages_dir.iterdir()) and not (pages_dir / ".group-meeting-qa").is_file():
        ap.error("Choose a new --output-dir. Existing pages/ is not a QA folder.")
    (pages_dir / ".group-meeting-qa").touch()
    for old in pages_dir.glob("p-*.png"):
        if old.stem[2:].isdigit():
            old.unlink()

    pdf = to_pdf(args.pptx, out)
    pngs = pdf_to_pngs(pdf, pages_dir, args.page_dpi)
    sheet_path = out / "contact-sheet.png"
    sheet = contact_sheet(pngs, sheet_path, args.cols, args.thumb_width)

    print(f"PDF:           {pdf}")
    print(f"Page images:   {len(pngs)} in {pages_dir}/")
    print(f"Contact sheet: {sheet_path}  ({sheet.width}x{sheet.height})")
    print("Open the contact sheet and per-page images; compare against the reference deck.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))

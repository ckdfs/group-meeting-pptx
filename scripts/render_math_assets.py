#!/usr/bin/env python3
"""Render LaTeX formulas to transparent PNG assets in a Times-style math font.

The lab's group-meeting decks set every formula in MathType, which uses Times
for variables and upright Roman for operators. newtxtext + newtxmath reproduce
that look closely, so a LaTeX-rendered formula sits naturally next to the deck's
own equations instead of reading like a different document (LaTeX's default
Computer Modern would stand out immediately).

Output: one transparent 600 DPI PNG per formula plus manifest.json with pixel
sizes. The build script uses the manifest to place each formula at a chosen
on-slide height while preserving its aspect ratio.

Usage:
    python render_math_assets.py formulas.json --output-dir math

formulas.json is a list, or an object with a "formulas" list:
    {"formulas": [
       {"id": "vpi",   "latex": "V_\\pi",            "mode": "inline"},
       {"id": "ratio", "latex": "r=\\frac{A_1}{A_2}", "mode": "display"}
    ]}
"""
from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

# Times-style preamble. newpxmath/mathptmx are acceptable substitutes if a TeX
# install lacks newtx, but newtx is present on a full TeX Live.
PREAMBLE = r"""\documentclass[border=1pt]{standalone}
\usepackage{mathtools}
\usepackage{newtxtext}
\usepackage{newtxmath}
\usepackage{bm}
\usepackage{xcolor}
"""


@dataclass
class Formula:
    id: str
    latex: str
    mode: str = "inline"
    slide: object = None
    usage: str | None = None
    font_size: int = 12


def require(tool: str) -> str:
    path = shutil.which(tool)
    if not path:
        texbin_cand = Path("/Library/TeX/texbin") / tool
        if texbin_cand.exists():
            return str(texbin_cand)
        raise SystemExit(
            f"Required tool not found on PATH: {tool}. "
            f"Install a TeX distribution (TeX Live / MacTeX)."
        )
    return path


def slug(value: str) -> str:
    clean = re.sub(r"[^A-Za-z0-9_.-]+", "-", value.strip()).strip("-")
    if not clean:
        raise ValueError("Formula id must contain at least one usable character")
    return clean


def load_formulas(path: Path) -> list[Formula]:
    data = json.loads(path.read_text(encoding="utf-8"))
    entries = data.get("formulas", data) if isinstance(data, dict) else data
    if not isinstance(entries, list):
        raise ValueError("Input JSON must be a list or an object with a 'formulas' list")
    formulas: list[Formula] = []
    seen: set[str] = set()
    for index, entry in enumerate(entries, start=1):
        if not isinstance(entry, dict):
            raise ValueError(f"Formula entry {index} must be an object")
        fid = slug(str(entry.get("id", f"formula-{index:03d}")))
        if fid.lower() in seen:   # case-insensitive: macOS/Windows filesystems collide
            raise ValueError(
                f"Duplicate formula id (case-insensitive): {fid!r}. macOS and Windows "
                f"filesystems are case-insensitive, so ids differing only by case "
                f"(e.g. 's-M' vs 's-m', 's-FI' vs 's-fI') write to the SAME .png and "
                f"silently overwrite each other. Make every id unique ignoring case.")
        seen.add(fid.lower())
        latex = str(entry.get("latex", "")).strip()
        if not latex:
            raise ValueError(f"Formula {fid} is missing latex")
        mode = str(entry.get("mode", "inline")).strip().lower()
        if mode not in {"inline", "display", "raw"}:
            raise ValueError(f"Formula {fid} has invalid mode: {mode}")
        formulas.append(Formula(
            id=fid, latex=latex, mode=mode,
            slide=entry.get("slide"), usage=entry.get("usage"),
            font_size=int(entry.get("font_size", 12)),
        ))
    return formulas


def math_body(formula: Formula) -> str:
    if formula.mode == "raw":
        return formula.latex
    if formula.mode == "display":
        return rf"\(\displaystyle {formula.latex}\)"
    return rf"\({formula.latex}\)"


def tex_source(formula: Formula) -> str:
    leading = round(formula.font_size * 1.2, 1)
    return (
        PREAMBLE
        + "\\begin{document}\n"
        + f"\\fontsize{{{formula.font_size}}}{{{leading}}}\\selectfont\n"
        + math_body(formula) + "\n"
        + "\\end{document}\n"
    )


def probe_tex_source(formula: Formula) -> str:
    """Build a LaTeX page placing a solid 3pt rule on TeX y=0 beside the inline formula."""
    leading = round(formula.font_size * 1.2, 1)
    return (
        "\\documentclass{article}\n"
        "\\usepackage{mathtools}\n"
        "\\usepackage{newtxtext}\n"
        "\\usepackage{newtxmath}\n"
        "\\usepackage{bm}\n"
        "\\usepackage{xcolor}\n"
        "\\pagestyle{empty}\n"
        "\\begin{document}\n"
        f"\\fontsize{{{formula.font_size}}}{{{leading}}}\\selectfont\n"
        f"\\noindent\\rule[0pt]{{3pt}}{{{formula.font_size}pt}}\\hspace{{4pt}}{math_body(formula)}\n"
        "\\end{document}\n"
    )


def _measure_baseline_depth_px(probe_png: Path, expected_h: int, fid: str) -> int:
    """Measure exact pixel depth below TeX baseline (y=0) from tight dvipng probe output."""
    from PIL import Image

    with Image.open(probe_png) as image:
        rgba = image.convert("RGBA")
        w, h = rgba.size
        alpha = rgba.getchannel("A")
        px = alpha.load()

    col_ink = [any(px[x, y] > 0 for y in range(h)) for x in range(w)]
    try:
        x0 = col_ink.index(True)
    except ValueError as exc:
        raise RuntimeError(f"Empty baseline probe alpha mask for {fid}: {probe_png}") from exc
    try:
        gap_x = col_ink.index(False, x0)
    except ValueError as exc:
        raise RuntimeError(f"Missing column gap after baseline rule for {fid}: {probe_png}") from exc

    rule_ys = [y for y in range(h) if any(px[x, y] > 0 for x in range(x0, gap_x))]
    f_ys = [y for y in range(h) if any(px[x, y] > 0 for x in range(gap_x, w))]
    if not rule_ys or not f_ys:
        raise RuntimeError(f"Failed locating rule or formula pixels in {probe_png} for {fid}")

    base_y = max(rule_ys)
    f_top, f_bot = min(f_ys), max(f_ys)
    probe_h = f_bot - f_top + 1
    if abs(probe_h - expected_h) > 2:
        raise RuntimeError(
            f"Baseline probe height mismatch for {fid}: probe={probe_h}px vs tight={expected_h}px"
        )
    return int(f_bot - base_y)


def run(cmd: list[str], cwd: Path) -> None:
    result = subprocess.run(cmd, cwd=cwd, text=True,
                            stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    if result.returncode != 0:
        raise RuntimeError(f"Command failed: {' '.join(cmd)}\n{result.stdout[-1500:]}")


def png_size(path: Path) -> dict:
    try:
        from PIL import Image
        with Image.open(path) as image:
            return {"width_px": image.width, "height_px": image.height,
                    "aspect": round(image.width / image.height, 4)}
    except Exception:  # noqa: BLE001
        return {"width_px": None, "height_px": None, "aspect": None}


def render(formula: Formula, out_dir: Path, dpi: int) -> dict:
    latex = require("latex")
    dvipng = require("dvipng")
    out_dir = out_dir.resolve()  # absolute: latex/dvipng run inside a temp cwd
    out_dir.mkdir(parents=True, exist_ok=True)
    png_path = out_dir / f"{formula.id}.png"
    source = tex_source(formula)
    (out_dir / f"{formula.id}.tex").write_text(source, encoding="utf-8")
    with tempfile.TemporaryDirectory(prefix=f".math-{formula.id}-", dir=out_dir) as tmp_name:
        tmp = Path(tmp_name)
        (tmp / f"{formula.id}.tex").write_text(source, encoding="utf-8")
        run([latex, "-interaction=nonstopmode", "-halt-on-error",
             f"{formula.id}.tex"], cwd=tmp)
        run([dvipng, "-D", str(dpi), "-T", "tight", "-bg", "Transparent",
             "-o", str(png_path), f"{formula.id}.dvi"], cwd=tmp)
        record = {
            "id": formula.id, "latex": formula.latex, "mode": formula.mode,
            "slide": formula.slide, "usage": formula.usage,
            "png": png_path.name, "dpi": dpi,
        }
        record.update(png_size(png_path))
        if formula.mode == "inline":
            if record.get("height_px") is None:
                raise RuntimeError(f"Missing height_px for rendered inline formula {formula.id}")
            (tmp / "probe.tex").write_text(probe_tex_source(formula), encoding="utf-8")
            run([latex, "-interaction=nonstopmode", "-halt-on-error", "probe.tex"], cwd=tmp)
            run([dvipng, "-D", str(dpi), "-T", "tight", "-bg", "Transparent",
                 "-o", "probe.png", "probe.dvi"], cwd=tmp)
            depth_px = _measure_baseline_depth_px(tmp / "probe.png", int(record["height_px"]), formula.id)
            record["baseline_depth_px"] = depth_px
            record["baseline_depth_in"] = round(depth_px / float(dpi), 5)
    return record


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Render Times-style LaTeX math PNGs for PPTX decks.")
    parser.add_argument("input_json", type=Path)
    parser.add_argument("--output-dir", type=Path, default=Path("math"))
    parser.add_argument("--dpi", type=int, default=600)
    parser.add_argument("--font-size", type=int, default=None,
                        help="point size for every formula; set this to the deck's "
                             "body text size (e.g. 14) and place each PNG at its "
                             "natural size (width_px/dpi) so math matches the text")
    args = parser.parse_args(argv)

    formulas = load_formulas(args.input_json)
    if args.font_size:
        for formula in formulas:
            formula.font_size = args.font_size
    records = []
    for formula in formulas:
        records.append(render(formula, args.output_dir, args.dpi))
        print(f"  rendered {formula.id}.png")
    manifest = {"source": str(args.input_json), "count": len(records), "formulas": records}
    (args.output_dir / "manifest.json").write_text(
        json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Rendered {len(records)} formulas to {args.output_dir}")
    print(f"Wrote {args.output_dir / 'manifest.json'}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))

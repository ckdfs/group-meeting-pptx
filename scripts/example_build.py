#!/usr/bin/env python3
"""
Worked example — build a group-meeting deck INSIDE a copy of the user's template.

This is the canonical build pattern. Copy it and adapt: set the paths and the
slide indices (from `deckbuilder.py inspect`), then write the slide content.

For sequential content this example provides a y-cursor. Adapt to the figure:
  - heading / sub-heading / symbol-free prose -> editable PowerPoint text
  - a display formula                         -> a centred LaTeX image
  - a symbol explanation (式中 ...)            -> separate single-line text boxes
                                                 plus floated LaTeX images whose
                                                 TeX baselines match PowerPoint
  - a figure                                  -> white border cropped, clamped
                                                 so it never crosses the slide
The red-bar banner title is placed flush with the red ribbon using the selected reference profile.

Render formulas and symbol chunks first, at the body text size:
    python render_math_assets.py formulas.json --output-dir math --font-size 14
formulas.json holds the display formulas (mode "display") and every inline
symbol chunk (mode "inline"); place each at its natural size and exact
baseline_depth_in from manifest.json.

Why separate single-line text boxes for inline math: PowerPoint cannot reflow an
image inside a text run, and blank-space placeholders shrink disproportionately
relative to CJK text in PowerPoint/WPS, colliding on the right. Splitting each
line into contiguous word_wrap=False runs with CJK-Western boundary spacing and
pixel-exact TeX baseline anchors keeps both sides balanced and baseline-locked.
"""
from __future__ import annotations

import glob
import hashlib
import json
import os
import re
import sys
from pathlib import Path

from PIL import Image, ImageChops, ImageFont
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.util import Inches, Pt

sys.path.insert(0, str(Path(__file__).parent))
from deckbuilder import (  # noqa: E402
    BUNDLED_INDICES,
    TemplateDeck,
    add_table,
    bind_yahei,
    bundled_template,
    clear_lst_style,
    clone_shape,
    fill_textframe,
    place_in_cell,
    style_banner,
    text_bottom_estimate,
)
import mathmark  # noqa: E402  -- inline math delimiter parsing

# --- inputs ---------------------------------------------------------------
# Default: the institutional template bundled in the skill (assets/template.pptx)
# — same chrome on any machine, no reference deck needed. Only point TEMPLATE at
# a user deck if they ask to match a specific newer deck; then re-read its
# indices with `deckbuilder.py inspect` and set them below.
TEMPLATE = bundled_template()
OUTPUT = "group-meeting-demo.pptx"          # a copy is built; the template is untouched
MATH = Path("math")                    # rendered PNGs + manifest.json
TMP_CROP = Path("_tmp") / "cropped"    # workspace-local crop cache (never /tmp)
COVER = BUNDLED_INDICES["cover"]
TOC = BUNDLED_INDICES["toc"]
SKELETON = BUNDLED_INDICES["skeleton"]
CLOSING = BUNDLED_INDICES["closing"]

# --- geometry calibrated for this lab's template (re-measure if it changes) -
CONTENT_L, CONTENT_W = 0.433, 9.292    # the content text box
BANNER_L, BANNER_T = 3.080, 0.000      # flush with top edge and left boundary of red ribbon
BANNER_W, BANNER_H = 6.920, 0.768      # exact width & height of native red ribbon
BOTTOM = 7.28                          # figures/blocks must not cross this line
# Empirically measured PowerPoint Microsoft YaHei baseline at tIns=0, line_spacing=1.0
# (0.1792 in below line top at 14 pt; LibreOffice sits at 0.999 em = 0.1942 in).
PPT_YAHEI_BASELINE_EM = 0.922


def _load_cjk_fonts() -> tuple[ImageFont.FreeTypeFont | None, ImageFont.FreeTypeFont | None]:
    """Load Microsoft YaHei Regular and Bold at 1000 px design scale (no hinting rounding)."""
    reg_pats = (
        os.path.expanduser("~/Library/Fonts/msyh.ttc"),
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttc",
        "C:/Windows/Fonts/msyh.ttc",
        "C:/Windows/Fonts/msyh.ttf",
        "/System/Library/Fonts/STHeiti Light.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/**/*YaHei*",
        "/usr/share/fonts/**/NotoSansCJK*.*",
    )
    bold_pats = (
        os.path.expanduser("~/Library/Fonts/msyhbd.ttc"),
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/msyhbd.ttc",
        "C:/Windows/Fonts/msyhbd.ttc",
        "C:/Windows/Fonts/msyhbd.ttf",
    )

    def pick(pats):
        for pat in pats:
            for path in glob.glob(pat, recursive=True):
                try:
                    return ImageFont.truetype(path, 1000)
                except Exception:
                    continue
        return None

    reg = pick(reg_pats)
    bold = pick(bold_pats) or reg
    return reg, bold


_FONT_REG, _FONT_BOLD = _load_cjk_fonts()


def measure_in(text: str, size_pt: float, bold: bool = False) -> float:
    """Measure raw advance width in inches at 1000-px scale (heuristic fallback if font unavailable)."""
    font = _FONT_BOLD if bold else _FONT_REG
    if font is not None:
        return font.getlength(text) * (size_pt / (1000.0 * 72.0))
    em = 0.0
    for ch in text:
        if ord(ch) >= 0x2E80 or ch in "—–→←↔“”‘’…":
            em += 1.0
        elif ch == " ":
            em += 0.30
        else:
            em += 0.62 if "A" <= ch <= "Z" else 0.50
    return em * (size_pt / 72.0)


def _is_cjk_script(ch: str) -> bool:
    """Return True for CJK glyphs, full-width punctuation, and dashes that trigger inter-script spacing."""
    o = ord(ch)
    return (
        (0x2E80 <= o <= 0x9FFF)
        or (0xF900 <= o <= 0xFAFF)
        or (0xFF00 <= o <= 0xFFEF)
        or ch in "—–…"
    )


def measure_rendered_in(text: str, size_pt: float, bold: bool = False) -> float:
    """Measure rendered single-line width in inches including CJK-Western 1/4-em auto-spacing."""
    base = measure_in(text, size_pt, bold) * 1.0026
    prev_cls: str | None = None
    boundaries = 0
    for ch in text:
        if ch == " ":
            continue
        cls = "C" if _is_cjk_script(ch) else "W"
        if prev_cls is not None and cls != prev_cls:
            boundaries += 1
        prev_cls = cls
    return base + boundaries * (0.244 * size_pt / 72.0)


def compact_columns(data, size=12, formula_widths=None):
    """Natural column widths in inches. Include cell margins and inline formula widths."""
    if not data or not data[0] or any(len(row)!=len(data[0]) for row in data):
        raise ValueError("Expected a non-empty rectangular table")
    formula_widths = formula_widths or {}
    return [round(max(.62, .29 + max(
        max(formula_widths.get((i,j),0), max(measure_rendered_in(line,size,i==0)
            for line in str(row[j]).split("\n"))) for i,row in enumerate(data))), 3)
        for j in range(len(data[0]))]


def load_manifest(math_dir: Path = MATH) -> dict[str, dict]:
    """Load manifest.json keyed by formula id."""
    data = json.loads((math_dir / "manifest.json").read_text(encoding="utf-8"))
    return {item["id"]: item for item in data["formulas"]}


def crop_white(path: str | Path, cache_dir: Path = TMP_CROP) -> str:
    """Trim the solid-white border around a figure into workspace cache_dir (never /tmp)."""
    src = Path(path)
    cache_dir.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha1(str(src.resolve()).encode("utf-8")).hexdigest()[:8]
    out = cache_dir / f"{src.stem}_{digest}.png"
    if out.exists() and out.stat().st_mtime >= src.stat().st_mtime:
        return str(out)
    im = Image.open(src).convert("RGB")
    bbox = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
    if bbox:
        im = im.crop(bbox)
    im.save(out)
    return str(out)


def banner_and_content(slide):
    """The two boxes a duplicated content slide carries: banner (smallest top) and content box."""
    boxes = [s for s in slide.shapes if s.has_text_frame]
    return min(boxes, key=lambda s: s.top), max(boxes, key=lambda s: s.top)


def H(t):  return {"text": t, "size": 20, "bold": True}    # slide heading
def S(t):  return {"text": t, "size": 14, "bold": True}    # sub-heading
def B(t):  return {"text": t, "size": 14, "bold": False}   # body (not bold)


class Builder:
    """Stack blocks down one content slide, tracking a y-cursor."""

    def __init__(self, deck, math_dir: Path = MATH):
        self.slide = deck.duplicate(SKELETON)
        self.banner_box, self.tmpl = banner_and_content(self.slide)
        self.y = 1.073                       # cursor: where the next block starts
        self._first = True
        self.math_dir = Path(math_dir)
        self._man_cache: dict[str, dict] | None = None

    def _man(self) -> dict[str, dict]:
        if self._man_cache is None:
            self._man_cache = load_manifest(self.math_dir)
        return self._man_cache

    def _nat(self, fid: str) -> tuple[float, float]:
        rec = self._man()[fid]
        return rec["width_px"] / rec["dpi"], rec["height_px"] / rec["dpi"]

    def banner(self, text: str, *, profile: str = "handwritten") -> None:
        """Section title on the red bar, flush top-to-bottom using the selected reference profile."""
        style_banner(
            self.banner_box,
            text,
            left=BANNER_L,
            top=BANNER_T,
            width=BANNER_W,
            height=BANNER_H,
            profile=profile,
        )

    def text(self, items, gap: float = 0.07) -> None:
        """Editable text block; paragraphs containing mathmark inline math delegate to explain()."""
        run = []

        def flush() -> None:
            if not run:
                return
            box = self.tmpl if self._first else clone_shape(self.slide, self.tmpl)
            self._first = False
            box.left, box.top, box.width = Inches(CONTENT_L), Inches(self.y), Inches(CONTENT_W)
            box.text_frame.word_wrap = True
            box.text_frame.auto_size = MSO_AUTO_SIZE.NONE
            fill_textframe(box.text_frame, list(run))
            self.y = text_bottom_estimate(box) + gap
            run.clear()

        for it in items:
            if mathmark.DELIM.search(it.get("text", "")):
                flush()
                self.mb(
                    it["text"],
                    gap=gap,
                    size=float(it.get("size", 14.0)),
                    bold=bool(it.get("bold", False)),
                    color=it.get("color"),
                )
            else:
                run.append(it)
        flush()

    def mb(self, s: str, gap: float = 0.07, lead: float = 0.0, size: float = 14.0, bold: bool = False, color: str | None = None) -> None:
        """Body or sub-heading paragraph carrying mathmark inline math fragments."""
        self.explain(mathmark.parse(s), gap=gap, lead=lead, size=size, bold=bold, color=color)

    def formula(self, eq_id: str, gap: float = 0.13, lead: float = 0.09) -> None:
        """Centred display-formula image at its natural size."""
        w, h = self._nat(eq_id)
        self.y += lead
        self.slide.shapes.add_picture(
            str(self.math_dir / f"{eq_id}.png"),
            Inches((10.0 - w) / 2),
            Inches(self.y),
            width=Inches(w),
            height=Inches(h),
        )
        self.y += h + gap

    def explain(
        self,
        segments,
        gap: float = 0.10,
        lead: float = 0.02,
        size: float = 14.0,
        bold: bool = False,
        color: str | None = None,
    ) -> None:
        """Render inline-math prose with separate single-line text boxes and TeX baseline locks.

        segments: list of ('t', text) or ('m', formula_id).
        """
        self.y += lead
        man = self._man()
        eff_w = CONTENT_W - 0.12
        line_h = (size * 1.54) / 72.0
        punct_close = set("，。、；：）)]}!！?？")
        punct_open = set("（([{")

        # Strip ASCII spaces immediately adjacent to formulas while keeping paragraph indentation
        cleaned: list[tuple[str, str]] = []
        for idx, (kind, val) in enumerate(segments):
            if kind == "t":
                if idx > 0 and segments[idx - 1][0] == "m":
                    val = val.lstrip(" ")
                if idx + 1 < len(segments) and segments[idx + 1][0] == "m":
                    val = val.rstrip(" ")
                if val:
                    cleaned.append((kind, val))
            else:
                cleaned.append((kind, val))

        def _est_atoms_width(raw_atoms: list[tuple[str, str]]) -> float:
            total = 0.0
            run_buf = ""
            for ak, av in raw_atoms:
                if ak == "t":
                    run_buf += av
                else:
                    if run_buf:
                        total += measure_rendered_in(run_buf, size, bold)
                        run_buf = ""
                    fw_m, _ = self._nat(av)
                    total += fw_m + 0.072
            if run_buf:
                total += measure_rendered_in(run_buf, size, bold)
            return total

        wrapped: list[list[tuple[str, str]]] = [[]]
        for kind, val in cleaned:
            if kind == "t":
                for tok in re.findall(r"[A-Za-z0-9_.+\-°%/]+|.", val):
                    if wrapped[-1] and tok not in punct_close and _est_atoms_width(wrapped[-1] + [("t", tok)]) > eff_w:
                        wrapped.append([])
                        tok = tok.lstrip(" ")
                        if not tok:
                            continue
                    wrapped[-1].append(("t", tok))
            else:
                if wrapped[-1] and _est_atoms_width(wrapped[-1] + [("m", val)]) > eff_w:
                    carry_open = None
                    if wrapped[-1][-1][0] == "t" and wrapped[-1][-1][1] in punct_open:
                        carry_open = wrapped[-1].pop()
                    wrapped.append([])
                    if carry_open is not None:
                        wrapped[-1].append(carry_open)
                wrapped[-1].append(("m", val))

        lines_atoms: list[list[tuple[str, str]]] = []
        for li, raw_line in enumerate(wrapped):
            merged: list[tuple[str, str]] = []
            for kind, val in raw_line:
                if kind == "t" and merged and merged[-1][0] == "t":
                    merged[-1] = ("t", merged[-1][1] + val)
                else:
                    merged.append((kind, val))
            if li > 0 and merged and merged[0][0] == "t":
                trimmed = merged[0][1].lstrip(" ")
                if trimmed:
                    merged[0] = ("t", trimmed)
                else:
                    merged.pop(0)
            if merged:
                lines_atoms.append(merged)

        def spawn_run_box(rx: float, ry: float, rw: float, text_str: str) -> None:
            if self._first:
                self._first = False
                box = self.tmpl
            else:
                box = clone_shape(self.slide, self.tmpl)
            box.left = Inches(rx)
            box.top = Inches(ry)
            box.width = Inches(max(rw + 0.45, 0.55))
            box.height = Inches(line_h)
            tf = box.text_frame
            clear_lst_style(tf)
            item = {"text": text_str, "size": size, "bold": bold}
            if color:
                item["color"] = color
            fill_textframe(tf, [item])
            tf.word_wrap = False
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.margin_left = 0
            tf.margin_right = 0
            tf.margin_top = 0
            tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.TOP
            for para in tf.paragraphs:
                para.line_spacing = 1.0
                para.space_before = Pt(0)
                para.space_after = Pt(0)
                bind_yahei(para, size)

        for li, atoms in enumerate(lines_atoms):
            ly = self.y + li * line_h
            cur_x = CONTENT_L
            for ai, (kind, val) in enumerate(atoms):
                if kind == "t":
                    rw = measure_rendered_in(val, size, bold)
                    spawn_run_box(cur_x, ly, rw, val)
                    cur_x += rw
                else:
                    fw, fh = self._nat(val)
                    rec = man[val]
                    if "baseline_depth_in" not in rec:
                        raise KeyError(
                            f"Formula '{val}' missing 'baseline_depth_in' in manifest.json; "
                            f"re-run render_math_assets.py to measure TeX pixel baseline depths."
                        )
                    ink_dp_in = float(rec["baseline_depth_in"])
                    prev_ch = atoms[ai - 1][1][-1] if (ai > 0 and atoms[ai - 1][0] == "t" and atoms[ai - 1][1]) else ""
                    next_ch = atoms[ai + 1][1][0] if (ai + 1 < len(atoms) and atoms[ai + 1][0] == "t" and atoms[ai + 1][1]) else ""

                    if ai == 0:
                        lpad = 0.0
                    elif prev_ch in punct_open:
                        lpad = 0.020
                    elif prev_ch in punct_close:
                        lpad = 0.008
                    else:
                        lpad = 0.036

                    if not next_ch:
                        rpad = 0.0
                    elif next_ch in punct_open:
                        rpad = 0.004
                    elif next_ch in punct_close:
                        rpad = 0.012
                    else:
                        rpad = 0.036

                    gx = cur_x + lpad
                    baseline_y = ly + (size / 72.0) * PPT_YAHEI_BASELINE_EM
                    gy = max(self.y - 0.04, baseline_y + ink_dp_in - fh)
                    self.slide.shapes.add_picture(
                        str(self.math_dir / f"{val}.png"),
                        Inches(gx),
                        Inches(gy),
                        width=Inches(fw),
                        height=Inches(fh),
                    )
                    cur_x = gx + fw + rpad

        if self._first:
            self._first = False
            self.tmpl.left = Inches(0.0)
            self.tmpl.top = Inches(0.0)
            self.tmpl.width = Inches(0.05)
            self.tmpl.height = Inches(0.05)
            clear_lst_style(self.tmpl.text_frame)
            fill_textframe(self.tmpl.text_frame, [{"text": "", "size": size, "bold": bold}])

        self.y += len(lines_atoms) * line_h + gap

    def figure(self, img: str | Path, width: float = 6.2, gap: float = 0.1, lead: float = 0.06, *, wide: bool = False) -> None:
        """A figure: white border cropped, clamped so it never crosses BOTTOM."""
        cropped = crop_white(img)
        self.y += lead
        wpx, hpx = Image.open(cropped).size
        ar = wpx / hpx
        w = min(width, 9.2 if wide else 6.6)
        h = w / ar
        if self.y + h > BOTTOM:
            h = BOTTOM - self.y
            w = h * ar
        if h <= 0:
            raise ValueError("No space left for figure")
        self.slide.shapes.add_picture(
            cropped,
            Inches((10.0 - w) / 2),
            Inches(self.y),
            width=Inches(w),
            height=Inches(h),
        )
        self.y += h + gap

    def figure_pair(self, img1, img2, height: float = 3.5, gap: float = 0.12, lead: float = 0.06, inner: float = 0.2) -> None:
        """Two cropped figures side by side, centred, scaled to a common height."""
        self.y += lead
        paths = [crop_white(img1), crop_white(img2)]
        ars = [(lambda s: s[0] / s[1])(Image.open(p).size) for p in paths]
        if self.y + height > BOTTOM:
            height = BOTTOM - self.y
        if height <= 0:
            raise ValueError("No space left for figures")
        ws = [height * ar for ar in ars]
        total = sum(ws) + inner
        if total > 9.4:
            s = (9.4 - inner) / sum(ws)
            height *= s
            ws = [w * s for w in ws]
            total = sum(ws) + inner
        x = (10.0 - total) / 2
        for p, w in zip(paths, ws):
            self.slide.shapes.add_picture(
                p,
                Inches(x),
                Inches(self.y),
                width=Inches(w),
                height=Inches(height),
            )
            x += w + inner
        self.y += height + gap

    def table(self, data, *, col_widths=None, row_height: float = 0.45, width: float | None = None,
              formula_cells=None, gap: float = 0.12, lead: float = 0.08) -> None:
        """Native editable table (first row = header); leave formula_cells blank in `data`."""
        if col_widths is None:
            col_widths = compact_columns(data, formula_widths={
                cell: self._nat(fid)[0] for cell,fid in (formula_cells or {}).items()})
        if width is not None and abs(width - sum(col_widths)) > 0.01:
            raise ValueError("Table width must match column widths. Omit width to centre automatically.")
        width = sum(col_widths)
        if width > 9.2 or self.y+lead+row_height*len(data)>BOTTOM:
            raise ValueError("Table exceeds slide body. Split or edit the table.")
        self.y += lead
        gf = add_table(
            self.slide,
            data,
            left=(10.0 - width) / 2,
            top=self.y,
            width=width,
            height=row_height * len(data),
            col_widths=col_widths,
            row_height=row_height,
        )
        for (r, c), fid in (formula_cells or {}).items():
            w, h = self._nat(fid)
            place_in_cell(self.slide, gf, r, c, self.math_dir / f"{fid}.png", w, h)
        self.y += row_height * len(data) + gap


def main() -> None:
    """Rebuild the portable example using only assets in this skill."""
    import argparse
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.dml.color import RGBColor

    ap = argparse.ArgumentParser(description="Build a lab meeting demo with synthetic readings.")
    ap.add_argument("--output", type=Path, default=Path(OUTPUT))
    args = ap.parse_args()
    if args.output.exists():
        ap.error("Choose a new output filename to avoid overwriting an existing deck.")
    args.output.parent.mkdir(parents=True, exist_ok=True)
    deck = TemplateDeck(TEMPLATE, work_path=args.output)
    eq = Path(__file__).resolve().parents[1] / "assets" / "examples" / "equations"
    cover = deck.duplicate(COVER)
    fill_textframe(cover.shapes[1].text_frame, [
        {"text": "演示稿 · 模拟数据", "size": 18},
    ])
    toc = deck.duplicate(TOC)
    fill_textframe(toc.shapes[0].text_frame, [
        H("汇报内容："),
        B("1. 对比示波器与采集板测得的幅值。"),
        B("2. 更换采集板的基准源，比较前后两组读数。"),
    ])
    scope = [1000, 1001, 998, 1000, 1002, 999, 1001, 1000, 999, 1001]
    adc = [1010, 980, 1030, 960, 1015, 1040, 977, 992, 1020, 987]
    external = [1003, 998, 1005, 992, 1002, 1008, 994, 997, 1004, 999]

    def page():
        p = Builder(deck, math_dir=eq)
        p.banner("采集板测试")
        p.slide.notes_slide.notes_text_frame.text = "虚构示例。所有数据仅用于展示组会版式。"
        return p

    def plot(p, series):
        data = CategoryChartData()
        data.categories = [str(i) for i in range(1, 11)]
        for label, readings in series:
            data.add_series(label, readings)
        chart = p.slide.shapes.add_chart(
            XL_CHART_TYPE.LINE_MARKERS, Inches(1.80), Inches(2.85),
            Inches(6.40), Inches(3.83), data).chart
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.TOP
        chart.legend.include_in_layout = False
        chart.font.size = Pt(12)
        chart.font.name = "Times New Roman"
        chart.value_axis.minimum_scale = 950
        chart.value_axis.maximum_scale = 1050
        chart.value_axis.major_unit = 20
        chart.value_axis.has_title = chart.category_axis.has_title = True
        chart.value_axis.axis_title.text_frame.text = "基波幅值（mV）"
        chart.category_axis.axis_title.text_frame.text = "采集序号"
        for axis in (chart.value_axis,chart.category_axis):
            axis.tick_labels.font.name = "Times New Roman"
            axis.axis_title.text_frame.paragraphs[0].font.name = "SimSun"
            axis.axis_title.text_frame.paragraphs[0].font.size = Pt(12)
        chart.legend.font.name = "SimSun"
        for line, rgb in zip(chart.series, ("0F4D92", "1F6F5B")):
            line.format.line.color.rgb = RGBColor.from_string(rgb)
            line.format.line.width = Pt(1.4)
            line.marker.format.fill.solid()
            line.marker.format.fill.fore_color.rgb = RGBColor.from_string(rgb)
            line.marker.format.line.color.rgb = RGBColor.from_string(rgb)
            line.smooth = False

    p = page()
    p.text([H("ADC 幅值波动排查"), B("将同一个 1 kHz 正弦信号同时接到示波器和采集板上，连续采集 10 次。示波器读数在 998 至 1002 mV 之间，采集板读数的最大值和最小值相差 80 mV。")])
    plot(p, [("示波器", scope), ("采集板", adc)])
    p = page()
    p.text([H("ADC 幅值波动排查"), B("保持输入信号和采样率不变，改用外部基准源后再采集 10 次。采集板读数的变化范围缩小到原来的五分之一。两次测试均未测量基准源噪声。")])
    plot(p, [("外部基准源", external), ("原基准源", adc)])
    p = page()
    p.text([H("ADC 幅值波动排查"), B("分别取每组 10 次读数的最大值和最小值，计算极差。")])
    p.formula("range")
    p.table([["测量对象", "最小值（mV）", "最大值（mV）", "极差（mV）"]] +
            [[label, str(min(a)), str(max(a)), str(max(a)-min(a))]
             for label, a in [("示波器", scope), ("采集板（原基准源）", adc),
                              ("采集板（外部基准源）", external)]],
            row_height=.41)
    p.text([B("将采集板两组读数换算为伏特，分别计算更换基准源前后的极差。")])
    for fid in ("before", "after", "ratio"):
        p.formula(fid)
    end = deck.duplicate(CLOSING)
    fill_textframe(end.shapes[1].text_frame, [{"text": "演示稿 · 模拟数据", "size": 16}])
    deck.keep_only_new()
    deck.save()
    print(f"Saved {args.output} ({len(deck.slides)} slides)")


if __name__ == "__main__":
    main()

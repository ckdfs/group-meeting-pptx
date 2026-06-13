#!/usr/bin/env python3
"""
Worked example — build a group-meeting deck INSIDE a copy of the user's template.

This is the canonical build pattern. Copy it and adapt: set the paths and the
slide indices (from `deckbuilder.py inspect`), then write the slide content.

A content slide is a vertical STACK of blocks placed by a y-cursor:
  - heading / sub-heading / symbol-free prose -> editable PowerPoint text
  - a display formula                         -> a centred LaTeX image
  - a symbol explanation (式中 ...)            -> editable Chinese text with the
                                                 symbols as LaTeX images floated
                                                 inline, baseline-aligned
  - a figure                                  -> white border cropped, clamped
                                                 so it never crosses the slide
The red-bar banner title is centred horizontally and vertically.

Render formulas and symbol chunks first, at the body text size:
    python render_math_assets.py formulas.json --output-dir math --font-size 14
formulas.json holds the display formulas (mode "display") and every inline
symbol chunk (mode "inline"); place each at its natural size from manifest.json.

Why images for the math: PowerPoint cannot reflow an image inside a text run, so
a symbol is a separate floating picture positioned over a gap in editable text —
the same structure as the MathType formulas in the reference deck. The text
stays editable; the symbols are LaTeX. Editing the text later does not reflow
the symbols — regenerate to re-place them.
"""
import json
import math
import os
import sys
import tempfile
from pathlib import Path

from PIL import Image, ImageChops
from pptx.util import Inches
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# If this example is copied into a user's project, point one of these variables
# at the installed skill directory so imports still resolve to the bundled
# helpers. Claude Code exposes CLAUDE_SKILL_DIR while a skill is running.
_SKILL_DIR = (
    os.environ.get("GROUP_MEETING_PPTX_SKILL_DIR")
    or os.environ.get("CLAUDE_SKILL_DIR")
)
if _SKILL_DIR:
    sys.path.insert(0, str(Path(_SKILL_DIR).expanduser().resolve() / "scripts"))
else:
    sys.path.insert(0, str(Path(__file__).resolve().parent))
from deckbuilder import (TemplateDeck, fill_textframe, text_bottom_estimate,
                         clone_shape, add_table, place_in_cell,
                         bundled_template, BUNDLED_INDICES)
import mathmark   # « »-marked inline math in bullets (see render note below)

# --- inputs ---------------------------------------------------------------
# Default: the institutional template bundled in the skill (assets/template.pptx)
# — same chrome on any machine, no reference deck needed. Only point TEMPLATE at
# a user deck if they ask to match a specific newer deck; then re-read its
# indices with `deckbuilder.py inspect` and set them below.
TEMPLATE = bundled_template()
OUTPUT = "组会汇报-本次.pptx"          # a copy is built; the template is untouched
MATH = Path("math")                    # rendered PNGs + manifest.json
COVER = BUNDLED_INDICES["cover"]
TOC = BUNDLED_INDICES["toc"]
SKELETON = BUNDLED_INDICES["skeleton"]
CLOSING = BUNDLED_INDICES["closing"]

# --- geometry calibrated for this lab's template (re-measure if it changes) -
CONTENT_L, CONTENT_W = 0.433, 9.292    # the content text box
BANNER_W, BANNER_H, BANNER_TOP = 6.60, 0.96, -0.226   # centre the title on the red bar
BOTTOM = 7.28                          # figures/blocks must not cross this line
EM = 14 / 72.0                         # full-width glyph width at 14 pt
LINE_H = 0.34                          # inline-explanation line pitch
CPL = 46                               # full-width chars per explanation line
TEXT_BASELINE = 0.208                  # text baseline below an explanation line's top
SYM_DESCENT = 0.042                    # extra drop for a symbol with ink below baseline

_MAN = {f["id"]: f for f in json.load(open(MATH / "manifest.json"))["formulas"]}


def nat(fid):
    """Natural on-slide size (inches) of a rendered image, from the manifest."""
    f = _MAN[fid]
    return f["width_px"] / f["dpi"], f["height_px"] / f["dpi"]


# Measure rendered text width with the SAME font the deck uses (Microsoft YaHei —
# what LibreOffice/PowerPoint render the template's runs with). explain() floats
# inline-math images at a predicted cumulative text width; predicting with a
# different font drifts the symbols, worst on acronym-heavy lines (YaHei Latin is
# wide: M≈0.98 em). Identify the actual render font with `pdffonts <qa.pdf>`.
# Falls back to other CJK fonts, then a per-char heuristic, for portability.
def _load_cjk_font():
    import glob
    from PIL import ImageFont
    for pat in (
        os.path.expanduser("~/Library/Fonts/msyh.ttc"),                 # macOS (user)
        "/Applications/Microsoft Word.app/Contents/Resources/DFonts/msyh.ttc",
        "C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/msyh.ttf",       # Windows
        "/System/Library/Fonts/STHeiti Light.ttc",                      # macOS fallback
        "/System/Library/Fonts/PingFang.ttc",
        "/usr/share/fonts/**/*YaHei*", "/usr/share/fonts/**/NotoSansCJK*.*",  # Linux
    ):
        for path in glob.glob(pat, recursive=True):
            try:
                return ImageFont.truetype(path, 1000)
            except Exception:
                continue
    return None


_FONT = _load_cjk_font()
if _FONT is not None:
    _SPACE_EM = (_FONT.getlength("　") / 1000.0) or 1.0
    def _text_em(ch):                  # rendered width of one char, in em
        return _FONT.getlength(ch) / 1000.0
else:
    _SPACE_EM = 1.0
    def _text_em(ch):                  # heuristic fallback (no CJK font found)
        o = ord(ch)
        if o >= 0x2E80 or ch in "—–→←↔“”‘’…":
            return 1.0
        if ch == " ":
            return 0.30
        return 0.62 if "A" <= ch <= "Z" else 0.5


def crop_white(path):
    """Trim the solid-white border around a figure so it fills its slot."""
    im = Image.open(path).convert("RGB")
    bbox = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
    if bbox:
        im = im.crop(bbox)
    out = tempfile.mktemp(suffix=".png")
    im.save(out)
    return out


def banner_and_content(slide):
    """The two boxes a duplicated content slide carries: the banner on the red
    bar (smallest top) and the main content box."""
    boxes = [s for s in slide.shapes if s.has_text_frame]
    return min(boxes, key=lambda s: s.top), max(boxes, key=lambda s: s.top)


def H(t):  return {"text": t, "size": 20, "bold": True}    # slide heading
def S(t):  return {"text": t, "size": 14, "bold": True}    # sub-heading
def B(t):  return {"text": t, "size": 14, "bold": False}   # body (not bold)


class Builder:
    """Stack blocks down one content slide, tracking a y-cursor."""

    def __init__(self, deck):
        self.slide = deck.duplicate(SKELETON)
        self.banner_box, self.tmpl = banner_and_content(self.slide)
        self.y = 1.073                       # cursor: where the next block starts
        self._first = True

    def banner(self, text):
        """Section title on the red bar, centred both ways."""
        fill_textframe(self.banner_box.text_frame, [{"text": text}])
        self.banner_box.width = Inches(BANNER_W)
        self.banner_box.height = Inches(BANNER_H)
        self.banner_box.top = Inches(BANNER_TOP)   # CJK line box renders low; box is raised
        tf = self.banner_box.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER

    def text(self, items, gap=0.07):
        """An editable text block: headings, sub-headings, and prose. Plain items
        share one text box; any body item whose text carries « » inline-math
        markup (mathmark) is rendered in place as a floated-image line, so call
        sites just wrap math in « » without splitting the block."""
        run = []

        def flush():
            if not run:
                return
            box = self.tmpl if self._first else clone_shape(self.slide, self.tmpl)
            self._first = False
            box.left, box.top, box.width = Inches(CONTENT_L), Inches(self.y), Inches(CONTENT_W)
            fill_textframe(box.text_frame, list(run))
            self.y = text_bottom_estimate(box) + gap
            run.clear()

        for it in items:
            if mathmark.DELIM.search(it.get("text", "")):
                flush()
                self.mb(it["text"], gap=gap)
            else:
                run.append(it)
        flush()

    def mb(self, s, gap=0.07, lead=0.0):
        """A body bullet carrying « »-marked inline math, floated as LaTeX images.
        The bullet must be a RAW string — B(r"…«\\cos\\varphi»…") — see mathmark."""
        self.explain(mathmark.parse(s), gap=gap, lead=lead)

    def formula(self, eq_id, gap=0.13, lead=0.09):
        """A centred display-formula image at its natural size."""
        w, h = nat(eq_id)
        self.y += lead
        self.slide.shapes.add_picture(str(MATH / f"{eq_id}.png"), Inches((10.0 - w) / 2),
                                      Inches(self.y), width=Inches(w), height=Inches(h))
        self.y += h + gap

    def explain(self, segments, gap=0.12, lead=0.04):
        """An explanation line: editable CJK text with LaTeX symbol images floated
        into gaps. segments: list of ('t', cjk_text) or ('m', symbol_id). Text
        width is measured with the deck's render font (_text_em), and the line
        wraps at the true em width of the content box, so each symbol tracks the
        rendered text — even on lines with ASCII/acronyms. Prefer mostly-CJK text;
        the symbol gaps supply the spacing."""
        self.y += lead
        sp = _SPACE_EM                       # full-width gap-space width in em (~1)

        atoms = []                           # ('t', ch, em) | ('m', id, nsp, w, h, desc, em)
        for kind, val in segments:
            if kind == "t":
                for ch in val:
                    atoms.append(("t", ch, _text_em(ch)))
            else:
                w, h = nat(val)
                lx = _MAN[val]["latex"]
                desc = any(t in lx for t in ("_", "varphi", "kappa", "J", "rho",
                                             "beta", "gamma", "ell", "sigma"))  # ink below baseline?
                nsp = max(1, math.ceil(w / (sp * EM)))     # full-width spaces covering the image
                atoms.append(("m", val, nsp, w, h, desc, nsp * sp))

        lines, col = [[]], 0.0               # wrap by true em width (< content box width)
        for a in atoms:
            aw = a[2] if a[0] == "t" else a[6]
            if col + aw > CPL and lines[-1]:
                lines.append([]); col = 0.0
            lines[-1].append((a, col)); col += aw

        # place each line: one editable text box (CJK + 　gaps) + floated symbols
        for li, line in enumerate(lines):
            ly = self.y + li * LINE_H
            string = "".join(a[1] if a[0] == "t" else "　" * a[2] for a, _ in line)
            box = clone_shape(self.slide, self.tmpl)
            box.left, box.top = Inches(CONTENT_L), Inches(ly)
            box.width, box.height = Inches(CONTENT_W), Inches(LINE_H)
            tf = box.text_frame
            tf.word_wrap = False
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            fill_textframe(tf, [{"text": string, "size": 14, "bold": False}])
            tf.paragraphs[0].line_spacing = 1.0          # predictable single line
            for a, start in line:
                if a[0] == "m":
                    _, sym, nsp, w, h, desc, awem = a
                    gx = CONTENT_L + start * EM + (awem * EM - w) / 2   # centre image in its gap
                    gy = ly + TEXT_BASELINE + (SYM_DESCENT if desc else 0.0) - h
                    self.slide.shapes.add_picture(str(MATH / f"{sym}.png"), Inches(gx),
                                                  Inches(gy), width=Inches(w), height=Inches(h))
        self.y += len(lines) * LINE_H + gap

    def figure(self, img, width, gap=0.1, lead=0.06):
        """A figure: white border cropped, clamped so it never crosses BOTTOM."""
        img = crop_white(img)
        self.y += lead
        wpx, hpx = Image.open(img).size
        ar = wpx / hpx
        w = min(width, 9.5)
        h = w / ar
        if self.y + h > BOTTOM:
            h = BOTTOM - self.y
            w = h * ar
        self.slide.shapes.add_picture(img, Inches((10.0 - w) / 2), Inches(self.y),
                                      width=Inches(w), height=Inches(h))
        self.y += h + gap

    def figure_pair(self, img1, img2, height=3.5, gap=0.12, lead=0.06, inner=0.2):
        """Two cropped figures side by side, centred, scaled to a common height.
        Use for a left/right comparison instead of stacking (stacking with figure()
        squeezes the second one)."""
        self.y += lead
        paths = [crop_white(img1), crop_white(img2)]
        ars = [(lambda s: s[0] / s[1])(Image.open(p).size) for p in paths]
        if self.y + height > BOTTOM:
            height = BOTTOM - self.y
        ws = [height * ar for ar in ars]
        total = sum(ws) + inner
        if total > 9.4:                       # too wide: rescale down to fit
            s = 9.4 / total
            height *= s
            ws = [w * s for w in ws]
            total = sum(ws) + inner
        x = (10.0 - total) / 2
        for p, w in zip(paths, ws):
            self.slide.shapes.add_picture(p, Inches(x), Inches(self.y),
                                          width=Inches(w), height=Inches(height))
            x += w + inner
        self.y += height + gap

    def table(self, data, *, col_widths, row_height=0.45, width=None,
              formula_cells=None, gap=0.12, lead=0.08):
        """A NATIVE, editable table (first row = header). Pass `formula_cells`
        as {(row, col): formula_id} to float a LaTeX image in those cells —
        leave those cells "" in `data`. Use native tables for all data; only
        the math inside them is an image."""
        width = width or sum(col_widths)
        self.y += lead
        gf = add_table(self.slide, data, left=(10.0 - width) / 2, top=self.y,
                       width=width, height=row_height * len(data),
                       col_widths=col_widths, row_height=row_height)
        for (r, c), fid in (formula_cells or {}).items():
            w, h = nat(fid)
            place_in_cell(self.slide, gf, r, c, MATH / f"{fid}.png", w, h)
        self.y += row_height * len(data) + gap


deck = TemplateDeck(TEMPLATE, work_path=OUTPUT)

# --- cover ----------------------------------------------------------------
cover = deck.duplicate(COVER)
for shape in cover.shapes:
    if shape.has_text_frame and "时间" in shape.text_frame.text:
        fill_textframe(shape.text_frame, [
            {"text": "汇报时间：2026.05.22"},
            {"text": "汇报人：    张三"},
        ])

# --- table of contents ----------------------------------------------------
toc = deck.duplicate(TOC)
fill_textframe(toc.shapes[0].text_frame, [
    H("汇报内容："),
    B("1. ……"),
    B("2. ……"),
])

# --- a content slide: heading + prose + figure ----------------------------
p = Builder(deck)
p.banner("章节标题")    # red-bar section title — keep to ≤ ~13 Chinese chars
p.text([
    H("本页主题"),
    S("小标题"),
    B("一段完整的技术说明,写满整行;无符号的正文用可编辑 PPT 文字。"),
])
p.figure("figures/result.png", width=9.0)

# --- a content slide: formula + symbol explanation ------------------------
p = Builder(deck)
p.banner("章节标题")
p.text([H("本页主题"), S("小标题"), B("引出公式的一句话(无符号,可编辑文字):")])
p.formula("eq-affine")                       # a display formula image, centred
p.explain([                                   # editable text + inline symbols
    ("t", "式中"), ("m", "s-od"), ("t", "为仪器零点,"), ("m", "s-ad"),
    ("t", "为待标定的仿射矩阵,"), ("m", "s-nvec"), ("t", "为测量噪声。"),
])

# --- a content slide: a native editable table (with a formula in one cell) -
p = Builder(deck)
p.banner("章节标题")
p.text([H("本页主题"), S("实验参数"), B("下表为各阶段参数,表格为可编辑原生表格:")])
p.table(
    [["阶段", "模式", "目标"],
     ["扫描", "正弦波", ""],          # this cell gets a formula image
     ["控制", "任意波", "稳态误差 < 2 mV"]],
    col_widths=[2.2, 2.8, 3.4],
    formula_cells={(1, 2): "eq-affine"},   # leave that data cell "" above
)

# --- closing --------------------------------------------------------------
deck.duplicate(CLOSING)

# --- finish: drop the template's original slides, keep ours, save ---------
deck.keep_only_new()
deck.save()
print(f"saved {OUTPUT}  ({len(deck.prs.slides)} slides)")

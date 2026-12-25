#!/usr/bin/env python3
"""
deckbuilder.py — build a group-meeting deck INSIDE a copy of the user's real template.

Why this exists
---------------
A lab group-meeting deck gets its visual identity from an institutional PowerPoint
template: several slide masters, dozens of layouts, a theme, and a full-bleed
background image carrying the logo, the red title bar, and the tick motif. None of
that can be reproduced by *describing* it and rebuilding from scratch — a
from-scratch pptx inherits the default Office theme and has no real masters.

So we never rebuild. We open a COPY of the user's actual previous group-meeting
pptx and build into it: duplicate a clean slide (the copy points at the same
layout/master, so its chrome is byte-identical) and refill its text, figures, and
formulas. Original slides we don't need are deleted; python-pptx drops the now
unreachable slide parts and their media on save, so the output stays small.

CLI
---
  python deckbuilder.py inspect <pptx>              # map every slide + shape
  python deckbuilder.py dump-media <pptx> <outdir>  # extract master backgrounds

Library
-------
  from deckbuilder import TemplateDeck, fill_textframe
  d = TemplateDeck("组会汇报-旧.pptx", work_path="组会汇报-新.pptx")
  cover = d.duplicate(0)            # appended at the end, returns the Slide
  page  = d.duplicate(SKELETON_IDX)
  ...                               # fill text / figures / formulas
  d.keep_only_new()                 # delete the original template slides
  d.save()
"""
from __future__ import annotations

import argparse
import copy
import json
import math
import shutil
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn

EMU_PER_INCH = 914400
SLIDE_LAYOUT_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"

# The skill ships a clean, content-free copy of the lab's institutional template
# (all 9 masters / 38 layouts / theme / backgrounds, but no private slide
# content). Building into it gives the same byte-identical chrome on any machine
# without the user having to supply a reference deck each time. Its four slides
# are fixed in this order:
BUNDLED_TEMPLATE = Path(__file__).resolve().parent.parent / "assets" / "template.pptx"
BUNDLED_INDICES = {"cover": 0, "toc": 1, "skeleton": 2, "closing": 3}


def bundled_template() -> str:
    """Path to the skill's bundled institutional template (str), or raise."""
    if not BUNDLED_TEMPLATE.exists():
        raise FileNotFoundError(
            f"Bundled template missing at {BUNDLED_TEMPLATE}. The skill should ship "
            f"assets/template.pptx; reinstall the skill or pass an explicit template."
        )
    return str(BUNDLED_TEMPLATE)


def _in(emu):
    return round(emu / EMU_PER_INCH, 3) if emu is not None else None


class TemplateDeck:
    """A copy of the user's real template that you build new slides into."""

    def __init__(self, template_path: str, work_path: str | None = None):
        self.template_path = Path(template_path)
        self.work_path = Path(work_path) if work_path else None
        if self.work_path:
            shutil.copyfile(self.template_path, self.work_path)
            self.prs = Presentation(str(self.work_path))
        else:
            self.prs = Presentation(str(self.template_path))
        self._original_count = len(self.prs.slides)

    # -- introspection -----------------------------------------------------
    @property
    def slides(self):
        return self.prs.slides

    def find_slide(self, text_substring: str) -> int | None:
        """Index of the first slide whose visible text contains the substring."""
        for i, slide in enumerate(self.prs.slides):
            for shape in slide.shapes:
                if shape.has_text_frame and text_substring in shape.text_frame.text:
                    return i
        return None

    # -- structural edits --------------------------------------------------
    def duplicate(self, src_index: int):
        """Deep-copy slide `src_index`, append it at the end, return the new Slide.

        The copy keeps the source's slide->layout relationship, so the master
        background (logo / red bar / ticks) and theme are identical, not redrawn.
        Any embedded media (images, charts) is re-related to the new slide and
        its relationship ids in the copied XML are remapped, so figures survive.
        """
        src = self.prs.slides[src_index]
        dst = self.prs.slides.add_slide(src.slide_layout)
        for sp in list(dst.shapes):  # drop placeholders add_slide injected
            sp._element.getparent().remove(sp._element)
        # re-relate embedded media; map each old rId to the new one
        rid_map = {}
        for rId, rel in src.part.rels.items():
            if rel.reltype == SLIDE_LAYOUT_RT or rel.reltype.endswith("/notesSlide"):
                continue
            if rel.is_external:
                rid_map[rId] = dst.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                rid_map[rId] = dst.part.relate_to(rel.target_part, rel.reltype)
        rid_attrs = (qn("r:embed"), qn("r:id"), qn("r:link"), qn("r:pict"))
        for shape in src.shapes:     # deep-copy every real shape
            element = copy.deepcopy(shape._element)
            if rid_map:
                for node in element.iter():
                    for attr in rid_attrs:
                        if node.get(attr) in rid_map:
                            node.set(attr, rid_map[node.get(attr)])
            dst.shapes._spTree.append(element)
        return dst

    def delete(self, index: int):
        """Remove one slide; its now-unreachable part is dropped on save."""
        sldIdLst = self.prs.slides._sldIdLst
        sldId = list(sldIdLst)[index]
        self.prs.part.drop_rel(sldId.get(qn("r:id")))
        sldIdLst.remove(sldId)

    def keep_only_new(self):
        """Delete the original template slides, leaving only the ones you added."""
        for i in range(self._original_count - 1, -1, -1):
            self.delete(i)

    def move(self, from_index: int, to_index: int):
        sldIdLst = self.prs.slides._sldIdLst
        ids = list(sldIdLst)
        el = ids[from_index]
        sldIdLst.remove(el)
        ids = list(sldIdLst)
        if to_index >= len(ids):
            sldIdLst.append(el)
        else:
            ids[to_index].addprevious(el)

    def save(self, path: str | None = None):
        target = Path(path) if path else (self.work_path or self.template_path)
        if target.resolve() == Path(bundled_template()).resolve():
            raise ValueError("Choose a separate output path for the bundled template.")
        self.prs.save(str(target))
        # Make the saved package PowerPoint-safe (LibreOffice/WPS tolerate the issues
        # below; PowerPoint "repairs" and may blank slides). fix_shape_ids strips
        # stale custDataLst/tags, dedups <p:cNvPr id> and <a16:creationId>, removes
        # stale slide rels, normalizes slide part order/docProps, clamps negative
        # extents, and drops orphaned parts — all at the zip level on the file just
        # written.
        from native_math import finalize
        finalize(target)
        import fix_shape_ids
        fix_shape_ids.fix(str(target), str(target))
        return target


# -- text ------------------------------------------------------------------
def _single_run(paragraph_el):
    """Deep copy of an <a:p> reduced to exactly one run (the formatting carrier)."""
    p = copy.deepcopy(paragraph_el)
    runs = p.findall(qn("a:r"))
    for extra in runs[1:]:
        p.remove(extra)
    return p


BODY_LINE_SPACING = 1.5


def set_body_spacing(para, spacing=BODY_LINE_SPACING, *, after_pt=None):
    """Use PowerPoint multiple spacing. Integers here would mean fixed EMUs."""
    value = float(spacing)
    if not 1.3 <= value <= 1.5:
        raise ValueError("Reflow the slide before reducing body spacing below 1.3")
    if after_pt is None:
        after_pt = 6 if value == BODY_LINE_SPACING else 0
    if after_pt not in (6, 3, 0) or (value < BODY_LINE_SPACING and after_pt):
        raise ValueError("Reduce space after from 6 to 3 to 0 pt before tightening lines")
    para.space_before = Pt(0)
    para.space_after = Pt(after_pt)
    para.line_spacing = value


def fill_textframe(text_frame, items):
    """Replace a text frame's paragraphs while keeping the template's formatting.

    `items` is a list of dicts; each becomes one paragraph:
      {"text": str, "size": pt, "bold": bool, "color": "RRGGBB", "italic": bool}
    Only `text` is required.

    Formatting is preserved by cloning, for every new paragraph, whichever
    original paragraph best matches the requested (size, bold). That keeps the
    real pPr — line spacing and paragraph spacing — and the CJK font binding,
    which is exactly what PowerPoint drops if you add paragraphs naively and
    what makes a generated deck look subtly wrong. `size`/`bold`/`color`/`italic`
    are then applied on top as an exact override.

    A skeleton content box typically offers three styles to match against:
    20 pt bold (slide heading), 14 pt bold (sub-heading), 14 pt regular (body).
    Pass `size` and `bold` per paragraph so the right template is chosen.

    Content text must share one optical left edge: the 20 pt heading, 14 pt
    sub-headings, and 14 pt body paragraphs all align at the same x. The template
    has inherited paragraph indents / text insets on some styles, so this helper
    clears left/right text-frame margins and per-paragraph left indent after it
    clones the style carrier.
    """
    text_frame.margin_left = 0
    text_frame.margin_right = 0
    txBody = text_frame._txBody
    originals = txBody.findall(qn("a:p"))
    palette = []  # (size_pt, bold_bool, <a:p>)
    for p in originals:
        runs = p.findall(qn("a:r"))
        if not runs:
            continue
        rPr = runs[0].find(qn("a:rPr"))
        size = int(rPr.get("sz")) / 100 if (rPr is not None and rPr.get("sz")) else None
        bold = rPr is not None and rPr.get("b") in ("1", "true")
        palette.append((size, bold, p))
    fallback = palette[0][2] if palette else originals[0]

    def pick(size, bold):
        if size is None and bold is None:
            return fallback
        for s, b, p in palette:  # exact match
            if s == size and b == bold:
                return p
        for s, b, p in palette:  # same size
            if s == size:
                return p
        for s, b, p in palette:  # same weight
            if b == bool(bold):
                return p
        return fallback

    for p in originals:
        txBody.remove(p)
    for it in items:
        txBody.append(_single_run(pick(it.get("size"), it.get("bold"))))
    for para, it in zip(text_frame.paragraphs, items):
        pPr = para._p.get_or_add_pPr()
        pPr.set("marL", "0")
        pPr.set("indent", "0")
        run = para.runs[0] if para.runs else para.add_run()
        run.text = it.get("text", "")
        font = run.font
        if it.get("size") is not None:
            font.size = Pt(it["size"])
        if it.get("size") == 20:
            para.space_after = Pt(it.get("after_pt", 9))
            if "line_spacing" in it:
                para.line_spacing = it["line_spacing"]
        elif it.get("size") == 14 or "line_spacing" in it or "after_pt" in it:
            set_body_spacing(para, it.get("line_spacing", BODY_LINE_SPACING), after_pt=it.get("after_pt"))
        if it.get("bold") is not None:
            font.bold = bool(it["bold"])
        if it.get("italic") is not None:
            font.italic = bool(it["italic"])
        if it.get("color"):
            font.color.rgb = RGBColor.from_string(it["color"])
    return text_frame


def clear_lst_style(text_frame) -> None:
    """Remove inherited <a:lstStyle> spacing/size rules from cloned template text boxes."""
    lst_style = text_frame._txBody.find(qn("a:lstStyle"))
    if lst_style is not None:
        for child in list(lst_style):
            lst_style.remove(child)


def bind_yahei(para, sz_pt: float) -> None:
    """Bind Microsoft YaHei explicitly on latin/ea slots and normalize endParaRPr."""
    sz_val = str(int(round(sz_pt * 100)))
    for run in para.runs:
        run.font.name = "Microsoft YaHei"
    for r_el in para._p.findall(qn("a:r")):
        rPr = r_el.find(qn("a:rPr"))
        if rPr is None:
            continue
        rPr.set("lang", "zh-CN")
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            latin.set("typeface", "Microsoft YaHei")
        ea = rPr.find(qn("a:ea"))
        if ea is None and latin is not None:
            ea = rPr.makeelement(qn("a:ea"))
            latin.addnext(ea)
        if ea is not None:
            ea.set("typeface", "Microsoft YaHei")
    end_pr = para._p.find(qn("a:endParaRPr"))
    if end_pr is not None:
        end_pr.set("lang", "zh-CN")
        end_pr.set("sz", sz_val)
        for tag in ("a:latin", "a:ea"):
            node = end_pr.find(qn(tag))
            if node is not None:
                node.set("typeface", "Microsoft YaHei")


def style_banner(
    shape,
    title: str,
    *,
    left: float = 3.080,
    top: float = 0.000,
    width: float = 6.920,
    height: float = 0.768,
    size_pt: float | None = None,
    profile: str = "handwritten",
) -> None:
    """Match the March hand-built deck or retain the original centered style."""
    if profile not in ("centered", "handwritten"):
        raise ValueError(f"Unknown banner profile: {profile}")
    hand = profile == "handwritten"
    if size_pt is None:
        size_pt = 32.0 if hand else 24.0
    shape.left = Inches(left)
    shape.top = Inches(top)
    shape.width = Inches(width)
    shape.height = Inches(height)
    tf = shape.text_frame
    clear_lst_style(tf)
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_right = 0
    tf.margin_top = 0
    tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    fill_textframe(tf, [{"text": title, "size": size_pt, "bold": True, "color": "FFFFFF"}])
    tf.margin_left = Inches(0.265) if hand else 0  # fill_textframe resets insets
    for para in tf.paragraphs:
        para.alignment = PP_ALIGN.LEFT if hand else PP_ALIGN.CENTER
        para.line_spacing = 1.0
        para.space_before = Pt(0)
        para.space_after = Pt(0)
        bind_yahei(para, size_pt)


def text_bottom_estimate(shape):
    """Approximate inches-y where a text box's text ends.

    The recurring failure when filling these slides is placing a figure or
    formula on top of the content text — because a text box's `.height` does
    not tell you where the text actually ends. Use this to place a visual below
    the text instead:

        y = text_bottom_estimate(content_shape) + 0.2
        slide.shapes.add_picture(fig, Inches(x), Inches(y), height=Inches(h))

    The estimate is rough — it cannot know the renderer's exact line breaks — so
    always confirm with qa_render.py and nudge the y by a tenth of an inch if a
    visual still touches the text.
    """
    tf = shape.text_frame
    y = shape.top / EMU_PER_INCH
    # CJK text wraps sooner than a naive width suggests; err narrow so the
    # estimate rounds line count up rather than down (overshoot beats overlap)
    width_in = max(shape.width / EMU_PER_INCH * 0.80, 0.5)
    for para in tf.paragraphs:
        size = 14.0
        for run in para.runs:
            if run.font.size is not None:
                size = run.font.size.pt
                break
        # visual width in em units: CJK glyphs ~1.0 em, Latin/space ~0.55 em
        ems = sum(1.0 if ord(ch) > 0x2E7F else 0.55 for ch in para.text)
        lines = max(1, math.ceil(ems * (size / 72.0) / width_in))
        spacing = para.line_spacing
        if isinstance(spacing, float):
            line_pt = size * 1.25 * spacing
        elif spacing is not None:
            line_pt = spacing.pt
        else:
            line_pt = size * 1.6
        gap = sum(v.pt for v in (para.space_before, para.space_after) if v is not None)
        y += (lines * line_pt + gap) / 72.0
    return y


def clone_shape(slide, shape):
    """Deep-copy `shape` onto `slide`; return the new shape.

    A group-meeting content slide is dense — text, then a formula or two, then
    more text, then a figure. The single content box cannot flow around a
    shape, so a dense slide is built as a vertical *stack* of blocks. Clone the
    content box to get each extra text block: the clone keeps the template's
    CJK font, so `fill_textframe` on it still renders correctly. Then set its
    `.top` / `.left` / `.width` and fill it.
    """
    new_element = copy.deepcopy(shape._element)
    slide.shapes._spTree.append(new_element)
    new_shape = slide.shapes[-1]
    # A deep copy keeps the source shape's <p:cNvPr id>; duplicate shape ids on one
    # slide make PowerPoint report the file as corrupt and BLANK the slide on its
    # "repair" (LibreOffice / WPS silently tolerate it). Give the clone a fresh id.
    cNvPr = next(iter(new_element.iter(qn("p:cNvPr"))), None)
    if cNvPr is not None:
        used = [int(c.get("id")) for c in slide.shapes._spTree.iter(qn("p:cNvPr"))
                if (c.get("id") or "").isdigit()]
        cNvPr.set("id", str((max(used) if used else 1) + 1))
    return new_shape


def dedup_shape_ids(prs):
    """Make shape identifiers unique so PowerPoint accepts the deck. Deep-copying
    shapes (clone_shape / TemplateDeck.duplicate) repeats two kinds of id, and
    PowerPoint treats either duplicate as a content error and BLANKS the offending
    slides when the user clicks "repair" (LibreOffice and WPS tolerate them):
      - `<p:cNvPr id>` must be unique WITHIN each slide;
      - `<a16:creationId>` (Microsoft per-shape GUID) must be unique ACROSS the deck
        — the most common real cause: the template skeleton's content box / banner
        carry a creationId, so all 50+ clones share it; PowerPoint keeps the first
        occurrence and strips every later slide.
    TemplateDeck.save() calls this as a final safety net."""
    import uuid
    CREATION_ID = "{http://schemas.microsoft.com/office/drawing/2014/main}creationId"
    for slide in prs.slides:                 # cNvPr id: unique per slide
        cnvs = list(slide.shapes._spTree.iter(qn("p:cNvPr")))
        used = {int(c.get("id")) for c in cnvs if (c.get("id") or "").isdigit()}
        nxt = (max(used) if used else 1) + 1
        seen = set()
        for c in cnvs:
            v = c.get("id")
            iv = int(v) if (v or "").isdigit() else None
            if iv is None or iv in seen:
                while nxt in used:
                    nxt += 1
                c.set("id", str(nxt)); used.add(nxt); seen.add(nxt); nxt += 1
            else:
                seen.add(iv)
    seen_guids = set()                        # a16:creationId: unique across the deck
    for slide in prs.slides:
        for cid in slide.shapes._spTree.iter(CREATION_ID):
            g = cid.get("id")
            if g in seen_guids:
                g = "{" + str(uuid.uuid4()).upper() + "}"
                cid.set("id", g)
            seen_guids.add(g)


def drop_orphan_media(pptx_path):
    """Remove ppt/media/* parts that no relationship references. python-pptx does
    not always garbage-collect media when slides are deleted via XML, and the OOXML
    validator flags unreferenced media as "will cause the document to appear
    corrupt" in PowerPoint. Rewrites the package without the orphans (every other
    part byte-for-byte)."""
    import posixpath
    import zipfile
    from xml.etree import ElementTree as ET
    pptx_path = str(pptx_path)
    with zipfile.ZipFile(pptx_path) as zin:
        names = zin.namelist()
        media = {n for n in names if n.startswith("ppt/media/")}
        referenced = set()
        for n in names:
            if n.endswith(".rels"):
                base = posixpath.dirname(posixpath.dirname(n))
                for r in ET.fromstring(zin.read(n)):
                    if r.get("TargetMode") == "External":
                        continue
                    referenced.add(posixpath.normpath(posixpath.join(base, r.get("Target"))))
        orphans = media - referenced
        if not orphans:
            return
        kept = [(i, zin.read(i.filename)) for i in zin.infolist() if i.filename not in orphans]
    with zipfile.ZipFile(pptx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in kept:
            zout.writestr(info, data)


# -- native tables ----------------------------------------------------------
# "No Style, Table Grid": thin grid borders, no fills — matches the reference
# deck's plain tables. python-pptx's default table style is a blue banded theme,
# which looks nothing like the lab style, so always re-style to this.
_PLAIN_GRID_STYLE = "{5940675A-B579-460E-94D1-54222C63F5DA}"


def add_table(slide, data, left, top, width, height, *,
              font_size=12, header_bold=True, header_fill=None,
              col_widths=None, row_height=None, align="center"):
    """Add a NATIVE, editable PowerPoint table styled like the reference deck.

    Native means real table cells the user can click and edit — never an image
    of a table or a cluster of lines. Use this for every data table; use
    native_math.cell_math for formula cells.

    `data` is a list of rows, each a list of cell strings (use "" for a cell you
    will fill with a formula image). The first row is treated as the header.
    Styling mirrors the reference: Microsoft YaHei, centred, middle-anchored,
    thin grid borders, no fills, 12 pt, bold header.

    `col_widths` (inches, summing to `width`) and `row_height` (inches, uniform)
    are optional; fixed row heights make `cell_rect` exact for formula overlays.
    Returns the table graphic-frame shape.
    """
    from pptx.util import Inches
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

    rows, cols = len(data), len(data[0])
    gf = slide.shapes.add_table(rows, cols, Inches(left), Inches(top),
                                Inches(width), Inches(height))
    table = gf.table
    # plain grid look, no banding
    table.first_row = False
    table.horz_banding = False
    tbl = table._tbl
    tblPr = tbl.find(qn("a:tblPr"))
    if tblPr is not None:
        sid = tblPr.find(qn("a:tableStyleId"))
        if sid is None:
            sid = tblPr.makeelement(qn("a:tableStyleId"), {})
            tblPr.append(sid)
        sid.text = _PLAIN_GRID_STYLE

    if col_widths:
        for c, w in enumerate(col_widths):
            table.columns[c].width = Inches(w)
    if row_height:
        for r in range(rows):
            table.rows[r].height = Inches(row_height)

    algn = {"center": PP_ALIGN.CENTER, "left": PP_ALIGN.LEFT,
            "right": PP_ALIGN.RIGHT}.get(align, PP_ALIGN.CENTER)
    for r, row in enumerate(data):
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_top = cell.margin_bottom = Pt(2)
            cell.margin_left = cell.margin_right = Pt(4)
            tf = cell.text_frame
            tf.word_wrap = True
            para = tf.paragraphs[0]
            para.alignment = algn
            run = para.runs[0] if para.runs else para.add_run()
            run.text = str(val)
            run.font.size = Pt(font_size)
            run.font.bold = bool(header_bold) and r == 0
            # bind CJK font so Chinese renders in Microsoft YaHei, not a fallback
            rPr = run._r.get_or_add_rPr()
            for tag in ("a:latin", "a:ea", "a:cs"):
                e = rPr.find(qn(tag))
                if e is None:
                    e = rPr.makeelement(qn(tag), {})
                    rPr.append(e)
                e.set("typeface", "微软雅黑")
    if header_fill and rows:
        for c in range(cols):
            table.cell(0, c).fill.solid()
            table.cell(0, c).fill.fore_color.rgb = RGBColor.from_string(header_fill)
    return gf


def cell_rect(table_gf, r, c):
    """Absolute (left, top, width, height) of a cell, in inches.

    Use to centre a formula image in a table cell. Exact only when the table has
    fixed column widths and row heights (pass `col_widths`/`row_height` to
    `add_table`); otherwise rows auto-grow and this is approximate — confirm with
    qa_render.py.
    """
    table = table_gf.table
    x = table_gf.left + sum(table.columns[i].width for i in range(c))
    y = table_gf.top + sum(table.rows[i].height for i in range(r))
    return (_in(x), _in(y), _in(table.columns[c].width), _in(table.rows[r].height))


def place_in_cell(slide, table_gf, r, c, png_path, png_w_in, png_h_in, pad=0.04):
    """Centre a formula PNG inside table cell (r, c); shrink to fit if needed.

    The cell's own text should be left empty — a formula in a table is a floated
    image over the cell.
    """
    from pptx.util import Inches
    cx, cy, cw, ch = cell_rect(table_gf, r, c)
    max_w, max_h = cw - 2 * pad, ch - 2 * pad
    scale = min(max_w / png_w_in, max_h / png_h_in, 1.0)
    w, h = png_w_in * scale, png_h_in * scale
    slide.shapes.add_picture(str(png_path), Inches(cx + (cw - w) / 2),
                             Inches(cy + (ch - h) / 2), width=Inches(w), height=Inches(h))


# -- CLI: inspect -----------------------------------------------------------
def inspect(pptx_path: str) -> dict:
    prs = Presentation(pptx_path)
    report = {
        "file": pptx_path,
        "slide_size_in": [_in(prs.slide_width), _in(prs.slide_height)],
        "slide_count": len(prs.slides),
        "slides": [],
    }
    for i, slide in enumerate(prs.slides):
        shapes = []
        for j, shape in enumerate(slide.shapes):
            box = None
            try:
                box = [_in(shape.left), _in(shape.top), _in(shape.width), _in(shape.height)]
            except Exception:  # noqa: BLE001
                pass
            text = ""
            if shape.has_text_frame:
                text = " / ".join(p.text for p in shape.text_frame.paragraphs if p.text)
            shapes.append({
                "idx": j,
                "shape_id": shape.shape_id,
                "name": shape.name,
                "kind": str(shape.shape_type),
                "box_in": box,
                "text": text[:80],
            })
        report["slides"].append({
            "index": i,
            "layout": slide.slide_layout.name,
            "shape_count": len(shapes),
            "shapes": shapes,
        })
    return report


def _print_inspect(report: dict):
    print(f"FILE: {report['file']}")
    print(f"SIZE: {report['slide_size_in'][0]} x {report['slide_size_in'][1]} in   "
          f"SLIDES: {report['slide_count']}")
    for s in report["slides"]:
        print(f"\n[{s['index']}] layout={s['layout']!r}  shapes={s['shape_count']}")
        for sh in s["shapes"]:
            t = f"  :: {sh['text']}" if sh["text"] else ""
            print(f"     #{sh['idx']} {sh['name']!r} box={sh['box_in']}{t}")
    # heuristic skeleton hint: a content slide with only text boxes
    cand = [s for s in report["slides"]
            if 1 <= s["shape_count"] <= 3
            and all("PICTURE" not in sh["kind"] and "TABLE" not in sh["kind"]
                    for sh in s["shapes"])]
    if cand:
        print("\nSKELETON CANDIDATES (clean text-only content slides):",
              [c["index"] for c in cand])


# -- CLI: dump-media (fallback only) ---------------------------------------
def dump_media(pptx_path: str, out_dir: str):
    import zipfile
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(pptx_path) as zf:
        for name in zf.namelist():
            if name.startswith("ppt/media/") and name.lower().endswith((".png", ".jpg", ".jpeg")):
                data = zf.read(name)
                if len(data) > 20000:  # skip tiny inline glyphs; keep real backgrounds
                    (out / Path(name).name).write_bytes(data)
    print(f"Dumped large media images to {out}")


def main(argv):
    parser = argparse.ArgumentParser(description="Inspect / build group-meeting PPTX decks.")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p_ins = sub.add_parser("inspect", help="map every slide and shape")
    p_ins.add_argument("pptx")
    p_ins.add_argument("--json", action="store_true", help="emit JSON instead of text")
    p_dm = sub.add_parser("dump-media", help="extract master background images")
    p_dm.add_argument("pptx")
    p_dm.add_argument("out_dir")
    args = parser.parse_args(argv)

    if args.cmd == "inspect":
        report = inspect(args.pptx)
        if args.json:
            print(json.dumps(report, ensure_ascii=False, indent=1))
        else:
            _print_inspect(report)
    elif args.cmd == "dump-media":
        dump_media(args.pptx, args.out_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))

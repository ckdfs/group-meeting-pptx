""" offline checks for the skill bundle and demo built from a fresh directory. """
import json
import posixpath
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from PIL import Image
from native_math import resolved_deck as Presentation, inspect_math
from pptx.enum.text import PP_ALIGN
from find_examples import EXAMPLES, load_library

ROOT = Path(__file__).resolve().parents[1]


def require(condition, message):
    if not condition:
        raise ValueError(message)


def check_deck(path):
    deck = Presentation(path)
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        for name in names:
            if not name.endswith(".rels"):
                continue
            base = posixpath.dirname(posixpath.dirname(name))
            for rel in ET.fromstring(z.read(name)):
                if rel.get("TargetMode") == "External":
                    continue
                target = posixpath.normpath(posixpath.join(base, rel.get("Target"))).lstrip("/")
                require(target in names, f"{name}: missing {target}")
    for slide in deck.slides:
        if slide.has_notes_slide:
            require(slide.notes_slide.part.related_part(
                next(r.rId for r in slide.notes_slide.part.rels.values()
                     if r.reltype.endswith("/slide"))) == slide.part, "incorrect notes link")
    return deck


def check_examples():
    """Check the shipped example itself as well as the fresh build."""
    for relative in ("references/figures.md", "references/formulas.md",
                     "scripts/omml/LICENSE", "scripts/plot_style.py", "scripts/check_layout.py"):
        require((ROOT / relative).is_file(), f"Missing resource: {relative}")
    demo = EXAMPLES / "demo.pptx"
    require(inspect_math(demo) == {"inline": 1, "display": 4}, "Bundled demo math")
    with Image.open(EXAMPLES / "preview.png") as preview:
        preview.verify()
    equations = EXAMPLES / "equations"
    manifest = json.loads((equations / "manifest.json").read_text(encoding="utf-8"))
    source = json.loads((EXAMPLES / "formulas.json").read_text(encoding="utf-8"))
    entries = manifest["formulas"]
    require(len(entries) == manifest["count"] == len(source) == 4, "Preview count")
    for entry, formula in zip(entries, source):
        require(all(entry[key] == formula[key] for key in ("id", "mode", "latex")),
                f"Stale equation preview: {entry['id']}")
        path = (equations / entry["png"]).resolve()
        require(path.is_relative_to(equations.resolve()), "External formula asset")
        with Image.open(path) as img:
            require(img.size == (entry["width_px"], entry["height_px"]), "Preview size")
            img.verify()


def main():
    check_examples()
    data = load_library()
    pages = data["pages"]
    groups = {(p["date"], p["start"]) for p in pages if p["category"] != "首尾"}
    expected = {(d, i) for d, item in data["sources"].items() for i in range(1, item["count"] + 1)}
    require(len(groups) == 36 and len(pages) == len(expected) == 159, "unexpected gallery size")
    require({(p["date"], p["page"]) for p in pages} == expected, "page index mismatch")
    for p in pages:
        require(p["start"] <= p["page"] <= p["end"], p["label"])
        img = EXAMPLES / p["image"]
        require(img.resolve().is_relative_to(EXAMPLES), "image outside the bundle")
        with Image.open(img) as im:
            im.verify()
    check_deck(ROOT / "assets/template.pptx")
    check_deck(EXAMPLES / "demo.pptx")
    with tempfile.TemporaryDirectory(prefix="demo test ", dir=Path.cwd()) as tmp:
        for script, args in [("find_examples", ["频谱", "--limit", "1"]),
                             ("example_build", ["--output", "demo.pptx"])]:
            subprocess.run([sys.executable, str(ROOT / "scripts" / (script+".py")), *args],
                           cwd=tmp, check=True, stdout=subprocess.DEVNULL)
        deck = check_deck(Path(tmp) / "demo.pptx")
        require(len(deck.slides) == 6, "incorrect slide count")
        for i in (2, 3, 4):
            slide = deck.slides[i]
            title = min((s for s in slide.shapes if s.has_text_frame), key=lambda s:s.top)
            p = title.text_frame.paragraphs[0]
            require(p.alignment == PP_ALIGN.LEFT and p.runs[0].font.size.pt == 32, "banner")
            require(slide.has_notes_slide, "missing notes")
            require(any(s.has_chart if i < 4 else s.has_table for s in slide.shapes),
                    "missing editable chart/table")
        from example_build import Builder, H, B
        from deckbuilder import TemplateDeck, bundled_template
        test_deck=TemplateDeck(bundled_template())
        sample=Builder(test_deck)
        sample.text([H("测量"), B(r"相位«\phi»，电压«V_d»。")])
        tf=sample.tmpl.text_frame
        require(tf.word_wrap and len(tf.paragraphs)==2 and tf.paragraphs[-1].text=="相位ϕ，电压Vd。","inline text split")
        require(tf.paragraphs[-1].line_spacing == 1.5, "inline body spacing")
        require('baseline="-25000"' in tf._txBody.xml,"lost subscript")
        from deckbuilder import set_body_spacing
        from pptx.util import Pt
        paragraph=tf.paragraphs[-1]
        require(paragraph.space_before==Pt(0) and paragraph.space_after==Pt(6),"body paragraph spacing")
        for after in (3,0):
            set_body_spacing(paragraph,after_pt=after)
            require(paragraph.line_spacing==1.5 and paragraph.space_after==Pt(after),"compact spacing")
        set_body_spacing(paragraph,1.4)
        require(paragraph.space_after==0,"reduce paragraph gap first")
        for gap in (23.2,13.84):
            try:
                set_body_spacing(paragraph,after_pt=gap)
            except ValueError:
                continue
            raise ValueError("uncontrolled paragraph gap")
        set_body_spacing(paragraph)
        from native_math import cell_math, zone
        from deckbuilder import add_table
        table=add_table(sample.slide,[["term","value"],["A",""]],1,4,5,1)
        cell_math(table,1,1,r"\partial y_1/\partial V_I")
        require(len(zone(r"\begin{pmatrix}a&b\\c&d\end{pmatrix}",1400,True).findall(".//{*}mr"))==2,"matrix rows")
        test_deck.keep_only_new()
        test_deck.save(str(Path(tmp)/"inline.pptx"))
        require(inspect_math(Path(tmp)/"inline.pptx")=={"inline":2,"cell":1},"inline OMML missing")
        require(inspect_math(Path(tmp)/"demo.pptx")=={"display":4,"inline":1},"demo math")
        from check_layout import review
        require(not list(review(deck)), "demo layout warnings")
        from example_build import compact_columns
        widths = compact_columns([["频率", "电压", "误差"], ["1", "0.003", "1"]])
        require(sum(widths)<5 and widths[1]>widths[0], "short table stretched")
    print(f"OK: {len(pages)} pages, {len(groups)} groups, demo rebuilt and verified.")


if __name__ == "__main__":
    main()

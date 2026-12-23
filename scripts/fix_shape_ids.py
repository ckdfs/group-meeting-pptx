#!/usr/bin/env python3
"""Make a .pptx that Microsoft PowerPoint reports as corrupt open cleanly.

PowerPoint is far stricter than LibreOffice / WPS, so a deck can open fine in
those and still make PowerPoint prompt "PowerPoint found a problem with content…
repair", then blank slides. The lenient renderers (and `qa_render.py`, which uses
LibreOffice) never flag it. This cleaner fixes every cause seen from building a
deck by duplicating a template skeleton — all invisible to LibreOffice/WPS:

  1. Shared / stale tag metadata — the template carries customer-data tag
     relationships not only on slides, but also in presentation, layout, and master
     rels. Cloning makes many slides point at shared tag parts, and leaving the
     layout/master tag graph in place is enough for PowerPoint to keep repairing the
     file. PowerPoint keeps the first slide(s) and STRIPS every later one. (Main
     cause; also the only one that survives when a deck has no creationId.)
  2. Duplicate `<a16:creationId>` — Microsoft per-shape GUID; deep-copied shapes
     share it, and PowerPoint requires it unique across the deck.
  3. Duplicate `<p:cNvPr id>` within a slide — deep-copied shapes keep the source id.
  4. Orphaned parts — media / tags parts no relationship references (python-pptx
     does not always GC them; the OOXML validator flags these).
  5. Stale presentation metadata — python-pptx does not update docProps/app.xml
     after heavy delete/duplicate operations, and it can leave slide parts named in
     a confusing historical order. PowerPoint repairs this by renumbering slides
     sequentially and rewriting the extended properties.
  6. Negative extents — an image or shape can end up with `<a:ext cx="-...">`
     when auto-fit math overflows near the slide bottom. PowerPoint repairs this
     to a zero-sized object; LibreOffice opens it without complaint.

Operates at the zip level. Decks built through `TemplateDeck.save()` are already
cleaned (it calls fix() in-place). Use this for a deck made some other way:

    python fix_shape_ids.py deck.pptx [deck-fixed.pptx]

To see PowerPoint's own verdict, run the OOXML validator shipped with the bundled
`pptx` skill: `python <pptx-skill>/scripts/office/validate.py deck.pptx`.
"""
import os
import posixpath
import re
import sys
import uuid
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

_CNVPR = re.compile(rb'(<p:cNvPr\b[^>]*?\bid=")(\d+)(")')
_CREATIONID = re.compile(rb'(creationId\b[^>]*?\bid=")(\{[0-9A-Fa-f-]+\})(")')
_CUSTDATA = re.compile(rb'<p:custDataLst>.*?</p:custDataLst>', re.S)
_NEG_SIZE_ATTR = re.compile(rb'(\b(?:cx|cy|w|h)=")-\d+(")')
_SLIDE = re.compile(r"ppt/slides/slide\d+\.xml$")
_PPT_XML = re.compile(r"ppt/.*\.xml$")
_RELS = re.compile(r".*\.rels$")
_TAGS_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags"
_SLIDE_RT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
_PR_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
_VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"


def dedup_slide_xml(data: bytes) -> bytes:
    """Renumber duplicate <p:cNvPr id> within one slide's XML."""
    used = {int(m.group(2)) for m in _CNVPR.finditer(data)}
    nxt = (max(used) + 1) if used else 2
    seen, out, pos = set(), bytearray(), 0
    for m in _CNVPR.finditer(data):
        out += data[pos:m.start()]
        iv = int(m.group(2))
        if iv in seen:
            while nxt in used:
                nxt += 1
            used.add(nxt); seen.add(nxt)
            out += m.group(1) + str(nxt).encode() + m.group(3)
            nxt += 1
        else:
            seen.add(iv)
            out += m.group(0)
        pos = m.end()
    out += data[pos:]
    return bytes(out)


def dedup_creationids(data: bytes, seen: set) -> bytes:
    """Give a fresh GUID to any <a16:creationId> already seen on an earlier slide
    (`seen` is shared across all slides)."""
    out, pos = bytearray(), 0
    for m in _CREATIONID.finditer(data):
        out += data[pos:m.start()]
        g = m.group(2)
        if g in seen:
            g = ("{" + str(uuid.uuid4()).upper() + "}").encode()
            out += m.group(1) + g + m.group(3)
        else:
            out += m.group(0)
        seen.add(g)
        pos = m.end()
    out += data[pos:]
    return bytes(out)


def clamp_negative_sizes(data: bytes) -> bytes:
    """PowerPoint repairs negative width/height extents to zero."""
    return _NEG_SIZE_ATTR.sub(rb'\g<1>0\2', data)


def strip_tag_rels(rels_xml: bytes) -> tuple[bytes, int]:
    """Drop Relationship entries of type .../tags from any .rels part.

    The first version only stripped slide*.xml.rels. PowerPoint still repaired
    decks because the same template tag graph also lives in presentation,
    slideLayout, and slideMaster relationship parts.
    """
    ET.register_namespace("", _PR_NS)
    root = ET.fromstring(rels_xml)
    removed = 0
    for r in list(root):
        if r.get("Type") == _TAGS_RT:
            root.remove(r)
            removed += 1
    return (ET.tostring(root, encoding="UTF-8", xml_declaration=True), removed) if removed else (rels_xml, 0)


def strip_stale_presentation_slide_rels(parts: dict) -> int:
    """Drop presentation->slide relationships not listed in presentation.xml.

    python-pptx can leave old slide relationships behind after delete/reorder
    operations. They keep dead slide parts reachable to a relationship-graph
    validator even though PowerPoint will not show those slides.
    """
    pres_name = "ppt/presentation.xml"
    rels_name = "ppt/_rels/presentation.xml.rels"
    if pres_name not in parts or rels_name not in parts:
        return 0

    pres = ET.fromstring(parts[pres_name])
    used_ids = {el.get(f"{{{_R_NS}}}id")
                for el in pres.findall(f".//{{{_P_NS}}}sldId")}

    ET.register_namespace("", _PR_NS)
    rels = ET.fromstring(parts[rels_name])
    removed = 0
    for r in list(rels):
        if r.get("Type") == _SLIDE_RT and r.get("Id") not in used_ids:
            rels.remove(r)
            removed += 1
    if removed:
        parts[rels_name] = ET.tostring(rels, encoding="UTF-8", xml_declaration=True)
    return removed


def presentation_slide_targets(parts: dict) -> list[tuple[str, str]]:
    """Return [(relationship id, target path in ppt/...), ...] in slide order."""
    pres_name = "ppt/presentation.xml"
    rels_name = "ppt/_rels/presentation.xml.rels"
    if pres_name not in parts or rels_name not in parts:
        return []
    pres = ET.fromstring(parts[pres_name])
    slide_rel_ids = [el.get(f"{{{_R_NS}}}id")
                     for el in pres.findall(f".//{{{_P_NS}}}sldId")]
    rels = ET.fromstring(parts[rels_name])
    by_id = {r.get("Id"): r.get("Target")
             for r in rels
             if r.get("Type") == _SLIDE_RT}
    out = []
    for rid in slide_rel_ids:
        target = by_id.get(rid)
        if target:
            out.append((rid, posixpath.normpath(posixpath.join("ppt", target))))
    return out


def normalize_slide_parts(parts: dict, order: list[str]) -> int:
    """Rename registered slide parts to ppt/slides/slide1.xml... in logical order."""
    mapping = {old: f"ppt/slides/slide{i}.xml" for i, old in enumerate(order, 1)}
    if all(old == new for old, new in mapping.items()):
        return 0

    old_slide_parts = {n for n in parts if _SLIDE.match(n)}
    old_slide_rels = {n for n in parts if re.match(r"ppt/slides/_rels/slide\d+\.xml\.rels$", n)}

    additions = {}
    for old, new in mapping.items():
        if old in parts:
            additions[new] = parts[old]
        old_rels = f"ppt/slides/_rels/{posixpath.basename(old)}.rels"
        new_rels = f"ppt/slides/_rels/{posixpath.basename(new)}.rels"
        if old_rels in parts:
            additions[new_rels] = parts[old_rels]

    for n in old_slide_parts | old_slide_rels:
        parts.pop(n, None)
    parts.update(additions)

    # Notes point back to their slide. Internal slide links also follow the
    # original part names. Apply the permutation once per relationship.
    ET.register_namespace("", _PR_NS)
    changed = 0
    for name, data in parts.items():
        if not name.endswith(".rels") or "/_rels/" not in name:
            continue
        base = name.rsplit("/_rels/", 1)[0]
        rels = ET.fromstring(data)
        dirty = False
        for rel in rels:
            if rel.get("Type") != _SLIDE_RT or rel.get("TargetMode") == "External":
                continue
            target = rel.get("Target")
            old = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
            if old in mapping and mapping[old] != old:
                rel.set("Target", posixpath.relpath(mapping[old], base))
                dirty = True
                changed += 1
        if dirty:
            parts[name] = ET.tostring(rels, encoding="UTF-8", xml_declaration=True)
    return changed


def reachable_parts(parts: dict) -> set:
    """All parts reachable from the package root by following relationships."""
    def relsof(part):
        d, b = posixpath.dirname(part), posixpath.basename(part)
        return f"{d}/_rels/{b}.rels" if part else "_rels/.rels"
    seen, stack = set(), [""]
    while stack:
        p = stack.pop()
        rp = relsof(p)
        if rp not in parts:
            continue
        base = posixpath.dirname(p)
        for r in ET.fromstring(parts[rp]):
            if r.get("TargetMode") == "External":
                continue
            t = posixpath.normpath(posixpath.join(base, r.get("Target")))
            if t not in seen:
                seen.add(t); stack.append(t)
    return seen


def clean_content_types(ct_xml: bytes, dropped: set) -> bytes:
    ET.register_namespace("", _CT_NS)
    root = ET.fromstring(ct_xml)
    drop_pn = {"/" + d for d in dropped}
    for o in [e for e in root if e.tag.endswith("}Override") and e.get("PartName") in drop_pn]:
        root.remove(o)
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def normalize_content_types(parts: dict, slide_count: int) -> None:
    if "[Content_Types].xml" not in parts:
        return
    ET.register_namespace("", _CT_NS)
    root = ET.fromstring(parts["[Content_Types].xml"])
    for o in list(root):
        if o.tag.endswith("}Override") and re.match(r"/ppt/slides/slide\d+\.xml$", o.get("PartName", "")):
            root.remove(o)
    slide_ct = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
    for i in range(1, slide_count + 1):
        ET.SubElement(root, f"{{{_CT_NS}}}Override",
                      {"PartName": f"/ppt/slides/slide{i}.xml", "ContentType": slide_ct})
    parts["[Content_Types].xml"] = ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def normalize_app_properties(parts: dict, slide_count: int) -> None:
    """Make docProps/app.xml internally consistent with the current deck."""
    name = "docProps/app.xml"
    if name not in parts:
        return
    ET.register_namespace("", _EP_NS)
    ET.register_namespace("vt", _VT_NS)
    root = ET.fromstring(parts[name])

    def child(tag):
        el = root.find(f"{{{_EP_NS}}}{tag}")
        if el is None:
            el = ET.SubElement(root, f"{{{_EP_NS}}}{tag}")
        return el

    child("Application").text = "Microsoft Office PowerPoint"
    child("Slides").text = str(slide_count)
    child("Notes").text = "0"
    child("HiddenSlides").text = "0"
    child("MMClips").text = "0"

    for tag in ("HeadingPairs", "TitlesOfParts"):
        el = root.find(f"{{{_EP_NS}}}{tag}")
        if el is not None:
            root.remove(el)

    # Keep a minimal, consistent inventory. PowerPoint may enrich it on save, but
    # stale counts here are one of the repair-triggering differences.
    heading = ET.SubElement(root, f"{{{_EP_NS}}}HeadingPairs")
    hv = ET.SubElement(heading, f"{{{_VT_NS}}}vector", {"size": "2", "baseType": "variant"})
    v1 = ET.SubElement(hv, f"{{{_VT_NS}}}variant")
    ET.SubElement(v1, f"{{{_VT_NS}}}lpstr").text = "幻灯片标题"
    v2 = ET.SubElement(hv, f"{{{_VT_NS}}}variant")
    ET.SubElement(v2, f"{{{_VT_NS}}}i4").text = str(slide_count)

    titles = ET.SubElement(root, f"{{{_EP_NS}}}TitlesOfParts")
    tv = ET.SubElement(titles, f"{{{_VT_NS}}}vector", {"size": str(slide_count), "baseType": "lpstr"})
    for _ in range(slide_count):
        ET.SubElement(tv, f"{{{_VT_NS}}}lpstr").text = "PowerPoint 演示文稿"

    parts[name] = ET.tostring(root, encoding="UTF-8", xml_declaration=True)


def rels_source_part(rels_name: str) -> str:
    if rels_name == "_rels/.rels":
        return ""
    d = posixpath.dirname(rels_name)
    parent_dir = posixpath.dirname(d)
    base = posixpath.basename(rels_name)[:-5]  # strip ".rels"
    return posixpath.normpath(posixpath.join(parent_dir, base))


def fix(src, dst=None) -> Path:
    src = Path(src)
    dst = Path(dst) if dst else src.with_name(src.stem + "-fixed" + src.suffix)
    tmp = dst.with_name(dst.name + ".tmp")          # write to temp; src may equal dst
    with zipfile.ZipFile(src) as zin:
        order = zin.namelist()
        parts = {n: zin.read(n) for n in order}

    seen_guids = set()
    n_cust = n_id = n_cid = n_neg = n_tagrel = n_staleslide = n_slidetarget = 0
    for n in sorted(p for p in parts if _PPT_XML.match(p)):
        d = parts[n]
        d2, c = _CUSTDATA.subn(b"", d);         n_cust += c;       d = d2
        d2 = dedup_slide_xml(d);                n_id += d2 != d;   d = d2
        d2 = dedup_creationids(d, seen_guids);  n_cid += d2 != d;  d = d2
        d2 = clamp_negative_sizes(d);           n_neg += d2 != d;  d = d2
        parts[n] = d
    for n in [p for p in parts if _RELS.match(p)]:
        parts[n], removed = strip_tag_rels(parts[n])
        n_tagrel += removed
    n_staleslide = strip_stale_presentation_slide_rels(parts)
    slide_order = [target for _, target in presentation_slide_targets(parts)]
    n_slidetarget = normalize_slide_parts(parts, slide_order)
    normalize_content_types(parts, len(slide_order))
    normalize_app_properties(parts, len(slide_order))

    keep = reachable_parts(parts)
    stale_tags = {n for n in parts if n.startswith("ppt/tags/")}
    dropped_nonrels = stale_tags | {n for n in parts
                                    if not n.endswith(".rels") and n != "[Content_Types].xml" and n not in keep}
    dropped_rels = {n for n in parts
                    if n.endswith(".rels") and rels_source_part(n) in dropped_nonrels}
    dropped = dropped_nonrels | dropped_rels
    if dropped and "[Content_Types].xml" in parts:
        parts["[Content_Types].xml"] = clean_content_types(parts["[Content_Types].xml"], dropped_nonrels)

    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        written = set()
        for n in order:
            if n in dropped or n not in parts:
                continue
            zout.writestr(n, parts[n])
            written.add(n)
        for n in sorted(parts):
            if n in dropped or n in written:
                continue
            zout.writestr(n, parts[n])
    os.replace(tmp, dst)
    print(f"stripped {n_cust} custDataLst block(s); removed {n_tagrel} tag rel(s); "
          f"removed {n_staleslide} stale slide rel(s); normalized {n_slidetarget} "
          f"slide target(s); deduped cNvPr ids on {n_id} part(s); regenerated "
          f"creationIds on {n_cid} part(s); clamped negative sizes on {n_neg} "
          f"part(s); dropped {len(dropped)} stale/orphan part(s) -> {dst}")
    return dst


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    fix(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)

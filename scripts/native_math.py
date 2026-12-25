"""Compile marked runs and display previews after layout, before package cleanup."""
from copy import deepcopy
from xml.etree import ElementTree as ET
from lxml import etree as X
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN
from omml.formula_compiler import (compile_latex_to_inline_omml, compile_latex_to_omml,
    estimate_inline_formula_vertical_extent, validate_omml_fragment, FormulaCompileError)
from omml.formula_run_properties import (merge_formula_run_properties,
    merge_formula_control_properties, serialize_styled_formula_omml)

A="http://schemas.openxmlformats.org/drawingml/2006/main"
M="http://schemas.openxmlformats.org/officeDocument/2006/math"
P="http://schemas.openxmlformats.org/presentationml/2006/main"
A14="http://schemas.microsoft.com/office/drawing/2010/main"
MC="http://schemas.openxmlformats.org/markup-compatibility/2006"
NS=dict(a=A,m=M,p=P,a14=A14,mc=MC)

def zone(tex,size,display=False,color="272727"):
    xml=(compile_latex_to_omml if display else compile_latex_to_inline_omml)(tex)
    validate_omml_fragment(xml)
    root=ET.fromstring(xml)
    style=ET.Element(f"{{{A}}}rPr",lang="en-US",sz=str(int(size)),dirty="0")
    ET.SubElement(ET.SubElement(style,f"{{{A}}}solidFill"),f"{{{A}}}srgbClr",val=color)
    for tag in ("latin","ea","cs"):
        ET.SubElement(style,f"{{{A}}}"+tag,typeface="Cambria Math")
    for run in root.iter(f"{{{M}}}r"):
        merge_formula_run_properties(run,style)
    merge_formula_control_properties(root,style)
    obj=X.Element(f"{{{A14}}}m",nsmap=NS)
    obj.append(X.fromstring(serialize_styled_formula_omml(root).encode()))
    return obj

def display(pic,tex,size=14):
    """Register a rendered preview. Only unsupported display equations stay images."""
    import warnings
    try:
        zone(tex,size*100,True)
    except FormulaCompileError as exc:
        pic.name="Uncompiled formula: "+tex[:100]
        warnings.warn(f"Display retained as image: {tex}: {exc}")
        return
    pic._element.set("mathSource",tex)
    pic._element.set("mathSize",str(round(size*100)))

def cell_math(table_shape,row,col,tex,size=11):
    from editable import rich_paragraph
    p=table_shape.table.cell(row,col).text_frame.paragraphs[0]
    p.clear()
    p.add_run().font.size=Pt(size)
    p.alignment=PP_ALIGN.CENTER
    rich_paragraph(p,"«"+tex+"»")

def display_shape(pic):
    shape=X.fromstring(f'''<p:sp xmlns:p="{P}" xmlns:a="{A}">
    <p:nvSpPr><p:cNvPr id="1" name="Equation"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
    <p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
    <p:txBody><a:bodyPr wrap="none" anchor="ctr" lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr>
    <a:lstStyle/><a:p><a:pPr algn="ctr"/></a:p></p:txBody></p:sp>'''.encode())
    xf=deepcopy(pic.find("p:spPr/a:xfrm",NS))
    off,ext=xf.find("a:off",NS),xf.find("a:ext",NS)
    x,w=int(off.get("x")),int(ext.get("cx"))
    pad=max(0,min(x-320000,round(.32*w),8824000-x-w))
    off.set("x",str(x-pad));ext.set("cx",str(w+2*pad))
    shape.find("p:spPr",NS).insert(0,xf)
    shape.find("p:txBody/a:p",NS).append(zone(pic.get("mathSource"),pic.get("mathSize"),True))
    return shape

def compile_slide(root):
    """Operate on a detached slide tree, preserving the original for repeat saves."""
    top=root.find("p:cSld/p:spTree",NS)
    uid=max(int(n.get("id")) for n in root.findall(".//p:cNvPr",NS))
    for original in list(top):
        if not original.xpath('descendant-or-self::*[@mathSource]',namespaces=NS): continue
        is_pic=original.tag==f"{{{P}}}pic"
        native=display_shape(original) if is_pic else deepcopy(original)
        for r in native.xpath('.//a:r[@mathSource]',namespaces=NS):
            props=r.find("a:rPr",NS)
            color=props.find("a:solidFill/a:srgbClr",NS)
            math=zone(r.get("mathSource"),props.get("sz","1400"),False,
                      color.get("val") if color is not None else "272727")
            parent=r.getparent()
            for _ in range(int(r.get("mathExtra","0"))):parent.remove(r.getnext())
            parent.replace(r,math)
        for el in original.iter():
            for key in ("mathSource","mathExtra","mathSize"):el.attrib.pop(key,None)
        uid+=1
        if is_pic:native.find(".//p:cNvPr",NS).set("id",original.find(".//p:cNvPr",NS).get("id"))
        original.find(".//p:cNvPr",NS).set("id",str(uid))
        wrapper=X.Element(f"{{{MC}}}AlternateContent",nsmap={"mc":MC,"a14":A14,"m":M})
        top.replace(original,wrapper)
        X.SubElement(wrapper,f"{{{MC}}}Choice",Requires="a14").append(native)
        X.SubElement(wrapper,f"{{{MC}}}Fallback").append(original)
    if root.xpath('//*[@mathSource]'):raise ValueError("Unresolved math marker")

def finalize(path):
    import zipfile,re,os,tempfile
    with tempfile.TemporaryDirectory(dir=path.parent) as tmp:
        out=os.path.join(tmp,"native.pptx")
        with zipfile.ZipFile(path) as src,zipfile.ZipFile(out,"w") as dst:
            for info in src.infolist():
                data=src.read(info)
                if re.fullmatch(r"ppt/slides/slide\d+\.xml",info.filename) and b"mathSource=" in data:
                    root=X.fromstring(data)
                    compile_slide(root)
                    data=X.tostring(root,encoding="UTF-8",xml_declaration=True,standalone=True)
                dst.writestr(info,data)
        os.replace(out,path)

def resolved_deck(path, native=True):
    """Read-only QA view. python-pptx otherwise skips mc:AlternateContent shapes."""
    from pptx import Presentation
    deck=Presentation(path)
    for slide in deck.slides:
        for wrapper in slide._element.findall(".//mc:AlternateContent",NS):
            choice=wrapper.find("mc:Choice",NS)
            if choice is None or choice.nsmap.get(choice.get("Requires"))!=A14:continue
            branch=choice if native else wrapper.find("mc:Fallback",NS)
            if branch is None or not len(branch):raise ValueError("Missing formula branch")
            parent=wrapper.getparent()
            for node in list(branch):
                parent.insert(parent.index(wrapper),deepcopy(node))
            parent.remove(wrapper)
    return deck

def check_function_args(obj, page):
    """Detect empty Office Math function slots hidden by fallback previews."""
    for func in obj.iter(f"{{{M}}}func"):
        label = func.find("m:fName", NS)
        name = "".join(label.itertext()).strip() if label is not None else "?"
        arg = func.find("m:e", NS)
        if arg is None or not "".join(arg.itertext()).strip("\u200b\u2061 \t\n\r"):
            hint = (r" Use \mathrm{" + name + "} for a subscript label."
                    if name in ("min", "max") else "")
            raise ValueError(f"Slide {page}: empty Office Math argument for {name}." + hint)


def inspect_math(path):
    """Count math zones in their actual host and validate choice/fallback pairs."""
    from collections import Counter
    result=Counter()
    for page,slide in enumerate(resolved_deck(path).slides,1):
        for obj in slide._element.findall(".//a14:m",NS):
            if obj.getparent().tag!=f"{{{A}}}p" or len(obj)!=1:
                raise ValueError(f"Invalid math container on slide {page}")
            if obj.find("m:oMathPara/m:oMath",NS) is not None: kind="display"
            elif obj.find("m:oMath",NS) is None:raise ValueError(f"Missing OMML on slide {page}")
            elif obj.xpath("ancestor::a:tc",namespaces=NS):kind="cell"
            else:kind="inline"
            check_function_args(obj, page)
            result[kind]+=1
    resolved_deck(path,False)
    return dict(result)

if __name__=="__main__":
    import sys
    for path in sys.argv[1:]:print(path,inspect_math(path))

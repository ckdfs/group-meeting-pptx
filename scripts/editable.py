"""Write simple inline notation as native DrawingML runs in the same paragraph."""
import re
from copy import deepcopy
from pptx.oxml.ns import qn


GREEK = dict(zip("alpha beta gamma delta epsilon zeta eta theta iota kappa lambda mu nu xi omicron pi rho sigma tau upsilon phi chi psi omega".split(), "αβγδεζηθικλμνξοπρστυϕχψω"))
GREEK.update({k.title():v.upper() for k,v in GREEK.copy().items()})
GREEK.update(varphi="φ",partial="∂",pm="±",times="×",cdot="·",le="≤",ge="≥",min="min",max="max",infty="∞")

def notation(tex):
    """Small strict subset. Never silently drop unsupported commands."""
    s=re.sub(r'\\rm\s+([a-zA-Z]+)',r'\\mathrm{\1}',tex)
    if re.search(r"[_^](?:\{[^{}]*\}|\\[a-zA-Z]+|.)[_^]",s): raise ValueError("Use display math for stacked scripts")
    tokens=re.findall(r'\\[a-zA-Z]+\s*|.',s)
    def atom(bold=False, roman=False):
        if not tokens:
            raise ValueError("Incomplete inline expression: "+tex)
        t=tokens.pop(0).rstrip() or " "
        if t=="{":
            out=[]
            while tokens and tokens[0]!="}":
                out.extend(atom(bold,roman))
            if not tokens: raise ValueError(tex)
            tokens.pop(0)
            return out
        if t in ("_","^"):
            return [(v,b,i,-25000 if t=="_" else 30000) for v,b,i,_ in atom(bold,roman)]
        if t in (r"\mathbf",r"\mathrm",r"\mathit"):
            return atom(t==r"\mathbf", t!=r"\mathit")
        if t==r"\hat":
            a=atom(bold,roman)
            if len(a)!=1: raise ValueError(tex)
            v,b,i,h=a[0]
            return [(v+"\u0302",b,i,h)]
        if t==r"\mathcal" and tokens[:1]==["L"]:
            tokens.pop(0)
            return [("ℒ",False,False,0)]
        if t.startswith(chr(92)):
            if t[1:] not in GREEK: raise ValueError("Move complex math to a display equation: "+tex)
            t=GREEK[t[1:]]
        if t in ("}","$","&","#","%"):raise ValueError(tex)
        return [(t,bold,not roman and len(t)==1 and t.islower() or (not roman and t.isupper() and t.isascii()),0)]
    while tokens:
        yield from atom()

def rich_paragraph(p,markup):
    """Expand «TeX» using the existing first run's body formatting."""
    if markup.count("«")!=markup.count("»"): raise ValueError(markup)
    parts=re.split("«([^«»]+)»",markup)
    base=p.runs[0]._r.get_or_add_rPr()
    style=deepcopy(base)
    p.clear()
    for j,part in enumerate(parts):
        if not part: continue
        if "«" in part or "»" in part: raise ValueError(markup)
        if j%2:
            from native_math import estimate_inline_formula_vertical_extent
            estimate_inline_formula_vertical_extent(part)
            try: pieces=list(notation(part))
            except ValueError:
                import warnings
                warnings.warn(f"Supply a readable linear preview or promote to display math: {part}")
                pieces=[(part,False,False,0)]
            if not pieces: raise ValueError("Empty math")
        else: pieces=[(part,False,False,0)]
        for k,(val,b,i,offset) in enumerate(pieces):
            run=p.add_run()
            run._r.insert(0,deepcopy(style))
            run.text=val
            if j%2:
                if not k:
                    run._r.set("mathSource",part)
                    run._r.set("mathExtra",str(len(pieces)-1))
                run.font.name="Cambria Math" if "ℒ" in val else "Times New Roman"
                run.font.bold=b
                run.font.italic=i
                rp=run._r.get_or_add_rPr()
                rp.set("baseline",str(offset))
                for tag in ["ea","cs"]:
                    node=rp.find(qn("a:"+tag))
                    if node is not None: node.set("typeface",run.font.name)

#!/usr/bin/env python3
"""Inline-math markup for deck bullets.

Wrap LaTeX in « » inside an otherwise-CJK bullet string and it becomes a floated
LaTeX image (like Builder.explain), keeping the surrounding text editable:

    B(r"式中 «\\mathbf{h}» 为观测，«M» 为待标定矩阵。")

Both the math-asset renderer (which must render every «…» fragment) and the build
script (which places them) derive the SAME stable id from the LaTeX via auto_id(),
so the markup is the single source of truth — no hand-maintained id lists.

Two-step wiring:
  1. In make-formulas: add every fragment from `collect_file("build.py")` to the
     formulas list (mode "inline") before rendering.
  2. In the build: `Builder.text()` routes any item whose text contains a marker
     through `Builder.mb()` → `explain(parse(text))`.

IMPORTANT: bullets carrying LaTeX must be raw strings — `B(r"…«\\cos\\varphi»…")`.
A normal string mangles `\\t`→TAB, `\\v`→VT, so the runtime string differs from the
source and the md5-derived id no longer matches what was rendered. Keep the « »
markers ONLY inside bullet string literals (never in code/comments), or the
collector's regex will swallow a code block as a bogus fragment — detect markup
with `DELIM.search(text)`, never a literal `"«"`.
"""
import hashlib
import re

DELIM = re.compile(r"«([^»]*)»")


def auto_id(latex: str) -> str:
    """Stable, case-insensitively-unique id for a LaTeX fragment."""
    return "mk" + hashlib.md5(latex.encode("utf-8")).hexdigest()[:12]


def parse(s: str):
    """Split a « »-marked string into explain() segments:
    [('t', cjk), ('m', auto_id), ...]."""
    segs, i = [], 0
    for m in DELIM.finditer(s):
        if m.start() > i:
            segs.append(("t", s[i:m.start()]))
        segs.append(("m", auto_id(m.group(1))))
        i = m.end()
    if i < len(s):
        segs.append(("t", s[i:]))
    return segs


def collect_file(path: str) -> dict:
    """Every distinct «latex» in a source file -> {auto_id: latex}."""
    src = open(path, encoding="utf-8").read()
    return {auto_id(m): m for m in DELIM.findall(src)}

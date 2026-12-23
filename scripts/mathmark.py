#!/usr/bin/env python3
"""Legacy symbol identifiers for older manifests. New paragraphs use editable.py."""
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

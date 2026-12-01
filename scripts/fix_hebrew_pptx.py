#!/usr/bin/env python3
"""
Fix Hebrew direction and language settings in a PPTX.

Why this exists: decks generated in code come out broken for Hebrew.
python-pptx writes no lang attribute and no rtl="1"; pptxgenjs writes
lang="en-US" and no rtl="1" unless told otherwise. PowerPoint then lays Hebrew
paragraphs out left-to-right, puts bullets on the left, and spell-checks the
text against the wrong dictionary.

This script sets, in place, on every slide:
  1. rtl="1" on every paragraph whose text is mostly Hebrew
  2. algn="r" on those paragraphs when they have no alignment or a left one
     (centered, justified and distributed paragraphs keep their alignment)
  3. lang="he-IL" on every run containing Hebrew
  4. lang="en-US" on Latin-only runs that were tagged he-IL
  5. an <a:cs> font matching the run's <a:latin> font, so Hebrew uses it too
  6. rtl="1" on tables that contain Hebrew, so the first column sits on the right

Usage:  python3 fix_hebrew_pptx.py in.pptx [out.pptx]
"""
import re
import shutil
import sys
import zipfile

from lxml import etree

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
HEB = re.compile(r"[֐-׿]")
LAT = re.compile(r"[A-Za-z]")
SLIDE = re.compile(r"ppt/slides/slide\d+\.xml$")


def q(tag):
    return f"{{{A}}}{tag}"


def first_child(parent, tag):
    """a:pPr and a:rPr must be the first child of a:p / a:r."""
    el = parent.find(q(tag))
    if el is None:
        el = etree.Element(q(tag))
        parent.insert(0, el)
    return el


def mostly_hebrew(text):
    h = len(HEB.findall(text))
    return h > 0 and h >= len(LAT.findall(text))


def add_cs_font(rpr):
    latin = rpr.find(q("latin"))
    if latin is None or rpr.find(q("cs")) is not None:
        return
    cs = etree.Element(q("cs"))
    cs.set("typeface", latin.get("typeface"))
    ea = rpr.find(q("ea"))
    (ea if ea is not None else latin).addnext(cs)


def fix_slide(xml, stats):
    root = etree.fromstring(xml)

    for p in root.iter(q("p")):
        text = "".join(t.text or "" for t in p.iter(q("t")))
        if not mostly_hebrew(text):
            continue
        ppr = first_child(p, "pPr")
        ppr.set("rtl", "1")
        if ppr.get("algn") in (None, "l"):
            ppr.set("algn", "r")
        stats["paragraphs"] += 1

    for r in root.iter(q("r")):
        t = r.find(q("t"))
        if t is None or not (t.text or "").strip():
            continue
        rpr = first_child(r, "rPr")
        if HEB.search(t.text):
            rpr.set("lang", "he-IL")
            add_cs_font(rpr)
            stats["runs"] += 1
        elif LAT.search(t.text) and rpr.get("lang") == "he-IL":
            rpr.set("lang", "en-US")

    for tbl in root.iter(q("tbl")):
        text = "".join(t.text or "" for t in tbl.iter(q("t")))
        if not HEB.search(text):
            continue
        pr = tbl.find(q("tblPr"))
        if pr is None:
            pr = etree.Element(q("tblPr"))
            tbl.insert(0, pr)
        pr.set("rtl", "1")
        stats["tables"] += 1

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                          standalone=True)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    src = sys.argv[1]
    dst = sys.argv[2] if len(sys.argv) > 2 else src
    if dst != src:
        shutil.copyfile(src, dst)

    zin = zipfile.ZipFile(src)
    items = {n: zin.read(n) for n in zin.namelist()}
    infos = {i.filename: i for i in zin.infolist()}
    zin.close()

    stats = {"slides": 0, "paragraphs": 0, "runs": 0, "tables": 0}
    for name in items:
        if SLIDE.match(name):
            items[name] = fix_slide(items[name], stats)
            stats["slides"] += 1

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            info = infos.get(name)
            zout.writestr(info if info else name, data)

    print(f"fixed {dst}")
    print(f"  slides         : {stats['slides']}")
    print(f"  RTL paragraphs : {stats['paragraphs']}")
    print(f"  Hebrew runs    : {stats['runs']}")
    print(f"  RTL tables     : {stats['tables']}")
    print("  check the deck visually: properties inherited from the layout or")
    print("  master are not changed by this script")


if __name__ == "__main__":
    main()

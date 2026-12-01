#!/usr/bin/env python3
"""
Fix Hebrew language and direction settings in a DOCX.

Why this exists: python-docx ships a default template whose docDefaults declare
w:bidi="ar-SA". w:bidi is the COMPLEX SCRIPT language, so Word spell-checks any
Hebrew in the file against an Arabic dictionary and underlines every word.
The library also never emits <w:bidi/> on paragraphs or <w:rtl/> on runs, so
Hebrew paragraphs stay left-to-right.

This script sets, in place:
  1. w:lang w:bidi="he-IL" in styles.xml docDefaults
  2. w:themeFontLang w:bidi="he-IL" in settings.xml
  3. <w:bidi/> on every paragraph whose text is mostly Hebrew
  4. <w:rtl/> on every run containing Hebrew (Latin runs are left untouched)
  5. complex-script mirrors: w:b -> w:bCs, w:sz -> w:szCs, w:rFonts w:ascii -> w:cs
  6. <w:bidiVisual/> on tables that contain Hebrew

Steps 3 to 6 run on the body, headers, footers, footnotes, endnotes and comments.

It deliberately does NOT set w:jc. With <w:bidi/> present, Word already flips the
default alignment to the right; an explicit right alignment is redundant and
breaks mixed-direction paragraphs.

Usage:  python3 fix_hebrew_docx.py in.docx [out.docx]
"""
import re
import shutil
import sys
import zipfile

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
HEB = re.compile(r"[֐-׿]")
LAT = re.compile(r"[A-Za-z]")
# body, headers, footers, footnotes, endnotes, comments
DOCX_PARTS = re.compile(r"word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")


def q(tag):
    return f"{{{W}}}{tag}"


def _ordered_insert(parent, child, order):
    """Insert child into parent respecting the CT_RPr / CT_PPr element order."""
    try:
        idx = order.index(etree.QName(child).localname)
    except ValueError:
        parent.append(child)
        return
    for existing in parent:
        name = etree.QName(existing).localname
        if name in order and order.index(name) > idx:
            existing.addprevious(child)
            return
    parent.append(child)


PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
             "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
             "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN",
             "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
             "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap",
             "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"]

RPR_ORDER = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
             "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
             "noProof", "snapToGrid", "vanish", "webHidden", "color",
             "spacing", "w", "kern", "position", "sz", "szCs", "highlight",
             "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl",
             "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"]


def get_or_make(parent, tag, order):
    """pPr and rPr must be the FIRST child of w:p / w:r, or Word rejects the file."""
    el = parent.find(q(tag), NS)
    if el is None:
        el = etree.Element(q(tag))
        parent.insert(0, el)
    return el


def ensure_flag(pr, tag, order):
    if pr.find(q(tag), NS) is None:
        el = etree.Element(q(tag))
        _ordered_insert(pr, el, order)


def drop_flag(pr, tag):
    for el in pr.findall(q(tag), NS):
        pr.remove(el)


def script_of(text):
    h = len(HEB.findall(text))
    l = len(LAT.findall(text))
    if h == 0:
        return "lat" if l else "none"
    return "heb" if h >= l else "lat"


def fix_document(xml):
    root = etree.fromstring(xml)
    stats = {"paragraphs": 0, "runs_rtl": 0, "runs_ltr": 0, "tables": 0}

    for p in root.iter(q("p")):
        text = "".join(t.text or "" for t in p.iter(q("t")))
        if script_of(text) != "heb":
            continue
        ppr = get_or_make(p, "pPr", PPR_ORDER)
        ensure_flag(ppr, "bidi", PPR_ORDER)
        stats["paragraphs"] += 1

    for r in root.iter(q("r")):
        text = "".join(t.text or "" for t in r.iter(q("t")))
        if not text:
            continue
        rpr = get_or_make(r, "rPr", RPR_ORDER)
        if HEB.search(text):
            ensure_flag(rpr, "rtl", RPR_ORDER)
            stats["runs_rtl"] += 1
            # complex-script mirrors
            if rpr.find(q("b"), NS) is not None:
                ensure_flag(rpr, "bCs", RPR_ORDER)
            if rpr.find(q("i"), NS) is not None:
                ensure_flag(rpr, "iCs", RPR_ORDER)
            sz = rpr.find(q("sz"), NS)
            if sz is not None and rpr.find(q("szCs"), NS) is None:
                el = etree.Element(q("szCs"))
                el.set(q("val"), sz.get(q("val")))
                _ordered_insert(rpr, el, RPR_ORDER)
            fonts = rpr.find(q("rFonts"), NS)
            if fonts is not None and fonts.get(q("ascii")) and not fonts.get(q("cs")):
                fonts.set(q("cs"), fonts.get(q("ascii")))
        else:
            # Deliberately left alone. Word itself writes <w:rtl/> on Latin runs
            # inside Hebrew paragraphs (verified against real .docx files), and
            # on strong-LTR characters it does not reverse anything: it selects
            # the complex-script font and size. Removing it would silently
            # restyle the user's existing documents.
            stats["runs_ltr"] += 1

    for tbl in root.iter(q("tbl")):
        text = "".join(t.text or "" for t in tbl.iter(q("t")))
        if not HEB.search(text):
            continue
        pr = tbl.find(q("tblPr"), NS)
        if pr is None:
            pr = etree.Element(q("tblPr"))
            tbl.insert(0, pr)
        if pr.find(q("bidiVisual"), NS) is None:
            pr.insert(0, etree.Element(q("bidiVisual")))
        stats["tables"] += 1

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                          standalone=True), stats


def fix_styles(xml):
    root = etree.fromstring(xml)
    dd = root.find(q("docDefaults"), NS)
    if dd is None:
        return None
    rpr_d = dd.find(q("rPrDefault"), NS)
    if rpr_d is None:
        return None
    rpr = rpr_d.find(q("rPr"), NS)
    if rpr is None:
        rpr = etree.SubElement(rpr_d, q("rPr"))
    lang = rpr.find(q("lang"), NS)
    if lang is None:
        lang = etree.Element(q("lang"))
        lang.set(q("val"), "en-US")
        lang.set(q("eastAsia"), "en-US")
        _ordered_insert(rpr, lang, RPR_ORDER)
    lang.set(q("bidi"), "he-IL")
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8",
                          standalone=True)


def fix_settings(xml):
    root = etree.fromstring(xml)
    tfl = root.find(q("themeFontLang"), NS)
    if tfl is None:
        tfl = etree.Element(q("themeFontLang"))
        tfl.set(q("val"), "en-US")
        root.append(tfl)
    tfl.set(q("bidi"), "he-IL")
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

    stats = {"paragraphs": 0, "runs_rtl": 0, "runs_ltr": 0, "tables": 0}
    parts = [n for n in items if DOCX_PARTS.match(n)]
    for name in parts:
        xml, part_stats = fix_document(items[name])
        items[name] = xml
        for k in stats:
            stats[k] += part_stats[k]

    if "word/styles.xml" in items:
        out = fix_styles(items["word/styles.xml"])
        if out:
            items["word/styles.xml"] = out
    if "word/settings.xml" in items:
        items["word/settings.xml"] = fix_settings(items["word/settings.xml"])

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items.items():
            info = infos.get(name)
            zout.writestr(info if info else name, data)

    print(f"fixed {dst}")
    print(f"  parts          : {len(parts)}")
    print(f"  RTL paragraphs : {stats['paragraphs']}")
    print(f"  Hebrew runs    : {stats['runs_rtl']}")
    print(f"  Latin runs     : {stats['runs_ltr']} (left as-is)")
    print(f"  RTL tables     : {stats['tables']}")
    print("  complex-script language set to he-IL")


if __name__ == "__main__":
    main()

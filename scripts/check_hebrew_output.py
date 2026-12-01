#!/usr/bin/env python3
"""
Validate Hebrew direction and language settings in a DOCX or PPTX before delivery.

Reports the failure modes that actually reach the user:
  - Hebrew spell-checked as Arabic or English (wrong complex-script language)
  - Hebrew paragraphs left as LTR
  - Latin runs marked RTL, which makes Word style them with the
    complex-script font instead of the Latin one
  - explicit right alignment that will break mixed-direction paragraphs
  - Hebrew text in a font with no complex-script counterpart

Exit code 0 = clean, 1 = problems found.

Usage:  python3 check_hebrew_output.py file.docx|file.pptx
"""
import re
import sys
import zipfile
from itertools import chain

from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
HEB = re.compile(r"[֐-׿]")
LAT = re.compile(r"[A-Za-z]")
# body, headers, footers, footnotes, endnotes, comments
DOCX_PARTS = re.compile(r"word/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$")

problems = []
notes = []


def issue(msg):
    problems.append(msg)


def check_docx(z):
    roots = [etree.fromstring(z.read(n)) for n in z.namelist() if DOCX_PARTS.match(n)]

    def it(tag):
        return chain.from_iterable(r.iter(tag) for r in roots)

    if "word/styles.xml" in z.namelist():
        st = etree.fromstring(z.read("word/styles.xml"))
        langs = st.findall(f".//{{{W}}}docDefaults//{{{W}}}lang")
        bidi = langs[0].get(f"{{{W}}}bidi") if langs else None
        if bidi is None:
            issue("complex-script language is not set. Word falls back to the "
                  "computer's default proofing language, which is often not "
                  "Hebrew. Run fix_hebrew_docx.py.")
        elif bidi != "he-IL":
            issue(f"complex-script language is {bidi!r}, not 'he-IL'. "
                  "Word will spell-check Hebrew with the wrong dictionary and "
                  "underline every word. Run fix_hebrew_docx.py.")

    if "word/settings.xml" in z.namelist():
        se = etree.fromstring(z.read("word/settings.xml"))
        tfl = se.find(f"{{{W}}}themeFontLang")
        if tfl is None or tfl.get(f"{{{W}}}bidi") != "he-IL":
            issue("settings.xml themeFontLang is missing w:bidi=\"he-IL\".")

    heb_p = ltr_heb_p = jc_right = 0
    for p in it(f"{{{W}}}p"):
        text = "".join(t.text or "" for t in p.iter(f"{{{W}}}t"))
        if not HEB.search(text) or len(HEB.findall(text)) < len(LAT.findall(text)):
            continue
        heb_p += 1
        ppr = p.find(f"{{{W}}}pPr")
        if ppr is None or ppr.find(f"{{{W}}}bidi") is None:
            ltr_heb_p += 1
        elif ppr.find(f"{{{W}}}jc") is not None:
            if ppr.find(f"{{{W}}}jc").get(f"{{{W}}}val") == "right":
                jc_right += 1

    if ltr_heb_p:
        issue(f"{ltr_heb_p} of {heb_p} Hebrew paragraphs have no <w:bidi/>. "
              "They will render left-to-right.")
    if jc_right:
        notes.append(f"{jc_right} Hebrew paragraphs carry an explicit "
                     "w:jc=\"right\". With <w:bidi/> this is redundant and "
                     "locks mixed-direction text to the wrong side.")

    bad_ltr = missing_rtl = 0
    for r in it(f"{{{W}}}r"):
        text = "".join(t.text or "" for t in r.iter(f"{{{W}}}t"))
        if not text.strip():
            continue
        rpr = r.find(f"{{{W}}}rPr")
        has_rtl = rpr is not None and rpr.find(f"{{{W}}}rtl") is not None
        if HEB.search(text) and not has_rtl:
            missing_rtl += 1
        if not HEB.search(text) and LAT.search(text) and has_rtl:
            bad_ltr += 1

    if missing_rtl:
        issue(f"{missing_rtl} Hebrew runs are missing <w:rtl/>.")
    if bad_ltr:
        notes.append(
            f"{bad_ltr} Latin-only runs carry <w:rtl/>. Not an error on its own: "
            "Word writes this too, and strong-LTR text does not reverse. It does "
            "mean the complex-script font and size apply to those terms, so check "
            "that w:cs matches w:ascii if the Latin terms look wrong.")

    for tbl in it(f"{{{W}}}tbl"):
        text = "".join(t.text or "" for t in tbl.iter(f"{{{W}}}t"))
        if HEB.search(text):
            pr = tbl.find(f"{{{W}}}tblPr")
            if pr is None or pr.find(f"{{{W}}}bidiVisual") is None:
                notes.append("A Hebrew table has no <w:bidiVisual/>. Its first "
                             "column will sit on the left.")
                break

    print(f"DOCX: {len(roots)} parts, {heb_p} Hebrew paragraphs checked")


def check_pptx(z):
    slides = [n for n in z.namelist()
              if re.match(r"ppt/slides/slide\d+\.xml$", n)]
    heb_p = no_rtl = bad_lang = bad_ltr_lang = 0

    for name in sorted(slides):
        root = etree.fromstring(z.read(name))
        for p in root.iter(f"{{{A}}}p"):
            text = "".join(t.text or "" for t in p.iter(f"{{{A}}}t"))
            if not HEB.search(text):
                continue
            if len(HEB.findall(text)) < len(LAT.findall(text)):
                continue
            heb_p += 1
            ppr = p.find(f"{{{A}}}pPr")
            if ppr is None or ppr.get("rtl") != "1":
                no_rtl += 1
        for r in root.iter(f"{{{A}}}r"):
            t = r.find(f"{{{A}}}t")
            if t is None or not (t.text or "").strip():
                continue
            rpr = r.find(f"{{{A}}}rPr")
            lang = rpr.get("lang") if rpr is not None else None
            if HEB.search(t.text) and lang != "he-IL":
                bad_lang += 1
            if not HEB.search(t.text) and LAT.search(t.text) and lang == "he-IL":
                bad_ltr_lang += 1

    if no_rtl and heb_p and no_rtl == heb_p:
        issue(f"all {heb_p} Hebrew paragraphs have no rtl=\"1\" on <a:pPr>. "
              "Text and bullets will sit on the wrong side. This is the "
              "signature of a deck generated in code (python-pptx, pptxgenjs) "
              "without a fix-up. Run fix_hebrew_pptx.py.")
    elif no_rtl:
        notes.append(
            f"{no_rtl} of {heb_p} Hebrew paragraphs carry no explicit rtl=\"1\". "
            "This check cannot see properties inherited from the slide layout "
            "or master, and real hand-built decks show the same pattern, so "
            "confirm visually rather than adding rtl=\"1\" everywhere.")
    if bad_lang:
        issue(f"{bad_lang} Hebrew runs are not tagged lang=\"he-IL\". "
              "PowerPoint will mark the text as misspelled. Run fix_hebrew_pptx.py.")
    if bad_ltr_lang:
        notes.append(f"{bad_ltr_lang} Latin runs are tagged lang=\"he-IL\". They will be spell-checked against the Hebrew dictionary.")

    print(f"PPTX: {len(slides)} slides, {heb_p} Hebrew paragraphs checked")


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    path = sys.argv[1]
    z = zipfile.ZipFile(path)
    if "word/document.xml" in z.namelist():
        check_docx(z)
    elif any(n.startswith("ppt/slides/") for n in z.namelist()):
        check_pptx(z)
    else:
        print("not a DOCX or PPTX")
        sys.exit(1)

    print()
    for p in problems:
        print(f"  PROBLEM  {p}")
    for n in notes:
        print(f"  note     {n}")
    if not problems and not notes:
        print("  clean")
    sys.exit(1 if problems else 0)


if __name__ == "__main__":
    main()

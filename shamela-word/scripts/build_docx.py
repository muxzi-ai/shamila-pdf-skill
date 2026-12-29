#!/usr/bin/env python3
"""Build a new Arabic + Malayalam Word document (.docx) from a JSON spec.

Usage:
  python3 build_docx.py --spec spec.json --out result.docx
         [--arabic-font "Traditional Arabic"] [--malayalam-font "Nirmala UI"]

Spec (all keys except "blocks" optional):
{
  "title": "...", "subtitle": "...",
  "layout": "stacked" | "side-by-side",      # how ar/ml pairs are laid out (default stacked)
  "ml_label": "പരിഭാഷ",                       # label before each Malayalam translation
  "blocks": [
    {"type": "heading", "text": "...", "level": 1},
    {"type": "para", "text": "..."},                       # any script; auto-detected
    {"type": "ayah",   "ar": "...", "ml": "...", "cite": "[البينة: ٥]"},
    {"type": "quote",  "ar": "...", "ml": "...", "cite": "...", "foot": "editor's footnote"},
    {"type": "hadith", "isnad": "...", "ar": "matn", "ml": "...", "cite": "...", "foot": "..."},
    {"type": "note", "text": "..."},                       # your own comment, labelled
    {"type": "table", "rows": [["h1","h2"], ["a","b"]]},
    {"type": "sources", "items": ["citation 1", "citation 2"]},
    {"type": "page_break"}
  ]
}
"""
import argparse
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

sys.path.insert(0, str(Path(__file__).parent))
from scriptfmt import add_text, detect, set_paragraph_rtl  # noqa: E402

ACCENT = "7A4B1E"
MUTED = "6B6457"
NOTE = "4A6B8A"
SIZE = {"ar": 16, "ml": 12, "latin": 12}


def para(doc_or_cell, text, *, script=None, size=None, bold=False, italic=False,
         color=None, align=None, fonts=None, space_after=6, shade=None, border=None):
    p = doc_or_cell.add_paragraph()
    script = script or detect(text)
    rtl = script == "ar"
    set_paragraph_rtl(p, rtl)
    if align is None:
        # In an RTL (bidi) paragraph, LEFT means visual right in Word.
        align = WD_ALIGN_PARAGRAPH.LEFT if rtl else WD_ALIGN_PARAGRAPH.LEFT
    p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    add_text(p, text, fonts=fonts, size_pt=size or SIZE[script], bold=bold,
             italic=italic, color=color)
    if shade:
        _shade(p, shade)
    if border:
        _side_border(p, border, rtl)
    return p


def _shade(p, fill):
    ppr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)
    ppr.append(shd)


def _side_border(p, color, rtl):
    ppr = p._p.get_or_add_pPr()
    bdr = OxmlElement("w:pBdr")
    side = OxmlElement("w:right" if rtl else "w:left")
    for k, v in (("w:val", "single"), ("w:sz", "24"), ("w:space", "8"), ("w:color", color)):
        side.set(qn(k), v)
    bdr.append(side)
    ppr.append(bdr)


def heading(doc, text, level, fonts):
    p = doc.add_heading(level=level)
    script = detect(text)
    set_paragraph_rtl(p, script == "ar")
    add_text(p, text, fonts=fonts, size_pt={0: 24, 1: 18, 2: 15}.get(level, 13),
             bold=True, color=ACCENT)
    return p


def pair(target, blk, spec, fonts, kind):
    """Arabic source text + Malayalam translation + citation (+ editor footnote)."""
    label = spec.get("ml_label", "പരിഭാഷ")
    ar_text = blk.get("ar", "")
    if kind == "ayah" and ar_text:
        ar_text = f"﴿{ar_text}﴾"
    if kind == "hadith" and blk.get("isnad"):
        ar_text = f"{blk['isnad']} «{ar_text}»"

    if spec.get("layout") == "side-by-side" and blk.get("ml"):
        tbl = target.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.style = "Table Grid"
        ml_cell, ar_cell = tbl.rows[0].cells  # Malayalam left, Arabic right
        ml_cell.paragraphs[0].text = ""
        ar_cell.paragraphs[0].text = ""
        _fill_cell(ar_cell, ar_text, fonts, align=WD_ALIGN_PARAGRAPH.CENTER if kind == "ayah" else None)
        _fill_cell(ml_cell, blk["ml"], fonts)
    else:
        para(target, ar_text, script="ar", fonts=fonts, shade="FAF6EF" if kind != "ayah" else None,
             border=ACCENT if kind != "ayah" else None,
             align=WD_ALIGN_PARAGRAPH.CENTER if kind == "ayah" else None, space_after=2)
        if blk.get("ml"):
            p = target.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            add_text(p, f"{label}: ", fonts=fonts, size_pt=11, bold=True, color=NOTE)
            add_text(p, blk["ml"], fonts=fonts, size_pt=12)
    if blk.get("cite"):
        c = para(target, blk["cite"], size=10, color=MUTED, fonts=fonts, space_after=2)
        c.paragraph_format.space_before = Pt(4)
    if blk.get("foot"):
        p = para(target, "", script=detect(blk["foot"]), fonts=fonts, space_after=8)
        add_text(p, "حاشية المحقق: ", fonts=fonts, size_pt=10, bold=True, color=MUTED)
        add_text(p, blk["foot"], fonts=fonts, size_pt=10, color=MUTED)
    target.add_paragraph().paragraph_format.space_after = Pt(4)


def _fill_cell(cell, text, fonts, align=None):
    p = cell.paragraphs[0]
    script = detect(text)
    set_paragraph_rtl(p, script == "ar")
    if align is not None:
        p.alignment = align
    add_text(p, text, fonts=fonts, size_pt=SIZE[script])


def build(spec, out, fonts):
    doc = Document()
    sec = doc.sections[0]
    # Default body font
    st = doc.styles["Normal"]
    st.font.name = fonts.get("latin", "Calibri")
    st.font.size = Pt(12)

    if spec.get("title"):
        p = para(doc, spec["title"], size=24, bold=True, color=ACCENT,
                 align=WD_ALIGN_PARAGRAPH.CENTER, fonts=fonts, space_after=2)
        if spec.get("subtitle"):
            para(doc, spec["subtitle"], size=13, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER,
                 fonts=fonts, space_after=14)

    for blk in spec["blocks"]:
        t = blk["type"]
        if t == "heading":
            heading(doc, blk["text"], blk.get("level", 1), fonts)
        elif t == "para":
            para(doc, blk["text"], fonts=fonts)
        elif t in ("ayah", "quote", "hadith"):
            pair(doc, blk, spec, fonts, t)
        elif t == "note":
            script = detect(blk["text"])
            p = para(doc, "", script=script, fonts=fonts, shade="EEF3F7", border=NOTE)
            lbl = {"ar": "تعليق: ", "ml": "കുറിപ്പ്: "}.get(script, "Comment: ")
            add_text(p, lbl, fonts=fonts, size_pt=SIZE[script] - 1, bold=True, color=NOTE)
            add_text(p, blk["text"], fonts=fonts, size_pt=SIZE[script] - 1)
        elif t == "table":
            rows = blk["rows"]
            tbl = doc.add_table(rows=len(rows), cols=max(len(r) for r in rows))
            tbl.style = "Table Grid"
            for i, row in enumerate(rows):
                for j, val in enumerate(row):
                    c = tbl.cell(i, j)
                    c.paragraphs[0].text = ""
                    _fill_cell(c, str(val), fonts)
                    if i == 0:
                        for r in c.paragraphs[0].runs:
                            r.bold = True
            doc.add_paragraph()
        elif t == "sources":
            for i, item in enumerate(blk["items"], 1):
                para(doc, f"{i}. {item}", size=11, fonts=fonts, space_after=3)
        elif t == "page_break":
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        else:
            raise SystemExit(f"Unknown block type: {t}")

    # Mark the document's complex-script language so Word's proofing is right
    doc.core_properties.language = "ar-SA"
    doc.save(out)
    print(f"Word file written: {Path(out).resolve()}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--spec", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--arabic-font")
    ap.add_argument("--malayalam-font")
    a = ap.parse_args()
    fonts = {}
    if a.arabic_font:
        fonts["ar"] = a.arabic_font
    if a.malayalam_font:
        fonts["ml"] = a.malayalam_font
    spec = json.loads(Path(a.spec).read_text(encoding="utf-8"))
    build(spec, a.out, fonts)


if __name__ == "__main__":
    main()

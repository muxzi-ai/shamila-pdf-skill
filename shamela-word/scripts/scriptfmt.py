"""Shared helpers: detect Arabic / Malayalam / Latin text and give Word runs and
paragraphs the right fonts, language tags and direction for that script."""

import re
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

DEFAULT_FONTS = {
    # Fonts that ship with Windows/Office. Override with --arabic-font / --malayalam-font.
    "ar": "Traditional Arabic",
    "ml": "Nirmala UI",
    "latin": "Calibri",
}

AR_RE = re.compile(r"[؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿]")
ML_RE = re.compile(r"[ഀ-ൿ]")
# A "segment" = maximal run of one script; neutral chars (spaces, digits, punctuation)
# stick to the segment they are in.
_SEG_RE = re.compile(
    r"([؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿][^ഀ-ൿA-Za-z]*)"
    r"|([ഀ-ൿ‌‍][^؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿A-Za-z]*)"
    r"|([^؀-ۿݐ-ݿࢠ-ࣿﭐ-﷿ﹰ-﻿ഀ-ൿ]+)"
)


def detect(text):
    """'ar' if Arabic letters dominate, 'ml' if Malayalam, else 'latin'."""
    a, m = len(AR_RE.findall(text)), len(ML_RE.findall(text))
    if a == 0 and m == 0:
        return "latin"
    return "ar" if a >= m else "ml"


def segments(text):
    """Split mixed text into [(script, chunk), ...]."""
    out = []
    for m in _SEG_RE.finditer(text):
        chunk = m.group(0)
        script = "ar" if m.group(1) else "ml" if m.group(2) else "latin"
        if out and out[-1][0] == script:
            out[-1] = (script, out[-1][1] + chunk)
        else:
            out.append((script, chunk))
    return out


def _get_or_add(parent, tag, first=False):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        if first:
            parent.insert(0, el)
        else:
            parent.append(el)
    return el


def style_rpr(rpr, script, fonts=None, size_pt=None):
    """Apply script-appropriate font, language and direction to a <w:rPr>."""
    fonts = {**DEFAULT_FONTS, **(fonts or {})}
    f = fonts[script] if script in ("ar", "ml") else None
    rfonts = _get_or_add(rpr, "w:rFonts", first=True)
    if f:
        # Complex scripts (Arabic AND Malayalam) are drawn with the w:cs font;
        # set all slots so Word never falls back to a font without the glyphs.
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rfonts.set(qn(attr), f)
        for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            rfonts.attrib.pop(qn(attr), None)
    lang = _get_or_add(rpr, "w:lang")
    if script == "ar":
        lang.set(qn("w:bidi"), "ar-SA")
        _get_or_add(rpr, "w:rtl")
    else:
        rtl = rpr.find(qn("w:rtl"))
        if rtl is not None:
            rpr.remove(rtl)
        if script == "ml":
            lang.set(qn("w:val"), "ml-IN")
    if script in ("ar", "ml"):
        _get_or_add(rpr, "w:cs")  # treat as complex script
        if size_pt:
            sz = _get_or_add(rpr, "w:szCs")
            sz.set(qn("w:val"), str(int(size_pt * 2)))
    if size_pt:
        sz = _get_or_add(rpr, "w:sz")
        sz.set(qn("w:val"), str(int(size_pt * 2)))
    _reorder_rpr(rpr)
    return rpr


# Word is strict about child order inside rPr; keep the common ones in schema order.
_RPR_ORDER = ["w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps",
              "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint",
              "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing",
              "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect",
              "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang",
              "w:eastAsianLayout", "w:specVanish", "w:oMath"]


def _reorder_rpr(rpr):
    rank = {qn(t): i for i, t in enumerate(_RPR_ORDER)}
    kids = list(rpr)
    kids.sort(key=lambda e: rank.get(e.tag, len(rank)))
    for k in kids:
        rpr.remove(k)
    for k in kids:
        rpr.append(k)


def style_run(run, script, fonts=None, size_pt=None):
    return style_rpr(run._r.get_or_add_rPr(), script, fonts, size_pt)


def set_paragraph_rtl(paragraph, rtl=True):
    ppr = paragraph._p.get_or_add_pPr()
    bidi = ppr.find(qn("w:bidi"))
    if rtl and bidi is None:
        bidi = OxmlElement("w:bidi")
        # bidi must come early in pPr (after pStyle/keepNext/... ) – insert after pStyle if any
        anchor = ppr.find(qn("w:pStyle"))
        if anchor is not None:
            anchor.addnext(bidi)
        else:
            ppr.insert(0, bidi)
    elif not rtl and bidi is not None:
        ppr.remove(bidi)


def add_text(paragraph, text, fonts=None, size_pt=None, bold=False, italic=False, color=None):
    """Append text to a paragraph, one run per script segment, each styled correctly."""
    from docx.shared import RGBColor
    runs = []
    for script, chunk in segments(text):
        r = paragraph.add_run(chunk)
        r.bold = bold or None
        r.italic = italic or None
        if color:
            r.font.color.rgb = RGBColor.from_string(color)
        rpr = style_run(r, script, fonts, size_pt)
        if bold:
            _get_or_add(rpr, "w:bCs")
        if italic:
            _get_or_add(rpr, "w:iCs")
        _reorder_rpr(rpr)
        runs.append(r)
    return runs

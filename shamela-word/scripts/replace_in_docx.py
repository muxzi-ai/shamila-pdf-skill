#!/usr/bin/env python3
"""Change words/phrases inside an existing Word (.docx) file, keeping its formatting.

Works across Word's split runs, in body text, tables, headers, footers, footnotes and
endnotes. Replacement text that is Arabic or Malayalam gets the right font, language
and direction automatically. Optionally records every change as a Word tracked change
so the user can Accept/Reject each one in Word.

Usage:
  # 1) Look at the document first (numbered paragraphs, location shown)
  python3 replace_in_docx.py --in input.docx --dump [--grep "word"]

  # 2) Apply a replacement map
  python3 replace_in_docx.py --in input.docx --out output.docx --map map.json [--track]
         [--arabic-font "Traditional Arabic"] [--malayalam-font "Nirmala UI"]
         [--author "Claude"] [--dry-run]

map.json is a list (applied in order):
[
  {"find": "الصلاة", "replace": "നമസ്കാരം (الصلاة)",
   "whole_word": true,          # default true: don't touch "الصلاةُ" inside other words
   "ignore_tashkeel": true,     # default true: match with or without Arabic diacritics
   "match_case": false,         # Latin only
   "regex": false,              # treat find as a Python regex
   "only_in": ["body", "table", "header", "footer", "footnote", "endnote"],  # optional
   "max": 0                     # 0 = all occurrences
  }
]
A plain {"old": "new", ...} object is also accepted (defaults apply).
"""
import argparse
import copy
import datetime as dt
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from lxml import etree

sys.path.insert(0, str(Path(__file__).parent))
from scriptfmt import detect, segments, style_rpr  # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TASHKEEL = "ؐ-ًؚ-ٰٟۖ-ۭـ"  # harakat + tatweel
WORDCH = r"\w؀-ۿݐ-ݿࢠ-ࣿഀ-ൿ‌‍"


# ---------------------------------------------------------------- locating text
def iter_parts(doc):
    """Yield (kind, root_element, save_fn) for every part that holds paragraphs."""
    seen = set()
    yield "body", doc.element.body, None
    for part in doc.part.package.iter_parts():
        name = str(part.partname)
        if name in seen:
            continue
        seen.add(name)
        kind = None
        for k in ("header", "footer", "footnotes", "endnotes"):
            if f"/word/{k}" in name:
                kind = {"footnotes": "footnote", "endnotes": "endnote"}.get(k, k)
        if not kind:
            continue
        if hasattr(part, "_element"):
            yield kind, part._element, None
        else:  # generic Part: parse blob, write back afterwards
            root = etree.fromstring(part.blob)

            def save(r=root, p=part):
                p._blob = etree.tostring(r, xml_declaration=True, encoding="UTF-8", standalone=True)

            yield kind, root, save


def paragraphs(doc):
    for kind, root, save in iter_parts(doc):
        for p in root.iter(qn("w:p")):
            k = kind
            if kind == "body" and any(a.tag == qn("w:tbl") for a in p.iterancestors()):
                k = "table"
            yield k, p, save


def _in_deleted(el):
    return any(a.tag in (qn("w:del"), qn("w:moveFrom")) for a in el.iterancestors())


def text_map(p):
    """Return (text, pieces) where pieces = [(start, end, run, child)] for each
    text-bearing child of each live run in the paragraph."""
    pieces, buf, pos = [], [], 0
    for r in p.iter(qn("w:r")):
        if _in_deleted(r):
            continue
        for child in r:
            if child.tag == qn("w:t"):
                s = child.text or ""
            elif child.tag == qn("w:tab"):
                s = "\t"
            elif child.tag in (qn("w:br"), qn("w:cr")):
                s = "\n"
            else:
                continue
            pieces.append((pos, pos + len(s), r, child))
            buf.append(s)
            pos += len(s)
    return "".join(buf), pieces


# ---------------------------------------------------------------- run surgery
def _new_run_like(r):
    nr = etree.Element(qn("w:r"))
    rpr = r.find(qn("w:rPr"))
    if rpr is not None:
        nr.append(copy.deepcopy(rpr))
    return nr


def _make_t(text, tag="w:t"):
    t = etree.Element(qn(tag))
    t.text = text
    if text != text.strip() or "  " in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return t


def split_run(r, child, offset):
    """Split run r so that the first `offset` chars of `child` (a w:t) stay in r and the
    rest (plus every later child) move to a new run placed right after r."""
    nr = _new_run_like(r)
    kids = [c for c in r if c.tag != qn("w:rPr")]
    idx = kids.index(child)
    if child.tag == qn("w:t"):
        full = child.text or ""
        head, tail = full[:offset], full[offset:]
        child.text = head
        if head != head.strip():
            child.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if tail:
            nr.append(_make_t(tail))
        move = kids[idx + 1:]
    else:  # tab/br: offset is 0 (before) or 1 (after)
        move = kids[idx:] if offset == 0 else kids[idx + 1:]
    for c in move:
        r.remove(c)
        nr.append(c)
    r.addnext(nr)
    return nr


def isolate(p, start, end):
    """Make the chars [start, end) of paragraph p occupy whole runs; return those runs."""
    for boundary in (end, start):  # split at end first so start offsets stay valid
        _, pieces = text_map(p)
        for s, e, r, child in pieces:
            if s < boundary < e:
                split_run(r, child, boundary - s)
                break
            if boundary == s and child is not [c for c in r if c.tag != qn("w:rPr")][0]:
                split_run(r, child, 0)
                break
    _, pieces = text_map(p)
    runs = []
    for s, e, r, child in pieces:
        if s >= start and e <= end and e > s and r not in runs:
            runs.append(r)
    return runs


# ---------------------------------------------------------------- matching
def build_pattern(rule):
    find = rule["find"]
    if rule.get("regex"):
        pat = find
    else:
        if rule.get("ignore_tashkeel", True) and detect(find) == "ar":
            bare = re.sub(f"[{TASHKEEL}]", "", find)
            pat = f"[{TASHKEEL}]*".join(re.escape(c) for c in bare) + f"[{TASHKEEL}]*"
        else:
            pat = re.escape(find)
        if rule.get("whole_word", True):
            pat = f"(?<![{WORDCH}]){pat}(?![{WORDCH}])"
    flags = 0 if rule.get("match_case", False) else re.IGNORECASE
    return re.compile(pat, flags)


_rev_id = [9000]


def _replacement_runs(template, text, old_script, fonts, force):
    """One run per script segment, copying the replaced text's formatting; Arabic and
    Malayalam segments get their own font/lang/direction when they differ from what
    was there (or always, if the rule sets "restyle": true)."""
    segs = segments(text) or [("latin", text)]
    out = []
    for script, chunk in segs:
        nr = _new_run_like(template)
        nr.append(_make_t(chunk))
        if force or (script in ("ar", "ml") and (script != old_script or len(segs) > 1)):
            rpr = nr.find(qn("w:rPr"))
            if rpr is None:
                rpr = etree.Element(qn("w:rPr"))
                nr.insert(0, rpr)
            style_rpr(rpr, script, fonts)
        out.append(nr)
    return out


def apply_rule(p, rule, pattern, track, author, fonts, date):
    replace = rule["replace"]
    count, pos = 0, 0
    limit = rule.get("max", 0) or 0
    while True:
        text, _ = text_map(p)
        m = pattern.search(text, pos)
        if not m or m.end() == m.start():
            break
        new_text = m.expand(replace) if rule.get("regex") else replace
        runs = isolate(p, m.start(), m.end())
        if not runs:
            break
        first = runs[0]
        new_runs = _replacement_runs(first, new_text, detect(m.group(0)), fonts, rule.get("restyle"))
        if track:
            _rev_id[0] += 1
            d = etree.Element(qn("w:del"))
            d.set(qn("w:id"), str(_rev_id[0]))
            d.set(qn("w:author"), author)
            d.set(qn("w:date"), date)
            first.addprevious(d)
            for r in runs:
                for t in r.findall(qn("w:t")):
                    t.tag = qn("w:delText")
                d.append(r)  # moves the run inside <w:del>
            _rev_id[0] += 1
            ins = etree.Element(qn("w:ins"))
            ins.set(qn("w:id"), str(_rev_id[0]))
            ins.set(qn("w:author"), author)
            ins.set(qn("w:date"), date)
            for nr in new_runs:
                ins.append(nr)
            d.addnext(ins)
        else:
            for nr in new_runs:
                first.addprevious(nr)
            for r in runs:
                r.getparent().remove(r)
        count += 1
        pos = m.start() + len(new_text)
        if limit and count >= limit:
            break
    return count


# ---------------------------------------------------------------- CLI
def load_rules(path):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    if isinstance(data, dict):
        data = [{"find": k, "replace": v} for k, v in data.items()]
    return data


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--in", dest="inp", required=True)
    ap.add_argument("--out")
    ap.add_argument("--map")
    ap.add_argument("--dump", action="store_true", help="print numbered paragraphs and exit")
    ap.add_argument("--grep", help="with --dump: only paragraphs containing this (tashkeel-insensitive)")
    ap.add_argument("--track", action="store_true", help="record changes as Word tracked changes")
    ap.add_argument("--author", default="Claude")
    ap.add_argument("--dry-run", action="store_true", help="count matches, write nothing")
    ap.add_argument("--arabic-font")
    ap.add_argument("--malayalam-font")
    a = ap.parse_args()

    doc = Document(a.inp)

    if a.dump:
        g = build_pattern({"find": a.grep, "whole_word": False}) if a.grep else None
        for i, (kind, p, _) in enumerate(paragraphs(doc)):
            text, _ = text_map(p)
            if text.strip() and (not g or g.search(text)):
                print(f"[{i} {kind}] {text}")
        return

    if not (a.map and (a.out or a.dry_run)):
        ap.error("--map and --out (or --dry-run) are required unless --dump")

    fonts = {}
    if a.arabic_font:
        fonts["ar"] = a.arabic_font
    if a.malayalam_font:
        fonts["ml"] = a.malayalam_font
    date = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    rules = load_rules(a.map)
    savers = set()
    report = []
    for rule in rules:
        pat = build_pattern(rule)
        only = set(rule.get("only_in") or [])
        n = 0
        for kind, p, save in paragraphs(doc):
            if only and kind not in only:
                continue
            if a.dry_run:
                n += len(pat.findall(text_map(p)[0]))
                continue
            c = apply_rule(p, rule, pat, a.track, a.author, fonts, date)
            if c and save:
                savers.add(save)
            n += c
        report.append((rule["find"], rule["replace"], n))

    for find, rep, n in report:
        print(f"{n:>4} × {find!r} → {rep!r}")
    total = sum(n for *_, n in report)
    print(f"Total: {total} change(s){' (dry run)' if a.dry_run else ''}")
    if a.dry_run:
        return
    for s in savers:
        s()
    doc.save(a.out)
    print(f"Word file written: {Path(a.out).resolve()}"
          + ("  — changes are tracked (Review → Accept/Reject in Word)" if a.track else ""))


if __name__ == "__main__":
    main()

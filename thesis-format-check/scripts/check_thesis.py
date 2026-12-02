#!/usr/bin/env python3
"""Read-only thesis/dissertation format check for a Word .docx.

Reports margins, page size, body font size, line spacing, heading styles, the table of contents,
page numbers (roman front matter), tracked changes, comments and runs of empty paragraphs,
measured against a university preset or numbers you pass. It never writes to the document.

    python check_thesis.py thesis.docx --preset tor
    python check_thesis.py thesis.docx --left 1.5 --top 1 --right 1 --bottom 1 --min-pt 12 --spacing 2 --roman
    python check_thesis.py --list-presets

Requires: python-docx (pip install python-docx)
"""
import argparse
import json
import os
import re
import sys
from collections import Counter

try:
    from docx import Document
    from docx.shared import Length
except ImportError:  # pragma: no cover
    sys.exit("python-docx is required: pip install python-docx")

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
HERE = os.path.dirname(os.path.abspath(__file__))
PRESETS = os.path.join(HERE, "..", "presets.json")
FIX_URL = "https://aismartprompts.com/thesis-formatter/?src=github"
CHECKER_URL = "https://aismartprompts.com/thesis-formatter/free-thesis-format-checker.html?src=github"
SKIP_STYLE = re.compile(r"heading|title|caption|toc|table of|footnote|endnote|header|footer|quote|bibliograph|reference|list of", re.I)


# ---------- style resolution (direct formatting -> paragraph style chain -> document defaults) ----------

def doc_defaults(doc):
    """Default font size (pt) and line spacing (multiple) from styles.xml docDefaults."""
    size, line = 10.0, 1.0
    root = doc.styles.element
    sz = root.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}sz")
    if sz is not None and sz.get(f"{W}val"):
        size = int(sz.get(f"{W}val")) / 2.0
    sp = root.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr/{W}spacing")
    if sp is not None and sp.get(f"{W}line") and sp.get(f"{W}lineRule", "auto") == "auto":
        line = int(sp.get(f"{W}line")) / 240.0
    return size, line


def style_chain(style):
    seen = 0
    while style is not None and seen < 20:
        yield style
        style = style.base_style
        seen += 1


def para_font_size(par, default_size):
    for st in style_chain(par.style):
        if st.font is not None and st.font.size is not None:
            return st.font.size.pt
    return default_size


def run_font_size(run, par_size):
    if run.font.size is not None:
        return run.font.size.pt
    if run.style is not None and run.style.font is not None and run.style.font.size is not None:
        return run.style.font.size.pt
    return par_size


def para_line_spacing(par, default_line):
    """Returns (multiple or None, exact_points or None)."""
    candidates = [par.paragraph_format] + [st.paragraph_format for st in style_chain(par.style)]
    for pf in candidates:
        ls = pf.line_spacing
        if ls is None:
            continue
        if isinstance(ls, Length):
            return None, ls.pt
        return float(ls), None
    return default_line, None


def para_font_name(par):
    for r in par.runs:
        if r.font.name:
            return r.font.name
    for st in style_chain(par.style):
        if st.font is not None and st.font.name:
            return st.font.name
    return None


# ---------- checks ----------

def to_unit(length, unit):
    return round(length.mm, 1) if unit == "mm" else round(length.inches, 2)


def check(path, rules):
    doc = Document(path)
    out = []  # (status, title, detail)
    unit = rules.get("unit", "in")
    u = "mm" if unit == "mm" else "in"

    # margins and page size, every section
    mins = rules.get("margins") or {}
    bad, sizes = [], set()
    for i, s in enumerate(doc.sections, 1):
        for side in ("left", "right", "top", "bottom"):
            need = mins.get(side)
            if need is None:
                continue
            have = to_unit(getattr(s, side + "_margin"), unit)
            if have + (0.5 if unit == "mm" else 0.01) < need:
                bad.append("section %d %s %s %s (needs at least %s)" % (i, side, have, u, need))
        if s.gutter and s.gutter.inches > 0.01:
            bad.append("section %d has a gutter of %s %s, which adds to the left margin when printed" % (i, to_unit(s.gutter, unit), u))
        sizes.add((round(s.page_width.inches, 2), round(s.page_height.inches, 2)))
    if mins:
        if bad:
            out.append(("fail", "Margins below your rules", "; ".join(bad[:8]) + ("; ..." if len(bad) > 8 else "")))
        else:
            out.append(("pass", "Margins meet your rules in all %d section(s)" % len(doc.sections), ""))
    want = (rules.get("size") or "").lower()
    if want:
        target = (8.5, 11.0) if want == "letter" else (8.27, 11.69)
        off = [sz for sz in sizes if abs(min(sz) - target[0]) > 0.05 or abs(max(sz) - target[1]) > 0.05]
        out.append(("fail" if off else "pass", "Page size " + ("is not " + want.upper() if off else "is " + want.upper()),
                    ", ".join("%s x %s in" % sz for sz in sorted(sizes)) if off else ""))

    # body text: size, font, spacing (weighted by characters)
    def_size, def_line = doc_defaults(doc)
    sizes_w, fonts_w, spacing_w = Counter(), Counter(), Counter()
    exact = 0
    fake_heads = 0
    empty_run, empty_runs = 0, 0
    for p in doc.paragraphs:
        sname = p.style.name if p.style is not None else ""
        txt = p.text.strip()
        if not txt:
            empty_run += 1
            continue
        if empty_run >= 3:
            empty_runs += 1
        empty_run = 0
        if SKIP_STYLE.search(sname):
            continue
        n = len(txt)
        if n < 80 and p.runs and all(r.bold for r in p.runs if r.text.strip()) and not txt.endswith("."):
            fake_heads += 1
        psize = para_font_size(p, def_size)
        for r in p.runs:
            if r.text.strip():
                sizes_w[run_font_size(r, psize)] += len(r.text)
        fn = para_font_name(p)
        if fn:
            fonts_w[fn] += n
        mult, pts = para_line_spacing(p, def_line)
        if pts is not None:
            exact += n
            mult = round(pts / (psize * 1.15), 2)  # rough multiple for reporting
        spacing_w[round(mult, 2)] += n
    total = sum(sizes_w.values()) or 1
    min_pt = rules.get("min_pt") or 0
    if sizes_w:
        body = sizes_w.most_common(1)[0][0]
        small = {k: v for k, v in sizes_w.items() if k + 0.01 < min_pt and v / total >= 0.05}
        if min_pt and body + 0.01 < min_pt:
            out.append(("fail", "Body text is %s pt" % body, "Your rules need at least %s pt. Change it once in the Normal style." % min_pt))
        elif small:
            out.append(("warn", "Some body text is smaller than %s pt" % min_pt,
                        ", ".join("%s pt (%d%%)" % (k, round(v * 100 / total)) for k, v in sorted(small.items()))))
        else:
            out.append(("pass", "Body text size: %s pt" % body, ""))
    if len(fonts_w) > 1:
        top = fonts_w.most_common(3)
        tot = sum(fonts_w.values())
        if top[1][1] / tot > 0.1:
            out.append(("warn", "More than one font in the body text", ", ".join("%s %d%%" % (f, round(c * 100 / tot)) for f, c in top)))
    min_sp = rules.get("spacing") or 0
    if spacing_w:
        stot = sum(spacing_w.values())
        main = spacing_w.most_common(1)[0][0]
        under = sum(v for k, v in spacing_w.items() if k + 0.05 < min_sp)
        if min_sp and under / stot > 0.1:
            out.append(("fail", "%d%% of body text is spaced tighter than %s" % (round(under * 100 / stot), min_sp),
                        "Measured: " + ", ".join("%s %d%%" % (k, round(v * 100 / stot)) for k, v in spacing_w.most_common(3))))
        elif len(spacing_w) > 1 and spacing_w.most_common(1)[0][1] / stot < 0.9:
            out.append(("warn", "Line spacing is not the same in all body text",
                        "Measured: " + ", ".join("%s %d%%" % (k, round(v * 100 / stot)) for k, v in spacing_w.most_common(3))))
        else:
            out.append(("pass", "Body line spacing: %s" % main, ""))
        if exact / stot > 0.2:
            out.append(("warn", "Line spacing is set as an exact point value in much of the text",
                        "Lines with superscripts or equations can be cut off; a multiple (single, 1.5, double) is safer."))

    # headings
    heads = Counter(p.style.name for p in doc.paragraphs if p.style is not None and re.match(r"heading \d", p.style.name, re.I) and p.text.strip())
    if not heads:
        out.append(("fail", "No Heading styles used",
                    "Chapter and section titles need Heading 1, 2, 3 styles: the automatic table of contents and screen readers depend on them."))
    else:
        out.append(("pass", "Heading styles used: " + ", ".join("%s x%d" % kv for kv in sorted(heads.items())), ""))
        if fake_heads >= 3:
            out.append(("warn", "%d short bold lines look like headings but use a body style" % fake_heads,
                        "Give them a Heading style so they appear in the table of contents."))

    # fields: table of contents and page numbers
    body_xml = doc.element.body.xml
    has_toc = bool(re.search(r"instrText[^>]*>\s*TOC\b|w:instr=\"\s*TOC\b", body_xml))
    out.append(("pass" if has_toc else "warn", "Automatic table of contents " + ("found" if has_toc else "not found"),
                "" if has_toc else "A typed contents page goes stale; insert one from References > Table of Contents."))
    page_field, roman = False, False
    for s in doc.sections:
        for part in (s.footer, s.header, s.first_page_footer, s.first_page_header):
            try:
                x = part._element.xml
            except Exception:
                continue
            if re.search(r"instrText[^>]*>\s*PAGE\b|w:instr=\"\s*PAGE\b", x):
                page_field = True
        pg = s._sectPr.find(f"{W}pgNumType")
        if pg is not None and (pg.get(f"{W}fmt") or "").lower() in ("lowerroman", "upperroman"):
            roman = True
    out.append(("pass" if page_field else "fail", "Page numbers " + ("found in headers/footers" if page_field else "not found"),
                "" if page_field else "Insert > Page Number, in every section's footer or header."))
    if rules.get("roman"):
        out.append(("pass" if roman else "warn", "Roman numerals in the front matter " + ("found" if roman else "not found"),
                    "" if roman else "Your rules number the front matter i, ii, iii: put a section break after it and set that section's number format."))

    # review leftovers
    ins = len(doc.element.body.findall(f".//{W}ins")) + len(doc.element.body.findall(f".//{W}del"))
    if ins:
        out.append(("fail", "%d tracked change(s) still in the document" % ins, "Review > Accept All Changes, then turn Track Changes off."))
    has_comments = any("comments" in rel.reltype for rel in doc.part.rels.values())
    if has_comments:
        out.append(("warn", "The document carries a comments part", "Delete all comments before you submit (Review > Delete > Delete All Comments)."))
    if empty_runs:
        out.append(("warn", "%d place(s) with 3 or more empty paragraphs in a row" % empty_runs,
                    "Empty lines used for spacing shift when anything changes; use Page Break or paragraph spacing instead."))
    return out


def load_presets():
    with open(PRESETS, encoding="utf-8") as f:
        return {p["key"]: p for p in json.load(f)}


def main():
    ap = argparse.ArgumentParser(description="Read-only thesis format check for a .docx")
    ap.add_argument("docx", nargs="?")
    ap.add_argument("--preset", help="university key, see --list-presets")
    ap.add_argument("--list-presets", action="store_true")
    ap.add_argument("--unit", choices=["in", "mm"], default="in")
    for side in ("left", "right", "top", "bottom"):
        ap.add_argument("--" + side, type=float)
    ap.add_argument("--min-pt", type=float)
    ap.add_argument("--spacing", type=float, help="minimum line spacing multiple, e.g. 1.5 or 2")
    ap.add_argument("--size", choices=["letter", "a4"])
    ap.add_argument("--roman", action="store_true", help="front matter numbered i, ii, iii")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()

    if a.list_presets:
        for k, p in sorted(load_presets().items()):
            print("%-10s %s" % (k, p["university"]))
        return
    if not a.docx:
        ap.error("give the path to a .docx")

    rules = {"unit": a.unit, "margins": {}, "min_pt": a.min_pt, "spacing": a.spacing, "size": a.size, "roman": a.roman}
    source = "your numbers"
    if a.preset:
        p = load_presets().get(a.preset)
        if not p:
            sys.exit("unknown preset %r; run --list-presets" % a.preset)
        rules = {"unit": p["unit"], "margins": p["margins"], "min_pt": p.get("min_pt"), "spacing": p.get("spacing"),
                 "size": p.get("size"), "roman": p.get("roman")}
        source = "%s (summary of %s; the official manual is the authority)" % (p["university"], p["source_url"])
    for side in ("left", "right", "top", "bottom"):
        if getattr(a, side) is not None:
            rules["margins"][side] = getattr(a, side)

    res = check(a.docx, rules)
    if a.json:
        print(json.dumps({"rules": source, "results": [{"status": s, "title": t, "detail": d} for s, t, d in res]}, indent=1))
        return
    icon = {"pass": "PASS", "warn": "WARN", "fail": "FAIL"}
    print("# Thesis format check: %s\nRules: %s\n" % (os.path.basename(a.docx), source))
    for s, t, d in sorted(res, key=lambda x: {"fail": 0, "warn": 1, "pass": 2}[x[0]]):
        print("- **%s** %s%s" % (icon[s], t, (" — " + d) if d else ""))
    print("\nNothing in the document was changed. Free browser version: %s" % CHECKER_URL)
    print("To apply your manual's formatting automatically without changing one word: %s" % FIX_URL)


if __name__ == "__main__":
    main()

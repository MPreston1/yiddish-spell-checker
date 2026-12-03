#!/usr/bin/env python3
"""
Check a Word (.docx) document against a Yiddish word list (e.g. yiddish.uspell.dat).

Produces:
  * a copy of the document with unrecognized words highlighted
      yellow     = word not in the list
      turquoise  = word is in the list only if you ignore vowel points
                   (e.g. you typed א where the list has אַ)
  * a CSV report: word, status, count, suggestions

Usage:
  python3 yiddish_docx_check.py yiddish.uspell.dat mydoc.docx
  python3 yiddish_docx_check.py yiddish.uspell.dat mydoc.docx --ignore-points
  python3 yiddish_docx_check.py yiddish.uspell.dat mydoc.docx --no-suggest

Requires:  pip install python-docx
"""

import argparse
import copy
import csv
import re
import sys
import unicodedata
from collections import Counter, defaultdict

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from docx.text.run import Run

# --------------------------------------------------------------------------
# Normalization and tokenizing
# --------------------------------------------------------------------------

# Hebrew points/marks: niqqud, dagesh, rafe, etc.
POINTS_RE = re.compile("[\u0591-\u05C7]")

# A "word": Hebrew-script letters and points, allowing an internal
# geresh/gershayim/apostrophe/quote between letters (e.g. צ״ק, ס׳).
_LET = "[\u05D0-\u05EA\u05F0-\u05F2\u05B0-\u05C7\uFB1D-\uFB4F]"
WORD_RE = re.compile(f"{_LET}+(?:[\u05F3\u05F4\"'\u2019]{_LET}+)*")


def norm(s: str) -> str:
    """NFC. This also decomposes Hebrew presentation forms (אַ, פֿ, ײַ ...)
    into base letter + combining point, so both ways of typing compare equal."""
    return unicodedata.normalize("NFC", s)


def loose(s: str) -> str:
    """Normalized and with all points removed."""
    return POINTS_RE.sub("", norm(s))


# --------------------------------------------------------------------------
# Word list
# --------------------------------------------------------------------------

class WordList:
    def __init__(self, path):
        self.strict = set()            # normalized, pointed
        self.loose_map = defaultdict(set)  # point-less form -> {pointed forms}
        with open(path, encoding="utf-8-sig") as f:
            for line in f:
                w = line.strip()
                if not w:
                    continue
                # Take the first whitespace-separated field, in case some
                # lines carry extra data.
                w = norm(w.split()[0])
                self.strict.add(w)
                self.loose_map[POINTS_RE.sub("", w)].add(w)
        self._deletes = None

    # -- suggestions ------------------------------------------------------
    def _build_deletes(self):
        d = defaultdict(set)
        for lw in self.loose_map:
            d[lw].add(lw)
            for i in range(len(lw)):
                d[lw[:i] + lw[i + 1:]].add(lw)
        self._deletes = d

    @staticmethod
    def _dl(a, b, maxd=2):
        """Damerau-Levenshtein distance (optimal string alignment)."""
        if abs(len(a) - len(b)) > maxd:
            return maxd + 1
        prev2 = None
        prev = list(range(len(b) + 1))
        for i in range(1, len(a) + 1):
            cur = [i] + [0] * len(b)
            for j in range(1, len(b) + 1):
                cost = 0 if a[i - 1] == b[j - 1] else 1
                cur[j] = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost)
                if (i > 1 and j > 1 and a[i - 1] == b[j - 2]
                        and a[i - 2] == b[j - 1]):
                    cur[j] = min(cur[j], prev2[j - 2] + 1)
            if min(cur) > maxd:
                return maxd + 1
            prev2, prev = prev, cur
        return prev[-1]

    def suggest(self, word, limit=5):
        if self._deletes is None:
            self._build_deletes()
        lw = loose(word)
        keys = {lw} | {lw[:i] + lw[i + 1:] for i in range(len(lw))}
        cands = set()
        for k in keys:
            cands |= self._deletes.get(k, set())
        scored = []
        for c in cands:
            dist = self._dl(lw, c)
            if dist <= 2:
                scored.append((dist, c))
        scored.sort()
        out = []
        for _, c in scored:
            for pointed in sorted(self.loose_map[c]):
                if pointed not in out:
                    out.append(pointed)
            if len(out) >= limit:
                break
        return out[:limit]


# --------------------------------------------------------------------------
# Classification
# --------------------------------------------------------------------------

def classify(word, wl, ignore_points):
    w = norm(word)
    if w in wl.strict:
        return "ok"
    # Trailing/leading apostrophes etc. are already excluded by WORD_RE.
    if POINTS_RE.sub("", w) in wl.loose_map:
        return "ok" if ignore_points else "points"
    return "unknown"


# --------------------------------------------------------------------------
# Document walking and highlighting
# --------------------------------------------------------------------------

def iter_paragraphs(doc):
    """Every paragraph in the body, including those inside tables,
    plus headers and footers."""
    parts = [doc.element.body]
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header,
                   sec.first_page_footer, sec.even_page_header,
                   sec.even_page_footer):
            try:
                parts.append(hf._element)
            except Exception:
                pass
    seen = set()
    for part in parts:
        for p in part.iter(qn("w:p")):
            if id(p) in seen:
                continue
            seen.add(id(p))
            yield Paragraph(p, None)


def paragraph_runs(p):
    return [Run(r, p) for r in
            p._p.xpath("./w:r | ./w:hyperlink/w:r")]


def run_is_splittable(r_el):
    return all(child.tag in (qn("w:rPr"), qn("w:t")) for child in r_el)


def set_run_text(r_el, text):
    for t in r_el.findall(qn("w:t")):
        r_el.remove(t)
    from docx.oxml import OxmlElement
    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r_el.append(t)


def highlight(r_el, color):
    Run(r_el, None).font.highlight_color = color


def process_paragraph(p, wl, ignore_points, counts, status_of):
    runs = paragraph_runs(p)
    if not runs:
        return
    texts = [r.text for r in runs]
    full = "".join(texts)
    if not full.strip():
        return

    # Find flagged spans (start, end, color) in paragraph coordinates.
    spans = []
    for m in WORD_RE.finditer(full):
        word = m.group(0)
        st = classify(word, wl, ignore_points)
        key = norm(word)
        counts[key] += 1
        status_of[key] = st
        if st == "unknown":
            spans.append((m.start(), m.end(), WD_COLOR_INDEX.YELLOW))
        elif st == "points":
            spans.append((m.start(), m.end(), WD_COLOR_INDEX.TURQUOISE))
    if not spans:
        return

    pos = 0
    for run, text in zip(runs, texts):
        rs, re_ = pos, pos + len(text)
        pos = re_
        overlaps = [(max(s, rs), min(e, re_), c) for s, e, c in spans
                    if s < re_ and e > rs]
        if not overlaps:
            continue
        r_el = run._r

        if not run_is_splittable(r_el):
            # Contains tabs/breaks/fields: highlight the whole run.
            highlight(r_el, overlaps[0][2])
            continue

        # Build ordered segments covering the whole run text.
        segs = []
        cur = rs
        for s, e, c in sorted(overlaps):
            if s > cur:
                segs.append((cur, s, None))
            segs.append((s, e, c))
            cur = e
        if cur < re_:
            segs.append((cur, re_, None))

        if len(segs) == 1:
            if segs[0][2] is not None:
                highlight(r_el, segs[0][2])
            continue

        parent = r_el.getparent()
        idx = parent.index(r_el)
        new_els = []
        for s, e, c in segs:
            new_r = copy.deepcopy(r_el)
            set_run_text(new_r, full[s:e])
            if c is not None:
                highlight(new_r, c)
            new_els.append(new_r)
        parent.remove(r_el)
        for k, el in enumerate(new_els):
            parent.insert(idx + k, el)


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("wordlist", help="e.g. yiddish.uspell.dat (UTF-8, one word per line)")
    ap.add_argument("docx", help="Word document to check")
    ap.add_argument("-o", "--output", help="output .docx (default: <name>.checked.docx)")
    ap.add_argument("-r", "--report", help="output .csv (default: <name>.report.csv)")
    ap.add_argument("--ignore-points", action="store_true",
                    help="treat words as correct if they match the list when vowel points are ignored")
    ap.add_argument("--no-suggest", action="store_true",
                    help="skip suggestions (faster)")
    args = ap.parse_args()

    base = args.docx[:-5] if args.docx.lower().endswith(".docx") else args.docx
    out_docx = args.output or base + ".checked.docx"
    out_csv = args.report or base + ".report.csv"

    print("Loading word list...", file=sys.stderr)
    wl = WordList(args.wordlist)
    print(f"  {len(wl.strict):,} words", file=sys.stderr)

    doc = Document(args.docx)
    counts = Counter()
    status_of = {}
    for p in iter_paragraphs(doc):
        process_paragraph(p, wl, args.ignore_points, counts, status_of)
    doc.save(out_docx)

    flagged = [(w, status_of[w], n) for w, n in counts.items()
               if status_of[w] != "ok"]
    flagged.sort(key=lambda x: (-x[2], x[0]))

    with open(out_csv, "w", encoding="utf-8-sig", newline="") as f:
        wr = csv.writer(f)
        wr.writerow(["word", "status", "count", "suggestions"])
        for w, st, n in flagged:
            sugg = "" if args.no_suggest else " | ".join(wl.suggest(w))
            wr.writerow([w, st, n, sugg])

    total = sum(counts.values())
    n_unknown = sum(1 for _, st, _ in flagged if st == "unknown")
    n_points = sum(1 for _, st, _ in flagged if st == "points")
    print(f"\nChecked {total:,} words ({len(counts):,} distinct).")
    print(f"  Not in list:            {n_unknown:,} distinct (yellow)")
    print(f"  Differs only by points: {n_points:,} distinct (turquoise)")
    print(f"\nHighlighted copy: {out_docx}")
    print(f"Report:           {out_csv}")


if __name__ == "__main__":
    main()

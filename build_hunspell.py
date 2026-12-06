#!/usr/bin/env python3
"""Build a hunspell dictionary (yi.dic + yi.aff) from a plain-text Yiddish word list.

Words are written with the ligature letters װ ױ ײ. For every word containing
one or more of them, spelled-out variants (וו, וי, יי) are added too. Variants
carry the flag X, and the .aff marks X as NOSUGGEST, so hunspell accepts the
variants but never offers them as corrections.

Apostrophes: the curly apostrophe (U+2019) and the geresh (U+05F3) are folded to
the plain ASCII apostrophe, both in the word list and in typed text. Contractions
with the clitic prefixes in CLITIC_PREFIXES (ס' and מ') are accepted before any
dictionary word, via hunspell BREAK rules such as "BREAK ^ס'".

The rafe (U+05BF, as in פֿ) is optional when typing: for every word containing one,
a variant without it is added (also flagged X), so both spellings are accepted but
only the rafe form is ever suggested.

Suggestions: the .aff gets a TRY line (letters and points ordered by how often they
occur in the word list) and REP pairs (common confusions, listed in REP_PAIRS).

Usage:  python3 build_hunspell.py [words.txt] [output_basename]
Default: yiddish.sorted.txt -> hunspell/yi.dic and hunspell/yi.aff
"""
import itertools
from collections import Counter
import os
import sys
import unicodedata

SRC = sys.argv[1] if len(sys.argv) > 1 else "yiddish.sorted.txt"
BASE = sys.argv[2] if len(sys.argv) > 2 else "yi"
OUT_DIR = "hunspell"  # subfolder (created if missing) for the output files
os.makedirs(OUT_DIR, exist_ok=True)
OUT = os.path.join(OUT_DIR, BASE)

LIGATURES = {"\u05F0": "וו", "\u05F1": "וי", "\u05F2": "יי"}
RAFE = "\u05BF"  # the rafe, as in פֿ
RAFE_OPTIONAL = True  # also accept words typed without the rafe (variants are never suggested)
MAX_MIXED = 4  # words with more ligatures than this get only all-ligature / all-spelled-out forms
APOSTROPHE_VARIANTS = "\u2019\u05F3"  # curly apostrophe, geresh: treated as a plain '
CLITIC_PREFIXES = ["ס'", "מ'"]  # accepted in front of any dictionary word (ס'איז, מ'קען, ...)

# --- suggestion tuning ---
# REP pairs: (typed, suggested) substrings that are often confused. If replacing one
# with the other turns a misspelling into a listed word, that suggestion is ranked first.
# A "$" at the end of the first string means "at the end of the word".
# This is a starting set: remove pairs that don't match your real mistakes, add your own.
ALEF, PE, PASEKH, KOMETS, DAGESH = "\u05D0", "\u05E4", "\u05B7", "\u05B8", "\u05BC"
YUDYUD = "\u05F2"  # ײ
REP_PAIRS = [
    # pasekh / komets on alef
    (ALEF + PASEKH, ALEF + KOMETS),
    (ALEF + KOMETS, ALEF + PASEKH),
    # tsvey yudn with / without the pasekh
    (YUDYUD, YUDYUD + PASEKH),
    (YUDYUD + PASEKH, YUDYUD),
    # pe with dagesh (p) / rafe (f) / neither
    (PE, PE + DAGESH),
    (PE + DAGESH, PE),
    (PE + DAGESH, PE + RAFE),
    (PE + RAFE, PE + DAGESH),
    # Hebrew-component vs phonetic spelling
    ("\u05D7", "\u05DB"),  # ח -> כ
    ("\u05DB", "\u05D7"),  # כ -> ח
    ("\u05EA", "\u05E1"),  # ת -> ס
    ("\u05E1", "\u05EA"),  # ס -> ת
    # final forms: regular letter at the end of a word -> final form, and back
    ("\u05DB$", "\u05DA"), ("\u05DE$", "\u05DD"), ("\u05E0$", "\u05DF"),
    ("\u05E4$", "\u05E3"), ("\u05E6$", "\u05E5"),
    ("\u05DA", "\u05DB"), ("\u05DD", "\u05DE"), ("\u05DF", "\u05E0"),
    ("\u05E3", "\u05E4"), ("\u05E5", "\u05E6"),
]

# --- read and clean the word list ---
originals = []
seen = set()
with open(SRC, encoding="utf-8-sig") as f:
    for line in f:
        w = unicodedata.normalize("NFC", line.strip())
        for a in APOSTROPHE_VARIANTS:
            w = w.replace(a, "'")
        if len(w.split()) != 1 or w in seen:
            continue
        seen.add(w)
        originals.append(w)


def variants(word):
    """Yield every spelling of word with some or all ligatures spelled out.

    Combining marks after a ligature end up on the second letter of the pair,
    which is right for ײַ -> ייַ (the pasekh belongs on the second yud).
    """
    positions = [i for i, c in enumerate(word) if c in LIGATURES]
    if not positions:
        return
    if len(positions) <= MAX_MIXED:
        choices = itertools.product([False, True], repeat=len(positions))
    else:
        choices = [(False,) * len(positions), (True,) * len(positions)]
    for combo in choices:
        if not any(combo):
            continue  # that's the original
        chars = list(word)
        for pos, expand in zip(positions, combo):
            if expand:
                chars[pos] = LIGATURES[word[pos]]
        yield unicodedata.normalize("NFC", "".join(chars))


# --- build entries ---
def esc(w):
    return w.replace("/", "\\/")


entries = {w: False for w in originals}  # word -> is_variant
for w in originals:
    for v in variants(w):
        if v not in entries:  # a real listed word always wins over a generated variant
            entries[v] = True

if RAFE_OPTIONAL:  # rafe-less spellings of every entry, including the ligature variants
    for w in list(entries):
        v = unicodedata.normalize("NFC", w.replace(RAFE, ""))
        if v != w and v not in entries:
            entries[v] = True

lines = sorted(esc(w) + ("/X" if is_var else "") for w, is_var in entries.items())

with open(OUT + ".dic", "w", encoding="utf-8", newline="\n") as f:
    f.write(f"{len(lines)}\n" + "\n".join(lines) + "\n")

marks = [chr(c) for c in range(0x05B0, 0x05BD)] + ["\u05BF", "\u05C1", "\u05C2"]
wordchars = "".join(marks) + "'" + APOSTROPHE_VARIANTS
with open(OUT + ".aff", "w", encoding="utf-8", newline="\n") as f:
    f.write("SET UTF-8\n")
    f.write("NOSUGGEST X\n")
    # Typed text may contain single-codepoint presentation forms (e.g. U+FB4E פֿ,
    # U+FB2E אַ). The .dic uses NFC (base letter + combining mark), so convert on input.
    iconv = []
    for cp in range(0xFB1D, 0xFB50):
        decomposed = unicodedata.normalize("NFC", chr(cp))
        if decomposed != chr(cp):
            iconv.append(f"ICONV {chr(cp)} {decomposed}")
    # Fold curly apostrophe and geresh to the plain apostrophe used in the .dic.
    for a in APOSTROPHE_VARIANTS:
        iconv.append(f"ICONV {a} '")
    f.write(f"ICONV {len(iconv)}\n" + "\n".join(iconv) + "\n")
    f.write(f"WORDCHARS {wordchars}\n")
    # Break at hyphen and maqaf, and strip a leading clitic (ס'איז -> איז).
    breaks = ["-", "\u05BE"] + ["^" + c for c in CLITIC_PREFIXES]
    f.write(f"BREAK {len(breaks)}\n" + "".join(f"BREAK {b}\n" for b in breaks))

    # TRY: characters hunspell tries when guessing missing or wrong letters, most
    # frequent first (counted over the listed words).
    freq = Counter(
        c for w in originals for c in w
        if unicodedata.category(c) in ("Lo", "Mn")
    )
    f.write("TRY " + "".join(c for c, _ in freq.most_common()) + "\n")

    # REP: common confusions, ranked first when they produce a listed word.
    reps = []
    for a, b in REP_PAIRS:
        a, b = unicodedata.normalize("NFC", a), unicodedata.normalize("NFC", b)
        reps.append(f"REP {a} {b}")
    f.write(f"REP {len(reps)}\n" + "\n".join(reps) + "\n")

n_var = sum(entries.values())
print(f"{len(originals)} listed words + {n_var} generated variants = {len(lines)} entries")
print(f"wrote {OUT}.dic and {OUT}.aff")

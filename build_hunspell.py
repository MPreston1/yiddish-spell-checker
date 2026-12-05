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

Usage:  python3 build_hunspell.py [words.txt] [output_basename]
Default: yiddish.sorted.txt -> hunspell/yi.dic and hunspell/yi.aff
"""
import itertools
import os
import sys
import unicodedata

SRC = sys.argv[1] if len(sys.argv) > 1 else "yiddish.sorted.txt"
BASE = sys.argv[2] if len(sys.argv) > 2 else "yi"
OUT_DIR = "hunspell"  # subfolder (created if missing) for the output files
os.makedirs(OUT_DIR, exist_ok=True)
OUT = os.path.join(OUT_DIR, BASE)

LIGATURES = {"\u05F0": "וו", "\u05F1": "וי", "\u05F2": "יי"}
IGNORE_RAFE = True  # make the rafe (U+05BF, as in פֿ) optional when matching
MAX_MIXED = 4  # words with more ligatures than this get only all-ligature / all-spelled-out forms
APOSTROPHE_VARIANTS = "\u2019\u05F3"  # curly apostrophe, geresh: treated as a plain '
CLITIC_PREFIXES = ["ס'", "מ'"]  # accepted in front of any dictionary word (ס'איז, מ'קען, ...)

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

lines = sorted(esc(w) + ("/X" if is_var else "") for w, is_var in entries.items())

with open(OUT + ".dic", "w", encoding="utf-8", newline="\n") as f:
    f.write(f"{len(lines)}\n" + "\n".join(lines) + "\n")

marks = [chr(c) for c in range(0x05B0, 0x05BD)] + ["\u05BF", "\u05C1", "\u05C2"]
wordchars = "".join(marks) + "'" + APOSTROPHE_VARIANTS
with open(OUT + ".aff", "w", encoding="utf-8", newline="\n") as f:
    f.write("SET UTF-8\n")
    f.write("NOSUGGEST X\n")
    if IGNORE_RAFE:
        f.write("IGNORE \u05BF\n")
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

n_var = sum(entries.values())
print(f"{len(originals)} listed words + {n_var} generated variants = {len(lines)} entries")
print(f"wrote {OUT}.dic and {OUT}.aff")

#!/usr/bin/env python3
"""
Compare a Yiddish word list against the third column of a CSV.

Reports:
  1. Words in the word list that do NOT appear in the CSV's third column
  2. Words in the CSV's third column that do NOT appear in the word list

Usage:
  python3 compare_wordlist.py yiddish.uspell.dat dictionary.csv
  python3 compare_wordlist.py yiddish.uspell.dat dictionary.csv --header --fold
  python3 compare_wordlist.py yiddish.uspell.dat dictionary.csv --out-dir diffs

Options:
  --header      Skip the first CSV row (column headings)
  --column N    1-based CSV column to compare (default: 3)
  --fold        Treat precomposed װ/ײ/ױ and digraphs וו/יי/וי as equal
  --out-dir D   Also write the two difference lists to files in directory D
"""
import argparse
import csv
import sys
import unicodedata
from pathlib import Path

FOLD_MAP = {
    "\u05F0": "\u05D5\u05D5",  # װ -> וו
    "\u05F1": "\u05D5\u05D9",  # ױ -> וי
    "\u05F2": "\u05D9\u05D9",  # ײ -> יי
}


def normalize(word, fold):
    word = unicodedata.normalize("NFC", word.strip())
    if fold:
        for src, dst in FOLD_MAP.items():
            word = word.replace(src, dst)
    return word


def load_wordlist(path, fold):
    words = {}
    with open(path, encoding="utf-8-sig") as f:
        for line in f:
            raw = line.rstrip("\r\n")
            if raw.strip():
                words.setdefault(normalize(raw, fold), raw.strip())
    return words


def load_csv_column(path, col, header, fold):
    words, short_rows, spaced = {}, 0, 0
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.reader(f)
        if header:
            next(reader, None)
        for row in reader:
            if len(row) < col:
                short_rows += 1
                continue
            raw = row[col - 1].strip()
            if not raw:
                continue
            if any(c.isspace() for c in raw):
                spaced += 1
            words.setdefault(normalize(raw, fold), raw)
    return words, short_rows, spaced


def main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("wordlist")
    ap.add_argument("csv_file")
    ap.add_argument("--header", action="store_true")
    ap.add_argument("--column", type=int, default=3)
    ap.add_argument("--fold", action="store_true")
    ap.add_argument("--out-dir")
    args = ap.parse_args()

    wl = load_wordlist(args.wordlist, args.fold)
    csv_words, short_rows, spaced = load_csv_column(
        args.csv_file, args.column, args.header, args.fold)

    only_in_list = sorted(k for k in wl if k not in csv_words)
    only_in_csv = sorted(k for k in csv_words if k not in wl)

    print(f"Word list:  {len(wl):,} unique words")
    print(f"CSV col {args.column}: {len(csv_words):,} unique words")
    if short_rows:
        print(f"Note: {short_rows} CSV rows had fewer than {args.column} columns (skipped)")
    if spaced:
        print(f"Note: {spaced} CSV cells contain whitespace (multi-word entries?); "
              "they were compared as whole strings")
    print()

    print(f"In word list but NOT in CSV: {len(only_in_list):,}")
    for k in only_in_list:
        print(f"  {wl[k]}")
    print()
    print(f"In CSV but NOT in word list: {len(only_in_csv):,}")
    for k in only_in_csv:
        print(f"  {csv_words[k]}")
    print()

    if args.out_dir:
        out = Path(args.out_dir)
        out.mkdir(parents=True, exist_ok=True)
        (out / "only_in_wordlist.txt").write_text(
            "\n".join(wl[k] for k in only_in_list) + "\n", encoding="utf-8")
        (out / "only_in_csv.txt").write_text(
            "\n".join(csv_words[k] for k in only_in_csv) + "\n", encoding="utf-8")
        print(f"Wrote difference lists to {out}/")

    if not only_in_list and not only_in_csv:
        print("MATCH: the word list and CSV column are identical.")
        return 0
    return 1


if __name__ == "__main__":
    sys.exit(main())

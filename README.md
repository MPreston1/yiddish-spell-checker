# Yiddish spell-checking tools

This project has two parts that check Yiddish text against a word list:

| Part | Where | What it does |
|---|---|---|
| Hunspell dictionary builder | `build_hunspell.py`, `build_oxt.py` | Builds a hunspell dictionary (`yi.dic` + `yi.aff`) from a word list and packages it as a LibreOffice extension |
| Word add-in | `word_add-in/` | A task pane for Microsoft Word that checks a document against a word list, highlights problems and offers suggestions |

## Acknowledgements

`yiddish.uspell.dat`, the file the Word add-in uses, is the word list compiled
by Raphael (Refoyl) Finkel. The hunspell dictionary is based on that file.

## Hunspell dictionary builder

`build_hunspell.py` turns a plain-text Yiddish word list into a hunspell
dictionary (`yi.dic` + `yi.aff`). `build_oxt.py` then packages those two files
as a LibreOffice extension.

### Quick start

```bash
python3 build_hunspell.py                      # yiddish.sorted.txt -> hunspell/yi.dic, hunspell/yi.aff
python3 build_hunspell.py words.txt mydict     # custom input and output basename -> hunspell/mydict.dic/.aff
```

| Argument | Default | Meaning |
|---|---|---|
| 1st | `yiddish.sorted.txt` | Input word list |
| 2nd | `yi` | Output basename |

The output goes into a `hunspell` subfolder, created if it doesn't exist. The
path is relative to the directory you run the script from.

On success it prints the counts, for example
`N listed words + M generated variants = T entries`.

### Input format

- UTF-8 text (a BOM is fine), one word per line.
- Lines containing more than one whitespace-separated token are skipped.
- Words are normalized to NFC (base letter + combining mark) and
  de-duplicated.
- A curly apostrophe (U+2019) or geresh (U+05F3) in a word is converted to a
  plain ASCII apostrophe (`'`) when the list is read. The list file itself is
  not modified.
- Write words with the ligature letters **װ** (U+05F0), **ױ** (U+05F1) and
  **ײ** (U+05F2).

### What the script does

#### Spelling variants

For every word containing a ligature, the script also generates the
spelled-out forms:

| Ligature | Spelled out |
|---|---|
| װ | וו |
| ױ | וי |
| ײ | יי |

All combinations are generated, including mixed ones. For example, a word with
two ligatures gets three extra forms: first expanded, second expanded, both
expanded. Combining marks stay with the second letter of the pair, so ײַ
becomes ייַ (the pasekh lands on the second yud).

To keep the dictionary from blowing up, words with more than `MAX_MIXED` (4)
ligatures get only the all-ligature and all-spelled-out forms.

A word that is listed in your word list always wins over a generated variant.

#### Optional rafe

The rafe (U+05BF, as in פֿ) is optional when typing. For every entry that
contains one, including the ligature variants above, a variant with the rafe
removed is added. Both spellings are accepted and only the rafe form is
suggested. Controlled by `RAFE_OPTIONAL`.

This replaces hunspell's `IGNORE` rule, which also accepts a missing rafe but
strips it from suggestions as well, so suggested words came out without it.

The trade-off is that matching is now one-way. A word typed without any rafe is
accepted, but if the word list itself omits a rafe where it belongs, that word
is flagged when typed with the rafe. Words typed with only some of their rafes
are also flagged, and the suggestion shows the correct form.

#### Variants are accepted but never suggested

Generated variants (ligature and rafe-less) are written to `yi.dic` with the
flag `X`, and `yi.aff` declares `NOSUGGEST X`. Hunspell therefore accepts either
spelling as correct, but only offers the listed form as a correction.

#### The generated `.aff` file

- `SET UTF-8`
- `NOSUGGEST X` (see above)
- `ICONV` rules mapping single-codepoint presentation forms (U+FB1D–U+FB4F,
  e.g. U+FB4E פֿ, U+FB2E אַ) to the NFC base letter + combining mark used in
  the `.dic`. Text typed with presentation forms is therefore still matched.
  Two more rules fold the curly apostrophe (U+2019) and the geresh (U+05F3)
  to the plain apostrophe, so all three spellings of an apostrophe match.
- `WORDCHARS` containing the Hebrew points (U+05B0–U+05BC, U+05BF, U+05C1,
  U+05C2) plus the apostrophe, curly apostrophe and geresh, so they count as
  part of a word.
- `BREAK` rules: words are split at hyphens and at the maqaf (U+05BE), and a
  leading clitic is stripped (see below).
- `TRY`: the letters and vowel points of the word list, most frequent first
  (counted over the listed words). Hunspell uses these when
  guessing a missing or wrong letter, so suggestions favor common Yiddish
  letters. It is regenerated on every build, so there is nothing to maintain.
- `REP`: common confusions from `REP_PAIRS` (see "Improving suggestions").

A literal `/` in a word is escaped as `\/` in the `.dic`, since `/` introduces
flags.

### Contractions

Contractions such as ס'איז are handled by a pattern rule, so they do not need to
be added to the word list. For each prefix in `CLITIC_PREFIXES` (by default
`ס'` and `מ'`), the `.aff` gets a rule like `BREAK ^ס'`. Hunspell strips the
prefix from the start of a word and checks what is left, so ס'איז is accepted
because איז is in the dictionary. Spelled-out ligature variants work the same
way.

Things to know:

- The rule accepts the prefix before **any** dictionary word, including
  combinations that aren't grammatical (such as ס'הונט). That is the trade-off
  for not maintaining a list of valid contractions.
- Apostrophe variants are normalized first: ס’איז (curly) and ס׳איז (geresh)
  are treated like ס'איז.
- Because the geresh is folded to a plain apostrophe, a Hebrew-style word
  containing a geresh (like ג׳ירף) is stored with an ordinary apostrophe and
  still matches when typed with a geresh. This is fine for Yiddish text, where
  such words are rare.
- To allow more clitics, add them to `CLITIC_PREFIXES` and rebuild; the `BREAK`
  count is computed automatically.
- If you later prefer precise control, add the specific contractions to the
  word list instead and remove the prefix from `CLITIC_PREFIXES`.

### Improving suggestions

Two parts of the `.aff` shape the suggestions LibreOffice offers:

- **`TRY`** is computed automatically from the word list (see above).
- **`REP`** pairs come from `REP_PAIRS` near the top of the script. Each pair is
  `(typed, suggested)`. If swapping one for the other turns a misspelling into a
  listed word, that suggestion is ranked first. A `$` at the end of the first
  string anchors it to the end of a word.

The default `REP_PAIRS` is a starting set, not a tested one:

| Group | Pairs |
|---|---|
| Alef points | אַ ↔ אָ |
| Tsvey yudn | ײ ↔ ײַ |
| Pe | פ ↔ פּ, פּ ↔ פֿ |
| Hebrew-component vs phonetic | ח ↔ כ, ת ↔ ס |
| Final forms | כ מ נ פ צ at the end of a word → ך ם ן ף ץ, and each final form → its regular letter |

Remove pairs that don't match the mistakes you actually see and add your own.
Because a `REP` suggestion only appears when the result is a listed word,
unneeded pairs are mostly harmless, but they can push better suggestions down.

To check suggestions outside LibreOffice, use hunspell directly:

```bash
echo "word" | LC_ALL=C.UTF-8 hunspell -d hunspell/yi -i utf-8 -a
```

The UTF-8 locale and `-i utf-8` matter. Without them hunspell may not recognize
Hebrew letters as part of a word and prints nothing for them.

After rebuilding, reinstall the `.oxt` with a bumped `--version` to see the
change in LibreOffice.

### Settings you can change

Constants near the top of the script:

| Constant | Default | Effect |
|---|---|---|
| `LIGATURES` | װ ױ ײ map | Which letters are expanded, and into what |
| `RAFE_OPTIONAL` | `True` | Also accept words typed without the rafe (rafe-less variants are never suggested) |
| `MAX_MIXED` | `4` | Ligature count above which only all/none variants are generated |
| `APOSTROPHE_VARIANTS` | curly apostrophe, geresh | Characters folded to a plain `'` |
| `CLITIC_PREFIXES` | `ס'`, `מ'` | Prefixes accepted before any dictionary word |
| `REP_PAIRS` | see "Improving suggestions" | Confusions ranked first in suggestions |
| `OUT_DIR` | `"hunspell"` | Output subfolder |

### Packaging for LibreOffice

`build_oxt.py` bundles `yi.aff` and `yi.dic` into an `.oxt` extension. It looks
for the files in the current directory, so run it from inside the `hunspell`
folder:

```bash
cd hunspell
python3 ../build_oxt.py                        # -> yiddish-dictionary.oxt
python3 ../build_oxt.py --version 1.0.1        # bump when updating
python3 ../build_oxt.py --locales "yi-US yi"   # locales to register
```

Or point it at the files from the project root:

```bash
python3 build_oxt.py --aff hunspell/yi.aff --dic hunspell/yi.dic --out hunspell/yiddish-dictionary.oxt
```

Options: `--aff`, `--dic`, `--out`, `--version`, `--locales`, `--name`, `--id`.

Install by double-clicking the `.oxt` (or Tools > Extension Manager > Add),
then restart LibreOffice. When installing an update, bump `--version` and
remove the old version in the Extension Manager first if LibreOffice complains.

#### Extension ID

`--id` defaults to `local.yiddish.hunspell.dictionary.c4e9a1`, which is unique
enough for personal use. LibreOffice uses the ID to recognize the extension, so
keep it the same across versions or updates will install as a second,
separate extension. If you share the extension publicly, you can swap in an ID
based on a domain you own (e.g. `com.yourdomain.yiddish.dictionary`).

#### Locales: when to change the default

The default `--locales "yi-US yi"` registers the dictionary for Yiddish (US) and
for plain Yiddish. LibreOffice only spell-checks text with the dictionary
registered for that text's language tag, so the default is enough when your
text is tagged `yi` or `yi-US`.

You need to set `--locales` yourself when:

- **Your text carries a different tag.** Word documents and other sources may
  tag Yiddish with a region such as `yi-001`, `yi-IL` or `yi-UA`. If spell
  checking does nothing even though the dictionary is installed, check the
  language of the text (status bar, or Tools > Language > For Selection),
  and add that exact tag, for example `--locales "yi-US yi yi-IL"`.
- **You want one tag to cover several regional variants.** List each tag you
  actually use, separated by spaces.
- **LibreOffice doesn't offer the language you need.** The dictionary only
  appears under languages LibreOffice knows about, so the tag must be one it
  recognizes.

Things to keep in mind:

- Tags use hyphens and are separated by single spaces inside quotes.
- Don't register the dictionary for a locale that already has its own
  dictionary (such as `he-IL` or `en-US`) just to get Yiddish checked there. It
  would compete with that language's dictionary. Re-tag the text as Yiddish
  instead.
- The locales are baked into the package, so changing them means rebuilding the
  `.oxt`, bumping `--version`, and reinstalling.

### Typical workflow

1. Edit your word list (`yiddish.sorted.txt`).
2. `python3 build_hunspell.py`
3. `cd hunspell && python3 ../build_oxt.py --version <new version>`
4. Install the `.oxt` and restart LibreOffice.

## Word add-in

The `word_add-in/` folder holds a Microsoft Word task-pane add-in (Office.js).
It reads the open document, checks every Yiddish word against a word list, and
marks the problems in the document. It works in Word only.

### Files

| File | Purpose |
|---|---|
| `manifest.xml` | Tells Word about the add-in: name, permissions (`ReadWriteDocument`), ribbon buttons, and the web addresses of the files below |
| `taskpane.html` | The side pane's page and styling; loads Office.js, `checker.js` and `taskpane.js` |
| `taskpane.js` | The add-in itself: reads and highlights the document, settings, ignore lists, results list |
| `checker.js` | The checking logic (word list lookup, contractions, suggestions). Plain JavaScript that runs in the browser and in Node |
| `icon-16.png`, `icon-32.png`, `icon-80.png` | Ribbon icons referenced by the manifest |
| `yiddish.uspell.dat` | Optional. Finkel's word list (see Acknowledgements), loaded automatically if it sits next to `taskpane.html` on the web host |

The add-in is a set of static web files, so it has to be hosted over HTTPS.
`manifest.xml` currently points at
`https://mpreston1.github.io/yiddish-spell-checker/word_add-in/`. If you host
it somewhere else, change every URL in the manifest (icons, support URL,
default settings, and the `Taskpane.Url` resource).

### Using it

The manifest adds a **Yiddish** group to the Home tab with two buttons:

- **Yiddish Checker** opens the task pane.
- **Check now** checks the document right away without opening the pane. It
  relies on Word's shared runtime, so it uses the same word list and settings as
  the pane. If the word list isn't ready, it opens the pane to explain why.

In the pane, **Check document** highlights problems in the document and lists
them:

| Highlight | Meaning |
|---|---|
| Yellow | Word is not in the list |
| Turquoise | Word is in the list but differs only by vowel points |

Each word in the results list shows how many times it occurs and has buttons:

| Button | Action |
|---|---|
| Find | Select the next occurrence in the document |
| Suggest | Show up to six list words within edit distance 2 (vowel points ignored); click one to replace every occurrence |
| Ignore in doc | Treat the word as correct in this document only |
| Ignore always | Treat the word as correct in every document |

**Clear highlights** removes every yellow or turquoise highlight in the body.
That includes highlights you added yourself in those colors and words that are
only partly highlighted. With **Show suggestions for the word at the cursor**
on, clicking a misspelled word shows its suggestions in a panel at the top, with
replace and ignore buttons.

### Settings

| Setting | Effect |
|---|---|
| Check automatically | While the pane is open, re-checks edited paragraphs shortly after you stop typing. If paragraphs were added or removed, the whole document is re-checked |
| Show suggestions for the word at the cursor | Cursor-word panel described above |
| Highlight in document | Turn highlighting off to only list the problems |
| Ignore vowel points when comparing | Words that differ only by points count as correct (no turquoise) |
| Treat װ/ײ/ױ the same as וו/יי/וי | Folds the ligature letters to their spelled-out forms before comparing |
| Contraction letters before an apostrophe | Letters allowed in front of an apostrophe, comma-separated. Default `ס,מ` |

Settings and the "Ignore always" list are stored in the add-in's browser
storage on that computer. The "Ignore in doc" list is stored inside the
document (it is saved with the file) and applies only to it.

### Word list

The add-in looks for a word list in this order:

1. `yiddish.uspell.dat` at the same web location as `taskpane.html`.
2. A copy saved from the last time you chose a file.
3. Otherwise, click **Load word list…** and choose the file.

The format is UTF-8 text with one word per line (a BOM is fine). Only the first
whitespace-separated field on a line is used, and a hyphenated entry is stored
as its separate parts. Some versions of Word don't allow file pickers inside
add-ins. If the **Load word list…** window doesn't open, put
`yiddish.uspell.dat` on the web host next to `taskpane.html` instead.

### How checking works

`checker.js` does the matching:

- Text is normalized to NFC, so presentation forms such as אַ become letter plus
  point.
- The maqaf and hyphens separate words.
- Contractions (ס׳איז): the apostrophe-like characters ׳ ' ’ ‘ are treated the
  same. A contraction is accepted if the whole word is listed, or if it is a
  letter from the contraction setting followed by a listed word.
- With the ligature setting on, װ/ײ/ױ are folded to וו/יי/וי before comparing,
  instead of the hunspell approach of generating both spellings.
- Suggestions come from a length-bucketed scan of the word list with an
  early-exit edit distance, ignoring vowel points.

### Installing

Typical ways to load the add-in during development (menu names vary by Word
version):

- **Word on the web or Windows:** Insert > Add-ins > My Add-ins > Upload My
  Add-in, then choose `manifest.xml`.
- **Word on Mac:** copy `manifest.xml` into
  `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (create the
  folder if needed), restart Word, then open Insert > Add-ins > My Add-ins.

Word needs WordApi 1.3 or later. The Settings section of the pane has a
diagnostics line showing the Word version, whether the shared runtime is
available (needed for **Check now**), and whether WordApi 1.7 is supported. If
the pane doesn't start, it shows which script failed to load.

### Updating

Edit the files, then publish them to the web host. To make sure Word doesn't
reuse old copies, change the `?v=` number on the two script tags in
`taskpane.html` and the build number shown in the pane (`window.__ycBuild` in
`taskpane.js`, and the "build" label in `taskpane.html`). If you change
`manifest.xml`, raise its `<Version>` too and reload the add-in in Word.

### Differences from the hunspell dictionary

The add-in and the hunspell dictionary use separate word-list files and
separate matching code, so they won't always agree:

| | Hunspell dictionary | Word add-in |
|---|---|---|
| Word list | Built from `yiddish.sorted.txt` | `yiddish.uspell.dat` |
| Ligatures װ/ײ/ױ | Both spellings added to the `.dic` | Optional folding at comparison time |
| Contractions | `BREAK ^ס'` rules for `ס'` and `מ'` | Contraction-letters setting (default `ס,מ`) |
| Vowel points | Rafe optional via rafe-less variants | Optional: ignore points entirely, or flag points-only differences |
| Used in | LibreOffice (and other hunspell hosts) | Microsoft Word |

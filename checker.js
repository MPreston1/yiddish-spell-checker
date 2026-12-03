/*
 * checker.js — core Yiddish word-list checker (runs in the browser and in Node).
 * Same logic as yiddish_docx_check.py:
 *   - NFC normalization (presentation forms like אַ become letter + point)
 *   - Hebrew hyphen (maqaf ־) and ASCII hyphens separate words
 *   - apostrophe contractions (ס׳איז): whole word, or clitic + listed word
 *   - optional folding of װ/ײ/ױ to וו/יי/וי
 *   - suggestions via a BK-tree (built on first use)
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.YiddishChecker = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  // Points/marks. NOT maqaf U+05BE, paseq U+05C0, sof pasuq U+05C3, nun hafukha U+05C6.
  const POINTS = "\u0591-\u05BD\u05BF\u05C1\u05C2\u05C4\u05C5\u05C7";
  const POINTS_RE = new RegExp("[" + POINTS + "]", "g");
  // Apostrophe-like characters that mark a contraction.
  const APOS_CHARS = "\u05F3'\u2019\u2018";
  const APOS_TEST = new RegExp("[" + APOS_CHARS + "]");
  const APOS_G = new RegExp("[" + APOS_CHARS + "]", "g");
  const HYPHEN_RE = /[\u05BE\-\u2010\u2011]/;
  const LET = "[\u05D0-\u05EA\u05F0-\u05F2" + POINTS + "\uFB1D-\uFB4F]";
  const WORD_SRC = LET + "+(?:[" + APOS_CHARS + "\u05F4\"]" + LET + "+)*";
  const INVISIBLE_RE = /[\u200E\u200F\u202A-\u202E\u2066-\u2069]/g;
  const FOLD_RE = /[\u05F0-\u05F2]/g;
  const FOLD_MAP = { "\u05F0": "\u05D5\u05D5", "\u05F1": "\u05D5\u05D9", "\u05F2": "\u05D9\u05D9" };

  function nfc(s) { return s.normalize("NFC"); }

  function levenshtein(a, b) {
    if (a === b) return 0;
    const al = a.length, bl = b.length;
    if (!al) return bl;
    if (!bl) return al;
    let prev = new Array(bl + 1);
    for (let j = 0; j <= bl; j++) prev[j] = j;
    for (let i = 1; i <= al; i++) {
      const cur = new Array(bl + 1);
      cur[0] = i;
      const ac = a.charCodeAt(i - 1);
      for (let j = 1; j <= bl; j++) {
        const cost = ac === b.charCodeAt(j - 1) ? 0 : 1;
        let v = prev[j] + 1;
        const ins = cur[j - 1] + 1;
        if (ins < v) v = ins;
        const sub = prev[j - 1] + cost;
        if (sub < v) v = sub;
        cur[j] = v;
      }
      prev = cur;
    }
    return prev[bl];
  }

  class Checker {
    /**
     * options: { fold: bool, ignorePoints: bool, clitics: ["ס","מ"] }
     */
    constructor(options) {
      const o = options || {};
      this.fold = !!o.fold;
      this.ignorePoints = !!o.ignorePoints;
      this.setClitics(o.clitics || ["ס", "מ"]);
      this.entries = [];          // list entries as shown in suggestions (NFC)
      this.strict = new Set();    // comparison forms
      this.looseMap = new Map();  // point-less comparison form -> [entries]
      this.personal = new Set();  // user's own additions (comparison forms)
      this._tree = null;
    }

    setClitics(list) {
      this.clitics = new Set(list.map((c) => this.loose(c.trim())).filter(Boolean));
    }

    // ---- normalization ----------------------------------------------------
    norm(s) {
      s = nfc(s).replace(APOS_G, "\u05F3");
      if (this.fold) s = s.replace(FOLD_RE, (c) => FOLD_MAP[c]);
      return s;
    }
    loose(s) { return this.norm(s).replace(POINTS_RE, ""); }

    // ---- word list --------------------------------------------------------
    /** Parse list text (one word per line; first field is used). */
    loadText(text) {
      const entries = [];
      const lines = text.split(/\r?\n/);
      for (let i = 0; i < lines.length; i++) {
        let line = lines[i];
        if (i === 0 && line.charCodeAt(0) === 0xFEFF) line = line.slice(1);
        line = line.trim();
        if (!line) continue;
        const first = line.split(/\s+/)[0];
        // A hyphenated entry is stored as its separate parts.
        const parts = first.split(HYPHEN_RE);
        for (const part of parts) if (part) entries.push(nfc(part));
      }
      this.entries = entries;
      this.rebuild();
      return this.strict.size;
    }

    /** Rebuild lookup tables (needed after changing `fold`). */
    rebuild() {
      this.strict = new Set();
      this.looseMap = new Map();
      for (const orig of this.entries) {
        const w = this.norm(orig);
        this.strict.add(w);
        const k = w.replace(POINTS_RE, "");
        const arr = this.looseMap.get(k);
        if (!arr) this.looseMap.set(k, [orig]);
        else if (arr.indexOf(orig) < 0) arr.push(orig);
      }
      this._tree = null;
    }

    setFold(on) {
      on = !!on;
      if (on !== this.fold) {
        this.fold = on;
        this.setClitics(Array.from(this.clitics));
        this.rebuild();
        // personal words were stored in comparison form; recompute from originals
        this.personal = new Set(Array.from(this.personalOrig || []).map((w) => this.norm(w)));
      }
    }

    setPersonal(words) {
      this.personalOrig = words.map(nfc);
      this.personal = new Set(this.personalOrig.map((w) => this.norm(w)));
    }

    get size() { return this.strict.size; }

    // ---- checking ---------------------------------------------------------
    /** 'ok' | 'points' | 'unknown' for a single word (no splitting). */
    classify(word) {
      const w = this.norm(word);
      if (this.strict.has(w) || this.personal.has(w)) return "ok";
      if (this.looseMap.has(w.replace(POINTS_RE, ""))) {
        return this.ignorePoints ? "ok" : "points";
      }
      return "unknown";
    }

    /** One WORD_RE match -> [{start, end, text, status, clitic}] */
    checkToken(word, start) {
      const end = start + word.length;
      const whole = this.classify(word);
      if (whole === "ok" || !APOS_TEST.test(word)) {
        return [{ start, end, text: word, status: whole }];
      }
      const pieces = [];
      let pos = 0;
      const seps = [];
      for (let i = 0; i < word.length; i++) if (APOS_TEST.test(word[i])) seps.push(i);
      seps.push(word.length);
      for (const stop of seps) {
        const part = word.slice(pos, stop);
        if (part) {
          if (this.clitics.has(this.loose(part))) {
            pieces.push({ start: start + pos, end: start + stop, text: part, status: "ok", clitic: true });
          } else {
            pieces.push({ start: start + pos, end: start + stop, text: part, status: this.classify(part) });
          }
        }
        pos = stop + 1;
      }
      return pieces;
    }

    /** Check arbitrary text; returns all pieces (including ok ones). */
    checkText(text) {
      text = text.replace(INVISIBLE_RE, "");
      const out = [];
      const re = new RegExp(WORD_SRC, "g");
      let m;
      while ((m = re.exec(text)) !== null) {
        const pieces = this.checkToken(m[0], m.index);
        for (const p of pieces) out.push(p);
      }
      return out;
    }

    // ---- suggestions ------------------------------------------------------
    _buildTree() {
      const keys = Array.from(this.looseMap.keys());
      let root = null;
      for (const key of keys) {
        if (!root) { root = { w: key, kids: {} }; continue; }
        let node = root;
        for (;;) {
          const d = levenshtein(key, node.w);
          const next = node.kids[d];
          if (next) node = next;
          else { node.kids[d] = { w: key, kids: {} }; break; }
        }
      }
      this._tree = root || { w: "", kids: {} };
    }

    /** Up to `limit` list words within edit distance 2 (vowel points ignored). */
    suggest(word, limit) {
      limit = limit || 6;
      if (!this._tree) this._buildTree();
      const q = this.loose(word);
      const found = [];
      const stack = [this._tree];
      while (stack.length) {
        const node = stack.pop();
        const d = levenshtein(q, node.w);
        if (d <= 2) found.push([d, node.w]);
        const lo = Math.max(1, d - 2), hi = d + 2;
        for (let k = lo; k <= hi; k++) {
          const c = node.kids[k];
          if (c) stack.push(c);
        }
      }
      found.sort((a, b) => a[0] - b[0] || (a[1] < b[1] ? -1 : a[1] > b[1] ? 1 : 0));
      const out = [];
      for (const [, key] of found) {
        const forms = (this.looseMap.get(key) || []).slice().sort();
        for (const f of forms) if (out.indexOf(f) < 0) out.push(f);
        if (out.length >= limit) break;
      }
      return out.slice(0, limit);
    }
  }

  return { Checker, nfc, levenshtein, WORD_SRC, INVISIBLE_RE };
});

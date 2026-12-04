/* taskpane.js — Word task pane for the Yiddish word-list checker. */
/* global Office, Word, YiddishChecker */
"use strict";

(function () {
  window.__ycScriptRan = true;
  window.__ycBuild = 13;
  const WORDLIST_URL = "yiddish.uspell.dat";   // looked for next to taskpane.html, wherever it is hosted
  // Word reports null for "no highlight", "" for "mixed colours within the range" and a
  // colour otherwise. Text typed after a highlighted fragment of a word is usually not
  // highlighted, so a word can be half yellow and report "" (mixed): clear those too.
  function ourOrMixed(v) {
    if (v == null) return false;
    const u = String(v).toUpperCase();
    return u === "" || u === YELLOW || u === TURQUOISE;
  }
  const YELLOW = "#FFFF00";
  const TURQUOISE = "#00FFFF";
  const BATCH = 40;                            // paragraphs per round trip
  const MAX_ROWS = 300;
  // Word's own text-range delimiters. Apostrophes (׳ ' ’) and gershayim (״)
  // are intentionally NOT delimiters, so contractions and abbreviations stay whole.
  const DELIMS = [" ", "\u00A0", "\t", ",", ".", ";", ":", "!", "?", "(", ")", "[", "]", "{", "}",
    "\u05BE", "-", "\u2010", "\u2011", "\u2013", "\u2014", "\u2026", "\u201C", "\u201D", "\u201E",
    "\u00AB", "\u00BB", "/", "\\", "\u05C0", "\u05C3"];

  const $ = (id) => document.getElementById(id);
  const clean = (s) => s.replace(YiddishChecker.INVISIBLE_RE, "");

  // How a paragraph is cut into word ranges. Range.split(..., trimDelimiters=true)
  // gives exactly the words. The older getTextRanges() keeps the punctuation that
  // ends each word inside the range (so a highlight would also cover a hyphen);
  // it is only used if this Word rejects split().
  let splitMode = "split";
  function wordRanges(paragraph) {
    if (splitMode === "split") return paragraph.getRange("Content").split(DELIMS, false, true, true);
    return paragraph.getTextRanges(DELIMS, true);
  }
  async function runWord(fn) {
    try {
      return await Word.run(fn);
    } catch (e) {
      const msg = String((e && (e.message || e.code)) || e);
      if (splitMode === "split" && /split|not supported|not implemented|ApiNotFound|NotImplemented/i.test(msg)) {
        splitMode = "legacy";
        return Word.run(fn);
      }
      throw e;
    }
  }

  const state = {
    checker: new YiddishChecker.Checker(),
    settings: { highlight: true, ignorePoints: false, fold: false, clitics: "ס,מ", auto: true, suggest: true },
    personal: [],         // ignored in every document (this computer)
    docIgnored: [],       // ignored in this document only (stored inside the document)
    results: new Map(),   // word -> { word, status, occ: [{p,t,token}], next: 0, suggestions: null }
    busy: false,
    snap: null,           // paragraph texts as of the last check (null = a full check is needed)
    listLoaded: false,
  };

  // ---------------------------------------------------------------- storage
  function lsGet(key, fallback) {
    try { const v = localStorage.getItem(key); return v ? JSON.parse(v) : fallback; } catch (e) { return fallback; }
  }
  function lsSet(key, value) {
    try { localStorage.setItem(key, JSON.stringify(value)); } catch (e) { /* ignore */ }
  }
  // Word's embedded browser can leave an IndexedDB or network request pending
  // forever without an error, so every such call gets a time limit.
  const LIMITS = window.YC_TIMEOUTS || { idb: 3000, fetch: 15000 };
  function withTimeout(promise, ms, what) {
    return new Promise((resolve, reject) => {
      const t = setTimeout(() => reject(new Error(what + " timed out")), ms);
      promise.then((v) => { clearTimeout(t); resolve(v); }, (e) => { clearTimeout(t); reject(e); });
    });
  }

  function idb() {
    return new Promise((resolve, reject) => {
      const r = indexedDB.open("yiddish-checker", 1);
      r.onupgradeneeded = () => r.result.createObjectStore("kv");
      r.onsuccess = () => resolve(r.result);
      r.onerror = () => reject(r.error);
    });
  }
  function idbGet(key) { return withTimeout(idbGetRaw(key), LIMITS.idb, "reading the saved copy"); }
  function idbSet(key, value) { return withTimeout(idbSetRaw(key, value), LIMITS.idb, "saving the copy"); }
  async function idbGetRaw(key) {
    const db = await idb();
    return new Promise((resolve, reject) => {
      const q = db.transaction("kv").objectStore("kv").get(key);
      q.onsuccess = () => resolve(q.result);
      q.onerror = () => reject(q.error);
    });
  }
  async function idbSetRaw(key, value) {
    const db = await idb();
    return new Promise((resolve, reject) => {
      const tx = db.transaction("kv", "readwrite");
      tx.objectStore("kv").put(value, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  }

  async function saveList(text) {
    try { await idbSet("wordlist", text); return; } catch (e) { /* try localStorage */ }
    try { localStorage.setItem("yc.wordlist", text); } catch (e) { /* too big or unavailable; the file will have to be chosen again next time */ }
  }
  async function loadSavedList() {
    try { const v = await idbGet("wordlist"); if (v) return v; } catch (e) { /* try localStorage */ }
    try { return localStorage.getItem("yc.wordlist") || null; } catch (e) { return null; }
  }

  // ------------------------------------------------------------------- UI
  function setStatus(msg) { $("status").textContent = msg; }
  function setBusy(b) {
    state.busy = b;
    $("btnCheck").disabled = b || !state.listLoaded;
    $("btnClear").disabled = b;
    $("btnLoad").disabled = b;
  }
  const tick = () => new Promise((r) => setTimeout(r, 0));   // let the UI repaint

  function applySettingsToChecker() {
    const c = state.checker;
    c.ignorePoints = state.settings.ignorePoints;
    c.setClitics(state.settings.clitics.split(","));
    c.setFold(state.settings.fold);
    c.setPersonal(allIgnored());
  }

  function readSettingsFromUI() {
    state.settings.highlight = $("optHighlight").checked;
    state.settings.ignorePoints = $("optIgnorePoints").checked;
    state.settings.fold = $("optFold").checked;
    state.settings.clitics = $("optClitics").value;
    state.settings.auto = $("optAuto").checked;
    state.settings.suggest = $("optSuggest").checked;
    if (state.settings.suggest) onCursorMoved(); else hideCurrent();
    lsSet("yc.settings", state.settings);
    applySettingsToChecker();
    if (state.settings.auto) requestFullAuto(300);
    else {
      cancelAuto();
      if (state.results.size) setStatus("Settings changed. Run “Check document” again to refresh the results.");
    }
  }

  function writeSettingsToUI() {
    $("optHighlight").checked = state.settings.highlight;
    $("optIgnorePoints").checked = state.settings.ignorePoints;
    $("optFold").checked = state.settings.fold;
    $("optClitics").value = state.settings.clitics;
    $("optAuto").checked = state.settings.auto !== false;
    $("optSuggest").checked = state.settings.suggest !== false;
  }

  function el(tag, props, children) {
    const e = document.createElement(tag);
    if (props) for (const k in props) {
      if (k === "text") e.textContent = props[k];
      else if (k === "class") e.className = props[k];
      else e.setAttribute(k, props[k]);
    }
    (children || []).forEach((c) => e.appendChild(c));
    return e;
  }

  function renderResults() {
    const box = $("results");
    box.textContent = "";
    const rows = Array.from(state.results.values())
      .sort((a, b) => b.occ.length - a.occ.length || (a.word < b.word ? -1 : 1));
    const unknown = rows.filter((r) => r.status === "unknown").length;
    const points = rows.length - unknown;
    $("summary").textContent = rows.length
      ? unknown + " not in the list, " + points + " differ only by vowel points"
        + (rows.length > MAX_ROWS ? " (showing the first " + MAX_ROWS + ")" : "")
      : "";
    rows.slice(0, MAX_ROWS).forEach((rec) => {
      const row = el("div", { class: "row", "data-word": rec.word }, [
        el("div", { class: "top" }, [
          el("span", { class: "w", dir: "rtl", lang: "yi", text: rec.word }),
          el("span", { class: "badge " + rec.status, text: rec.status === "unknown" ? "not in list" : "points differ" }),
          el("span", { class: "count", text: "×" + rec.occ.length }),
          el("span", { class: "acts" }, [
            el("button", { class: "small", "data-act": "go", title: "Select the next occurrence in the document", text: "Find" }),
            el("button", { class: "small", "data-act": "sugg", title: "Show suggestions", text: "Suggest" }),
            el("button", { class: "small", "data-act": "ignore-doc", title: "Treat this word as correct in this document only", text: "Ignore in doc" }),
            el("button", { class: "small", "data-act": "ignore", title: "Treat this word as correct in every document, from now on", text: "Ignore always" }),
          ]),
        ]),
        el("div", { class: "suggs", "data-for": rec.word }),
      ]);
      box.appendChild(row);
    });
  }

  function renderSuggestions(rec) {
    const holder = document.querySelector('.suggs[data-for="' + CSS.escape(rec.word) + '"]');
    if (!holder) return;
    holder.textContent = "";
    if (!rec.suggestions.length) { holder.appendChild(el("small", { text: "No suggestions." })); return; }
    holder.appendChild(el("small", { text: "Replace all with:" }));
    rec.suggestions.forEach((s) => {
      holder.appendChild(el("button", { class: "small w", dir: "rtl", lang: "yi", "data-act": "replace", "data-with": s, text: s }));
    });
  }

  // -------------------------------------------------------- word list loading
  async function useListText(text, label, cache) {
    setStatus("Reading word list…");
    await tick();
    const n = state.checker.loadText(text);
    applySettingsToChecker();
    state.listLoaded = n > 0;
    setStatus(n ? "Word list: " + n.toLocaleString() + " words (" + label + ")." : "The word list was empty.");
    setBusy(false);
    onSelectionChanged();
    requestFullAuto(300);
    // With automatic checking off, still list what is in the document when the pane opens,
    // without touching the document (so hits from "Check now" show up).
    if (!state.settings.auto && !commandMode) setTimeout(() => checkDocument(true, true), 300);
    if (cache && n) await saveList(text);
  }

  /**
   * On startup, in this order:
   *   1. yiddish.uspell.dat from the same web location as this page (if present)
   *   2. the copy saved from the last time a file was chosen
   *   3. otherwise ask the user to choose the file
   */
  async function loadWordList() {
    setStatus("Loading word list…");
    await tick();
    const url = new URL(WORDLIST_URL, window.location.href).href;
    let why = "";
    try {
      const resp = await withTimeout(fetch(url, { cache: "no-store" }), LIMITS.fetch, "the request");
      if (!resp.ok) {
        why = "HTTP " + resp.status + (resp.statusText ? " " + resp.statusText : "");
      } else {
        const text = await withTimeout(resp.text(), LIMITS.fetch, "the download");
        if (/^\s*</.test(text)) why = "the address returned a web page, not a word list";
        else { await useListText(text, "from web location", true); return; }
      }
    } catch (e) {
      why = e && e.message ? e.message : String(e);
    }
    const webNote = "Web copy unavailable (" + url + ": " + why + ").";
    setStatus("Looking for a saved copy…\n" + webNote);
    await tick();
    const saved = await loadSavedList();
    if (saved) {
      await useListText(saved, "saved copy", false);
      setStatus($("status").textContent + "\n" + webNote);
      return;
    }
    setStatus(webNote + "\nClick “Load word list…” and choose yiddish.uspell.dat instead.");
    setBusy(false);
  }

  // ------------------------------------------------------------ document ops
  const HEBREW_RE = /[\u05D0-\u05EA\u05F0-\u05F2\uFB1D-\uFB4F]/;

  /**
   * Word ranges for paragraphs from..to-1 of the body, as a Map: paragraph index -> range items.
   * Paragraphs with no Hebrew-script text are skipped. If Word fails on the batch, the
   * paragraphs are retried one by one (then with the older getTextRanges), and any
   * paragraph Word still can't process is skipped and counted instead of stopping the run.
   */
  async function rangesForBatch(ctx, paras, from, to, stats) {
    for (let i = from; i < to; i++) paras.items[i].load("text");
    await ctx.sync();
    const ids = [];
    for (let i = from; i < to; i++) if (HEBREW_RE.test(paras.items[i].text)) ids.push(i);
    return rangesForList(ctx, paras, ids, stats);
  }

  /** Same, for an explicit list of paragraph indices whose text is already loaded. */
  async function rangesForList(ctx, paras, ids, stats) {
    const out = new Map();
    if (!ids.length) return out;

    const attempt = async (list, make) => {
      const cols = list.map((i) => { const rc = make(paras.items[i]); rc.load("text"); return [i, rc]; });
      await ctx.sync();
      cols.forEach(([i, rc]) => out.set(i, rc.items));
    };
    try {
      await attempt(ids, wordRanges);
      return out;
    } catch (e) {
      stats.lastError = describeError(e);
    }
    let legacyOnly = 0;
    for (const i of ids) {
      try { await attempt([i], wordRanges); continue; } catch (e) { stats.lastError = describeError(e); }
      try {
        await attempt([i], (para) => para.getTextRanges(DELIMS, true));
        stats.legacy++; legacyOnly++;
      } catch (e) { stats.skipped++; stats.lastError = describeError(e); }
    }
    // If split() failed everywhere but the older method worked, stop trying split().
    if (legacyOnly === ids.length && splitMode === "split") splitMode = "legacy";
    return out;
  }

  function summarizeStats(stats) {
    let msg = "";
    if (stats.skipped) msg += " " + stats.skipped + " paragraph" + (stats.skipped === 1 ? "" : "s") + " could not be processed by Word and " + (stats.skipped === 1 ? "was" : "were") + " skipped (" + stats.lastError + ").";
    if (stats.legacy) msg += " " + stats.legacy + " paragraph" + (stats.legacy === 1 ? "" : "s") + " used the older word splitting, so a highlight there may include the punctuation after a word.";
    return msg;
  }

  /**
   * Phase 2 of a check: for the listed paragraphs ([index, hasBad, staleHighlightPossible]),
   * get Word's word ranges, record the problem words in state.results, and apply or clear
   * highlights. Only these paragraphs cost Word round trips.
   */
  async function processParagraphs(ctx, paras, plan, stats, highlight, quiet) {
    const checker = state.checker;
    for (let b = 0; b < plan.length; b += BATCH) {
      const slice = plan.slice(b, b + BATCH);
      const staleOf = new Map(slice.map(([i, , st]) => [i, st]));
      const ranges = await rangesForList(ctx, paras, slice.map((x) => x[0]), stats);

      const sets = [];    // [range, colour] to apply
      const reads = [];   // ranges whose old highlight must be read before deciding
      for (const [i, items] of ranges) {
        const stale = staleOf.get(i);
        for (let j = 0; j < items.length; j++) {
          const r = items[j];
          const text = clean(r.text);
          const pieces = checker.checkText(text);
          if (!pieces.length) continue;
          let worst = "ok";
          for (const p of pieces) {
            if (p.clitic) continue;
            if (p.status === "ok") continue;
            if (p.status === "unknown") worst = "unknown";
            else if (worst !== "unknown") worst = "points";
            const key = YiddishChecker.nfc(p.text);
            let rec = state.results.get(key);
            if (!rec) { rec = { word: key, status: p.status, occ: [], next: 0, suggestions: null }; state.results.set(key, rec); }
            rec.occ.push({ p: i, t: j, token: text, piece: p.text });
          }
          if (!highlight) continue;
          if (worst !== "ok") sets.push([r, worst === "unknown" ? YELLOW : TURQUOISE]);
          else if (stale) { r.font.load("highlightColor"); reads.push(r); }
        }
      }
      if (highlight && (sets.length || reads.length)) {
        if (reads.length) await ctx.sync();
        for (const [r, colour] of sets) r.font.highlightColor = colour;
        for (const r of reads) {
          if (ourOrMixed(r.font.highlightColor)) r.font.highlightColor = null;
        }
        await ctx.sync();
      }
      if (!quiet) setStatus("Checking… " + Math.min(b + BATCH, plan.length) + " of " + plan.length + " paragraphs");
      await tick();
    }
  }

  let lastCheckOk = false;
  // `fromAuto` must be exactly true (this function is also a click handler, which passes an event).
  // `readOnly` fills the results list without changing anything in the document.
  async function checkDocument(fromAuto, readOnly) {
    if (state.busy || !state.listLoaded) return;
    const quiet = fromAuto === true;
    readOnly = readOnly === true;
    setBusy(true);
    if (!quiet) {
      $("results").textContent = "";
      $("summary").textContent = "";
    }
    const highlight = state.settings.highlight && !readOnly;
    const checker = state.checker;
    let words = 0;
    let newSnap = null;
    lastCheckOk = false;
    const stats = { legacy: 0, skipped: 0, lastError: "" };
    try {
      await runWord(async (ctx) => {
        state.results = new Map();
        words = 0;
        stats.legacy = 0; stats.skipped = 0; stats.lastError = "";
        // Phase 1 (cheap): read every paragraph's text, and its overall highlight
        // colour, in a single round trip, and check the words in JavaScript.
        // null = no highlight anywhere in the paragraph, "" = mixed colours.
        let paras = ctx.document.body.paragraphs;
        let haveHl = true;
        try {
          paras.load("text,font/highlightColor");
          await ctx.sync();
        } catch (e) {
          haveHl = false;
          paras = ctx.document.body.paragraphs;
          paras.load("text");
          await ctx.sync();
        }
        const n = paras.items.length;
        const texts = [];
        const plan = [];   // paragraphs that need Word ranges: [index, hasBad, staleHighlightPossible]
        for (let i = 0; i < n; i++) {
          const ptext = clean(paras.items[i].text);
          texts.push(ptext);
          if (!HEBREW_RE.test(ptext)) continue;
          const pieces = checker.checkText(ptext);
          let hasBad = false;
          for (const p of pieces) {
            words++;
            if (!p.clitic && p.status !== "ok") hasBad = true;
          }
          let stale = false;
          if (highlight) {
            if (!haveHl) stale = true;
            else {
              const h = paras.items[i].font.highlightColor;
              const hu = h == null ? null : String(h).toUpperCase();
              stale = hu === "" || hu === YELLOW || hu === TURQUOISE;
            }
          }
          if (hasBad || stale) plan.push([i, hasBad, stale]);
        }
        if (!quiet) {
          setStatus("Checking… found " + plan.length + " paragraph" + (plan.length === 1 ? "" : "s") + " to look at");
          await tick();
        }
        await processParagraphs(ctx, paras, plan, stats, highlight, quiet);
        newSnap = texts;
      });
      state.snap = newSnap;
      lastCheckOk = true;
      setStatus((readOnly ? "Read the document (highlights unchanged): " : quiet ? "Checked automatically: " : "Checked ") + words.toLocaleString() + " words." + summarizeStats(stats));
      renderResults();
    } catch (e) {
      reportError(e);
    }
    setBusy(false);
    if (quiet) onCursorMoved();
  }

  // ------------------------------------------------------- automatic checking
  // While the pane is open and "Check automatically" is on, the document is re-checked
  // shortly after you stop moving or typing. Only paragraphs whose text changed are
  // re-checked; if paragraphs were added or removed, the whole document is re-checked.
  let autoTimer = null;
  let commandMode = false;   // true in the hidden page that runs the ribbon command
  const AUTO_DELAY = 1500;

  function cancelAuto() { if (autoTimer) { clearTimeout(autoTimer); autoTimer = null; } }
  function scheduleAuto(ms) {
    if (commandMode || !state.settings.auto || !state.listLoaded) return;
    cancelAuto();
    autoTimer = setTimeout(runAuto, ms == null ? AUTO_DELAY : ms);
  }
  /** Settings, word list or ignore lists changed: everything needs checking again. */
  function requestFullAuto(ms) {
    state.snap = null;
    scheduleAuto(ms);
  }

  async function runAuto() {
    autoTimer = null;
    if (commandMode || !state.settings.auto || !state.listLoaded) return;
    if (state.busy) { scheduleAuto(1000); return; }
    if (!state.snap) { await checkDocument(true); return; }
    setBusy(true);
    let fullNeeded = false;
    try {
      const highlight = state.settings.highlight;
      const checker = state.checker;
      const stats = { legacy: 0, skipped: 0, lastError: "" };
      let changedCount = 0;
      await runWord(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load("text");
        await ctx.sync();
        const n = paras.items.length;
        if (n !== state.snap.length) { fullNeeded = true; return; }
        const changed = [];
        const texts = [];
        for (let i = 0; i < n; i++) {
          const t = clean(paras.items[i].text);
          texts.push(t);
          if (t !== state.snap[i]) changed.push(i);
        }
        if (!changed.length) return;
        changedCount = changed.length;
        // Forget what was recorded for the edited paragraphs, then record them afresh.
        const gone = new Set(changed);
        for (const [key, rec] of Array.from(state.results)) {
          rec.occ = rec.occ.filter((o) => !gone.has(o.p));
          if (!rec.occ.length) state.results.delete(key);
        }
        const plan = [];
        for (const i of changed) {
          if (!HEBREW_RE.test(texts[i])) continue;
          const hasBad = checker.checkText(texts[i]).some((p) => !p.clitic && p.status !== "ok");
          // An edited paragraph may have inherited an old highlight, so look at its words too.
          if (hasBad || highlight) plan.push([i, hasBad, highlight]);
        }
        await processParagraphs(ctx, paras, plan, stats, highlight, true);
        state.snap = texts;
      });
      if (changedCount) {
        renderResults();
        const note = summarizeStats(stats);
        if (note) setStatus(note.trim());
      }
    } catch (e) {
      setStatus("Automatic check failed: " + describeError(e));
    }
    setBusy(false);
    if (fullNeeded) { await checkDocument(true); return; }
    onCursorMoved();
  }

  async function clearHighlights() {
    if (state.busy) return;
    setBusy(true);
    const stats = { legacy: 0, skipped: 0, lastError: "" };
    try {
      await runWord(async (ctx) => {
        stats.legacy = 0; stats.skipped = 0; stats.lastError = "";
        // One cheap read of every paragraph's text and overall highlight; only paragraphs
        // that are highlighted in yellow/turquoise, or in mixed colours, need a closer look.
        let paras = ctx.document.body.paragraphs;
        let haveHl = true;
        try {
          paras.load("text,font/highlightColor");
          await ctx.sync();
        } catch (e) {
          haveHl = false;
          paras = ctx.document.body.paragraphs;
          paras.load("text");
          await ctx.sync();
        }
        const n = paras.items.length;
        const ids = [];
        for (let i = 0; i < n; i++) {
          if (!HEBREW_RE.test(paras.items[i].text)) continue;
          if (!haveHl || ourOrMixed(paras.items[i].font.highlightColor)) ids.push(i);
        }
        for (let b = 0; b < ids.length; b += BATCH) {
          const slice = ids.slice(b, b + BATCH);
          const ranges = await rangesForList(ctx, paras, slice, stats);
          const all = [];
          for (const items of ranges.values()) items.forEach((r) => { r.font.load("highlightColor"); all.push(r); });
          if (all.length) {
            await ctx.sync();
            for (const r of all) if (ourOrMixed(r.font.highlightColor)) r.font.highlightColor = null;
            await ctx.sync();
          }
          setStatus("Clearing… " + Math.min(b + BATCH, ids.length) + " of " + ids.length + " paragraphs");
          await tick();
        }
      });
      setStatus("Highlights cleared." + summarizeStats(stats));
      if (state.settings.auto) requestFullAuto(500);
    } catch (e) {
      reportError(e);
    }
    setBusy(false);
  }

  /** Get the Word ranges for a list of occurrences, verifying each still matches. */
  async function withOccurrences(ctx, occs, fn) {
    const paras = ctx.document.body.paragraphs;
    paras.load("items");
    await ctx.sync();
    const byP = new Map();
    occs.forEach((o) => { if (!byP.has(o.p)) byP.set(o.p, []); byP.get(o.p).push(o); });
    const cols = [];
    byP.forEach((list, p) => {
      if (!paras.items[p]) return;
      const rc = wordRanges(paras.items[p]);
      rc.load("text");
      cols.push([rc, list]);
    });
    await ctx.sync();
    let done = 0, stale = 0;
    for (const [rc, list] of cols) {
      for (const o of list) {
        const r = rc.items[o.t];
        if (r && clean(r.text) === o.token) { fn(r, o); done++; } else stale++;
      }
    }
    await ctx.sync();
    return { done, stale };
  }

  async function goToNext(rec) {
    const o = rec.occ[rec.next % rec.occ.length];
    rec.next = (rec.next + 1) % rec.occ.length;
    try {
      await runWord(async (ctx) => {
        const res = await withOccurrences(ctx, [o], (r) => r.select());
        if (res.stale) setStatus("The document has changed since the check. Run “Check document” again.");
        else setStatus("Occurrence " + (((rec.next + rec.occ.length - 1) % rec.occ.length) + 1) + " of " + rec.occ.length + ".");
      });
    } catch (e) { reportError(e); }
  }

  async function replaceAll(rec, replacement) {
    if (state.busy) return;
    setBusy(true);
    try {
      let res, replaced = 0;
      await runWord(async (ctx) => {
        // Find the exact word inside each occurrence's range and replace only that,
        // so nothing around it (spacing, paragraph marks, the other half of a
        // contraction) is touched.
        const hits = [];
        res = await withOccurrences(ctx, rec.occ, (r, o) => {
          const h = r.search(o.piece, { matchCase: true });
          h.load("text");
          hits.push([h, o]);
        });
        await ctx.sync();
        for (const [h, o] of hits) {
          const hit = h.items.find((x) => clean(x.text) === o.piece);
          if (hit) { hit.insertText(replacement, "Replace"); replaced++; }
          else res.stale++;
        }
        await ctx.sync();
      });
      res.done = replaced;
      setStatus("Replaced " + res.done + (res.stale ? " (" + res.stale + " skipped because the document changed)" : "") + ". Checking again…");
      setBusy(false);
      await checkDocument();
      return;
    } catch (e) { reportError(e); }
    setBusy(false);
  }

  // The "everywhere" list lives in this add-in's browser storage; the "this document"
  // list lives in the document's own add-in settings and is saved with the file.
  function allIgnored() { return state.personal.concat(state.docIgnored); }

  function docSettings() {
    try { return Office.context.document.settings; } catch (e) { return null; }
  }
  function loadDocIgnored() {
    const st = docSettings();
    if (!st) return [];
    try {
      let v = st.get("yc.ignored");
      if (typeof v === "string") v = JSON.parse(v);
      if (Array.isArray(v)) return v.map((x) => YiddishChecker.nfc(String(x)));
    } catch (e) { /* treat as empty */ }
    return [];
  }
  function saveDocIgnored() {
    const st = docSettings();
    if (!st) return;
    try {
      if (state.docIgnored.length) st.set("yc.ignored", state.docIgnored);
      else st.remove("yc.ignored");
      st.saveAsync(() => { /* saved with the document */ });
    } catch (e) { /* the list still works until the pane is closed */ }
  }
  function persistIgnored(scope) {
    if (scope === "doc") saveDocIgnored(); else lsSet("yc.personal", state.personal);
    state.checker.setPersonal(allIgnored());
    renderIgnored();
  }

  function addIgnored(word, scope) {
    const w = YiddishChecker.nfc(word);
    const list = scope === "doc" ? state.docIgnored : state.personal;
    if (list.indexOf(w) < 0) list.push(w);
    persistIgnored(scope);
  }

  function renderIgnored() {
    $("ignCount").textContent = state.docIgnored.length + " in this document, " + state.personal.length + " everywhere";
    const box = $("ignList");
    box.textContent = "";
    [["doc", "This document", state.docIgnored], ["all", "Everywhere", state.personal]].forEach(([scope, title, list]) => {
      box.appendChild(el("div", { class: "hint", text: title + ":" }));
      if (!list.length) { box.appendChild(el("div", { class: "hint", text: "(none)" })); return; }
      list.slice().sort().forEach((w) => {
        box.appendChild(el("div", { class: "ign" }, [
          el("span", { class: "w", dir: "rtl", lang: "yi", text: w }),
          el("button", { class: "small", "data-act": "unignore", "data-scope": scope, "data-word": w, text: "Remove" }),
        ]));
      });
      box.appendChild(el("div", { class: "ign" }, [
        el("button", { class: "small", "data-act": "ign-clear", "data-scope": scope, text: "Remove all" }),
      ]));
    });
  }

  function onIgnoredClick(ev) {
    const btn = ev.target.closest("button");
    if (!btn) return;
    const act = btn.getAttribute("data-act");
    const scope = btn.getAttribute("data-scope") === "doc" ? "doc" : "all";
    if (act === "unignore") {
      const w = btn.getAttribute("data-word");
      if (scope === "doc") state.docIgnored = state.docIgnored.filter((x) => x !== w);
      else state.personal = state.personal.filter((x) => x !== w);
    } else if (act === "ign-clear") {
      if (scope === "doc") state.docIgnored = []; else state.personal = [];
    } else return;
    persistIgnored(scope);
    if (state.settings.auto) { requestFullAuto(300); setStatus("Ignored-words list updated. Checking again…"); }
    else setStatus("Ignored-words list updated. Run “Check document” again to see the effect.");
  }

  const scopeNote = (scope) => scope === "doc" ? "in this document" : "in every document, from now on";

  function showDiagnostics() {
    const el2 = $("diagLine");
    if (!el2) return;
    const bits = [];
    try {
      const d = Office.context.diagnostics;
      if (d) bits.push((d.host || "Office") + " " + (d.version || "?") + (d.platform ? " (" + d.platform + ")" : ""));
    } catch (e) { /* not available */ }
    const sup = (name, ver) => {
      try { return Office.context.requirements.isSetSupported(name, ver) ? "yes" : "no"; } catch (e) { return "unknown"; }
    };
    bits.push("shared runtime 1.1: " + sup("SharedRuntime", "1.1"));
    bits.push("WordApi 1.7: " + sup("WordApi", "1.7"));
    el2.textContent = "Diagnostics: " + bits.join("; ");
  }

  async function ignoreWord(rec, scope) {
    if (state.busy) return;
    setBusy(true);
    addIgnored(rec.word, scope);
    try {
      if (state.settings.highlight) {
        await runWord(async (ctx) => {
          await withOccurrences(ctx, rec.occ, (r) => { r.font.highlightColor = null; });
        });
      }
    } catch (e) { reportError(e); }
    state.results.delete(rec.word);
    renderResults();
    setStatus("“" + rec.word + "” will be treated as correct " + scopeNote(scope) + ".");
    setBusy(false);
  }

  // ------------------------------------------------- word under the cursor
  const cur = { word: null, status: null, suggestions: [] };
  let selTimer = null, selRunning = false, selAgain = false;
  let curSeq = 0;   // bumped whenever the panel is hidden or re-targeted, so late results are dropped

  function hideCurrent() {
    curSeq++;
    cur.word = null;
    $("current").style.display = "none";
  }

  function renderCurrent() {
    $("current").style.display = "block";
    $("curWord").textContent = cur.word;
    const b = $("curBadge");
    b.className = "badge " + cur.status;
    b.textContent = cur.status === "unknown" ? "not in list" : "points differ";
    const box = $("curSuggs");
    box.textContent = "";
    if (!cur.suggestions.length) { box.appendChild(el("small", { text: "No suggestions." })); return; }
    box.appendChild(el("small", { text: "Replace with:" }));
    cur.suggestions.forEach((sg) => {
      box.appendChild(el("button", { class: "small w", dir: "rtl", lang: "yi", "data-act": "cur-replace", "data-with": sg, text: sg }));
    });
  }

  /**
   * Inside a Word.run: find the word at the cursor (or the word that is selected).
   * Returns { piece, token } where token is the Word range of the word, or null.
   */
  async function locateWordAtSelection(ctx, withToken) {
    const sel = ctx.document.getSelection();
    const para = sel.paragraphs.getFirst();
    const toCursor = para.getRange("Start").expandTo(sel.getRange("Start"));
    const toks = withToken ? wordRanges(para) : null;
    sel.load("text");
    para.load("text");
    toCursor.load("text");
    if (toks) toks.load("text");
    await ctx.sync();

    const selText = sel.text || "";
    if (selText.length > 60 || /[\r\n]/.test(selText)) return null;
    const collapsed = selText.length === 0;
    const ptext = clean(para.text);
    const offset = clean(toCursor.text).length;
    const piece = state.checker.checkText(ptext).find((p) =>
      collapsed ? (offset >= p.start && offset <= p.end) : (offset >= p.start && offset < p.end));
    if (!piece || piece.clitic) return null;
    if (!toks) return { piece, token: null };   // display only: no need for Word's word ranges

    // The word range that contains the piece (tokens appear in paragraph order).
    let pos = 0, token = null;
    for (const t of toks.items) {
      const ct = clean(t.text);
      if (!ct) continue;
      const idx = ptext.indexOf(ct, pos);
      if (idx < 0) continue;
      pos = idx + ct.length;
      if (piece.start >= idx && piece.end <= idx + ct.length) { token = t; break; }
    }
    return { piece, token };
  }

  // Refresh the word-under-cursor panel only (no automatic check).
  function onCursorMoved() {
    if (selTimer) clearTimeout(selTimer);
    selTimer = setTimeout(refreshCurrentWord, 350);
  }
  function onSelectionChanged() {
    onCursorMoved();
    scheduleAuto();
  }

  async function refreshCurrentWord() {
    if (!state.listLoaded || state.busy || state.settings.suggest === false) return;
    if (selRunning) { selAgain = true; return; }
    selRunning = true;
    try {
      const loc = await runWord(async (ctx) => {
        const l = await locateWordAtSelection(ctx, false);
        return l ? { text: l.piece.text, status: l.piece.status } : null;
      });
      if (!loc || loc.status === "ok") { hideCurrent(); }
      else {
        const word = YiddishChecker.nfc(loc.text);
        if (word !== cur.word) {
          curSeq++;
          cur.word = word;
          cur.suggestions = state.checker.suggest(word, 6);
        }
        cur.status = loc.status;
        renderCurrent();
      }
    } catch (e) {
      hideCurrent();
    } finally {
      selRunning = false;
      if (selAgain) { selAgain = false; onCursorMoved(); }
    }
  }

  async function replaceHere(replacement) {
    if (state.busy || !cur.word) return;
    const want = cur.word;
    let done = false;
    try {
      await runWord(async (ctx) => {
        const loc = await locateWordAtSelection(ctx, true);
        if (!loc || !loc.token || YiddishChecker.nfc(loc.piece.text) !== want) return;
        const h = loc.token.search(loc.piece.text, { matchCase: true });
        h.load("text");
        await ctx.sync();
        const hit = h.items.find((x) => clean(x.text) === loc.piece.text);
        if (!hit) return;
        const r = hit.insertText(replacement, "Replace");
        r.font.highlightColor = null;
        await ctx.sync();
        done = true;
      });
      if (done && state.settings.auto) scheduleAuto(500);
      setStatus(done ? (state.settings.auto ? "Replaced." : "Replaced. Run “Check document” again to refresh the list.") : "The cursor has moved. Click the word again.");
    } catch (e) { reportError(e); }
  }

  async function ignoreHere(scope) {
    if (!cur.word) return;
    const w = cur.word;
    const rec = state.results.get(w);
    if (rec) { await ignoreWord(rec, scope); hideCurrent(); return; }
    addIgnored(w, scope);
    try {
      if (state.settings.highlight) {
        await runWord(async (ctx) => {
          const loc = await locateWordAtSelection(ctx, true);
          if (!loc || !loc.token) return;
          const h = loc.token.search(loc.piece.text, { matchCase: true });
          h.load("text");
          await ctx.sync();
          const hit = h.items.find((x) => clean(x.text) === loc.piece.text);
          if (hit) { hit.font.highlightColor = null; await ctx.sync(); }
        });
      }
    } catch (e) { /* the word is ignored either way */ }
    hideCurrent();
    setStatus("“" + w + "” will be treated as correct " + scopeNote(scope) + ". Other highlights of it clear on the next check.");
  }

  function onCurrentClick(ev) {
    const btn = ev.target.closest("button");
    if (!btn) return;
    const act = btn.getAttribute("data-act");
    if (act === "cur-replace") replaceHere(btn.getAttribute("data-with"));
    else if (act === "cur-ignore") ignoreHere("all");
    else if (act === "cur-ignore-doc") ignoreHere("doc");
  }

  function describeError(e) {
    let msg = (e && (e.message || e.code)) ? String(e.message || e.code) : String(e);
    const d = e && e.debugInfo;
    if (d && d.errorLocation) msg += " in " + d.errorLocation;
    else if (e && e.code && e.message && String(e.message) !== String(e.code)) msg = e.code + ": " + msg;
    return msg;
  }

  function reportError(e) {
    console.error(e);
    setStatus("Error: " + describeError(e));
  }

  // ----------------------------------------------------------------- events
  async function onResultsClick(ev) {
    const btn = ev.target.closest("button");
    if (!btn) return;
    const row = btn.closest(".row");
    const rec = row && state.results.get(row.getAttribute("data-word"));
    if (!rec) return;
    const act = btn.getAttribute("data-act");
    if (act === "go") await goToNext(rec);
    else if (act === "ignore") await ignoreWord(rec, "all");
    else if (act === "ignore-doc") await ignoreWord(rec, "doc");
    else if (act === "replace") await replaceAll(rec, btn.getAttribute("data-with"));
    else if (act === "sugg") {
      if (!rec.suggestions) {
        setStatus("Looking up suggestions…");
        await tick();
        rec.suggestions = state.checker.suggest(rec.word, 6);
        setStatus("");
      }
      renderSuggestions(rec);
    }
  }

  function initInner() {
    if (!Office.context.requirements.isSetSupported("WordApi", "1.3")) {
      setStatus("This version of Word is too old for this add-in (needs WordApi 1.3).");
      return;
    }
    state.settings = Object.assign(state.settings, lsGet("yc.settings", {}));
    state.personal = lsGet("yc.personal", []);
    state.docIgnored = loadDocIgnored();
    showDiagnostics();
    writeSettingsToUI();
    applySettingsToChecker();

    $("btnCheck").addEventListener("click", checkDocument);
    $("btnClear").addEventListener("click", clearHighlights);
    $("btnLoad").addEventListener("click", () => {
      $("fileHint").style.display = "block";
      $("fileInput").click();
    });
    $("fileInput").addEventListener("change", async (ev) => {
      const f = ev.target.files && ev.target.files[0];
      if (!f) return;
      setBusy(true);
      await useListText(await f.text(), f.name, true);
    });
    ["optHighlight", "optIgnorePoints", "optFold", "optClitics", "optAuto", "optSuggest"].forEach((id) =>
      $(id).addEventListener("change", readSettingsFromUI));
    $("results").addEventListener("click", onResultsClick);
    $("current").addEventListener("click", onCurrentClick);
    $("ignList").addEventListener("click", onIgnoredClick);
    $("btnIgn").addEventListener("click", () => {
      const box = $("ignList");
      const show = box.style.display !== "block";
      box.style.display = show ? "block" : "none";
      $("btnIgn").textContent = show ? "Hide" : "Show";
    });
    renderIgnored();
    try {
      Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelectionChanged);
    } catch (e) { /* clicking words to see suggestions won't work, the rest still does */ }

    setBusy(true);
    loadWordList();
  }

  function init() {
    try { initInner(); }
    catch (e) { reportError(e); setStatus("The add-in failed to start: " + (e && e.message ? e.message : e)); }
  }

  if (typeof Office === "undefined") {
    setStatus("Office.js did not load, so the add-in can't start. Check your internet connection and reopen the pane.");
    return;
  }
  // ---- ribbon command "Check now" -------------------------------------------------
  // With a shared runtime this runs in the same page as the pane (open or not), so it
  // uses the same word list, settings and ignore lists, and the pane stays as it is.
  async function checkNowCommand(event) {
    commandMode = true;       // this page only runs the command: no automatic checks of its own
    cancelAuto();
    let showPane = false;
    try {
      const t0 = Date.now();
      while ((!state.listLoaded || state.busy) && Date.now() - t0 < 20000) {
        await new Promise((r) => setTimeout(r, 200));
      }
      if (!state.listLoaded || state.busy) showPane = true;     // word list not ready: let the pane explain
      else {
        // "Check now" always highlights, even if the pane's highlight setting is off (this
        // page's copy of the setting is not saved), because otherwise nothing would show.
        state.settings.highlight = true;
        await checkDocument(true);
        if (!lastCheckOk) showPane = true;
      }
    } catch (e) {
      showPane = true;
    }
    if (showPane) {
      try { await Office.addin.showAsTaskpane(); } catch (e) { /* the pane could not be shown */ }
    }
    event.completed();
  }

  let actionsRegistered = false;
  function registerActions() {
    if (actionsRegistered) return;
    try {
      if (Office.actions && Office.actions.associate) {
        Office.actions.associate("checkNow", checkNowCommand);
        actionsRegistered = true;
      }
    } catch (e) { /* no shared runtime: the ribbon button just won't be available */ }
  }
  registerActions();

  let started = false;
  setTimeout(() => {
    if (!started) setStatus("Still waiting for Office to start the add-in… If this stays, close and reopen the pane.");
  }, 10000);
  Office.onReady((info) => {
    started = true;
    window.__ycStarted = true;
    registerActions();
    if (info.host === Office.HostType.Word) init();
    else { $("app").style.display = "none"; $("unsupported").style.display = "block"; }
  });
})();

/* taskpane.js — Word task pane for the Yiddish word-list checker. */
/* global Office, Word, YiddishChecker */
"use strict";

(function () {
  window.__ycScriptRan = true;
  window.__ycBuild = 3;
  const WORDLIST_URL = "yiddish.uspell.dat";   // looked for next to taskpane.html, wherever it is hosted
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

  const state = {
    checker: new YiddishChecker.Checker(),
    settings: { highlight: true, ignorePoints: false, fold: false, clitics: "ס,מ" },
    personal: [],
    results: new Map(),   // word -> { word, status, occ: [{p,t,token}], next: 0, suggestions: null }
    busy: false,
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
    c.setPersonal(state.personal);
  }

  function readSettingsFromUI() {
    state.settings.highlight = $("optHighlight").checked;
    state.settings.ignorePoints = $("optIgnorePoints").checked;
    state.settings.fold = $("optFold").checked;
    state.settings.clitics = $("optClitics").value;
    lsSet("yc.settings", state.settings);
    applySettingsToChecker();
    if (state.results.size) setStatus("Settings changed. Run “Check document” again to refresh the results.");
  }

  function writeSettingsToUI() {
    $("optHighlight").checked = state.settings.highlight;
    $("optIgnorePoints").checked = state.settings.ignorePoints;
    $("optFold").checked = state.settings.fold;
    $("optClitics").value = state.settings.clitics;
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
            el("button", { class: "small", "data-act": "ignore", title: "Treat this word as correct from now on", text: "Ignore" }),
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
  async function checkDocument() {
    if (state.busy || !state.listLoaded) return;
    setBusy(true);
    state.results = new Map();
    $("results").textContent = "";
    $("summary").textContent = "";
    const highlight = state.settings.highlight;
    const checker = state.checker;
    let words = 0;
    try {
      await Word.run(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load("items");
        await ctx.sync();
        const n = paras.items.length;
        for (let b = 0; b < n; b += BATCH) {
          const end = Math.min(n, b + BATCH);
          const cols = [];
          for (let i = b; i < end; i++) {
            const rc = paras.items[i].getTextRanges(DELIMS, true);
            rc.load("text");
            cols.push(rc);
          }
          await ctx.sync();

          // Classify every range; remember which ones need a highlight change.
          const todo = [];
          for (let i = b; i < end; i++) {
            const items = cols[i - b].items;
            for (let j = 0; j < items.length; j++) {
              const r = items[j];
              const text = clean(r.text);
              const pieces = checker.checkText(text);
              if (!pieces.length) continue;
              let worst = "ok";
              for (const p of pieces) {
                words++;
                if (p.clitic) continue;
                if (p.status === "ok") continue;
                if (p.status === "unknown") worst = "unknown";
                else if (worst !== "unknown") worst = "points";
                const key = YiddishChecker.nfc(p.text);
                let rec = state.results.get(key);
                if (!rec) { rec = { word: key, status: p.status, occ: [], next: 0, suggestions: null }; state.results.set(key, rec); }
                rec.occ.push({ p: i, t: j, token: text, piece: p.text });
              }
              if (highlight) { r.font.load("highlightColor"); todo.push([r, worst]); }
            }
          }
          if (highlight && todo.length) {
            await ctx.sync();
            for (const [r, worst] of todo) {
              const cur = (r.font.highlightColor || "").toUpperCase();
              const want = worst === "unknown" ? YELLOW : worst === "points" ? TURQUOISE : null;
              if (want) { if (cur !== want) r.font.highlightColor = want; }
              else if (cur === YELLOW || cur === TURQUOISE) r.font.highlightColor = null;
            }
            await ctx.sync();
          }
          setStatus("Checking… " + end + " of " + n + " paragraphs");
          await tick();
        }
      });
      setStatus("Checked " + words.toLocaleString() + " words.");
      renderResults();
    } catch (e) {
      reportError(e);
    }
    setBusy(false);
  }

  async function clearHighlights() {
    if (state.busy) return;
    setBusy(true);
    try {
      await Word.run(async (ctx) => {
        const paras = ctx.document.body.paragraphs;
        paras.load("items");
        await ctx.sync();
        const n = paras.items.length;
        for (let b = 0; b < n; b += BATCH) {
          const end = Math.min(n, b + BATCH);
          const cols = [];
          for (let i = b; i < end; i++) {
            const rc = paras.items[i].getTextRanges(DELIMS, true);
            rc.load("text");
            cols.push(rc);
          }
          await ctx.sync();
          const all = [];
          cols.forEach((rc) => rc.items.forEach((r) => { r.font.load("highlightColor"); all.push(r); }));
          await ctx.sync();
          for (const r of all) {
            const cur = (r.font.highlightColor || "").toUpperCase();
            if (cur === YELLOW || cur === TURQUOISE) r.font.highlightColor = null;
          }
          await ctx.sync();
          setStatus("Clearing… " + end + " of " + n + " paragraphs");
          await tick();
        }
      });
      setStatus("Highlights cleared.");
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
      const rc = paras.items[p].getTextRanges(DELIMS, true);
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
      await Word.run(async (ctx) => {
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
      await Word.run(async (ctx) => {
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

  async function ignoreWord(rec) {
    if (state.busy) return;
    setBusy(true);
    state.personal.push(rec.word);
    lsSet("yc.personal", state.personal);
    state.checker.setPersonal(state.personal);
    try {
      if (state.settings.highlight) {
        await Word.run(async (ctx) => {
          await withOccurrences(ctx, rec.occ, (r) => { r.font.highlightColor = null; });
        });
      }
    } catch (e) { reportError(e); }
    state.results.delete(rec.word);
    renderResults();
    setStatus("“" + rec.word + "” will be treated as correct from now on.");
    setBusy(false);
  }

  function reportError(e) {
    console.error(e);
    setStatus("Error: " + (e && e.message ? e.message : e));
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
    else if (act === "ignore") await ignoreWord(rec);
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
    ["optHighlight", "optIgnorePoints", "optFold", "optClitics"].forEach((id) =>
      $(id).addEventListener("change", readSettingsFromUI));
    $("results").addEventListener("click", onResultsClick);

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
  let started = false;
  setTimeout(() => {
    if (!started) setStatus("Still waiting for Office to start the add-in… If this stays, close and reopen the pane.");
  }, 10000);
  Office.onReady((info) => {
    started = true;
    window.__ycStarted = true;
    if (info.host === Office.HostType.Word) init();
    else { $("app").style.display = "none"; $("unsupported").style.display = "block"; }
  });
})();

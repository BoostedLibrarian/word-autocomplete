/* global Office, Word, Core, Search */
// Runs entirely inside Word. Reads the cursor for free, searches your knowledge
// pack locally for free, and calls Claude only when:
//   you've paused, you're at a natural break, the text changed,
//   it isn't cached, and the rate/daily limits allow it.

// localStorage wrapper (can be unavailable in some Office hosts)
const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch { return false; } },
  del(k) { try { localStorage.removeItem(k); } catch { /* ignore */ } },
};

const $ = (id) => document.getElementById(id);
const DEFAULTS = {
  enabled: true, idleMs: 1600, minWords: 20, minGap: 4, midSentence: false,
  maxPerHour: 120, dailyCap: 100000, model: "claude-haiku-5-5",
};
const LIMITS = { contextChars: 900, notesK: 3, noteChars: 380, minScore: 3 };
const MAX_TOKENS = { finish: 40, sentence: 80, paragraph: 200 };
const ASK = {
  finish: "Complete the current sentence only.",
  sentence: "Write the next sentence only.",
  paragraph: "Write the next paragraph (max 90 words).",
};
const SYSTEM =
  "You are an autocomplete engine inside Word. Continue the author's TEXT seamlessly in the same language, " +
  "voice, tense and citation style. Use NOTES only when relevant. When you draw on a note, cite it in the " +
  "author's style using the reference in its parentheses; quote only words that appear verbatim in the note. " +
  "Never invent sources, figures or quotes. Output only the continuation text.";

const S = store.get("ac-settings", {}); for (const k in DEFAULTS) if (!(k in S)) S[k] = DEFAULTS[k];
let pack = null, index = null;

const cache = new Core.LRU(60);
let current = null;          // { base, suggestion, sources, mode, verbatim }
let lastSig = "", lastChangeAt = 0, lastKey = "", dismissedKey = "";
let busy = false, inflight = null, lastCallAt = 0, callTimes = [];
const session = { calls: 0, tokens: 0, saved: 0 };

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) return setStatus("Open this add-in in Word.");
  bindUI();
  loadPack(store.get("ac-pack", null), false);
  renderSetup();
  renderUsage();
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => check());
  setInterval(() => { if (document.visibilityState === "visible") check(); }, 1000);
});

// ---------- knowledge pack (built by Claude from Notion + memory) ----------
function loadPack(p, persist) {
  if (!p || !Array.isArray(p.docs)) { pack = null; index = null; return false; }
  pack = p;
  index = new Search.BM25(p.docs);
  if (persist && !store.set("ac-pack", p)) setStatus("⚠ Couldn't save the pack; you may need to import it again next time.");
  const c = p.counts || {};
  const age = Math.floor((Date.now() - Date.parse(p.built_at)) / 864e5);
  $("kb").textContent = `Knowledge: ${p.docs.length} snippets` +
    (c.quote ? ` (${c.quote} quotes, ${c.paper || 0} papers)` : "") +
    ` · built ${isNaN(age) ? "?" : age === 0 ? "today" : age + " days ago"}` +
    (age > 30 ? " — ask Claude to refresh it" : "");
  return true;
}

function retrieve(text) {
  if (!index) return [];
  const hits = index.search(text.slice(-400), LIMITS.notesK);
  const top = hits[0]?.score || 0;
  return top >= LIMITS.minScore ? hits.filter((h) => h.score >= top * 0.4) : [];
}

// ---------- reading the document (local, free) ----------
async function readQuick() {
  return Word.run(async (ctx) => {
    const sel = ctx.document.getSelection();
    const para = sel.paragraphs.getFirst();
    const cb = para.getRange("Start").expandTo(sel.getRange("Start"));
    const ca = sel.getRange("End").expandTo(para.getRange("End"));
    sel.load("text"); cb.load("text"); ca.load("text");
    await ctx.sync();
    return { currentBefore: cb.text, after: ca.text.replace(/[\r\n]+$/, ""), hasSelection: sel.text.length > 0 };
  });
}

async function readFull(quick, maxChars = 1200) {
  return Word.run(async (ctx) => {
    const sel = ctx.document.getSelection();
    let prev = sel.paragraphs.getFirst().getPreviousOrNullObject();
    prev.load("text");
    await ctx.sync();
    const parts = [];
    let chars = quick.currentBefore.length, guard = 0;
    while (!prev.isNullObject && chars < maxChars && guard++ < 8) {
      if (prev.text.trim()) { parts.unshift(prev.text.trim()); chars += prev.text.length; }
      prev = prev.getPreviousOrNullObject();
      prev.load("text");
      await ctx.sync();
    }
    parts.push(quick.currentBefore);
    return { ...quick, before: parts.join("\n").slice(-maxChars) };
  });
}

// ---------- the gatekeeper ----------
async function check(force = false) {
  if (busy) return;
  busy = true;
  try {
    const q = await readQuick();

    // 1. Typing along with the suggestion? Trim it, no call.
    if (current) {
      const rest = Core.typedThrough(current.base, q.currentBefore, current.suggestion);
      if (rest !== null) {
        if (rest !== current.suggestion) {
          session.saved++;
          current = { ...current, base: q.currentBefore, suggestion: rest, verbatim: true };
          render(); renderUsage();
        }
        if (!force) return;
      } else { current = null; render(); }
    }

    // 2. Wait until the user pauses.
    const sig = q.currentBefore + "\u0000" + q.after;
    if (sig !== lastSig) { lastSig = sig; lastChangeAt = Date.now(); }
    if (!force && (!S.enabled || Date.now() - lastChangeAt < S.idleMs)) return;

    // 3. Only at natural breaks.
    if (!force && !Core.pickMode({ ...q, before: q.currentBefore }, { minWords: 0, midSentence: S.midSentence })) return;

    const full = await readFull(q);
    const mode = force ? (Core.pickMode(full, { minWords: 0, midSentence: true }) || "finish") : Core.pickMode(full, S);
    if (!mode) return;

    // 4. Dismissed / cached / already asked?
    const key = mode + "|" + Core.hash(full.before.slice(-600));
    if (!force && key === dismissedKey) return;
    const hit = !force && cache.get(key);
    if (hit) { lastKey = key; session.saved++; show(full, mode, hit); renderUsage(); return; }
    if (!force && key === lastKey) return;
    lastKey = key;

    // 5. Limits.
    const key_ = store.get("ac-key", "");
    if (!key_) { renderSetup(); return setStatus("Add your API key to start."); }
    const now = Date.now();
    callTimes = callTimes.filter((t) => now - t < 3600e3);
    if (!force && (now - lastCallAt < S.minGap * 1000 || callTimes.length >= S.maxPerHour)) {
      lastKey = ""; return setStatus("Rate limit — waiting…");
    }
    const today = usageToday();
    if (today.tokens >= S.dailyCap) return setStatus("Daily token limit reached (change it in Settings).");

    // 6. Call Claude.
    lastCallAt = now; callTimes.push(now);
    if (inflight) inflight.abort();
    inflight = new AbortController();
    setStatus("Thinking…");
    const result = await callClaude(key_, full.before, mode, inflight.signal);
    if (!result.suggestion) { setStatus("No suggestion."); return; }
    cache.set(key, result);
    show(full, mode, result);
  } catch (e) {
    if (e.name !== "AbortError") setStatus("⚠ " + e.message);
  } finally {
    busy = false;
  }
}

async function callClaude(apiKey, text, mode, signal) {
  const notes = retrieve(text);
  const notesBlock = notes.length
    ? "NOTES:\n" + notes.map((n, i) => `[${i + 1}] (${n.c || n.t}) ${n.x.slice(0, LIMITS.noteChars)}`).join("\n") + "\n\n"
    : "";
  const profile = (pack && pack.profile) ? `\nAuthor: ${pack.profile.slice(0, 300)}` : "";
  const res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST",
    signal,
    headers: {
      "x-api-key": apiKey,
      "anthropic-version": "2023-06-01",
      "anthropic-dangerous-direct-browser-access": "true",
      "content-type": "application/json",
    },
    body: JSON.stringify({
      model: S.model,
      max_tokens: MAX_TOKENS[mode],
      system: SYSTEM + profile,
      stop_sequences: mode === "paragraph" ? ["\n\n"] : ["\n"],
      messages: [{ role: "user", content: `${notesBlock}TEXT:\n${text.slice(-LIMITS.contextChars)}\n\n${ASK[mode]}` }],
    }),
  });
  const data = await res.json();
  if (!res.ok) {
    if (res.status === 401) { store.del("ac-key"); renderSetup(); }
    throw new Error(data.error?.message || `API error ${res.status}`);
  }
  const used = (data.usage?.input_tokens || 0) + (data.usage?.output_tokens || 0);
  session.calls++; session.tokens += used; addUsage(used); renderUsage();
  const suggestion = (data.content || []).filter((b) => b.type === "text").map((b) => b.text).join("").trim();
  const seen = new Set();
  const sources = notes.filter((n) => { const k = n.c || n.t; if (seen.has(k)) return false; seen.add(k); return true; })
    .map((n) => ({ title: n.c || n.t, url: n.u }));
  return { suggestion, sources };
}

function show(full, mode, { suggestion, sources }) {
  current = { base: full.currentBefore, suggestion, sources, mode, verbatim: false };
  render();
  setStatus("Suggestion ready.");
}

// ---------- inserting ----------
async function accept(onlyFirst) {
  if (!current) return;
  const text = onlyFirst ? Core.firstSentence(current.suggestion) : current.suggestion;
  try {
    await Word.run(async (ctx) => {
      const sel = ctx.document.getSelection();
      const cb = sel.paragraphs.getFirst().getRange("Start").expandTo(sel.getRange("Start"));
      cb.load("text");
      await ctx.sync();
      const ins = current.verbatim ? text : Core.joinText(cb.text, text); // verbatim: continuing a word you started
      sel.insertText(ins, Word.InsertLocation.end).select(Word.SelectionMode.end);
      await ctx.sync();
    });
    if (onlyFirst && text.length < current.suggestion.length) {
      const q = await readQuick();
      current = { ...current, base: q.currentBefore, suggestion: current.suggestion.slice(text.length), verbatim: true };
      lastSig = q.currentBefore + "\u0000" + q.after;
    } else {
      current = null;
    }
    render();
  } catch (e) { setStatus("⚠ " + e.message); }
}

// ---------- usage ----------
function usageToday() {
  const d = new Date().toISOString().slice(0, 10);
  const u = store.get("ac-usage", {});
  return u.date === d ? u : { date: d, tokens: 0, calls: 0 };
}
function addUsage(tokens) {
  const u = usageToday(); u.tokens += tokens; u.calls++; store.set("ac-usage", u);
}

// ---------- UI ----------
function render() {
  $("card").classList.toggle("hidden", !current);
  if (!current) return;
  $("mode").textContent = { finish: "Finish sentence", sentence: "Next sentence", paragraph: "Next paragraph" }[current.mode];
  $("suggestion").textContent = current.suggestion;
  $("acceptOne").classList.toggle("hidden", Core.firstSentence(current.suggestion).length >= current.suggestion.trim().length);
  const box = $("sources");
  box.innerHTML = "";
  (current.sources || []).forEach((s, i) => {
    if (i === 0) box.append("From: "); else box.append(" · ");
    const el = document.createElement(s.url ? "a" : "span");
    el.textContent = s.title;
    if (s.url) { el.href = s.url; el.target = "_blank"; el.rel = "noopener"; }
    box.append(el);
  });
}

function renderSetup() {
  const hasKey = !!store.get("ac-key", ""), hasPack = !!pack;
  $("setup").classList.toggle("hidden", hasKey && hasPack);
  $("stepKey").classList.toggle("done", hasKey);
  $("stepPack").classList.toggle("done", hasPack);
  if (hasKey && hasPack) setStatus(S.enabled ? "Watching. Pause at the end of a sentence or on a new line." : "Auto is off. Use “Suggest now”.");
  else if (hasKey) setStatus("Works without a pack too, but suggestions won't use your notes.");
  else setStatus("Two quick steps to finish setup.");
}

function setStatus(t) { $("status").textContent = t; }

function renderUsage() {
  const t = usageToday();
  $("usage").textContent = `Session: ${session.calls} calls, ${session.tokens.toLocaleString()} tokens, ${session.saved} free reuses · ` +
    `Today: ${t.tokens.toLocaleString()} / ${Number(S.dailyCap).toLocaleString()} tokens`;
}

function bindUI() {
  const save = () => store.set("ac-settings", S);
  $("enabled").checked = S.enabled;
  for (const id of ["idleMs", "minWords", "minGap", "dailyCap", "model"]) $(id).value = S[id];
  $("midSentence").checked = S.midSentence;
  $("enabled").onchange = (e) => { S.enabled = e.target.checked; save(); renderSetup(); };
  $("idleMs").onchange = (e) => { S.idleMs = Math.max(600, +e.target.value); save(); };
  $("minWords").onchange = (e) => { S.minWords = Math.max(0, +e.target.value); save(); };
  $("minGap").onchange = (e) => { S.minGap = Math.max(1, +e.target.value); save(); };
  $("dailyCap").onchange = (e) => { S.dailyCap = Math.max(1000, +e.target.value); save(); renderUsage(); };
  $("model").onchange = (e) => { S.model = e.target.value; save(); };
  $("midSentence").onchange = (e) => { S.midSentence = e.target.checked; save(); };

  $("saveKey").onclick = () => {
    const k = $("apiKey").value.trim();
    if (!/^sk-ant-/.test(k)) return setStatus("That doesn't look like a Claude API key (it starts with sk-ant-).");
    store.set("ac-key", k); $("apiKey").value = ""; renderSetup();
  };
  $("changeKey").onclick = () => { store.del("ac-key"); renderSetup(); };
  const pick = () => $("packFile").click();
  $("importPack").onclick = pick;
  $("replacePack").onclick = pick;
  $("packFile").onchange = async (e) => {
    const f = e.target.files[0];
    if (!f) return;
    try {
      const p = JSON.parse(await f.text());
      if (!String(p.format || "").startsWith("word-autocomplete-pack")) throw new Error("not a knowledge pack");
      loadPack(p, true); cache.m.clear(); renderSetup();
      setStatus(`Imported ${p.docs.length} snippets.`);
    } catch (err) { setStatus("⚠ Couldn't import: " + err.message); }
    e.target.value = "";
  };

  $("accept").onclick = () => accept(false);
  $("acceptOne").onclick = () => accept(true);
  $("dismiss").onclick = () => { dismissedKey = lastKey; current = null; render(); setStatus("Dismissed."); };
  $("regen").onclick = () => { current = null; render(); check(true); };
  $("now").onclick = () => { current = null; render(); check(true); };
}

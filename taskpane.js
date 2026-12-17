/* global Office, Word, Core, Search */
// Runs entirely inside Word.
// Every time you pause, it reads where you are in the document (free), finds the
// most relevant notes from your knowledge pack (free), and asks Claude for three
// different ways to continue. Click one to insert it, or keep typing to ignore them.

const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v === null ? d : JSON.parse(v); } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); return true; } catch { return false; } },
  del(k) { try { localStorage.removeItem(k); } catch { /* ignore */ } },
};
const $ = (id) => document.getElementById(id);

const DEFAULTS = {
  enabled: true, idleMs: 1500, minGap: 5, maxPerHour: 150,
  dailyCap: 300000, model: "claude-haiku-5-5",
};
const MIN_WORDS = 4; // enough to start a fresh document
const LIMITS = {
  sectionChars: 1400,   // current section up to the cursor (~300 tokens)
  afterChars: 300,      // what already follows the cursor, so it isn't repeated
  earlierInline: 1500,  // short documents: send earlier text as-is
  notesK: 5, noteChars: 330, minScore: 2.5,
  gistEvery: 2500,      // refresh the running summary after this many new characters
  gistMinGapMs: 90e3,
};
const SYSTEM =
  "You are a writing partner inside Microsoft Word for an academic author. Offer exactly 3 genuinely different " +
  "ways to continue from the cursor, e.g. adding evidence from a note, a definition, a contrast or counterpoint, " +
  "an implication, a transition to the next point. Ground them in NOTES where relevant and cite as the note's " +
  "parentheses show, in the author's citation style; quote only words that appear verbatim in a note. Never invent " +
  "sources, figures or quotes. Match the author's voice. Do not repeat what is already in the document or in " +
  "TEXT AFTER CURSOR. If the cursor is mid-sentence, each option first completes that sentence. Each option is 1-2 " +
  "sentences, or up to 70 words when starting a new paragraph. Return them with the offer_options tool; each label " +
  "is 1-3 words naming the move (Evidence, Definition, Counterpoint, Example, Implication, Transition…) and each text " +
  "is ONLY the new words that come after the cursor (▌): never repeat any words that are already before it.";
const TOOL = {
  name: "offer_options",
  description: "Offer exactly 3 alternative continuations for the author to choose from.",
  input_schema: {
    type: "object",
    properties: { options: { type: "array", minItems: 3, maxItems: 3, items: {
      type: "object", properties: {
        label: { type: "string", description: "1-3 words naming the move" },
        text: { type: "string", description: "Only the new words inserted at the cursor, continuing directly from the last word before it. Never restate earlier text." },
      }, required: ["label", "text"] } } },
    required: ["options"],
  },
};

const S = store.get("ac-settings", {}); for (const k in DEFAULTS) if (!(k in S)) S[k] = DEFAULTS[k];
let pack = null, index = null;

const cache = new Core.LRU(40);
let shown = null;            // { base, alts:[{label,text,sources,verbatim}], newPara }
let lastSig = "", lastChangeAt = 0, lastKey = "", dismissedKey = "";
let busy = false, inflight = null, lastCallAt = 0, callTimes = [];
let gist = { text: "", covered: 0, at: 0 }, gistBusy = false;
const session = { calls: 0, tokens: 0, saved: 0 };

Office.onReady((info) => {
  if (info.host !== Office.HostType.Word) return setStatus("Open this add-in in Word.");
  window.addEventListener("error", (e) => setStatus("⚠ " + e.message));
  window.addEventListener("unhandledrejection", (e) => setStatus("⚠ " + (e.reason && e.reason.message || e.reason)));
  bindUI();
  loadPack(store.get("ac-pack", null), false);
  loadGist();
  renderSetup();
  renderUsage();
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => tick());
  setInterval(() => tick(), 700);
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

function retrieve(query, docText) {
  if (!index) return [];
  const hits = index.search(query, 12);
  const top = hits[0]?.score || 0;
  if (top < LIMITS.minScore) return [];
  const lower = docText.toLowerCase();
  // drop quotes already pasted into the document
  const fresh = hits.filter((h) => h.score >= top * 0.3 &&
    !(h.k === "quote" && lower.includes(h.x.replace(/^"/, "").slice(0, 60).toLowerCase())));
  return Core.diversify(fresh, LIMITS.notesK);
}

// ---------- running summary of the document (stored inside the .docx) ----------
function loadGist() {
  try { const g = Office.context.document.settings.get("ac-gist"); if (g && typeof g.text === "string") gist = g; } catch { /* ignore */ }
}
function saveGist() {
  try { Office.context.document.settings.set("ac-gist", gist); Office.context.document.settings.saveAsync(() => {}); } catch { /* ignore */ }
}

async function maybeUpdateGist(earlier) {
  if (gistBusy || earlier.length < LIMITS.earlierInline) return;
  if (earlier.length < gist.covered) gist.covered = Math.min(gist.covered, earlier.length); // text was deleted
  if (earlier.length - gist.covered < LIMITS.gistEvery || Date.now() - gist.at < LIMITS.gistMinGapMs) return;
  const apiKey = store.get("ac-key", "");
  if (!apiKey || usageToday().tokens >= S.dailyCap) return;
  gistBusy = true;
  try {
    const fresh = earlier.slice(gist.covered).slice(-6000);
    const user = (gist.text ? `CURRENT SUMMARY:\n${gist.text}\n\n` : "") + `NEW TEXT:\n${fresh}\n\n` +
      "Update the summary of this document so far: its topic, argument, what each section covers, sources cited. " +
      "Max 120 words, plain prose, no preamble.";
    const data = await claude(apiKey, { model: "claude-haiku-5-5", max_tokens: 200, messages: [{ role: "user", content: user }] });
    const text = textOf(data);
    if (text) { gist = { text, covered: earlier.length, at: Date.now() }; saveGist(); }
  } catch { /* summary is best-effort */ } finally { gistBusy = false; }
}

// ---------- reading the document (local, free) ----------
async function readQuick() {
  return Word.run(async (ctx) => {
    const sel = ctx.document.getSelection();
    const para = sel.paragraphs.getFirst();
    const cb = para.getRange("Start").expandTo(sel.getRange("Start"));
    sel.load("text"); cb.load("text");
    await ctx.sync();
    return { currentBefore: cb.text, hasSelection: sel.text.length > 0 };
  });
}

async function readFull() {
  return Word.run(async (ctx) => {
    const doc = ctx.document;
    const sel = doc.getSelection();
    const curPara = sel.paragraphs.getFirst();
    const cb = curPara.getRange("Start").expandTo(sel.getRange("Start"));
    const ca = sel.getRange("End").expandTo(sel.paragraphs.getLast().getRange("End"));
    const next = sel.paragraphs.getLast().getNextOrNullObject();
    const paras = doc.body.getRange("Start").expandTo(sel.getRange("Start")).paragraphs;
    cb.load("text"); ca.load("text"); next.load("text"); sel.load("text");
    paras.load("items/text,items/styleBuiltIn");
    await ctx.sync();

    const items = paras.items.map((p) => ({ text: p.text, h: /^(Heading[1-3]|Title)$/.test(p.styleBuiltIn || "") }));
    if (items.length) items[items.length - 1] = { text: cb.text, h: false }; // current paragraph: only up to cursor
    let lastH = -1;
    items.forEach((p, i) => { if (p.h && i < items.length - 1) lastH = i; });
    const headings = items.filter((p, i) => p.h && i < items.length - 1).map((p) => p.text.trim()).filter(Boolean);
    const join = (arr) => arr.map((p) => p.text.trim()).filter(Boolean).join("\n");
    let earlier = join(items.slice(0, Math.max(lastH, 0)));
    let section = join(items.slice(lastH + 1, -1));
    if (section.length > LIMITS.sectionChars * 1.5) { // long section or no headings: older part goes to "earlier"
      const cut = section.length - LIMITS.sectionChars;
      earlier = (earlier ? earlier + "\n" : "") + section.slice(0, cut);
      section = section.slice(cut);
    }
    const before = (section ? section + "\n" : "") + cb.text;
    const after = (ca.text.replace(/[\r\n]+$/, "") + (next.isNullObject ? "" : "\n" + next.text)).trim();
    return {
      currentBefore: cb.text, hasSelection: sel.text.length > 0,
      before, after, earlier, headings,
      currentHeading: lastH >= 0 ? items[lastH].text.trim() : "",
      allText: join(items),
    };
  });
}

// ---------- the loop: runs every 0.7 s, costs nothing until you pause ----------
let ticks = 0;
function why(r) { const el = $("dbg"); if (el) el.textContent = `Check #${ticks}: ${r} (${new Date().toLocaleTimeString()})`; }
async function tick(force = false) {
  if (busy) { why("busy"); return; }
  busy = true; ticks++;
  try {
    const q = await readQuick();

    // Typing along with an option? Keep the matching ones, no call.
    if (shown) {
      const kept = Core.typedThroughAll(shown.base, q.currentBefore, shown.alts);
      const typed = q.currentBefore !== shown.base;
      if (kept.length && typed) {
        session.saved++;
        shown = { ...shown, base: q.currentBefore, alts: kept };
        renderAlts(); renderUsage();
      } else if (typed) {
        $("alts").classList.add("stale"); // fade until the next pause brings fresh options
      }
    }

    const sig = q.currentBefore + "\u0000" + q.hasSelection;
    if (sig !== lastSig) { lastSig = sig; lastChangeAt = Date.now(); if (!force) return why("you're typing"); }
    if (!force && (!S.enabled || Date.now() - lastChangeAt < S.idleMs)) return why(S.enabled ? "waiting for pause" : "switched off");
    if (!force && shown && !$("alts").classList.contains("stale")) return why("options shown"); // current options still valid

    const full = await readFull();
    if (!force && !Core.readyToSuggest(full, MIN_WORDS)) return why(`not ready (words: ${Core.countWords(full.before)}, ends: ${JSON.stringify(full.currentBefore.slice(-3))})`);

    const key = Core.hash(full.before.slice(-800) + "|" + full.after.slice(0, 100));
    if (!force && key === dismissedKey) return why("dismissed");
    const hit = !force && cache.get(key);
    if (hit) { lastKey = key; session.saved++; show(full, hit); renderUsage(); return; }
    if (!force && key === lastKey) return why("already suggested here");

    const apiKey = store.get("ac-key", "");
    if (!apiKey) { renderSetup(); return why("no API key"); }
    const now = Date.now();
    callTimes = callTimes.filter((t) => now - t < 3600e3);
    if (!force && (now - lastCallAt < S.minGap * 1000 || callTimes.length >= S.maxPerHour)) return why("rate limit"); // try next tick
    if (usageToday().tokens >= S.dailyCap) return setStatus("Daily token limit reached (change it in Settings).");

    lastKey = key; lastCallAt = now; callTimes.push(now);
    if (inflight) inflight.abort();
    inflight = new AbortController();
    setStatus("Thinking…"); why("calling Claude");
    const result = await suggest(apiKey, full, inflight.signal);
    if (!result.alts.length) { setStatus("No suggestions this time."); return; }
    cache.set(key, result);
    show(full, result);
    maybeUpdateGist(full.earlier);
  } catch (e) {
    why("error: " + (e.message || e));
    if (e.name !== "AbortError") setStatus("⚠ " + (e.message || e) + (e.debugInfo ? " — " + JSON.stringify(e.debugInfo).slice(0, 200) : ""));
  } finally {
    busy = false;
  }
}

async function suggest(apiKey, full, signal) {
  const docContext = full.earlier.length <= LIMITS.earlierInline
    ? (full.earlier ? `EARLIER IN THE DOCUMENT:\n${full.earlier}\n\n` : "")
    : (gist.text ? `DOCUMENT SO FAR (summary):\n${gist.text}\n\n` : `EARLIER IN THE DOCUMENT (end):\n${full.earlier.slice(-LIMITS.earlierInline)}\n\n`);
  const outline = full.headings.length
    ? "OUTLINE: " + full.headings.slice(-12).map((h) => h.slice(0, 60)).join(" > ") + "  (cursor is in the last section)\n\n" : "";
  const notes = retrieve(`${full.currentHeading} ${full.before.slice(-500)}`, full.allText);
  const notesBlock = notes.length
    ? "NOTES:\n" + notes.map((n, i) => `[${i + 1}] (${n.c || n.t}) ${n.x.slice(0, LIMITS.noteChars)}`).join("\n") + "\n\n" : "";
  const newPara = full.currentBefore.trim() === "";
  const user = docContext + outline + notesBlock +
    `CURRENT SECTION, UP TO THE CURSOR:\n${full.before.slice(-LIMITS.sectionChars)}${newPara ? "\n[cursor is on a new empty paragraph]" : "▌"}\n\n` +
    (full.after ? `TEXT AFTER CURSOR:\n${full.after.slice(0, LIMITS.afterChars)}\n\n` : "") +
    "Give the 3 options now.";
  const profile = pack && pack.profile ? `\nAuthor: ${pack.profile.slice(0, 300)}` : "";

  const data = await claude(apiKey, {
    model: S.model, max_tokens: newPara ? 480 : 360,
    system: SYSTEM + profile,
    tools: [TOOL], tool_choice: { type: "tool", name: "offer_options" },
    messages: [{ role: "user", content: user }],
  }, signal);
  const call = (data.content || []).find((b) => b.type === "tool_use");
  let raw = call && call.input && Array.isArray(call.input.options)
    ? call.input.options.filter((o) => o && o.text).map((o) => ({ label: String(o.label || "Option").trim(), text: String(o.text).trim() }))
    : Core.parseAlternatives(textOf(data));
  if (!raw.length) why("couldn't read reply: " + JSON.stringify(data.content || []).slice(0, 160));
  raw = raw.map((a) => ({ ...a, text: Core.stripOverlap(full.before, a.text).trim() })).filter((a) => a.text);
  const alts = raw.slice(0, 3).map((a) => ({
    ...a,
    sources: notes.filter((n) => { const author = (n.c || "").split(/[\s(]/)[0]; return author.length > 2 && a.text.includes(author); })
      .map((n) => ({ title: n.c, url: n.u })),
  }));
  return { alts, newPara };
}

async function claude(apiKey, body, signal) {
  const res = await fetch("https://api.anthropic.com/v1/messages", {
    method: "POST", signal,
    headers: {
      "x-api-key": apiKey,
      "anthropic-version": "2023-06-01",
      "anthropic-dangerous-direct-browser-access": "true",
      "content-type": "application/json",
    },
    body: JSON.stringify(body),
  });
  const data = await res.json();
  if (!res.ok) {
    if (res.status === 401) { store.del("ac-key"); renderSetup(); }
    throw new Error(data.error?.message || `API error ${res.status}`);
  }
  const used = (data.usage?.input_tokens || 0) + (data.usage?.output_tokens || 0);
  session.calls++; session.tokens += used; addUsage(used); renderUsage();
  return data;
}
const textOf = (data) => (data.content || []).filter((b) => b.type === "text").map((b) => b.text).join("").trim();

function show(full, result) {
  shown = { base: full.currentBefore, alts: result.alts.map((a) => ({ ...a, verbatim: false })), newPara: result.newPara };
  renderAlts();
  setStatus("Click an option to insert it, or keep typing.");
}

// ---------- inserting ----------
async function insert(i) {
  if (!shown || !shown.alts[i]) return;
  const alt = shown.alts[i];
  try {
    await Word.run(async (ctx) => {
      const sel = ctx.document.getSelection();
      const cb = sel.paragraphs.getFirst().getRange("Start").expandTo(sel.getRange("Start"));
      cb.load("text");
      await ctx.sync();
      const text = alt.verbatim ? alt.text : Core.joinText(cb.text, alt.text);
      sel.insertText(text, Word.InsertLocation.end).select(Word.SelectionMode.end);
      await ctx.sync();
    });
    shown = null; renderAlts();
    lastSig = ""; // new options come at the next pause
    setStatus("Inserted. Pause again for the next options.");
  } catch (e) { setStatus("⚠ " + e.message); }
}

// ---------- usage ----------
function usageToday() {
  const d = new Date().toISOString().slice(0, 10);
  const u = store.get("ac-usage", {});
  return u.date === d ? u : { date: d, tokens: 0, calls: 0 };
}
function addUsage(tokens) { const u = usageToday(); u.tokens += tokens; u.calls++; store.set("ac-usage", u); }

// ---------- UI ----------
function renderAlts() {
  const box = $("alts");
  box.innerHTML = ""; box.classList.remove("stale");
  $("altActions").classList.toggle("hidden", !shown);
  if (!shown) return;
  shown.alts.forEach((a, i) => {
    const b = document.createElement("button");
    b.className = "alt"; b.title = "Insert at the cursor";
    const lab = document.createElement("div"); lab.className = "label";
    const num = document.createElement("span"); num.className = "num"; num.textContent = i + 1;
    lab.append(num, a.label);
    const tx = document.createElement("div"); tx.className = "text"; tx.textContent = a.text;
    b.append(lab, tx);
    if (a.sources && a.sources.length) {
      const src = document.createElement("div"); src.className = "src"; src.append("From: ");
      a.sources.forEach((s, j) => {
        if (j) src.append(" · ");
        const el = document.createElement(s.url ? "a" : "span");
        el.textContent = s.title;
        if (s.url) { el.href = s.url; el.target = "_blank"; el.rel = "noopener"; el.onclick = (e) => e.stopPropagation(); }
        src.append(el);
      });
      b.append(src);
    }
    b.onclick = () => insert(i);
    box.append(b);
  });
}

function renderSetup() {
  const hasKey = !!store.get("ac-key", ""), hasPack = !!pack;
  $("setup").classList.toggle("hidden", hasKey && hasPack);
  $("stepKey").classList.toggle("done", hasKey);
  $("stepPack").classList.toggle("done", hasPack);
  if (hasKey && hasPack) setStatus(S.enabled ? "Ready. Pause while writing and options will appear here." : "Paused.");
  else if (hasKey) setStatus("Works without a pack, but options won't draw on your notes.");
  else setStatus("Two quick steps to finish setup.");
}

function setStatus(t) { $("status").textContent = t; $("status").classList.toggle("error", t.startsWith("⚠")); }

function renderUsage() {
  const t = usageToday();
  $("usage").textContent = `Session: ${session.calls} calls, ${session.tokens.toLocaleString()} tokens, ${session.saved} free reuses · ` +
    `Today: ${t.tokens.toLocaleString()} / ${Number(S.dailyCap).toLocaleString()} tokens`;
}

function bindUI() {
  const save = () => store.set("ac-settings", S);
  $("enabled").checked = S.enabled;
  for (const id of ["idleMs", "minGap", "dailyCap", "model"]) $(id).value = S[id];
  $("enabled").onchange = (e) => { S.enabled = e.target.checked; save(); renderSetup(); };
  $("idleMs").onchange = (e) => { S.idleMs = Math.max(600, +e.target.value); save(); };
  $("minGap").onchange = (e) => { S.minGap = Math.max(1, +e.target.value); save(); };
  $("dailyCap").onchange = (e) => { S.dailyCap = Math.max(1000, +e.target.value); save(); renderUsage(); };
  $("model").onchange = (e) => { S.model = e.target.value; save(); cache.m.clear(); };

  // open automatically next time this document is opened
  let stored = null;
  try { stored = Office.context.document.settings.get("Office.AutoShowTaskpaneWithDocument"); } catch { /* ignore */ }
  $("autoOpen").checked = stored !== false;
  const setAuto = (v) => { try { Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", v); Office.context.document.settings.saveAsync(() => {}); } catch { /* ignore */ } };
  if (stored === null) setAuto(true); // first time in this document
  $("autoOpen").onchange = (e) => setAuto(e.target.checked);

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

  $("none").onclick = () => { dismissedKey = lastKey; shown = null; renderAlts(); setStatus("OK. New options at your next pause."); };
  $("regen").onclick = () => { shown = null; renderAlts(); tick(true); };
}

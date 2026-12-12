// Pure logic shared by the task pane (browser) and the tests (Node).
// Nothing here talks to Word or the network.
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Core = factory();
})(typeof self !== "undefined" ? self : this, function () {
  const SENTENCE_END = /[.!?؟:…]["'”’)\]]?\s*$/;
  const WORD_BOUNDARY = /[\s,;—–-]$/;

  function countWords(s) {
    const m = s.trim().match(/\S+/g);
    return m ? m.length : 0;
  }

  // Decide whether this moment is worth an API call, and which kind.
  // Returns null (stay silent, zero tokens) or "finish" | "sentence" | "paragraph".
  function pickMode(ctx, opts) {
    const { before, currentBefore, after, hasSelection } = ctx;
    if (hasSelection) return null;                       // user is selecting text
    if (after && after.trim()) return null;              // editing mid-paragraph
    if (countWords(before) < opts.minWords) return null; // not enough to go on
    if (currentBefore.trim() === "") return "paragraph"; // just pressed Enter
    if (SENTENCE_END.test(currentBefore)) return "sentence";
    if (opts.midSentence && WORD_BOUNDARY.test(currentBefore)) return "finish";
    return null;
  }

  // If the user types text that matches the start of the current suggestion,
  // keep showing the rest of it instead of paying for a new call.
  function typedThrough(baseBefore, nowBefore, suggestion) {
    if (!suggestion || !nowBefore.startsWith(baseBefore)) return null;
    const typed = nowBefore.slice(baseBefore.length);
    if (!typed) return suggestion;
    if (/[\r\n]/.test(typed)) return null; // new paragraph -> stale
    const norm = (s) => s.replace(/\s+/g, " ");
    const t = norm(typed), sug = norm(suggestion);
    const tl = t.trimStart(), sl = sug.trimStart();
    if (!tl) return suggestion; // only whitespace typed
    if (sl.toLowerCase().startsWith(tl.toLowerCase())) {
      const rest = sl.slice(tl.length);
      return rest.trim() ? rest : null; // suggestion fully typed -> done
    }
    return null;
  }

  // Leading space handling when inserting at the cursor.
  function joinText(currentBefore, suggestion) {
    let s = suggestion.replace(/^\s+/, "");
    if (currentBefore === "" || /\s$/.test(currentBefore)) return s;
    if (/^[,.;:!?)\]]/.test(s)) return s;
    return " " + s;
  }

  function firstSentence(s) {
    const m = s.match(/^[\s\S]*?[.!?؟](?=\s|$)/);
    return m ? m[0] : s;
  }

  function hash(s) {
    let h = 5381;
    for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
    return (h >>> 0).toString(36);
  }

  class LRU {
    constructor(max) { this.max = max; this.m = new Map(); }
    get(k) {
      if (!this.m.has(k)) return undefined;
      const v = this.m.get(k); this.m.delete(k); this.m.set(k, v); return v;
    }
    set(k, v) {
      this.m.delete(k); this.m.set(k, v);
      if (this.m.size > this.max) this.m.delete(this.m.keys().next().value);
    }
  }

  // Should a pause trigger a call? Any pause, once there is enough text.
  function readyToSuggest(ctx, minWords) {
    if (ctx.hasSelection) return false;
    if (countWords(ctx.before) < minWords) return false;
    return true; // any pause counts (Word drops trailing spaces, so don't require one)
  }

  // Parse "Label :: text" lines from the model into up to 3 alternatives.
  function parseAlternatives(raw) {
    const lines = String(raw || "").split(/\n+/).map((l) => l.trim()).filter(Boolean);
    const out = [];
    for (const line of lines) {
      const m = line.match(/^(?:[-*•]|\d+[.)])?\s*\**([^:*]{1,32}?)\**\s*::\s*(.+)$/);
      let label, text;
      if (m) { label = m[1].trim(); text = m[2].trim(); }
      else if (!out.length && lines.length === 1) { label = "Continue"; text = line; }
      else continue;
      text = text.replace(/^["“](.*)["”]$/, "$1").trim();
      if (text && !out.some((a) => a.text === text)) out.push({ label, text });
      if (out.length === 3) break;
    }
    return out;
  }

  // Keep the alternatives that still match what the user typed since they appeared.
  function typedThroughAll(baseBefore, nowBefore, alts) {
    const kept = [];
    for (const a of alts) {
      const rest = typedThrough(baseBefore, nowBefore, a.text);
      if (rest !== null) kept.push({ ...a, text: rest, verbatim: a.verbatim || rest !== a.text });
    }
    return kept;
  }

  // At most two notes per source, best first, so options draw on different evidence.
  function diversify(hits, k, perSource = 2) {
    const seen = new Map(), out = [];
    for (const h of hits) {
      const src = (h.c || h.t || "").replace(/,\s*p\..*$/, "").replace(/\)$/, "");
      if ((seen.get(src) || 0) >= perSource) continue;
      seen.set(src, (seen.get(src) || 0) + 1); out.push(h);
      if (out.length === k) break;
    }
    return out;
  }

  // If the model repeated text that is already before the cursor, cut it off.
  function stripOverlap(before, text) {
    const norm = (x) => x.replace(/\s+/g, " ").toLowerCase();
    const b = norm(before).trimEnd(), t = text;
    // longest suffix of `before` (>= 12 chars) that the text starts with
    for (let k = Math.min(b.length, t.length); k >= 12; k--) {
      const suf = b.slice(-k).trimStart();
      const tn = norm(t);
      if (suf.length >= 12 && tn.startsWith(suf)) {
        // map normalized length back onto the original text
        let i = 0, n = 0;
        while (i < t.length && n < suf.length) { if (/\s/.test(t[i]) && /\s/.test(t[i + 1] || "")) { i++; continue; } i++; n++; }
        return t.slice(i).replace(/^\s+/, (m) => m ? " " : "");
      }
    }
    return text;
  }

  return { stripOverlap, countWords, pickMode, typedThrough, joinText, firstSentence, hash, LRU, SENTENCE_END,
    readyToSuggest, parseAlternatives, typedThroughAll, diversify };
});

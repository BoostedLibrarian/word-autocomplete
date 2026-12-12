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

  return { countWords, pickMode, typedThrough, joinText, firstSentence, hash, LRU, SENTENCE_END };
});

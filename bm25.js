// Tiny BM25 index. Runs inside the pane, costs zero tokens.
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Search = factory();
})(typeof self !== "undefined" ? self : this, function () {
const STOP = new Set(("a an and are as at be been but by for from has have he her his i if in into is it its " +
  "of on or our she so such than that the their them then there these they this to was we were what when " +
  "which who will with would you your can could also may might more most other some not no do does did " +
  "about after all any because before between both each how just like many much new now only over same " +
  "should since still through under up very well where while why yet").split(" "));

function tokenize(s) {
  return (s.toLowerCase().normalize("NFKC").match(/[\p{L}\p{N}]+/gu) || [])
    .filter((t) => t.length > 1 && !STOP.has(t))
    .map(stem);
}

// Very light English stemming so "publications" matches "publication".
function stem(t) {
  if (t.length > 5 && t.endsWith("ies")) return t.slice(0, -3) + "y";
  if (t.length > 4 && t.endsWith("es") && /(ss|x|ch|sh)es$/.test(t)) return t.slice(0, -2);
  if (t.length > 3 && t.endsWith("s") && !t.endsWith("ss")) return t.slice(0, -1);
  return t;
}

class BM25 {
  constructor(docs, { k1 = 1.2, b = 0.75 } = {}) {
    this.k1 = k1; this.b = b; this.docs = docs;
    this.tf = []; this.len = []; this.df = new Map();
    for (const d of docs) {
      const toks = tokenize((d.t || "") + " " + (d.c || "") + " " + d.x);
      const m = new Map();
      for (const t of toks) m.set(t, (m.get(t) || 0) + 1);
      this.tf.push(m); this.len.push(toks.length);
      for (const t of m.keys()) this.df.set(t, (this.df.get(t) || 0) + 1);
    }
    this.N = docs.length;
    this.avg = this.len.reduce((a, b) => a + b, 0) / (this.N || 1);
  }

  search(query, k = 3) {
    const q = [...new Set(tokenize(query))];
    if (!q.length || !this.N) return [];
    const scores = [];
    for (let i = 0; i < this.N; i++) {
      let s = 0, hits = 0;
      const tf = this.tf[i];
      for (const t of q) {
        const f = tf.get(t);
        if (!f) continue;
        hits++;
        const n = this.df.get(t);
        const idf = Math.log(1 + (this.N - n + 0.5) / (n + 0.5));
        s += idf * (f * (this.k1 + 1)) / (f + this.k1 * (1 - this.b + this.b * this.len[i] / this.avg));
      }
      if (hits >= 2) scores.push({ i, s });
    }
    scores.sort((a, b) => b.s - a.s);
    return scores.slice(0, k).map(({ i, s }) => ({ ...this.docs[i], score: s }));
  }
}

  return { BM25, tokenize };
});

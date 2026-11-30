/* 逐句對齊與字詞層級差異：用來並排顯示「原文」與「建議」，讓使用者逐句採用。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const tu = TCC.textutil;

  function isZh(s) { return tu.countHan(s) >= tu.countWords(s); }

  function sentences(text) {
    const t = String(text || '');
    return tu.splitSentences(t).map(s => t.slice(s.start, s.end));
  }

  function grams(s) {
    const out = new Map();
    if (isZh(s)) {
      const chars = [...s].filter(c => /[\p{L}\p{N}]/u.test(c));
      for (let i = 0; i + 1 < chars.length; i++) { const g = chars[i] + chars[i + 1]; out.set(g, (out.get(g) || 0) + 1); }
      if (chars.length === 1) out.set(chars[0], 1);
    } else {
      for (const w of (s.toLowerCase().match(/[\p{L}\p{N}']+/gu) || [])) out.set(w, (out.get(w) || 0) + 1);
    }
    return out;
  }

  function similarity(a, b) {
    const ga = grams(a), gb = grams(b);
    let inter = 0, na = 0, nb = 0;
    for (const [g, c] of ga) { na += c; if (gb.has(g)) inter += Math.min(c, gb.get(g)); }
    for (const c of gb.values()) nb += c;
    return na + nb ? (2 * inter) / (na + nb) : (a === b ? 1 : 0);
  }

  /** 句子對齊（單調、允許新增／刪除）。回傳 [{a: 原句索引|null, b: 新句索引|null, sim}] */
  function alignSentences(A, B) {
    const n = A.length, m = B.length;
    const S = [];
    for (let i = 0; i < n; i++) { S.push([]); for (let j = 0; j < m; j++) S[i].push(similarity(A[i], B[j])); }
    const dp = [];
    for (let i = 0; i <= n; i++) dp.push(new Float64Array(m + 1));
    for (let i = 1; i <= n; i++) for (let j = 1; j <= m; j++) {
      const s = S[i - 1][j - 1];
      dp[i][j] = Math.max(s >= 0.2 ? dp[i - 1][j - 1] + s : -1, dp[i - 1][j], dp[i][j - 1]);
    }
    const out = [];
    let i = n, j = m;
    while (i > 0 || j > 0) {
      if (i > 0 && j > 0 && S[i - 1][j - 1] >= 0.2 && Math.abs(dp[i][j] - (dp[i - 1][j - 1] + S[i - 1][j - 1])) < 1e-9) {
        out.push({ a: i - 1, b: j - 1, sim: S[i - 1][j - 1] }); i--; j--;
      } else if (i > 0 && (j === 0 || dp[i][j] === dp[i - 1][j])) {
        out.push({ a: i - 1, b: null, sim: 0 }); i--;
      } else {
        out.push({ a: null, b: j - 1, sim: 0 }); j--;
      }
    }
    out.reverse();
    // 讓「刪除」緊接在對應位置的「新增」之前，閱讀較直覺
    return out;
  }

  function tokens(s) {
    if (isZh(s)) return [...s];
    return s.match(/[\p{L}\p{N}']+|\s+|[^\p{L}\p{N}\s']/gu) || [];
  }

  /** 字詞差異（LCS）。回傳 [{t:'eq'|'del'|'ins', s}] */
  function wordDiff(a, b) {
    const x = tokens(a), y = tokens(b);
    const n = x.length, m = y.length;
    if (n * m > 400000) return [{ t: 'del', s: a }, { t: 'ins', s: b }];
    const L = [];
    for (let i = 0; i <= n; i++) L.push(new Uint16Array(m + 1));
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) L[i][j] = x[i] === y[j] ? L[i + 1][j + 1] + 1 : Math.max(L[i + 1][j], L[i][j + 1]);
    const ops = [];
    const push = (t, s) => { const last = ops[ops.length - 1]; if (last && last.t === t) last.s += s; else ops.push({ t, s }); };
    let i = 0, j = 0;
    while (i < n && j < m) {
      if (x[i] === y[j]) { push('eq', x[i]); i++; j++; }
      else if (L[i + 1][j] >= L[i][j + 1]) { push('del', x[i]); i++; }
      else { push('ins', y[j]); j++; }
    }
    while (i < n) push('del', x[i++]);
    while (j < m) push('ins', y[j++]);
    return ops;
  }

  /** 建立逐句比較列：[{kind:'same'|'changed'|'added'|'removed', a, b, ops}] */
  function rows(original, suggestion) {
    const A = sentences(original), B = sentences(suggestion);
    return alignSentences(A, B).map(p => {
      const a = p.a === null ? null : A[p.a];
      const b = p.b === null ? null : B[p.b];
      if (a !== null && b !== null) {
        if (a === b) return { kind: 'same', a, b, ops: [{ t: 'eq', s: a }] };
        return { kind: 'changed', a, b, ops: wordDiff(a, b), sim: p.sim };
      }
      if (a !== null) return { kind: 'removed', a, b: null, ops: [{ t: 'del', s: a }] };
      return { kind: 'added', a: null, b, ops: [{ t: 'ins', s: b }] };
    });
  }

  /** 依每列的選擇組合文字。choice[i] = true 表示採用建議（新增列＝加入、刪除列＝刪除）。 */
  function compose(rowList, choice) {
    const parts = [];
    rowList.forEach((r, i) => {
      const useNew = choice[i] !== false;
      if (r.kind === 'same') parts.push(r.a);
      else if (r.kind === 'changed') parts.push(useNew ? r.b : r.a);
      else if (r.kind === 'added') { if (useNew) parts.push(r.b); }
      else if (r.kind === 'removed') { if (!useNew) parts.push(r.a); }
    });
    let out = '';
    for (const s of parts) {
      if (!out) { out = s; continue; }
      const last = out[out.length - 1], first = s[0];
      out += (tu.isHan(last) || tu.isHan(first) || /[，。、；：！？」』）]/.test(last)) ? '' : ' ';
      out += s;
    }
    return out;
  }

  const api = { sentences, similarity, alignSentences, wordDiff, rows, compose };
  TCC.diff = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

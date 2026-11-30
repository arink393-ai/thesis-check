/* 文字工具：正規化、斷詞（中文字元／英文詞兩條串流）、斷句、引號範圍、隱藏字元與形近字掃描。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};

  const RE_HAN = /\p{Script=Han}/u;
  const RE_HAN_G = /\p{Script=Han}/gu;
  const RE_WORDCHAR = /[\p{L}\p{N}]/u;
  const RE_LETTER = /\p{L}/u;
  // 隱藏或零寬字元：比對時視為不存在（不切斷詞），並另外回報
  const HIDDEN_RANGES = [[0x00AD], [0x034F], [0x061C], [0x115F, 0x1160], [0x17B4, 0x17B5], [0x180B, 0x180E], [0x200B, 0x200F],
    [0x202A, 0x202E], [0x2060, 0x2064], [0x2066, 0x206F], [0x3164], [0xFE00, 0xFE0F], [0xFEFF], [0xFFA0]];
  const HIDDEN_CLASS = '[' + HIDDEN_RANGES.map(r => String.fromCharCode(r[0]) + (r[1] ? '-' + String.fromCharCode(r[1]) : '')).join('') + ']';
  const RE_HIDDEN = new RegExp(HIDDEN_CLASS);
  const NBSP = String.fromCharCode(0xA0);
  const RE_HIDDEN_G = new RegExp(RE_HIDDEN.source, 'g');
  // 與拉丁字母外形相同的西里爾／希臘字母（比對時折回拉丁字母）
  const CONFUSABLE = {
    'а': 'a', 'е': 'e', 'о': 'o', 'р': 'p', 'с': 'c', 'у': 'y', 'х': 'x', 'і': 'i', 'ј': 'j', 'ѕ': 's',
    'ԁ': 'd', 'һ': 'h', 'ӏ': 'l', 'ԛ': 'q', 'ԝ': 'w', 'ɡ': 'g',
    'А': 'A', 'В': 'B', 'Е': 'E', 'К': 'K', 'М': 'M', 'Н': 'H', 'О': 'O', 'Р': 'P', 'С': 'C', 'Т': 'T',
    'Х': 'X', 'У': 'Y', 'Ѕ': 'S', 'І': 'I', 'Ј': 'J',
    'ο': 'o', 'Ο': 'O', 'Α': 'A', 'Β': 'B', 'Ε': 'E', 'Ζ': 'Z', 'Η': 'H', 'Ι': 'I', 'Κ': 'K', 'Μ': 'M',
    'Ν': 'N', 'Ρ': 'P', 'Τ': 'T', 'Υ': 'Y', 'Χ': 'X',
  };

  const STOP_EN = new Set(('a an the of in on at to for from by with and or but nor as is are was were be been being am ' +
    'that this these those it its it\'s their they them there here which who whom whose what when where why how than then ' +
    'also not no can could may might will would should shall must has have had do does did such into about between ' +
    'among both each other some any all if so we our us he she his her i you your my me very only while however ' +
    'thus therefore within without through during over under up down out off again further once more less s t')
    .split(/\s+/));
  const FUNC_ZH = new Set('的了是在和與及或而之以於為對也都就並其此該這那有被將把從由到等中上下所者以及且但即則因如若乃'.split(''));

  const ABBREV = new Set(['al', 'e.g', 'i.e', 'etc', 'vs', 'cf', 'dr', 'mr', 'mrs', 'ms', 'prof', 'fig', 'figs', 'no', 'nos',
    'vol', 'vols', 'pp', 'p', 'ed', 'eds', 'eq', 'eqs', 'approx', 'ca', 'inc', 'ltd', 'st', 'jr', 'sr', 'ph.d', 'm.a', 'b.a',
    'u.s', 'u.k', 'n.d', 'rev', 'trans', 'para', 'chap', 'sec', 'op', 'cit', 'ibid', 'resp', 'esp', 'jan', 'feb', 'mar',
    'apr', 'jun', 'jul', 'aug', 'sep', 'sept', 'oct', 'nov', 'dec', 'n', 'm', 'sd', 'df']);

  const isHan = ch => RE_HAN.test(ch);
  const countHan = s => (s.match(RE_HAN_G) || []).length;
  function countWords(s) {
    let n = 0;
    const re = /[A-Za-zÀ-ɏͰ-ϿЀ-ӿ]+(?:['’][A-Za-z]+)*|\d+(?:[.,]\d+)*/g;
    while (re.exec(s)) n++;
    return n;
  }
  function langOf(s) {
    const h = countHan(s), w = countWords(s);
    if (!h && !w) return 'none';
    if (h >= w * 3) return 'zh';
    if (w >= h * 1.5 + 2) return 'en';
    return h >= w ? 'zh' : 'en';
  }

  function foldChar(ch, cp) {
    if (CONFUSABLE[ch]) return CONFUSABLE[ch];
    if (cp >= 0xFF01 && cp <= 0xFF5E) return String.fromCharCode(cp - 0xFEE0);
    if ((cp >= 0x2F00 && cp <= 0x2FDF) || (cp >= 0xF900 && cp <= 0xFAFF) || (cp >= 0x2F800 && cp <= 0x2FA1F)) {
      const n = ch.normalize('NFKC');
      if (n && n.length <= 2) return n;
    }
    return ch;
  }

  const COMPAT_RE = new RegExp('[' + String.fromCharCode(0x2F00) + '-' + String.fromCharCode(0x2FDF) + String.fromCharCode(0xF900) + '-' + String.fromCharCode(0xFAFF) + ']', 'g');
  /** 將 PDF 常見的康熙部首／相容漢字換回一般漢字（長度不變，只換 BMP 內一對一的字）。 */
  function fixCompatIdeographs(s) {
    return s.replace(COMPAT_RE, ch => {
      const n = ch.normalize('NFKC');
      return n.length === 1 ? n : ch;
    });
  }

  /**
   * 斷詞。回傳 { zh, en, zhMode }，每條串流為 { tok: string|null[], s: number[], e: number[] }，null 代表屏障。
   * opts.skip：要略過、但不切斷前後文的範圍（文內引註、註腳標記）
   * opts.barrier：排除比對並切斷前後文的範圍（已標示的直接引語）
   */
  function tokenize(text, opts) {
    opts = opts || {};
    const n = text.length;
    const mask = new Uint8Array(n);
    if (opts.skip) for (const r of opts.skip) for (let i = Math.max(0, r[0]); i < r[1] && i < n; i++) if (!mask[i]) mask[i] = 1;
    if (opts.barrier) for (const r of opts.barrier) for (let i = Math.max(0, r[0]); i < r[1] && i < n; i++) mask[i] = 2;
    const zhMode = opts.zhMode !== undefined ? opts.zhMode : countHan(text) >= countWords(text);
    const zh = { tok: [], s: [], e: [] };
    const en = { tok: [], s: [], e: [] };
    const pushBar = (st, pos) => {
      if (st.tok.length && st.tok[st.tok.length - 1] === null) return;
      if (!st.tok.length) return;
      st.tok.push(null); st.s.push(pos); st.e.push(pos);
    };
    let w = '', ws = -1, we = -1, hanSinceEn = 0, inBar = false;
    const flush = () => {
      if (!w) return;
      const v = w.normalize('NFKC').toLowerCase();
      if (hanSinceEn >= 2) pushBar(en, ws);
      en.tok.push(v); en.s.push(ws); en.e.push(we);
      if (zhMode) { zh.tok.push(v); zh.s.push(ws); zh.e.push(we); }
      hanSinceEn = 0;
      w = '';
    };
    for (let i = 0; i < n;) {
      const cp = text.codePointAt(i);
      const len = cp > 0xFFFF ? 2 : 1;
      const m = mask[i];
      if (m === 2) {
        flush();
        if (!inBar) { pushBar(zh, i); pushBar(en, i); inBar = true; }
        i += len; continue;
      }
      inBar = false;
      if (m === 1) { flush(); i += len; continue; }
      let ch = len === 2 ? text.slice(i, i + 2) : text[i];
      if (RE_HIDDEN.test(ch)) { i += len; continue; }
      ch = foldChar(ch, cp);
      if (RE_HAN.test(ch)) {
        flush();
        zh.tok.push(ch); zh.s.push(i); zh.e.push(i + len);
        hanSinceEn++;
        i += len; continue;
      }
      if (RE_WORDCHAR.test(ch)) {
        if (!w) ws = i;
        w += ch; we = i + len; i += len; continue;
      }
      if ((ch === "'" || ch === '’') && w && i + 1 < n && RE_LETTER.test(text[i + 1]) && !RE_HAN.test(text[i + 1])) {
        w += "'"; we = i + 1; i += len; continue;
      }
      if ((ch === '.' || ch === ',') && w && /\d$/.test(w) && i + 1 < n && /\d/.test(text[i + 1])) {
        w += ch; we = i + 1; i += len; continue;
      }
      flush();
      i += len;
    }
    flush();
    return { zh, en, zhMode };
  }

  /** 計算比對單位：中文字（每字 1）＋英文詞與數字（每詞 1）。 */
  function unitsOf(text, opts) {
    const t = tokenize(text, opts);
    let han = 0, words = 0;
    for (const v of t.zh.tok) if (v !== null && RE_HAN.test(v)) han++;
    for (const v of t.en.tok) if (v !== null) words++;
    return { han, words, total: han + words };
  }

  /** 找出成對的引號範圍（最外層）。回傳 [{start,end,innerStart,innerEnd,kind}] */
  function findQuoteSpans(text) {
    const OPEN = { '「': '」', '『': '』', '“': '”', '﹁': '﹂', '﹃': '﹄' };
    const CLOSE = { '」': '「', '』': '『', '”': '“', '﹂': '﹁', '﹄': '﹃' };
    const stack = [];
    const spans = [];
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (OPEN[ch]) stack.push({ ch, i });
      else if (CLOSE[ch]) {
        for (let k = stack.length - 1; k >= 0; k--) {
          if (stack[k].ch === CLOSE[ch]) {
            const o = stack[k];
            stack.length = k;
            spans.push({ start: o.i, end: i + 1, innerStart: o.i + 1, innerEnd: i, kind: ch === '”' ? 'en' : 'zh' });
            break;
          }
        }
      }
    }
    for (const q of ['"', '＂']) {
      const pos = [];
      for (let i = 0; i < text.length; i++) if (text[i] === q) pos.push(i);
      if (pos.length >= 2 && pos.length % 2 === 0) {
        for (let k = 0; k < pos.length; k += 2) {
          spans.push({ start: pos[k], end: pos[k + 1] + 1, innerStart: pos[k] + 1, innerEnd: pos[k + 1], kind: 'en' });
        }
      }
    }
    spans.sort((a, b) => a.start - b.start || b.end - a.end);
    const out = [];
    for (const s of spans) {
      const last = out[out.length - 1];
      if (last && s.start >= last.start && s.end <= last.end) continue; // 巢狀引號只保留外層
      if (last && s.start < last.end) continue; // 交錯（不合法）時略過
      out.push(s);
    }
    return out;
  }

  /** 平衡括號範圍（用來避免在括號內斷句）。 */
  function parenSpans(text) {
    const pairs = { '(': ')', '（': '）', '[': ']', '［': '］', '【': '】' };
    const closeOf = { ')': '(', '）': '（', ']': '[', '］': '［', '】': '【' };
    const stack = [];
    const spans = [];
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (pairs[ch]) stack.push({ ch, i });
      else if (closeOf[ch]) {
        for (let k = stack.length - 1; k >= 0; k--) {
          if (stack[k].ch === closeOf[ch]) {
            spans.push([stack[k].i, i + 1]);
            stack.length = k;
            break;
          }
        }
      }
    }
    return spans;
  }

  const CLOSERS = '」』”’）)]］】》〉"\'';

  /** 斷句：中文以。！？；英文以 . ! ? 為界；括號與引號內不斷句。回傳 [{start,end}] */
  function splitSentences(text, quoteSpans) {
    const n = text.length;
    const prot = new Uint8Array(n);
    for (const [s, e] of parenSpans(text)) for (let i = s + 1; i < e - 1; i++) prot[i] = 1;
    for (const q of (quoteSpans || findQuoteSpans(text))) for (let i = q.innerStart; i < q.innerEnd; i++) prot[i] = 1;
    const out = [];
    let s = 0;
    const push = (end) => {
      let a = s, b = end;
      while (a < b && /\s/.test(text[a])) a++;
      while (b > a && /\s/.test(text[b - 1])) b--;
      if (b > a) out.push({ start: a, end: b });
      s = end;
    };
    for (let i = 0; i < n; i++) {
      const ch = text[i];
      if (ch === '\n') { push(i + 1); continue; }
      if (prot[i]) continue;
      if ('。！？；!?'.includes(ch)) {
        let end = i + 1;
        while (end < n && ('。！？!?'.includes(text[end]) || CLOSERS.includes(text[end]))) end++;
        push(end); i = end - 1; continue;
      }
      if (ch === '.') {
        if (/\d/.test(text[i - 1] || '') && /\d/.test(text[i + 1] || '')) continue;
        let j = i + 1;
        while (j < n && CLOSERS.includes(text[j])) j++;
        if (j < n && !/\s/.test(text[j])) continue;
        let k = j;
        while (k < n && (text[k] === ' ' || text[k] === '\t' || text[k] === NBSP)) k++;
        const next = text[k] || '';
        if (next && !/[\p{Lu}\p{N}"“'‘(（\[「『\p{Script=Han}]/u.test(next)) continue;
        // 句點前的字（含縮寫中的點）
        let b = i - 1;
        while (b >= 0 && /[\p{L}.]/u.test(text[b])) b--;
        const word = text.slice(b + 1, i).toLowerCase();
        if (ABBREV.has(word)) continue;
        if (/^\p{Lu}$/u.test(text.slice(b + 1, i))) continue; // 姓名縮寫 J.
        push(j); i = j - 1; continue;
      }
    }
    push(n);
    return out;
  }

  /** 標題比對用：去除空白與標點，轉小寫。 */
  function normKey(s) {
    return (s || '').normalize('NFKC').toLowerCase().replace(RE_HIDDEN_G, '').replace(/[^\p{L}\p{N}]+/gu, '');
  }

  function stripDiacritics(s) {
    return s.normalize('NFD').replace(/\p{M}+/gu, '');
  }

  function levenshtein(a, b) {
    if (a === b) return 0;
    const m = a.length, n = b.length;
    if (!m) return n;
    if (!n) return m;
    let prev = new Array(n + 1);
    for (let j = 0; j <= n; j++) prev[j] = j;
    for (let i = 1; i <= m; i++) {
      const cur = [i];
      for (let j = 1; j <= n; j++) {
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      }
      prev = cur;
    }
    return prev[n];
  }

  function hash32(str) {
    let h = 0x811c9dc5;
    for (let i = 0; i < str.length; i++) {
      h ^= str.charCodeAt(i);
      h = Math.imul(h, 0x01000193);
    }
    return (h >>> 0).toString(36);
  }

  function escapeHtml(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }

  /** 完整性掃描：隱藏字元與混用形近字的詞。 */
  function integrityScan(text) {
    const hidden = (text.match(RE_HIDDEN_G) || []).length;
    const mixed = [];
    const re = /[\p{L}]+/gu;
    let m;
    while ((m = re.exec(text))) {
      const w = m[0];
      if (!/[A-Za-z]/.test(w)) continue;
      if ([...w].some(c => CONFUSABLE[c])) mixed.push(w);
    }
    return { hidden, confusableWords: mixed };
  }

  function stripHidden(text) {
    let removed = 0;
    const out = text.replace(RE_HIDDEN_G, () => { removed++; return ''; });
    return { text: out, removed };
  }

  function foldConfusables(text) {
    let changed = 0;
    const out = [...text].map(c => { if (CONFUSABLE[c]) { changed++; return CONFUSABLE[c]; } return c; }).join('');
    return { text: out, changed };
  }

  const tu = {
    RE_HAN, isHan, countHan, countWords, langOf, tokenize, unitsOf, findQuoteSpans, parenSpans, splitSentences,
    normKey, stripDiacritics, levenshtein, hash32, escapeHtml, integrityScan, stripHidden, foldConfusables,
    fixCompatIdeographs, STOP_EN, FUNC_ZH, RE_HIDDEN, CONFUSABLE,
  };
  TCC.textutil = tu;
  if (typeof module === 'object' && module.exports) module.exports = tu;
})(typeof self !== 'undefined' ? self : globalThis);

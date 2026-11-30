/* 比對引擎：逐字重合與片語重合（局部改寫）偵測、引註情境、直接引語與參考文獻檢查、涵蓋範圍與相似比例。
 * 方法：n-gram 種子索引 → 對角線延伸出完全相同的連續片段 → 依位置聚類 → 在相關句子內做貪婪字串拼貼（GST）對齊。
 * 結果只供人工審閱，不是抄襲判定。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const tu = TCC.textutil;
  const cit = TCC.citations;
  const PH = TCC.phrases;

  const SENS = {
    strict: { label: '嚴格（找出較多可能重合）', zh: { verb: 10, k: 5, mml: 3, paraMin: 12, cand: 6, gd: 30, gs: 90, pad: 30 }, en: { verb: 6, k: 3, mml: 2, paraMin: 8, cand: 4, gd: 14, gs: 45, pad: 15 }, cov: 0.45 },
    standard: { label: '標準', zh: { verb: 13, k: 5, mml: 3, paraMin: 15, cand: 6, gd: 30, gs: 90, pad: 30 }, en: { verb: 8, k: 3, mml: 2, paraMin: 10, cand: 4, gd: 14, gs: 45, pad: 15 }, cov: 0.5 },
    loose: { label: '寬鬆（只看明顯重合）', zh: { verb: 20, k: 6, mml: 4, paraMin: 22, cand: 8, gd: 30, gs: 90, pad: 30 }, en: { verb: 12, k: 4, mml: 3, paraMin: 14, cand: 5, gd: 14, gs: 45, pad: 15 }, cov: 0.6 },
  };
  const CAP = 120;
  const SEP = -1;
  const TYPE_LABEL = { verbatim: '逐字重合', paraphrase: '局部改寫（片語重合）', common: '常見用語／固定術語', quote: '已標示引語' };
  const STATUS = ['未處理', '已核對引註', '需補引註', '需檢查直接引語', '常見用語', '需人工複核'];

  const sleep = () => new Promise(r => setTimeout(r, 0));

  /* ---------- 詞彙表與串流 ---------- */

  function Vocab() {
    this.map = new Map();
    this.stop = [];
    this.han = [];
  }
  Vocab.prototype.id = function (t) {
    let v = this.map.get(t);
    if (v === undefined) {
      v = this.map.size;
      this.map.set(t, v);
      this.stop.push(tu.STOP_EN.has(t) || (t.length === 1 && tu.FUNC_ZH.has(t)) || /^\d+$/.test(t) ? 1 : 0);
      this.han.push(tu.RE_HAN.test(t) ? 1 : 0);
    }
    return v;
  };

  function citeSkipSpans(p) {
    const spans = [];
    for (const c of (p.citations || [])) {
      // 敘述式引註連同作者姓名一起略過（姓名是引註資訊，不是內容）
      if (c.kind === 'narrative') spans.push([Math.min(c.start, c.groupStart), c.groupEnd]);
      else spans.push([c.groupStart, c.groupEnd]);
    }
    return spans;
  }

  function streamOf(tokens, vocab) {
    const n = tokens.tok.length;
    const ids = new Int32Array(n);
    for (let i = 0; i < n; i++) ids[i] = tokens.tok[i] === null ? SEP : vocab.id(tokens.tok[i]);
    return { ids, s: Int32Array.from(tokens.s), e: Int32Array.from(tokens.e) };
  }

  function hashAt(ids, i, k) {
    let h = 0x811c9dc5;
    for (let x = 0; x < k; x++) { h ^= ids[i + x] + 1; h = Math.imul(h, 0x01000193); }
    return (h >>> 2) & 0x3FFFFFFF;
  }

  function validSeed(ids, i, k, vocab) {
    let content = false;
    for (let x = 0; x < k; x++) {
      const v = ids[i + x];
      if (v < 0) return false;
      if (!vocab.stop[v]) content = true;
    }
    return content;
  }

  /* ---------- 常用語遮罩 ---------- */

  function buildPhraseTable(vocab, fixedTerms) {
    const table = { zh: new Map(), en: new Map() };
    const add = (str, kind) => {
      const t = tu.tokenize(str, { zhMode: tu.countHan(str) > 0 });
      for (const lane of ['zh', 'en']) {
        const toks = t[lane].tok.filter(x => x !== null);
        if (lane === 'zh' && !tu.countHan(str)) continue;
        if (lane === 'en' && tu.countHan(str)) continue;
        if (toks.length < (lane === 'zh' ? 2 : 1)) continue;
        const ids = toks.map(x => vocab.id(x));
        const first = ids[0];
        if (!table[lane].has(first)) table[lane].set(first, []);
        table[lane].get(first).push({ ids, kind, text: str });
      }
    };
    for (const s of PH.ZH) add(s, 'common');
    for (const s of PH.EN) add(s, 'common');
    for (const s of (fixedTerms || [])) if (s && s.trim()) add(s.trim(), 'term');
    return table;
  }

  function phraseMask(stream, lane, table) {
    const n = stream.ids.length;
    const mask = new Uint8Array(n);
    const hits = [];
    const lt = table[lane];
    for (let i = 0; i < n; i++) {
      const cands = lt.get(stream.ids[i]);
      if (!cands) continue;
      for (const c of cands) {
        const L = c.ids.length;
        if (i + L > n) continue;
        let ok = true;
        for (let x = 1; x < L; x++) if (stream.ids[i + x] !== c.ids[x]) { ok = false; break; }
        if (!ok) continue;
        for (let x = 0; x < L; x++) mask[i + x] = c.kind === 'term' ? 2 : 1;
        hits.push(c.text);
      }
    }
    return { mask, hits };
  }

  function charMask(text, spans) {
    const m = new Uint8Array(text.length);
    for (const [s, e] of spans) for (let i = Math.max(0, s); i < e && i < text.length; i++) m[i] = 1;
    return m;
  }

  /* ---------- GST ---------- */

  function gst(A, B, mml, trivial, diag) {
    const n = A.length, m = B.length;
    const mA = new Uint8Array(n), mB = new Uint8Array(m);
    const pos = new Map();
    for (let q = 0; q < m; q++) { const t = B[q]; if (t < 0) continue; let a = pos.get(t); if (!a) pos.set(t, a = []); a.push(q); }
    const tiles = [];
    let maxMatch;
    let guard = 0;
    do {
      maxMatch = mml;
      let matches = [];
      for (let p = 0; p < n; p++) {
        if (mA[p] || A[p] < 0) continue;
        const cand = pos.get(A[p]);
        if (!cand) continue;
        for (const q of cand) {
          if (mB[q]) continue;
          let j = 0;
          while (p + j < n && q + j < m && A[p + j] === B[q + j] && A[p + j] >= 0 && !mA[p + j] && !mB[q + j]) j++;
          if (j < maxMatch) continue;
          if (trivial(A, p, j)) continue;
          if (j > maxMatch) { matches = [[p, q, j]]; maxMatch = j; } else matches.push([p, q, j]);
        }
      }
      // 同樣長度的候選片段，優先採用與主要對角線一致者，避免對到標題等其他位置
      if (diag !== undefined && matches.length > 1) matches.sort((x, y) => Math.abs(x[1] - x[0] - diag) - Math.abs(y[1] - y[0] - diag));
      for (const [p, q, j] of matches) {
        let occ = false;
        for (let x = 0; x < j; x++) if (mA[p + x] || mB[q + x]) { occ = true; break; }
        if (occ) continue;
        for (let x = 0; x < j; x++) { mA[p + x] = 1; mB[q + x] = 1; }
        tiles.push({ p, q, len: j });
      }
      if (!matches.length) break;
    } while (maxMatch > mml && ++guard < 200);
    return { tiles, mA, mB };
  }

  /* ---------- 主流程 ---------- */

  function defaultSettings() {
    return { scope: 'all', chapters: [], excludeRefs: true, excludeQuotes: true, sensitivity: 'standard',
      lowWeightCommon: true, lowWeightMethods: true, fixedTerms: [], target: 20 };
  }

  function paraLocation(doc, p) {
    const bits = [];
    if (doc.role === 'draft' && p.sectionPath && p.sectionPath.length) bits.push('「' + p.sectionPath.join(' › ') + '」');
    else if (doc.role !== 'draft' && p.sectionPath && p.sectionPath.length) bits.push('「' + p.sectionPath[p.sectionPath.length - 1] + '」');
    bits.push('第 ' + (p.idx + 1) + ' 段');
    bits.push(pageLabel(doc, p));
    return bits.join('・');
  }

  function pageLabel(doc, p) {
    const range = (a, b) => (b && b !== a ? a + '–' + b : String(a));
    if (doc.format === 'pdf') {
      let s = 'PDF 第 ' + range(p.page, p.pageEnd) + ' 頁';
      if (p.printedPage) s += '（' + (p.printedSource === 'labels' ? '頁碼標籤 ' : '版面頁碼 ') + p.printedPage + (p.printedSource === 'footer' ? '，推測' : '') + '）';
      return s;
    }
    if (doc.pageMode === 'docx-rendered' && p.page) return '約第 ' + range(p.page, p.pageEnd) + ' 頁（依 Word 排版記錄推算）';
    if (doc.pageMode === 'docx-manual' && p.page) return '至少第 ' + range(p.page, p.pageEnd) + ' 頁（僅依手動分頁）';
    if (doc.pageMode === 'txt-ff' && p.page) return '第 ' + range(p.page, p.pageEnd) + ' 頁（依分頁符號）';
    return doc.format === 'docx' ? '頁碼無法確認' : '無頁碼資訊';
  }

  async function run(draft, sources, settings, onProgress) {
    settings = Object.assign(defaultSettings(), settings || {});
    const sens = SENS[settings.sensitivity] || SENS.standard;
    const vocab = new Vocab();
    const fixedTerms = (settings.fixedTerms || []).map(s => s.trim()).filter(Boolean);
    const phraseTable = buildPhraseTable(vocab, fixedTerms);
    const progress = (pct, msg) => { if (onProgress) onProgress(Math.round(pct), msg); };
    const results = { createdAt: new Date().toISOString(), settings: JSON.parse(JSON.stringify(settings)), sens: settings.sensitivity,
      items: [], warnings: [], paraStats: [] };

    // 標記固定術語為需保留文字（重新套用使用者輸入的術語）
    TCC.structure.annotate(draft, { fixedTerms });

    /* ----- 1. 草稿：範圍與排除 ----- */
    const chapterSel = new Set(settings.scope === 'chapters' ? settings.chapters : []);
    const cov = { draft: { included: 0, units: 0, han: 0, words: 0 }, excluded: { refs: { paras: 0, units: 0 }, quotes: { count: 0, units: 0 },
      chapters: { paras: 0, units: 0, titles: [] }, headings: 0, toc: 0, shortQuotesKept: 0 }, files: [] };
    const dParas = [];
    const unselected = new Set();
    for (const p of draft.paragraphs) {
      const inScope = settings.scope !== 'chapters' || chapterSel.has(p.chapterKey);
      if (p.kind === 'heading') { cov.excluded.headings++; continue; }
      if (p.kind === 'toc') { cov.excluded.toc++; continue; }
      if (p.kind === 'reference' && settings.excludeRefs) { cov.excluded.refs.paras++; cov.excluded.refs.units += tu.unitsOf(p.text).total; continue; }
      if (!inScope) {
        if (p.kind === 'body' || p.kind === 'reference') { cov.excluded.chapters.paras++; cov.excluded.chapters.units += tu.unitsOf(p.text).total; unselected.add(p.chapter); }
        continue;
      }
      const skip = citeSkipSpans(p);
      const quoteSpans = p.quotes.filter(q => q.isQuotation);
      cov.excluded.shortQuotesKept += p.quotes.length - quoteSpans.length;
      const barrier = settings.excludeQuotes ? quoteSpans.map(q => [q.start, q.end]) : [];
      if (settings.excludeQuotes && quoteSpans.length) {
        for (const q of quoteSpans) { cov.excluded.quotes.count++; cov.excluded.quotes.units += tu.unitsOf(p.text.slice(q.innerStart, q.innerEnd)).total; }
      }
      const tk = tu.tokenize(p.text, { skip, barrier });
      const zh = streamOf(tk.zh, vocab), en = streamOf(tk.en, vocab);
      let han = 0, words = 0;
      for (let i = 0; i < zh.ids.length; i++) if (zh.ids[i] >= 0 && vocab.han[zh.ids[i]]) han++;
      for (let i = 0; i < en.ids.length; i++) if (en.ids[i] >= 0) words++;
      const units = han + words;
      if (!units) continue;
      const qmask = charMask(p.text, quoteSpans.map(q => [q.start, q.end]));
      const keepChars = charMask(p.text, (p.keepSpans || []).map(k => [k.start, k.end]));
      const pz = phraseMask(zh, 'zh', phraseTable), pe = phraseMask(en, 'en', phraseTable);
      PH.PATTERNS.forEach(re => {
        re.lastIndex = 0;
        let m;
        while ((m = re.exec(p.text))) {
          for (const st of [[zh, pz], [en, pe]]) for (let i = 0; i < st[0].ids.length; i++) if (st[0].s[i] >= m.index && st[0].e[i] <= m.index + m[0].length) st[1].mask[i] = 1;
          if (!m[0].length) re.lastIndex++;
        }
      });
      const dp = { p, idx: p.idx, units, han, words, lanes: { zh: { st: zh, common: pz.mask }, en: { st: en, common: pe.mask } },
        phraseHits: pz.hits.concat(pe.hits), qmask, keepChars, covered: { zh: new Uint8Array(zh.ids.length), en: new Uint8Array(en.ids.length) },
        catMark: { zh: new Uint8Array(zh.ids.length), en: new Uint8Array(en.ids.length) } };
      dParas.push(dp);
      cov.draft.included++; cov.draft.units += units; cov.draft.han += han; cov.draft.words += words;
    }
    cov.excluded.chapters.titles = [...unselected];
    progress(5, '已整理草稿：' + dParas.length + ' 段納入比對');

    /* ----- 2. 來源索引 ----- */
    const srcs = [];
    const usable = sources.filter(s => s.status !== 'failed' && s.paragraphs.length);
    for (let di = 0; di < usable.length; di++) {
      const doc = usable[di];
      const lanes = { zh: { ids: [], para: [], s: [], e: [] }, en: { ids: [], para: [], s: [], e: [] } };
      let lastIncluded = -2;
      const fileCov = { refs: 0, headings: 0, toc: 0, paras: 0 };
      for (const p of doc.paragraphs) {
        if (p.kind === 'heading') { fileCov.headings++; continue; }
        if (p.kind === 'toc') { fileCov.toc++; continue; }
        if (p.kind === 'reference' && settings.excludeRefs) { fileCov.refs++; continue; }
        const tk = tu.tokenize(p.text, { skip: citeSkipSpans(p) });
        for (const lane of ['zh', 'en']) {
          const L = lanes[lane];
          if (lastIncluded !== p.idx - 1 && L.ids.length && L.ids[L.ids.length - 1] !== SEP) { L.ids.push(SEP); L.para.push(p.idx); L.s.push(0); L.e.push(0); }
          const t = tk[lane];
          for (let i = 0; i < t.tok.length; i++) {
            L.ids.push(t.tok[i] === null ? SEP : vocab.id(t.tok[i]));
            L.para.push(p.idx); L.s.push(t.s[i]); L.e.push(t.e[i]);
          }
        }
        fileCov.paras++;
        lastIncluded = p.idx;
      }
      const src = { doc, di, lanes: {} };
      for (const lane of ['zh', 'en']) {
        const L = lanes[lane];
        src.lanes[lane] = { ids: Int32Array.from(L.ids), para: Int32Array.from(L.para), s: Int32Array.from(L.s), e: Int32Array.from(L.e) };
      }
      src.fileCov = fileCov;
      srcs.push(src);
    }
    const index = { zh: new Map(), en: new Map() };
    const df = { zh: new Map(), en: new Map() };
    const lastDoc = { zh: new Map(), en: new Map() };
    for (const lane of ['zh', 'en']) {
      const k = sens[lane].k;
      for (const src of srcs) {
        const ids = src.lanes[lane].ids;
        for (let i = 0; i + k <= ids.length; i++) {
          if (!validSeed(ids, i, k, vocab)) continue;
          const h = hashAt(ids, i, k);
          const packed = src.di * 4194304 + i;
          const cur = index[lane].get(h);
          if (cur === undefined) index[lane].set(h, packed);
          else if (typeof cur === 'number') index[lane].set(h, [cur, packed]);
          else if (cur.length < CAP) cur.push(packed);
          else if (cur.length === CAP) cur.push(-1); // 溢位記號
          if (lastDoc[lane].get(h) !== src.di) { lastDoc[lane].set(h, src.di); df[lane].set(h, (df[lane].get(h) || 0) + 1); }
        }
        await sleep();
      }
    }
    progress(15, '已建立 ' + srcs.length + ' 份來源的索引');
    const crossCommonDf = srcs.length >= 4 ? Math.max(3, Math.ceil(srcs.length * 0.4)) : Infinity;

    /* ----- 3. 逐段比對 ----- */
    const trivialFor = lane => (A, p, j) => {
      for (let x = 0; x < j; x++) if (!vocab.stop[A[p + x]]) return false;
      return true;
    };
    let itemSeq = 0;
    for (let pi = 0; pi < dParas.length; pi++) {
      const dp = dParas[pi];
      const items = [];
      for (const lane of ['zh', 'en']) {
        const prm = sens[lane];
        const D = dp.lanes[lane].st.ids;
        const k = prm.k;
        if (D.length < k) continue;
        // 3a. 種子命中 → 對角線連續片段
        const runsByDiag = new Map();
        const runs = [];
        for (let i = 0; i + k <= D.length; i++) {
          if (!validSeed(D, i, k, vocab)) continue;
          const h = hashAt(D, i, k);
          const post = index[lane].get(h);
          if (post === undefined) continue;
          const plist = typeof post === 'number' ? [post] : post;
          if (plist.length > CAP) {
            if ((df[lane].get(h) || 0) >= crossCommonDf) for (let x = 0; x < k; x++) dp.lanes[lane].common[i + x] = Math.max(dp.lanes[lane].common[i + x], 3);
            continue;
          }
          if ((df[lane].get(h) || 0) >= crossCommonDf) for (let x = 0; x < k; x++) if (!dp.lanes[lane].common[i + x]) dp.lanes[lane].common[i + x] = 3;
          for (const packed of plist) {
            if (packed < 0) continue;
            const di = Math.floor(packed / 4194304), j = packed % 4194304;
            const S = srcs[di].lanes[lane].ids;
            let ok = true;
            for (let x = 0; x < k; x++) if (S[j + x] !== D[i + x]) { ok = false; break; }
            if (!ok) continue;
            const key = di * 16777216 + (j - i + 8388608);
            const r = runsByDiag.get(key);
            if (r && r.dLast === i - 1) r.dLast = i;
            else {
              if (r) runs.push(r);
              runsByDiag.set(key, { di, dStart: i, dLast: i, sStart: j });
            }
          }
        }
        for (const r of runsByDiag.values()) runs.push(r);
        if (!runs.length) continue;
        // 3b. 延伸與去重
        const byDoc = new Map();
        for (const r of runs) {
          const S = srcs[r.di].lanes[lane].ids;
          let ds = r.dStart, ss = r.sStart, de = r.dLast + k, se = r.sStart + (r.dLast - r.dStart) + k;
          while (ds > 0 && ss > 0 && D[ds - 1] >= 0 && D[ds - 1] === S[ss - 1]) { ds--; ss--; }
          while (de < D.length && se < S.length && D[de] >= 0 && D[de] === S[se]) { de++; se++; }
          if (!byDoc.has(r.di)) byDoc.set(r.di, []);
          byDoc.get(r.di).push({ ds, de, ss, se, len: de - ds });
        }
        for (const [di, list] of byDoc) {
          list.sort((a, b) => a.ds - b.ds || a.ss - b.ss || b.len - a.len);
          const uniq = [];
          for (const r of list) {
            if (uniq.some(u => u.ds <= r.ds && u.de >= r.de && (u.ss - u.ds) === (r.ss - r.ds))) continue;
            uniq.push(r);
          }
          // 3c. 聚類
          const clusters = [];
          for (const r of uniq) {
            let best = null;
            for (const c of clusters) {
              if (r.ds <= c.de + prm.gd && r.ss >= c.sMin - prm.gs && r.ss <= c.sMax + prm.gs) {
                if (!best || Math.abs(r.ss - c.sMax) < Math.abs(r.ss - best.sMax)) best = c;
              }
            }
            if (best) { best.runs.push(r); best.de = Math.max(best.de, r.de); best.ds = Math.min(best.ds, r.ds); best.sMin = Math.min(best.sMin, r.ss); best.sMax = Math.max(best.sMax, r.se); }
            else clusters.push({ runs: [r], ds: r.ds, de: r.de, sMin: r.ss, sMax: r.se });
          }
          for (const c of clusters) {
            const cm = new Uint8Array(c.de - c.ds);
            for (const r of c.runs) for (let x = r.ds; x < r.de; x++) cm[x - c.ds] = 1;
            let matched = 0;
            for (const v of cm) matched += v;
            if (matched < prm.cand) continue;
            const item = alignCluster(dp, lane, srcs[di], c, prm, sens, vocab, trivialFor(lane));
            if (item) items.push(item);
          }
        }
      }
      // 3d. 去重：同一來源、重疊的項目只留一筆
      const kept = [];
      items.sort((a, b) => b.metrics.tiled - a.metrics.tiled);
      for (const it of items) {
        const dup = kept.find(o => o.srcIdx === it.srcIdx && overlapRatio(o.draftChars, it.draftChars) >= 0.6);
        if (dup) { dup.altLocations = (dup.altLocations || 0) + 1; continue; }
        kept.push(it);
      }
      for (const it of kept) {
        it.id = 'S' + (++itemSeq);
        finalizeItem(it, dp, draft, srcs[it.srcIdx], settings, sens);
        results.items.push(it);
      }
      if (pi % 10 === 0) { progress(15 + 70 * (pi + 1) / Math.max(1, dParas.length), '比對中：第 ' + (pi + 1) + '／' + dParas.length + ' 段'); await sleep(); }
    }

    /* ----- 4. 相似比例（同一處文字只算一次） ----- */
    let covered = 0;
    const brk = { verbatim: 0, paraphrase: 0, common: 0, keep: 0, quote: 0 };
    const perSource = new Map();
    for (const dp of dParas) {
      let pc = 0;
      const srcSets = new Map();
      for (const lane of ['zh', 'en']) {
        const cm = dp.covered[lane], cat = dp.catMark[lane];
        const ids = dp.lanes[lane].st.ids;
        for (let i = 0; i < cm.length; i++) {
          if (!cm[i]) continue;
          if (ids[i] < 0) continue;
          if (lane === 'zh' && !vocab.han[ids[i]]) continue;
          pc++;
          const c = cat[i];
          if (c === 4) brk.keep++; else if (c === 3) brk.common++; else if (c === 2) brk.paraphrase++; else if (c === 5) brk.quote++; else brk.verbatim++;
        }
      }
      for (const it of results.items.filter(x => x.paraIdx === dp.idx && x.countsInRatio)) {
        if (!srcSets.has(it.srcIdx)) srcSets.set(it.srcIdx, { zh: new Uint8Array(dp.covered.zh.length), en: new Uint8Array(dp.covered.en.length) });
        const m = srcSets.get(it.srcIdx)[it.lane];
        for (const x of it.tokenIdx) m[x] = 1;
      }
      for (const [si, m] of srcSets) {
        let n = 0;
        for (const lane of ['zh', 'en']) { const ids = dp.lanes[lane].st.ids; for (let i = 0; i < m[lane].length; i++) if (m[lane][i] && (lane === 'en' || vocab.han[ids[i]])) n++; }
        perSource.set(si, (perSource.get(si) || 0) + n);
      }
      covered += pc;
      const its = results.items.filter(x => x.paraIdx === dp.idx);
      results.paraStats.push({ paraIdx: dp.idx, units: dp.units, covered: pc, contribution: cov.draft.units ? pc / cov.draft.units * 100 : 0,
        items: its.map(x => x.id), chapter: dp.p.chapter, location: paraLocation(draft, dp.p),
        tags: [...new Set(its.flatMap(x => x.tags))], keepShare: 0 });
    }
    for (const ps of results.paraStats) {
      const dp = dParas.find(d => d.idx === ps.paraIdx);
      let keep = 0, tot = 0;
      for (const lane of ['zh', 'en']) {
        const cm = dp.covered[lane], cat = dp.catMark[lane], ids = dp.lanes[lane].st.ids;
        for (let i = 0; i < cm.length; i++) if (cm[i] && ids[i] >= 0 && (lane === 'en' || vocab.han[ids[i]])) { tot++; if (cat[i] === 4 || cat[i] === 5) keep++; }
      }
      ps.keepShare = tot ? keep / tot : 0;
    }
    const denom = cov.draft.units;
    results.ratio = {
      denominator: denom, numerator: covered, pct: denom ? covered / denom * 100 : 0,
      breakdown: Object.fromEntries(Object.entries(brk).map(([k, v]) => [k, { units: v, pct: denom ? v / denom * 100 : 0 }])),
      perSource: [...perSource.entries()].map(([si, n]) => ({ name: srcs[si].doc.name, docId: srcs[si].doc.id, units: n, pct: denom ? n / denom * 100 : 0 }))
        .sort((a, b) => b.units - a.units),
      target: settings.target,
    };

    /* ----- 5. 直接引語 ----- */
    progress(88, '檢查直接引語');
    let qSeq = 0;
    for (const p of draft.paragraphs) {
      const inScope = settings.scope !== 'chapters' || chapterSel.has(p.chapterKey);
      if (!inScope || p.kind !== 'body') continue;
      for (const q of p.quotes.filter(x => x.isQuotation)) {
        const it = quoteItem(draft, p, q, srcs, sens, vocab, settings, index);
        it.id = 'Q' + (++qSeq);
        results.items.push(it);
      }
    }

    /* ----- 6. 文內引註 ↔ 參考文獻 ----- */
    progress(94, '核對文內引註與參考文獻');
    const bodyCites = [];
    for (const p of draft.paragraphs) {
      if (p.kind !== 'body') continue;
      for (const c of p.citations) bodyCites.push(Object.assign({ paraIdx: p.idx }, c));
    }
    let rSeq = 0;
    if (draft.refEntries.length) {
      const cc = cit.crossCheck(bodyCites, draft.refEntries);
      for (const rec of cc.missing) results.items.push(refItem('missing', rec, draft, ++rSeq));
      for (const rec of cc.uncited) results.items.push(refItem('uncited', rec, draft, ++rSeq));
      for (const rec of cc.personalInRefs) results.items.push(refItem('personal', rec, draft, ++rSeq));
      for (const rec of cc.suffixIssues) results.items.push(refItem('suffix', rec, draft, ++rSeq));
    } else {
      results.warnings.push('草稿中沒有偵測到參考文獻列表（例如「參考文獻」或「References」標題），因此未進行文內引註與參考文獻的對照。');
    }
    const numericCount = bodyCites.filter(c => c.kind === 'numeric').length;
    const fnCount = bodyCites.filter(c => c.kind === 'footnote').length;
    if (numericCount) results.warnings.push('偵測到 ' + numericCount + ' 處數字型引註（如 [1]），本版本無法自動對照其來源，請人工核對。');
    if (fnCount) results.warnings.push('偵測到 ' + fnCount + ' 個 Word 註腳；只有在註腳文字含作者姓名時，才能自動對應到來源。');

    /* ----- 7. 涵蓋範圍 ----- */
    cov.files = [draft].concat(sources).map(d => {
      const src = srcs.find(s => s.doc === d);
      return {
        id: d.id, name: d.name, role: d.role, format: d.format, status: d.status, pages: d.pageCount,
        paragraphs: d.paragraphs.length, units: d.stats ? d.stats.bodyUnits : 0, pageMode: d.pageMode,
        included: d.role === 'draft' ? d.status !== 'failed' : !!src,
        key: d.sourceKey ? d.sourceKey.display + '（' + keyBasisLabel(d.sourceKey.basis) + '）' : '',
        warnings: d.warnings.filter(w => w.level !== 'info').map(w => w.msg),
        notes: d.warnings.filter(w => w.level === 'info').map(w => w.msg),
        excludedRefs: d.role === 'draft' ? cov.excluded.refs.paras : (src ? src.fileCov.refs : 0),
        excludedHeadings: d.role === 'draft' ? cov.excluded.headings : (src ? src.fileCov.headings : 0),
      };
    });
    results.coverage = cov;
    results.draftId = draft.id;
    results.sourceIds = sources.map(s => s.id);
    results.counts = {
      sim: results.items.filter(x => x.cat === 'sim').length,
      quote: results.items.filter(x => x.cat === 'quote').length,
      ref: results.items.filter(x => x.cat === 'ref').length,
    };
    progress(100, '完成');
    return results;
  }

  function keyBasisLabel(b) {
    return { reference: '依草稿參考文獻比對來源首頁', filename: '由檔名推測', manual: '使用者設定' }[b] || '未設定';
  }

  function overlapRatio(a, b) {
    const inter = Math.max(0, Math.min(a[1], b[1]) - Math.max(a[0], b[0]));
    const len = Math.min(a[1] - a[0], b[1] - b[0]) || 1;
    return inter / len;
  }

  function alignCluster(dp, lane, src, c, prm, sens, vocab, trivial) {
    const p = dp.p;
    const st = dp.lanes[lane].st;
    const D = st.ids;
    // 草稿視窗：與聚類重疊的完整句子
    const cs = st.s[c.ds], ce = st.e[c.de - 1];
    let w0 = 0, w1 = p.text.length;
    const sents = p.sentences;
    const si0 = cit.sentenceIndexAt(sents, cs), si1 = cit.sentenceIndexAt(sents, Math.max(cs, ce - 1));
    w0 = sents[si0].start; w1 = sents[si1].end;
    let a0 = 0;
    while (a0 < D.length && st.s[a0] < w0) a0++;
    let a1 = a0;
    while (a1 < D.length && st.s[a1] < w1) a1++;
    const S = src.lanes[lane].ids;
    const b0 = Math.max(0, c.sMin - prm.pad), b1 = Math.min(S.length, c.sMax + prm.pad);
    const A = D.subarray(a0, a1), B = S.subarray(b0, b1);
    const main = c.runs.reduce((x, y) => (y.len > x.len ? y : x), c.runs[0]);
    const g = gst(A, B, prm.mml, trivial, (main.ss - b0) - (main.ds - a0));
    if (!g.tiles.length) return null;
    let tiled = 0, winLen = 0, longest = 0;
    for (let i = 0; i < A.length; i++) { if (A[i] >= 0) winLen++; if (g.mA[i]) tiled++; }
    for (const t of g.tiles) longest = Math.max(longest, t.len);
    const coverage = winLen ? tiled / winLen : 0;
    let type = null;
    if (longest >= prm.verb) type = 'verbatim';
    else if (g.tiles.length >= 2 && tiled >= prm.paraMin && coverage >= sens.cov) type = 'paraphrase';
    if (!type) return null;
    const tiles = g.tiles.map(t => ({ d: a0 + t.p, s: b0 + t.q, len: t.len })).sort((x, y) => x.d - y.d);
    let inv = 0;
    for (let i = 1; i < tiles.length; i++) if (tiles[i].s < tiles[i - 1].s) inv++;
    // 以「來源位置遞增」的最長子序列（依片段長度加權）衡量順序是否與來源一致
    const best = new Array(tiles.length).fill(0);
    let lisW = 0, totW = 0;
    for (let i = 0; i < tiles.length; i++) {
      best[i] = tiles[i].len;
      for (let j = 0; j < i; j++) if (tiles[j].s < tiles[i].s && best[j] + tiles[i].len > best[i]) best[i] = best[j] + tiles[i].len;
      lisW = Math.max(lisW, best[i]);
      totW += tiles[i].len;
    }
    const orderRatio = totW ? lisW / totW : 1;
    const ordered = orderRatio >= 0.85;
    const tokenIdx = [];
    for (const t of tiles) for (let x = 0; x < t.len; x++) tokenIdx.push(t.d + x);
    // 常用語、需保留文字、引語比例
    let common = 0, keep = 0, inQuote = 0;
    const cm = dp.lanes[lane].common;
    for (const x of tokenIdx) {
      if (cm[x]) common++;
      const cpos = st.s[x];
      if (dp.keepChars[cpos] || p.keep) keep++;
      if (dp.qmask[cpos]) inQuote++;
    }
    const n = tokenIdx.length || 1;
    const draftChars = [st.s[tiles[0].d], st.e[tiles[tiles.length - 1].d + tiles[tiles.length - 1].len - 1]];
    return {
      cat: 'sim', lane, srcIdx: src.di, srcDocId: src.doc.id, srcName: src.doc.name, paraIdx: p.idx, type, baseType: type,
      tiles, tokenIdx, draftChars, window: [w0, w1], sentences: [si0, si1],
      metrics: { longest, tiled, winLen, coverage, tilesN: tiles.length, ordered, orderRatio, inversions: inv,
        commonRatio: common / n, keepRatio: keep / n, quoteRatio: inQuote / n },
    };
  }

  function finalizeItem(it, dp, draft, src, settings, sens) {
    const p = dp.p;
    const lane = it.lane;
    const st = dp.lanes[lane].st;
    const prm = sens[lane];
    const m = it.metrics;
    // 類型調整
    if (m.quoteRatio >= 0.8 && !settings.excludeQuotes) it.type = 'quote';
    else if (settings.lowWeightCommon && m.commonRatio >= 0.6) it.type = 'common';
    it.typeLabel = TYPE_LABEL[it.type];
    // 標籤
    const tags = [];
    if (it.baseType === 'verbatim' && m.longest >= prm.verb * 2) tags.push('longRun');
    if (it.baseType === 'paraphrase' && m.coverage >= 0.75 && m.ordered) tags.push('nearCopy');
    if (m.ordered && m.tilesN >= 3 && it.sentences[1] > it.sentences[0] && m.coverage >= 0.5) tags.push('sameOrder');
    if (m.keepRatio >= 0.5) tags.push('keepText');
    if (p.keep) tags.push('instrument');
    it.tags = tags;
    // 標示：草稿
    const segs = [];
    for (const t of it.tiles) {
      const s = st.s[t.d], e = st.e[t.d + t.len - 1];
      segs.push({ s, e, kind: t.len >= prm.verb ? 'verb' : 'phrase' });
    }
    it.draftHl = mergeSegs(segs, p.text);
    const commonSegs = [];
    for (const x of it.tokenIdx) if (dp.lanes[lane].common[x]) commonSegs.push({ s: st.s[x], e: st.e[x], kind: 'common' });
    it.draftCommon = mergeSegs(commonSegs, p.text);
    // 標示：來源
    const sl = src.lanes[lane];
    const srcSegs = new Map();
    for (const t of it.tiles) {
      for (let x = 0; x < t.len; x++) {
        const pos = t.s + x;
        const pidx = sl.para[pos];
        if (!srcSegs.has(pidx)) srcSegs.set(pidx, []);
        srcSegs.get(pidx).push({ s: sl.s[pos], e: sl.e[pos], kind: t.len >= prm.verb ? 'verb' : 'phrase' });
      }
    }
    const sdoc = src.doc;
    it.sourceParas = [...srcSegs.keys()].sort((a, b) => a - b).map(pidx => ({
      idx: pidx, hl: mergeSegs(srcSegs.get(pidx), sdoc.paragraphs[pidx].text),
      location: paraLocation(sdoc, sdoc.paragraphs[pidx]), page: sdoc.paragraphs[pidx].page, printedPage: sdoc.paragraphs[pidx].printedPage || null,
    }));
    it.srcLocation = it.sourceParas.length ? it.sourceParas[0].location + (it.sourceParas.length > 1 ? ' 等 ' + it.sourceParas.length + ' 段' : '') : '';
    it.draftLocation = paraLocation(draft, p);
    it.chapter = p.chapter;
    it.chapterKey = p.chapterKey;
    it.isMethods = !!p.isMethods;
    // 引註情境
    const prevPara = draft.paragraphs[p.idx - 1];
    it.citation = cit.analyzeContext(p, it.draftChars[0], it.draftChars[1], sdoc.sourceKey,
      { prevParaLast: p.blockQuote && prevPara ? lastSentenceCites(prevPara) : null });
    it.sourceKey = sdoc.sourceKey ? sdoc.sourceKey.display : '';
    // 理由
    const unit = lane === 'zh' ? '字' : '個英文詞';
    const reasons = [];
    if (it.baseType === 'verbatim') reasons.push('有連續 ' + m.longest + ' ' + unit + '與來源完全相同' + (tags.includes('longRun') ? '（長句重合）' : ''));
    else reasons.push('與來源有 ' + m.tilesN + ' 處片語重合，涵蓋相關句子 ' + Math.round(m.coverage * 100) + '% 的內容' +
      (tags.includes('nearCopy') ? '，只替換了少數詞語' : '') + (m.ordered ? '，片語順序與來源一致' : '，片語順序與來源不同（可能調整過語序）'));
    if (tags.includes('sameOrder')) reasons.push('跨句沿用來源的句型與論述順序');
    const cs = it.citation.status;
    reasons.push(it.citation.summary);
    if (it.baseType === 'verbatim' && cs === 'matched' && m.quoteRatio < 0.5) reasons.push('逐字重合但未加引號：若是直接引用，請加引號並標註頁碼；若是轉述，請用自己的方式改寫');
    if (it.type === 'quote') reasons.push('重合文字位於已標示的引號內，請確認引註與頁碼');
    if (it.type === 'common') reasons.push('重合內容多為學術常用語或固定術語，已降低排序權重');
    if (it.isMethods && settings.lowWeightMethods) reasons.push('位於方法章，常見的方法描述已降低排序權重');
    if (tags.includes('keepText') || tags.includes('instrument')) reasons.push('含需逐字保留的內容（研究工具題項、正式名稱或固定術語），請人工判斷是否應保留');
    if (it.altLocations) reasons.push('此來源另有 ' + it.altLocations + ' 處相同文字');
    it.reasons = reasons;
    // 系統建議（不自動套用）
    let sug;
    if (it.type === 'common') sug = '常見用語';
    else if (it.type === 'quote') sug = '需檢查直接引語';
    else if (tags.includes('keepText') || tags.includes('instrument')) sug = '需人工複核';
    else if (cs === 'none' || cs === 'unknown-none') sug = '需補引註';
    else if (cs === 'matched') sug = (it.baseType === 'verbatim' && m.quoteRatio < 0.5) ? '需檢查直接引語' : '已核對引註';
    else sug = '需人工複核';
    it.suggestion = sug;
    // 排序權重
    const factors = [];
    const unitsMatched = m.tiled / prm.verb;
    let score = unitsMatched;
    const typeF = { verbatim: 1, paraphrase: 0.8, common: 0.25, quote: 0.3 }[it.type];
    if (typeF !== 1) factors.push({ label: TYPE_LABEL[it.type], v: typeF });
    score *= typeF;
    if (settings.lowWeightCommon && m.commonRatio > 0 && it.type !== 'common') {
      const f = 1 - 0.6 * m.commonRatio;
      factors.push({ label: '常用語占 ' + Math.round(m.commonRatio * 100) + '%', v: f });
      score *= f;
    }
    if (it.isMethods && settings.lowWeightMethods) { factors.push({ label: '方法章', v: 0.6 }); score *= 0.6; }
    if (p.kind === 'reference') { factors.push({ label: '參考文獻列表', v: 0.2 }); score *= 0.2; }
    const citF = it.type === 'common' ? 1 : { none: 1.4, 'unknown-none': 1.2, mismatch: 1.2, 'year-mismatch': 1.1, 'matched-far': 1.0, 'unknown-cited': 1.0, matched: 0.7 }[cs] || 1;
    if (citF !== 1) { factors.push({ label: { none: '附近未見引註', 'unknown-none': '附近未見引註', mismatch: '引註與來源不符', 'year-mismatch': '年份不一致', matched: '附近已有對應引註' }[cs] || cs, v: citF }); score *= citF; }
    if (tags.includes('keepText') || tags.includes('instrument')) { factors.push({ label: '需保留文字', v: 0.5 }); score *= 0.5; }
    it.weight = { score: Math.round(score * 100) / 100, factors, base: Math.round(unitsMatched * 100) / 100 };
    it.priority = it.type === 'common' ? 'low' : (score >= 2.5 ? 'high' : (score >= 1.1 ? 'mid' : 'low'));
    // 相似比例：記錄涵蓋的 token 與類別
    it.countsInRatio = it.type !== 'quote';
    const cat = it.type === 'common' ? 3 : (tags.includes('keepText') || tags.includes('instrument') ? 4 : (it.baseType === 'paraphrase' ? 2 : 1));
    for (const x of it.tokenIdx) {
      if (it.type === 'quote') continue;
      dp.covered[lane][x] = 1;
      const prev = dp.catMark[lane][x];
      const isQ = dp.qmask[st.s[x]];
      const c = isQ ? 5 : cat;
      if (!prev || rank(c) > rank(prev)) dp.catMark[lane][x] = c;
    }
    it.draftText = p.text;
    it.fingerprint = 'S|' + tu.hash32(p.text.slice(it.draftChars[0], it.draftChars[1])) + '|' + sdoc.name + '|' +
      tu.hash32(it.sourceParas.map(sp => sp.hl.map(h => sdoc.paragraphs[sp.idx].text.slice(h.s, h.e)).join('')).join('|'));
  }

  function rank(c) { return { 4: 5, 5: 4, 3: 3, 1: 2, 2: 1 }[c] || 0; }

  function lastSentenceCites(p) {
    if (!p || !p.sentences || !p.sentences.length) return null;
    const ls = p.sentences[p.sentences.length - 1];
    return (p.citations || []).filter(c => c.start >= ls.start && c.kind !== 'locator');
  }

  function mergeSegs(segs, text) {
    if (!segs.length) return [];
    segs.sort((a, b) => a.s - b.s);
    const out = [];
    for (const g of segs) {
      const last = out[out.length - 1];
      if (last && last.kind === g.kind && g.s <= last.e + 3 && !/[\p{L}\p{N}]/u.test(text.slice(last.e, g.s))) { last.e = Math.max(last.e, g.e); continue; }
      if (last && g.s < last.e) { if (g.e > last.e) out.push({ s: last.e, e: g.e, kind: g.kind }); continue; }
      out.push({ s: g.s, e: g.e, kind: g.kind });
    }
    return out;
  }

  /* ---------- 直接引語 ---------- */

  function quoteItem(draft, p, q, srcs, sens, vocab, settings, index) {
    const prevPara = draft.paragraphs[p.idx - 1];
    const isBlock = q.kind === 'block';
    const ctx = cit.analyzeContext(p, q.start, q.end, null, { prevParaLast: isBlock && prevPara ? lastSentenceCites(prevPara) : null });
    const nearCites = (p.citations || []).filter(c => {
      const si = cit.sentenceIndexAt(p.sentences, c.start);
      const q0 = cit.sentenceIndexAt(p.sentences, q.start), q1 = cit.sentenceIndexAt(p.sentences, Math.max(q.start, q.end - 1));
      return si >= q0 - 1 && si <= q1 + 1;
    });
    const prevCites = isBlock && prevPara ? (lastSentenceCites(prevPara) || []) : [];
    const allNear = nearCites.concat(prevCites);
    const authored = allNear.filter(c => ['paren', 'narrative', 'footnote', 'personal'].includes(c.kind));
    const locs = [...new Set(allNear.filter(c => c.locator).map(c => c.locator.trim()).concat(allNear.filter(c => c.kind === 'locator').map(c => c.locator.trim())))];
    // 在來源中搜尋引文
    // 搜尋來源時去掉引文內的文內引註（例如區塊引文結尾的 (Harper, 2018, p. 114)）
    let inner = p.text.slice(q.innerStart, q.innerEnd);
    const citesIn = (p.citations || []).filter(c => c.groupStart >= q.innerStart && c.groupEnd <= q.innerEnd).sort((a, b) => b.groupStart - a.groupStart);
    for (const c of citesIn) inner = inner.slice(0, c.groupStart - q.innerStart) + ' ' + inner.slice(c.groupEnd - q.innerStart);
    const found = findInSources(inner, srcs, sens, vocab, index);
    const reasons = [];
    const lang = q.han >= q.words ? 'zh' : 'en';
    reasons.push((isBlock ? '區塊引文' : '直接引語') + '（' + (lang === 'zh' ? q.han + ' 字' : q.words + ' 個英文詞') + '）');
    let sug;
    let citeSummary;
    if (!authored.length) {
      citeSummary = '引語附近（同句與前後句' + (isBlock ? '、前一段末句' : '') + '）未偵測到文內引註';
      reasons.push(citeSummary);
      sug = '需補引註';
    } else {
      citeSummary = '附近引註：' + authored.map(c => c.text + (c.kind === 'footnote' && c.fnText ? '：' + c.fnText.slice(0, 40) : '')).join('、');
      reasons.push(citeSummary);
      if (!locs.length) { reasons.push('未偵測到頁碼或其他定位資訊（如 p. 23、頁 23、para. 4）'); sug = '需檢查直接引語'; }
      else { reasons.push('已標示定位資訊：' + locs.join('、')); sug = '已核對引註'; }
    }
    let foundInfo = null;
    if (found) {
      const sdoc = found.src.doc;
      const sp = sdoc.paragraphs[found.paras[0].idx];
      foundInfo = { name: sdoc.name, location: found.paras[0].location, coverage: found.coverage, paras: found.paras, docId: sdoc.id };
      reasons.push('在來源「' + sdoc.name + '」' + found.paras[0].location + '找到' + (found.coverage >= 0.95 ? '相同' : '相近（' + Math.round(found.coverage * 100) + '%）') + '的文字');
      if (sdoc.sourceKey && authored.length) {
        const ok = authored.some(c => cit.citeMatchesKey(c, sdoc.sourceKey) === 'match');
        if (!ok) { reasons.push('附近引註與找到的來源（' + sdoc.sourceKey.display + '）不一致，請確認'); if (sug === '已核對引註') sug = '需人工複核'; }
      }
      // 頁碼核對：只有在來源有可信的頁碼標示時才比較
      const pageNums = locs.map(l => (/(\d+)/.exec(l) || [])[1]).filter(Boolean).map(Number);
      if (pageNums.length && sp.printedPage) {
        const pp = Number(sp.printedPage);
        if (!pageNums.includes(pp)) reasons.push('草稿標示的頁碼（' + locs.join('、') + '）與來源推測的版面頁碼（' + pp + '）不同，請對照原刊物核對');
        else reasons.push('草稿標示的頁碼與來源推測的版面頁碼一致');
      } else if (pageNums.length && sdoc.format === 'pdf') {
        reasons.push('來源只能確認為 PDF 第 ' + sp.page + ' 頁，請自行核對原刊物頁碼');
      }
      if (found.coverage < 0.95) reasons.push('引文與來源文字不完全相同，請核對是否忠實引用');
    } else {
      reasons.push('未在已上傳的來源中找到相同文字（可能來自未上傳的文獻，或引文與原文有出入）');
      if (sug === '已核對引註') sug = '需人工複核';
    }
    if (lang === 'en' && q.words >= 40 && !isBlock) reasons.push('英文引文達 40 字以上，APA 7 建議改用區塊引文格式');
    const it = {
      cat: 'quote', type: isBlock ? 'block' : 'quote', typeLabel: isBlock ? '區塊引文' : '直接引語', paraIdx: p.idx,
      draftHl: [{ s: q.start, e: q.end, kind: 'quote' }], draftCommon: [], draftChars: [q.start, q.end], draftText: p.text,
      draftLocation: paraLocation(draft, p), chapter: p.chapter, chapterKey: p.chapterKey, reasons, suggestion: sug,
      citation: { summary: citeSummary, status: authored.length ? (locs.length ? 'matched' : 'no-locator') : 'none' },
      found: foundInfo, srcName: foundInfo ? foundInfo.name : '', srcLocation: foundInfo ? foundInfo.location : '',
      sourceParas: found ? found.paras : [], srcDocId: foundInfo ? foundInfo.docId : null,
      priority: sug === '需補引註' ? 'high' : (sug === '需檢查直接引語' || sug === '需人工複核' ? 'mid' : 'low'),
      weight: { score: 0, factors: [] }, metrics: {}, tags: [], excludedFromSimilarity: !!settings.excludeQuotes,
    };
    it.fingerprint = 'Q|' + tu.hash32(inner) + '|' + tu.hash32(p.text.slice(0, 40));
    return it;
  }

  function findInSources(text, srcs, sens, vocab, index) {
    const tk = tu.tokenize(text, {});
    let best = null;
    for (const lane of ['zh', 'en']) {
      const toks = tk[lane].tok.filter(t => t !== null);
      const k = sens[lane].k;
      if (toks.length < Math.max(k, 4)) continue;
      const Q = Int32Array.from(toks.map(t => vocab.id(t)));
      const votes = new Map();
      for (let i = 0; i + k <= Q.length; i++) {
        if (!validSeed(Q, i, k, vocab)) continue;
        const post = index[lane].get(hashAt(Q, i, k));
        if (post === undefined) continue;
        const plist = typeof post === 'number' ? [post] : post;
        for (const packed of plist) {
          if (packed < 0) continue;
          const di = Math.floor(packed / 4194304), j = packed % 4194304;
          const key = di + ':' + Math.floor((j - i) / 16);
          votes.set(key, (votes.get(key) || 0) + 1);
        }
      }
      const top = [...votes.entries()].sort((a, b) => b[1] - a[1]).slice(0, 3);
      for (const [key] of top) {
        const [diS, bS] = key.split(':');
        const src = srcs[Number(diS)];
        const S = src.lanes[lane].ids;
        const start = Math.max(0, Number(bS) * 16 - 16);
        const end = Math.min(S.length, start + Q.length + 48);
        const g = gst(Q, S.subarray(start, end), sens[lane].mml, (A, p, j) => { for (let x = 0; x < j; x++) if (!vocab.stop[A[p + x]]) return false; return true; });
        let tiled = 0;
        for (const v of g.mA) tiled += v;
        const coverage = tiled / Q.length;
        if (coverage < 0.6 || (best && coverage <= best.coverage)) continue;
        const sl = src.lanes[lane];
        const segs = new Map();
        for (const t of g.tiles) for (let x = 0; x < t.len; x++) {
          const pos = start + t.q + x;
          const pidx = sl.para[pos];
          if (!segs.has(pidx)) segs.set(pidx, []);
          segs.get(pidx).push({ s: sl.s[pos], e: sl.e[pos], kind: 'verb' });
        }
        const paras = [...segs.keys()].sort((a, b) => a - b).map(pidx => ({ idx: pidx, hl: mergeSegs(segs.get(pidx), src.doc.paragraphs[pidx].text),
          location: paraLocation(src.doc, src.doc.paragraphs[pidx]), page: src.doc.paragraphs[pidx].page, printedPage: src.doc.paragraphs[pidx].printedPage || null }));
        best = { src, coverage, paras };
      }
    }
    return best;
  }

  /* ---------- 參考文獻核對項目 ---------- */

  function refItem(kind, rec, draft, n) {
    const base = { cat: 'ref', paraIdx: null, draftHl: [], draftCommon: [], metrics: {}, tags: [], weight: { score: 0, factors: [] }, sourceParas: [] };
    if (kind === 'missing') {
      const c = rec.cite;
      const p = draft.paragraphs[c.paraIdx];
      return Object.assign(base, {
        id: 'R' + n, type: rec.kindOf === 'year' ? 'year' : (rec.kindOf === 'spelling' ? 'spelling' : 'missing'),
        typeLabel: rec.kindOf === 'year' ? '年份不一致' : (rec.kindOf === 'spelling' ? '作者拼法可能不一致' : '參考文獻缺少此條目'),
        paraIdx: c.paraIdx, draftText: p.text, draftChars: [c.start, c.end], draftHl: [{ s: c.start, e: c.end, kind: 'cite' }],
        draftLocation: paraLocation(draft, p), chapter: p.chapter, chapterKey: p.chapterKey,
        reasons: ['文內引註「' + c.text.trim() + '」' + (c.kind === 'narrative' ? '（敘述式）' : '') + '在參考文獻列表中找不到相同作者與年份的條目' + (rec.count > 1 ? '（文中共出現 ' + rec.count + ' 次）' : ''),
          rec.hint || '請補上這筆參考文獻，或確認引註的作者與年份是否正確（系統不會代填作者、年份、頁碼或 DOI）'],
        suggestion: '需補引註', priority: rec.kindOf ? 'mid' : 'high', citation: { summary: '' }, srcName: '', srcLocation: '',
        fingerprint: 'R|missing|' + (c.firstNorm || c.first) + '|' + c.year,
      });
    }
    if (kind === 'uncited') {
      const e = rec.entry;
      const p = draft.paragraphs[e.paraIdx];
      return Object.assign(base, {
        id: 'R' + n, type: 'uncited', typeLabel: '參考文獻未在正文引用', paraIdx: e.paraIdx, draftText: p.text, draftChars: [0, p.text.length],
        draftHl: [], draftLocation: paraLocation(draft, p), chapter: p.chapter, chapterKey: p.chapterKey,
        reasons: ['參考文獻條目「' + e.raw.slice(0, 80) + (e.raw.length > 80 ? '…' : '') + '」在正文中找不到對應的文內引註', '請確認是否需要在正文引用，或從參考文獻列表移除'],
        suggestion: '需人工複核', priority: 'mid', citation: { summary: '' }, srcName: '', srcLocation: '',
        fingerprint: 'R|uncited|' + tu.hash32(e.raw),
      });
    }
    if (kind === 'personal') {
      const e = rec.entry;
      const p = draft.paragraphs[e.paraIdx];
      return Object.assign(base, {
        id: 'R' + n, type: 'personal', typeLabel: '個人通訊不列入參考文獻', paraIdx: e.paraIdx, draftText: p.text, draftChars: [0, p.text.length],
        draftLocation: paraLocation(draft, p), chapter: p.chapter, chapterKey: p.chapterKey,
        reasons: ['APA 7：個人通訊（personal communication）只需文內引註，不列入參考文獻列表'],
        suggestion: '需人工複核', priority: 'low', citation: { summary: '' }, srcName: '', srcLocation: '',
        fingerprint: 'R|personal|' + tu.hash32(e.raw),
      });
    }
    const idxs = rec.indexes;
    const e0 = draft.refEntries[idxs[0]];
    const p = draft.paragraphs[e0.paraIdx];
    return Object.assign(base, {
      id: 'R' + n, type: 'suffix', typeLabel: '同作者同年份需加 a／b', paraIdx: e0.paraIdx, draftText: p.text, draftChars: [0, p.text.length],
      draftLocation: paraLocation(draft, p), chapter: p.chapter, chapterKey: p.chapterKey,
      reasons: ['參考文獻中有 ' + idxs.length + ' 筆同作者、同年份的條目：' + idxs.map(i => draft.refEntries[i].raw.slice(0, 40)).join('；'),
        'APA 7 需在年份後加 a、b（依標題排序），文內引註也要對應使用'],
      suggestion: '需人工複核', priority: 'mid', citation: { summary: '' }, srcName: '', srcLocation: '',
      fingerprint: 'R|suffix|' + tu.hash32(idxs.join(',')),
    });
  }

  const api = { run, SENS, STATUS, TYPE_LABEL, defaultSettings, paraLocation, pageLabel, mergeSegs, gst, keyBasisLabel };
  TCC.matcher = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

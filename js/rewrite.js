/* 相似率門檻與段落改寫：候選段落、段落功能與改寫指引、改寫驗證、工作稿、修訂紀錄、作者先寫的輔助檢查。
 * 原則：保留原意、術語、數據與既有引註；不得刪引註、不得用隱藏字元或改計分設定來降低相似率；不編造文獻。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const tu = TCC.textutil;
  const cit = TCC.citations;

  /* ---------- 候選段落 ---------- */

  const TAG_SCORE = { longRun: 3, nearCopy: 2, sameOrder: 1 };
  function tagScore(ps) { return (ps.tags || []).reduce((s, t) => s + (TAG_SCORE[t] || 0), 0); }

  /**
   * 依「對全文相似率的實際貢獻」排序（同一處文字只算一次），選出本批建議改寫的段落。
   * work: Map(paraIdx → {status})，略過的段落不再建議。
   */
  function candidates(results, work, target) {
    const ratio = results.ratio.pct;
    const all = results.paraStats.filter(p => p.covered > 0).map(p => {
      const its = results.items.filter(x => x.cat === 'sim' && x.paraIdx === p.paraIdx);
      const commonOnly = its.length > 0 && its.every(x => x.type === 'common');
      // 排序用：只有常見用語的段落排在真正沿用來源文字的段落之後（不影響實際貢獻的加總）
      return Object.assign({}, p, { tagScore: tagScore(p), commonOnly, rank: p.contribution * (commonOnly ? 0.5 : 1) });
    });
    const keepHeavy = all.filter(p => p.keepShare >= 0.7);
    const pool = all.filter(p => p.keepShare < 0.7);
    pool.sort((a, b) => b.rank - a.rank || b.tagScore - a.tagScore || a.paraIdx - b.paraIdx);
    const skipped = p => work && work.get(p.paraIdx) && work.get(p.paraIdx).status === 'skipped';
    const need = Math.max(0, ratio - target) + 2;
    const batch = [];
    let acc = 0;
    if (ratio >= target) {
      for (const p of pool) {
        if (skipped(p)) continue;
        if (batch.length >= 8 || (acc >= need && batch.length)) break;
        batch.push(p);
        acc += p.contribution;
      }
    }
    const others = pool.filter(p => !batch.includes(p));
    const b = results.ratio.breakdown;
    const residualKeep = (b.keep ? b.keep.pct : 0) + (b.common ? b.common.pct : 0);
    return { ratio, target, over: ratio >= target, batch, batchSum: acc, need, keepHeavy, others,
      mostlyKeep: ratio >= target && residualKeep >= (ratio - target) && residualKeep >= ratio * 0.5 };
  }

  /* ---------- 段落功能與改寫指引 ---------- */

  const FUNCS = [
    [/摘\s*要|abstract/i, '摘要'],
    [/目的|研究問題|research\s+questions?|purpose/i, '研究目的與問題'],
    [/文獻|literature|理論|theor|相關研究/i, '文獻回顧'],
    [/方法|method|工具|對象|participants|procedure|instrument|data\s+(?:collection|analysis)/i, '研究方法說明'],
    [/結果|results?|findings?/i, '研究結果'],
    [/討論|discussion/i, '討論'],
    [/結論|建議|conclusions?|implications?/i, '結論與建議'],
    [/緒論|導論|前言|introduction|背景|動機/i, '研究背景與動機'],
  ];
  function paragraphFunction(p) {
    const path = (p.sectionPath || []).slice().reverse().join(' ') + ' ' + (p.chapter || '');
    for (const [re, name] of FUNCS) if (re.test(path)) return name;
    return '一般論述';
  }

  const STRATEGY = {
    '文獻回顧': ['依你的研究問題重新組織這些發現，而不是照來源的順序轉述', '比較不同研究的觀點：哪裡相同、哪裡不同、各有什麼限制', '說明這份文獻和你的研究有什麼關係（支持、對照，或留下的空白）', '定義與研究結果改寫後仍要保留出處'],
    '研究背景與動機': ['從你自己的觀察或研究情境出發，再連到文獻', '說明為什麼這個問題值得研究、和你的研究對象有什麼關係'],
    '研究目的與問題': ['用你的研究變項與對象直接寫出目的，不需要沿用他人的句型'],
    '研究方法說明': ['描述你自己研究的實際做法：對象、程序、工具與分析', '量表名稱、統計方法等術語保留原樣；沿用他人工具時保留出處'],
    '研究結果': ['用你的數據說話，數字與統計值不可改動', '和文獻比較時，說明是與哪一份文獻比較'],
    '討論': ['先寫你的發現，再對照文獻說明相同或不同之處與可能原因'],
    '結論與建議': ['回到你的研究問題，建議要根據你自己的結果'],
    '摘要': ['用你自己的研究內容（對象、方法、主要發現）重寫，避免沿用他人摘要的句型'],
    '一般論述': ['先想清楚這段要說明什麼，再用自己的論述順序重寫'],
  };

  const RE_NUM = /(?:[ptFrRχ]\s*[(（]?\s*\d*\s*[)）]?\s*[=<>＝＜＞]\s*)?[-−]?\d+(?:[.,]\d+)*%?/g;

  function numbersOf(text, skipSpans) {
    const out = [];
    RE_NUM.lastIndex = 0;
    let m;
    while ((m = RE_NUM.exec(text))) {
      if (skipSpans && skipSpans.some(([s, e]) => m.index >= s && m.index < e)) continue;
      const v = m[0].replace(/\s+/g, '');
      if (/^(19|20)\d{2}$/.test(v) && skipSpans) continue;
      out.push(v);
    }
    return out;
  }

  function citeSpans(p) { return (p.citations || []).map(c => [Math.min(c.start, c.groupStart), c.groupEnd]); }

  /** 改寫指引：段落功能、建議做法、應保留的內容、需補查的引註。 */
  function guidance(p, items, docsById) {
    const fn = paragraphFunction(p);
    const keep = [];
    const cites = (p.citations || []).filter(c => c.kind !== 'locator');
    const seen = new Set();
    for (const c of cites) { const t = c.text.trim(); if (!seen.has(t)) { seen.add(t); keep.push({ kind: '引註', text: t }); } }
    for (const n of [...new Set(numbersOf(p.text, citeSpans(p)))]) keep.push({ kind: '數據', text: n });
    for (const k of (p.keepSpans || [])) keep.push({ kind: k.kind === 'term' ? '固定術語' : (k.kind === 'title' ? '正式名稱' : '正式名稱'), text: k.text });
    for (const q of (p.quotes || []).filter(x => x.isQuotation)) keep.push({ kind: '直接引語', text: p.text.slice(q.start, q.end) });
    const needs = [];
    const overlaps = [];
    for (const it of items.filter(x => x.cat === 'sim')) {
      const src = docsById.get(it.srcDocId);
      const st = it.citation ? it.citation.status : '';
      overlaps.push({ id: it.id, type: it.typeLabel, src: it.srcName, key: it.sourceKey || '', status: st, summary: it.citation ? it.citation.summary : '',
        draft: it.draftHl.map(h => (it.draftText || p.text).slice(h.s, h.e)).join('…'), loc: it.srcLocation, srcDoc: src });
      if (st === 'none' || st === 'unknown-none') needs.push('與「' + it.srcName + '」重合的句子附近沒有引註' + (it.sourceKey ? '（此來源設定為：' + it.sourceKey + '）' : '') + '：若內容來自這份文獻，改寫後仍需補上引註；不確定時先標「【待補引註】」');
      else if (st === 'mismatch' || st === 'year-mismatch') needs.push('附近的引註與「' + it.srcName + '」不一致，請確認這段內容的真正出處');
      else if (st === 'matched-far') needs.push('對應「' + it.srcName + '」的引註不在相鄰句，改寫時請把引註放在它支持的論點旁');
    }
    const keepInstrument = !!p.keep;
    return { fn, strategies: STRATEGY[fn] || STRATEGY['一般論述'], keep, needs: [...new Set(needs)], overlaps, keepInstrument };
  }

  /* ---------- 改寫驗證 ---------- */

  const EMPHASIS_ZH = ['明確證實', '證實了', '證明了', '充分證明', '毫無疑問', '無庸置疑', '完全', '一定', '必然', '絕對', '顯然', '大幅', '極為', '非常顯著', '全面'];
  const EMPHASIS_EN = ['clearly proves', 'proves that', 'proved that', 'definitely', 'undoubtedly', 'certainly', 'always', 'conclusively', 'clearly demonstrates', 'without doubt', 'strongly confirms'];

  function citeKey(c) {
    if (c.kind === 'footnote') return 'fn:' + c.fnId;
    if (c.kind === 'numeric') return 'num:' + c.numbers.replace(/\s+/g, '');
    if (c.kind === 'locator') return null;
    const a = c.lang === 'zh' ? (c.first || c.authorRaw || '') : (c.firstNorm || '');
    return 'ay:' + a + '|' + (c.year || '');
  }

  function citeMatchSet(cites) {
    const m = new Map();
    for (const c of cites) { const k = citeKey(c); if (k && !m.has(k)) m.set(k, c); }
    return m;
  }

  function sameCite(a, b) {
    if (a.kind === 'footnote' || b.kind === 'footnote') return a.kind === b.kind && a.fnId === b.fnId;
    if (a.kind === 'numeric' || b.kind === 'numeric') return a.kind === b.kind && a.numbers.replace(/\s+/g, '') === b.numbers.replace(/\s+/g, '');
    if (!a.yearBase || a.yearBase !== b.yearBase || (a.suffix || '') !== (b.suffix || '')) return false;
    if (a.lang === 'zh' || b.lang === 'zh') {
      const ra = a.authorRaw || a.first || '', rb = b.authorRaw || b.first || '';
      return !!(a.first && rb.includes(a.first)) || !!(b.first && ra.includes(b.first));
    }
    return a.firstNorm === b.firstNorm;
  }

  function longestCommon(a, b) {
    const x = tu.tokenize(a, {}), y = tu.tokenize(b, {});
    let best = 0;
    for (const lane of ['zh', 'en']) {
      const A = x[lane].tok.filter(t => t !== null), B = y[lane].tok.filter(t => t !== null);
      if (!A.length || !B.length) continue;
      let prev = new Uint16Array(B.length + 1);
      for (let i = 1; i <= A.length; i++) {
        const cur = new Uint16Array(B.length + 1);
        for (let j = 1; j <= B.length; j++) if (A[i - 1] === B[j - 1]) { cur[j] = prev[j - 1] + 1; if (cur[j] > best) best = cur[j]; }
        prev = cur;
      }
    }
    return best;
  }

  /**
   * 改寫後，原有引註是否仍然接在同一個主張上：依句子對齊找出引註所在句子的對應句。
   * 回傳 [{ kind:'moved'|'changed', cite, from, to, fromText, toText }]（句子編號從 0 開始）。
   */
  function citationClaims(orig, newText) {
    const out = [];
    const text = String(newText || '');
    const sa = tu.splitSentences(orig.text || ''), sb = tu.splitSentences(text);
    if (!sa.length || !sb.length || !TCC.diff) return out;
    const A = sa.map(x => orig.text.slice(x.start, x.end)), B = sb.map(x => text.slice(x.start, x.end));
    const pairs = new Map();
    for (const x of TCC.diff.alignSentences(A, B)) if (x.a !== null && x.b !== null) pairs.set(x.a, x);
    const newCites = cit.detectCitations(text).filter(c => c.kind !== 'locator');
    const seen = new Set();
    for (const c of (orig.citations || [])) {
      if (!['paren', 'narrative', 'footnote'].includes(c.kind)) continue;
      const key = c.kind + '|' + (c.fnId || c.firstNorm || c.first) + '|' + (c.year || '');
      if (seen.has(key)) continue;
      seen.add(key);
      const hits = newCites.filter(n => sameCite(c, n));
      if (!hits.length) continue; // 引註被刪除：由 validate 擋下
      const from = cit.sentenceIndexAt(sa, c.start);
      const pair = pairs.get(from);
      if (pair && hits.some(n => cit.sentenceIndexAt(sb, n.start) === pair.b)) {
        if (pair.sim < 0.35) out.push({ kind: 'changed', cite: c, from, to: pair.b, fromText: A[from], toText: B[pair.b] });
        continue;
      }
      const to = cit.sentenceIndexAt(sb, hits[0].start);
      out.push({ kind: 'moved', cite: c, from, to, fromText: A[from], toText: B[to] });
    }
    return out;
  }

  /** 原本是區塊引文的段落，改寫後是否仍與原引文逐字相同（去掉引註後比較）。 */
  function stillQuoted(p, text) {
    let inner = p.text;
    const cs = (p.citations || []).slice().sort((a, b) => b.groupStart - a.groupStart);
    for (const c of cs) inner = inner.slice(0, Math.min(c.start, c.groupStart)) + ' ' + inner.slice(c.groupEnd);
    const zh = tu.countHan(inner) >= tu.countWords(inner);
    return longestCommon(inner, text) >= (zh ? 13 : 8);
  }

  /**
   * 驗證改寫結果。回傳 { errors:[], warnings:[], infos:[], cleaned, removedCites:[], addedCites:[] }
   * ctx: { refEntries, sens, footnotes }
   */
  function validate(orig, newText, ctx) {
    ctx = ctx || {};
    const errors = [], warnings = [], infos = [];
    let text = String(newText || '');
    const hidden = tu.stripHidden(text);
    if (hidden.removed) { text = hidden.text; infos.push('已移除 ' + hidden.removed + ' 個零寬或隱藏控制字元（這類字元不會降低相似率，也不該出現在論文中）。'); }
    const scan = tu.integrityScan(text);
    if (scan.confusableWords.length) errors.push('含有外形和英文字母相同的其他文字（例如：' + scan.confusableWords.slice(0, 3).join('、') + '），請改回一般英文字母；這種寫法不會降低相似率。');
    if (!text.trim()) errors.push('改寫內容是空的。');
    const newCites = cit.detectCitations(text, ctx.footnotes);
    const oldCites = (orig.citations || []).filter(c => c.kind !== 'locator');
    const removed = [];
    for (const c of oldCites) if (!newCites.some(n => n.kind !== 'locator' && sameCite(c, n))) removed.push(c);
    const uniqRemoved = [...citeMatchSet(removed).values()];
    if (uniqRemoved.length) errors.push('移除了原有的引註：' + uniqRemoved.map(c => c.text.trim()).join('、') + '。引用他人的觀點或結果時，改寫後仍要保留來源。');
    const added = newCites.filter(n => n.kind !== 'locator' && !oldCites.some(c => sameCite(c, n)));
    const entries = ctx.refEntries || [];
    const unknown = added.filter(n => {
      if (n.kind === 'footnote' || n.kind === 'numeric' || n.kind === 'personal') return true;
      return !entries.some(e => {
        const k = cit.keyFromParts(e.lang === 'zh' ? e.authors.join('、') : e.authors.map(a => a.split(',')[0].trim()).join(', '), e.year, 'reference');
        return k && cit.authorMatch(n, k) && cit.yearMatch(n, k);
      });
    });
    if (unknown.length) warnings.push('新增了原段落沒有、參考文獻列表也找不到的引註：' + [...citeMatchSet(unknown).values()].map(c => c.text.trim()).join('、') + '。請確認這筆文獻真的存在並已閱讀，不要使用推測的作者或年份。');
    else if (added.length) infos.push('新增了引註：' + [...citeMatchSet(added).values()].map(c => c.text.trim()).join('、') + '（參考文獻列表中有對應條目）。');
    // 數據
    const oldNums = numbersOf(orig.text, citeSpans(orig));
    const newNums = new Set(numbersOf(text, newCites.map(c => [Math.min(c.start, c.groupStart), c.groupEnd])));
    const lostNums = [...new Set(oldNums.filter(n => !newNums.has(n)))];
    if (lostNums.length) warnings.push('原段落的數據可能被改動或刪除：' + lostNums.join('、') + '。研究數據需保留原樣。');
    // 術語、正式名稱
    const lostTerms = [...new Set((orig.keepSpans || []).map(k => k.text).filter(t => t && !text.includes(t)))];
    if (lostTerms.length) warnings.push('原段落中的固定術語或正式名稱沒有出現在改寫中：' + lostTerms.join('、') + '。請確認名稱沒有被改寫。');
    // 直接引語
    const sens = ctx.sens || { zh: { verb: 13 }, en: { verb: 8 } };
    const quotedNow = tu.findQuoteSpans(text).map(q => text.slice(q.innerStart, q.innerEnd));
    for (const q of (orig.quotes || []).filter(x => x.isQuotation)) {
      const inner = orig.text.slice(q.innerStart, q.innerEnd);
      if (q.kind === 'block' || quotedNow.some(x => x.includes(inner) || inner.includes(x) && x.length >= inner.length * 0.9)) continue;
      const lc = longestCommon(inner, text);
      const thr = q.han >= q.words ? sens.zh.verb : sens.en.verb;
      if (lc >= thr) errors.push('原本的直接引語「' + inner.slice(0, 24) + (inner.length > 24 ? '…' : '') + '」已去掉引號，但仍有連續 ' + lc + (q.han >= q.words ? ' 字' : ' 詞') + '與原引文相同：請保留引號與頁碼，或真正用自己的話轉述。');
      else infos.push('原本的直接引語已改為轉述：請確認意思沒有改變，且仍保留出處。');
    }
    const oldQ = new Set((orig.quotes || []).filter(x => x.isQuotation).map(q => orig.text.slice(q.innerStart, q.innerEnd)));
    const newQ = tu.findQuoteSpans(text).filter(q => { const inner = text.slice(q.innerStart, q.innerEnd); return (tu.countHan(inner) >= 10 || tu.countWords(inner) >= 5) && !oldQ.has(inner); });
    if (newQ.length) warnings.push('新增了 ' + newQ.length + ' 處加引號的文字。直接引語會從相似比例中排除，只有真正逐字引用、並附上引註與頁碼時才應加引號。');
    // 論述強度
    const lang = tu.langOf(text);
    const list = lang === 'en' ? EMPHASIS_EN : EMPHASIS_ZH;
    const lowNew = text.toLowerCase(), lowOld = orig.text.toLowerCase();
    const emph = list.filter(w => lowNew.includes(w) && !lowOld.includes(w));
    if (emph.length) warnings.push('加入了原文沒有的強調語氣：' + emph.join('、') + '。請確認沒有誇大原本的論述強度。');
    // 引註是否仍接在同一個主張上
    for (const x of citationClaims(orig, text)) {
      if (x.kind === 'moved') warnings.push('引註「' + x.cite.text.trim() + '」原本在第 ' + (x.from + 1) + ' 句，改寫後在第 ' + (x.to + 1) + ' 句：請確認它仍然支持同一個主張。');
      else infos.push('引註「' + x.cite.text.trim() + '」所在的第 ' + (x.from + 1) + ' 句改寫幅度較大，請確認引註仍然支持改寫後的說法。');
    }
    // 待補
    const todo = (text.match(/【待補[^】]*】/g) || []).length;
    if (todo) infos.push('文中有 ' + todo + ' 處「待補」標記，交稿前請補上真實來源或內容。');
    const r = text.length / Math.max(1, orig.text.length);
    if (r < 0.6 || r > 1.6) infos.push('長度與原段落差異較大（' + Math.round(r * 100) + '%），請確認沒有遺漏或加入原文沒有的內容。');
    return { errors, warnings, infos, cleaned: text, removedCites: uniqRemoved, addedCites: added, hiddenRemoved: hidden.removed };
  }

  /* ---------- 工作稿 ---------- */

  /** 以原稿為底、套用已確認的改寫，產生新的文件物件（原稿不會被修改）。 */
  function workingDoc(draft, work) {
    const paragraphs = draft.paragraphs.map(p => {
      const w = work && work.get(p.idx);
      const q = Object.assign({}, p);
      if (w && w.status === 'applied' && typeof w.text === 'string') {
        q.text = w.text;
        // 區塊引文改成轉述（不再逐字相同）後，就不再是直接引語，相似率也要計入
        if (p.blockQuote && w.text !== p.text && !stillQuoted(p, w.text)) { q.blockQuote = false; q.wasBlockQuote = true; }
      }
      return q;
    });
    const doc = Object.assign({}, draft, { id: draft.id + '_work', paragraphs, name: draft.name });
    TCC.structure.annotate(doc);
    return doc;
  }

  /* ---------- 修訂紀錄 ---------- */

  function logCsv(log) {
    const rows = [['時間', '段落位置', '模式', '是否使用 AI', 'AI 模型', '修改前', '修改後', '驗證提醒', '私人審閱註記']];
    for (const e of log) {
      rows.push([new Date(e.at).toLocaleString('zh-TW'), e.location || '', e.mode || '', e.ai ? '是' : '否', e.model || '', e.before || '', e.after || '',
        (e.warnings || []).join('；'), (e.notes || []).join('；')]);
    }
    return TCC.report.toCsv(rows);
  }

  /* ---------- 作者先寫：思考問題與範圍檢查 ---------- */

  const THINK_ZH = ['這一段最想說明什麼？', '讀者讀完這段，應該接受哪一個主張？', '哪一項證據最能支持這個主張？', '這個主張的範圍有多大？（全部學生、部分受訪者，還是特定情境？）', '這一段和上一段是什麼關係？（延續、對比、舉例）', '有沒有需要先說明的名詞或背景？'];
  const THINK_EN = ['What is the one point this paragraph needs to make?', 'Which piece of evidence best supports that point?', 'How broad is the claim (all participants, some, or a specific context)?', 'How does this paragraph connect to the previous one?'];
  function thinkingPrompts(lang) { return lang === 'en' ? THINK_EN.concat(THINK_ZH.slice(0, 2)) : THINK_ZH; }

  const ZH_STOP_SPLIT = /[，。、；：！？「」『』（）()《》〈〉\s]|本研究|研究|這個|這些|那些|可以|可能|因為|所以|但是|然而|而且|以及|並且|對於|關於|透過|藉由|由於|其中|一個|一些|他們|我們|的|會|是|在|和|與|及|或|對|讓|使|把|被|從|也|都|就|而|並|且|但|了|著|過|為|於|以|之|其|此|這|那|較|更|很/g;
  const CAUSAL = /導致|造成|使得|促使|提升|提高|增加|降低|改善|促進|影響|因此|cause[sd]?|lead[s]?\s+to|led\s+to|result(?:s|ed)?\s+in|improv(?:e|es|ed)|increas(?:e|es|ed)|effect\s+of/i;
  const CORREL = /相關|關聯|correlat|associat|relationship/i;

  function topicTerms(topic) {
    if (tu.langOf(topic) === 'en') {
      return [...new Set((topic.toLowerCase().match(/[a-z][a-z'-]+/g) || []).filter(w => !tu.STOP_EN.has(w) && w.length > 3))];
    }
    const parts = topic.split(ZH_STOP_SPLIT).map(s => (s || '').replace(/^[的了是在和與及或而之以於為對也都就並其此該]+|[的了是在和與及或而之以於為對也都就並其此該]+$/g, '')).filter(s => s && s.length >= 2 && s.length <= 8);
    return [...new Set(parts)];
  }

  function termPresent(term, text) {
    if (text.toLowerCase().includes(term.toLowerCase())) return true;
    if (!tu.countHan(term) || term.length < 3) return false;
    // 中文詞組：至少一半的二字組出現即視為有提到
    let hit = 0, tot = 0;
    for (let i = 0; i + 1 < term.length; i++) { tot++; if (text.includes(term.slice(i, i + 2))) hit++; }
    return tot && hit / tot >= 0.5;
  }

  /** 主題句與證據的粗略範圍檢查（本機規則，僅供參考）。 */
  function scopeCheck(topic, evidence, body) {
    const t = String(topic || '').trim();
    const ev = String(evidence || '') + '\n' + String(body || '');
    const out = { missing: [], unrelated: [], causal: false, terms: [] };
    if (!t || !ev.trim()) return out;
    const terms = topicTerms(t);
    out.terms = terms;
    out.missing = terms.filter(x => !termPresent(x, ev));
    const items = String(evidence || '').split(/\n+/).map(s => s.replace(/^[-•*・\d.、)\s]+/, '').trim()).filter(Boolean);
    out.unrelated = items.filter(it => !terms.some(x => termPresent(x, it)));
    out.causal = CAUSAL.test(t) && CORREL.test(ev) && !CAUSAL.test(ev);
    return out;
  }

  const api = { candidates, paragraphFunction, guidance, validate, workingDoc, logCsv, thinkingPrompts, scopeCheck, numbersOf, citationClaims, stillQuoted, longestCommon, STRATEGY };
  TCC.rewrite = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

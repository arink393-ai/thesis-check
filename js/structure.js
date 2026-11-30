/* 文件結構分析：標題層級、章節路徑、目錄、參考文獻區、直接引語、文內引註、斷句、方法章、需保留文字。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const tu = TCC.textutil;
  const cit = TCC.citations;

  const KEYWORD_RE = /^(?:摘\s*要|中文摘要|英文摘要|abstract|緒\s*論|導\s*論|前\s*言|結\s*論|結論與建議|研究結論與建議|討\s*論|誌\s*謝|致\s*謝|謝\s*誌|acknowledg(?:e)?ments?|introduction|literature\s+review|review\s+of\s+(?:the\s+)?literature|methods?|methodology|research\s+methods?|results?|findings|discussion|conclusions?|results\s+and\s+discussion|references?|reference\s+list|bibliography|works\s+cited|literature\s+cited|appendi(?:x|ces)(?:\s+[A-Z\d]+)?|參考文獻|參考書目|參考資料|引用文獻|文獻目錄|附\s*錄\s*[一二三四五六七八九十\dA-Z]*|目\s*錄|目\s*次|表\s*目\s*錄|圖\s*目\s*錄|表\s*次|圖\s*次|table\s+of\s+contents|contents|list\s+of\s+(?:tables|figures))\s*[:：]?$/i;
  const REF_HEAD_RE = /^(?:[壹貳參肆伍陸柒捌玖拾一二三四五六七八九十\d]+\s*[、.．]\s*)?(?:參考文獻|參考書目|參考資料|引用文獻|文獻目錄|references?|reference\s+list|bibliography|works\s+cited|literature\s+cited)\s*[:：]?$/i;
  const TOC_HEAD_RE = /^(?:目\s*錄|目\s*次|表\s*目\s*錄|圖\s*目\s*錄|表\s*次|圖\s*次|table\s+of\s+contents|contents|list\s+of\s+(?:tables|figures))\s*$/i;
  const APPX_RE = /^(?:[壹貳參肆伍陸柒捌玖拾一二三四五六七八九十\d]+\s*[、.．]\s*)?(?:附\s*錄|appendi(?:x|ces))/i;
  const METHODS_RE = /研究方法|研究設計|方法論|研究程序|研究工具|研究對象|資料蒐集|資料分析|研究流程|method|methodology|research\s+design|procedure|instrument|participants|data\s+(?:collection|analysis)/i;
  const NAME_END = /(量表|問卷|測驗|檢核表|計畫|方案|課程|條例|辦法|綱要|模式|理論|模型|架構|系統|平台|平臺|中心|學會|協會|法案|教科書|教材|學習單|訪談大綱)$/;
  const INSTR_CONTEXT_RE = /題項|量表|問卷|量尺|訪談大綱|訪談題綱|測驗題|item|questionnaire|scale|instrument|survey|interview\s+(?:guide|protocol|questions)/i;

  const H_PATTERNS = [
    { re: /^第\s*[一二三四五六七八九十百零〇\d]+\s*章(?:[\s　：:、．.]|$)/, base: 1, kind: 'chapter' },
    { re: /^[壹貳參肆伍陸柒捌玖拾]+\s*[、.．]/, base: 1, kind: 'zhcap' },
    { re: /^(?:chapter|ch\.)\s*(?:\d+|[ivxlc]+)\b/i, base: 1, kind: 'chapteren' },
    { re: /^第\s*[一二三四五六七八九十\d]+\s*節(?:[\s　：:、．.]|$)/, base: 2, kind: 'section' },
    { re: /^\d+\.\d+\.\d+\.?\s+\S/, base: 3, kind: 'num3', list: true },
    { re: /^\d+\.\d+\.?\s+\S/, base: 2, kind: 'num2', list: true },
    { re: /^\d{1,2}\.?\s+[\p{Lu}\p{Script=Han}]/u, base: 1, kind: 'num1', list: true },
    { re: /^[一二三四五六七八九十]+\s*[、．.]/, base: 3, kind: 'zhnum', list: true },
    { re: /^[（(][一二三四五六七八九十]+[）)]/, base: 4, kind: 'zhparen', list: true },
  ];

  function patternHeading(text) {
    const t = text.trim();
    if (!t) return null;
    const han = tu.countHan(t), words = tu.countWords(t);
    const tooLong = han > 0 ? (t.length > 42) : (words > 14 || t.length > 110);
    if (KEYWORD_RE.test(t)) return { base: 1, kind: 'keyword' };
    if (tooLong) return null;
    if (/[。．；;，,：:]$/.test(t) && !/^第\s*\S+\s*[章節][：:]$/.test(t)) return null;
    if (/[.!?？！]$/.test(t) && !/^\d+(\.\d+)*\.$/.test(t)) return null;
    if (/[（(][^）)]*(?:19|20)\d{2}[^）)]*[）)]/.test(t)) return null;
    for (const p of H_PATTERNS) if (p.re.test(t)) return { base: p.base, kind: p.kind, list: !!p.list };
    return null;
  }

  function isTocLine(p) {
    if (p.styleName && /^(toc|目錄|目次)\s*\d/i.test(p.styleName)) return true;
    const t = p.text.trim();
    return /[.．·…‥⋯_]{3,}\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(t) || /\t\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(p.text) ||
      /^\S.{0,60}\s{2,}(?:\d+|[ivxlc]+)$/i.test(t);
  }

  function annotatePara(p, doc) {
    const text = p.text;
    p.lang = tu.langOf(text);
    const qs = tu.findQuoteSpans(text).map(q => {
      const inner = text.slice(q.innerStart, q.innerEnd);
      const han = tu.countHan(inner), words = tu.countWords(inner);
      // 「國中學生英語學習動機量表」這類加引號的工具或正式名稱不算直接引語
      const isName = han > 0 && han <= 24 && NAME_END.test(inner.trim());
      return Object.assign(q, { han, words, isName, isQuotation: (han >= 10 || words >= 5) && !isName });
    });
    if (p.blockQuote) {
      const han = tu.countHan(text), words = tu.countWords(text);
      qs.length = 0;
      qs.push({ start: 0, end: text.length, innerStart: 0, innerEnd: text.length, kind: 'block', han, words, isQuotation: true });
    }
    p.quotes = qs;
    p.citations = cit.detectCitations(text, doc.footnotes);
    p.sentences = tu.splitSentences(text, qs.filter(q => q.kind !== 'block'));
    if (!p.sentences.length) p.sentences = [{ start: 0, end: text.length }];
  }

  function detectHeadings(doc) {
    const ps = doc.paragraphs;
    const styleHeads = ps.filter(p => p.styleLevel).length;
    const useStyles = styleHeads >= 2;
    for (let i = 0; i < ps.length; i++) {
      const p = ps[i];
      p.heading = null;
      if (p.inTable) continue;
      if (p.styleTitle) { p.heading = { level: 0, kind: 'title', base: 0 }; continue; }
      if (useStyles && p.styleLevel) { p.heading = { level: p.styleLevel, base: p.styleLevel, kind: 'style' }; continue; }
      const ph = patternHeading(p.text);
      if (!ph) continue;
      if (useStyles && ph.kind !== 'keyword') continue;
      if (doc.format === 'pdf' && ph.kind !== 'keyword' && p.lineCount > 1) continue;
      p.heading = { level: ph.base, base: ph.base, kind: ph.kind, list: ph.list };
    }
    // 連續出現的編號行視為清單，而非標題
    for (let i = 0; i < ps.length; i++) {
      const h = ps[i].heading;
      if (!h || !h.list) continue;
      const prev = ps[i - 1], next = ps[i + 1];
      const sameKind = q => q && q.heading && q.heading.kind === h.kind;
      if (sameKind(prev) || sameKind(next)) {
        let j = i;
        while (ps[j] && sameKind(ps[j])) { ps[j].heading = null; ps[j].listItem = true; j++; }
      }
    }
    // 樣式標題的層級直接使用；樣式外標題壓縮層級
    if (!useStyles) {
      const bases = [...new Set(ps.filter(p => p.heading && p.heading.kind !== 'title').map(p => p.heading.base))].sort((a, b) => a - b);
      const rank = new Map(bases.map((b, i) => [b, i + 1]));
      for (const p of ps) if (p.heading && p.heading.kind !== 'title') p.heading.level = rank.get(p.heading.base) || 1;
    } else {
      for (const p of ps) if (p.heading && p.heading.kind === 'keyword') p.heading.level = 1;
    }
    doc.headingMode = useStyles ? 'style' : 'pattern';
  }

  function assignSections(doc) {
    const stack = [];
    let chapterKey = 'front';
    let chapterTitle = '（第一個章節標題之前）';
    for (let i = 0; i < doc.paragraphs.length; i++) {
      const p = doc.paragraphs[i];
      if (p.heading && p.heading.level >= 1) {
        const lv = p.heading.level;
        while (stack.length && stack[stack.length - 1].level >= lv) stack.pop();
        stack.push({ level: lv, text: p.text.trim(), idx: i });
        if (lv === 1 || stack.length === 1) { chapterKey = 'h' + i; chapterTitle = p.text.trim(); }
      }
      p.sectionPath = stack.map(s => s.text);
      p.chapterKey = chapterKey;
      p.chapter = chapterTitle;
    }
  }

  function markTocAndReferences(doc) {
    const ps = doc.paragraphs;
    let inToc = false, inRef = false, refLevel = 99;
    for (let i = 0; i < ps.length; i++) {
      const p = ps[i];
      const t = p.text.trim();
      p.kind = p.heading ? 'heading' : 'body';
      if (p.heading && TOC_HEAD_RE.test(t)) { inToc = true; inRef = false; p.kind = 'heading'; p.tocHeading = true; continue; }
      if (inToc) {
        if (isTocLine(p) || (!t)) { p.kind = 'toc'; continue; }
        if (p.heading && TOC_HEAD_RE.test(t)) continue;
        // 目錄中沒有頁碼的短行（章節名稱）也視為目錄
        if (t.length <= 40 && !/[。.]$/.test(t) && ps.slice(i + 1, i + 3).some(isTocLine)) { p.kind = 'toc'; p.heading = null; continue; }
        inToc = false;
      }
      if (isTocLine(p) && !inRef) { p.kind = 'toc'; continue; }
      if (p.heading && REF_HEAD_RE.test(t)) { inRef = true; refLevel = p.heading.level; p.refHeading = true; continue; }
      if (inRef) {
        if (p.heading && (APPX_RE.test(t) || (p.heading.level <= refLevel && !REF_HEAD_RE.test(t) && p.heading.kind !== 'keyword') ||
          (p.heading.kind === 'keyword' && !REF_HEAD_RE.test(t)))) {
          inRef = false;
        } else if (!p.heading || p.heading.level > refLevel) {
          // 參考文獻區內可能有「中文部分」「英文部分」等小標
          if (p.heading && /^(?:中文|英文|西文|日文)(?:部分|文獻)?$|^(?:chinese|english)\s+references?$/i.test(t)) { p.kind = 'heading'; continue; }
          p.kind = 'reference'; p.heading = null; continue;
        }
      }
      if (p.heading) p.kind = 'heading';
    }
  }

  function buildRefEntries(doc) {
    const entries = [];
    const startsEntry = t => /^.{0,160}?[（(]\s*(?:(?:19|20)\d{2}[a-z]?|n\.\s?d\.|in press|印行中)/i.test(t);
    for (let i = 0; i < doc.paragraphs.length; i++) {
      const p = doc.paragraphs[i];
      if (p.kind !== 'reference') continue;
      const t = p.text.trim();
      if (!t) continue;
      if (!startsEntry(t) && entries.length && entries[entries.length - 1].paraIdx === i - 1) {
        const last = entries[entries.length - 1];
        last.raw += (tu.isHan(t[0]) ? '' : ' ') + t;
        last.paraIdxEnd = i;
        Object.assign(last, cit.parseReference(last.raw), { paraIdx: last.paraIdx, paraIdxEnd: i });
        continue;
      }
      const e = cit.parseReference(t);
      e.paraIdx = i;
      e.paraIdxEnd = i;
      entries.push(e);
    }
    return entries;
  }

  function markMethodsAndKeep(doc, fixedTerms) {
    const ps = doc.paragraphs;
    for (let i = 0; i < ps.length; i++) {
      const p = ps[i];
      const path = (p.sectionPath || []).join(' ');
      p.isMethods = METHODS_RE.test(p.chapter || '') || ps[i].sectionPath && ps[i].sectionPath.slice(0, 2).some(s => METHODS_RE.test(s));
      p.isAppendix = (p.sectionPath || []).some(s => APPX_RE.test(s));
      p.keep = null;
      // 研究工具題項
      if ((p.isMethods || p.isAppendix || p.inTable) && p.kind === 'body') {
        const short = tu.countHan(p.text) <= 70 && tu.countWords(p.text) <= 30;
        const numbered = /^\s*(?:\d{1,3}|[一二三四五六七八九十]+|[A-Za-z])\s*[.．、)）]\s*\S/.test(p.text) || /^\s*[(（]\d{1,3}[)）]/.test(p.text) || p.listItem || p.numbered;
        let ctx = INSTR_CONTEXT_RE.test(path);
        if (!ctx) for (let j = Math.max(0, i - 4); j <= Math.min(ps.length - 1, i + 1); j++) if (j !== i && INSTR_CONTEXT_RE.test(ps[j].text)) { ctx = true; break; }
        if (short && (numbered || p.inTable) && ctx) p.keep = { kind: 'instrument', label: '研究工具題項' };
      }
      // 正式名稱與固定術語
      const spans = [];
      const text = p.text;
      let m;
      const reTitle = /[《〈][^《》〈〉]{1,60}[》〉]/g;
      while ((m = reTitle.exec(text))) spans.push({ start: m.index, end: m.index + m[0].length, kind: 'title', text: m[0] });
      for (const q of (p.quotes || [])) if (q.isName) spans.push({ start: q.start, end: q.end, kind: 'name', text: text.slice(q.start, q.end) });
      const reName = /\b[\p{Lu}][\p{L}'’\-]+(?:\s+(?:of|for|and|the|in|on|to|&)?\s*[\p{Lu}][\p{L}'’\-]+){2,}/gu;
      while ((m = reName.exec(text))) {
        if (m.index === 0 && /^(The|This|These|In|As|For)\s/.test(m[0])) continue;
        spans.push({ start: m.index, end: m.index + m[0].length, kind: 'name', text: m[0] });
      }
      for (const term of (fixedTerms || [])) {
        if (!term) continue;
        let k = text.indexOf(term);
        while (k >= 0) { spans.push({ start: k, end: k + term.length, kind: 'term', text: term }); k = text.indexOf(term, k + term.length); }
      }
      p.keepSpans = spans;
    }
  }

  function listChapters(doc) {
    const map = new Map();
    for (const p of doc.paragraphs) {
      if (!map.has(p.chapterKey)) map.set(p.chapterKey, { key: p.chapterKey, title: p.chapter, paras: 0, units: 0, refs: 0 });
      const c = map.get(p.chapterKey);
      if (p.kind === 'body') { c.paras++; c.units += tu.unitsOf(p.text).total; }
      if (p.kind === 'reference') c.refs++;
    }
    return [...map.values()];
  }

  function integrity(doc) {
    let hidden = 0;
    const words = [];
    for (const p of doc.paragraphs) {
      const s = tu.integrityScan(p.text);
      hidden += s.hidden;
      words.push(...s.confusableWords);
    }
    doc.integrity = Object.assign(doc.integrity || {}, { hiddenChars: hidden, confusableWords: [...new Set(words)].slice(0, 20) });
  }

  /** 對擷取完成的文件做完整標註（可重複呼叫，例如段落改寫後）。 */
  function annotate(doc, opts) {
    opts = opts || {};
    for (const p of doc.paragraphs) annotatePara(p, doc);
    detectHeadings(doc);
    assignSections(doc);
    markTocAndReferences(doc);
    doc.refEntries = buildRefEntries(doc);
    markMethodsAndKeep(doc, opts.fixedTerms);
    doc.chapters = listChapters(doc);
    integrity(doc);
    return doc;
  }

  /** 只重新標註一段（工作稿修改後）。 */
  function reannotateParagraph(doc, p, opts) {
    annotatePara(p, doc);
    markMethodsAndKeep({ paragraphs: [p] }, opts && opts.fixedTerms);
  }

  const api = { annotate, reannotateParagraph, patternHeading, KEYWORD_RE, REF_HEAD_RE, METHODS_RE, APPX_RE };
  TCC.structure = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

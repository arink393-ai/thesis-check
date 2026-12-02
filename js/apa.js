/* APA 第 7 版格式檢查：文內引註、直接引語、參考文獻、雙向核對、版面、標題層級、表與圖。
 * 只根據文件中實際讀到的內容提出建議；缺少作者、年份、頁碼或 DOI 時標記「待確認」，不猜填。
 * 每個問題附位置、原始寫法、建議修改與理由。可確定的修正附 fix（匯出 DOCX 修正版時套用），其餘留給人工確認。
 * 校系規範可以覆蓋版面（邊界、行距、縮排、對齊、頁碼、圖標題位置）；引註與參考文獻一律依 APA 7。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const tu = TCC.textutil, cit = TCC.citations;
  const chr = String.fromCharCode;
  const EN_DASH = chr(0x2013);
  const TW_CM = 1440 / 2.54;
  const hasHan = s => /\p{Script=Han}/u.test(s || '');
  const clip = (s, n) => (String(s).length > n ? String(s).slice(0, n) + '…' : String(s));

  const CATS = [['cite', '文內引註'], ['quote', '直接引語'], ['ref', '參考文獻'], ['cross', '雙向核對'], ['layout', '版面'], ['heading', '標題層級'], ['figure', '表與圖']];
  const CAT_LABEL = {};
  for (const [k, v] of CATS) CAT_LABEL[k] = v;
  const MODE_LABEL = { auto: '可一鍵修正', review: '需確認後套用', manual: '需人工確認' };
  const STATUS_LABEL = { open: '待處理', queued: '已加入修正版', skipped: '保留原樣', done: '已確認／已自行處理' };

  /* ================= 規範設定 ================= */

  function defaultRules() {
    return {
      basis: 'apa', margins: { top: 2.54, bottom: 2.54, left: 2.54, right: 2.54 }, lineSpacing: 2,
      firstIndent: { value: 1.27, unit: 'cm' }, hanging: { value: 1.27, unit: 'cm' }, blockIndent: { value: 1.27, unit: 'cm' },
      paraSpacing: 0, align: 'left', pageNumber: 'header-right', headingFormat: 'apa', figureCaption: 'above',
      refSeparate: 'zh-first', zhSort: 'stroke', zhEmphasis: 'none', refNewPage: true,
    };
  }
  const ENUMS = {
    align: ['left', 'both', 'any'], pageNumber: ['header-right', 'footer-center', 'any'], headingFormat: ['apa', 'any'], figureCaption: ['above', 'below'],
    refSeparate: ['zh-first', 'en-first', 'mixed'], zhSort: ['stroke', 'zhuyin', 'pinyin', 'none'], zhEmphasis: ['bold', 'italic', 'none'],
  };
  function numIn(v, def, lo, hi) { const n = Number(v); return Number.isFinite(n) && n >= lo && n <= hi ? n : def; }
  function lenSpec(v, def) {
    if (!v || typeof v !== 'object') return Object.assign({}, def);
    return { value: numIn(v.value, def.value, 0, 20), unit: v.unit === 'char' ? 'char' : 'cm' };
  }
  /** 「版面依據」為 APA 時版面固定用 APA 7；為校系規範時採用填寫的值。參考文獻的分列、排序與強調方式兩種都可設定。 */
  function effectiveRules(r) {
    r = r || {};
    const d = defaultRules();
    const out = defaultRules();
    for (const k of ['refSeparate', 'zhSort', 'zhEmphasis']) if (ENUMS[k].includes(r[k])) out[k] = r[k];
    if (r.basis !== 'school') return out;
    out.basis = 'school';
    const m = r.margins || {};
    out.margins = {};
    for (const k of ['top', 'bottom', 'left', 'right']) out.margins[k] = numIn(m[k], d.margins[k], 0, 10);
    out.lineSpacing = numIn(r.lineSpacing, d.lineSpacing, 0.5, 4);
    out.firstIndent = lenSpec(r.firstIndent, d.firstIndent);
    out.hanging = lenSpec(r.hanging, d.hanging);
    out.blockIndent = lenSpec(r.blockIndent, d.blockIndent);
    out.paraSpacing = numIn(r.paraSpacing, 0, 0, 72);
    for (const k of ['align', 'pageNumber', 'headingFormat', 'figureCaption']) if (ENUMS[k].includes(r[k])) out[k] = r[k];
    out.refNewPage = r.refNewPage !== false;
    return out;
  }

  /* ================= 共用 ================= */

  function docLang(doc) {
    let en = 0, zh = 0;
    for (const p of doc.paragraphs) if (p.kind === 'body') { const h = tu.countHan(p.text), w = tu.countWords(p.text); if (h > w) zh += h; else en += w; }
    return zh > en ? 'zh' : 'en';
  }

  function add(ctx, cat, code, o) {
    const it = Object.assign({ cat, code, level: 'warn', pending: [], safe: false, fix: null, hl: [], paraIdx: null }, o);
    const p = it.paraIdx !== null && it.paraIdx !== undefined ? ctx.doc.paragraphs[it.paraIdx] : null;
    if (p) {
      if (!it.loc) it.loc = TCC.matcher ? TCC.matcher.paraLocation(ctx.doc, p) : '第 ' + (p.idx + 1) + ' 段';
      it.paraText = p.text;
      it.chapter = p.chapter;
      it.chapterKey = p.chapterKey;
    }
    // 非 DOCX 草稿無法匯出修正版：保留建議文字，但列為需人工處理
    it.exportable = !!it.fix && ctx.isDocx;
    it.mode = it.exportable ? (it.safe ? 'auto' : 'review') : 'manual';
    const base = cat + '|' + code + '|' + (o.key !== undefined ? o.key : tu.hash32((it.before || '') + '|' + (p ? p.text.slice(0, 80) : '')));
    const n = (ctx.fpSeen.get(base) || 0) + 1;
    ctx.fpSeen.set(base, n);
    it.fp = n > 1 ? base + '#' + n : base;
    ctx.issues.push(it);
    return it;
  }

  function paraFix(idx, edits, styles, pPr) {
    const x = { idx };
    if (edits && edits.length) x.edits = edits;
    if (styles && styles.length) x.styles = styles;
    if (pPr) x.pPr = pPr;
    return { paras: [x] };
  }

  /** 把 edits 套用到 text 的 [s0, e0) 範圍並回傳結果（只套用落在範圍內的修改）。 */
  function applyEdits(text, edits, s0, e0) {
    let out = text.slice(s0, e0);
    for (const e of edits.slice().sort((a, b) => b.start - a.start || b.end - a.end)) {
      if (e.start < s0 || e.end > e0) continue;
      out = out.slice(0, e.start - s0) + e.text + out.slice(e.end - s0);
    }
    return out;
  }

  function ctxSpan(text, s, e, pad) {
    const a = Math.max(0, s - (pad || 0)), b = Math.min(text.length, e + (pad || 0));
    return [a, b];
  }

  const cm = tw => (tw / TW_CM).toFixed(2).replace(/\.?0+$/, '') + ' 公分';
  const pt = tw => (Math.round(tw / 20 * 10) / 10) + ' 點';

  function fontTw(ctx, p) {
    if (!ctx.styles || !TCC.extract) return 240;
    const r = TCC.extract.effectiveRPr(ctx.styles, p ? (p.styleId || ctx.styles.defaultPara) : ctx.styles.defaultPara, null, {});
    return (r.sz || 24) * 10;
  }

  /** 格式（斜體 i／粗體 b）涵蓋的比例；沒有 run 資訊或段落已改寫時回傳 null。 */
  function fmtCoverage(ctx, p, s, e, prop) {
    if (!ctx.isDocx || !p.segs || !p.segs.length || ctx.changed.has(p.idx)) return null;
    let tot = 0, on = 0;
    for (const g of p.segs) {
      const a = Math.max(s, g.start), b = Math.min(e, g.end);
      if (a >= b) continue;
      const n = p.text.slice(a, b).replace(/[\s.,，。:：;；()（）]/g, '').length;
      tot += n;
      if (g[prop]) on += n;
    }
    return tot ? on / tot : null;
  }

  /* ---------- 英文大小寫 ---------- */

  const MINOR = new Set(['a', 'an', 'the', 'and', 'but', 'or', 'nor', 'for', 'so', 'yet', 'as', 'at', 'by', 'in', 'of', 'off', 'on', 'per', 'to', 'up', 'via', 'vs']);
  const PROPER = new Set(['english', 'chinese', 'mandarin', 'taiwan', 'taiwanese', 'asia', 'asian', 'europe', 'european', 'america', 'american', 'british',
    'japan', 'japanese', 'korea', 'korean', 'french', 'german', 'spanish', 'africa', 'african', 'australia', 'australian', 'canada', 'canadian', 'china',
    'hong', 'kong', 'singapore', 'vietnam', 'vietnamese', 'thai', 'indonesian', 'arabic', 'latin', 'covid', 'i']);
  const isAcronymish = w => (w.length >= 2 && w === w.toUpperCase() && /[A-Z]/.test(w)) || /^[a-z]+[A-Z]/.test(w) || /^[A-Z][a-z]+[A-Z]/.test(w);
  const capFirst = w => w.charAt(0).toUpperCase() + w.slice(1);
  const WORD_RE = /[A-Za-z][A-Za-z'’]*|[:?!]/g;

  /** APA 標題大小寫：每個重要單字字首大寫；三個字母以下的冠詞、連接詞、介系詞小寫（第一個字與冒號後除外）。 */
  function titleCase(t) {
    let first = true, afterColon = false;
    return String(t).replace(WORD_RE, w => {
      if (/^[:?!]$/.test(w)) { afterColon = true; return w; }
      const lw = w.toLowerCase();
      let out;
      if (isAcronymish(w)) out = w;
      else if (first || afterColon) out = capFirst(w);
      else if (MINOR.has(lw)) out = lw;
      else out = capFirst(w);
      first = false; afterColon = false;
      return out;
    });
  }

  // 改成小寫也不會判斷錯的虛詞（冠詞、對等連接詞、幾乎只當介系詞用的短字）；
  // up、off、on、in、so、yet 可能是副詞或片語動詞的一部分（例如 Speaking Up），不列入
  const SURE_MINOR = new Set(['a', 'an', 'the', 'and', 'but', 'or', 'nor', 'for', 'as', 'at', 'by', 'of', 'per', 'to', 'via', 'vs']);

  /** 每字大寫的修改是否確定：只把確定的虛詞改小寫，其餘只是把字首改大寫。 */
  function titleCaseSafe(before, after) {
    if (/\bet\.?\s*al\b/i.test(before)) return false;
    const bw = String(before).match(WORD_RE) || [], aw = String(after).match(WORD_RE) || [];
    if (bw.length !== aw.length) return false;
    for (let i = 0; i < bw.length; i++) {
      if (bw[i] === aw[i]) continue;
      if (aw[i] === bw[i].toLowerCase()) { if (!SURE_MINOR.has(aw[i])) return false; continue; }
      if (aw[i] !== capFirst(bw[i])) return false;
    }
    return true;
  }

  /** 全文中以小寫出現過的英文字（一般字的證據），以及只在句中以大寫出現的字（專有名詞的證據）。 */
  function wordEvidence(ctx) {
    if (ctx.wordEv) return ctx.wordEv;
    const lower = new Set(), proper = new Set();
    for (const p of ctx.doc.paragraphs) {
      const t = p.text;
      const re = /[A-Za-z][A-Za-z'’]*/g;
      let m;
      while ((m = re.exec(t))) {
        const w = m[0];
        if (/^[a-z]/.test(w)) { lower.add(w.toLowerCase()); continue; }
        if (p.kind !== 'body' || isAcronymish(w)) continue;
        const before = t.slice(0, m.index).replace(/\s+$/, '');
        if (!before || /[.!?:;"“”'‘’(（\[—–-]$/.test(before)) continue;
        proper.add(w.toLowerCase());
      }
    }
    ctx.wordEv = { lower, proper };
    return ctx.wordEv;
  }

  /** 依全文用字轉成句首大寫：在文中以小寫出現過的字改小寫，只以大寫出現的字視為專有名詞保留；兩者都沒有的字列為無法判斷。 */
  function sentenceCaseEv(ctx, t) {
    const ev = wordEvidence(ctx);
    const unsure = [];
    let first = true, afterColon = false;
    const text = String(t).replace(WORD_RE, w => {
      if (/^[:?!]$/.test(w)) { afterColon = true; return w; }
      const lw = w.toLowerCase();
      let out;
      if (isAcronymish(w)) out = w;
      else if (first || afterColon) out = capFirst(w);
      else if (PROPER.has(lw)) out = capFirst(lw);
      else if (!/^[A-Z]/.test(w)) out = w;
      else if (ev.lower.has(lw)) out = lw;
      else if (ev.proper.has(lw)) out = w;
      else { out = lw; unsure.push(w); }
      first = false; afterColon = false;
      return out;
    });
    return { text, unsure };
  }

  /** APA 句首大寫：只有第一個字、冒號後第一個字、專有名詞與縮寫大寫。 */
  function sentenceCase(t) {
    let first = true, afterColon = false;
    return String(t).replace(WORD_RE, w => {
      if (/^[:?!]$/.test(w)) { afterColon = true; return w; }
      let out;
      if (isAcronymish(w)) out = w;
      else if (first || afterColon) out = capFirst(w);
      else if (PROPER.has(w.toLowerCase())) out = capFirst(w.toLowerCase());
      else out = w.toLowerCase();
      first = false; afterColon = false;
      return out;
    });
  }

  /** 看起來是「每字大寫」的英文標題（文章、書名應改成句首大寫）。 */
  function looksTitleCase(t) {
    let first = true, afterColon = false, caps = 0, total = 0;
    String(t).replace(WORD_RE, w => {
      if (/^[:?!]$/.test(w)) { afterColon = true; return w; }
      const lw = w.toLowerCase();
      if (!first && !afterColon && !isAcronymish(w) && !PROPER.has(lw) && !MINOR.has(lw) && w.length >= 3) { total++; if (/^[A-Z]/.test(w)) caps++; }
      first = false; afterColon = false;
      return w;
    });
    return caps >= 2 && caps / Math.max(1, total) >= 0.6;
  }

  /* ---------- 作者名單 ---------- */

  const ET_AL_RE = /\bet\.?\s*al\b\.?/i;
  function enAuthors(a) {
    const em = ET_AL_RE.exec(a);
    const s = em ? a.slice(0, em.index) : a;
    const connector = /&/.test(s) ? '&' : (/\band\b/i.test(s) ? 'and' : '');
    const names = s.split(/\s*(?:,\s*&|,\s*and\b|&|\band\b|,)\s*/i).map(x => x.trim()).filter(Boolean);
    return { names, etAl: !!em, connector };
  }
  function zhAuthors(a) {
    const em = /(等人|等)\s*$/.exec(a);
    const s = em ? a.slice(0, em.index) : a;
    const names = s.split(/\s*[、與和及,，]\s*/).map(x => x.trim()).filter(Boolean);
    return { names, etAl: !!em, connector: /[與和及]/.test(s) ? '與' : (/、/.test(s) ? '、' : '') };
  }
  const nk = s => tu.stripDiacritics(String(s || '')).toLowerCase().replace(/[^a-z0-9]/g, '');

  const collCache = new Map();
  function zhCollator(kind) {
    const k = kind === 'none' ? 'stroke' : kind;
    if (!collCache.has(k)) {
      let c;
      try { c = new Intl.Collator('zh-Hant-TW-u-co-' + k).compare; } catch (e) { c = (a, b) => String(a).localeCompare(String(b), 'zh-Hant'); }
      collCache.set(k, c);
    }
    return collCache.get(k);
  }
  function cmpList(A, B, cmp) {
    const n = Math.max(A.length, B.length);
    for (let i = 0; i < n; i++) {
      if (A[i] === undefined) return -1;
      if (B[i] === undefined) return 1;
      const c = cmp(A[i], B[i]);
      if (c) return c;
    }
    return 0;
  }
  const strCmp = (a, b) => (a < b ? -1 : a > b ? 1 : 0);
  function yearRank(y) {
    if (!y) return 0;
    if (y.nd) return /press|印行中|付梓中|出版中/i.test(y.text || '') ? 99999 : -1;
    return Number(y.base) + (y.suffix ? (y.suffix.charCodeAt(0) - 96) / 100 : 0);
  }

  /* ---------- 參考文獻索引 ---------- */

  function buildRefIndex(entries) {
    return entries.map((e, i) => ({
      e, i, lang: e.lang, key: e.lang === 'zh' ? e.first : e.firstNorm, yearBase: e.yearBase, suffix: e.suffix, n: e.authors.length,
      surnames: e.lang === 'zh' ? e.authors : e.authors.map(a => a.split(',')[0].trim()),
    }));
  }
  function refsFor(ctx, key, yearBase) { return ctx.refIndex.filter(r => r.key && r.key === key && (!yearBase || r.yearBase === yearBase)); }

  function zhEtAlWord(doc) {
    let ren = 0, deng = 0;
    for (const p of doc.paragraphs) {
      if (p.kind !== 'body') continue;
      ren += (p.text.match(/等人[（(，,]/g) || []).length;
      deng += (p.text.match(/[^人]等[（(，,]/g) || []).length;
    }
    return deng > ren ? '等' : '等人';
  }

  /* ================= 文內引註 ================= */

  const EN_PREFIX = /^(?:e\.g\.,?|i\.e\.,?|see\s+also|see|cf\.|as\s+cited\s+in|cited\s+in|for\s+(?:a\s+)?reviews?,?\s*see|for\s+example,?|compare|also|but\s+see)\s+/i;
  const ZH_PREFIX = /^(?:引自|轉引自|參見|參閱|詳見|請見|例如|如|見)\s*/;
  const YEAR_RE = /((?:19|20)\d{2})([a-z])?(?![\d年月日])|\b(n\.\s?d\.)|\b(in press)\b|(印行中|付梓中|出版中)/gi;
  const LOC_RE = /\b(pp?)\s*(\.?)\s*([A-Za-z]?\d+)(?:\s*([-–—~])\s*([A-Za-z]?\d+))?/i;

  function parsePart(text, s, e) {
    const t = text.slice(s, e);
    let prefix = '', body = t, secondary = false;
    for (let guard = 0; guard < 3; guard++) {
      const m = EN_PREFIX.exec(body) || ZH_PREFIX.exec(body);
      if (!m || !m[0]) break;
      if (/cited\s+in|引自|轉引自/i.test(m[0])) secondary = true;
      prefix += m[0];
      body = body.slice(m[0].length);
    }
    const bodyStart = s + prefix.length;
    const years = [];
    YEAR_RE.lastIndex = 0;
    let m;
    while ((m = YEAR_RE.exec(body))) years.push({ s: bodyStart + m.index, e: bodyStart + m.index + m[0].length, text: m[0], base: m[1] || '', suffix: m[2] || '', nd: !m[1] });
    const out = { s, e, prefix, secondary, years, ok: years.length > 0 };
    if (!years.length) return out;
    let aE = years[0].s;
    while (aE > bodyStart && /[\s,，、]/.test(text[aE - 1])) aE--;
    out.authorS = bodyStart;
    out.authorE = aE;
    out.author = text.slice(bodyStart, aE);
    out.sepS = aE;
    out.sepE = years[0].s;
    out.sep = text.slice(aE, years[0].s);
    out.lang = hasHan(out.author) ? 'zh' : 'en';
    // 同一部分出現第二位作者（應以分號分隔）：「Adams, 2016, Harper, 2018」
    for (let k = 1; k < years.length; k++) {
      const between = text.slice(years[k - 1].e, years[k].s);
      if (/[A-Za-z\p{Script=Han}]{2,}/u.test(between.replace(LOC_RE, '')) && !/^\s*[,，]\s*$/.test(between)) { out.badSep = { at: years[k - 1].e, between }; break; }
    }
    return out;
  }

  function parseParen(text, gs, ge) {
    const innerStart = gs + 1, innerEnd = ge - 1;
    const inner = text.slice(innerStart, innerEnd);
    const cuts = [];
    for (let i = 0; i < inner.length; i++) if (inner[i] === ';' || inner[i] === '；') cuts.push(i);
    const seps = cuts.map(c => innerStart + c);
    cuts.push(inner.length);
    const parts = [];
    let from = 0;
    for (const c of cuts) {
      const raw = inner.slice(from, c);
      const lead = raw.length - raw.replace(/^\s+/, '').length;
      const trail = raw.length - raw.replace(/\s+$/, '').length;
      const s = innerStart + from + lead, e = innerStart + c - trail;
      if (e > s) parts.push(parsePart(text, s, e));
      from = c + 1;
    }
    return { gs, ge, open: text[gs], close: text[ge - 1], innerStart, innerEnd, parts, seps };
  }

  function checkCitations(ctx) {
    for (const p of ctx.doc.paragraphs) {
      if (p.kind !== 'body') continue;
      const groups = new Map();
      for (const c of (p.citations || [])) {
        if (c.kind === 'paren') { if (!groups.has(c.groupStart)) groups.set(c.groupStart, c.groupEnd); }
        else if (c.kind === 'narrative') checkNarrative(ctx, p, c);
        else if (c.kind === 'personal') checkPersonal(ctx, p, c);
      }
      for (const [gs, ge] of groups) checkParenGroup(ctx, p, gs, ge);
    }
  }

  function citeIssue(ctx, p, code, title, s, e, edits, reason, o) {
    const [a, b] = ctxSpan(p.text, s, e, 0);
    return add(ctx, 'cite', code, Object.assign({
      paraIdx: p.idx, title, before: p.text.slice(a, b), after: edits ? applyEdits(p.text, edits, a, b) : '', reason,
      fix: edits ? paraFix(p.idx, edits) : null, safe: !!edits, hl: [{ s, e }], pos: s,
    }, o || {}));
  }

  /** 檢查一個引註部分的作者寫法與定位資訊；回傳可確定的修改（供排序時合併）。 */
  function checkPart(ctx, p, pt, gs, ge) {
    const text = p.text;
    const out = [];
    const year = pt.years[0];
    if (pt.lang === 'en') {
      const a = enAuthors(pt.author);
      const em = ET_AL_RE.exec(pt.author);
      if (em && em[0] !== 'et al.') {
        const ed = [{ start: pt.authorS + em.index, end: pt.authorS + em.index + em[0].length, text: 'et al.' }];
        citeIssue(ctx, p, 'cite-etal-form', '「et al.」的寫法', gs, ge, ed, 'APA 7 的寫法是「et al.」（al 後面加句點，et 後面不加）。');
        out.push(...ed);
      }
      if (!/,/.test(pt.sep)) {
        const ed = [{ start: pt.sepS, end: pt.sepE, text: ', ' }];
        citeIssue(ctx, p, 'cite-comma', '作者與年份之間缺少逗號', gs, ge, ed, 'APA 7 括號式引註在作者與年份之間加逗號，例如 (Harper, 2018)。');
        out.push(...ed);
      }
      if (a.names.length === 2 && !a.etAl) {
        const am = /\s+and\s+/i.exec(pt.author);
        if (am) {
          const ed = [{ start: pt.authorS + am.index, end: pt.authorS + am.index + am[0].length, text: ' & ' }];
          citeIssue(ctx, p, 'cite-amp', '括號式引註的兩位作者應以「&」連接', gs, ge, ed, 'APA 7：括號內用「&」，敘述式（在句子中）才用「and」。');
          out.push(...ed);
        }
      }
      if (a.names.length >= 3 && !a.etAl) {
        const amb = ambiguousEtAl(ctx, nk(a.names[0]) ? cit.normSurname(a.names[0]) : '', year.base, a.names);
        const ed = [{ start: pt.authorS, end: pt.authorE, text: a.names[0] + ' et al.' }];
        citeIssue(ctx, p, 'cite-etal', '三位以上作者應寫成第一作者加 et al.', gs, ge, amb ? null : ed,
          'APA 7：三位以上作者，從第一次引用起就只寫第一作者加「et al.」。' + (amb ? '但參考文獻中有其他同一第一作者、同年份的多作者文獻，縮寫後會無法區分，請多寫幾位作者直到可以區分。' : ''),
          amb ? { pending: ['足以區分的作者寫法'], after: a.names[0] + ' et al.（需確認能否區分）' } : null);
        if (!amb) out.push(...ed);
      }
      if (a.etAl && a.names.length === 1) twoAuthorEtAl(ctx, p, pt, a, gs, ge, 'en');
      suffixCheck(ctx, p, pt.years, cit.normSurname(a.names[0] || ''), gs, ge);
      const tail = text.slice(pt.years[pt.years.length - 1].e, pt.e);
      const lm = LOC_RE.exec(tail);
      if (lm) {
        const range = !!lm[5];
        const want = (range ? 'pp. ' : 'p. ') + lm[3] + (range ? EN_DASH + lm[5] : '');
        if (lm[0] !== want) {
          const s = pt.years[pt.years.length - 1].e + lm.index;
          const ed = [{ start: s, end: s + lm[0].length, text: want }];
          citeIssue(ctx, p, 'cite-page', '頁碼寫法', gs, ge, ed, 'APA 7：單頁寫「p. 45」，跨頁寫「pp. 45–47」（頁碼範圍用短破折號「–」）。');
          out.push(...ed);
        }
      }
    } else {
      const a = zhAuthors(pt.author);
      if (a.names.length >= 3 && !a.etAl) {
        const amb = ambiguousEtAl(ctx, a.names[0], year.base, a.names);
        const ed = [{ start: pt.authorS, end: pt.authorE, text: a.names[0] + ctx.zhEtAl }];
        citeIssue(ctx, p, 'cite-etal', '三位以上作者應寫成第一作者加「' + ctx.zhEtAl + '」', gs, ge, amb ? null : ed,
          'APA 7：三位以上作者，從第一次引用起就只寫第一作者加「等人」（或「等」，全文一致即可）。' + (amb ? '但參考文獻中有同一第一作者、同年份的其他文獻，縮寫後會無法區分，請多寫幾位作者。' : ''),
          amb ? { pending: ['足以區分的作者寫法'] } : null);
        if (!amb) out.push(...ed);
      }
      if (a.names.length === 2 && a.connector === '與') {
        const cm2 = /\s*[與和及]\s*/.exec(pt.author);
        const ed = [{ start: pt.authorS + cm2.index, end: pt.authorS + cm2.index + cm2[0].length, text: '、' }];
        citeIssue(ctx, p, 'cite-zh-two', '括號內兩位作者的連接方式', gs, ge, ed, '常見的中文 APA 寫法：括號內兩位作者以「、」連接（陳雅婷、王建國，2021），敘述式才用「與」。請依校系規範確認。', { safe: false });
      }
      if (a.etAl && a.names.length === 1) twoAuthorEtAl(ctx, p, pt, a, gs, ge, 'zh');
      suffixCheck(ctx, p, pt.years, a.names[0] || '', gs, ge);
    }
    return out;
  }

  function ambiguousEtAl(ctx, key, yearBase, names) {
    if (!key) return false;
    const refs = refsFor(ctx, key, yearBase).filter(r => r.n >= 3);
    const sigs = new Set(refs.map(r => r.surnames.slice(0, 3).map(nk).join('|')));
    return sigs.size >= 2;
  }

  function twoAuthorEtAl(ctx, p, pt, a, gs, ge, lang) {
    const key = lang === 'zh' ? a.names[0] : cit.normSurname(a.names[0]);
    const all = refsFor(ctx, key, pt.years[0].base);
    if (all.length !== 1 || all[0].n !== 2) return;
    const r = all[0];
    const text = lang === 'zh' ? a.names[0] + '、' + r.surnames[1] : a.names[0] + ' & ' + r.surnames[1];
    citeIssue(ctx, p, 'cite-two-etal', '兩位作者的文獻不用 et al.', gs, ge, [{ start: pt.authorS, end: pt.authorE, text }],
      'APA 7：兩位作者的文獻每次都寫出兩位作者。參考文獻列表中只有這一筆同作者、同年份的條目，而且有兩位作者：' + clip(r.e.raw, 70) + '（第二位作者取自你的參考文獻列表）。', { safe: true });
  }

  function suffixCheck(ctx, p, years, key, gs, ge) {
    if (!key) return;
    for (const y of years) {
      if (!y.base) continue;
      const refs = refsFor(ctx, key, y.base);
      const withSuffix = refs.filter(r => r.suffix);
      if (!y.suffix && withSuffix.length >= 2) {
        add(ctx, 'cite', 'cite-suffix', { paraIdx: p.idx, title: '無法判斷是哪一篇（缺少 a／b）', before: p.text.slice(gs, ge), pending: ['a／b 標記'], hl: [{ s: gs, e: ge }], pos: gs,
          reason: '參考文獻中同一作者在 ' + y.base + ' 年有 ' + withSuffix.length + ' 筆（' + withSuffix.map(r => r.e.year).join('、') + '），這裡沒有標 a 或 b。請對照你讀的文獻補上正確的標記（系統不會代為判斷）。' });
      } else if (y.suffix && refs.length && !refs.some(r => r.suffix === y.suffix)) {
        add(ctx, 'cite', 'cite-suffix-unknown', { paraIdx: p.idx, title: '年份標記在參考文獻中找不到', before: p.text.slice(gs, ge), pending: ['年份標記'], hl: [{ s: gs, e: ge }], pos: gs,
          reason: '引註寫 ' + y.base + y.suffix + '，但參考文獻中同作者同年份的條目沒有這個標記（' + refs.map(r => r.e.year).join('、') + '）。' });
      }
    }
  }

  function checkParenGroup(ctx, p, gs, ge) {
    const text = p.text;
    const g = parseParen(text, gs, ge);
    const parts = g.parts.filter(x => x.ok && x.author);
    if (!parts.length) return;
    const safeEdits = [];
    for (const pt of parts) safeEdits.push(...checkPart(ctx, p, pt, gs, ge));
    for (const pt of parts) if (pt.badSep) {
      const at = pt.badSep.at;
      if (text[at] === ',' || text[at] === '，') {
        const ed = [{ start: at, end: at + 1, text: pt.lang === 'zh' ? '；' : ';' }];
        citeIssue(ctx, p, 'cite-semicolon', '不同作者的引註應以分號分隔', gs, ge, ed, 'APA 7：同一括號內引用不同作者的文獻時，以分號「;」分隔。');
      }
    }
    // 中文引註的全形標點
    if (parts.some(x => x.lang === 'zh')) {
      const ed = [];
      if (g.open === '(') ed.push({ start: gs, end: gs + 1, text: '（' });
      if (g.close === ')') ed.push({ start: ge - 1, end: ge, text: '）' });
      for (const x of parts) if (x.lang === 'zh' && x.sep !== '，') ed.push({ start: x.sepS, end: x.sepE, text: '，' });
      if (parts.every(x => x.lang === 'zh')) for (const s of g.seps) if (text[s] === ';') ed.push({ start: s, end: s + 1, text: '；' });
      if (ed.length) {
        citeIssue(ctx, p, 'cite-zh-punct', '中文引註應使用全形標點', gs, ge, ed, '中文文獻的引註使用全形括號與逗號，例如（林志明，2019）。');
        safeEdits.push(...ed.filter(e => e.start > gs && e.end < ge));
      }
    }
    checkGroupOrder(ctx, p, g, parts, safeEdits);
  }

  function sortParts(ctx, parts) {
    const r = ctx.rules;
    const zh = parts.filter(x => x.lang === 'zh'), en = parts.filter(x => x.lang !== 'zh');
    const coll = zhCollator(r.zhSort);
    const yc = (a, b) => yearRank(a.years[0]) - yearRank(b.years[0]);
    const sz = r.zhSort === 'none' ? zh.slice() : zh.slice().sort((a, b) => cmpList(zhAuthors(a.author).names, zhAuthors(b.author).names, coll) || yc(a, b));
    const se = en.slice().sort((a, b) => cmpList(enAuthors(a.author).names.map(nk), enAuthors(b.author).names.map(nk), strCmp) || yc(a, b));
    if (r.refSeparate === 'zh-first') return sz.concat(se);
    if (r.refSeparate === 'en-first') return se.concat(sz);
    let i = 0, j = 0;
    return parts.map(x => (x.lang === 'zh' ? sz[i++] : se[j++]));
  }

  function checkGroupOrder(ctx, p, g, parts, safeEdits) {
    if (parts.length < 2 || parts.length !== g.parts.length) return;
    if (parts.some(x => x.secondary || x.badSep) || parts.slice(1).some(x => x.prefix)) return;
    const expected = sortParts(ctx, parts);
    if (expected.every((x, i) => x === parts[i])) return;
    const text = p.text;
    const norm = pt => applyEdits(text, safeEdits.filter(e => e.start >= pt.authorS && e.end <= pt.e), pt.authorS, pt.e);
    const zhStyle = g.open === '（' || parts.every(x => x.lang === 'zh');
    const newInner = parts[0].prefix + expected.map(norm).join(zhStyle ? '；' : '; ');
    const ed = [{ start: g.innerStart, end: g.innerEnd, text: newInner }];
    const hasZh = parts.some(x => x.lang === 'zh'), hasEn = parts.some(x => x.lang !== 'zh');
    const how = hasZh && hasEn ? (ctx.rules.refSeparate === 'zh-first' ? '中英文並列時依你的規範設定：中文在前、英文在後。' : (ctx.rules.refSeparate === 'en-first' ? '中英文並列時依你的規範設定：英文在前、中文在後。' : '')) : '';
    const zhHow = hasZh && ctx.rules.zhSort !== 'none' ? '中文依第一作者姓名' + { stroke: '筆畫', zhuyin: '注音', pinyin: '漢語拼音' }[ctx.rules.zhSort] + '排序。' : '';
    citeIssue(ctx, p, 'cite-order', '同一括號內多筆引註的排序', g.gs, g.ge, ed,
      'APA 7：同一括號內的多筆引註依第一作者姓氏的字母順序排列，同作者依年份排列，以分號分隔。' + how + zhHow + '（修正後的寫法也一併套用這段引註的其他格式修正。）');
  }

  function checkNarrative(ctx, p, c) {
    const text = p.text;
    if (c.authorStart === undefined || c.authorStart === null) return;
    const aS = c.authorStart;
    let aE = c.groupStart;
    while (aE > aS && /\s/.test(text[aE - 1])) aE--;
    const poss = /['’]s$/.exec(text.slice(aS, aE));
    if (poss) aE -= poss[0].length;
    const author = text.slice(aS, aE);
    const gs = aS, ge = c.groupEnd;
    const pt = { authorS: aS, authorE: aE, author, years: [{ base: c.yearBase, suffix: c.suffix, nd: c.noDate, text: c.year }], s: aS, e: ge };
    if (c.lang === 'en') {
      const a = enAuthors(author);
      const em = ET_AL_RE.exec(author);
      if (em && em[0] !== 'et al.') citeIssue(ctx, p, 'cite-etal-form', '「et al.」的寫法', gs, ge, [{ start: aS + em.index, end: aS + em.index + em[0].length, text: 'et al.' }], 'APA 7 的寫法是「et al.」。');
      if (a.names.length === 2 && a.connector === '&') {
        const am = /\s*&\s*/.exec(author);
        citeIssue(ctx, p, 'cite-and', '敘述式引註的兩位作者應以「and」連接', gs, ge, [{ start: aS + am.index, end: aS + am.index + am[0].length, text: ' and ' }],
          'APA 7：在句子中（敘述式）寫「and」，括號內才用「&」，例如 Okafor and Lindqvist (2020)。');
      }
      if (a.names.length >= 3 && !a.etAl) {
        const amb = ambiguousEtAl(ctx, cit.normSurname(a.names[0]), c.yearBase, a.names);
        citeIssue(ctx, p, 'cite-etal', '三位以上作者應寫成第一作者加 et al.', gs, ge, amb ? null : [{ start: aS, end: aE, text: a.names[0] + ' et al.' }],
          'APA 7：三位以上作者，從第一次引用起就只寫第一作者加「et al.」。' + (amb ? '但縮寫後會和另一筆文獻無法區分，請多寫幾位作者。' : ''), amb ? { pending: ['足以區分的作者寫法'] } : null);
      }
      if (a.etAl && a.names.length === 1) twoAuthorEtAl(ctx, p, pt, a, gs, ge, 'en');
      suffixCheck(ctx, p, pt.years, cit.normSurname(a.names[0] || ''), gs, ge);
    } else {
      const a = zhAuthors(author);
      if (a.names.length >= 3 && !a.etAl) {
        const amb = ambiguousEtAl(ctx, a.names[0], c.yearBase, a.names);
        citeIssue(ctx, p, 'cite-etal', '三位以上作者應寫成第一作者加「' + ctx.zhEtAl + '」', gs, ge, amb ? null : [{ start: aS, end: aE, text: a.names[0] + ctx.zhEtAl }],
          'APA 7：三位以上作者，從第一次引用起就只寫第一作者加「等人」。' + (amb ? '但縮寫後會和另一筆文獻無法區分，請多寫幾位作者。' : ''), amb ? { pending: ['足以區分的作者寫法'] } : null);
      }
      if (a.names.length === 2 && a.connector === '、') {
        const m = /\s*、\s*/.exec(author);
        citeIssue(ctx, p, 'cite-zh-two', '敘述式兩位作者的連接方式', gs, ge, [{ start: aS + m.index, end: aS + m.index + m[0].length, text: '與' }],
          '常見的中文 APA 寫法：敘述式兩位作者以「與」連接，例如陳雅婷與王建國（2021）。請依校系規範確認。', { safe: false });
      }
      if (text[c.groupStart] === '(' || text[c.groupEnd - 1] === ')') {
        const ed = [];
        if (text[c.groupStart] === '(') ed.push({ start: c.groupStart, end: c.groupStart + 1, text: '（' });
        if (text[c.groupEnd - 1] === ')') ed.push({ start: c.groupEnd - 1, end: c.groupEnd, text: '）' });
        citeIssue(ctx, p, 'cite-zh-punct', '中文引註應使用全形標點', gs, ge, ed, '中文文獻的引註使用全形括號，例如林志明（2019）。');
      }
      suffixCheck(ctx, p, pt.years, a.names[0] || '', gs, ge);
    }
  }

  function checkPersonal(ctx, p, c) {
    const inner = p.text.slice(c.groupStart + 1, c.groupEnd - 1);
    const hasDate = /(January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},\s*(?:19|20)\d{2}/i.test(inner) ||
      /(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月(?:\s*\d{1,2}\s*日)?/.test(inner);
    if (!hasDate) {
      const sur = String(c.authorRaw || '').split(/\s+/).pop();
      const pe = sur ? (ctx.doc.refEntries || []).find(e => e.personal && e.raw.indexOf(sur) >= 0) : null;
      add(ctx, 'cite', 'cite-personal', { paraIdx: p.idx, title: '個人通訊缺少完整日期', before: c.text, pending: ['通訊日期'], level: 'info', hl: [{ s: c.groupStart, e: c.groupEnd }], pos: c.groupStart,
        reason: 'APA 7：個人通訊只寫文內引註（不列入參考文獻），格式為（名字縮寫. 姓氏, personal communication, 月 日, 年），例如 (K. Brennan, personal communication, March 5, 2024)。請補上實際日期。' +
          (pe ? '參考文獻列表中原本有這筆：「' + clip(pe.raw, 70) + '」，可對照其中的日期（系統不代填）。' : '') });
    }
  }

  /* ================= 直接引語 ================= */

  function nearbyCites(doc, p, q) {
    const sents = p.sentences && p.sentences.length ? p.sentences : [{ start: 0, end: p.text.length }];
    const q0 = cit.sentenceIndexAt(sents, q.start), q1 = cit.sentenceIndexAt(sents, Math.max(q.start, q.end - 1));
    const out = (p.citations || []).filter(c => { const si = cit.sentenceIndexAt(sents, c.start); return si >= q0 - 1 && si <= q1 + 1; });
    if (q.kind === 'block') {
      const prev = doc.paragraphs[p.idx - 1];
      if (prev && prev.citations) {
        const ps = prev.sentences && prev.sentences.length ? prev.sentences : [{ start: 0, end: prev.text.length }];
        const last = ps.length - 1;
        for (const c of prev.citations) if (cit.sentenceIndexAt(ps, c.start) >= last - 1) out.push(c);
      }
    }
    return out;
  }

  function quoteHint(ctx, p, q) {
    if (!ctx.results) return '';
    const qt = p.text.slice(q.start, q.end);
    const it = ctx.results.items.find(x => x.cat === 'quote' && x.paraIdx === p.idx && x.draftText && x.draftText.slice(x.draftChars[0], x.draftChars[1]) === qt);
    if (!it || !it.found) return '';
    return '比對時在已上傳的來源「' + it.found.name + '」' + it.found.location + '找到相同文字；請對照原刊物確認頁碼後自行補上（系統不代填）。';
  }

  function checkQuotes(ctx) {
    const doc = ctx.doc;
    for (const p of doc.paragraphs) {
      if (p.kind !== 'body') continue;
      for (const q of (p.quotes || []).filter(x => x.isQuotation)) {
        const isBlock = q.kind === 'block';
        const lang = q.han >= q.words ? 'zh' : 'en';
        const near = nearbyCites(doc, p, q);
        const authored = near.filter(c => ['paren', 'narrative', 'footnote', 'personal'].includes(c.kind));
        const locs = near.filter(c => (c.locator && c.locator.trim()) || c.kind === 'locator');
        const shown = clip(p.text.slice(q.start, q.end), 90);
        const hint = quoteHint(ctx, p, q);
        if (!authored.length) {
          add(ctx, 'quote', 'quote-nocite', { paraIdx: p.idx, title: (isBlock ? '區塊引文' : '直接引語') + '沒有引註', before: shown, pending: ['引註（作者、年份）', '頁碼'], hl: [{ s: q.start, e: q.end }], pos: q.start,
            reason: 'APA 7：直接引用必須附作者、年份與頁碼（或其他定位資訊）。同句、前後句' + (isBlock ? '與前一段末句' : '') + '都沒有找到引註。' + (hint ? hint : '請補上實際出處，不確定來源時先標「【待補引註】」。') });
        } else if (!locs.length) {
          add(ctx, 'quote', 'quote-page', { paraIdx: p.idx, title: '直接引語缺少頁碼', before: shown, pending: ['頁碼'], hl: [{ s: q.start, e: q.end }], pos: q.start,
            reason: 'APA 7：直接引語要標示頁碼（p. 23、pp. 23–24），沒有頁碼的資料可用段落（para. 4）或章節名稱。附近的引註：' + authored.map(c => c.text.trim()).join('、') + '。' + hint });
        }
        if (!isBlock && lang === 'en' && q.words >= 40) {
          const bf = blockQuoteFix(ctx, p, q);
          add(ctx, 'quote', 'quote-long', { paraIdx: p.idx, title: '40 字以上的引文應改為區塊引文', before: shown, after: bf ? bf.preview : '', fix: bf ? bf.fix : null, safe: false, hl: [{ s: q.start, e: q.end }], pos: q.start,
            reason: 'APA 7：40 個英文字以上的引文改成獨立段落（區塊引文）：整段左側縮排 ' + lenLabel(ctx.rules.blockIndent) + '、不加引號，引註放在最後的標點之後。' +
              (bf ? '加入修正版會把這段拆開：引文前的文字留在原段，引文改為區塊引文' + (bf.hasAfter ? '，引文後的文字另起一段（第一行不縮排）' : '') + '。拆段會改變段落結構，請看過再加入。'
                : '這段的寫法（例如引文後還接著同一句的文字）無法自動拆段，請在 Word 中調整。') });
        }
        if (isBlock) checkBlock(ctx, p, lang);
        if (!isBlock && lang === 'en') checkQuotePeriod(ctx, p, q);
      }
    }
  }

  /** 把句中的長引文拆成區塊引文：引文前的文字、區塊引文（去引號、句點在引註前）、引文後的文字。無法確定時回傳 null。 */
  function blockQuoteFix(ctx, p, q) {
    if (!ctx.isDocx || q.innerStart === undefined || q.innerEnd === undefined) return null;
    const t = p.text;
    const innerT = t.slice(q.innerStart, q.innerEnd).replace(/\s+$/, '');
    if (!innerT) return null;
    const innerEndT = q.innerStart + innerT.length;
    let k = q.end;
    while (k < t.length && /\s/.test(t[k])) k++;
    const cite = (p.citations || []).find(c => c.groupStart === k && ['paren', 'locator', 'year-only', 'personal'].includes(c.kind));
    let blockEnd = q.end;
    if (cite) { blockEnd = cite.groupEnd; k = cite.groupEnd; while (k < t.length && /\s/.test(t[k])) k++; }
    // 引文（與引註）之後只能是句點或段落結尾，否則句子還沒結束，不拆
    if (k < t.length && t[k] === '.') k++;
    else if (k < t.length && !/^[A-Z“"(]/.test(t.slice(k).trim())) return null;
    const afterS = k + (t.slice(k).length - t.slice(k).replace(/^\s+/, '').length);
    const afterE = t.replace(/\s+$/, '').length;
    const lead = t.slice(0, q.start).replace(/\s+$/, '');
    const endsPunct = /[.!?]$/.test(innerT);
    const ed = [{ start: innerEndT, end: q.end, text: endsPunct ? '' : '.' }];
    const split = [];
    if (lead.trim()) split.push({ start: t.length - t.replace(/^\s+/, '').length, end: lead.length });
    split.push({ start: q.innerStart, end: blockEnd, edits: ed, pPr: { ind: indSpec(ctx, p, ctx.rules.blockIndent, 'left') } });
    const hasAfter = afterS < afterE;
    if (hasAfter) split.push({ start: afterS, end: afterE, pPr: { ind: indSpec(ctx, p, { value: 0, unit: 'cm' }, 'first') } });
    const blockText = applyEdits(t, ed, q.innerStart, blockEnd);
    const preview = (lead.trim() ? lead.trim() + '\n' : '') + '［區塊引文］' + blockText + (hasAfter ? '\n' + t.slice(afterS, afterE) : '');
    return { fix: { paras: [{ idx: p.idx, split }] }, preview, hasAfter };
  }

  function checkBlock(ctx, p, lang) {
    const t = p.text;
    const lead = t.length - t.replace(/^\s+/, '').length;
    const pairs = { '“': '”', '"': '"', '「': '」', '『': '』' };
    const o = t[lead];
    if (pairs[o]) {
      const close = t.lastIndexOf(pairs[o]);
      if (close > lead && close > t.length * 0.6) {
        const ed = [{ start: lead, end: lead + 1, text: '' }, { start: close, end: close + 1, text: '' }];
        add(ctx, 'quote', 'block-marks', { paraIdx: p.idx, title: '區塊引文不加引號', before: clip(t, 120), after: clip(applyEdits(t, ed, 0, t.length), 120), fix: paraFix(p.idx, ed), safe: true, hl: [{ s: lead, e: lead + 1 }, { s: close, e: close + 1 }], pos: 0,
          reason: 'APA 7：區塊引文以縮排表示引用，不再加引號。' });
      }
    }
    if (lang === 'en') {
      const words = tu.countWords(t.replace(/[(（][^()（）]*(?:19|20)\d{2}[^()（）]*[)）]\s*\.?\s*$/, ''));
      if (words < 40) add(ctx, 'quote', 'block-short', { paraIdx: p.idx, title: '少於 40 字的引文不需要區塊引文', before: clip(t, 90), level: 'info', pos: 0,
        reason: 'APA 7：未滿 40 個英文字的引文放在句子中並加引號即可（這段約 ' + words + ' 字）。如果這是校系規範的要求，可以保留。' });
      // 區塊引文：引註放在最後的標點之後，引註後不加句點
      const cs = (p.citations || []).filter(c => c.kind === 'paren' && /^\s*\.?\s*$/.test(t.slice(c.groupEnd)));
      const c = cs[cs.length - 1];
      if (c && /^\s*\.\s*$/.test(t.slice(c.groupEnd))) {
        const dot = t.indexOf('.', c.groupEnd);
        const beforeText = t.slice(0, c.groupStart).replace(/\s+$/, '');
        const ed = [{ start: dot, end: dot + 1, text: '' }];
        if (!/[.!?]["”’」』]?$/.test(beforeText)) {
          const at = /["”’」』]$/.test(beforeText) ? beforeText.length - 1 : beforeText.length;
          ed.push({ start: at, end: at, text: '.' });
        }
        add(ctx, 'quote', 'block-cite-period', { paraIdx: p.idx, title: '區塊引文的句點位置', before: t.slice(Math.max(0, c.groupStart - 30)), after: applyEdits(t, ed, Math.max(0, c.groupStart - 30), t.length),
          fix: paraFix(p.idx, ed), safe: true, hl: [{ s: c.groupStart, e: t.length }], pos: c.groupStart,
          reason: 'APA 7：區塊引文的句點放在引文最後，引註放在句點之後，引註後面不再加句點。' });
      }
    }
    if (ctx.isDocx && p.eff) {
      const want = lenTw(ctx, p, ctx.rules.blockIndent);
      const ind = p.eff.ind || {};
      const ftw = fontTw(ctx, p);
      const left = ind.leftChars ? ind.leftChars / 100 * ftw : (ind.left || 0);
      const off = lineOffset(p, ftw);
      if (Math.abs(left - want) > 60 || Math.abs(off) > 30) {
        add(ctx, 'quote', 'block-indent', { paraIdx: p.idx, title: '區塊引文的縮排', before: '左側縮排 ' + cm(left) + (off ? '、第一行' + (off > 0 ? '再縮排 ' + cm(off) : '凸排 ' + cm(-off)) : ''),
          after: '整段左側縮排 ' + lenLabel(ctx.rules.blockIndent) + '，第一行不另外縮排', fix: paraFix(p.idx, null, null, { ind: indSpec(ctx, p, ctx.rules.blockIndent, 'left') }), safe: true, pos: 0,
          reason: ctx.rules.basis === 'school' ? '依你設定的校系規範。' : 'APA 7：區塊引文整段向左縮排 1.27 公分（0.5 吋），第一行不另外縮排。' });
      }
    }
  }

  function checkQuotePeriod(ctx, p, q) {
    const t = p.text;
    const inner = t.slice(q.innerStart, q.innerEnd);
    if (!/\.\s*$/.test(inner)) return;
    const c = (p.citations || []).find(x => x.kind === 'paren' && x.groupStart >= q.end && /^\s*$/.test(t.slice(q.end, x.groupStart)));
    if (!c || /^\s*[.!?]/.test(t.slice(c.groupEnd))) return;
    const dot = q.innerStart + inner.replace(/\s+$/, '').length - 1;
    const ed = [{ start: dot, end: dot + 1, text: '' }, { start: c.groupEnd, end: c.groupEnd, text: '.' }];
    const s = Math.max(0, dot - 30);
    add(ctx, 'quote', 'quote-period', { paraIdx: p.idx, title: '引號、引註與句點的順序', before: t.slice(s, c.groupEnd + 1), after: applyEdits(t, ed, s, c.groupEnd + 1),
      fix: paraFix(p.idx, ed), safe: true, hl: [{ s: dot, e: c.groupEnd }], pos: dot,
      reason: 'APA 7：句子中的引文，句點放在引註之後，例如 "...for participation" (Harper, 2018, p. 113).' });
  }

  /* ================= 參考文獻 ================= */

  function entrySpan(doc, e) {
    const p = doc.paragraphs[e.paraIdx];
    if (!p || e.paraIdx !== e.paraIdxEnd) return null;
    const lead = p.text.length - p.text.replace(/^\s+/, '').length;
    if (p.text.slice(lead, lead + e.raw.length) !== e.raw) return null;
    return { p, base: lead };
  }

  function refIssue(ctx, p, code, title, s, e, edits, reason, o) {
    return add(ctx, 'ref', code, Object.assign({
      paraIdx: p.idx, title, before: p.text.slice(s, e), after: edits ? applyEdits(p.text, edits, s, e) : '', reason,
      fix: edits ? paraFix(p.idx, edits) : null, safe: !!edits, hl: [{ s, e }], pos: s,
    }, o || {}));
  }

  function checkReferences(ctx) {
    const doc = ctx.doc;
    const entries = doc.refEntries || [];
    if (!entries.length) return;
    entries.forEach(e => checkEntry(ctx, e));
    checkHanging(ctx, entries);
    checkRefOrder(ctx, entries);
    checkRefDuplicates(ctx, entries);
    checkRefHeading(ctx);
  }

  function checkEntry(ctx, e) {
    const doc = ctx.doc;
    const sp = entrySpan(doc, e);
    const p = doc.paragraphs[e.paraIdx];
    if (!p) return;
    const raw = e.raw;
    if (e.personal) return; // 個人通訊：在「雙向核對」提示移出參考文獻即可
    if (!e.year) {
      add(ctx, 'ref', 'ref-unparsed', { paraIdx: p.idx, title: '無法辨識作者與年份', before: clip(raw, 120), pending: ['作者', '年份'], pos: 0,
        reason: 'APA 7 的參考文獻以「作者（年份）。標題。來源。」開頭。這一筆找不到括號中的年份，請確認格式；沒有日期時寫 (n.d.)／（無日期）。' });
      return;
    }
    const pend = [];
    if (!e.authors.length) pend.push('作者');
    const zh = e.lang === 'zh';
    const vp = /[,，]\s*(\d{1,4})\s*(?:\(\s*[\w–\-\s]+\s*\))?\s*[,，]\s*(?:pp?\.\s*)?([A-Za-z]?\d+(?:\s*[–\-—~]\s*[A-Za-z]?\d+)?)/.exec(e.source || '');
    if (e.type === 'journal') {
      if (!e.volume && !vp) pend.push('卷數');
      if (!e.pages && !e.articleNo && !vp) pend.push('頁碼或文章編號');
      if (!e.doi) pend.push('DOI（若有）');
    } else if (e.type === 'book') {
      if (!e.publisher) pend.push('出版者');
    } else if (e.type === 'chapter') {
      if (!/[(（]\s*(?:pp?\.|頁)\s*\d/.test(raw)) pend.push('章節頁碼');
      if (!/\(Eds?\.\)|[（(]\s*主?編\s*[）)]/.test(raw)) pend.push('編者');
    } else if (e.type === 'thesis') {
      if (!/大學|學院|University|College|Institute/i.test(raw)) pend.push('學校名稱');
      if (!e.url && !/ProQuest|資料庫|知識加值系統|華藝|Airiti|database|Repository/i.test(raw)) pend.push('資料庫或網址（若有）');
    } else if (e.type === 'website') {
      if (!e.url) pend.push('網址');
    } else if (e.type === 'report') {
      if (!e.publisher && !e.url && !/[.。]\s*[^.。]*(?:Ministry|Department|Council|Center|Centre|Institute|Office|部|署|局|院|中心|委員會)/i.test(raw)) pend.push('出版機構或網址');
    }
    if (e.type === 'unknown') {
      add(ctx, 'ref', 'ref-type', { paraIdx: p.idx, title: '無法判斷文獻類型', before: clip(raw, 140), pending: ['文獻類型與必要資訊'], pos: 0,
        reason: '系統無法判斷這是期刊論文、書籍、專書章節、學位論文、網站或研究報告，因此沒有逐項檢查。請對照 APA 7 範例確認作者、日期、標題、來源與 DOI／網址。' });
    } else if (pend.length) {
      const typeLabel = { journal: '期刊論文', book: '書籍', chapter: '專書章節', thesis: '學位論文', website: '網站', report: '研究報告' }[e.type];
      add(ctx, 'ref', 'ref-missing', { paraIdx: p.idx, title: '參考文獻缺少資訊（' + typeLabel + '）', before: clip(raw, 140), pending: pend, level: pend.every(x => /若有/.test(x)) ? 'info' : 'warn', pos: 0, key: tu.hash32(raw) + '|' + pend.join(','),
        reason: '依 APA 7，' + typeLabel + '需要：' + { journal: '作者、年份、文章標題、期刊名稱、卷（期）、頁碼或文章編號，有 DOI 時加上 DOI', book: '作者、年份、書名、出版者，有 DOI 時加上 DOI', chapter: '作者、年份、章節標題、編者、書名、章節頁碼、出版者', thesis: '作者、年份、論文題目、學位類別與學校、資料庫或網址', website: '作者、日期、網頁標題、網站名稱、網址', report: '作者或機構、年份、報告名稱（編號）、出版機構、網址' }[e.type] +
          '。目前缺少或無法辨識：' + pend.join('、') + '。請依原始文獻補上，不確定時保留「待確認」，系統不會代填。' });
    }
    if (!sp) return;
    const base = sp.base;
    const t = p.text;
    const yi = base + e.yearIndex;
    const yClose = t.slice(yi).search(/[）)]/);
    const yearEnd = yClose >= 0 ? yi + yClose + 1 : -1;
    // 作者
    if (!zh && e.authors.length >= 2) {
      const region = t.slice(base, yi);
      if (/\bet\s*al\b/i.test(region)) {
        add(ctx, 'ref', 'ref-etal', { paraIdx: p.idx, title: '參考文獻不可用 et al.', before: clip(raw, 120), pending: ['完整作者名單'], hl: [{ s: base, e: yi }], pos: base,
          reason: 'APA 7：參考文獻列出所有作者（最多 20 位；21 位以上列前 19 位、刪節號，再列最後一位）。請依原文獻補上作者，系統不會代填。' });
      } else {
        const andM = /,?\s+and\s+(?=[A-Z])/.exec(region);
        if (andM) {
          refIssue(ctx, p, 'ref-amp', '最後一位作者前應用「, &」', base, yi, [{ start: base + andM.index, end: base + andM.index + andM[0].length, text: ', & ' }],
            'APA 7：參考文獻的最後一位作者前寫「, &」（兩位作者時也有逗號），例如 Okafor, N., & Lindqvist, P.');
        } else {
          const amp = region.lastIndexOf('&');
          if (amp > 0 && !/,\s*$/.test(region.slice(0, amp))) {
            let k = amp;
            while (k > 0 && /\s/.test(region[k - 1])) k--;
            refIssue(ctx, p, 'ref-amp', '最後一位作者前應用「, &」', base, yi, [{ start: base + k, end: base + amp + 1, text: ', &' }],
              'APA 7：參考文獻的作者之間以逗號分隔，最後一位作者前寫「, &」（兩位作者時也有逗號）。');
          }
        }
      }
    }
    // 年份後的句點
    if (yearEnd > 0) {
      const next = t[yearEnd];
      const want = zh ? '。' : '.';
      if (next !== '.' && next !== '。') {
        refIssue(ctx, p, 'ref-year-period', '年份後缺少句點', yi, Math.min(t.length, yearEnd + 12), [{ start: yearEnd, end: yearEnd, text: want }],
          'APA 7：年份的括號後面加句點，例如 Harper, L. (2018). 或 林志明（2019）。');
      }
      if (zh && (t[yi] === '(' || t[yearEnd - 1] === ')')) {
        const ed = [];
        if (t[yi] === '(') ed.push({ start: yi, end: yi + 1, text: '（' });
        if (t[yearEnd - 1] === ')') ed.push({ start: yearEnd - 1, end: yearEnd, text: '）' });
        refIssue(ctx, p, 'ref-zh-paren', '中文文獻的年份應使用全形括號', yi, yearEnd, ed, '中文參考文獻使用全形標點，例如林志明（2019）。');
      }
    }
    // 標題
    const titleS = e.title && yearEnd > 0 ? t.indexOf(e.title, yearEnd) : -1;
    const titleE = titleS >= 0 ? titleS + e.title.length : -1;
    if (!zh && titleS >= 0 && looksTitleCase(e.title)) {
      const sc = sentenceCaseEv(ctx, e.title);
      if (sc.text !== e.title) {
        refIssue(ctx, p, 'ref-title-case', '標題應使用句首大寫', titleS, titleE, [{ start: titleS, end: titleE, text: sc.text }],
          'APA 7：參考文獻中文章、書籍、報告等的標題用「句首大寫」（只有第一個字、冒號後第一個字與專有名詞大寫）；期刊名稱才用每字大寫。' +
            (sc.unsure.length ? '系統無法確定這些字是不是專有名詞：' + sc.unsure.join('、') + '，請確認後再套用。' : '改成小寫的字在你的論文中都以小寫出現過，不是專有名詞；只在句中以大寫出現的字視為專有名詞，保留大寫。'),
          { safe: !sc.unsure.length });
      }
    }
    // 期刊
    const srcS = titleE >= 0 ? t.indexOf(e.source, titleE) : -1;
    let jm = null;
    if (e.type === 'journal' && srcS >= 0) {
      const re = /([^,，]+?)[,，]\s*(\d{1,4})(\s*\(\s*[\w–\-\s]+\s*\))?/y;
      re.lastIndex = srcS;
      jm = re.exec(t);
    }
    if (jm) {
      const nameS = srcS, nameE = srcS + jm[1].length;
      const volS = jm.index + jm[0].indexOf(jm[2], jm[1].length + 1), volE = volS + jm[2].length;
      let issS = -1, issE = -1;
      if (jm[3]) { issS = volE + (jm[3].length - jm[3].replace(/^\s+/, '').length); issE = volE + jm[3].length; }
      const name = jm[1];
      if (!zh && titleCase(name) !== name) {
        refIssue(ctx, p, 'ref-journal-case', '期刊名稱應使用每字大寫', nameS, nameE, [{ start: nameS, end: nameE, text: titleCase(name) }],
          'APA 7：期刊名稱用每字大寫（Title Case），並以斜體標示。', { safe: false });
      }
      if (issS > 0 && /^\s+\(/.test(t.slice(volE, issE))) {
        refIssue(ctx, p, 'ref-vol-space', '卷數與期數之間不空格', volS, issE, [{ start: volE, end: issS, text: '' }], 'APA 7：卷與期緊接著寫，例如 9(2)。');
      }
      const prop = zh ? ({ bold: 'b', italic: 'i' }[ctx.rules.zhEmphasis] || null) : 'i';
      if (prop) {
        const cov = fmtCoverage(ctx, p, nameS, volE, prop);
        if (cov !== null && cov < 0.9) {
          const styles = [{ start: nameS, end: volE, set: { [prop]: true } }];
          if (issS > 0 && fmtCoverage(ctx, p, issS, issE, prop) > 0.5) styles.push({ start: issS, end: issE, set: { [prop]: false } });
          if (titleS >= 0 && prop === 'i' && fmtCoverage(ctx, p, titleS, titleE, 'i') > 0.5) styles.push({ start: titleS, end: titleE, set: { i: false } });
          add(ctx, 'ref', 'ref-italic', { paraIdx: p.idx, title: zh ? '期刊名稱與卷數的強調' : '期刊名稱與卷數應為斜體', before: t.slice(nameS, issE > 0 ? issE : volE), after: '「' + t.slice(nameS, volE) + '」設為' + (prop === 'b' ? '粗體' : '斜體') + (issS > 0 ? '，期數不加' : ''),
            fix: paraFix(p.idx, null, styles), safe: true, hl: [{ s: nameS, e: volE }], pos: nameS,
            reason: zh ? '依你設定的中文文獻強調方式（' + (prop === 'b' ? '粗體' : '斜體') + '）：期刊名稱與卷數加強調，期數與頁碼不加。' : 'APA 7：期刊名稱與卷數用斜體，期數（括號內）與頁碼不用斜體；文章標題不用斜體。' });
        }
      }
      if (!zh && /[,，]\s*pp?\.\s*\d/.test(t.slice(issE > 0 ? issE : volE))) {
        const m = /([,，]\s*)(pp?\.\s*)(?=\d)/.exec(t.slice(issE > 0 ? issE : volE));
        const s = (issE > 0 ? issE : volE) + m.index + m[1].length;
        refIssue(ctx, p, 'ref-pp', '期刊論文的頁碼不加 pp.', s, s + m[2].length + 6, [{ start: s, end: s + m[2].length, text: '' }], 'APA 7：期刊論文的頁碼直接寫數字，例如 45–67，不加「pp.」。');
      }
    }
    // 書籍、學位論文、報告：標題斜體
    if (['book', 'thesis', 'report'].includes(e.type) && titleS >= 0) {
      const prop = zh ? ({ bold: 'b', italic: 'i' }[ctx.rules.zhEmphasis] || null) : 'i';
      // 「[Master's thesis, …]」「〔碩士論文，…〕」等說明不用斜體
      const br = /\s*[\[〔［（(](?:Doctoral|Master|Unpublished|碩士|博士|未出版|Report|Technical)/i.exec(t.slice(titleS, titleE));
      const tE = br ? titleS + br.index : titleE;
      const cov = prop ? fmtCoverage(ctx, p, titleS, tE, prop) : null;
      if (cov !== null && cov < 0.9) {
        add(ctx, 'ref', 'ref-italic', { paraIdx: p.idx, title: zh ? '書名的強調' : '書名或報告名稱應為斜體', before: t.slice(titleS, tE), after: '「' + clip(t.slice(titleS, tE), 40) + '」設為' + (prop === 'b' ? '粗體' : '斜體'),
          fix: paraFix(p.idx, null, [{ start: titleS, end: tE, set: { [prop]: true } }]), safe: true, hl: [{ s: titleS, e: tE }], pos: titleS,
          reason: zh ? '依你設定的中文文獻強調方式。' : 'APA 7：書籍、學位論文、研究報告等獨立出版品的標題用斜體。' });
      }
    }
    // DOI 與網址
    if (e.doiRaw) {
      const want = 'https://doi.org/' + e.doi;
      const s = t.indexOf(e.doiRaw, base);
      if (s >= 0 && e.doiRaw !== want) {
        refIssue(ctx, p, 'ref-doi', 'DOI 應寫成 https://doi.org/ 格式', s, s + e.doiRaw.length, [{ start: s, end: s + e.doiRaw.length, text: want }],
          'APA 7：DOI 一律寫成網址形式 https://doi.org/…，前面不加「doi:」或「DOI:」。');
      }
    }
    const rm = /\bRetrieved\s+from\s+(?=https?:)/i.exec(t.slice(base));
    if (rm) {
      const s = base + rm.index;
      refIssue(ctx, p, 'ref-retrieved', '不需要「Retrieved from」', s, Math.min(t.length, s + rm[0].length + 30), [{ start: s, end: s + rm[0].length, text: '' }],
        'APA 7：網址前不加「Retrieved from」；只有內容會變動、需要註明擷取日期時才寫「Retrieved 月 日, 年, from」。');
    }
    const zm = /取自\s*(?=https?:)/.exec(t.slice(base));
    if (zm) {
      const s = base + zm.index;
      refIssue(ctx, p, 'ref-retrieved', '網址前的「取自」', s, Math.min(t.length, s + zm[0].length + 30), [{ start: s, end: s + zm[0].length, text: '' }],
        'APA 7 中文寫法通常直接列出網址；若你的校系規範要求「取自」，請保留。', { safe: false });
    }
    const em = /((?:https?:\/\/|\b10\.\d{4,9}\/)\S*?)\.\s*$/i.exec(t);
    if (em && !/[.。]\s*$/.test(em[1])) {
      const dot = t.lastIndexOf('.');
      refIssue(ctx, p, 'ref-end-period', '網址或 DOI 後面不加句點', Math.max(base, dot - 30), t.length, [{ start: dot, end: dot + 1, text: '' }],
        'APA 7：參考文獻以 DOI 或網址結尾時，後面不加句點，以免被當成網址的一部分。');
    }
    // 頁碼範圍的連字號
    const ranges = [];
    if (e.pages && /-/.test(e.pages)) { const s = t.indexOf(e.pages, srcS >= 0 ? srcS : base); if (s >= 0) ranges.push([s, s + e.pages.length]); }
    const pre = /[(（]\s*(?:pp?\.|頁)\s*\d+\s*-\s*\d+\s*[)）]/g;
    let pm;
    while ((pm = pre.exec(t))) ranges.push([pm.index, pm.index + pm[0].length]);
    const dashEd = [];
    for (const [a, b] of ranges) {
      const seg = t.slice(a, b);
      const dm = /\s*-\s*/.exec(seg);
      if (dm && !dashEd.some(x => x.start === a + dm.index)) dashEd.push({ start: a + dm.index, end: a + dm.index + dm[0].length, text: EN_DASH });
    }
    if (dashEd.length) {
      const s = Math.min(...ranges.map(r => r[0])), e2 = Math.max(...ranges.map(r => r[1]));
      refIssue(ctx, p, 'ref-dash', '頁碼範圍應使用短破折號「–」', s, e2, dashEd, 'APA 7：頁碼範圍用短破折號（en dash），例如 45–67。');
    }
  }

  function lenTw(ctx, p, spec) { return spec.unit === 'char' ? spec.value * fontTw(ctx, p) : spec.value * TW_CM; }
  function lenLabel(spec) { return spec.unit === 'char' ? spec.value + ' 字元' : spec.value + ' 公分'; }

  /** 段落第一行相對於左側縮排的位移（twip）：正數為首行縮排，負數為凸排。 */
  function lineOffset(p, ftw) {
    const ind = (p.eff && p.eff.ind) || {};
    if (ind.firstLineChars) return ind.firstLineChars / 100 * ftw;
    if (ind.hangingChars) return -ind.hangingChars / 100 * ftw;
    if (ind.hanging) return -ind.hanging;
    return ind.firstLine || 0;
  }

  /** 由樣式繼承、需要歸零的「字元」縮排屬性（否則會蓋過以 twip 設定的值）。 */
  function inheritedChars(ctx, p) {
    if (!ctx.styles || !TCC.extract) return [];
    const st = TCC.extract.effectivePPr(ctx.styles, p.styleId || ctx.styles.defaultPara, null).ind || {};
    const out = [];
    if (st.firstLineChars) out.push('w:firstLineChars');
    if (st.hangingChars) out.push('w:hangingChars');
    return out;
  }

  /** 依規範產生縮排設定：kind = 'first'（首行縮排）、'hanging'（凸排）、'left'（整段左縮排）。 */
  function indSpec(ctx, p, spec, kind) {
    const ftw = fontTw(ctx, p);
    const tw = Math.round(lenTw(ctx, p, spec));
    const ch = Math.round(spec.value * 100);
    const zero = inheritedChars(ctx, p);
    // zero：樣式繼承的字元縮排要歸零，否則會蓋過這裡的設定（已明確設定的屬性不受影響）
    if (kind === 'first') return spec.unit === 'char' ? { firstLineChars: ch, firstLine: Math.round(spec.value * ftw), zero } : { firstLine: tw, zero };
    if (kind === 'hanging') return spec.unit === 'char' ? { left: tw, leftChars: ch, hangingChars: ch, hanging: tw, zero } : { left: tw, hanging: tw, zero };
    return spec.unit === 'char' ? { left: tw, leftChars: ch, firstLine: 0, zero: zero.concat(['w:firstLineChars']) } : { left: tw, firstLine: 0, zero };
  }

  function checkHanging(ctx, entries) {
    if (!ctx.isDocx) return;
    const want = ctx.rules.hanging;
    const bad = [];
    for (const e of entries) {
      const p = ctx.doc.paragraphs[e.paraIdx];
      if (!p || !p.eff) continue;
      const ftw = fontTw(ctx, p);
      const off = lineOffset(p, ftw);
      const wantTw = lenTw(ctx, p, want);
      if (off > -wantTw * 0.5 || Math.abs(-off - wantTw) > 60) bad.push({ p, off });
    }
    if (!bad.length) return;
    const desc = x => (x.off < 0 ? '凸排 ' + cm(-x.off) : (x.off > 0 ? '首行縮排 ' + cm(x.off) : '沒有凸排'));
    const kinds = [...new Set(bad.map(desc))];
    add(ctx, 'ref', 'ref-hanging', {
      paraIdx: bad[0].p.idx, title: '參考文獻應使用凸排', loc: '共 ' + bad.length + ' 筆（第 ' + bad.slice(0, 8).map(x => x.p.idx + 1).join('、') + (bad.length > 8 ? '…' : '') + ' 段）',
      before: kinds.join('；'), after: '凸排 ' + lenLabel(want), fix: { paras: bad.map(x => ({ idx: x.p.idx, pPr: { ind: indSpec(ctx, x.p, want, 'hanging') } })) }, safe: true, key: 'hanging', count: bad.length,
      reason: ctx.rules.basis === 'school' ? '依你設定的校系規範。' : 'APA 7：每筆參考文獻第一行靠左，第二行起縮排 1.27 公分（0.5 吋），也就是凸排。',
    });
  }

  function refCompare(ctx, a, b) {
    if (a.lang === 'zh' && b.lang === 'zh') {
      if (ctx.rules.zhSort === 'none') return 0;
      return cmpList(a.authors, b.authors, zhCollator(ctx.rules.zhSort)) || yearRank({ base: a.yearBase, suffix: a.suffix, nd: a.noDate, text: a.year }) - yearRank({ base: b.yearBase, suffix: b.suffix, nd: b.noDate, text: b.year });
    }
    const key = e => (e.authors.length ? e.authors : [e.authorsRaw]).map(x => { const parts = String(x).split(','); return nk(parts[0]) + chr(1) + nk(parts.slice(1).join(',')); });
    return cmpList(key(a), key(b), strCmp) || yearRank({ base: a.yearBase, suffix: a.suffix, nd: a.noDate, text: a.year }) - yearRank({ base: b.yearBase, suffix: b.suffix, nd: b.noDate, text: b.year }) ||
      strCmp(nk(a.title), nk(b.title));
  }

  function checkRefOrder(ctx, entries) {
    const doc = ctx.doc;
    // 以參考文獻區內的小標（如「中文部分」）分組
    const groups = [];
    let cur = [];
    entries.forEach((e, i) => {
      if (i > 0) {
        const prev = entries[i - 1];
        let split = false;
        for (let k = prev.paraIdxEnd + 1; k < e.paraIdx; k++) if (doc.paragraphs[k] && doc.paragraphs[k].kind === 'heading') split = true;
        if (split) { groups.push(cur); cur = []; }
      }
      cur.push(e);
    });
    if (cur.length) groups.push(cur);
    const sep = ctx.rules.refSeparate;
    for (const g of groups) {
      const zh = g.filter(e => e.lang === 'zh'), en = g.filter(e => e.lang !== 'zh');
      const sz = zh.slice().sort((a, b) => refCompare(ctx, a, b));
      const se = en.slice().sort((a, b) => refCompare(ctx, a, b));
      let expected;
      if (sep === 'zh-first') expected = sz.concat(se);
      else if (sep === 'en-first') expected = se.concat(sz);
      else { let i = 0, j = 0; expected = g.map(e => (e.lang === 'zh' ? sz[i++] : se[j++])); }
      if (expected.every((e, i) => e === g[i])) continue;
      const firstBad = g.findIndex((e, i) => e !== expected[i]);
      const canFix = ctx.isDocx && g.every(e => e.paraIdx === e.paraIdxEnd && !doc.paragraphs[e.paraIdx].sectBreak);
      const reorder = canFix ? g.map((e, i) => [e.paraIdx, expected[i].paraIdx]).filter(([a, b]) => a !== b) : null;
      const both = zh.length && en.length;
      const how = (both ? (sep === 'zh-first' ? '中文文獻在前、英文文獻在後；' : sep === 'en-first' ? '英文文獻在前、中文文獻在後；' : '') : '') +
        (en.length ? '英文依第一作者姓氏字母順序（同作者依年份）' : '') + (en.length && zh.length && ctx.rules.zhSort !== 'none' ? '，' : '') +
        (zh.length && ctx.rules.zhSort !== 'none' ? '中文依第一作者姓名' + { stroke: '筆畫', zhuyin: '注音', pinyin: '漢語拼音' }[ctx.rules.zhSort] : '') + '排序。';
      add(ctx, 'ref', 'ref-order', {
        paraIdx: g[firstBad].paraIdx, title: '參考文獻排序', before: g.slice(firstBad, firstBad + 4).map(e => clip(e.raw, 40)).join('\n'),
        after: expected.slice(firstBad, firstBad + 4).map(e => clip(e.raw, 40)).join('\n'), fix: reorder && reorder.length ? { reorder } : null, safe: !!(reorder && reorder.length),
        key: 'order|' + g.map(e => tu.hash32(e.raw)).join(','), pos: 0,
        reason: 'APA 7：參考文獻依第一作者姓氏排序。' + how + (zh.length ? '中英文是否分列、中文的排序方式依校系規範（可在「格式依據與校系規範」設定）。' : '') + (canFix ? '' : '（這份文件無法自動調整順序，請在 Word 中調整。）'),
      });
    }
  }

  function checkRefDuplicates(ctx, entries) {
    const seen = new Map();
    for (const e of entries) {
      const k = nk(e.raw) || e.raw;
      if (seen.has(k)) {
        const p = ctx.doc.paragraphs[e.paraIdx];
        add(ctx, 'ref', 'ref-dup', { paraIdx: p.idx, title: '重複的參考文獻', before: clip(e.raw, 120), pos: 0, reason: '這筆參考文獻和第 ' + (seen.get(k).paraIdx + 1) + ' 段的條目相同，請刪除其中一筆。' });
      } else seen.set(k, e);
    }
  }

  function startsNewPage(ctx, p) {
    if (p.pPr && p.pPr.pageBreakBefore) return true;
    if (ctx.styles) {
      let s = ctx.styles.byId.get(p.styleId), guard = 0;
      while (s && guard++ < 20) { if (s.pPr && s.pPr.pageBreakBefore) return true; s = s.basedOn ? ctx.styles.byId.get(s.basedOn) : null; }
    }
    const prev = ctx.doc.paragraphs[p.idx - 1];
    if (!prev) return true;
    if (p.pageM && prev.pageEndM && p.pageM > prev.pageEndM) return true;
    if (prev.pageEndM > prev.pageM && /\n\s*$/.test(prev.text)) return true;
    return false;
  }

  function checkRefHeading(ctx) {
    const h = ctx.doc.paragraphs.find(p => p.refHeading);
    if (!h) return;
    const t = h.text.trim();
    if (ctx.lang === 'en' && /^(?:reference|references|reference\s+list|bibliography|works\s+cited|literature\s+cited)$/i.test(t) && t !== 'References') {
      const s = h.text.indexOf(t);
      add(ctx, 'heading', 'ref-heading-text', { paraIdx: h.idx, title: '參考文獻的標題', before: t, after: 'References', fix: paraFix(h.idx, [{ start: s, end: s + t.length, text: 'References' }]), safe: true, pos: 0,
        reason: 'APA 7：參考文獻清單的標題寫「References」（置中、粗體）。' });
    }
    if (ctx.rules.refNewPage && ctx.isDocx && !startsNewPage(ctx, h)) {
      add(ctx, 'layout', 'ref-newpage', { paraIdx: h.idx, title: '參考文獻從新的一頁開始', before: '與前文同一頁', after: '標題前分頁（段落設定「段落前分頁」）', fix: paraFix(h.idx, null, null, { pageBreakBefore: true }), safe: true, pos: 0,
        reason: 'APA 7：參考文獻從新的一頁開始。' });
    }
  }

  /* ================= 雙向核對 ================= */

  /** 刪除一筆參考文獻：條目必須獨占一段，而且整段就是這筆條目。 */
  function removeEntryFix(doc, e) {
    const span = entrySpan(doc, e);
    if (!span || span.p.text.trim() !== e.raw.trim()) return null;
    return { paras: [{ idx: e.paraIdx, remove: true }] };
  }

  /** 文內引註的年份或作者拼法依參考文獻中唯一的對應條目修正（文中每一處都改）；位置不明確時回傳 null。 */
  function alignCiteFix(ctx, cites, r, kind, entries) {
    if (!r.candidates || r.candidates.length !== 1) return null;
    const c = r.cite;
    const e = entries[r.candidates[0]];
    if (kind === 'spelling' && (c.lang !== 'en' || !e.first || !c.first)) return null;
    const find = kind === 'year' ? c.year : c.first;
    const repl = kind === 'year' ? e.year : e.first;
    if (!find || !repl || find === repl) return null;
    const same = cites.filter(x => (x.kind === 'paren' || x.kind === 'narrative') && (x.firstNorm || x.first) === (c.firstNorm || c.first) && x.year === c.year);
    const paras = new Map();
    for (const x of same) {
      const p = ctx.doc.paragraphs[x.paraIdx];
      let lo, hi;
      if (kind === 'year') { lo = x.kind === 'paren' && x.partStart !== undefined ? x.partStart : x.groupStart; hi = x.groupEnd; }
      else if (x.kind === 'narrative') { lo = x.start; hi = x.groupStart; }
      else { lo = x.partStart !== undefined ? x.partStart : x.groupStart; hi = x.groupEnd; }
      const seg = p.text.slice(lo, hi);
      const i = seg.indexOf(find);
      if (i < 0 || seg.indexOf(find, i + 1) >= 0) return null;
      if (!paras.has(x.paraIdx)) paras.set(x.paraIdx, []);
      paras.get(x.paraIdx).push({ start: lo + i, end: lo + i + find.length, text: repl });
    }
    if (!paras.size) return null;
    const to = c.text.trim().replace(find, repl);
    return { fix: { paras: [...paras].map(([idx, edits]) => ({ idx, edits })) }, after: to, to, n: same.length };
  }

  function checkCross(ctx) {
    const doc = ctx.doc;
    const entries = doc.refEntries || [];
    const cites = [];
    for (const p of doc.paragraphs) if (p.kind === 'body') for (const c of (p.citations || [])) cites.push(Object.assign({ paraIdx: p.idx }, c));
    if (!entries.length) {
      if (cites.some(c => c.kind === 'paren' || c.kind === 'narrative')) {
        add(ctx, 'cross', 'no-refs', { title: '找不到參考文獻列表', pending: ['參考文獻列表'], key: 'no-refs',
          reason: '正文有文內引註，但沒有偵測到「參考文獻」或「References」標題，因此無法雙向核對。請確認標題文字，或檢查參考文獻是否在同一份檔案中。' });
      }
      return;
    }
    const cc = cit.crossCheck(cites, entries);
    for (const r of cc.missing) {
      const c = r.cite;
      const kind = r.kindOf === 'year' ? 'year' : (r.kindOf === 'spelling' ? 'spelling' : 'missing');
      const al = kind !== 'missing' ? alignCiteFix(ctx, cites, r, kind, entries) : null;
      add(ctx, 'cross', 'cross-' + kind, {
        paraIdx: c.paraIdx, title: { year: '年份與參考文獻不一致', spelling: '作者拼法可能不一致', missing: '文內引註在參考文獻中找不到' }[kind],
        before: c.text.trim(), after: al ? al.after : '', fix: al ? al.fix : null, safe: false,
        hl: [{ s: Math.min(c.start, c.groupStart), e: c.groupEnd }], pos: c.start, key: kind + '|' + (c.firstNorm || c.first) + '|' + c.year,
        pending: kind === 'missing' ? ['參考文獻條目'] : (kind === 'year' ? ['正確年份'] : ['作者拼法']),
        reason: '文內引註「' + c.text.trim() + '」' + (r.count > 1 ? '（文中出現 ' + r.count + ' 次）' : '') + '在參考文獻列表中找不到相同作者與年份的條目。' + (r.hint ? r.hint + '。' : '') +
          (al ? '加入修正版會依參考文獻列表，把文中' + (al.n > 1 ? '這 ' + al.n + ' 處' : '這個') + '引註改成「' + al.to + '」；如果是參考文獻寫錯了，請不要加入，改修正參考文獻。'
            : '請依你讀過的文獻補上或更正（系統不會代填作者、年份、頁碼或 DOI）。'),
      });
    }
    for (const r of cc.uncited) {
      const e = r.entry;
      const rm = removeEntryFix(doc, e);
      add(ctx, 'cross', 'cross-uncited', { paraIdx: e.paraIdx, title: '參考文獻沒有在正文引用', before: clip(e.raw, 140), after: rm ? '從參考文獻列表刪除這筆' : '', fix: rm, safe: false, key: tu.hash32(e.raw), pos: 0,
        reason: 'APA 7：參考文獻只列正文引用過的文獻。請確認是否漏了文內引註（也可能是作者拼法或年份寫得不一樣），或從列表中刪除。' +
          (rm ? '加入修正版會刪除這筆條目；如果其實是漏了文內引註，請不要加入，改在正文補上引註。' : '') });
    }
    for (const r of cc.personalInRefs) {
      const e = r.entry;
      const rm = removeEntryFix(doc, e);
      add(ctx, 'cross', 'cross-personal', { paraIdx: e.paraIdx, title: '個人通訊不列入參考文獻', before: clip(e.raw, 140), after: rm ? '從參考文獻列表刪除這筆' : '', fix: rm, safe: !!rm, key: tu.hash32(e.raw), pos: 0,
        reason: 'APA 7 例外：個人通訊（訪談、電子郵件、私人對話等無法查證的資料）只寫文內引註，不列入參考文獻。' + (rm ? '刪除的條目會記在變更紀錄 CSV 中。' : '') });
    }
    for (const r of cc.suffixIssues) {
      const list = r.indexes.map(i => entries[i]);
      add(ctx, 'cross', 'cross-suffix', { paraIdx: list[0].paraIdx, title: '同作者同年份需加 a、b', before: list.map(e => clip(e.raw, 60)).join('\n'), pending: ['a／b 標記'], key: r.group, pos: 0,
        reason: 'APA 7：同一作者、同一年份有多筆文獻時，依標題字母順序在年份後加 a、b（例如 2019a、2019b），文內引註也要使用相同標記。' });
    }
  }

  /* ================= 版面 ================= */

  const ABSTRACT_RE = /^(?:abstract|摘\s*要|中文摘要|英文摘要|keywords?|關鍵詞|關鍵字|誌\s*謝|致\s*謝|謝\s*誌|acknowledg(?:e)?ments?)$/i;
  function isCaption(p) {
    if (p.inTable) return false;
    if (/caption|題注|標號/i.test(p.styleName || '')) return true;
    return !!captionInfo(p);
  }
  function isLayoutBody(ctx, p) {
    if (p.kind !== 'body' || p.inTable || p.blockQuote || p.listItem || p.numbered || p.hasImage || !p.eff) return false;
    if (p.chapterKey === 'front') return false;
    if ((p.sectionPath || []).some(s => ABSTRACT_RE.test(s.trim()))) return false;
    if (isCaption(p) || /^(?:Note|註|附註)\s*[.:：]/.test(p.text.trim())) return false;
    const prev = ctx.doc.paragraphs[p.idx - 1];
    if (prev && !prev.inTable) { const c = captionInfo(prev); if (c && !c.title) return false; } // 表圖編號下一行的標題
    if (p.text.trim().length < 3) return false;
    return true;
  }

  function groupIssue(ctx, code, paras, label, isBad, pPrOf, t) {
    const groups = new Map();
    for (const p of paras) { if (!isBad(p)) continue; const lab = label(p); if (!groups.has(lab)) groups.set(lab, []); groups.get(lab).push(p); }
    for (const [lab, list] of groups) {
      add(ctx, 'layout', code, {
        paraIdx: list[0].idx, title: t.title, loc: '共 ' + list.length + ' 段（第 ' + list.slice(0, 8).map(p => p.idx + 1).join('、') + (list.length > 8 ? '…' : '') + ' 段）',
        before: lab, after: t.want, reason: t.reason, fix: { paras: list.map(p => ({ idx: p.idx, pPr: pPrOf(p) })) }, safe: true, key: code + '|' + lab, count: list.length, pos: 0,
      });
    }
  }

  function multLabel(m) {
    const r = Math.round(m * 100) / 100;
    if (r === 1) return '單行間距（1 倍）';
    if (r === 2) return '雙行間距（2 倍）';
    return r + ' 倍行高';
  }

  function checkLayout(ctx) {
    const doc = ctx.doc, rules = ctx.rules;
    const school = rules.basis === 'school';
    const why = school ? '依你設定的校系規範。' : '';
    // 邊界
    const want = {};
    for (const k of ['top', 'right', 'bottom', 'left']) want[k] = Math.round(rules.margins[k] * TW_CM);
    const secs = (doc.docx.sections || []).filter(s => s.pgMar);
    const bad = secs.filter(s => ['top', 'right', 'bottom', 'left'].some(k => Math.abs((s.pgMar[k] || 0) - want[k]) > 20));
    if (bad.length) {
      const desc = m => '上 ' + cm(m.top || 0) + '、下 ' + cm(m.bottom || 0) + '、左 ' + cm(m.left || 0) + '、右 ' + cm(m.right || 0);
      add(ctx, 'layout', 'margins', { title: '頁邊距', before: [...new Set(bad.map(s => desc(s.pgMar)))].join('；'), after: desc(want), fix: { margins: want }, safe: true, key: 'margins',
        reason: why || 'APA 7 學生論文：上下左右邊界都是 2.54 公分（1 吋）。若校系規範不同（例如裝訂邊較寬），請在「格式依據與校系規範」改用校系規範。' });
    }
    checkPageNumbers(ctx);
    // 段落
    const body = doc.paragraphs.filter(p => isLayoutBody(ctx, p));
    const refs = doc.paragraphs.filter(p => p.kind === 'reference' && p.eff);
    const blocks = doc.paragraphs.filter(p => p.kind === 'body' && p.blockQuote && p.eff && !p.inTable);
    const lineInfo = p => {
      const sp = p.eff.spacing || {};
      const line = sp.line || 240, rule = sp.lineRule || 'auto';
      if (rule === 'auto') return { mult: line / 240, tol: 0.05, label: multLabel(line / 240) };
      return { mult: line / fontTw(ctx, p), tol: 0.15, label: (rule === 'exact' ? '固定行高 ' : '最小行高 ') + pt(line) };
    };
    groupIssue(ctx, 'line-spacing', body.concat(refs, blocks), p => lineInfo(p).label, p => { const x = lineInfo(p); return Math.abs(x.mult - rules.lineSpacing) > x.tol; },
      () => ({ spacing: { line: Math.round(rules.lineSpacing * 240), lineRule: 'auto' } }),
      { title: '行距', want: multLabel(rules.lineSpacing), reason: why || 'APA 7 學生論文全文雙行間距（包括參考文獻與區塊引文）。' });
    const wantSp = Math.round(rules.paraSpacing * 20);
    const spBad = p => { const sp = p.eff.spacing || {}; return Math.abs((sp.before || 0) - wantSp) > 10 || Math.abs((sp.after || 0) - wantSp) > 10 || (!wantSp && ((sp.beforeLines || 0) > 0 || (sp.afterLines || 0) > 0)); };
    const spLabel = p => { const sp = p.eff.spacing || {}; return '段前 ' + (sp.beforeLines ? sp.beforeLines / 100 + ' 行' : pt(sp.before || 0)) + '、段後 ' + (sp.afterLines ? sp.afterLines / 100 + ' 行' : pt(sp.after || 0)); };
    groupIssue(ctx, 'para-spacing', body.concat(refs), spLabel, spBad, p => { const sp = p.eff.spacing || {}; return { spacing: { before: wantSp, after: wantSp, cancelLines: !!(sp.beforeLines || sp.afterLines) } }; },
      { title: '段落前後間距', want: '段前 ' + rules.paraSpacing + ' 點、段後 ' + rules.paraSpacing + ' 點', reason: why || 'APA 7：段落之間不另外加空白（段前、段後都是 0），以雙行間距區隔。' });
    const fi = rules.firstIndent;
    const indLabel = p => {
      const ind = p.eff.ind || {};
      if (ind.firstLineChars) return '首行縮排 ' + ind.firstLineChars / 100 + ' 字元';
      const off = lineOffset(p, fontTw(ctx, p));
      return off < 0 ? '凸排 ' + cm(-off) : (off ? '首行縮排 ' + cm(off) : '沒有首行縮排');
    };
    const indBad = p => {
      const ind = p.eff.ind || {};
      const ftw = fontTw(ctx, p);
      if (fi.unit === 'char') { const ch = ind.firstLineChars ? ind.firstLineChars / 100 : lineOffset(p, ftw) / ftw; return Math.abs(ch - fi.value) > 0.1; }
      return Math.abs(lineOffset(p, ftw) - fi.value * TW_CM) > 30;
    };
    groupIssue(ctx, 'first-indent', body, indLabel, indBad, p => ({ ind: indSpec(ctx, p, fi, 'first') }),
      { title: '段落首行縮排', want: '首行縮排 ' + lenLabel(fi), reason: why || 'APA 7：每段第一行縮排 1.27 公分（0.5 吋）；摘要、標題、表圖標題、區塊引文與參考文獻除外。' });
    if (rules.align !== 'any') {
      const justified = p => ['both', 'distribute'].includes(p.eff.jc);
      const isBadAlign = rules.align === 'left' ? justified : p => !p.eff.jc || ['left', 'start'].includes(p.eff.jc);
      groupIssue(ctx, 'align', body, p => (justified(p) ? '左右對齊' : '靠左對齊'), isBadAlign, () => ({ jc: rules.align === 'left' ? 'left' : 'both' }),
        { title: '段落對齊', want: rules.align === 'left' ? '靠左對齊（右側不齊）' : '左右對齊', reason: why || 'APA 7：內文靠左對齊，右側保持不齊，不使用左右對齊（避免字距被拉開）。中文論文常用左右對齊，請依校系規範。' });
    }
    if (!school && ctx.styles && TCC.extract) {
      const r = TCC.extract.effectiveRPr(ctx.styles, ctx.styles.defaultPara, null, {});
      const size = (r.sz || 24) / 2;
      if (size < 10 || size > 12) {
        add(ctx, 'layout', 'font-size', { title: '內文字型大小', before: size + ' 點', after: '10–12 點（依字型）', level: 'info', key: 'font-size',
          reason: 'APA 7 接受多種清楚易讀的字型，例如 Times New Roman 12 點、Calibri 11 點、Arial 11 點、Georgia 11 點。中文論文的字型與大小依校系規範。' });
      }
    }
  }

  function checkPageNumbers(ctx) {
    const rule = ctx.rules.pageNumber;
    if (rule === 'any') return;
    const d = ctx.doc.docx;
    const hf = d.headerFooter || [];
    const withPage = hf.filter(h => h.hasPage);
    const wantKind = rule === 'header-right' ? 'header' : 'footer';
    const wantJc = rule === 'header-right' ? ['right', 'end'] : ['center'];
    const where = rule === 'header-right' ? '頁首右側' : '頁尾置中';
    const why = ctx.rules.basis === 'school' ? '依你設定的校系規範（' + where + '）。' : 'APA 7 學生論文：每一頁的頁首右側放頁碼（包括封面頁）。若校系規範要求頁尾置中，請改用校系規範。';
    if (!withPage.length) {
      const s0 = (d.sections || [])[0];
      const hasDefault = !!(s0 && (wantKind === 'header' ? s0.headers : s0.footers).some(r => r.type === 'default'));
      add(ctx, 'layout', 'page-number', { title: '沒有頁碼', before: '文件沒有頁碼欄位', after: '在' + where + '加入自動頁碼', key: 'page-number',
        fix: hasDefault ? null : { pageNumber: { kind: wantKind, jc: wantJc[0] } }, safe: !hasDefault,
        reason: why + (hasDefault ? '這份文件已有' + (wantKind === 'header' ? '頁首' : '頁尾') + '內容，為避免覆蓋，請在 Word 中自行插入頁碼。' : '') });
      return;
    }
    if (!withPage.some(h => h.kind === wantKind)) {
      const s0 = (d.sections || [])[0];
      const hasDefault = !!(s0 && (wantKind === 'header' ? s0.headers : s0.footers).some(r => r.type === 'default'));
      const from = [...new Set(withPage.filter(h => h.kind !== wantKind && h.path).map(h => h.path))];
      const fix = !hasDefault && from.length ? { pageNumber: { kind: wantKind, jc: wantJc[0], moveFrom: from } } : null;
      const other = wantKind === 'header' ? '頁尾' : '頁首';
      add(ctx, 'layout', 'page-number-place', { title: '頁碼位置', before: '頁碼在' + other, after: where, key: 'page-number-place', fix, safe: false,
        reason: why + (fix ? '加入修正版會移除原本' + other + '的頁碼，改在' + where + '加入自動頁碼。原本那一行除了頁碼還有其他文字（例如校名）時，系統會放棄並保留原樣。'
          : '這份文件已有' + (wantKind === 'header' ? '頁首' : '頁尾') + '內容，為避免覆蓋，請在 Word 中調整頁碼位置。') });
      return;
    }
    const mis = withPage.filter(h => h.kind === wantKind && h.jc && !wantJc.includes(h.jc));
    if (mis.length) add(ctx, 'layout', 'page-number-align', { title: '頁碼對齊', before: { left: '靠左', center: '置中', right: '靠右', both: '左右對齊' }[mis[0].jc] || mis[0].jc, after: where, key: 'page-number-align', level: 'info', reason: why });
  }

  /* ================= 標題 ================= */

  const ZH_DIGITS = '零一二三四五六七八九';
  function zhNum(s) {
    if (/^\d+$/.test(s)) return Number(s);
    if (s === '十') return 10;
    const m = /^([一二三四五六七八九])?十([一二三四五六七八九])?$/.exec(s);
    if (m) return (m[1] ? ZH_DIGITS.indexOf(m[1]) : 1) * 10 + (m[2] ? ZH_DIGITS.indexOf(m[2]) : 0);
    if (s.length === 1 && ZH_DIGITS.indexOf(s) > 0) return ZH_DIGITS.indexOf(s);
    return null;
  }
  const CAP_DIGITS = '零壹貳參肆伍陸柒捌玖拾';
  function headingNumber(t) {
    let m;
    if ((m = /^第\s*([一二三四五六七八九十\d]+)\s*章/.exec(t))) return { kind: 'chapter', n: zhNum(m[1]), shown: m[0] };
    if ((m = /^第\s*([一二三四五六七八九十\d]+)\s*節/.exec(t))) return { kind: 'section', n: zhNum(m[1]), shown: m[0] };
    if ((m = /^([壹貳參肆伍陸柒捌玖拾])\s*[、.．]/.exec(t))) return { kind: 'zhcap', n: CAP_DIGITS.indexOf(m[1]), shown: m[0] };
    if ((m = /^([一二三四五六七八九十]+)\s*[、．.]/.exec(t))) return { kind: 'zhnum', n: zhNum(m[1]), shown: m[0] };
    if ((m = /^[（(]([一二三四五六七八九十]+)[）)]/.exec(t))) return { kind: 'zhparen', n: zhNum(m[1]), shown: m[0] };
    if ((m = /^(?:chapter|ch\.)\s*(\d+)/i.exec(t))) return { kind: 'chapteren', n: Number(m[1]), shown: m[0] };
    if ((m = /^(\d+(?:\.\d+)*)\.?\s+\S/.exec(t))) { const parts = m[1].split('.').map(Number); return { kind: 'num' + parts.length, n: parts[parts.length - 1], parent: parts.slice(0, -1).join('.'), shown: m[1] }; }
    return null;
  }

  function headingStyleId(styles, lv) {
    if (!styles) return null;
    const re = new RegExp('^(?:heading\\s*' + lv + '|標題\\s*' + lv + ')$', 'i');
    for (const [id, s] of styles.byId) if (s.type === 'paragraph' && re.test(s.name || '')) return id;
    return null;
  }

  /** 把跳級的標題（連同它底下的標題）提升到應有的層級。只處理英文、使用標題樣式且沒有編號的標題。 */
  function promoteFix(ctx, heads, i, target) {
    if (!ctx.isDocx || ctx.lang !== 'en') return null;
    const h0 = heads[i];
    const delta = h0.heading.level - target;
    const list = [];
    for (let k = i; k < heads.length; k++) {
      const h = heads[k];
      if (k > i && h.heading.level < h0.heading.level) break;
      if (h.heading.kind !== 'style' || h.refHeading || headingNumber(h.text.trim())) return null;
      const nl = h.heading.level - delta;
      const sid = headingStyleId(ctx.styles, nl);
      if (!sid) return null;
      list.push({ h, nl, sid });
    }
    const apa = ctx.rules.headingFormat === 'apa';
    const paras = list.map(({ h, nl, sid }) => {
      const t = h.text, s = t.length - t.replace(/^\s+/, '').length, e = t.replace(/\s+$/, '').length;
      const x = { idx: h.idx, pPr: { pStyle: sid } };
      if (apa && nl <= 3) {
        x.pPr.jc = nl === 1 ? 'center' : 'left';
        // prio 1：和同一個標題原本層級的格式修正同時套用時，以新層級的格式為準
        x.styles = [{ start: s, end: e, set: { b: true, i: nl === 3 }, prio: 1 }];
      }
      return x;
    });
    return { fix: { paras }, n: list.length };
  }

  function checkHeadings(ctx) {
    const doc = ctx.doc;
    const heads = doc.paragraphs.filter(p => p.kind === 'heading' && p.heading && p.heading.level >= 1 && !p.inTable);
    // 跳級
    let prev = 0;
    heads.forEach((h, hi) => {
      const lv = h.heading.level;
      if (prev && lv > prev + 1) {
        const pf = promoteFix(ctx, heads, hi, prev + 1);
        add(ctx, 'heading', 'heading-skip', { paraIdx: h.idx, title: '標題層級跳級', before: '第 ' + prev + ' 級 → 第 ' + lv + ' 級：「' + clip(h.text.trim(), 30) + '」',
          after: pf ? '改為第 ' + (prev + 1) + ' 級' + (pf.n > 1 ? '（連同底下的 ' + (pf.n - 1) + ' 個標題各提升一級）' : '') : '', fix: pf ? pf.fix : null, safe: false, pos: 0,
          reason: 'APA 7：標題層級依序使用，第 ' + prev + ' 級之下應先用第 ' + (prev + 1) + ' 級。' +
            (pf ? '加入修正版會把這個標題改為第 ' + (prev + 1) + ' 級（標題樣式與格式一併調整）；如果其實是漏了中間的標題，請不要加入，改在 Word 中補上。'
              : '請確認這個標題的層級，或補上中間的標題。') });
      }
      prev = lv;
    });
    // 編號連續
    const last = new Map();
    const stack = [];
    for (const h of heads) {
      const lv = h.heading.level;
      while (stack.length && stack[stack.length - 1].lv >= lv) stack.pop();
      const parent = stack.length ? stack[stack.length - 1].idx : -1;
      stack.push({ lv, idx: h.idx });
      const num = headingNumber(h.text.trim());
      if (!num || num.n === null || num.n < 0) continue;
      const scope = num.kind === 'chapter' || num.kind === 'chapteren' || num.kind === 'zhcap' || num.kind === 'num1' ? '' : (/^num/.test(num.kind) ? num.parent : String(parent));
      const key = num.kind + '|' + scope;
      const expect = (last.get(key) || 0) + 1;
      if (num.n !== expect) {
        add(ctx, 'heading', 'heading-number', { paraIdx: h.idx, title: '章節編號不連續', before: h.text.trim(), after: '預期編號 ' + expect, pos: 0, key: key + '|' + num.n,
          reason: '同一層級的編號應連續（例如第一章之後是第二章、1.1 之後是 1.2）。請確認是否漏了章節或編號有誤。章節編號格式依校系規範。' });
      }
      last.set(key, num.n);
    }
    if (!ctx.isDocx) return;
    // 沒有使用 Word 標題樣式
    const plain = heads.filter(h => h.heading.kind !== 'style' && h.heading.kind !== 'title');
    if (plain.length) {
      const items = plain.map(h => ({ idx: h.idx, lv: Math.min(9, h.heading.level), sid: headingStyleId(ctx.styles, Math.min(9, h.heading.level)) }));
      const ok = items.filter(x => x.sid);
      // 文件中其他同級標題已經使用同一個樣式：套用後外觀會和它們一致，不需要再確認
      const used = new Set(heads.filter(h => h.heading.kind === 'style').map(h => Math.min(9, h.heading.level) + '|' + h.styleId));
      const consistent = ok.length === items.length && ok.every(x => used.has(x.lv + '|' + x.sid));
      add(ctx, 'heading', 'heading-nostyle', {
        paraIdx: plain[0].idx, title: '標題沒有使用 Word 標題樣式', loc: '共 ' + plain.length + ' 個（' + plain.slice(0, 5).map(h => '「' + clip(h.text.trim(), 14) + '」').join('、') + (plain.length > 5 ? '…' : '') + '）',
        before: '以一般段落格式呈現', after: '套用「標題 1／標題 2…」樣式', fix: ok.length ? { paras: ok.map(x => ({ idx: x.idx, pPr: { pStyle: x.sid } })) } : null, safe: consistent, key: 'heading-nostyle',
        reason: '使用 Word 的標題樣式，才能自動產生目錄並讓層級一致。' +
          (consistent ? '文件中其他同級標題已經使用這個樣式，套用後外觀會和它們一致。' : '套用後外觀會改用文件中「標題」樣式的設定，請確認後再套用。') +
          (ok.length < items.length ? '有些層級在文件中沒有對應的標題樣式，需在 Word 中自行設定。' : ''),
      });
    }
    // APA 英文標題格式（第 1–3 級）
    if (ctx.rules.headingFormat !== 'apa' || ctx.lang !== 'en') return;
    const fmtGroups = new Map();
    for (const h of heads) {
      const lv = h.heading.level;
      const t = h.text;
      const s = t.length - t.replace(/^\s+/, '').length, e = t.replace(/\s+$/, '').length;
      if (lv <= 3 && !h.refHeading) {
        if (/[^.]\.$/.test(t.trim()) && !/\bet al\.$|\b[A-Z]\.$/.test(t.trim())) {
          add(ctx, 'heading', 'heading-period', { paraIdx: h.idx, title: '標題結尾不加句點', before: t.trim(), after: t.trim().slice(0, -1), fix: paraFix(h.idx, [{ start: e - 1, end: e, text: '' }]), safe: true, pos: 0,
            reason: 'APA 7：第 1–3 級標題獨立成行，結尾不加句點（第 4、5 級標題才在句點後接段落文字）。' });
        }
        const core = t.trim().replace(/\.$/, '');
        if (titleCase(core) !== core) {
          const sure = titleCaseSafe(core, titleCase(core));
          add(ctx, 'heading', 'heading-case', { paraIdx: h.idx, title: '標題應使用每字大寫', before: core, after: titleCase(core), fix: paraFix(h.idx, [{ start: s, end: s + core.length, text: titleCase(core) }]), safe: sure, pos: 0,
            reason: 'APA 7：各級標題用每字大寫（Title Case）：重要單字字首大寫，三個字母以下的冠詞、連接詞、介系詞小寫。' + (sure ? '' : '這一項會把可能是副詞或專有名詞的字（例如 Speaking Up 的 Up）改成小寫，請確認後再套用。') });
        }
      }
      if (lv > 3) {
        add(ctx, 'heading', 'heading-l45', { paraIdx: h.idx, title: '第 4、5 級標題的格式', before: clip(t.trim(), 40), level: 'info', pos: 0,
          reason: 'APA 7：第 4 級標題縮排、粗體、每字大寫，結尾加句點後直接接段落文字；第 5 級另加斜體。這類標題無法自動調整，請在 Word 中確認。' });
        continue;
      }
      if (!h.eff) continue;
      const wantCenter = lv === 1;
      const jc = h.eff.jc || 'left';
      const alignBad = wantCenter ? jc !== 'center' : !['left', 'start', 'both'].includes(jc);
      const b = fmtCoverage(ctx, h, s, e, 'b'), it = fmtCoverage(ctx, h, s, e, 'i');
      const boldBad = b !== null && b < 0.9;
      const wantItalic = lv === 3;
      const italBad = it !== null && (wantItalic ? it < 0.9 : it > 0.1);
      if (!alignBad && !boldBad && !italBad) continue;
      const set = {};
      if (boldBad) set.b = true;
      if (italBad) set.i = wantItalic;
      const desc = [];
      if (alignBad) desc.push({ center: '置中', right: '靠右', both: '左右對齊', left: '靠左' }[jc] || jc);
      if (boldBad) desc.push('非粗體');
      if (italBad) desc.push(wantItalic ? '非斜體' : '斜體');
      const sig = lv + '|' + desc.join('、');
      if (!fmtGroups.has(sig)) fmtGroups.set(sig, { lv, desc, list: [] });
      fmtGroups.get(sig).list.push({ h, s, e, set, alignBad, wantCenter });
    }
    for (const g of fmtGroups.values()) {
      const fmt = { 1: '置中、粗體', 2: '靠左、粗體', 3: '靠左、粗體斜體' }[g.lv];
      add(ctx, 'heading', 'heading-format', {
        paraIdx: g.list[0].h.idx, title: '第 ' + g.lv + ' 級標題格式', loc: '共 ' + g.list.length + ' 個：' + g.list.slice(0, 6).map(x => '「' + clip(x.h.text.trim(), 18) + '」').join('、') + (g.list.length > 6 ? '…' : ''),
        before: '目前：' + g.desc.join('、'), after: fmt, key: 'hfmt|' + g.lv + '|' + g.desc.join(','), pos: 0, safe: true,
        fix: { paras: g.list.map(x => ({ idx: x.h.idx, styles: Object.keys(x.set).length ? [{ start: x.s, end: x.e, set: x.set }] : undefined, pPr: x.alignBad ? { jc: x.wantCenter ? 'center' : 'left' } : undefined })) },
        reason: 'APA 7 標題格式：第 1 級置中粗體（包括「References」）；第 2 級靠左粗體；第 3 級靠左粗體斜體；皆為每字大寫。',
      });
    }
  }

  /* ================= 表與圖 ================= */

  const CAP_EN = /^(Table|Figure|Fig\.)\s*(\d+)\s*([.:：]?)\s*(.*)$/i;
  const CAP_ZH = /^(表|圖)\s*(\d+|[一二三四五六七八九十]+)\s*([、.:：　]?)\s*(.*)$/;
  function captionInfo(p) {
    if (p.inTable) return null;
    const t = p.text.trim();
    let m = CAP_EN.exec(t), lang = 'en';
    if (!m) { m = CAP_ZH.exec(t); lang = 'zh'; }
    if (!m) return null;
    const title = m[4] || '';
    const styled = /caption|題注|標號/i.test(p.styleName || '');
    if (!styled) {
      if (lang === 'zh' && (title.length > 40 || /[。，；]/.test(title))) return null;
      if (lang === 'en' && (tu.countWords(title) > 20 || /[.;]\s*\S/.test(title) || /^(shows|presents|displays|lists|summarizes|indicates|illustrates|is|was|reports)\b/i.test(title))) return null;
    }
    const kind = /^(Table|表)/i.test(m[1]) ? 'table' : 'figure';
    return { kind, n: lang === 'zh' ? zhNum(m[2]) : Number(m[2]), lang, label: m[1], title, sep: m[3], abbrev: /^Fig\.$/i.test(m[1]) };
  }

  /** 表圖標題所占的段落：編號那一行，以及（編號行沒有標題時）緊接在後的標題行。dir='up' 時標題在圖上方，編號行可能在標題行之前。 */
  function captionBlock(doc, c, dir, figBefore) {
    const p = doc.paragraphs[c.idx];
    if (!p) return null;
    const titleLine = q => q && !q.inTable && q.kind !== 'heading' && !captionInfo(q) && q.text.trim().length <= 160 &&
      !/[.。]$/.test(q.text.trim()) && !/^(?:Note|註|附註)\s*[.:：]/.test(q.text.trim());
    if (dir === 'down') return c.title ? [c.idx] : (titleLine(doc.paragraphs[c.idx + 1]) ? [c.idx, c.idx + 1] : [c.idx]);
    // 圖上方：編號行在 b-1（標題同一行），或編號行在 b-2、標題行在 b-1
    if (c.idx === figBefore - 1) return [c.idx];
    if (c.idx === figBefore - 2 && !c.title && titleLine(doc.paragraphs[c.idx + 1])) return [c.idx, c.idx + 1];
    return null;
  }

  /** 中文數字（1–99）。 */
  function zhNumeral(n) {
    const d = '零一二三四五六七八九';
    if (n < 10) return d[n];
    const t = Math.floor(n / 10), u = n % 10;
    return (t > 1 ? d[t] : '') + '十' + (u ? d[u] : '');
  }

  /** 依出現順序重新編號：修改標題中的編號與正文中提到舊編號的位置。編號有重複時回傳 null。 */
  function renumberFix(ctx, list, mentions) {
    if (!ctx.isDocx) return null;
    const olds = list.map(c => c.n);
    if (olds.some(n => n === null || n === undefined) || new Set(olds).size !== olds.length) return null;
    const map = new Map(olds.map((n, i) => [n, i + 1]));
    const paras = new Map();
    const push = (idx, e) => { if (!paras.has(idx)) paras.set(idx, []); paras.get(idx).push(e); };
    for (const c of list) {
      if (map.get(c.n) === c.n) continue;
      const t = ctx.doc.paragraphs[c.idx].text;
      const lead = t.length - t.replace(/^\s+/, '').length;
      const m = (c.lang === 'zh' ? CAP_ZH : CAP_EN).exec(t.trim());
      if (!m) return null;
      const ns = lead + t.trim().indexOf(m[2], m[1].length);
      push(c.idx, { start: ns, end: ns + m[2].length, text: /^\d+$/.test(m[2]) ? String(map.get(c.n)) : zhNumeral(map.get(c.n)) });
    }
    let mentionEdits = 0;
    const shifted = new Set();
    for (const mm of mentions) {
      if (map.has(mm.n)) {
        if (map.get(mm.n) !== mm.n) { push(mm.idx, { start: mm.s, end: mm.e, text: String(map.get(mm.n)) }); mentionEdits++; }
      } else if (list.length > 1 && [...map.values()].includes(mm.n)) {
        // 正文寫的編號原本不存在，改號後會對應到某一個表圖（只有一個表圖時就是它，不另外提醒）
        shifted.add(mm.n);
      }
    }
    if (!paras.size) return null;
    return { fix: { paras: [...paras].map(([idx, edits]) => ({ idx, edits })) }, map, mentionEdits, shifted: [...shifted] };
  }

  /** 英文表圖：「Figure 1. Title」拆成粗體的「Figure 1」與斜體、每字大寫的標題兩段。 */
  function captionSplitFix(ctx, p, c) {
    if (!ctx.isDocx) return null;
    const t = p.text;
    const s = t.length - t.replace(/^\s+/, '').length;
    const tt = t.trim();
    const m = CAP_EN.exec(tt);
    if (!m || !m[4]) return null;
    const numS = s + tt.indexOf(m[2], m[1].length), numE = numS + m[2].length;
    const titleS = s + tt.length - m[4].length;
    let titleE = s + tt.length;
    if (t[titleE - 1] === '.') titleE--;
    while (titleE > titleS && /\s/.test(t[titleE - 1])) titleE--;
    if (titleE <= titleS || titleS <= numE) return null;
    const title = t.slice(titleS, titleE);
    const tc = titleCase(title);
    const word = c.kind === 'table' ? 'Table' : 'Figure';
    const noIndent = lineOffset(p, fontTw(ctx, p)) ? { ind: indSpec(ctx, p, { value: 0, unit: 'cm' }, 'first') } : undefined;
    const a = { start: s, end: numE, styles: [{ start: s, end: numE, set: { b: true, i: false } }], pPr: noIndent };
    if (c.abbrev || m[1] !== word) a.edits = [{ start: s, end: s + m[1].length, text: word }];
    const bPiece = { start: titleS, end: titleE, styles: [{ start: titleS, end: titleE, set: { i: true, b: false } }], pPr: noIndent };
    if (tc !== title) bPiece.edits = [{ start: titleS, end: titleE, text: tc }];
    return { fix: { paras: [{ idx: p.idx, split: [a, bPiece] }] }, sure: titleCaseSafe(title, tc) };
  }

  function checkFigures(ctx) {
    const doc = ctx.doc;
    const caps = [];
    for (const p of doc.paragraphs) { const c = captionInfo(p); if (c) { c.idx = p.idx; caps.push(c); } }
    const R = ctx.rules;
    const placeOf = (kind, idx) => caps.find(c => c.kind === kind && c.idx === idx);
    // 表格位置與標題
    if (ctx.isDocx) {
      for (const t of (doc.docx.tables || []).filter(x => !x.nested)) {
        const above = [t.firstPara - 1, t.firstPara - 2].map(i => placeOf('table', i)).find(Boolean);
        const below = [t.lastPara + 1, t.lastPara + 2].map(i => placeOf('table', i)).find(Boolean);
        t.caption = above || below || null;
        const anchor = doc.paragraphs[Math.max(0, Math.min(doc.paragraphs.length - 1, t.firstPara))];
        if (!above && !below) {
          add(ctx, 'figure', 'table-nocap', { paraIdx: anchor ? anchor.idx : null, title: '表格沒有表號與標題', pending: ['表號與標題'], key: 'table-nocap|' + t.index, pos: 0,
            reason: 'APA 7：每個表格上方有表號（Table 1／表 1）與標題。' });
        } else if (!above && below) {
          const blk = below.idx === t.lastPara + 1 && t.xmlStart !== undefined ? captionBlock(doc, below, 'down') : null;
          add(ctx, 'figure', 'table-cap-below', { paraIdx: below.idx, title: '表標題應在表格上方', before: doc.paragraphs[below.idx].text.trim(), after: '移到表格上方', pos: 0,
            fix: blk ? { paras: blk.map(i => ({ idx: i, moveTo: t.xmlStart })) } : null, safe: !!blk,
            reason: 'APA 7：表號與表標題放在表格上方。' + (blk ? '' : '表格與標題之間還有其他段落，請在 Word 中調整。') });
        }
        // 表格下方的註
        const np = doc.paragraphs[t.lastPara + 1];
        if (np && !np.inTable && ctx.lang === 'en') {
          const m = /^(\s*)(Note)\s*([.:])/.exec(np.text);
          if (m) {
            const s = m[1].length, e = s + m[2].length;
            const ed = m[3] === ':' ? [{ start: e, end: e + 1, text: '.' }] : [];
            const it = fmtCoverage(ctx, np, s, e + 1, 'i');
            const st = it !== null && it < 0.9 ? [{ start: s, end: e + 1, set: { i: true } }] : [];
            if (ed.length || st.length) {
              add(ctx, 'figure', 'table-note', { paraIdx: np.idx, title: '表註的寫法', before: np.text.slice(0, Math.min(np.text.length, 30)), after: '「Note.」（斜體，後加句點）', fix: paraFix(np.idx, ed, st), safe: true, pos: 0,
                reason: 'APA 7：表格下方的註以斜體「Note.」開頭。' });
            }
          }
        }
      }
      // 圖
      for (const f of (doc.docx.figures || []).filter(x => !x.inTable)) {
        const b = f.before;
        const above = [b - 1, b - 2].map(i => placeOf('figure', i)).find(Boolean);
        const below = [b, b + 1].map(i => placeOf('figure', i)).find(Boolean);
        f.caption = above || below || null;
        const near = doc.paragraphs[Math.min(doc.paragraphs.length - 1, Math.max(0, b))];
        if (!above && !below) {
          add(ctx, 'figure', 'figure-nocap', { paraIdx: near ? near.idx : null, title: '圖沒有圖號與標題', pending: ['圖號與標題'], key: 'figure-nocap|' + f.xmlStart, pos: 0,
            reason: 'APA 7：每張圖有圖號（Figure 1／圖 1）與標題。' + (R.figureCaption === 'above' ? 'APA 7 放在圖的上方。' : '依你的規範放在圖的下方。') });
        } else if (R.figureCaption === 'above' && !above && below) {
          const blk = below.idx === b ? captionBlock(doc, below, 'down') : null;
          add(ctx, 'figure', 'figure-cap-place', { paraIdx: below.idx, title: '圖標題的位置', before: '圖號與標題在圖的下方', after: '移到圖的上方', pos: 0,
            fix: blk ? { paras: blk.map(i => ({ idx: i, moveTo: f.xmlStart })) } : null, safe: !!blk,
            reason: 'APA 7：圖號與圖標題放在圖的上方（許多中文學位論文規定放在圖下方；若校系如此規定，請在規範設定中選擇「圖的下方」）。' + (blk ? '' : '圖與標題之間還有其他段落，請在 Word 中調整。') });
        } else if (R.figureCaption === 'below' && !below && above) {
          const blk = captionBlock(doc, above, 'up', b);
          add(ctx, 'figure', 'figure-cap-place', { paraIdx: above.idx, title: '圖標題的位置', before: '圖號與標題在圖的上方', after: '移到圖的下方', pos: 0,
            fix: blk ? { paras: blk.map(i => ({ idx: i, moveTo: f.xmlEnd })) } : null, safe: !!blk,
            reason: '依你設定的規範，圖號與標題放在圖的下方。' + (blk ? '' : '標題與圖之間還有其他段落，請在 Word 中調整。') });
        }
      }
    }
    // 正文中提到表圖編號的每一個位置（重新編號時一併修改）
    const allMentions = { table: [], figure: [] };
    for (const p of doc.paragraphs) {
      if (p.kind !== 'body' || isCaption(p) || p.inTable) continue;
      for (const re of [/\b(Tables?|Figures?|Figs?\.)\s+(\d+)((?:\s*(?:,|and|&|–|-|to)\s*\d+)*)/g, /(表|圖)\s*(\d+)((?:\s*[、與和及至到–-]\s*\d+)*)/g]) {
        let m;
        while ((m = re.exec(p.text))) {
          const kind = /^(Table|表)/i.test(m[1]) ? 'table' : 'figure';
          const n0 = m.index + m[0].indexOf(m[2], m[1].length);
          allMentions[kind].push({ idx: p.idx, n: Number(m[2]), s: n0, e: n0 + m[2].length });
          const base = m.index + m[0].length - m[3].length;
          const dre = /\d+/g;
          let d;
          while ((d = dre.exec(m[3]))) allMentions[kind].push({ idx: p.idx, n: Number(d[0]), s: base + d.index, e: base + d.index + d[0].length });
        }
      }
    }
    // 編號連續
    const renum = { table: null, figure: null };
    for (const kind of ['table', 'figure']) {
      const list = caps.filter(c => c.kind === kind);
      const nums = list.map(c => c.n);
      const okSeq = nums.every((n, i) => n === i + 1);
      if (list.length && !okSeq) {
        const word = kind === 'table' ? '表' : '圖';
        const rf = renumberFix(ctx, list, allMentions[kind]);
        renum[kind] = rf;
        add(ctx, 'figure', kind + '-number', { paraIdx: list[0].idx, title: word + '的編號不連續', before: nums.map(n => word + ' ' + n).join('、'),
          after: nums.map((n, i) => word + ' ' + (i + 1)).join('、'), key: kind + '-number|' + nums.join(','), pos: 0, fix: rf ? rf.fix : null, safe: false,
          reason: 'APA 7：表與圖依在文中出現的順序，從 1 開始連續編號。' +
            (rf ? '加入修正版會依序改為' + word + ' 1、' + word + ' 2…，正文中提到的' + word + '號也一併改成新的編號（共 ' + rf.mentionEdits + ' 處）。' +
              (rf.shifted.length ? '注意：正文原本寫的「' + rf.shifted.map(n => word + ' ' + n).join('、') + '」在改號後會對應到不同的' + word + '，請確認。' : '')
              : '編號有重複，無法判斷正文指的是哪一個，請在 Word 中調整，並一併修改正文中提到的編號。') });
      }
    }
    // 正文提及
    const mention = { table: new Map(), figure: new Map() };
    const reEn = /\b(Tables?|Figures?|Figs?\.)\s+(\d+)((?:\s*(?:,|and|&|–|-|to)\s*\d+)*)/g;
    const reZh = /(表|圖)\s*(\d+)((?:\s*[、與和及至到–-]\s*\d+)*)/g;
    for (const p of doc.paragraphs) {
      if (p.kind !== 'body' || isCaption(p) || p.inTable) continue;
      for (const re of [reEn, reZh]) {
        re.lastIndex = 0;
        let m;
        while ((m = re.exec(p.text))) {
          const kind = /^(Table|表)/i.test(m[1]) ? 'table' : 'figure';
          const nums = [Number(m[2])].concat((m[3].match(/\d+/g) || []).map(Number));
          for (const n of nums) if (!mention[kind].has(n)) mention[kind].set(n, { idx: p.idx, s: m.index, e: m.index + m[0].length, text: m[0] });
        }
      }
    }
    for (const kind of ['table', 'figure']) {
      const list = caps.filter(c => c.kind === kind);
      const nums = new Set(list.map(c => c.n));
      const word = kind === 'table' ? '表' : '圖';
      const rf = renum[kind];
      const viaRenum = '加入「' + word + '的編號不連續」這一項（重新編號）後，這一項也會一併解決。';
      for (const c of list) {
        if (mention[kind].has(c.n)) continue;
        const solved = rf && rf.map.has(c.n) && mention[kind].has(rf.map.get(c.n)) && !rf.map.has(rf.map.get(c.n));
        add(ctx, 'figure', kind + '-nomention', { paraIdx: c.idx, title: '正文沒有提到' + word + ' ' + c.n, before: doc.paragraphs[c.idx].text.trim(), pos: 0, key: kind + '-nomention|' + c.n,
          reason: 'APA 7：每個表與圖都要在正文中提到（例如「如' + word + ' ' + c.n + '所示」「Table ' + c.n + ' shows…」），並放在第一次提到的位置之後。' + (solved ? viaRenum : '') });
      }
      for (const [n, mm] of mention[kind]) {
        if (!nums.has(n) && (list.length || (kind === 'table' ? (ctx.isDocx && (doc.docx.tables || []).length) : (ctx.isDocx && (doc.docx.figures || []).length)))) {
          const solved = rf && [...rf.map.values()].includes(n);
          add(ctx, 'figure', kind + '-badmention', { paraIdx: mm.idx, title: '正文提到的' + word + '號不存在', before: mm.text, hl: [{ s: mm.s, e: mm.e }], pos: mm.s, key: kind + '-badmention|' + n,
            reason: '正文提到「' + mm.text + '」，但文件中的' + word + '號是：' + (list.length ? list.map(c => word + ' ' + c.n).join('、') : '（沒有找到' + word + '標題）') + '。' + (solved ? viaRenum : '請確認編號。') });
        }
      }
    }
    // 英文 APA 表圖標題格式
    if (!ctx.isDocx || ctx.lang !== 'en' || R.headingFormat !== 'apa') return;
    for (const c of caps.filter(x => x.lang === 'en')) {
      const p = doc.paragraphs[c.idx];
      const t = p.text;
      const s = t.length - t.replace(/^\s+/, '').length;
      const word = c.kind === 'table' ? 'Table' : 'Figure';
      if (c.title) {
        const sf = captionSplitFix(ctx, p, c);
        add(ctx, 'figure', 'caption-oneline', { paraIdx: c.idx, title: '表圖編號與標題應分兩行', before: t.trim(), after: word + ' ' + c.n + '（粗體）\n' + titleCase(c.title.replace(/[.]$/, '')) + '（斜體）', pos: 0,
          fix: sf ? sf.fix : null, safe: !!(sf && sf.sure),
          reason: 'APA 7：第一行是粗體的「' + word + ' ' + c.n + '」，下一行是斜體、每字大寫的標題。' +
            (sf ? '加入修正版會把這段拆成兩段。' + (sf.sure ? '' : '標題的大小寫有可能是專有名詞的字，請確認後再套用。') : '這段的寫法無法自動拆段，請在 Word 中調整。') });
        continue;
      }
      const ed = [];
      if (c.abbrev) { const m = /^Fig\./i.exec(t.slice(s)); ed.push({ start: s, end: s + m[0].length, text: 'Figure' }); }
      const tm = /[.:：]\s*$/.exec(t);
      if (tm) ed.push({ start: tm.index, end: tm.index + tm[0].length, text: '' });
      const b = fmtCoverage(ctx, p, s, t.replace(/\s+$/, '').length, 'b');
      const st = b !== null && b < 0.9 ? [{ start: s, end: t.replace(/\s+$/, '').length, set: { b: true } }] : [];
      if (ed.length || st.length) {
        add(ctx, 'figure', 'caption-number', { paraIdx: c.idx, title: word + ' 編號的格式', before: t.trim(), after: word + ' ' + c.n + '（粗體）', fix: paraFix(c.idx, ed, st), safe: true, pos: 0,
          reason: 'APA 7：表圖編號寫成粗體的「' + word + ' ' + c.n + '」，後面不加句點或冒號。' });
      }
      const tp = doc.paragraphs[c.idx + 1];
      if (tp && !tp.inTable && !captionInfo(tp) && tp.text.trim().length <= 160) {
        const ts = tp.text.length - tp.text.replace(/^\s+/, '').length, te = tp.text.replace(/\s+$/, '').length;
        const it = fmtCoverage(ctx, tp, ts, te, 'i'), bb = fmtCoverage(ctx, tp, ts, te, 'b');
        const set = {};
        if (it !== null && it < 0.9) set.i = true;
        if (bb !== null && bb > 0.5) set.b = false;
        if (Object.keys(set).length) {
          add(ctx, 'figure', 'caption-title', { paraIdx: tp.idx, title: word + ' 標題的格式', before: tp.text.trim(), after: '斜體、非粗體', fix: paraFix(tp.idx, null, [{ start: ts, end: te, set }]), safe: true, pos: 0,
            reason: 'APA 7：表圖標題在編號的下一行，用斜體、每字大寫。' });
        }
        const core = tp.text.trim();
        if (titleCase(core) !== core) {
          const sure = titleCaseSafe(core, titleCase(core));
          add(ctx, 'figure', 'caption-case', { paraIdx: tp.idx, title: word + ' 標題應使用每字大寫', before: core, after: titleCase(core), fix: paraFix(tp.idx, [{ start: ts, end: ts + core.length, text: titleCase(core) }]), safe: sure, pos: 0,
            reason: 'APA 7：表圖標題用每字大寫（Title Case）。' + (sure ? '' : '這一項會把可能是副詞或專有名詞的字改成小寫，請確認後再套用。') });
        }
      }
    }
  }

  /* ================= 改寫後的核對 ================= */

  function checkRewrites(ctx) {
    if (!ctx.work || !TCC.rewrite) return;
    for (const [idx, w] of ctx.work) {
      if (!w || w.status !== 'applied') continue;
      const orig = ctx.original.paragraphs[idx], cur = ctx.doc.paragraphs[idx];
      if (!orig || !cur) continue;
      for (const x of TCC.rewrite.citationClaims(orig, cur.text)) {
        add(ctx, 'cite', 'claim-' + x.kind, {
          paraIdx: idx, title: x.kind === 'moved' ? '改寫後引註換了位置' : '改寫後引註所在的句子變動較大', before: '原句：' + clip(x.fromText, 80), after: '改寫後：' + clip(x.toText, 80),
          pending: ['引註與主張的對應'], level: x.kind === 'moved' ? 'warn' : 'info', key: idx + '|' + x.kind + '|' + (x.cite.firstNorm || x.cite.first || x.cite.fnId) + '|' + tu.hash32(cur.text), pos: 0,
          reason: '引註「' + x.cite.text.trim() + '」' + (x.kind === 'moved' ? '原本在第 ' + (x.from + 1) + ' 句，改寫後在第 ' + (x.to + 1) + ' 句' : '所在的句子改寫幅度較大') +
            '。請確認這筆文獻仍然支持它旁邊的說法；若主張已改變，請調整引註位置或內容。',
        });
      }
      if (cur.wasBlockQuote && ctx.isDocx) {
        const bodyStyle = ctx.styles && ctx.styles.defaultPara;
        add(ctx, 'quote', 'block-to-para', {
          paraIdx: idx, title: '區塊引文已改寫為轉述', before: '仍是區塊引文格式（整段縮排）', after: '改為一般段落格式' + (bodyStyle ? '（' + ((ctx.styles.byId.get(bodyStyle) || {}).name || bodyStyle) + ' 樣式，首行縮排）' : ''),
          fix: paraFix(idx, null, null, { pStyle: bodyStyle || undefined, ind: Object.assign({ left: 0 }, indSpec(ctx, cur, ctx.rules.firstIndent, 'first')) }), safe: true, pos: 0, key: 'b2p|' + idx,
          reason: '這段原本是區塊引文，改寫後已不再與原文逐字相同，而且保留了引註，所以應改用一般段落格式（區塊引文只用於 40 字以上的逐字引用）。相似率計算也已把它視為一般內文。',
        });
      }
    }
  }

  /* ================= 統整 ================= */

  function coverageNotes(ctx) {
    const out = [];
    if (!ctx.isDocx) out.push('草稿不是 DOCX：只檢查文字內容（引註、參考文獻、標題與表圖編號）。版面、斜體與 Word 樣式需要上傳 DOCX 才能檢查與匯出修正版；這份檔案請依問題位置與建議自行修改。');
    out.push('封面依校系規範，不檢查。');
    out.push('第 4、5 級標題（與段落文字接在同一行）無法自動辨識。');
    if (ctx.rules.zhEmphasis === 'none') out.push('中文文獻的期刊名稱、書名強調方式（粗體或斜體）未檢查，可在規範設定中選擇。');
    out.push('英文大小寫：只改冠詞、連接詞等不會判斷錯的字，或改成小寫的字在論文中都以小寫出現過時，直接修正；可能涉及專有名詞時列為「需確認後套用」。');
    out.push('參考文獻以文件中的文字為準：系統不查詢外部資料庫，不補寫缺少的作者、年份、頁碼或 DOI。');
    return out;
  }

  /** 執行全部檢查。opts：{ rules, original（原稿）, work（改寫 Map）, results（相似比對結果，可選） } */
  function check(doc, opts) {
    opts = opts || {};
    const rules = effectiveRules(opts.rules);
    const original = opts.original || doc;
    const changed = new Set();
    doc.paragraphs.forEach((p, i) => { const o = original.paragraphs[i]; if (o && o.text !== p.text) changed.add(i); });
    const ctx = {
      doc, rules, original, work: opts.work || null, results: opts.results || null, issues: [], fpSeen: new Map(),
      isDocx: doc.format === 'docx' && !!doc.docx, lang: docLang(doc), changed, styles: doc.docx ? doc.docx.styles : null, zhEtAl: zhEtAlWord(doc),
    };
    ctx.refIndex = buildRefIndex(doc.refEntries || []);
    checkCitations(ctx);
    checkQuotes(ctx);
    checkReferences(ctx);
    checkCross(ctx);
    if (ctx.isDocx) checkLayout(ctx);
    checkHeadings(ctx);
    checkFigures(ctx);
    checkRewrites(ctx);
    const order = {};
    CATS.forEach(([k], i) => { order[k] = i; });
    const pi = x => (x.paraIdx === null || x.paraIdx === undefined ? -1 : x.paraIdx);
    ctx.issues.sort((a, b) => order[a.cat] - order[b.cat] || pi(a) - pi(b) || (a.pos || 0) - (b.pos || 0));
    ctx.issues.forEach((x, i) => { x.id = 'P' + (i + 1); });
    return { issues: ctx.issues, rules, lang: ctx.lang, isDocx: ctx.isDocx, coverage: coverageNotes(ctx), docName: doc.name, createdAt: Date.now() };
  }

  /* ================= 匯出 ================= */

  function issuesCsv(issues, statusOf) {
    const rows = [['編號', '類別', '問題', '位置', '原始寫法', '建議修改', '理由', '待確認項目', '處理方式', '狀態']];
    for (const it of issues) rows.push([it.id, CAT_LABEL[it.cat], it.title, it.loc || '', it.before || '', it.after || '', it.reason || '', (it.pending || []).join('、'), MODE_LABEL[it.mode], STATUS_LABEL[statusOf(it)] || '']);
    return TCC.report.toCsv(rows);
  }

  /** 變更紀錄：每一筆 APA 修正的結果，以及改寫與修訂中套用的段落。 */
  function changeLogCsv(applied, rewrites) {
    const rows = [['時間', '類別', '問題', '位置', '原始寫法', '修改後', '理由', '處理方式', '結果']];
    for (const x of applied) {
      const it = x.issue;
      rows.push([new Date(x.at).toLocaleString('zh-TW'), CAT_LABEL[it.cat], it.title, it.loc || '', it.before || '', it.after || '', it.reason || '', MODE_LABEL[it.mode], x.ok ? '已套用' : '未套用：' + (x.reason || '')]);
    }
    for (const r of (rewrites || [])) rows.push([new Date(r.at).toLocaleString('zh-TW'), '段落改寫', r.mode || '改寫', r.location || '', r.before || '', r.after || '', (r.warnings || []).join('；'), r.ai ? '使用 AI 建議（' + (r.model || '') + '）' : '自行改寫', '已套用']);
    return TCC.report.toCsv(rows);
  }

  const api = {
    check, defaultRules, effectiveRules, titleCase, titleCaseSafe, sentenceCase, looksTitleCase, parseParen, headingNumber, captionInfo, zhNum, zhNumeral,
    issuesCsv, changeLogCsv, CATS, CAT_LABEL, MODE_LABEL, STATUS_LABEL,
  };
  TCC.apa = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

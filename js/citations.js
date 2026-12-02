/* 文內引註偵測、參考文獻條目解析、來源對應（作者＋年份）與引註情境分析。
 * 原則：只根據實際讀到的文字判斷，不推測或補寫作者、年份、頁碼與 DOI。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const tu = TCC.textutil;

  const RE_YEAR_G = /((?:19|20)\d{2})([a-z])?(?![\d年月日])|\b(n\.\s?d\.)|\b(in press)\b|(印行中|付梓中|出版中)/gi;
  const RE_LOCATOR = /(pp?\.\s*[A-Za-z]?\d+(?:\s*[–\-—~～]\s*[A-Za-z]?\d+)?|paras?\.\s*\d+(?:\s*[–\-—]\s*\d+)?|(?:chap|ch)\.\s*\d+|頁\s*\d+(?:\s*[–\-—~～]\s*\d+)?|第\s*\d+(?:\s*[–\-—~～]\s*\d+)?\s*頁|slide\s*\d+|\d{1,2}:\d{2}(?::\d{2})?)/i;
  const RE_LOCATOR_ONLY = /^\s*(?:pp?\.\s*[A-Za-z]?\d+(?:\s*[–\-—~～,]\s*[A-Za-z]?\d+)*|paras?\.\s*\d+(?:\s*[–\-—]\s*\d+)?|頁\s*\d+(?:\s*[–\-—~～]\s*\d+)?|第\s*\d+(?:\s*[–\-—~～]\s*\d+)?\s*頁)\s*$/i;
  const RE_PERSONAL = /personal\s+communication|個人通訊|私人通訊|個人訪談通訊/i;
  const EN_PREFIX = /^(?:e\.g\.,?|i\.e\.,?|see\s+also|see|cf\.|as\s+cited\s+in|cited\s+in|for\s+(?:a\s+)?reviews?,?\s*see|for\s+example,?|compare|also|but\s+see)\s+/i;
  const ZH_PREFIX = /^(?:引自|轉引自|參見|參閱|詳見|請見|如|例如|見)\s*/;
  const LEAD_WORDS = new Set(['As', 'In', 'According', 'While', 'Although', 'However', 'Similarly', 'Thus', 'The', 'This',
    'These', 'Moreover', 'Furthermore', 'Recently', 'For', 'But', 'And', 'Yet', 'Then', 'Also', 'Both', 'Previous', 'Early',
    'Following', 'Unlike', 'Like', 'Whereas', 'When', 'Since', 'Because', 'Indeed', 'Notably', 'Here', 'There', 'Later',
    'Finally', 'First', 'Second', 'Third', 'Likewise', 'Nevertheless', 'Additionally', 'Specifically']);

  const escRe = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const hasHan = s => /\p{Script=Han}/u.test(s || '');

  function normSurname(name) {
    let s = tu.stripDiacritics(String(name || '')).replace(/['’]s$/i, '').replace(/[.,;:]+$/g, '').trim();
    const words = s.split(/\s+/).filter(Boolean);
    return (words[words.length - 1] || '').toLowerCase();
  }

  /** 解析作者字串（文內引註用） */
  function parseAuthors(raw, lang) {
    let s = String(raw || '').trim();
    if (lang === 'zh' || (hasHan(s) && !/[A-Za-z]{2,}/.test(s))) {
      const etAl = /(等人|等)\s*$/.test(s);
      s = s.replace(/(等人|等)\s*$/, '');
      const names = s.split(/\s*[、與和及,，]\s*/).map(x => x.trim()).filter(Boolean);
      return { lang: 'zh', names, etAl, connector: /[與和及]/.test(raw) ? '與' : (/[、]/.test(raw) ? '、' : '') };
    }
    const etAl = /\bet\.?\s*al\b\.?/i.test(s);
    s = s.replace(/,?\s*\bet\.?\s*al\b\.?/i, '');
    const connector = /&/.test(s) ? '&' : (/\band\b/i.test(s) ? 'and' : '');
    const names = s.split(/\s*(?:,\s*&|,\s*and\b|&|\band\b|,)\s*/i).map(x => x.trim()).filter(Boolean);
    return { lang: 'en', names, etAl, connector };
  }

  function validAuthorText(a, lang) {
    if (!a) return false;
    if (a.length > 160) return false;
    if (/[=<>%＝＜＞]/.test(a)) return false;
    if (lang === 'zh') {
      if (!hasHan(a)) return /^[\p{Lu}]/u.test(a) && !/\d/.test(a);
      if (/(年|月|日|民國|西元|共|約|第)$/.test(a)) return false;
      return true;
    }
    if (/\d/.test(a)) return false;
    return /^[\p{Lu}]/u.test(a);
  }

  function makeCite(base, authorRaw, yearMatch, lang) {
    const year = yearMatch.year;
    const pa = parseAuthors(authorRaw, lang);
    const first = pa.names[0] || '';
    return Object.assign({}, base, {
      lang: pa.lang,
      authorRaw: authorRaw,
      authors: pa.names,
      first,
      firstNorm: pa.lang === 'zh' ? first : normSurname(first),
      etAl: pa.etAl,
      connector: pa.connector,
      year,
      yearBase: yearMatch.base,
      suffix: yearMatch.suffix,
      noDate: yearMatch.noDate,
    });
  }

  function yearsIn(s) {
    const out = [];
    RE_YEAR_G.lastIndex = 0;
    let m;
    while ((m = RE_YEAR_G.exec(s))) {
      if (m[1]) out.push({ index: m.index, end: m.index + m[0].length, year: m[1] + (m[2] || ''), base: m[1], suffix: m[2] || '', noDate: false });
      else out.push({ index: m.index, end: m.index + m[0].length, year: (m[3] || m[4] || m[5]), base: '', suffix: '', noDate: true });
    }
    return out;
  }

  /** 偵測段落中的文內引註。footnotes: Map(id → 註腳文字) */
  function detectCitations(text, footnotes) {
    const cites = [];
    let m;
    // 1) Word 註腳／尾註標記
    const reFn = /\[(註|尾註)(\d+)\]/g;
    while ((m = reFn.exec(text))) {
      const id = m[2];
      const fnText = footnotes ? (footnotes.get(m[1] === '註' ? id : 'e' + id) || '') : '';
      cites.push({ kind: 'footnote', start: m.index, end: m.index + m[0].length, groupStart: m.index, groupEnd: m.index + m[0].length,
        text: m[0], fnId: id, fnText, lang: hasHan(fnText) ? 'zh' : 'en' });
    }
    // 2) 數字型引註 [1]、[2, 3]、[4–6]
    const reNum = /\[(\d{1,3}(?:\s*[-–,，]\s*\d{1,3})*)\]/g;
    while ((m = reNum.exec(text))) {
      cites.push({ kind: 'numeric', start: m.index, end: m.index + m[0].length, groupStart: m.index, groupEnd: m.index + m[0].length,
        text: m[0], numbers: m[1] });
    }
    // 3) 括號
    const reParen = /[（(]([^（）()]{1,320})[）)]/g;
    while ((m = reParen.exec(text))) {
      const inner = m[1];
      const gs = m.index, ge = m.index + m[0].length;
      const base = { start: gs, end: ge, groupStart: gs, groupEnd: ge, text: m[0] };
      if (RE_PERSONAL.test(inner)) {
        const ys = yearsIn(inner);
        const authorRaw = inner.split(/[,，]/)[0].trim();
        cites.push(Object.assign({}, base, { kind: 'personal', authorRaw, authors: [authorRaw], first: authorRaw,
          firstNorm: hasHan(authorRaw) ? authorRaw : normSurname(authorRaw), year: ys[0] ? ys[0].year : '', yearBase: ys[0] ? ys[0].base : '',
          lang: hasHan(inner) ? 'zh' : 'en' }));
        continue;
      }
      if (RE_LOCATOR_ONLY.test(inner)) {
        cites.push(Object.assign({}, base, { kind: 'locator', locator: inner.trim() }));
        continue;
      }
      if (!yearsIn(inner).length) continue;
      const parts = inner.split(/\s*[;；]\s*/);
      const groupCites = [];
      let offset = 0;
      for (const part of parts) {
        const partStart = inner.indexOf(part, offset);
        offset = partStart + part.length;
        const ys = yearsIn(part);
        if (!ys.length) continue;
        let prevAuthor = null;
        let cursor = 0;
        for (let yi = 0; yi < ys.length; yi++) {
          const y = ys[yi];
          let a = part.slice(cursor, y.index);
          let secondary = false;
          a = a.replace(/^[\s,，、]+|[\s,，、]+$/g, '');
          for (let guard = 0; guard < 3; guard++) {
            const before = a;
            if (/^(as\s+cited\s+in|cited\s+in)\s+/i.test(a) || /^(引自|轉引自)/.test(a)) secondary = true;
            a = a.replace(EN_PREFIX, '').replace(ZH_PREFIX, '').trim();
            if (a === before) break;
          }
          // 年份後的頁碼等定位資訊
          const nextStart = yi + 1 < ys.length ? ys[yi + 1].index : part.length;
          const after = part.slice(y.end, nextStart);
          const loc = RE_LOCATOR.exec(after);
          const lang = hasHan(a) ? 'zh' : (hasHan(inner) && !/[A-Za-z]/.test(a) ? 'zh' : 'en');
          if (!a) {
            if (prevAuthor !== null) a = prevAuthor; // 同作者多個年份：(Harper, 2018, 2020)
          } else if (!validAuthorText(a, lang)) {
            cursor = y.end;
            continue;
          }
          const c = makeCite(Object.assign({}, base, { kind: a ? 'paren' : 'year-only', partStart: gs + 1 + partStart }), a, y, lang);
          c.locator = loc ? loc[1] : '';
          c.secondary = secondary;
          c.commaBeforeYear = /[,，]\s*$/.test(part.slice(cursor, y.index)) || !a;
          groupCites.push(c);
          prevAuthor = a;
          // 推進游標到定位資訊之後，避免頁碼被當成下一位作者
          cursor = y.end + (loc ? loc.index + loc[0].length : 0);
        }
      }
      if (!groupCites.length) continue;
      // 只有年份 → 敘述式引註（作者在括號前）
      if (groupCites.every(c => c.kind === 'year-only')) {
        const narr = narrativeAuthor(text, gs);
        for (const c of groupCites) {
          if (narr) {
            const nc = makeCite(Object.assign({}, base, { kind: 'narrative', start: narr.start, narrative: true, text: text.slice(narr.start, ge) }), narr.raw,
              { year: c.year, base: c.yearBase, suffix: c.suffix, noDate: c.noDate }, narr.lang);
            nc.locator = c.locator;
            nc.authorStart = narr.start;
            cites.push(nc);
          } else {
            cites.push(c);
          }
        }
        continue;
      }
      groupCites.forEach((c, i) => { c.groupIndex = i; c.groupSize = groupCites.length; });
      cites.push(...groupCites);
    }
    cites.sort((a, b) => a.start - b.start || a.groupStart - b.groupStart);
    return cites;
  }

  function narrativeAuthor(text, parenStart) {
    const before = text.slice(Math.max(0, parenStart - 90), parenStart);
    const offset = parenStart - before.length;
    let m = /([\p{Script=Han}]{1,10}(?:[、與和及][\p{Script=Han}]{1,6})*(?:等人|等)?)\s*$/u.exec(before);
    if (m) {
      // 中文姓名多為 2–4 字：第一位作者前若黏到其他文字（如「可參考陳雅婷」），只保留最後 3 字
      let raw = m[1];
      let start = offset + m.index;
      const firstSeg = raw.split(/[、與和及]/)[0].replace(/(等人|等)$/, '');
      if (firstSeg.length > 4) { const cut = firstSeg.length - 3; raw = raw.slice(cut); start += cut; }
      return { raw, start, lang: 'zh' };
    }
    m = /((?:[\p{Lu}][\p{L}'’\-]+)(?:\s+(?:[\p{Lu}][\p{L}'’\-]+|van|von|de|der|den|du|da|di|le|la|del))*(?:\s*,\s*[\p{Lu}][\p{L}'’\-]+(?:\s+[\p{Lu}][\p{L}'’\-]+)*)*(?:\s*,?\s*(?:and|&)\s+[\p{Lu}][\p{L}'’\-]+(?:\s+[\p{Lu}][\p{L}'’\-]+)*)?(?:\s+et\.?\s*al\.?)?)(?:['’]s)?\s*$/u.exec(before);
    if (m) {
      let raw = m[1];
      let start = offset + m.index;
      const firstWord = raw.split(/\s+/)[0];
      if (LEAD_WORDS.has(firstWord) && raw.split(/\s+/).length > 1) {
        const cut = raw.indexOf(' ') + 1;
        raw = raw.slice(cut);
        start += cut;
      } else if (LEAD_WORDS.has(firstWord)) {
        return null;
      }
      return { raw, start, lang: 'en' };
    }
    return null;
  }

  /* ---------------- 參考文獻條目 ---------------- */

  function parseReference(text) {
    const raw = String(text || '').trim();
    const lang = hasHan(raw.slice(0, 30)) ? 'zh' : 'en';
    const r = { raw, lang, authorsRaw: '', authors: [], first: '', firstNorm: '', year: '', yearBase: '', suffix: '',
      noDate: false, title: '', source: '', volume: '', issue: '', pages: '', articleNo: '', doi: '', doiRaw: '', url: '',
      publisher: '', type: 'unknown', personal: RE_PERSONAL.test(raw), yearIndex: -1 };
    const ym = /[（(]\s*((?:19|20)\d{2})([a-z])?(?:[,，][^)）]{0,40})?\s*[）)]|[（(]\s*(n\.\s?d\.|in press|印行中|付梓中)\s*[）)]/i.exec(raw);
    if (ym) {
      r.yearIndex = ym.index;
      r.authorsRaw = raw.slice(0, ym.index).trim().replace(/[.。,，\s]+$/, '');
      if (ym[1]) { r.yearBase = ym[1]; r.suffix = ym[2] || ''; r.year = ym[1] + r.suffix; } else { r.noDate = true; r.year = ym[3]; }
      const rest = raw.slice(ym.index + ym[0].length).replace(/^[\s.。,，]+/, '');
      if (lang === 'zh' && hasHan(rest.slice(0, 10))) {
        const t = /^([^。]+)。?(.*)$/.exec(rest);
        if (t) { r.title = t[1].replace(/^[〈《]|[〉》]$/g, '').trim(); r.source = t[2].trim(); }
      } else {
        const t = /^(.+?[.?!])(?:\s+|$)(.*)$/.exec(rest);
        if (t) { r.title = t[1].replace(/[.]$/, '').trim(); r.source = t[2].trim(); }
        else r.title = rest;
      }
    } else {
      r.authorsRaw = '';
    }
    // 作者
    if (r.authorsRaw) {
      if (lang === 'zh' && hasHan(r.authorsRaw)) {
        r.authors = r.authorsRaw.replace(/(等人|等)$/, '').split(/\s*[、，,與和及]\s*/).filter(Boolean);
        r.first = r.authors[0] || '';
        r.firstNorm = r.first;
      } else {
        // "Okafor, N., & Lindqvist, P." → ["Okafor, N.", "Lindqvist, P."]
        const parts = r.authorsRaw.split(/\s*(?:,\s*&|&|,\s*and\b|\band\b)\s*|(?<=\.)\s*,\s*(?=[\p{Lu}][\p{L}'’\-]+(?:\s+[\p{Lu}][\p{L}'’\-]+)*\s*,)/u)
          .map(x => x.trim()).filter(Boolean);
        r.authors = parts;
        const firstSurname = (parts[0] || '').split(',')[0].trim();
        r.first = firstSurname;
        r.firstNorm = normSurname(firstSurname);
        r.authorAmpersand = /&/.test(r.authorsRaw);
        r.authorAnd = /,?\s+and\s+/i.test(r.authorsRaw);
      }
    }
    // DOI 與網址
    const dm = /(?:https?:\/\/(?:dx\.)?doi\.org\/|\bdoi:\s*|\bDOI\s*:?\s*)(10\.\d{4,9}\/[^\s，。；;]+)/i.exec(raw) || /\b(10\.\d{4,9}\/[^\s，。；;]+)/.exec(raw);
    if (dm) {
      r.doi = dm[1].replace(/[.,)）]+$/, '');
      r.doiRaw = dm[0].replace(/[.,)）]+$/, '');
    }
    const um = /https?:\/\/[^\s，。；;]+/i.exec(raw);
    if (um && !/doi\.org/i.test(um[0])) r.url = um[0].replace(/[.,)）]+$/, '');
    // 卷期頁
    const vm = /(?:,|，)\s*(\d{1,4})\s*\(\s*(\d{1,4}(?:\s*[–\-]\s*\d{1,4})?)\s*\)\s*(?:,|，)\s*((?:[A-Za-z]?\d+)(?:\s*[–\-—~]\s*[A-Za-z]?\d+)?)/.exec(raw);
    if (vm) { r.volume = vm[1]; r.issue = vm[2]; r.pages = vm[3]; }
    else {
      const vm2 = /(?:,|，)\s*(\d{1,4})\s*(?:,|，)\s*((?:[A-Za-z]?\d+)\s*[–\-—~]\s*(?:[A-Za-z]?\d+))/.exec(raw);
      if (vm2) { r.volume = vm2[1]; r.pages = vm2[2]; }
    }
    const an = /\bArticle\s+([A-Za-z]?\d+)/i.exec(raw);
    if (an) r.articleNo = an[1];
    // 類型
    if (/\[(?:Doctoral dissertation|Master['’]s thesis|Unpublished)|碩士論文|博士論文|學位論文/i.test(raw)) r.type = 'thesis';
    else if (/\bIn\s+[^.]{0,120}\((?:Eds?\.|編)\)|載於|收錄於|\(Eds?\.\)/i.test(raw)) r.type = 'chapter';
    else if (/\b(?:Report|Technical report|Working paper|Policy brief|White paper)\b|研究報告|報告書|成果報告/i.test(raw)) r.type = 'report';
    else if (r.volume || r.articleNo || /期刊|學報|Journal|Quarterly|Review\b/i.test(r.source)) r.type = 'journal';
    else if (r.url && !r.doi) r.type = 'website';
    else if (/(?:Press|Publishing|Publishers?|Books|Routledge|Springer|Wiley|Sage|Elsevier|Pearson|出版社|書局|出版|文化|圖書)/i.test(r.source || raw)) r.type = 'book';
    if (r.type === 'book' || r.type === 'report') {
      const pm = /([^.。]+?(?:Press|Publishing|Publishers?|Routledge|Springer|Wiley|Sage|Elsevier|Pearson|出版社|書局|出版|文化|圖書)[^.。]*)[.。]?\s*$/i.exec(r.source || '');
      if (pm) r.publisher = pm[1].trim();
    }
    return r;
  }

  /* ---------------- 來源對應鍵（作者＋年份） ---------------- */

  function keyFromParts(authorsRaw, year, basis, extra) {
    if (!year && !authorsRaw) return null;
    const lang = hasHan(authorsRaw) ? 'zh' : 'en';
    const pa = parseAuthors(authorsRaw, lang);
    const first = pa.names[0] || '';
    if (!first) return null;
    const ym = /((?:19|20)\d{2})([a-z])?/.exec(year || '');
    const key = {
      lang, authors: pa.names, first, firstNorm: lang === 'zh' ? first : normSurname(first),
      year: ym ? ym[1] + (ym[2] || '') : '', yearBase: ym ? ym[1] : '', suffix: ym && ym[2] ? ym[2] : '',
      basis,
    };
    key.display = formatKey(key);
    return Object.assign(key, extra || {});
  }

  function formatKey(k) {
    if (!k) return '';
    const n = k.authors.length;
    if (k.lang === 'zh') {
      const names = n >= 3 ? k.authors[0] + '等' : k.authors.join('、');
      return names + '，' + (k.year || '年份未知');
    }
    const sn = k.authors.map(a => a.split(',')[0].trim());
    const names = n >= 3 ? sn[0] + ' et al.' : (n === 2 ? sn[0] + ' & ' + sn[1] : sn[0]);
    return names + ', ' + (k.year || 'n.d.');
  }

  /** 使用者手動輸入：「林志明，2019」「Harper 2018」「Okafor & Lindqvist, 2020」 */
  function keyFromInput(str) {
    const s = String(str || '').trim();
    if (!s) return null;
    const ym = /((?:19|20)\d{2}[a-z]?)/.exec(s);
    const authors = (ym ? s.slice(0, ym.index) + ' ' + s.slice(ym.index + ym[0].length) : s)
      .replace(/[（）()]/g, ' ').replace(/[,，\s]+$/g, '').replace(/^[,，\s]+/g, '').trim();
    return keyFromParts(authors, ym ? ym[1] : '', 'manual');
  }

  /** 由檔名推測：Harper_2018_xxx.pdf、林志明_2019_標題.pdf、Okafor_Lindqvist_2020.txt */
  function keyFromFilename(name) {
    const base = String(name || '').replace(/\.[^.]+$/, '');
    const ym = /(?:^|[^\d])((?:19|20)\d{2})([a-z])?(?!\d)/.exec(base);
    if (!ym) return null;
    const before = base.slice(0, ym.index + (ym[0].length - ym[1].length - (ym[2] ? 1 : 0)));
    const zh = before.match(/[\p{Script=Han}]{2,4}/gu);
    if (zh && zh.length && hasHan(before) && !/[A-Za-z]{3,}/.test(before)) {
      return keyFromParts(zh.slice(0, 6).join('、'), ym[1] + (ym[2] || ''), 'filename');
    }
    const words = before.split(/[\s_\-.,&()（）]+/).filter(w => /^[\p{Lu}][\p{L}'’]+$/u.test(w) && !/^(and|et|al)$/i.test(w));
    if (!words.length) return null;
    const etAl = /et[\s_.-]*al/i.test(before);
    return keyFromParts(words.slice(0, 6).join(', ') + (etAl ? ' et al.' : ''), ym[1] + (ym[2] || ''), 'filename');
  }

  /** 用草稿參考文獻的標題比對來源首頁文字；找到就採用該條目的作者與年份。 */
  function keyFromReferences(sourceHeadText, refEntries) {
    if (!refEntries || !refEntries.length) return null;
    const head = tu.normKey(sourceHeadText);
    let best = null;
    refEntries.forEach((e, i) => {
      if (!e.title || !e.year) return;
      const t = tu.normKey(e.title);
      if (t.length < 8) return;
      const probe = t.slice(0, Math.min(t.length, 36));
      const pos = head.indexOf(probe);
      // 標題通常在首頁最上方：優先採用出現位置最前面的條目
      if (pos >= 0 && (!best || pos < best.pos || (pos === best.pos && probe.length > best.len))) best = { e, i, len: probe.length, pos };
    });
    if (!best) return null;
    const k = entryKey(best.e);
    return k ? Object.assign(k, { refIndex: best.i, refText: best.e.raw }) : null;
  }

  /** 參考文獻條目的作者與年份（與 keyFromReferences 相同的寫法） */
  function entryKey(e) {
    if (!e || !e.authors || !e.authors.length) return null;
    const authors = e.lang === 'zh' ? e.authors.join('、') : e.authors.map(a => a.split(',')[0].trim()).join(', ');
    return keyFromParts(authors, e.year, 'reference');
  }

  /** 來源全文對應到草稿參考文獻列表的第幾筆；找不到時回傳 -1 */
  function refIndexOf(key, entries) {
    if (!key || !entries || !entries.length) return -1;
    if (key.basis === 'reference' && typeof key.refIndex === 'number' && entries[key.refIndex]) return key.refIndex;
    for (let i = 0; i < entries.length; i++) {
      const k = entryKey(entries[i]);
      if (k && authorMatch(k, key) && yearMatch(k, key)) return i;
    }
    return -1;
  }

  /* ---------------- 自動分辨論文草稿與引用文獻全文 ---------------- */

  /** 文件開頭的文字（不含參考文獻區），用來比對草稿參考文獻的標題 */
  function headText(doc) {
    return (doc.paragraphs || []).filter(p => p.kind !== 'reference' && !p.refHeading).slice(0, 12).map(p => p.text).join('\n').slice(0, 3000);
  }

  const DRAFT_NAME_RE = /草稿|初稿|論文|draft|thesis|dissertation|manuscript/i;

  /**
   * 一起上傳的檔案中，哪一份最像論文草稿（高分在前）。
   * 草稿的參考文獻列表會對應到其他上傳的檔案，而其他檔案通常不會引用草稿；
   * 對應數相同時，再看檔名、是否有參考文獻列表與檔案格式。回傳 [{doc, cites, citedBy, score}]。
   */
  function rankDrafts(docs) {
    const usable = (docs || []).filter(d => d && d.status !== 'failed' && d.paragraphs && d.paragraphs.length);
    const heads = new Map(usable.map(d => [d, headText(d)]));
    const cites = new Map(usable.map(d => [d, []]));
    for (const a of usable) {
      if (!(a.refEntries || []).length) continue;
      for (const b of usable) if (a !== b && keyFromReferences(heads.get(b), a.refEntries)) cites.get(a).push(b);
    }
    return usable.map((d, order) => {
      const n = cites.get(d).length;
      const citedBy = usable.filter(o => cites.get(o).includes(d)).length;
      const name = DRAFT_NAME_RE.test(d.name || '') ? 1 : 0;
      const refs = (d.refEntries || []).length ? 1 : 0;
      const fmt = d.format === 'docx' ? 2 : (d.format === 'pdf' ? 0 : 1);
      return { doc: d, cites: n, citedBy, score: n * 100 - citedBy * 60 + name * 10 + refs * 4 + fmt, order };
    }).sort((x, y) => y.score - x.score || x.order - y.order);
  }

  /** 兩份文件是否像同一份論文的不同版本：參考文獻列表大多相同，或大部分內文段落一字不差 */
  function sameWork(a, b) {
    if (!a || !b || a === b) return false;
    if (a.textHash && a.textHash === b.textHash) return true;
    const share = (xs, ys) => {
      if (xs.length < 3 || ys.length < 3) return 0;
      const set = new Set(ys);
      return xs.filter(x => set.has(x)).length / Math.min(xs.length, ys.length);
    };
    const refs = d => (d.refEntries || []).map(e => tu.normKey(e.raw || '')).filter(x => x.length >= 12);
    if (share(refs(a), refs(b)) >= 0.6) return true;
    const body = d => (d.paragraphs || []).filter(p => p.kind === 'body').map(p => tu.normKey(p.text)).filter(x => x.length >= 20);
    return share(body(a), body(b)) >= 0.5;
  }

  /* ---------------- 比對 ---------------- */

  function authorMatch(cite, key) {
    if (!cite || !key) return false;
    if (key.lang === 'zh' || hasHan(key.first)) {
      const raw = cite.authorRaw || cite.first || '';
      if (raw.includes(key.first)) return true;
      return !!(cite.first && cite.first.length >= 2 && key.first.includes(cite.first));
    }
    if (cite.firstNorm && cite.firstNorm === key.firstNorm) return true;
    return false;
  }

  function yearMatch(cite, key) {
    if (!cite.yearBase || !key.yearBase) return false;
    if (cite.yearBase !== key.yearBase) return false;
    if (cite.suffix && key.suffix && cite.suffix !== key.suffix) return false;
    return true;
  }

  /** 'match' | 'author-only' | 'other' | 'unknown' */
  function citeMatchesKey(cite, key) {
    if (!key || !key.first) return 'unknown';
    if (cite.kind === 'numeric' || cite.kind === 'locator' || cite.kind === 'year-only') return 'unknown';
    if (cite.kind === 'footnote') {
      const t = cite.fnText || '';
      if (!t) return 'unknown';
      const hit = (key.lang === 'zh' || hasHan(key.first)) ? t.includes(key.first)
        : new RegExp('\\b' + escRe(tu.stripDiacritics(key.first)) + '\\b', 'i').test(tu.stripDiacritics(t));
      if (!hit) return 'other';
      if (key.yearBase && !t.includes(key.yearBase)) return 'author-only';
      return 'match';
    }
    const a = authorMatch(cite, key);
    const y = yearMatch(cite, key);
    if (a && y) return 'match';
    if (a) return 'author-only';
    return 'other';
  }

  function sentenceIndexAt(sents, pos) {
    for (let i = 0; i < sents.length; i++) if (pos >= sents[i].start && pos < sents[i].end) return i;
    for (let i = sents.length - 1; i >= 0; i--) if (sents[i].start <= pos) return i;
    return 0;
  }

  const REL_LABEL = { same: '同句', prev: '前一句', next: '後一句', para: '同段其他位置', prevPara: '前一段末句' };

  /**
   * 分析某段文字範圍附近的引註。para 需有 text、sentences、citations。
   * 回傳 { status, relation, nearby[], summary }
   */
  function analyzeContext(para, cStart, cEnd, key, opts) {
    opts = opts || {};
    const sents = para.sentences && para.sentences.length ? para.sentences : [{ start: 0, end: para.text.length }];
    const si0 = sentenceIndexAt(sents, cStart);
    const si1 = sentenceIndexAt(sents, Math.max(cStart, cEnd - 1));
    const list = [];
    for (const c of (para.citations || [])) {
      if (c.kind === 'locator') continue;
      const si = sentenceIndexAt(sents, c.start);
      let rel = 'para';
      if (si >= si0 && si <= si1) rel = 'same';
      else if (si === si0 - 1) rel = 'prev';
      else if (si === si1 + 1) rel = 'next';
      list.push({ cite: c, rel, res: citeMatchesKey(c, key), sentence: si + 1 });
    }
    if (opts.prevParaLast) for (const c of opts.prevParaLast) list.push({ cite: c, rel: 'prevPara', res: citeMatchesKey(c, key), sentence: 0 });
    const near = list.filter(x => x.rel !== 'para');
    const order = { same: 0, prev: 1, next: 2, prevPara: 3, para: 4 };
    const pick = arr => arr.slice().sort((a, b) => order[a.rel] - order[b.rel])[0];
    const matchedNear = near.filter(x => x.res === 'match');
    const authorOnlyNear = near.filter(x => x.res === 'author-only');
    const matchedFar = list.filter(x => x.rel === 'para' && x.res === 'match');
    const keyText = key ? '（' + key.display + '）' : '';
    let status, relation = '', summary;
    const show = x => x.cite.text + (x.cite.kind === 'footnote' && x.cite.fnText ? '：' + x.cite.fnText.slice(0, 60) : '');
    if (matchedNear.length) {
      const b = pick(matchedNear);
      status = 'matched'; relation = b.rel;
      summary = REL_LABEL[b.rel] + '已有對應引註：' + show(b);
    } else if (!key || !key.first) {
      const hasNumeric = near.some(x => x.cite.kind === 'numeric' || x.cite.kind === 'footnote');
      status = near.length ? 'unknown-cited' : 'unknown-none';
      summary = near.length
        ? '此來源尚未設定作者／年份，無法自動判斷是否對應；附近偵測到引註：' + near.map(show).join('、') + (hasNumeric ? '（數字或註腳型引註需人工對照）' : '')
        : '此來源尚未設定作者／年份；同句與前後句也未偵測到文內引註';
    } else if (authorOnlyNear.length) {
      const b = pick(authorOnlyNear);
      status = 'year-mismatch'; relation = b.rel;
      summary = REL_LABEL[b.rel] + '的引註作者相符但年份不同：' + show(b) + '；此來源設定為' + keyText;
    } else if (matchedFar.length) {
      const b = matchedFar[0];
      status = 'matched-far'; relation = 'para';
      summary = '同段第 ' + b.sentence + ' 句有對應引註：' + show(b) + '，但不在相似文字的同句或前後句，請確認引註涵蓋範圍';
    } else if (near.length) {
      status = 'mismatch';
      summary = '附近有引註 ' + near.map(show).join('、') + '，但與此來源' + keyText + '不符';
    } else {
      status = 'none';
      summary = '同句與前後句未偵測到文內引註' + (key ? '（此來源對應：' + key.display + '）' : '');
    }
    return { status, relation, nearby: near.map(x => ({ text: show(x), rel: x.rel, relLabel: REL_LABEL[x.rel], res: x.res })),
      all: list.map(x => ({ text: show(x), rel: x.rel, res: x.res })), summary };
  }

  /** 草稿文內引註 ↔ 參考文獻雙向核對 */
  function crossCheck(cites, entries) {
    const out = { missing: [], uncited: [], personalInRefs: [], yearMismatch: [], spelling: [], suffixIssues: [] };
    const used = new Set();
    const keyOf = e => keyFromParts(e.lang === 'zh' ? e.authors.join('、') : e.authors.map(a => a.split(',')[0].trim()).join(', '), e.year, 'reference');
    const ekeys = entries.map(e => (e.first && e.year ? keyOf(e) : null));
    const seen = new Map();
    for (const c of cites) {
      if (!['paren', 'narrative'].includes(c.kind) || !c.first || (!c.yearBase && !c.noDate)) continue;
      const id = (c.firstNorm || c.first) + '|' + c.year;
      let idx = -1;
      ekeys.forEach((k, i) => {
        if (!k || idx >= 0) return;
        if (c.noDate ? (entries[i].noDate && authorMatch(c, k)) : (authorMatch(c, k) && yearMatch(c, k))) idx = i;
      });
      if (idx >= 0) { used.add(idx); continue; }
      if (seen.has(id)) { seen.get(id).count++; continue; }
      const rec = { cite: c, count: 1, hint: '' };
      const sameAuthor = ekeys.map((k, i) => ({ k, i })).filter(x => x.k && authorMatch(c, x.k));
      if (sameAuthor.length) {
        rec.hint = '參考文獻有同作者不同年份：' + sameAuthor.map(x => entries[x.i].raw.slice(0, 60)).join('；');
        rec.kindOf = 'year';
        rec.candidates = sameAuthor.map(x => x.i);
        sameAuthor.forEach(x => used.add(x.i));
      } else if (c.lang === 'en' && c.firstNorm && c.firstNorm.length >= 4) {
        const near = ekeys.map((k, i) => ({ k, i })).filter(x => x.k && x.k.lang === 'en' && x.k.yearBase === c.yearBase
          && tu.levenshtein(x.k.firstNorm, c.firstNorm) <= 2);
        if (near.length) {
          rec.hint = '參考文獻有拼法相近的作者：' + near.map(x => entries[x.i].raw.slice(0, 60)).join('；') + '（請確認拼法）';
          rec.kindOf = 'spelling';
          rec.candidates = near.map(x => x.i);
          near.forEach(x => used.add(x.i));
        }
      } else if (c.lang === 'zh' && c.first) {
        const near = ekeys.map((k, i) => ({ k, i })).filter(x => x.k && x.k.lang === 'zh' && x.k.yearBase === c.yearBase
          && x.k.first.length === Math.min(3, x.k.first.length) && tu.levenshtein(x.k.first, (c.authorRaw || '').slice(-x.k.first.length)) === 1);
        if (near.length) {
          rec.hint = '參考文獻有姓名相近的作者：' + near.map(x => entries[x.i].raw.slice(0, 40)).join('；') + '（請確認是否為同一人）';
          rec.kindOf = 'spelling';
          near.forEach(x => used.add(x.i));
        }
      }
      seen.set(id, rec);
      out.missing.push(rec);
    }
    entries.forEach((e, i) => {
      if (e.personal) { out.personalInRefs.push({ entry: e, index: i }); return; }
      if (!used.has(i) && e.first) out.uncited.push({ entry: e, index: i });
    });
    // 同作者同年份需要 a/b
    const groups = new Map();
    entries.forEach((e, i) => {
      if (!e.first || !e.yearBase) return;
      const g = (e.firstNorm || e.first) + '|' + e.yearBase + '|' + e.authors.length;
      if (!groups.has(g)) groups.set(g, []);
      groups.get(g).push(i);
    });
    for (const [g, idxs] of groups) {
      if (idxs.length < 2) continue;
      if (idxs.some(i => !entries[i].suffix)) out.suffixIssues.push({ indexes: idxs, group: g });
    }
    return out;
  }

  const api = {
    detectCitations, parseAuthors, parseReference, keyFromInput, keyFromFilename, keyFromReferences, keyFromParts,
    formatKey, citeMatchesKey, analyzeContext, crossCheck, sentenceIndexAt, normSurname, authorMatch, yearMatch,
    entryKey, refIndexOf, headText, rankDrafts, sameWork,
    RE_LOCATOR, REL_LABEL,
  };
  TCC.citations = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

/* CSV 匯出：審閱清單（逐筆項目）與比對摘要（涵蓋範圍、排除項目、相似比例的計算方式）。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};

  const CAT_LABEL = { sim: '文字相似', quote: '直接引語', ref: '引註與參考文獻' };
  const PRIO_LABEL = { high: '高', mid: '中', low: '低' };

  function cell(v) {
    let s = v === null || v === undefined ? '' : String(v);
    // 避免試算表把內容當成公式執行
    if (/^[=+\-@\t\r]/.test(s)) s = "'" + s;
    if (/[",\r\n]/.test(s)) s = '"' + s.replace(/"/g, '""') + '"';
    return s;
  }
  function toCsv(rows) { return String.fromCharCode(0xFEFF) + rows.map(r => r.map(cell).join(',')).join('\r\n') + '\r\n'; }

  function hlText(text, segs) {
    return (segs || []).map(h => text.slice(h.s, h.e)).join(' … ');
  }

  function itemsCsv(results, reviews, docsById) {
    const head = ['編號', '項目類別', '處理狀態', '系統建議', '審閱註記', '相似類型', '優先度', '排序分數', '排序權重說明',
      '草稿章節', '草稿位置', '草稿段落原文', '草稿標示片段', '來源檔名', '來源位置', '來源段落原文', '來源標示片段',
      '最長連續重合', '重合字數或詞數', '相關句子涵蓋率', '引註偵測結果', '值得回查的原因'];
    const rows = [head];
    for (const it of results.items) {
      const rv = reviews.get(it.fingerprint) || {};
      const src = it.srcDocId ? docsById.get(it.srcDocId) : null;
      const sp = (it.sourceParas || []);
      const srcText = src ? sp.map(x => src.paragraphs[x.idx].text).join('\n') : '';
      const srcHl = src ? sp.map(x => hlText(src.paragraphs[x.idx].text, x.hl)).join(' … ') : '';
      const unit = it.lane === 'en' ? '詞' : '字';
      rows.push([
        it.id, CAT_LABEL[it.cat] || it.cat, rv.status || '未處理', it.suggestion || '', rv.note || '', it.typeLabel || '',
        PRIO_LABEL[it.priority] || '', it.weight ? it.weight.score : '',
        it.weight && it.weight.factors ? it.weight.factors.map(f => f.label + ' ×' + f.v.toFixed(2)).join('；') : '',
        it.chapter || '', it.draftLocation || '', it.draftText || '', hlText(it.draftText || '', it.draftHl),
        it.srcName || '', it.srcLocation || '', srcText, srcHl,
        it.metrics && it.metrics.longest ? it.metrics.longest + ' ' + unit : '',
        it.metrics && it.metrics.tiled ? it.metrics.tiled + ' ' + unit : '',
        it.metrics && it.metrics.coverage ? Math.round(it.metrics.coverage * 100) + '%' : '',
        it.citation ? it.citation.summary || '' : '', (it.reasons || []).join('；'),
      ]);
    }
    return toCsv(rows);
  }

  function settingsText(s) {
    const sens = TCC.matcher.SENS[s.sensitivity] || TCC.matcher.SENS.standard;
    return [
      '比對範圍：' + (s.scope === 'chapters' ? '指定章節' : '全文'),
      '排除參考文獻列表：' + (s.excludeRefs ? '是（草稿與來源）' : '否'),
      '排除已標示的直接引語：' + (s.excludeQuotes ? '是（仍納入引註檢查）' : '否'),
      '敏感度：' + sens.label + '（中文連續 ' + sens.zh.verb + ' 字、英文連續 ' + sens.en.verb + ' 詞視為逐字重合；局部改寫需涵蓋相關句子 ' + Math.round(sens.cov * 100) + '% 以上）',
      '常見用語降權：' + (s.lowWeightCommon ? '是' : '否') + '；方法章降權：' + (s.lowWeightMethods ? '是' : '否'),
      '固定術語：' + ((s.fixedTerms || []).join('、') || '（無）'),
    ];
  }

  function summaryCsv(results, docs) {
    const r = results.ratio, cov = results.coverage;
    const rows = [['區塊', '項目', '內容']];
    rows.push(['聲明', '用途', '相似結果只用於提示人工審閱，不可當作抄襲判定；比例只反映與「本次上傳的來源」之間的文字重合。']);
    rows.push(['比對資訊', '比對時間', new Date(results.createdAt).toLocaleString('zh-TW')]);
    for (const t of settingsText(results.settings)) rows.push(['比對設定', t.split('：')[0], t.split('：').slice(1).join('：')]);
    for (const f of cov.files) {
      rows.push(['檔案', (f.role === 'draft' ? '草稿：' : '來源：') + f.name,
        ['格式 ' + f.format.toUpperCase(), '狀態 ' + ({ ok: '擷取成功', partial: '部分擷取', failed: '擷取失敗' }[f.status] || f.status),
          f.pages ? f.pages + ' 頁' : '頁數不明', f.paragraphs + ' 段', (f.included ? '已納入比對' : '未納入比對'),
          f.key ? '對應引註：' + f.key : ''].filter(Boolean).join('；') + (f.warnings.length ? '｜警告：' + f.warnings.join('／') : '')]);
    }
    const ex = cov.excluded;
    rows.push(['排除項目', '參考文獻列表（草稿）', ex.refs.paras + ' 段，' + ex.refs.units + ' 個比對單位']);
    rows.push(['排除項目', '已標示的直接引語', ex.quotes.count + ' 處，' + ex.quotes.units + ' 個比對單位（仍列入引註檢查）']);
    rows.push(['排除項目', '未選取的章節', ex.chapters.paras + ' 段，' + ex.chapters.units + ' 個比對單位' + (ex.chapters.titles.length ? '：' + ex.chapters.titles.join('、') : '')]);
    rows.push(['排除項目', '章節標題與目錄', ex.headings + ' 個標題、' + ex.toc + ' 行目錄（不比對）']);
    rows.push(['相似比例', '分母', r.denominator + ' 個比對單位（納入比對的草稿內容；中文字每字 1 單位、英文詞與數字每詞 1 單位，不含標點、空白、文內引註與上列排除項目）']);
    rows.push(['相似比例', '分子', r.numerator + ' 個比對單位（被任一相似項目涵蓋的草稿文字；同一處文字同時對到多份來源只計算一次；已標示引語類項目不計入）']);
    rows.push(['相似比例', '整體相似比例', r.pct.toFixed(1) + '%']);
    rows.push(['相似比例', '其中逐字重合', r.breakdown.verbatim.pct.toFixed(1) + '%']);
    rows.push(['相似比例', '其中局部改寫', r.breakdown.paraphrase.pct.toFixed(1) + '%']);
    rows.push(['相似比例', '其中常見用語／固定術語', r.breakdown.common.pct.toFixed(1) + '%']);
    rows.push(['相似比例', '其中需保留文字（工具題項、正式名稱等）', r.breakdown.keep.pct.toFixed(1) + '%']);
    for (const ps of r.perSource) rows.push(['相似比例', '來源：' + ps.name, ps.pct.toFixed(1) + '%（' + ps.units + ' 單位；各來源分別計算，加總可能超過整體比例）']);
    rows.push(['相似比例', '說明', '排序權重（常見用語、方法章等）只影響清單排序，不影響相似比例。']);
    for (const w of results.warnings || []) rows.push(['提醒', '', w]);
    const counts = {};
    for (const it of results.items) counts[it.cat] = (counts[it.cat] || 0) + 1;
    rows.push(['項目數', '文字相似', counts.sim || 0]);
    rows.push(['項目數', '直接引語', counts.quote || 0]);
    rows.push(['項目數', '引註與參考文獻', counts.ref || 0]);
    return toCsv(rows);
  }

  function download(filename, text, mime) {
    const blob = new Blob([text], { type: mime || 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  function downloadBytes(filename, bytes, mime) {
    const blob = new Blob([bytes], { type: mime || 'application/octet-stream' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 1000);
  }

  const api = { itemsCsv, summaryCsv, toCsv, cell, download, downloadBytes, settingsText, CAT_LABEL, PRIO_LABEL };
  TCC.report = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

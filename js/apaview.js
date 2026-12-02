/* 「APA 格式」畫面：規範設定、問題清單（位置、原始寫法、建議修改、理由）、逐項處理、匯出 APA 修正版 DOCX 與變更紀錄，
 * 並分開顯示「本次比對相似率」與「尚待確認的 APA 問題」。 */
(function () {
  'use strict';
  const T = window.TCC;
  const tu = T.textutil, APA = T.apa, DF = T.diff, DW = T.docxwriter, R = T.report, RW = T.rewrite;
  const $ = (s, el) => (el || document).querySelector(s);
  const $$ = (s, el) => Array.from((el || document).querySelectorAll(s));
  const esc = tu.escapeHtml;
  const pct = v => (Number(v) || 0).toFixed(1) + '%';
  const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  let ctx = null;
  let running = false;

  function A() { return ctx.state.apa; }
  function newApa(rules) {
    return { rules: rules || APA.defaultRules(), status: new Map(), result: null, tab: 'all', filters: { status: '', mode: '', q: '' }, shown: 30, lastExport: null, rulesOpen: false };
  }
  function statusOf(it) { const s = A().status.get(it.fp); return s ? s.s : 'open'; }
  function setStatus(fp, s) {
    if (s === 'open') A().status.delete(fp); else A().status.set(fp, { s, at: Date.now() });
    ctx.persistSoon();
  }

  /* ---------- 檢查 ---------- */

  function workMap() { return ctx.state.work ? ctx.state.work.paras : new Map(); }
  function appliedCount() { let n = 0; for (const w of workMap().values()) if (w.status === 'applied') n++; return n; }

  function runCheck() {
    const st = ctx.state;
    if (!st.draft || st.draft.status === 'failed') { A().result = null; return; }
    const work = workMap();
    const doc = appliedCount() ? RW.workingDoc(st.draft, work) : st.draft;
    const w = st.work;
    const results = w && w.current && !w.stale ? w.current.results : st.results;
    A().result = APA.check(doc, { rules: A().rules, original: st.draft, work, results });
  }

  /* ---------- 摘要：兩個數字分開顯示 ---------- */

  function simBox() {
    const st = ctx.state;
    const res = st.results;
    if (!res) {
      return '<div class="apa-box"><span class="muted">本次比對相似率</span><span class="apa-num muted">—</span>' +
        '<p class="note">尚未比對。相似率需要加入引用文獻的全文並完成比對；APA 格式檢查只需要草稿。</p>' +
        '<button type="button" class="btn small" data-a="goto-settings">前往比對設定</button></div>';
    }
    const target = res.settings.target || 20;
    const w = st.work;
    const applied = appliedCount();
    let val = res.ratio.pct, label = '原稿比對結果', extra = '';
    if (w && w.current && !w.stale) { val = w.current.results.ratio.pct; label = '工作稿（以相同來源與設定重新計算，原稿 ' + pct(res.ratio.pct) + '）'; }
    else if (applied) {
      label = '原稿比對結果';
      extra = '<p class="warn-line">工作稿已套用 ' + applied + ' 段改寫，尚未重新計算。</p><button type="button" class="btn small primary" data-a="recompute">以相同設定重新計算</button>';
    }
    const over = val >= target;
    return '<div class="apa-box"><span class="muted">本次比對相似率</span><span class="apa-num ' + (over ? 'over' : 'under') + '">' + pct(val) + '</span>' +
      '<span class="target-chip ' + (over ? 'over' : 'under') + '">' + (over ? '達到或超過' : '低於') + ' ' + target + '% 目標</span>' +
      '<p class="note">' + esc(label) + '。只反映與本次上傳來源的重合，不是抄襲判定。</p>' + extra + '</div>';
  }

  function counts(issues) {
    const c = { open: 0, manual: 0, auto: 0, review: 0, queued: 0, skipped: 0, done: 0 };
    for (const it of issues) {
      const s = statusOf(it);
      c[s]++;
      if (s === 'open') c[it.mode]++;
    }
    return c;
  }

  function renderSummary() {
    const st = ctx.state;
    const r = A().result;
    const c = counts(r.issues);
    const autoOpen = r.issues.filter(it => it.mode === 'auto' && it.exportable && statusOf(it) === 'open').length;
    const reviewOpen = r.issues.filter(it => it.mode === 'review' && it.exportable && statusOf(it) === 'open').length;
    const autoAll = r.issues.filter(it => it.mode === 'auto').length;
    const queued = r.issues.filter(it => statusOf(it) === 'queued').length;
    const isDocx = st.draft.format === 'docx' && !!st.draft.docx;
    const applied = appliedCount();
    // 還沒有要寫進修正版的內容時，主要按鈕是「全部加入修正版」；有內容之後才換成「匯出」
    const hasChanges = queued > 0 || applied > 0;
    // 一鍵修正都處理完後，用一句話說明剩下的問題：系統能改但要你看過的，以及要你補資料的
    let autoNote = '';
    if (isDocx && !autoOpen) {
      autoNote = (autoAll ? '可一鍵修正的項目都已處理' : '這份檔案沒有可一鍵修正的項目') + '。';
      if (c.open) {
        const rv = '系統可以修正，但可能判斷錯誤，看過後可以一起加入';
        const mn = '需要你補資料或自行判斷（例如 DOI、頁碼、漏掉的文獻），系統不會代填';
        if (c.review && c.manual) autoNote += '剩下 ' + c.open + ' 項：' + c.review + ' 項' + rv + '；' + c.manual + ' 項' + mn + '。';
        else if (c.review) autoNote += '剩下 ' + c.open + ' 項' + rv + '。';
        else autoNote += '剩下 ' + c.open + ' 項都' + mn + '。';
        autoNote += '詳見下方清單。';
      }
      autoNote = '<p class="note">' + autoNote + '</p>';
    }
    const ex = A().lastExport;
    $('#apa-final').innerHTML =
      '<div class="apa-two">' + simBox() +
      '<div class="apa-box"><span class="muted">尚待確認的 APA 問題</span><span class="apa-num ' + (c.open ? 'over' : 'under') + '">' + c.open + '</span>' +
      '<p class="note">需人工確認 ' + c.manual + '・可一鍵修正但尚未決定 ' + c.auto + '・需確認後套用 ' + c.review + '</p>' +
      '<p class="note">已加入修正版 ' + c.queued + '・保留原樣 ' + c.skipped + '・已確認／已自行處理 ' + c.done + '</p></div></div>' +
      '<p class="note">兩個數字分開計算：APA 修正只調整引註、參考文獻、標題與版面，這些內容不計入相似率；相似率只會因為段落改寫而改變。' +
      '檢查對象：' + esc(st.draft.name) + (applied ? '（含「改寫與修訂」已套用的 ' + applied + ' 段）' : '') + '，原檔不會被修改。</p>' +
      '<div class="export-row">' +
      '<button type="button" class="btn small" data-a="recheck">重新檢查</button>' +
      (isDocx ? (autoOpen ? '<button type="button" class="btn small' + (hasChanges ? '' : ' primary') + '" data-a="queue-auto">全部加入修正版（可一鍵修正 ' + autoOpen + ' 項）</button>' : '') +
        (reviewOpen && !autoOpen ? '<button type="button" class="btn small" data-a="queue-review">需確認的 ' + reviewOpen + ' 項也加入</button>' : '') +
        '<button type="button" class="btn small' + (hasChanges ? ' primary' : '') + '" data-a="export-docx">匯出 APA 修正版 DOCX' + (queued ? '（' + queued + ' 項修正）' : '') + '</button>' +
        '<button type="button" class="btn small" data-a="export-log"' + (ex ? '' : ' disabled') + '>匯出變更紀錄 CSV</button>' : '') +
      '<button type="button" class="btn small" data-a="export-issues">匯出問題清單 CSV</button></div>' + autoNote +
      (isDocx ? '' : '<p class="warn-line">這份草稿不是 DOCX：只檢查文字內容，版面與 Word 格式無法檢查，也無法匯出修正版。請依各項的位置與建議在原檔修改，再標記為「已自行處理」。</p>') +
      (ex ? '<p class="note">上次匯出：' + esc(new Date(ex.at).toLocaleString('zh-TW')) + '，套用 ' + ex.ok + ' 項' + (ex.failed ? '、' + ex.failed + ' 項無法安全套用（已改回待處理）' : '') +
        (ex.recheck ? '。重新檢查修正版：仍有 ' + ex.recheck.total + ' 個問題（需人工確認 ' + ex.recheck.manual + '、需確認後套用 ' + ex.recheck.review + '、可一鍵修正 ' + ex.recheck.auto + '）' : '') + '。</p>' : '') +
      '<details class="apa-cov"><summary>檢查範圍與限制</summary><ul>' + r.coverage.map(x => '<li>' + esc(x) + '</li>').join('') +
      '<li>版面依據：' + (r.rules.basis === 'school' ? '校系規範（自訂）' : 'APA 7 學生論文') + '；引註與參考文獻一律依 APA 7。</li>' +
      '<li>文件語言判定為' + (r.lang === 'zh' ? '中文' : '英文') + '；英文標題格式只在英文論文中檢查。</li></ul></details>';
  }

  /* ---------- 規範設定 ---------- */

  function sel(name, cur, opts, dis) {
    return '<select data-r="' + name + '"' + (dis ? ' disabled' : '') + '>' + opts.map(([v, l]) => '<option value="' + v + '"' + (String(cur) === v ? ' selected' : '') + '>' + esc(l) + '</option>').join('') + '</select>';
  }
  function num(name, v, step, dis) { return '<input type="number" data-r="' + name + '" value="' + esc(String(v)) + '" step="' + (step || 0.01) + '" min="0"' + (dis ? ' disabled' : '') + '>'; }
  function lenField(name, spec, dis) { return num(name + '.value', spec.value, 0.01, dis) + sel(name + '.unit', spec.unit, [['cm', '公分'], ['char', '字元']], dis); }

  function renderRules() {
    const raw = A().rules;
    const r = APA.effectiveRules(raw);
    const school = raw.basis === 'school';
    const dis = !school;
    $('#apa-rules').open = A().rulesOpen;
    $('#apa-rules-body').innerHTML =
      '<div class="radio-row"><label class="choice"><input type="radio" name="apa-basis" value="apa"' + (school ? '' : ' checked') + '> APA 7 學生論文（預設）</label>' +
      '<label class="choice"><input type="radio" name="apa-basis" value="school"' + (school ? ' checked' : '') + '> 校系論文規範（自訂版面）</label></div>' +
      '<p class="note">校系規範與 APA 不同時（例如邊界、行距、頁碼位置、章節編號），文件版面以校系規範為準；引註與參考文獻一律依 APA 7 檢查。封面不檢查。</p>' +
      '<div class="rules-grid' + (dis ? ' off' : '') + '">' +
      '<label class="rf">邊界（公分）<span>上 ' + num('margins.top', r.margins.top, 0.01, dis) + ' 下 ' + num('margins.bottom', r.margins.bottom, 0.01, dis) + ' 左 ' + num('margins.left', r.margins.left, 0.01, dis) + ' 右 ' + num('margins.right', r.margins.right, 0.01, dis) + '</span></label>' +
      '<label class="rf">行距<span>' + num('lineSpacing', r.lineSpacing, 0.1, dis) + ' 倍</span></label>' +
      '<label class="rf">段落首行縮排<span>' + lenField('firstIndent', r.firstIndent, dis) + '</span></label>' +
      '<label class="rf">參考文獻凸排<span>' + lenField('hanging', r.hanging, dis) + '</span></label>' +
      '<label class="rf">區塊引文縮排<span>' + lenField('blockIndent', r.blockIndent, dis) + '</span></label>' +
      '<label class="rf">段落前後間距<span>' + num('paraSpacing', r.paraSpacing, 0.5, dis) + ' 點</span></label>' +
      '<label class="rf">內文對齊<span>' + sel('align', r.align, [['left', '靠左對齊'], ['both', '左右對齊'], ['any', '不檢查']], dis) + '</span></label>' +
      '<label class="rf">頁碼位置<span>' + sel('pageNumber', r.pageNumber, [['header-right', '頁首右側'], ['footer-center', '頁尾置中'], ['any', '不檢查']], dis) + '</span></label>' +
      '<label class="rf">英文標題與表圖標題格式<span>' + sel('headingFormat', r.headingFormat, [['apa', '依 APA 7（第 1–3 級）'], ['any', '依校系（不檢查）']], dis) + '</span></label>' +
      '<label class="rf">圖號與圖標題位置<span>' + sel('figureCaption', r.figureCaption, [['above', '圖的上方（APA 7）'], ['below', '圖的下方']], dis) + '</span></label>' +
      '</div><h4 class="rules-sub">參考文獻（兩種依據都適用）</h4><div class="rules-grid">' +
      '<label class="rf">中英文文獻<span>' + sel('refSeparate', r.refSeparate, [['zh-first', '中文在前、英文在後'], ['en-first', '英文在前、中文在後'], ['mixed', '不分列（只檢查同語言的順序）']]) + '</span></label>' +
      '<label class="rf">中文文獻排序<span>' + sel('zhSort', r.zhSort, [['stroke', '依姓名筆畫'], ['zhuyin', '依注音'], ['pinyin', '依漢語拼音'], ['none', '不檢查']]) + '</span></label>' +
      '<label class="rf">中文期刊名稱與書名<span>' + sel('zhEmphasis', r.zhEmphasis, [['none', '不檢查'], ['bold', '粗體'], ['italic', '斜體']]) + '</span></label></div>' +
      '<div class="export-row"><button type="button" class="btn small primary" data-a="rules-apply">套用並重新檢查</button>' +
      '<button type="button" class="btn small" data-a="rules-reset">恢復 APA 7 預設</button>' +
      '<button type="button" class="btn small" data-a="rules-export">匯出規範設定</button>' +
      '<label class="btn small">匯入規範設定<input type="file" accept=".json,application/json" data-a-file="rules-import" hidden></label></div>' +
      '<p class="note">規範設定可以匯出成檔案，和同學或指導教授共用。</p>';
  }

  function readRules() {
    const out = JSON.parse(JSON.stringify(A().rules));
    const basis = ($('input[name="apa-basis"]:checked') || {}).value || 'apa';
    out.basis = basis;
    for (const el of $$('#apa-rules-body [data-r]')) {
      const k = el.getAttribute('data-r');
      const v = el.type === 'number' ? Number(el.value) : el.value;
      if (el.disabled && basis !== 'school' && !['refSeparate', 'zhSort', 'zhEmphasis'].includes(k)) continue;
      const parts = k.split('.');
      if (parts.length === 2) { out[parts[0]] = Object.assign({}, out[parts[0]] || {}); out[parts[0]][parts[1]] = v; } else out[k] = v;
    }
    return out;
  }

  /* ---------- 問題清單 ---------- */

  function renderTabs() {
    const r = A().result;
    const open = it => statusOf(it) === 'open';
    const tabs = [['all', '全部']].concat(APA.CATS);
    $('#apa-tabs').innerHTML = tabs.map(([k, l]) => {
      const list = k === 'all' ? r.issues : r.issues.filter(x => x.cat === k);
      return '<button type="button" class="tab" role="tab" data-a="tab" data-tab="' + k + '" aria-selected="' + (A().tab === k) + '">' + l +
        '<span class="n" title="尚待確認／全部">' + list.filter(open).length + '／' + list.length + '</span></button>';
    }).join('');
  }

  function renderFilters() {
    const f = A().filters;
    const o = (vals, cur) => vals.map(([v, l]) => '<option value="' + v + '"' + (v === cur ? ' selected' : '') + '>' + l + '</option>').join('');
    $('#apa-filters').innerHTML =
      '<label>處理狀態<select data-af="status">' + o([['', '全部'], ['open', '待處理'], ['queued', '已加入修正版'], ['skipped', '保留原樣'], ['done', '已確認／已自行處理']], f.status) + '</select></label>' +
      '<label>處理方式<select data-af="mode">' + o([['', '全部'], ['auto', '可一鍵修正'], ['review', '需確認後套用'], ['manual', '需人工確認']], f.mode) + '</select></label>' +
      '<label class="search">搜尋<input type="search" data-af="q" value="' + esc(f.q) + '" placeholder="關鍵字"></label><span class="filter-count" id="apa-count"></span>';
  }

  function filtered() {
    const a = A();
    const q = a.filters.q.trim().toLowerCase();
    return a.result.issues.filter(it => {
      if (a.tab !== 'all' && it.cat !== a.tab) return false;
      if (a.filters.status && statusOf(it) !== a.filters.status) return false;
      if (a.filters.mode && it.mode !== a.filters.mode) return false;
      if (q && !((it.title + ' ' + (it.before || '') + ' ' + (it.after || '') + ' ' + (it.reason || '') + ' ' + (it.loc || '')).toLowerCase().includes(q))) return false;
      return true;
    });
  }

  function diffPair(before, after) {
    if (!after || /\n/.test(before + after) || before.length > 400 || after.length > 400) return [esc(before), esc(after)];
    const ops = DF.wordDiff(before, after);
    const side = which => ops.map(o => (o.t === 'eq' ? esc(o.s) : (o.t === which ? '<' + (which === 'del' ? 'del' : 'ins') + '>' + esc(o.s) + '</' + (which === 'del' ? 'del' : 'ins') + '>' : ''))).join('');
    return [side('del'), side('ins')];
  }

  const MODE_CLASS = { auto: 'm-auto', review: 'm-review', manual: 'm-manual' };
  const ST_LABEL = APA.STATUS_LABEL;

  function issueCard(it) {
    const s = statusOf(it);
    // 只有實際的文字修改才標出刪除與新增；格式或說明性的建議直接顯示
    const textual = !!(it.fix && (it.fix.paras || []).some(x => x.edits && x.edits.length)) || /case$/.test(it.code);
    const [b, a] = textual ? diffPair(it.before || '', it.after || '') : [esc(it.before || ''), esc(it.after || '')];
    const exportable = it.exportable;
    const btn = (st, label, dis) => '<button type="button" class="sbtn" aria-pressed="' + (s === st) + '" data-a="status" data-fp="' + esc(it.fp) + '" data-s="' + st + '"' + (dis ? ' disabled' : '') + '>' + label + '</button>';
    let actions = '';
    if (exportable) actions += btn('queued', it.mode === 'review' ? '確認並加入修正版' : '加入修正版');
    actions += btn('done', exportable ? '已自行處理' : '我已確認／已處理') + btn('skipped', '保留原樣');
    if (s !== 'open') actions += '<button type="button" class="linklike" data-a="status" data-fp="' + esc(it.fp) + '" data-s="open">改回待處理</button>';
    const ctxHtml = it.paraText ? '<details class="apa-ctx"><summary>段落全文</summary><div class="para-text">' + ctx.marked(it.paraText, (it.hl || []).map(h => ({ s: h.s, e: h.e, kind: 'verb' }))) + '</div></details>' : '';
    return '<article class="item apa-item' + (s !== 'open' ? ' done' : '') + '" data-fp="' + esc(it.fp) + '">' +
      '<header class="item-head"><span class="item-id">' + esc(it.id) + '</span><span class="badge">' + esc(APA.CAT_LABEL[it.cat]) + '</span>' +
      '<strong class="apa-title">' + esc(it.title) + '</strong><span class="badge ' + MODE_CLASS[it.mode] + '">' + esc(APA.MODE_LABEL[it.mode]) + '</span>' +
      (it.level === 'info' ? '<span class="badge">提醒</span>' : '') +
      '<span class="item-status' + (s === 'open' ? ' s-todo' : '') + '">' + ST_LABEL[s] + '</span></header>' +
      '<div class="apa-main"><p class="loc">' + esc(it.loc || '整份文件') + (it.count ? '' : '') + '</p>' +
      (it.before || it.after ? '<div class="apa-change"><div><h5>原始寫法</h5><div class="apa-snip">' + (b || '<span class="muted">—</span>') + '</div></div>' +
        '<div><h5>' + (it.fix ? '建議修改' : '建議') + '</h5><div class="apa-snip">' + (it.after ? a : '<span class="muted">' + (it.pending && it.pending.length ? '待確認（請依原始文獻補上，系統不代填）' : '請人工確認') + '</span>') + '</div></div></div>' : '') +
      (it.pending && it.pending.length ? '<p class="pending">待確認：' + it.pending.map(x => '<span class="chip">' + esc(x) + '</span>').join('') + '</p>' : '') +
      '<p class="apa-reason">' + esc(it.reason || '') + '</p>' + ctxHtml +
      (it.fix && !exportable ? '<p class="note">這份草稿不是 DOCX，無法自動套用；請在原檔修改後標為「已自行處理」。</p>' : '') +
      '<div class="status-btns">' + actions + '</div></div></article>';
  }

  function renderList() {
    const list = filtered();
    const a = A();
    $('#apa-count').textContent = '共 ' + list.length + ' 項';
    $('#apa-list').innerHTML = list.length ? list.slice(0, a.shown).map(issueCard).join('') : '<div class="card empty">' + (a.result.issues.length ? '沒有符合篩選條件的項目。' : '沒有發現 APA 格式問題。') + '</div>';
    $('#apa-more').hidden = list.length <= a.shown;
  }

  function render(opts) {
    const st = ctx.state;
    const ready = !!(st.draft && st.draft.status !== 'failed');
    $('#apa-empty').hidden = ready;
    $('#apa-body').hidden = !ready;
    if (!ready) return;
    if (!opts || !opts.keep || !A().result) {
      try { runCheck(); } catch (e) { console.error(e); ctx.toast('APA 檢查發生錯誤：' + e.message); return; }
    }
    if (!A().result) return;
    renderSummary();
    renderRules();
    renderTabs();
    renderFilters();
    renderList();
  }

  function refresh() { renderSummary(); renderTabs(); renderList(); }

  /* ---------- 匯出 ---------- */

  function baseName() { return ctx.state.draft.name.replace(/\.[^.]+$/, ''); }

  async function exportDocx() {
    const st = ctx.state;
    const draft = st.draft;
    if (draft.format !== 'docx' || !draft.docx) { ctx.toast('只有 DOCX 草稿可以匯出修正版。'); return; }
    runCheck();
    const r = A().result;
    const queued = r.issues.filter(it => statusOf(it) === 'queued' && it.fix && it.exportable);
    if (!queued.length && !appliedCount()) {
      if (!(await ctx.confirmBox('目前沒有加入修正版的項目，也沒有已套用的段落改寫。仍要匯出一份與原檔內容相同的 DOCX 嗎？', '仍要匯出'))) return;
    }
    const btn = $('[data-a="export-docx"]');
    if (btn) { btn.disabled = true; btn.textContent = '匯出中…'; }
    try {
      const notes = st.work && st.work.exportNotes && T.workspace && T.workspace.notesMap ? T.workspace.notesMap() : null;
      const out = await DW.exportDocx(draft, workMap(), { fixes: queued.map(it => ({ id: it.id, fix: it.fix })), notes });
      const at = Date.now();
      const applied = queued.map(it => { const o = out.outcome.get(it.id) || { ok: false, reason: '未處理' }; return { issue: it, ok: o.ok, reason: o.reason, at }; });
      for (const x of applied) if (!x.ok) setStatus(x.issue.fp, 'open');
      const name = baseName() + '_APA修正版.docx';
      R.downloadBytes(name, out.bytes, DOCX_MIME);
      const ex = { at, applied, ok: applied.filter(x => x.ok).length, failed: applied.filter(x => !x.ok).length, changed: out.changed, recheck: null };
      try {
        const d2 = await T.extract.extractFile({ name, arrayBuffer: async () => out.bytes.buffer.slice(out.bytes.byteOffset, out.bytes.byteOffset + out.bytes.length) }, 'draft');
        const r2 = APA.check(d2, { rules: A().rules });
        ex.recheck = { total: r2.issues.length, manual: r2.issues.filter(x => x.mode === 'manual').length, review: r2.issues.filter(x => x.mode === 'review').length, auto: r2.issues.filter(x => x.mode === 'auto').length };
      } catch (e) { console.warn(e); }
      A().lastExport = ex;
      ctx.toast('已匯出「' + name + '」：套用 ' + ex.ok + ' 項 APA 修正' + (out.changed ? '、' + out.changed + ' 段改寫' : '') + (ex.failed ? '；' + ex.failed + ' 項無法安全套用，已改回待處理' : '') + '。原檔沒有被修改。', 6500);
    } catch (e) {
      console.error(e);
      ctx.toast('匯出失敗：' + e.message);
    } finally {
      render({ keep: true });
    }
  }

  function exportLog() {
    const ex = A().lastExport;
    if (!ex) { ctx.toast('請先匯出 APA 修正版。'); return; }
    const rewrites = ctx.state.work ? ctx.state.work.log : [];
    R.download(baseName() + '_APA變更紀錄.csv', APA.changeLogCsv(ex.applied, rewrites));
  }

  function exportIssues() {
    R.download(baseName() + '_APA問題清單.csv', APA.issuesCsv(A().result.issues, statusOf));
  }

  /* ---------- 事件 ---------- */

  async function onClick(e) {
    const el = e.target.closest('[data-a]');
    if (!el) return;
    const act = el.getAttribute('data-a');
    const a = A();
    switch (act) {
      case 'tab': a.tab = el.getAttribute('data-tab'); a.shown = 30; renderTabs(); renderList(); break;
      case 'status': {
        const fp = el.getAttribute('data-fp');
        const s = el.getAttribute('data-s');
        setStatus(fp, statusOf({ fp }) === s ? 'open' : s);
        refresh();
        break;
      }
      case 'queue-auto': {
        let n = 0;
        for (const it of a.result.issues) if (it.mode === 'auto' && it.exportable && statusOf(it) === 'open') { setStatus(it.fp, 'queued'); n++; }
        ctx.toast('已把 ' + n + ' 項可一鍵修正加入修正版。按「匯出 APA 修正版 DOCX」時才會寫進新檔，原檔不變。');
        refresh();
        break;
      }
      case 'queue-review': {
        const list = a.result.issues.filter(it => it.mode === 'review' && it.exportable && statusOf(it) === 'open');
        if (!list.length) break;
        const groups = new Map();
        for (const it of list) groups.set(it.title, (groups.get(it.title) || 0) + 1);
        const lines = [...groups].map(([t, n]) => '・' + t + (n > 1 ? '（' + n + ' 項）' : ''));
        const ok = await ctx.confirmBox('這 ' + list.length + ' 項系統可以修正，但可能判斷錯誤：\n' + lines.join('\n') +
          '\n\n建議先在下方清單看過每一項的「建議修改」。加入後，匯出時會一起寫進修正版；原檔不會被修改，每一項修改都會列在變更紀錄 CSV。', '全部加入', '先逐項看');
        if (!ok) break;
        for (const it of list) setStatus(it.fp, 'queued');
        ctx.toast('已把 ' + list.length + ' 項需確認的修正加入修正版。匯出後請在 Word 中看一下這些地方。');
        refresh();
        break;
      }
      case 'recheck': render(); ctx.toast('已重新檢查。'); break;
      case 'export-docx': exportDocx(); break;
      case 'export-log': exportLog(); break;
      case 'export-issues': exportIssues(); break;
      case 'more': a.shown += 30; renderList(); break;
      case 'goto-settings': ctx.goto('settings'); break;
      case 'recompute':
        if (T.workspace && T.workspace.recompute) { el.disabled = true; el.textContent = '計算中…'; await T.workspace.recompute(); render(); }
        break;
      case 'rules-apply': a.rules = readRules(); a.rulesOpen = true; ctx.persistSoon(); render(); ctx.toast('已套用規範並重新檢查。'); break;
      case 'rules-reset': a.rules = APA.defaultRules(); a.rulesOpen = true; ctx.persistSoon(); render(); break;
      case 'rules-export': {
        const r = APA.effectiveRules(readRules());
        R.download('論文格式規範設定.json', JSON.stringify(Object.assign({ app: 'thesis-check', kind: 'apa-rules', v: 1 }, r), null, 2), 'application/json;charset=utf-8');
        break;
      }
      default: break;
    }
  }

  function onChange(e) {
    const el = e.target;
    if (el.name === 'apa-basis') {
      const school = el.value === 'school';
      for (const x of $$('#apa-rules-body .rules-grid')[0].querySelectorAll('[data-r]')) x.disabled = !school;
      $$('#apa-rules-body .rules-grid')[0].classList.toggle('off', !school);
      return;
    }
    if (el.getAttribute && el.getAttribute('data-a-file') === 'rules-import') {
      const f = el.files && el.files[0];
      if (!f) return;
      f.text().then(txt => {
        const data = JSON.parse(txt);
        if (!data || typeof data !== 'object') throw new Error('格式不正確');
        A().rules = APA.effectiveRules(data);
        A().rulesOpen = true;
        ctx.persistSoon();
        render();
        ctx.toast('已匯入規範設定並重新檢查。');
      }).catch(err => ctx.toast('無法匯入規範設定：' + err.message));
      el.value = '';
      return;
    }
    const k = el.getAttribute && el.getAttribute('data-af');
    if (k && k !== 'q') { A().filters[k] = el.value; A().shown = 30; renderList(); }
  }

  let qTimer = null;
  function onInput(e) {
    const el = e.target;
    if (el.getAttribute && el.getAttribute('data-af') === 'q') {
      clearTimeout(qTimer);
      qTimer = setTimeout(() => { A().filters.q = el.value; A().shown = 30; renderList(); }, 220);
    }
  }

  function init(c) {
    ctx = c;
    if (!ctx.state.apa) ctx.state.apa = newApa();
    const view = $('#view-apa');
    view.addEventListener('click', onClick);
    view.addEventListener('change', onChange);
    view.addEventListener('input', onInput);
    $('#apa-rules').addEventListener('toggle', () => { A().rulesOpen = $('#apa-rules').open; });
  }

  function reset() { ctx.state.apa = newApa(); }
  /** 換了草稿：規範保留，處理狀態與結果清除 */
  function draftChanged() { ctx.state.apa = newApa(A().rules); }
  function serialize() { const a = A(); return { rules: a.rules, status: [...a.status.entries()], tab: a.tab }; }
  function restoreFrom(data) {
    const a = newApa(data && data.rules ? data.rules : null);
    if (data) { a.status = new Map(data.status || []); a.tab = data.tab || 'all'; }
    ctx.state.apa = a;
  }
  function pendingCount() {
    if (!ctx.state.draft || ctx.state.draft.status === 'failed') return null;
    try { if (!A().result) runCheck(); } catch (e) { return null; }
    return A().result ? A().result.issues.filter(it => statusOf(it) === 'open').length : null;
  }

  window.TCC.apaview = { init, render, reset, draftChanged, serialize, restoreFrom, pendingCount, runCheck };
  if (window.TCC_APP && window.TCC_APP.ctx) init(window.TCC_APP.ctx);
})();

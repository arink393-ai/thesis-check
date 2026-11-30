/* 「改寫與修訂」畫面：相似率門檻、段落改寫（原段落／相似來源／改寫建議並排）、工作稿與重算、作者先寫。 */
(function () {
  'use strict';
  const T = window.TCC;
  const tu = T.textutil, M = T.matcher, RW = T.rewrite, DF = T.diff, AI = T.ai, DW = T.docxwriter, R = T.report;
  const $ = (s, el) => (el || document).querySelector(s);
  const $$ = (s, el) => Array.from((el || document).querySelectorAll(s));
  const esc = tu.escapeHtml;
  const pct = v => (Number(v) || 0).toFixed(1) + '%';

  let ctx = null;          // 由 app.js 提供：state、docsById、toast、confirmBox、goto、persistSoon、marked
  const editors = new Map(); // 段落索引 → 編輯器暫存
  const unitEditors = new Map();
  let recomputing = false;

  function W() { return ctx.state.work; }
  function baseline() { return ctx.state.results; }
  function active() { const w = W(); return w.current ? w.current.results : baseline(); }
  function activeDoc() { const w = W(); return w.current ? w.current.doc : ctx.state.draft; }
  function settingsLocked() { return baseline().settings; }

  function newWork() {
    return { paras: new Map(), log: [], current: null, stale: false, units: [], exportNotes: false, consent: false, sub: 'rewrite', open: new Set(), extra: new Set() };
  }

  function sourcesUsed() {
    const ids = new Set(baseline().sourceIds || []);
    return ctx.state.sources.filter(s => ids.has(s.id) && s.status !== 'failed' && !s.dupOfDraft);
  }

  function workTextOf(idx) {
    const w = W().paras.get(idx);
    return w && w.status === 'applied' ? w.text : ctx.state.draft.paragraphs[idx].text;
  }

  function clip(s, n) { return s.length > n ? s.slice(0, n) + '…' : s; }

  /* ---------- 狀態列 ---------- */

  function renderStatus() {
    const res = baseline();
    const w = W();
    const target = res.settings.target || 20;
    const applied = [...w.paras.values()].filter(x => x.status === 'applied').length;
    const skipped = [...w.paras.values()].filter(x => x.status === 'skipped').length;
    const cur = w.current;
    const curPct = cur ? cur.results.ratio.pct : null;
    const sens = M.SENS[res.settings.sensitivity] || M.SENS.standard;
    const lockText = '比對設定已鎖定為基準設定（' + sens.label + '；' + (res.settings.excludeRefs ? '排除參考文獻' : '不排除參考文獻') + '；' +
      (res.settings.excludeQuotes ? '排除已標示引語' : '不排除引語') + (res.settings.scope === 'chapters' ? '；指定章節' : '；全文') + '），重算時使用相同的來源與排除規則。';
    let after = '<span class="muted">工作稿尚未重算</span>';
    if (cur) {
      const over = curPct >= target;
      after = '<span class="ratio-num small ' + (over ? 'over' : 'under') + '">' + pct(curPct) + '</span>' + (w.stale ? '<span class="target-chip over">工作稿已變更，請重新計算</span>' : '');
    }
    const quoteNote = cur && cur.results.coverage.excluded.quotes.units !== res.coverage.excluded.quotes.units
      ? '<p class="note">排除的直接引語：' + res.coverage.excluded.quotes.units + ' → ' + cur.results.coverage.excluded.quotes.units + ' 個比對單位（新增引號會讓文字不計入相似比例，只有真正的直接引語才應加引號）。</p>' : '';
    $('#work-status').innerHTML =
      '<div class="ws-top"><div class="ws-ratio"><div><span class="muted">修改前（原稿）</span><span class="ratio-num small ' + (res.ratio.pct >= target ? 'over' : 'under') + '">' + pct(res.ratio.pct) + '</span></div>' +
      '<span class="arrow" aria-hidden="true">→</span><div><span class="muted">修改後（工作稿）</span>' + after + '</div>' +
      '<span class="target-chip ' + ((cur ? curPct : res.ratio.pct) >= target ? 'over' : 'under') + '">目標：低於 ' + target + '%</span></div>' +
      '<div class="ws-actions"><button type="button" class="btn small primary" data-w="recompute"' + (applied || w.current ? '' : ' disabled') + '>以相同設定重新計算</button>' +
      '<button type="button" class="btn small" data-w="export-work">匯出工作稿</button>' +
      '<button type="button" class="btn small" data-w="export-log"' + (w.log.length ? '' : ' disabled') + '>匯出修訂紀錄 CSV</button>' +
      '<button type="button" class="btn small danger" data-w="restore-all"' + (applied ? '' : ' disabled') + '>還原全部</button>' +
      '<button type="button" class="btn small" data-w="ai-settings">AI 設定（選用）</button></div></div>' +
      '<p class="note">' + esc(lockText) + '刪除引註、加入隱藏字元或調整計分設定都不會降低相似率。已套用 ' + applied + ' 段、略過 ' + skipped + ' 段；原稿保持不變，可隨時還原。</p>' +
      quoteNote +
      '<label class="check"><input type="checkbox" data-w-input="export-notes"' + (w.exportNotes ? ' checked' : '') + '><span>匯出 Word 工作稿時，把私人審閱註記加為 Word 註解<small>預設不匯出；註記只供你自己與指導時討論。</small></span></label>' +
      '<p class="note">' + (AI.configured() ? 'AI 建議已設定（' + esc(AI.loadCfg().model) + '）。每次送出前都會先請你確認傳送內容。' : 'AI 建議為選用功能，未設定時仍可依「改寫指引」自己改寫。') +
      '使用 AI 前請確認校系對生成式 AI 的規定，必要時在論文中揭露；修訂紀錄會記下哪些段落用過 AI。</p>' +
      '<p class="note">改寫完成後，到第 5 步「APA 格式」核對引註與格式；那裡會分開顯示本次比對相似率與尚待確認的 APA 問題，並可匯出包含改寫的 APA 修正版。 <button type="button" class="linklike" data-w="goto-apa">前往 APA 格式</button></p>';
  }

  /* ---------- 相似段落改寫 ---------- */

  function renderRewrite() {
    const res = active();
    const w = W();
    const target = baseline().settings.target || 20;
    const cand = RW.candidates(res, w.paras, target);
    const box = $('#work-rewrite');
    const srcNames = sourcesUsed().map(s => s.name);
    let head;
    if (cand.over) {
      head = '<div class="banner over"><strong>目前相似率 ' + pct(cand.ratio) + '，達到或超過 ' + target + '% 目標。</strong>以下依「各段對全文相似率的實際貢獻」排序（同一處文字對到多份來源只算一次），' +
        '優先處理與來源長句重合、只替換少數詞語，或沿用來源論述順序的段落。本批 ' + cand.batch.length + ' 段合計約 ' + cand.batchSum.toFixed(1) + ' 個百分點。</div>';
      if (cand.mostlyKeep) head += '<div class="banner">剩餘重合有相當比例來自需要保留的文字（需保留文字 ' + pct(res.ratio.breakdown.keep.pct) + '、常見用語與固定術語 ' + pct(res.ratio.breakdown.common.pct) + '）。實際相似率為 ' + pct(cand.ratio) + '；這些內容通常應保留原樣，請人工判斷。</div>';
    } else {
      head = '<div class="banner under"><strong>本次比對相似率低於 ' + target + '%（實際 ' + pct(cand.ratio) + '）。</strong>使用的來源範圍：' + esc(srcNames.join('、')) + '（共 ' + srcNames.length + ' 份）。' +
        '這個比例只反映與這些來源的重合。下方仍列出可能缺少引註或需要核對的段落；若仍想修改某段，可從「其他有重合的段落」或「開啟其他段落」打開。</div>';
    }
    const card = ps => paraCard(ps, res);
    box.innerHTML = head +
      (cand.batch.length ? '<h3 class="sec">本批建議改寫（' + cand.batch.length + '）</h3>' + cand.batch.map(card).join('') : '') +
      (cand.keepHeavy.length ? '<h3 class="sec">需人工審閱：主要是需保留的文字（' + cand.keepHeavy.length + '）</h3><p class="note">研究工具題項、正式名稱、固定術語或直接引語通常需要逐字保留，系統不會主動建議改寫。</p>' + cand.keepHeavy.map(card).join('') : '') +
      (cand.others.length ? '<details class="card others"><summary>其他有重合的段落（' + cand.others.length + '）</summary>' + cand.others.map(card).join('') + '</details>' : '') +
      extraHtml(cand, card) + checkList(res);
  }

  function extraHtml(cand, card) {
    const w = W();
    const listed = new Set(cand.batch.concat(cand.keepHeavy, cand.others).map(p => p.paraIdx));
    const extras = [...w.extra].filter(i => !listed.has(i)).map(i => ({ paraIdx: i, contribution: 0, tags: [], covered: 0 }));
    const opts = ctx.state.draft.paragraphs.filter(p => p.kind === 'body' && !listed.has(p.idx) && !w.extra.has(p.idx))
      .map(p => '<option value="' + p.idx + '">第 ' + (p.idx + 1) + ' 段：' + esc(clip(p.text, 30)) + '</option>').join('');
    return (extras.length ? '<h3 class="sec">其他開啟的段落（' + extras.length + '）</h3>' + extras.map(card).join('') : '') +
      '<div class="card pick"><label class="inline-sel">開啟其他段落（沒有重合、但想修改或檢查的段落）<select data-w-input="pick">' + opts + '</select></label>' +
      '<button type="button" class="btn small" data-w="pick-open">開啟</button></div>';
  }

  function checkList(res) {
    const its = res.items.filter(x => (x.cat === 'sim' && ['需補引註', '需人工複核', '需檢查直接引語'].includes(x.suggestion)) || (x.cat !== 'sim' && x.suggestion !== '已核對引註'));
    if (!its.length) return '';
    return '<details class="card others"><summary>可能缺少引註或需要核對的段落（' + its.length + '）</summary><ul class="chk-list">' +
      its.map(x => '<li><span class="badge">' + esc(x.typeLabel) + '</span> <span>' + esc(x.draftLocation || '') + '</span> <span class="muted">' + esc(x.suggestion) + '</span>' +
        '<br><small>' + esc((x.reasons || []).slice(0, 2).join('；')) + '</small></li>').join('') + '</ul></details>';
  }

  const TAG_LABEL = { longRun: '長句重合', nearCopy: '只替換少數詞語', sameOrder: '沿用來源論述順序', keepText: '含需保留文字', instrument: '研究工具題項' };

  function paraCard(ps, res) {
    const w = W();
    const idx = ps.paraIdx;
    const p = activeDoc().paragraphs[idx];
    const ws = w.paras.get(idx);
    const status = ws ? ({ applied: '已套用到工作稿', skipped: '已略過', restored: '已還原原稿' }[ws.status] || '') : '未處理';
    const open = w.open.has(idx);
    const fn = RW.paragraphFunction(p);
    return '<article class="rw-card' + (ws && ws.status === 'applied' ? ' applied' : '') + '" data-para="' + idx + '">' +
      '<header class="rw-head"><button type="button" class="linklike rw-toggle" data-w="toggle" data-para="' + idx + '" aria-expanded="' + open + '">' + (open ? '收合' : '展開') + '</button>' +
      '<strong>第 ' + (idx + 1) + ' 段</strong><span class="muted">' + esc((p.sectionPath || []).join(' › ') || p.chapter) + '</span>' +
      '<span class="badge">貢獻 ' + ps.contribution.toFixed(1) + ' 個百分點</span>' +
      (ps.tags || []).map(t => TAG_LABEL[t] ? '<span class="badge tag">' + TAG_LABEL[t] + '</span>' : '').join('') +
      '<span class="badge">' + esc(fn) + '</span><span class="item-status' + (ws ? '' : ' s-todo') + '">' + status + '</span></header>' +
      (open ? editorHtml(idx, res) : '<p class="rw-peek">' + esc(clip(workTextOf(idx), 90)) + '</p>') + '</article>';
  }

  function editorState(idx) {
    if (!editors.has(idx)) {
      const base = workTextOf(idx);
      editors.set(idx, { mode: 'draft', base, proposal: null, rows: null, choice: {}, composed: base, manual: false, ai: null, busy: false, error: '', validation: null, feedback: '', flagged: new Set(), override: false, reason: '' });
    }
    return editors.get(idx);
  }

  function editorHtml(idx, res) {
    const e = editorState(idx);
    const w = W();
    const doc = activeDoc();
    const p = doc.paragraphs[idx];
    const items = res.items.filter(x => x.paraIdx === idx);
    const docs = ctx.docsById();
    const g = RW.guidance(p, items, docs);
    const shown = workTextOf(idx);
    const stale = p.text !== shown;
    const segs = stale ? [] : items.filter(x => x.cat === 'sim').flatMap(x => (x.draftHl || []).concat(x.draftCommon || [])).concat(citeSegs(p));
    const orig = '<section class="rw-col"><h4>原段落' + (w.paras.get(idx) && w.paras.get(idx).status === 'applied' ? '（工作稿目前版本）' : '') + '</h4>' +
      '<p class="loc">' + esc(M.paraLocation(ctx.state.draft, ctx.state.draft.paragraphs[idx])) + '・段落功能：' + esc(g.fn) + '（推測）</p>' +
      '<div class="para-text">' + ctx.marked(shown, segs) + '</div>' + (stale ? '<p class="note">已修改，重新計算後會顯示重合處。</p>' : '') +
      (w.paras.get(idx) && w.paras.get(idx).status === 'applied' ? '<details><summary>原稿</summary><div class="para-text">' + esc(ctx.state.draft.paragraphs[idx].text) + '</div></details>' : '') + '</section>';
    const srcs = '<section class="rw-col"><h4>相似來源</h4>' + (g.overlaps.length ? g.overlaps.map(o => {
      const it = items.find(x => x.id === o.id);
      const src = o.srcDoc;
      const body = src && it ? it.sourceParas.map(sp => '<div class="para-text">' + ctx.marked(src.paragraphs[sp.idx].text, sp.hl || []) + '</div>').join('') : '';
      return '<div class="src-block"><p><strong>' + esc(o.src) + '</strong> <span class="badge">' + esc(o.type) + '</span></p><p class="loc">' + esc(o.loc || '') + '</p>' + body +
        '<p class="cite-line">' + esc(o.summary) + '</p></div>';
    }).join('') : '<p class="none">' + (stale ? '（重新計算後顯示）' : '這一段沒有與已上傳來源重合的文字。') + '</p>') +
      (g.keep.length ? '<h5>應保留</h5><ul class="keep-list">' + g.keep.map(k => '<li><span class="badge">' + esc(k.kind) + '</span> ' + esc(k.text) + '</li>').join('') + '</ul>' : '') +
      (g.needs.length ? '<h5>需補查的引註</h5><ul class="keep-list">' + g.needs.map(n => '<li>' + esc(n) + '</li>').join('') + '</ul>' : '') +
      (g.keepInstrument ? '<p class="warn-line">這段是研究工具題項，通常需要逐字保留。</p>' : '') + '</section>';
    const sents = DF.sentences(e.base);
    const modeSel = '<div class="mode-row"><label>模式<select data-w-input="mode" data-para="' + idx + '">' +
      '<option value="draft"' + (e.mode === 'draft' ? ' selected' : '') + '>初稿改寫（指導前初稿語氣）</option>' +
      '<option value="smooth"' + (e.mode === 'smooth' ? ' selected' : '') + '>適度修順（第二輪，收到教授回饋後）</option></select></label></div>';
    const smoothBox = e.mode === 'smooth' ? '<div class="smooth-box"><label class="field">教授回饋（選填）<textarea rows="2" data-w-input="feedback" data-para="' + idx + '">' + esc(e.feedback) + '</textarea></label>' +
      '<p class="note">勾選教授指出、或讀者可能需要重讀的句子：</p><ul class="flag-list">' + sents.map((s, i) => '<li><label><input type="checkbox" data-w-input="flag" data-para="' + idx + '" data-i="' + i + '"' + (e.flagged.has(i) ? ' checked' : '') + '> ' + esc(s) + '</label></li>').join('') + '</ul></div>' : '';
    const guide = '<details class="guide"><summary>改寫指引（' + esc(g.fn) + '）</summary><ul>' + g.strategies.map(s => '<li>' + esc(s) + '</li>').join('') +
      '<li>保留原意、專業術語、研究數據與既有引註；引用他人的觀點、定義或結果，改寫後仍要保留來源。</li><li>疑似缺少來源時先標「【待補引註】」，不要自行編造文獻。</li>' +
      (e.mode === 'draft' ? '<li>初稿語氣：意思清楚、文法正確即可，可以保留直白的句子與必要的重複；段落可以停在一項發現或尚待回答的問題。</li>' : '<li>適度修順：先修最卡的地方（指涉、語序、兩個觀察間的銜接），原本清楚的句子保留。</li>') + '</ul></details>';
    const aiInfo = e.ai ? aiInfoHtml(e.ai, idx, 'p') : '';
    const rowsHtml = e.rows ? diffRowsHtml(e, 'p' + idx) : '';
    const v = e.validation;
    const vHtml = v ? validationHtml(v, idx) : '';
    const ws = w.paras.get(idx);
    const notes = (ws && ws.notes) || e.notes || [];
    const suggestion = '<section class="rw-col rw-edit"><h4>改寫建議</h4>' + modeSel + smoothBox + guide +
      '<div class="btn-row"><button type="button" class="btn small primary" data-w="ai" data-para="' + idx + '"' + (e.busy ? ' disabled' : '') + '>' + (e.busy ? '產生中…' : '產生 AI 建議') + '</button>' +
      '<button type="button" class="btn small" data-w="manual" data-para="' + idx + '">自己改寫</button></div>' +
      (e.error ? '<p class="err-line">' + esc(e.error) + '</p>' : '') + aiInfo + rowsHtml +
      (e.rows || e.manual ? '<label class="field">組合後的文字（可直接修改）<textarea rows="7" class="rw-text" data-w-input="composed" data-para="' + idx + '">' + esc(e.composed) + '</textarea></label>' : '') +
      vHtml +
      '<div class="btn-row"><button type="button" class="btn small" data-w="check" data-para="' + idx + '"' + (e.rows || e.manual ? '' : ' disabled') + '>檢查</button>' +
      '<button type="button" class="btn small primary" data-w="apply" data-para="' + idx + '"' + (e.rows || e.manual ? '' : ' disabled') + '>套用到工作稿</button>' +
      '<button type="button" class="btn small" data-w="skip" data-para="' + idx + '">略過此段</button>' +
      (ws && ws.status === 'applied' ? '<button type="button" class="btn small danger" data-w="restore" data-para="' + idx + '">還原原稿</button>' : '') + '</div>' +
      notesHtml(notes, 'p', idx) + '</section>';
    return '<div class="rw-grid">' + orig + srcs + suggestion + '</div>';
  }

  function citeSegs(p) {
    return (p.citations || []).filter(c => c.kind !== 'locator').map(c => ({ s: Math.min(c.start, c.groupStart), e: c.groupEnd, kind: 'cite' }));
  }

  function aiInfoHtml(ai, id, kind) {
    const d = ai.data;
    const list = (title, arr, addable) => arr && arr.length ? '<h5>' + title + '</h5><ul class="keep-list">' + arr.map(x => '<li>' + esc(x) +
      (addable ? ' <button type="button" class="linklike" data-w="add-note" data-kind="' + (kind || 'p') + '" data-id="' + esc(String(id)) + '" data-text="' + esc(x) + '">加入註記</button>' : '') + '</li>').join('') + '</ul>' : '';
    return '<div class="ai-meta"><p class="note">AI 建議（' + esc(ai.model) + (ai.fallback ? '，由備援模型完成' : '') + '）：只是草稿，請逐句確認後再採用。</p>' +
      (d.paragraph_function ? '<p><strong>段落功能：</strong>' + esc(d.paragraph_function) + '</p>' : '') +
      (d.approach ? '<p><strong>做法：</strong>' + esc(d.approach) + '</p>' : '') +
      list('需補引註', d.needs_citation) + list('需作者判斷', d.manual_review) + list('留給指導時討論的問題', d.advisor_questions, true) +
      (d.topic_sentence_suggestion ? '<h5>主題句措辭建議（不會自動替換）</h5><p>' + esc(d.topic_sentence_suggestion) + '</p>' : '') + '</div>';
  }

  function opsHtml(ops, side) {
    return ops.map(o => {
      if (o.t === 'eq') return esc(o.s);
      if (o.t === 'del' && side === 'old') return '<del>' + esc(o.s) + '</del>';
      if (o.t === 'ins' && side === 'new') return '<ins>' + esc(o.s) + '</ins>';
      return '';
    }).join('');
  }

  function diffRowsHtml(e, key) {
    const editable = !e.manual;
    return '<div class="diff"><p class="note">' + (editable ? '逐句採用：預設採用建議，可改回原句。刪除線是原文被改掉的部分，底線是新增的部分。' : '與原段落的差異（已手動編輯，逐句選擇已停用）') +
      (!editable && e.proposal !== null ? ' <button type="button" class="linklike" data-w="recompose" data-key="' + key + '">改回逐句選擇</button>' : '') + '</p>' +
      e.rows.map((r, i) => {
        const use = e.choice[i] !== false;
        let btn = '';
        if (editable && r.kind !== 'same') {
          const lab = r.kind === 'added' ? (use ? '已加入' : '未加入') : (r.kind === 'removed' ? (use ? '已刪除' : '保留原句') : (use ? '採用建議' : '保留原句'));
          btn = '<button type="button" class="sbtn" aria-pressed="' + use + '" data-w="choose" data-key="' + key + '" data-i="' + i + '">' + lab + '</button>';
        }
        return '<div class="drow k-' + r.kind + (editable && !use ? ' rejected' : '') + '">' +
          '<div class="dold">' + (r.a !== null ? opsHtml(r.ops, 'old') : '<span class="muted">（新增）</span>') + '</div>' +
          '<div class="dnew">' + (r.b !== null ? opsHtml(r.ops, 'new') : '<span class="muted">（刪除）</span>') + '</div>' +
          '<div class="dbtn">' + btn + '</div></div>';
      }).join('') + '</div>';
  }

  function validationHtml(v, idx) {
    const li = (cls, arr) => arr.map(x => '<li class="' + cls + '">' + esc(x) + '</li>').join('');
    const e = editors.get(idx);
    const needOverride = v.removedCites && v.removedCites.length && v.errors.length === v.errors.filter(x => x.startsWith('移除了原有的引註')).length;
    return '<ul class="warns">' + li('error', v.errors) + li('warn', v.warnings) + li('info', v.infos) + (!v.errors.length && !v.warnings.length ? '<li class="info">檢查通過：引註、數據與需保留的內容都還在。</li>' : '') + '</ul>' +
      (needOverride ? '<label class="check"><input type="checkbox" data-w-input="override" data-para="' + idx + '"' + (e && e.override ? ' checked' : '') + '><span>我確認被移除的引註原本就有誤（例如引錯來源），已改為正確來源<small>這個決定會記入修訂紀錄。</small></span></label>' +
        '<input type="text" class="reason" data-w-input="reason" data-para="' + idx + '" placeholder="簡述原因（必填）" value="' + esc(e ? e.reason : '') + '">' : '');
  }

  function notesHtml(notes, kind, id) {
    return '<div class="notes"><h5>私人審閱註記</h5>' + (notes.length ? '<ul class="note-list">' + notes.map((n, i) => '<li>' + esc(n) + ' <button type="button" class="linklike" data-w="del-note" data-kind="' + kind + '" data-id="' + id + '" data-i="' + i + '">刪除</button></li>').join('') + '</ul>' : '<p class="note">例如：「這裡可能需要解釋為什麼準備時間會影響發言意願」。</p>') +
      '<div class="note-add"><input type="text" placeholder="新增註記" data-w-input="note-new" data-kind="' + kind + '" data-id="' + id + '"><button type="button" class="btn small" data-w="note-add" data-kind="' + kind + '" data-id="' + id + '">加入</button></div></div>';
  }

  function setProposal(e, text) {
    e.proposal = text;
    e.rows = DF.rows(e.base, text);
    e.choice = {};
    e.manual = false;
    e.composed = DF.compose(e.rows, e.choice);
    e.validation = null;
  }

  async function askConsent(payload, title) {
    if (W().consent) return true;
    const dlg = $('#dlg-consent');
    $('#consent-title').textContent = title || '傳送文字到 Anthropic API';
    $('#consent-list').innerHTML = AI.describe(payload).map(x => '<li>' + esc(x) + '</li>').join('');
    $('#consent-json').textContent = JSON.stringify(payload, null, 2);
    $('#consent-session').checked = false;
    dlg.returnValue = '';
    return new Promise(resolve => {
      dlg.onclose = () => {
        const ok = dlg.returnValue === 'ok';
        if (ok && $('#consent-session').checked) W().consent = true;
        resolve(ok);
      };
      dlg.showModal();
    });
  }

  async function runAiForPara(idx) {
    const e = editorState(idx);
    if (!AI.configured()) { openAiSettings(); return; }
    const res = active();
    const doc = activeDoc();
    const p = doc.paragraphs[idx];
    const items = res.items.filter(x => x.paraIdx === idx);
    const g = RW.guidance(p, items, ctx.docsById());
    const samples = AI.styleSamples(ctx.state.draft, baseline(), p, 3);
    const mode = e.mode;
    let payload;
    if (mode === 'smooth') {
      const sents = DF.sentences(e.base);
      payload = AI.voicePayload(e.base, '', samples, { professor_feedback: e.feedback || '（未提供，使用者手動選擇適度修順）', flagged_sentences: [...e.flagged].map(i => sents[i]).filter(Boolean),
        citations_in_paragraph: g.keep.filter(k => k.kind === '引註').map(k => k.text), must_keep: g.keep.filter(k => k.kind !== '引註').map(k => k.kind + '：' + k.text) });
    } else {
      payload = AI.draftPayload(Object.assign({}, p, { text: e.base }), g, items, ctx.docsById(), samples);
    }
    if (!(await askConsent(payload))) return;
    e.busy = true; e.error = '';
    renderRewrite();
    try {
      const r = await AI.request(mode, payload);
      e.ai = { data: r.data, model: r.model, fallback: r.fallback, mode };
      setProposal(e, r.data.rewrite || e.base);
    } catch (err) {
      e.error = err.message || String(err);
    } finally {
      e.busy = false;
      renderRewrite();
    }
  }

  // 驗證以「原稿段落」為準（引註、數據、術語都以原稿為基準）
  function originalPara(idx) { return ctx.state.draft.paragraphs[idx]; }

  function validateFor(idx) {
    const e = editorState(idx);
    const sens = M.SENS[settingsLocked().sensitivity] || M.SENS.standard;
    e.validation = RW.validate(originalPara(idx), e.composed, { refEntries: ctx.state.draft.refEntries, sens, footnotes: ctx.state.draft.footnotes });
    return e.validation;
  }

  function applyPara(idx) {
    const e = editorState(idx);
    const v = validateFor(idx);
    const onlyCiteErr = v.errors.length && v.errors.every(x => x.startsWith('移除了原有的引註'));
    if (v.errors.length && !(onlyCiteErr && e.override && e.reason.trim())) {
      renderRewrite();
      ctx.toast(onlyCiteErr ? '移除了原有引註：請恢復引註，或勾選確認並填寫原因。' : '還有需要修正的問題，請先處理紅色項目。');
      return;
    }
    const w = W();
    const before = workTextOf(idx);
    const prev = w.paras.get(idx);
    const notes = (prev && prev.notes) || e.notes || [];
    const hist = (prev && prev.history) || [];
    hist.push({ at: Date.now(), text: before });
    w.paras.set(idx, { status: 'applied', text: v.cleaned, history: hist, notes, at: Date.now() });
    w.log.push({ at: Date.now(), paraIdx: idx, location: M.paraLocation(ctx.state.draft, ctx.state.draft.paragraphs[idx]),
      mode: e.ai ? (e.ai.mode === 'smooth' ? '適度修順（AI 建議）' : '初稿改寫（AI 建議）') : (e.mode === 'smooth' ? '適度修順（自行修改）' : '自行改寫'),
      ai: !!e.ai, model: e.ai ? e.ai.model : '', before, after: v.cleaned,
      warnings: v.warnings.concat(e.override && v.removedCites.length ? ['使用者確認移除引註：' + e.reason] : []), notes: notes.slice() });
    editors.delete(idx);
    w.open.delete(idx);
    w.stale = !!w.current;
    ctx.persistSoon();
    render();
    ctx.toast('已套用到工作稿。按「以相同設定重新計算」查看相似率變化。');
  }

  async function recompute() {
    if (recomputing) return;
    recomputing = true;
    const btn = $('[data-w="recompute"]');
    if (btn) { btn.disabled = true; btn.textContent = '計算中…'; }
    try {
      const doc = RW.workingDoc(ctx.state.draft, W().paras);
      const res = await M.run(doc, sourcesUsed(), JSON.parse(JSON.stringify(settingsLocked())));
      W().current = { results: res, doc, at: Date.now() };
      W().stale = false;
      for (const [k, e] of editors) { e.base = workTextOf(k); }
      ctx.persistSoon();
      const target = settingsLocked().target || 20;
      ctx.toast('修改前 ' + pct(baseline().ratio.pct) + ' → 修改後 ' + pct(res.ratio.pct) + (res.ratio.pct < target ? '：本次比對相似率低於 ' + target + '%。' : '：仍達到或超過目標，已列出下一批段落。'), 6000);
    } catch (err) {
      console.error(err);
      ctx.toast('重新計算失敗：' + err.message);
    } finally {
      recomputing = false;
      render();
    }
  }

  /* ---------- 作者先寫 ---------- */

  let unitSeq = 0;
  function newUnit() {
    unitSeq++;
    return { id: 'u' + Date.now().toString(36) + unitSeq, link: null, purpose: '', topic: '', locked: false, evidence: '', body: '', feedback: '', flagged: [], plan: null, scope: null, sim: null, cites: null, notes: [] };
  }

  function unitText(u) {
    const t = u.topic.trim(), b = u.body.trim();
    if (!t) return b;
    if (!b) return t;
    const sep = tu.isHan(t[t.length - 1]) || /[。！？；]/.test(t[t.length - 1]) || tu.isHan(b[0]) ? '' : ' ';
    return t + sep + b;
  }

  function renderAuthor() {
    const w = W();
    const box = $('#work-author');
    box.innerHTML = '<div class="banner">主題句由你撰寫；送出並鎖定後，系統只協助安排證據與分析順序，不會改寫主題句。正文由你自己寫，之後再用「保留作者語氣」做第一輪輕度修訂；收到教授回饋後再用「適度修順」。相似度與引註檢查照常進行。</div>' +
      '<div class="btn-row"><button type="button" class="btn small primary" data-w="unit-new">新增段落草稿</button></div>' +
      (w.units.length ? w.units.map(unitHtml).join('') : '<div class="card empty">還沒有段落草稿。按「新增段落草稿」開始。</div>');
  }

  function unitHtml(u, n) {
    const draft = ctx.state.draft;
    const linkOpts = '<option value="">不連結（只在這裡撰寫）</option>' + draft.paragraphs.filter(p => p.kind === 'body').map(p =>
      '<option value="' + p.idx + '"' + (u.link === p.idx ? ' selected' : '') + '>第 ' + (p.idx + 1) + ' 段：' + esc(clip(p.text, 26)) + '</option>').join('');
    const lang = tu.langOf(u.topic || u.body || '中文') === 'en' ? 'en' : 'zh';
    const topicBox = u.locked
      ? '<div class="topic-locked"><p>' + esc(u.topic) + '</p><span class="badge tag">已鎖定・系統不會修改</span> <button type="button" class="linklike" data-w="unit-unlock" data-u="' + u.id + '">解除鎖定（由我自行修改）</button></div>'
      : '<textarea rows="2" data-w-input="unit-topic" data-u="' + u.id + '" placeholder="先寫下這一段的主題句（一句話說明這段要主張什麼）">' + esc(u.topic) + '</textarea>' +
        (!u.topic.trim() ? '<ul class="think">' + RW.thinkingPrompts(lang).map(q => '<li>' + esc(q) + '</li>').join('') + '</ul>' : '') +
        '<div class="btn-row"><button type="button" class="btn small primary" data-w="unit-lock" data-u="' + u.id + '"' + (u.topic.trim() ? '' : ' disabled') + '>提交並鎖定主題句</button></div>';
    let after = '';
    if (u.locked) {
      const sc = u.scope;
      const scopeHtml = sc ? '<div class="ai-meta"><h5>範圍檢查（本機規則，僅供參考）</h5><ul class="keep-list">' +
        (sc.missing.length ? '<li>主題句提到、但證據與正文中沒有出現：' + esc(sc.missing.join('、')) + '</li>' : '') +
        (sc.unrelated.length ? '<li>和主題句關聯不明顯的證據：' + esc(sc.unrelated.join('；')) + '</li>' : '') +
        (sc.causal ? '<li>主題句是因果敘述，但證據看起來是相關性，請確認主張強度。</li>' : '') +
        (!sc.missing.length && !sc.unrelated.length && !sc.causal ? '<li>沒有發現明顯落差。</li>' : '') + '</ul></div>' : '';
      const pl = u.plan;
      const planHtml = pl ? '<div class="ai-meta"><h5>證據與分析順序建議（AI）</h5><ol>' + pl.outline.map(o => '<li><strong>' + esc(o.point) + '</strong><br><small>證據：' + esc(o.evidence) + '</small><br><small>分析提示：' + esc(o.analysis_hint) + '</small></li>').join('') + '</ol>' +
        (pl.scope_gaps.length ? '<h5>主題句與證據的落差</h5><ul class="keep-list">' + pl.scope_gaps.map(x => '<li>' + esc(x) + '</li>').join('') + '</ul>' : '') +
        (pl.topic_sentence_suggestion ? '<h5>主題句措辭建議（採用後才會替換）</h5><p>' + esc(pl.topic_sentence_suggestion) + '</p><p class="note">' + esc(pl.topic_sentence_reason) + '</p><button type="button" class="btn small" data-w="unit-adopt-topic" data-u="' + u.id + '">採用此措辭</button>' : '') +
        (pl.questions.length ? '<h5>寫作時可以想的問題</h5><ul class="keep-list">' + pl.questions.map(x => '<li>' + esc(x) + ' <button type="button" class="linklike" data-w="add-note" data-kind="u" data-id="' + u.id + '" data-text="' + esc(x) + '">加入註記</button></li>').join('') + '</ul>' : '') + '</div>' : '';
      const ue = unitEditors.get(u.id);
      const simHtml = u.sim ? '<div class="ai-meta"><h5>相似度檢查（與已上傳的來源）</h5>' + (u.sim.topic.length ? '<p class="err-line">主題句與來源相似：' + esc(u.sim.topic.join('；')) + '。請你親自改寫主題句（系統不提供主題句改寫）。</p>' : '') +
        (u.sim.body.length ? '<ul class="keep-list">' + u.sim.body.map(x => '<li>' + esc(x) + '</li>').join('') + '</ul>' : (u.sim.topic.length ? '' : '<p>沒有發現與來源重合的文字。</p>')) + '</div>' : '';
      const citeHtml = u.cites ? '<div class="ai-meta"><h5>引註檢查</h5><ul class="keep-list">' + u.cites.map(x => '<li>' + esc(x) + '</li>').join('') + '</ul></div>' : '';
      const sents = DF.sentences(u.body);
      after = '<label class="field">證據與筆記（每行一項，可貼上訪談摘要、數據或文獻重點）<textarea rows="3" data-w-input="unit-evidence" data-u="' + u.id + '">' + esc(u.evidence) + '</textarea></label>' +
        '<div class="btn-row"><button type="button" class="btn small" data-w="unit-scope" data-u="' + u.id + '">檢查主題句與證據範圍（本機）</button>' +
        '<button type="button" class="btn small" data-w="unit-plan" data-u="' + u.id + '"' + (u.evidence.trim() ? '' : ' disabled') + '>安排證據與分析順序（AI）</button></div>' + scopeHtml + planHtml +
        '<label class="field">正文草稿（請貼上或撰寫你自己的文字，不含主題句）<textarea rows="6" data-w-input="unit-body" data-u="' + u.id + '">' + esc(u.body) + '</textarea></label>' +
        '<div class="btn-row"><button type="button" class="btn small" data-w="unit-voice" data-u="' + u.id + '"' + (u.body.trim() ? '' : ' disabled') + '>保留作者語氣修訂（AI）</button>' +
        '<button type="button" class="btn small" data-w="unit-check" data-u="' + u.id + '"' + (u.body.trim() || u.topic.trim() ? '' : ' disabled') + '>檢查相似度與引註（本機）</button></div>' + simHtml + citeHtml +
        '<details class="smooth-box"' + (u.feedback ? ' open' : '') + '><summary>第二輪：教授回饋與適度修順</summary><label class="field">教授回饋<textarea rows="2" data-w-input="unit-feedback" data-u="' + u.id + '">' + esc(u.feedback) + '</textarea></label>' +
        (sents.length ? '<p class="note">勾選教授指出的句子：</p><ul class="flag-list">' + sents.map((s, i) => '<li><label><input type="checkbox" data-w-input="unit-flag" data-u="' + u.id + '" data-i="' + i + '"' + (u.flagged.includes(i) ? ' checked' : '') + '> ' + esc(s) + '</label></li>').join('') + '</ul>' : '') +
        '<div class="btn-row"><button type="button" class="btn small" data-w="unit-smooth" data-u="' + u.id + '"' + (u.body.trim() ? '' : ' disabled') + '>適度修順（AI）</button></div></details>' +
        (ue && ue.error ? '<p class="err-line">' + esc(ue.error) + '</p>' : '') + (ue && ue.busy ? '<p class="note">產生中…</p>' : '') +
        (ue && ue.rows ? (ue.ai ? aiInfoHtml(ue.ai, u.id, 'u') : '') + diffRowsHtml(ue, 'u' + u.id) +
          '<div class="btn-row"><button type="button" class="btn small primary" data-w="unit-take" data-u="' + u.id + '">把選好的句子寫回正文</button><button type="button" class="btn small" data-w="unit-discard" data-u="' + u.id + '">放棄這次建議</button></div>' : '') +
        notesHtml(u.notes, 'u', u.id) +
        '<div class="btn-row"><button type="button" class="btn small" data-w="unit-copy" data-u="' + u.id + '">複製全文</button>' +
        '<button type="button" class="btn small primary" data-w="unit-apply" data-u="' + u.id + '"' + (u.link !== null && unitText(u) ? '' : ' disabled') + '>套用到工作稿（取代連結的段落）</button></div>';
    }
    return '<article class="card unit" data-u="' + u.id + '"><header class="rw-head"><strong>段落草稿 ' + (n + 1) + '</strong>' +
      '<label class="inline-sel">連結到草稿段落<select data-w-input="unit-link" data-u="' + u.id + '">' + linkOpts + '</select></label>' +
      '<button type="button" class="linklike danger-link" data-w="unit-del" data-u="' + u.id + '">刪除</button></header>' +
      '<label class="field">這一段的位置或目的（選填）<input type="text" data-w-input="unit-purpose" data-u="' + u.id + '" value="' + esc(u.purpose) + '" placeholder="例如：第四章討論，說明準備時間與發言的關係"></label>' +
      '<div class="topic-box"><h5>主題句（由你撰寫）</h5>' + topicBox + '</div>' + after + '</article>';
  }

  function unitById(id) { return W().units.find(u => u.id === id); }

  async function unitSimilarity(u) {
    const text = unitText(u);
    const doc = T.extract.extractPasted(text, '段落草稿', 'draft');
    const res = await M.run(doc, sourcesUsed(), JSON.parse(JSON.stringify(settingsLocked())));
    const topicEnd = u.topic.trim().length;
    const topic = [], body = [];
    const ownStart = (doc.paragraphs[0] && doc.paragraphs[0].text.indexOf(u.topic.trim())) || 0;
    for (const it of res.items.filter(x => x.cat === 'sim')) {
      const s = it.draftChars[0];
      const desc = it.srcName + '・' + it.srcLocation + '（' + it.typeLabel + '）';
      if (it.paraIdx === 0 && u.topic.trim() && s < ownStart + topicEnd) topic.push(desc);
      else body.push(desc + '：' + it.draftHl.map(h => it.draftText.slice(h.s, h.e)).join('…'));
    }
    const cites = [];
    const cs = [];
    for (const p of doc.paragraphs) for (const c of p.citations) cs.push(Object.assign({ paraIdx: p.idx }, c));
    if (ctx.state.draft.refEntries.length) {
      const cc = T.citations.crossCheck(cs, ctx.state.draft.refEntries);
      for (const m of cc.missing) cites.push('引註「' + m.cite.text.trim() + '」在草稿的參考文獻列表中找不到' + (m.hint ? '（' + m.hint + '）' : ''));
    }
    const todo = (text.match(/【待補[^】]*】/g) || []).length;
    if (todo) cites.push('有 ' + todo + ' 處「待補」標記，交稿前請補上真實來源或內容。');
    if (!cs.length) cites.push('這段沒有文內引註；若用到他人的觀點、定義或研究結果，請補上來源。');
    if (!cites.length) cites.push('引註都能在參考文獻列表中找到。');
    u.sim = { topic, body };
    u.cites = cites;
  }

  async function unitAi(u, mode) {
    if (!AI.configured()) { openAiSettings(); return; }
    let ue = unitEditors.get(u.id);
    if (!ue) { ue = { base: u.body, proposal: null, rows: null, choice: {}, composed: u.body, manual: false, ai: null, busy: false, error: '' }; unitEditors.set(u.id, ue); }
    let payload;
    const target = u.link !== null ? ctx.state.draft.paragraphs[u.link] : { idx: -1, text: u.body };
    const samples = AI.styleSamples(ctx.state.draft, baseline(), target, 3);
    if (mode === 'plan') payload = AI.planPayload(u.topic, u.evidence, u.purpose);
    else if (mode === 'voice') payload = AI.voicePayload(u.body, u.topic, samples, { note: '主題句由作者撰寫並鎖定，只作為脈絡；rewrite 欄位只包含正文，不要重複主題句。' });
    else {
      const sents = DF.sentences(u.body);
      payload = AI.voicePayload(u.body, u.topic, samples, { professor_feedback: u.feedback || '（未提供）', flagged_sentences: u.flagged.map(i => sents[i]).filter(Boolean),
        note: '主題句由作者撰寫並鎖定，只作為脈絡；rewrite 欄位只包含正文，不要重複主題句。' });
    }
    if (!(await askConsent(payload))) return;
    ue.busy = true; ue.error = '';
    renderAuthor();
    try {
      const r = await AI.request(mode, payload);
      if (mode === 'plan') u.plan = r.data;
      else {
        ue.base = u.body;
        ue.ai = { data: r.data, model: r.model, fallback: r.fallback, mode };
        setProposal(ue, r.data.rewrite || u.body);
      }
      ctx.persistSoon();
    } catch (err) {
      ue.error = err.message || String(err);
    } finally {
      ue.busy = false;
      renderAuthor();
    }
  }

  /* ---------- 匯出 ---------- */

  function notesMap() {
    const m = new Map();
    for (const [idx, w] of W().paras) if (w.notes && w.notes.length) m.set(idx, w.notes.slice());
    for (const u of W().units) if (u.link !== null && u.notes.length) m.set(u.link, (m.get(u.link) || []).concat(u.notes));
    return m;
  }

  async function exportWork() {
    const draft = ctx.state.draft;
    const base = draft.name.replace(/\.[^.]+$/, '');
    try {
      if (draft.format === 'docx' && draft.docx) {
        const r = await DW.exportDocx(draft, W().paras, { notes: W().exportNotes ? notesMap() : null });
        R.downloadBytes(base + '_工作稿.docx', r.bytes, 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
        ctx.toast('已匯出 Word 工作稿：改寫 ' + r.changed + ' 段' + (r.comments ? '、註解 ' + r.comments + ' 則' : '') + '。原檔沒有被修改。');
      } else {
        R.download(base + '_工作稿.txt', DW.exportText(draft, W().paras, W().exportNotes ? notesMap() : null), 'text/plain;charset=utf-8');
        ctx.toast('草稿不是 DOCX，已匯出純文字工作稿。');
      }
    } catch (err) {
      console.error(err);
      ctx.toast('匯出失敗：' + err.message);
    }
  }

  /* ---------- AI 設定 ---------- */

  function openAiSettings() {
    const cfg = AI.loadCfg();
    $('#ai-model').innerHTML = AI.MODELS.map(([v, l]) => '<option value="' + v + '"' + (cfg.model === v ? ' selected' : '') + '>' + esc(l) + '</option>').join('');
    $('#ai-effort').value = cfg.effort;
    $('#ai-key').value = '';
    $('#ai-key').placeholder = AI.configured() ? '已設定（留白則沿用）' : 'sk-ant-…';
    $('#ai-remember').checked = cfg.remember;
    $('#ai-status').textContent = '';
    $('#dlg-ai').showModal();
  }

  function saveAiSettings() {
    const key = $('#ai-key').value.trim();
    AI.saveCfg({ model: $('#ai-model').value, effort: $('#ai-effort').value, remember: $('#ai-remember').checked, key: key || AI.currentKey() });
  }

  /* ---------- 繪製與事件 ---------- */

  function render() {
    const st = ctx.state;
    const ready = !!(st.results && st.draft);
    $('#work-empty').hidden = ready;
    $('#work-body').hidden = !ready;
    if (!ready) return;
    renderStatus();
    $$('#work-tabs .tab').forEach(b => b.setAttribute('aria-selected', String(b.getAttribute('data-sub') === W().sub)));
    $('#work-rewrite').hidden = W().sub !== 'rewrite';
    $('#work-author').hidden = W().sub !== 'author';
    if (W().sub === 'rewrite') renderRewrite(); else renderAuthor();
  }

  function editorByKey(key) {
    if (key[0] === 'p') return editors.get(Number(key.slice(1)));
    return unitEditors.get(key.slice(1));
  }

  async function onClick(e) {
    const a = e.target.closest('[data-w]');
    if (!a) return;
    const act = a.getAttribute('data-w');
    const idx = a.hasAttribute('data-para') ? Number(a.getAttribute('data-para')) : null;
    const u = a.hasAttribute('data-u') ? unitById(a.getAttribute('data-u')) : null;
    const w = W();
    switch (act) {
      case 'sub': w.sub = a.getAttribute('data-sub'); render(); break;
      case 'toggle': if (w.open.has(idx)) w.open.delete(idx); else w.open.add(idx); renderRewrite(); break;
      case 'pick-open': {
        const sel = a.parentNode.querySelector('select');
        if (!sel || sel.value === '') return;
        const n = Number(sel.value);
        w.extra.add(n); w.open.add(n); renderRewrite();
        const el = document.querySelector('.rw-card[data-para="' + n + '"]');
        if (el) el.scrollIntoView({ block: 'start' });
        break;
      }
      case 'ai': runAiForPara(idx); break;
      case 'manual': { const ed = editorState(idx); ed.proposal = null; ed.manual = true; ed.composed = ed.composed || ed.base; ed.rows = DF.rows(ed.base, ed.composed); ed.validation = null; renderRewrite(); break; }
      case 'choose': {
        const ed = editorByKey(a.getAttribute('data-key'));
        const i = Number(a.getAttribute('data-i'));
        ed.choice[i] = ed.choice[i] === false;
        ed.composed = DF.compose(ed.rows, ed.choice);
        ed.validation = null;
        if (a.getAttribute('data-key')[0] === 'p') renderRewrite(); else renderAuthor();
        break;
      }
      case 'recompose': {
        const ed = editorByKey(a.getAttribute('data-key'));
        if (ed.proposal !== null) setProposal(ed, ed.proposal);
        if (a.getAttribute('data-key')[0] === 'p') renderRewrite(); else renderAuthor();
        break;
      }
      case 'check': validateFor(idx); renderRewrite(); break;
      case 'apply': applyPara(idx); break;
      case 'skip': {
        const prev = w.paras.get(idx);
        w.paras.set(idx, { status: 'skipped', text: ctx.state.draft.paragraphs[idx].text, history: (prev && prev.history) || [], notes: (prev && prev.notes) || [], at: Date.now() });
        w.log.push({ at: Date.now(), paraIdx: idx, location: M.paraLocation(ctx.state.draft, ctx.state.draft.paragraphs[idx]), mode: '略過（保留原稿）', ai: false, before: '', after: '', warnings: [], notes: [] });
        editors.delete(idx); w.open.delete(idx); w.stale = !!w.current; ctx.persistSoon(); render();
        break;
      }
      case 'restore': {
        const prev = w.paras.get(idx);
        w.log.push({ at: Date.now(), paraIdx: idx, location: M.paraLocation(ctx.state.draft, ctx.state.draft.paragraphs[idx]), mode: '還原原稿', ai: false, before: prev ? prev.text : '', after: ctx.state.draft.paragraphs[idx].text, warnings: [], notes: [] });
        if (prev && prev.notes && prev.notes.length) w.paras.set(idx, { status: 'restored', text: ctx.state.draft.paragraphs[idx].text, history: prev.history || [], notes: prev.notes, at: Date.now() });
        else w.paras.delete(idx);
        editors.delete(idx); w.stale = !!w.current; ctx.persistSoon(); render();
        break;
      }
      case 'restore-all': {
        if (!(await ctx.confirmBox('把工作稿中所有已套用的改寫還原成原稿？（修訂紀錄會保留）', '全部還原'))) return;
        for (const [k, v] of w.paras) if (v.status === 'applied') { w.log.push({ at: Date.now(), paraIdx: k, location: M.paraLocation(ctx.state.draft, ctx.state.draft.paragraphs[k]), mode: '還原原稿', ai: false, before: v.text, after: ctx.state.draft.paragraphs[k].text, warnings: [], notes: [] }); w.paras.delete(k); }
        editors.clear(); w.current = null; w.stale = false; ctx.persistSoon(); render();
        break;
      }
      case 'recompute': recompute(); break;
      case 'export-work': exportWork(); break;
      case 'export-log': R.download(ctx.state.draft.name.replace(/\.[^.]+$/, '') + '_修訂紀錄.csv', RW.logCsv(w.log)); break;
      case 'ai-settings': openAiSettings(); break;
      case 'goto-apa': ctx.goto('apa'); break;
      case 'add-note': case 'note-add': {
        let text = a.getAttribute('data-text');
        const kind = a.getAttribute('data-kind') || 'p';
        const id = a.getAttribute('data-id');
        if (act === 'note-add') { const inp = a.parentNode.querySelector('input'); text = inp.value.trim(); if (!text) return; }
        addNote(kind, id, text);
        break;
      }
      case 'del-note': {
        const list = notesOf(a.getAttribute('data-kind'), a.getAttribute('data-id'));
        list.splice(Number(a.getAttribute('data-i')), 1);
        ctx.persistSoon(); render();
        break;
      }
      case 'unit-new': w.units.push(newUnit()); ctx.persistSoon(); renderAuthor(); break;
      case 'unit-del': if (await ctx.confirmBox('刪除這個段落草稿？', '刪除')) { w.units = w.units.filter(x => x !== u); unitEditors.delete(u.id); ctx.persistSoon(); renderAuthor(); } break;
      case 'unit-lock': u.topic = u.topic.trim(); u.locked = true; u.lockedAt = Date.now(); ctx.persistSoon(); renderAuthor(); break;
      case 'unit-unlock': u.locked = false; ctx.persistSoon(); renderAuthor(); break;
      case 'unit-scope': u.scope = RW.scopeCheck(u.topic, u.evidence, u.body); renderAuthor(); break;
      case 'unit-plan': unitAi(u, 'plan'); break;
      case 'unit-adopt-topic':
        if (u.plan && u.plan.topic_sentence_suggestion && (await ctx.confirmBox('用建議的措辭取代你的主題句？原句：「' + u.topic + '」', '採用'))) {
          u.notes.push('主題句原句：「' + u.topic + '」（已採用措辭建議）');
          u.topic = u.plan.topic_sentence_suggestion; u.plan.topic_sentence_suggestion = ''; ctx.persistSoon(); renderAuthor();
        }
        break;
      case 'unit-voice': unitAi(u, 'voice'); break;
      case 'unit-smooth': unitAi(u, 'smooth'); break;
      case 'unit-check': { a.disabled = true; a.textContent = '檢查中…'; await unitSimilarity(u); renderAuthor(); break; }
      case 'unit-take': {
        const ue = unitEditors.get(u.id);
        if (ue && ue.rows) { u.body = ue.composed; u.history = (u.history || []).concat([{ at: Date.now(), body: ue.base, mode: ue.ai ? ue.ai.mode : '' }]); unitEditors.delete(u.id); ctx.persistSoon(); renderAuthor(); }
        break;
      }
      case 'unit-discard': unitEditors.delete(u.id); renderAuthor(); break;
      case 'unit-copy': {
        const t = unitText(u);
        try { await navigator.clipboard.writeText(t); ctx.toast('已複製。'); } catch (err) { ctx.toast('無法使用剪貼簿，請手動選取複製。'); }
        break;
      }
      case 'unit-apply': {
        const target = u.link;
        const text = unitText(u);
        const sens = M.SENS[settingsLocked().sensitivity] || M.SENS.standard;
        const v = RW.validate(ctx.state.draft.paragraphs[target], text, { refEntries: ctx.state.draft.refEntries, sens, footnotes: ctx.state.draft.footnotes });
        const citeOnly = v.errors.length && v.errors.every(x => x.startsWith('移除了原有的引註'));
        if (v.errors.length && !citeOnly) { ctx.toast('無法套用：' + v.errors[0]); return; }
        if (citeOnly && !(await ctx.confirmBox(v.errors[0] + ' 確定原段落的這些引註不再需要（例如新版本已不使用該觀點）？這個決定會記入修訂紀錄。', '確認並繼續'))) return;
        if (citeOnly) v.warnings.push('使用者確認新版本不再使用原引註：' + v.removedCites.map(c => c.text.trim()).join('、'));
        if (!(await ctx.confirmBox('用這段草稿取代工作稿中的第 ' + (target + 1) + ' 段？' + (v.warnings.length ? '提醒：' + v.warnings.join('；') : ''), '套用'))) return;
        const prev = w.paras.get(target);
        w.paras.set(target, { status: 'applied', at: Date.now(), text: v.cleaned, history: ((prev && prev.history) || []).concat([{ at: Date.now(), text: workTextOf(target) }]), notes: ((prev && prev.notes) || []).concat(u.notes) });
        w.log.push({ at: Date.now(), paraIdx: target, location: M.paraLocation(ctx.state.draft, ctx.state.draft.paragraphs[target]), mode: '作者先寫（主題句由作者撰寫）', ai: !!(u.plan || (u.history || []).some(h => h.mode)), before: workTextOf(target), after: v.cleaned, warnings: v.warnings, notes: u.notes.slice() });
        w.stale = !!w.current; ctx.persistSoon(); render();
        ctx.toast('已套用到工作稿。');
        break;
      }
      default: break;
    }
  }

  function notesOf(kind, id) {
    const w = W();
    if (kind === 'u') return unitById(id).notes;
    const idx = Number(id);
    const ws = w.paras.get(idx);
    if (!ws) { const e = editorState(idx); e.notes = e.notes || []; return e.notes; }
    ws.notes = ws.notes || [];
    return ws.notes;
  }

  function addNote(kind, id, text) {
    const list = notesOf(kind, id);
    if (!list.includes(text)) list.push(text);
    ctx.persistSoon();
    render();
  }

  let persistTimer = null;
  function persistLater() { clearTimeout(persistTimer); persistTimer = setTimeout(ctx.persistSoon, 600); }

  function onInput(e) {
    const el = e.target;
    const k = el.getAttribute && el.getAttribute('data-w-input');
    if (!k) return;
    const idx = el.hasAttribute('data-para') ? Number(el.getAttribute('data-para')) : null;
    const u = el.hasAttribute('data-u') ? unitById(el.getAttribute('data-u')) : null;
    switch (k) {
      case 'composed': { const ed = editorState(idx); ed.composed = el.value; ed.manual = true; ed.validation = null; break; }
      case 'feedback': editorState(idx).feedback = el.value; break;
      case 'reason': editorState(idx).reason = el.value; break;
      case 'unit-topic': u.topic = el.value; persistLater(); break;
      case 'unit-evidence': u.evidence = el.value; persistLater(); break;
      case 'unit-body': u.body = el.value; persistLater(); break;
      case 'unit-feedback': u.feedback = el.value; persistLater(); break;
      case 'unit-purpose': u.purpose = el.value; persistLater(); break;
      default: break;
    }
  }

  function onChange(e) {
    const el = e.target;
    const k = el.getAttribute && el.getAttribute('data-w-input');
    if (!k) return;
    const idx = el.hasAttribute('data-para') ? Number(el.getAttribute('data-para')) : null;
    const u = el.hasAttribute('data-u') ? unitById(el.getAttribute('data-u')) : null;
    switch (k) {
      case 'mode': { const ed = editorState(idx); ed.mode = el.value; renderRewrite(); break; }
      case 'flag': { const ed = editorState(idx); const i = Number(el.getAttribute('data-i')); if (el.checked) ed.flagged.add(i); else ed.flagged.delete(i); break; }
      case 'override': editorState(idx).override = el.checked; break;
      case 'composed': { const ed = editorState(idx); ed.rows = DF.rows(ed.base, ed.composed); renderRewrite(); break; }
      case 'export-notes': W().exportNotes = el.checked; ctx.persistSoon(); break;
      case 'unit-link': u.link = el.value === '' ? null : Number(el.value); ctx.persistSoon(); renderAuthor(); break;
      case 'unit-flag': { const i = Number(el.getAttribute('data-i')); u.flagged = el.checked ? [...new Set(u.flagged.concat([i]))] : u.flagged.filter(x => x !== i); ctx.persistSoon(); break; }
      case 'unit-topic': case 'unit-body': case 'unit-evidence': renderAuthor(); break;
      default: break;
    }
  }

  function init(c) {
    ctx = c;
    if (!ctx.state.work) ctx.state.work = newWork();
    const view = $('#view-work');
    view.addEventListener('click', onClick);
    view.addEventListener('input', onInput);
    view.addEventListener('change', onChange);
    $('#dlg-ai').addEventListener('close', () => { if ($('#dlg-ai').returnValue === 'ok') { saveAiSettings(); render(); } });
    $('#ai-test').addEventListener('click', async () => {
      saveAiSettings();
      $('#ai-status').textContent = '連線測試中…';
      try { const r = await AI.ping(); $('#ai-status').textContent = '連線成功（' + r.model + '）。'; } catch (err) { $('#ai-status').textContent = err.message; }
    });
    $('#ai-forget').addEventListener('click', () => { AI.forget(); $('#ai-status').textContent = '已清除金鑰與 AI 設定。'; $('#ai-key').placeholder = 'sk-ant-…'; });
  }

  /** 結果頁「改寫此段」 */
  function openPara(idx) {
    const w = W();
    w.sub = 'rewrite';
    w.open.add(idx);
    w.extra.add(idx);
    render();
    const el = document.querySelector('.rw-card[data-para="' + idx + '"]');
    if (el) el.scrollIntoView({ block: 'start' });
  }

  /** 基準結果改變（重新比對）時呼叫：工作稿文字保留，但需要重算 */
  function baselineChanged() {
    const w = W();
    if (w.current) { w.current = null; w.stale = false; }
    editors.clear();
  }

  function reset() { editors.clear(); unitEditors.clear(); ctx.state.work = newWork(); }

  function serialize() {
    const w = W();
    return { paras: [...w.paras.entries()], log: w.log, units: w.units.map(u => Object.assign({}, u)), exportNotes: w.exportNotes, sub: w.sub, extra: [...w.extra] };
  }
  function restoreFrom(data) {
    const w = newWork();
    if (data) {
      w.paras = new Map(data.paras || []);
      w.log = data.log || [];
      w.units = data.units || [];
      w.exportNotes = !!data.exportNotes;
      w.sub = data.sub || 'rewrite';
      w.extra = new Set(data.extra || []);
    }
    ctx.state.work = w;
  }

  window.TCC.workspace = { init, render, openPara, baselineChanged, reset, serialize, restoreFrom, recompute, unitSimilarity, notesMap, _editors: editors };
  if (window.TCC_APP && window.TCC_APP.ctx) init(window.TCC_APP.ctx);
})();

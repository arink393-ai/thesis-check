/* 介面控制：上傳與擷取、設定、比對、結果左右對照、人工標記、匯出、清除與選擇性保存。 */
(function () {
  'use strict';
  const T = window.TCC;
  const tu = T.textutil, cit = T.citations, M = T.matcher, R = T.report, ST = T.store;
  const $ = (s, el) => (el || document).querySelector(s);
  const $$ = (s, el) => Array.from((el || document).querySelectorAll(s));
  const esc = tu.escapeHtml;
  const STATUS = M.STATUS;
  const fmtN = n => Number(n || 0).toLocaleString('zh-TW');
  const pct = (v, d) => (Number(v) || 0).toFixed(d === undefined ? 1 : d) + '%';

  const DEMO = {
    A: { dir: 'test-docs/scenario-A-zh/', draft: '草稿_國中英語學習動機研究.docx',
      sources: ['林志明_2019_國中學生英語學習動機之探討.pdf', '陳雅婷、王建國_2021_自我調整學習策略與英語閱讀理解.docx', 'Harper_2018_Sustaining_Motivation.pdf', '掃描檔範例_無文字層.pdf'] },
    B: { dir: 'test-docs/scenario-B-en/', draft: 'draft_peer_feedback_thesis.txt',
      sources: ['Harper_2018_Sustaining_Motivation.pdf', 'Okafor_Lindqvist_2020_SRL_review.txt'] },
    C: { dir: 'test-docs/scenario-C-apa/', draft: 'draft_apa_check_thesis.docx',
      sources: ['../scenario-B-en/Harper_2018_Sustaining_Motivation.pdf', '../scenario-B-en/Okafor_Lindqvist_2020_SRL_review.txt'], view: 'apa' },
  };
  const CAT_TABS = [['sim', '相似段落'], ['quote', '直接引語'], ['ref', '引註與參考文獻']];
  const KIND_LABEL = { heading: '標題', body: '內文', reference: '參考文獻', toc: '目錄' };
  const STATUS_CLASS = { '未處理': 's-todo' };

  const state = {
    draft: null, sources: [], busy: new Map(), raw: new Map(), keyInput: new Map(),
    settings: M.defaultSettings(), results: null, stale: false, reviews: new Map(),
    view: 'upload', tab: 'sim', filters: { src: '', chapter: '', type: '', status: '', prio: '', q: '', sort: 'score' },
    shown: 20, persist: false, running: false, restoring: false, work: null,
  };

  /* ---------- 小工具 ---------- */
  let toastTimer = null;
  function toast(msg, ms) {
    const el = $('#toast');
    el.textContent = msg;
    el.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.hidden = true; }, ms || 3600);
  }
  function confirmBox(msg, okText) {
    return new Promise(resolve => {
      const dlg = $('#dlg-confirm');
      $('#confirm-msg').textContent = msg;
      $('#confirm-ok').textContent = okText || '確定';
      dlg.returnValue = '';
      dlg.onclose = () => resolve(dlg.returnValue === 'ok');
      dlg.showModal();
    });
  }
  function docsById() {
    const m = new Map();
    if (state.draft) m.set(state.draft.id, state.draft);
    for (const s of state.sources) m.set(s.id, s);
    return m;
  }
  function failedDoc(name, role, err) {
    return { id: 'doc_f' + Math.random().toString(36).slice(2, 8), name, role, format: (name.split('.').pop() || '').toLowerCase(), status: 'failed',
      warnings: [{ level: 'error', code: 'exception', msg: '處理檔案時發生錯誤：' + (err && err.message ? err.message : err) }],
      paragraphs: [], stats: { paragraphs: 0, chars: 0, bodyUnits: 0 }, pageMode: 'none', pageCount: null, meta: {}, chapters: [], refEntries: [] };
  }
  function statusLabel(s) { return { ok: '擷取成功', partial: '部分擷取', failed: '擷取失敗' }[s] || s; }
  function statusIcon(s) { return { ok: '✓', partial: '!', failed: '✕' }[s] || ''; }
  function pageModeText(d) {
    if (d.status === 'failed') return '';
    if (d.format === 'pdf') return d.meta && d.meta.printed === 'labels' ? '頁碼：PDF 頁序＋頁碼標籤' : (d.meta && d.meta.printed === 'footer' ? '頁碼：PDF 頁序＋版面頁碼（推測）' : '頁碼：PDF 頁序');
    return { 'docx-rendered': '頁碼：依 Word 排版記錄推算', 'docx-manual': '頁碼：僅依手動分頁（不完整）', 'txt-ff': '頁碼：依分頁符號', none: '頁碼：無法確認，以段落定位' }[d.pageMode] || '';
  }

  /* ---------- 上傳與擷取 ---------- */
  async function addFiles(list, role) {
    let files = Array.from(list || []);
    if (!files.length) return;
    if (role === 'draft' && files.length > 1) { toast('草稿只能放一份，已使用第一個檔案。'); files = files.slice(0, 1); }
    for (const f of files) await addOne(f, role);
  }

  async function addOne(file, role, opts) {
    const tmp = 'busy_' + Math.random().toString(36).slice(2);
    state.busy.set(tmp, { name: file.name, role, done: 0, total: 0 });
    renderUpload();
    let doc;
    let bytes = null;
    try {
      bytes = await file.arrayBuffer();
      const fileLike = { name: file.name, type: file.type || '', arrayBuffer: async () => bytes.slice(0) };
      doc = await T.extract.extractFile(fileLike, role, { onProgress: (i, n) => { const b = state.busy.get(tmp); if (b) { b.done = i; b.total = n; updateBusy(tmp); } } });
    } catch (e) {
      console.error(e);
      doc = failedDoc(file.name, role, e);
    } finally {
      state.busy.delete(tmp);
    }
    state.raw.set(doc.id, { name: file.name, role, kind: 'file', bytes, type: file.type || '', keyInput: opts && opts.keyInput });
    if (opts && opts.keyInput !== undefined && opts.keyInput !== null) state.keyInput.set(doc.id, opts.keyInput);
    attachDoc(doc);
    return doc;
  }

  function addPasted(text, name, role, opts) {
    const doc = T.extract.extractPasted(text, name || '貼上的文字', role);
    if (!doc.paragraphs.length) { doc.status = 'failed'; doc.warnings.push({ level: 'error', code: 'empty', msg: '沒有可用的文字。' }); }
    state.raw.set(doc.id, { name: doc.name, role, kind: 'paste', text });
    if (opts && opts.keyInput !== undefined && opts.keyInput !== null) state.keyInput.set(doc.id, opts.keyInput);
    attachDoc(doc);
    return doc;
  }

  function attachDoc(doc) {
    if (doc.role === 'draft') {
      if (state.draft) {
        state.raw.delete(state.draft.id);
        const w = state.work;
        if (w && T.workspace && (w.paras.size || w.units.length) && !state.restoring) toast('已更換草稿，先前工作稿中的改寫與段落草稿已清除。');
        if (T.workspace && !state.restoring) T.workspace.reset();
      }
      if (T.apaview && !state.restoring) T.apaview.draftChanged();
      state.draft = doc;
    } else {
      state.sources.push(doc);
    }
    markDuplicates();
    refreshKeys();
    markStale();
    if (!state.restoring) { renderUpload(); renderSettings(); persistSoon(); }
  }

  function removeDoc(id) {
    if (state.draft && state.draft.id === id) { state.draft = null; if (T.workspace) T.workspace.reset(); }
    state.sources = state.sources.filter(s => s.id !== id);
    state.raw.delete(id);
    state.keyInput.delete(id);
    markDuplicates();
    refreshKeys();
    markStale();
    renderUpload(); renderSettings(); persistSoon();
  }

  function markDuplicates() {
    for (const s of state.sources) {
      s.dupOfDraft = !!(state.draft && s.textHash && s.textHash === state.draft.textHash);
    }
  }

  function refreshKeys() {
    const entries = state.draft ? state.draft.refEntries || [] : [];
    for (const s of state.sources) {
      if (s.status === 'failed') { s.sourceKey = null; continue; }
      if (state.keyInput.has(s.id)) {
        const v = state.keyInput.get(s.id);
        s.sourceKey = v && v.trim() ? cit.keyFromInput(v) : null;
        continue;
      }
      const head = sourceHead(s);
      s.sourceKey = cit.keyFromReferences(head, entries) || cit.keyFromFilename(s.name) || null;
    }
  }

  // 來源首頁文字（不含參考文獻區），用來比對草稿參考文獻的標題
  function sourceHead(s) {
    return s.paragraphs.filter(p => p.kind !== 'reference' && !p.refHeading).slice(0, 12).map(p => p.text).join('\n').slice(0, 3000);
  }

  function markStale() {
    if (state.results) state.stale = true;
  }

  /* ---------- 上傳畫面 ---------- */
  function fileCard(d) {
    const st = d.status;
    const fmt = (d.format || '').toUpperCase();
    const meta = [];
    if (st !== 'failed') {
      if (d.pageCount) meta.push(d.pageCount + ' 頁');
      meta.push(fmtN(d.stats.paragraphs) + ' 段');
      meta.push(fmtN(d.stats.bodyUnits) + ' 個比對單位');
      if (d.role === 'draft') {
        const chap = (d.chapters || []).filter(c => c.key !== 'front' || c.paras).length;
        meta.push(chap + ' 個章節');
        meta.push(d.refEntries.length + ' 筆參考文獻');
      }
      const pm = pageModeText(d);
      if (pm) meta.push(pm);
    }
    const warns = d.warnings.filter(w => w.level !== 'info' || ['no-chapters', 'page-printed', 'page-labels'].includes(w.code));
    if (d.dupOfDraft) warns.unshift({ level: 'warn', msg: '這份來源的內容與草稿完全相同，比對時會略過。' });
    let keyRow = '';
    if (d.role === 'source' && st !== 'failed') {
      const k = d.sourceKey;
      const val = state.keyInput.has(d.id) ? state.keyInput.get(d.id) : (k ? k.display : '');
      const basis = k ? M.keyBasisLabel(k.basis) : '尚未設定：無法判斷草稿是否已引用此來源';
      keyRow = '<div class="key-row"><label for="key-' + d.id + '">引註對應</label>' +
        '<input id="key-' + d.id + '" type="text" data-key="' + d.id + '" value="' + esc(val) + '" placeholder="作者，年份（例如：林志明，2019）">' +
        '<span class="basis' + (k ? '' : ' none') + '">' + esc(basis) + '</span></div>';
    }
    return '<article class="file-card st-' + st + '">' +
      '<div class="fc-head"><span class="fmt">' + esc(fmt || '?') + '</span><span class="fname">' + esc(d.name) + '</span>' +
      '<span class="st ' + st + '">' + statusIcon(st) + ' ' + statusLabel(st) + '</span></div>' +
      (meta.length ? '<p class="fc-meta">' + esc(meta.join('・')) + '</p>' : '') +
      (warns.length ? '<ul class="warns">' + warns.map(w => '<li class="' + w.level + '">' + esc(w.msg) + '</li>').join('') + '</ul>' : '') +
      keyRow +
      '<div class="fc-actions">' + (st !== 'failed' ? '<button type="button" class="btn small" data-action="preview" data-id="' + d.id + '">預覽擷取內容</button>' : '') +
      '<button type="button" class="btn small danger" data-action="remove" data-id="' + d.id + '">移除</button></div></article>';
  }

  function busyCard(id, b) {
    const ratio = b.total ? b.done / b.total : 0;
    return '<article class="file-card st-busy" data-busy="' + id + '"><div class="fc-head"><span class="fname">' + esc(b.name) + '</span>' +
      '<span class="st busy">擷取中' + (b.total ? '：第 ' + b.done + '／' + b.total + ' 頁' : '…') + '</span></div>' +
      '<div class="mini-bar"><span style="width:' + Math.round(ratio * 100) + '%"></span></div></article>';
  }

  function updateBusy(id) {
    const el = document.querySelector('[data-busy="' + id + '"]');
    const b = state.busy.get(id);
    if (!el || !b) return;
    el.outerHTML = busyCard(id, b);
  }

  function renderUpload() {
    const busy = [...state.busy.entries()];
    $('#draft-list').innerHTML = (state.draft ? fileCard(state.draft) : '') + busy.filter(([, b]) => b.role === 'draft').map(([id, b]) => busyCard(id, b)).join('');
    $('#source-list').innerHTML = state.sources.map(fileCard).join('') + busy.filter(([, b]) => b.role !== 'draft').map(([id, b]) => busyCard(id, b)).join('');
    const okDraft = state.draft && state.draft.status !== 'failed';
    const okSrc = state.sources.some(s => s.status !== 'failed' && !s.dupOfDraft);
    let hint = '';
    if (busy.length) hint = '正在擷取文字…';
    else if (!state.draft) hint = '請先加入論文草稿。';
    else if (!okDraft) hint = '草稿擷取失敗，請改用其他格式（例如 DOCX 或 TXT）。';
    else if (!okSrc) hint = '請加入至少一份可擷取文字的參考文獻。';
    else hint = '已準備好：草稿 1 份、來源 ' + state.sources.filter(s => s.status !== 'failed').length + ' 份可比對。';
    $('#upload-hint').textContent = hint;
    $('#btn-next').disabled = !(okDraft && okSrc) || busy.length > 0;
    $('#btn-apa-only').disabled = !okDraft || busy.length > 0;
    renderSteps();
  }

  /* ---------- 設定畫面 ---------- */
  function renderSettings() {
    const s = state.settings;
    $$('input[name=scope]').forEach(r => { r.checked = r.value === s.scope; });
    const box = $('#chapter-list');
    const chs = state.draft ? (state.draft.chapters || []).filter(c => c.paras > 0) : [];
    if (!state.draft) box.innerHTML = '<p class="muted">加入草稿後，這裡會列出偵測到的章節。</p>';
    else if (chs.length <= 1 && state.draft.headingMode === 'pattern' && !(state.draft.chapters || []).some(c => c.key !== 'front')) box.innerHTML = '<p class="muted">未偵測到章節標題，只能比對全文。</p>';
    else {
      const sel = new Set(s.chapters);
      box.innerHTML = chs.map(c => '<label><input type="checkbox" data-chapter="' + esc(c.key) + '"' + (sel.has(c.key) || !s.chapters.length ? ' checked' : '') + '> <span>' + esc(c.title) + '</span><span class="cmeta">' + c.paras + ' 段・' + fmtN(c.units) + ' 單位</span></label>').join('');
    }
    box.classList.toggle('off', s.scope !== 'chapters');
    $('#opt-refs').checked = s.excludeRefs;
    $('#opt-quotes').checked = s.excludeQuotes;
    $('#opt-common').checked = s.lowWeightCommon;
    $('#opt-methods').checked = s.lowWeightMethods;
    if (document.activeElement !== $('#opt-terms')) $('#opt-terms').value = (s.fixedTerms || []).join('\n');
    $('#opt-target').value = s.target;
    $('#opt-persist').checked = state.persist;
    $('#sens-list').innerHTML = Object.entries(M.SENS).map(([k, v]) => '<label><input type="radio" name="sens" value="' + k + '"' + (s.sensitivity === k ? ' checked' : '') + '>' +
      '<span>' + esc(v.label) + '<small>中文連續 ' + v.zh.verb + ' 字、英文連續 ' + v.en.verb + ' 詞視為逐字重合；片語重合需涵蓋相關句子 ' + Math.round(v.cov * 100) + '% 以上才列為局部改寫</small></span></label>').join('');
  }

  function readSettings() {
    const s = state.settings;
    const scope = $('input[name=scope]:checked');
    s.scope = scope ? scope.value : 'all';
    s.chapters = $$('#chapter-list input[data-chapter]').filter(c => c.checked).map(c => c.getAttribute('data-chapter'));
    s.excludeRefs = $('#opt-refs').checked;
    s.excludeQuotes = $('#opt-quotes').checked;
    s.lowWeightCommon = $('#opt-common').checked;
    s.lowWeightMethods = $('#opt-methods').checked;
    s.fixedTerms = $('#opt-terms').value.split(/\n+/).map(x => x.trim()).filter(Boolean);
    const t = Number($('#opt-target').value);
    s.target = t > 0 && t <= 100 ? t : 20;
    const sens = $('input[name=sens]:checked');
    s.sensitivity = sens ? sens.value : 'standard';
  }

  /* ---------- 比對 ---------- */
  function setProgress(p, msg) {
    const card = $('#run-progress');
    card.hidden = false;
    $('.bar span', card).style.width = p + '%';
    $('.bar', card).setAttribute('aria-valuenow', String(p));
    $('.pmsg', card).textContent = msg || '';
  }

  async function runComparison() {
    if (state.running) return;
    if (!state.draft || state.draft.status === 'failed') { toast('請先加入可擷取文字的論文草稿。'); goto('upload'); return; }
    const usable = state.sources.filter(s => s.status !== 'failed' && !s.dupOfDraft);
    if (!usable.length) { toast('請至少加入一份可擷取文字的參考文獻。'); goto('upload'); return; }
    readSettings();
    if (state.settings.scope === 'chapters' && !state.settings.chapters.length) { toast('請至少勾選一個章節，或改選「全文」。'); return; }
    state.running = true;
    $('#btn-run').disabled = true;
    setProgress(1, '準備中…');
    try {
      const passed = state.sources.filter(s => !s.dupOfDraft);
      const res = await M.run(state.draft, passed, state.settings, setProgress);
      const dups = state.sources.filter(s => s.dupOfDraft);
      if (dups.length) res.warnings.unshift('以下來源與草稿內容完全相同，已略過：' + dups.map(d => d.name).join('、'));
      state.results = res;
      state.stale = false;
      if (T.workspace) T.workspace.baselineChanged();
      state.tab = 'sim';
      state.shown = 20;
      state.filters = { src: '', chapter: '', type: '', status: '', prio: '', q: '', sort: 'score' };
      goto('results');
      persistSoon();
    } catch (e) {
      console.error(e);
      toast('比對時發生錯誤：' + (e && e.message ? e.message : e), 6000);
    } finally {
      state.running = false;
      $('#btn-run').disabled = false;
      setTimeout(() => { $('#run-progress').hidden = true; }, 600);
    }
  }

  /* ---------- 結果 ---------- */
  function reviewOf(it) { return state.reviews.get(it.fingerprint) || { status: '未處理', note: '' }; }

  function renderResults() {
    const res = state.results;
    $('#results-empty').hidden = !!res;
    $('#results-body').hidden = !res;
    if (!res) return;
    renderRatio();
    renderSummary();
    renderCoverage();
    renderTabs();
    renderFilters();
    renderItems();
  }

  function renderRatio() {
    const r = state.results.ratio;
    const target = state.results.settings.target || 20;
    const over = r.pct >= target;
    const b = r.breakdown;
    const seg = (v, c) => v > 0 ? '<span class="' + c + '" style="width:' + Math.max(0.6, v).toFixed(2) + '%"></span>' : '';
    const maxSrc = Math.max(1, ...r.perSource.map(x => x.pct));
    $('#ratio-card').innerHTML =
      '<h3>整體相似比例</h3>' +
      '<div class="ratio-top"><span class="ratio-num ' + (over ? 'over' : 'under') + '">' + pct(r.pct) + '</span>' +
      '<span class="target-chip ' + (over ? 'over' : 'under') + '">' + (over ? '達到或超過' : '低於') + ' ' + target + '% 目標</span></div>' +
      '<p class="ratio-def">＝ 被相似項目涵蓋的草稿文字 ' + fmtN(r.numerator) + ' ÷ 納入比對的草稿文字 ' + fmtN(r.denominator) + '（比對單位：中文每字、英文每詞各 1）。同一處文字對到多份來源只算一次；已排除的內容不在分母內。</p>' +
      '<div class="stack" aria-hidden="true">' + seg(b.verbatim.pct, 'c-verb') + seg(b.paraphrase.pct, 'c-para') + seg(b.common.pct, 'c-common') + seg(b.keep.pct, 'c-keep') + '</div>' +
      '<div class="legend"><span><i class="c-verb"></i>逐字重合 ' + pct(b.verbatim.pct) + '</span><span><i class="c-para"></i>局部改寫 ' + pct(b.paraphrase.pct) + '</span>' +
      '<span><i class="c-common"></i>常見用語 ' + pct(b.common.pct) + '</span><span><i class="c-keep"></i>需保留文字 ' + pct(b.keep.pct) + '</span></div>' +
      (r.perSource.length ? '<div class="src-bars">' + r.perSource.map(x => '<div class="src-bar"><span class="nm" title="' + esc(x.name) + '">' + esc(x.name) + '</span>' +
        '<span class="tr"><span style="width:' + (x.pct / maxSrc * 100).toFixed(1) + '%"></span></span><span class="pc">' + pct(x.pct) + '</span></div>').join('') +
        '<p class="note">各來源分別計算，加總可能超過整體比例。</p></div>' : '') +
      '<button type="button" class="btn small btn-open-work' + (over ? ' primary' : '') + '" data-action="goto" data-view="work">' + (over ? '前往段落改寫（依貢獻排序）' : '前往改寫與修訂') + '</button>';
  }

  function renderSummary() {
    const res = state.results;
    const items = res.items;
    const n = c => items.filter(x => x.cat === c).length;
    const done = items.filter(x => reviewOf(x).status !== '未處理').length;
    $('#summary-card').innerHTML =
      '<h3>審閱進度</h3>' +
      '<div class="count-grid">' + CAT_TABS.map(([k, l]) => '<div class="count"><b>' + n(k) + '</b><span>' + l + '</span></div>').join('') + '</div>' +
      '<p class="progress-line">已標記 ' + done + '／' + items.length + ' 筆' + (state.stale ? '・<strong>文件或設定已變更，結果可能過時</strong>' : '') + '</p>' +
      '<div class="export-row">' +
      '<button type="button" class="btn small primary" data-action="export-items">匯出審閱清單 CSV</button>' +
      '<button type="button" class="btn small" data-action="export-summary">匯出比對摘要 CSV</button>' +
      '<button type="button" class="btn small" data-action="rerun">' + (state.stale ? '重新比對' : '以相同設定重新比對') + '</button></div>' +
      '<p class="note">比對時間：' + esc(new Date(res.createdAt).toLocaleString('zh-TW')) + '。標記與註記只存在這個瀏覽器' + (state.persist ? '（已開啟保存）' : '，關閉頁面前請先匯出') + '。</p>';
  }

  function renderCoverage() {
    const res = state.results;
    const cov = res.coverage;
    const rows = cov.files.map(f => {
      const role = f.role === 'draft' ? '草稿' : '來源';
      const pages = f.pages ? f.pages + ' 頁' : '—';
      const inc = f.status === 'failed' ? '未納入（擷取失敗）' : (f.included ? '已納入' : '未納入');
      return '<tr><td>' + role + '</td><td>' + esc(f.name) + '</td><td>' + esc((f.format || '').toUpperCase()) + '</td><td>' + statusLabel(f.status) + '・' + inc + '</td>' +
        '<td>' + pages + '・' + fmtN(f.paragraphs) + ' 段</td><td>' + esc(f.key || (f.role === 'draft' ? '—' : '未設定')) + '</td>' +
        '<td class="warnings">' + esc(f.warnings.join('；')) + '</td></tr>';
    }).join('');
    const ex = cov.excluded;
    const sens = M.SENS[res.settings.sensitivity] || M.SENS.standard;
    $('#coverage-body').innerHTML =
      '<div class="table-wrap"><table class="cov-table"><thead><tr><th>角色</th><th>檔名</th><th>格式</th><th>狀態</th><th>頁數／段落</th><th>對應引註</th><th>警告</th></tr></thead><tbody>' + rows + '</tbody></table></div>' +
      '<div class="cov-block"><h4>排除項目（不計入分母與分子）</h4><ul>' +
      '<li>參考文獻列表：' + (res.settings.excludeRefs ? '草稿 ' + ex.refs.paras + ' 段（' + fmtN(ex.refs.units) + ' 單位）與各來源的參考文獻區' : '未排除') + '</li>' +
      '<li>已標示的直接引語：' + (res.settings.excludeQuotes ? ex.quotes.count + ' 處（' + fmtN(ex.quotes.units) + ' 單位），仍列在「直接引語」檢查' : '未排除') + '</li>' +
      '<li>未選取的章節：' + (res.settings.scope === 'chapters' ? ex.chapters.paras + ' 段（' + fmtN(ex.chapters.units) + ' 單位）' + (ex.chapters.titles.length ? '：' + esc(ex.chapters.titles.join('、')) : '') : '無（比對全文）') + '</li>' +
      '<li>章節標題 ' + ex.headings + ' 個、目錄 ' + ex.toc + ' 行不比對；文內引註文字（如「（林志明，2019）」）不計入比對單位。</li></ul></div>' +
      '<div class="cov-block"><h4>計算方式</h4><ul>' +
      '<li>比對時忽略標點、空白、大小寫與全形／半形差異；零寬字元等隱藏字元不影響結果。</li>' +
      '<li>逐字重合：中文連續 ' + sens.zh.verb + ' 字、英文連續 ' + sens.en.verb + ' 詞以上完全相同。</li>' +
      '<li>局部改寫：同一句（或相鄰句）中有多個重合片語（中文 ' + sens.zh.mml + ' 字、英文 ' + sens.en.mml + ' 詞以上），且涵蓋該句 ' + Math.round(sens.cov * 100) + '% 以上；換字、調整語序後仍貼近來源的句子會被列出。</li>' +
      '<li>引註檢查：在相似文字的同句、前一句、後一句尋找對應來源（作者＋年份）的文內引註，同段其他位置的引註另外標示。</li>' +
      '<li>排序權重（常見用語、方法章、附近是否有引註）只影響清單排序，不影響相似比例。</li>' +
      '<li>未啟用：語意比對、中英跨語比對、掃描檔 OCR。</li></ul></div>' +
      (res.warnings.length ? '<div class="cov-block"><h4>提醒</h4><ul>' + res.warnings.map(w => '<li>' + esc(w) + '</li>').join('') + '</ul></div>' : '');
  }

  function renderTabs() {
    const items = state.results.items;
    $('#tabs').innerHTML = CAT_TABS.map(([k, l]) => '<button type="button" class="tab" role="tab" data-action="tab" data-tab="' + k + '" aria-selected="' + (state.tab === k) + '">' + l +
      '<span class="n">' + items.filter(x => x.cat === k).length + '</span></button>').join('');
  }

  function tabItems() { return state.results.items.filter(x => x.cat === state.tab); }

  function renderFilters() {
    const items = tabItems();
    const f = state.filters;
    const opts = (vals, cur, all) => '<option value="">' + (all || '全部') + '</option>' + vals.map(([v, l]) => '<option value="' + esc(v) + '"' + (v === cur ? ' selected' : '') + '>' + esc(l) + '</option>').join('');
    const srcs = [...new Set(items.map(x => x.srcName || '（無來源）'))].map(v => [v, v]);
    const chs = [];
    const seen = new Set();
    for (const x of items.slice().sort((a, b) => (a.paraIdx || 0) - (b.paraIdx || 0))) if (x.chapterKey && !seen.has(x.chapterKey)) { seen.add(x.chapterKey); chs.push([x.chapterKey, x.chapter]); }
    const types = [...new Set(items.map(x => x.typeLabel))].map(v => [v, v]);
    const sel = name => $('select[data-filter="' + name + '"]');
    sel('src').innerHTML = opts(srcs, f.src);
    sel('chapter').innerHTML = opts(chs, f.chapter);
    sel('type').innerHTML = opts(types, f.type);
    sel('status').innerHTML = opts(STATUS.map(s => [s, s]), f.status);
    sel('prio').value = f.prio;
    sel('sort').value = f.sort;
    const q = $('input[data-filter="q"]');
    if (document.activeElement !== q) q.value = f.q;
  }

  function filteredItems() {
    const f = state.filters;
    const q = f.q.trim().toLowerCase();
    let list = tabItems().filter(x => {
      if (f.src && (x.srcName || '（無來源）') !== f.src) return false;
      if (f.chapter && x.chapterKey !== f.chapter) return false;
      if (f.type && x.typeLabel !== f.type) return false;
      if (f.status && reviewOf(x).status !== f.status) return false;
      if (f.prio && x.priority !== f.prio) return false;
      if (q) {
        const hay = ((x.draftText || '') + ' ' + (x.reasons || []).join(' ') + ' ' + (x.srcName || '') + ' ' + (reviewOf(x).note || '')).toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
    const pr = { high: 0, mid: 1, low: 2 };
    if (f.sort === 'order') list.sort((a, b) => (a.paraIdx || 0) - (b.paraIdx || 0) || (a.draftChars ? a.draftChars[0] : 0) - (b.draftChars ? b.draftChars[0] : 0));
    else if (f.sort === 'src') list.sort((a, b) => (a.srcName || '').localeCompare(b.srcName || '', 'zh-Hant') || (a.paraIdx || 0) - (b.paraIdx || 0));
    else list.sort((a, b) => pr[a.priority] - pr[b.priority] || (b.weight ? b.weight.score : 0) - (a.weight ? a.weight.score : 0) || (a.paraIdx || 0) - (b.paraIdx || 0));
    return list;
  }

  function marked(text, segs) {
    const n = text.length;
    if (!n) return '';
    const cls = new Array(n).fill('');
    for (const s of segs) {
      for (let i = Math.max(0, s.s); i < Math.min(n, s.e); i++) cls[i] = cls[i] ? cls[i] + ' m-' + s.kind : 'm-' + s.kind;
    }
    let out = '';
    let i = 0;
    while (i < n) {
      let j = i + 1;
      while (j < n && cls[j] === cls[i]) j++;
      const chunk = esc(text.slice(i, j));
      out += cls[i] ? '<mark class="' + cls[i] + '">' + chunk + '</mark>' : chunk;
      i = j;
    }
    return out;
  }

  function citeSegs(paraIdx) {
    const p = state.draft && state.draft.paragraphs[paraIdx];
    if (!p) return [];
    return (p.citations || []).filter(c => c.kind !== 'locator').map(c => ({ s: Math.min(c.start, c.groupStart), e: c.groupEnd, kind: 'cite' }));
  }

  function itemCard(it) {
    const rv = reviewOf(it);
    const docs = docsById();
    const src = it.srcDocId ? docs.get(it.srcDocId) : null;
    const typeCls = it.cat === 'ref' ? 't-ref' : 't-' + it.type;
    const prio = { high: '高', mid: '中', low: '低' }[it.priority] || '';
    const tagLabels = { longRun: '長句重合', nearCopy: '只替換少數詞語', sameOrder: '沿用來源論述順序', keepText: '含需保留文字', instrument: '研究工具題項' };
    const tags = (it.tags || []).map(t => tagLabels[t] ? '<span class="badge tag">' + tagLabels[t] + '</span>' : '').join('');
    // 草稿側
    const dSegs = (it.draftHl || []).concat(it.draftCommon || []);
    if (it.cat !== 'ref') for (const c of citeSegs(it.paraIdx)) dSegs.push(c);
    const draftSide = '<section class="side"><h4>草稿</h4><p class="loc">' + esc(it.draftLocation || '') + '</p>' +
      '<div class="para-text">' + marked(it.draftText || '', dSegs) + '</div></section>';
    // 來源側
    let srcSide;
    if (it.cat === 'ref') {
      srcSide = '<section class="side"><h4>參考文獻核對</h4><p class="loc">' + esc(it.typeLabel) + '</p><div class="none">' + esc(it.reasons[1] || '') + '</div></section>';
    } else if (src && it.sourceParas && it.sourceParas.length) {
      srcSide = '<section class="side"><h4>來源 <span class="item-src">' + esc(src.name) + '</span></h4><p class="loc">' + esc(it.srcLocation || '') + '</p>' +
        it.sourceParas.map(sp => '<div class="para-text">' + marked(src.paragraphs[sp.idx].text, sp.hl || []) + '</div>').join('') + '</section>';
    } else {
      srcSide = '<section class="side"><h4>來源</h4><p class="none">未在已上傳的來源中找到相同文字。</p></section>';
    }
    // 指標
    let metrics = '';
    const m = it.metrics || {};
    if (it.cat === 'sim') {
      const unit = it.lane === 'en' ? '詞' : '字';
      metrics = '最長連續 ' + m.longest + ' ' + unit + '・重合 ' + m.tiled + ' ' + unit + '・涵蓋相關句子 ' + Math.round((m.coverage || 0) * 100) + '%' +
        '・排序分數 ' + it.weight.score + (it.weight.factors.length ? '（' + it.weight.factors.map(x => x.label + ' ×' + x.v.toFixed(2)).join('、') + '）' : '');
    }
    const sug = it.suggestion;
    const btns = STATUS.map(s => '<button type="button" class="sbtn' + (s === sug ? ' suggested' : '') + '" aria-pressed="' + (rv.status === s) + '" data-action="status" data-fp="' + esc(it.fingerprint) + '" data-status="' + esc(s) + '">' + esc(s) + '</button>').join('');
    return '<article class="item' + (rv.status !== '未處理' ? ' done' : '') + '" data-id="' + esc(it.id) + '">' +
      '<header class="item-head"><span class="item-id">#' + esc(it.id) + '</span><span class="badge ' + typeCls + '">' + esc(it.typeLabel) + '</span>' +
      (prio ? '<span class="badge p-' + it.priority + '">優先度 ' + prio + '</span>' : '') + tags +
      (it.srcName ? '<span class="item-src">' + esc(it.srcName) + '</span>' : '') +
      '<span class="item-status ' + (STATUS_CLASS[rv.status] || '') + '">' + esc(rv.status) + '</span></header>' +
      '<div class="compare">' + draftSide + srcSide + '</div>' +
      '<div class="item-body"><div class="why"><h5>值得回查的原因</h5><ul>' + (it.reasons || []).map(r => '<li>' + esc(r) + '</li>').join('') + '</ul>' +
      (metrics ? '<p class="metrics">' + esc(metrics) + '</p>' : '') +
      (it.cat === 'sim' ? '<p><button type="button" class="btn small" data-action="rewrite-para" data-para="' + it.paraIdx + '">改寫此段</button></p>' : '') + '</div>' +
      '<div class="review"><h5>處理狀態（系統建議：' + esc(sug) + '）</h5><div class="status-btns" role="group" aria-label="處理狀態">' + btns + '</div>' +
      '<textarea data-note="' + esc(it.fingerprint) + '" placeholder="審閱註記（只存在本機，可隨 CSV 匯出）">' + esc(rv.note || '') + '</textarea></div></div></article>';
  }

  function renderItems() {
    const list = filteredItems();
    const shown = list.slice(0, state.shown);
    const box = $('#item-list');
    box.innerHTML = shown.length ? shown.map(itemCard).join('') : '<div class="card empty">沒有符合條件的項目。</div>';
    $('#btn-more').hidden = list.length <= state.shown;
    $('#filter-count').textContent = '顯示 ' + shown.length + '／' + list.length + ' 筆';
    // 捲動到第一個標示處
    requestAnimationFrame(() => {
      for (const el of $$('.para-text', box)) {
        const mk = el.querySelector('mark.m-verb, mark.m-phrase, mark.m-quote, mark.m-cite');
        if (mk && el.scrollHeight > el.clientHeight) el.scrollTop = Math.max(0, mk.offsetTop - el.offsetTop - 24);
      }
    });
  }

  function setStatus(fp, status) {
    const rv = state.reviews.get(fp) || { status: '未處理', note: '' };
    rv.status = status;
    rv.t = Date.now();
    state.reviews.set(fp, rv);
    const it = state.results.items.find(x => x.fingerprint === fp);
    const card = it ? document.querySelector('.item[data-id="' + CSS.escape(it.id) + '"]') : null;
    if (card) {
      card.classList.toggle('done', status !== '未處理');
      $$('.sbtn', card).forEach(b => b.setAttribute('aria-pressed', String(b.getAttribute('data-status') === status)));
      const st = $('.item-status', card);
      st.textContent = status;
      st.className = 'item-status ' + (STATUS_CLASS[status] || '');
    }
    renderSummary();
    persistSoon();
  }

  /* ---------- 匯出 ---------- */
  function baseName() {
    const n = state.draft ? state.draft.name.replace(/\.[^.]+$/, '') : '論文';
    const d = new Date();
    const pad = x => String(x).padStart(2, '0');
    return n + '_' + d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate());
  }
  function exportItems() {
    if (!state.results) return;
    R.download('審閱清單_' + baseName() + '.csv', R.itemsCsv(state.results, state.reviews, docsById()));
  }
  function exportSummary() {
    if (!state.results) return;
    R.download('比對摘要_' + baseName() + '.csv', R.summaryCsv(state.results, docsById()));
  }

  /* ---------- 對話框 ---------- */
  let pasteRole = 'source';
  function openPaste(role) {
    pasteRole = role;
    $('#dlg-paste-title').textContent = role === 'draft' ? '貼上論文草稿' : '貼上參考文獻';
    $('#paste-name').value = '';
    $('#paste-text').value = '';
    const dlg = $('#dlg-paste');
    dlg.returnValue = '';
    dlg.showModal();
    $('#paste-text').focus();
  }

  function openPreview(id) {
    const d = docsById().get(id);
    if (!d) return;
    $('#dlg-preview-title').textContent = '擷取內容預覽：' + d.name;
    const max = 400;
    const rows = d.paragraphs.slice(0, max).map(p => {
      const kind = p.kind === 'heading' && p.heading ? '標題 ' + (p.heading.level || '') : (KIND_LABEL[p.kind] || p.kind);
      const extra = [];
      if (p.blockQuote) extra.push('區塊引文');
      if (p.keep) extra.push(p.keep.label);
      if (p.inTable) extra.push('表格');
      const page = d.format === 'pdf' ? 'p.' + p.page + (p.printedPage ? '（' + p.printedPage + '）' : '') : (p.page ? '約 p.' + p.page : '');
      return '<div class="pv-row"><div class="pv-meta"><span class="pv-kind ' + p.kind + '">' + esc(kind) + '</span><br>第 ' + (p.idx + 1) + ' 段<br>' + esc(page) + (extra.length ? '<br>' + esc(extra.join('、')) : '') + '</div>' +
        '<div class="pv-text ' + p.kind + '">' + esc(p.text) + '</div></div>';
    }).join('');
    $('#preview-body').innerHTML = (d.warnings.length ? '<ul class="warns">' + d.warnings.map(w => '<li class="' + w.level + '">' + esc(w.msg) + '</li>').join('') + '</ul>' : '') +
      rows + (d.paragraphs.length > max ? '<p class="note">只顯示前 ' + max + ' 段（共 ' + d.paragraphs.length + ' 段）。</p>' : '');
    $('#dlg-preview').showModal();
  }

  function openFeatures() {
    const on = ['上傳 PDF／DOCX／TXT 與貼上文字，在本機擷取', '掃描檔、亂碼、頁碼無法確認的提示', '保留檔名、章節、段落與頁碼（PDF 頁序與版面頁碼）',
      '逐字重合比對', '片語重合／局部改寫比對（含調整語序）', '常見用語、方法章與固定術語降低排序權重', '左右對照與標亮',
      '引註檢查（同句、前後句、同段）', '直接引語檢查（引註、頁碼、在來源中的位置）', '文內引註與參考文獻雙向核對',
      '逐筆標記處理狀態與審閱註記', 'CSV 匯出（審閱清單、比對摘要）', '清除文件與結果、選擇性保存在本機'];
    on.push('相似率門檻（預設 20%）與依貢獻排序的段落改寫', '原段落／相似來源／改寫建議並排，逐句採用', '工作稿與還原、以相同設定重算並顯示前後比例',
      '撰寫模式：初稿改寫（指導前初稿語氣）、保留作者語氣、適度修順（第二輪）', '作者先寫：主題句由你撰寫並鎖定', '改寫驗證：引註、數據、術語、引語、隱藏字元、強調語氣',
      '匯出 Word 工作稿（可附私人審閱註記）與修訂紀錄 CSV', 'AI 改寫建議（選用：自備 Claude API 金鑰，每次送出前徵求同意）');
    on.push('APA 7 文內引註檢查：作者與年份、兩位與三位以上作者、et al.、a／b、同括號排序、頁碼寫法、中文全形標點',
      'APA 7 直接引語：頁碼或定位資訊、40 字以上改用區塊引文、區塊引文的引號與句點', 'APA 7 參考文獻：依類型檢查必要資訊（缺漏標「待確認」不代填）、DOI 格式、凸排、斜體、大小寫、排序',
      '文內引註與參考文獻雙向核對（含個人通訊等例外）', '版面：邊界、行距、首行縮排、段落間距、對齊、頁碼；可改用校系規範',
      '標題層級（跳級、編號連續、Word 標題樣式、APA 第 1–3 級格式）與表圖（編號、標題位置與格式、正文提及）',
      '一鍵套用可確定的修正，匯出 APA 修正版 DOCX、變更紀錄與問題清單 CSV（原檔不變）', '分開顯示「本次比對相似率」與「尚待確認的 APA 問題」');
    const off = ['語意比對（換字、同義改寫）：若需外部 API，啟用前會先徵求同意', '中英跨語比對（進階）', '掃描檔 OCR', '簡繁轉換比對',
      '40 字以上引文自動轉成區塊引文、移動表圖標題位置（需拆段或移段，請在 Word 中調整）', '封面格式檢查（依校系規範）'];
    $('#dlg-info-title').textContent = '功能狀態';
    $('#info-body').innerHTML = '<div class="feat-grid"><div><h4>已啟用</h4><ul>' + on.map(x => '<li class="on"><span class="dot">✓</span><span>' + esc(x) + '</span></li>').join('') + '</ul></div>' +
      '<div><h4>尚未啟用</h4><ul>' + off.map(x => '<li class="off"><span class="dot">–</span><span>' + esc(x) + '</span></li>').join('') + '</ul></div></div>' +
      '<p class="note">所有已啟用的功能都在瀏覽器本機執行，文件不會上傳。</p>';
    $('#dlg-info').showModal();
  }

  function openPhrases() {
    $('#dlg-info-title').textContent = '內建學術常用語（降低排序權重用）';
    $('#info-body').innerHTML = '<h4>中文（' + T.phrases.ZH.length + '）</h4><div class="phrase-cloud">' + T.phrases.ZH.map(p => '<span>' + esc(p) + '</span>').join('') + '</div>' +
      '<h4 style="margin-top:14px">英文（' + T.phrases.EN.length + '）</h4><div class="phrase-cloud">' + T.phrases.EN.map(p => '<span>' + esc(p) + '</span>').join('') + '</div>' +
      '<p class="note">另含「如表 1 所示」「t(58) = 2.31」等句型。可在「固定術語」加入自己的研究變項或正式名稱。</p>';
    $('#dlg-info').showModal();
  }

  /* ---------- 範例、清除、保存 ---------- */
  async function loadDemo(sc) {
    const d = DEMO[sc];
    const note = $('#demo-note');
    if (location.protocol === 'file:') {
      note.textContent = '以檔案方式開啟時，瀏覽器不允許自動讀取範例；請從 test-docs 資料夾把檔案拖曳進來。';
      return;
    }
    if ((state.draft || state.sources.length) && !(await confirmBox('載入範例會取代目前的草稿與參考文獻，確定嗎？', '載入範例'))) return;
    state.draft = null; state.sources = []; state.raw.clear(); state.keyInput.clear(); state.results = null; state.stale = false;
    renderUpload();
    note.textContent = '載入中…';
    try {
      const get = async (path, role) => {
        const name = path.split('/').pop();
        const r = await fetch(d.dir + path.split('/').map(x => (x === '..' ? x : encodeURIComponent(x))).join('/'));
        if (!r.ok) throw new Error(name + '（HTTP ' + r.status + '）');
        const blob = await r.blob();
        return addOne(new File([blob], name, { type: blob.type }), role);
      };
      await get(d.draft, 'draft');
      for (const s of d.sources) await get(s, 'source');
      note.textContent = '已載入情境 ' + sc + '。' + (d.view === 'apa' ? '可按「只檢查 APA 格式」，或先完成比對再到第 5 步。' : '');
    } catch (e) {
      note.textContent = '無法載入範例：' + e.message;
    }
  }

  async function clearAll() {
    if (!(await confirmBox('這會從畫面與這個瀏覽器中刪除所有上傳的文件、比對結果、審閱標記、工作稿、段落草稿、APA 檢查的處理狀態與規範設定、保存的進度與 AI 金鑰（無法復原）。若需要保留，請先匯出 CSV 或 Word 檔。', '全部清除'))) return;
    state.draft = null; state.sources = []; state.raw.clear(); state.keyInput.clear(); state.results = null; state.stale = false;
    state.reviews.clear(); state.settings = M.defaultSettings(); state.persist = false;
    if (T.workspace) T.workspace.reset();
    if (T.apaview) T.apaview.reset();
    if (T.ai) T.ai.forget();
    await ST.wipe();
    ST.clearLocal();
    renderAll();
    goto('upload');
    toast('已清除所有文件、結果與保存的進度。');
  }

  let saveTimer = null;
  function persistSoon() {
    if (!state.persist || state.restoring) return;
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveNow, 700);
  }
  async function saveNow() {
    if (!state.persist) return;
    const ordered = [];
    if (state.draft && state.raw.has(state.draft.id)) ordered.push([state.draft.id, state.raw.get(state.draft.id)]);
    for (const s of state.sources) if (state.raw.has(s.id)) ordered.push([s.id, state.raw.get(s.id)]);
    const files = ordered.map(([id, r]) => ({ name: r.name, role: r.role, kind: r.kind, bytes: r.bytes || null, text: r.text || null, type: r.type || '',
      keyInput: state.keyInput.has(id) ? state.keyInput.get(id) : null }));
    try {
      await ST.save({ v: 1, savedAt: Date.now(), files, settings: state.settings, reviews: [...state.reviews.entries()], hadResults: !!state.results,
        work: T.workspace && state.work ? T.workspace.serialize() : null, apa: T.apaview && state.apa ? T.apaview.serialize() : null });
    } catch (e) {
      console.warn(e);
      toast('無法保存到瀏覽器（' + e.message + '），請改用匯出 CSV。');
    }
  }

  async function restore() {
    if (!ST.flag()) return;
    let data = null;
    try { data = await ST.load(); } catch (e) { data = null; }
    state.persist = true;
    if (!data || !data.files || !data.files.length) { renderSettings(); return; }
    state.restoring = true;
    toast('正在載入上次保存的工作進度…', 8000);
    try {
      state.settings = Object.assign(M.defaultSettings(), data.settings || {});
      state.reviews = new Map(data.reviews || []);
      for (const f of data.files) {
        const opts = { keyInput: f.keyInput };
        if (f.kind === 'paste') addPasted(f.text || '', f.name, f.role, opts);
        else if (f.bytes) await addOne(new File([f.bytes], f.name, { type: f.type || '' }), f.role, opts);
      }
    } finally {
      state.restoring = false;
    }
    if (T.workspace) T.workspace.restoreFrom(data.work);
    if (T.apaview) T.apaview.restoreFrom(data.apa);
    renderAll();
    if (data.hadResults) await runComparison();
    toast('已載入上次保存的工作進度。');
  }

  /* ---------- 導覽 ---------- */
  function goto(view) {
    state.view = view;
    for (const v of ['upload', 'settings', 'results', 'work', 'apa']) $('#view-' + v).hidden = v !== view;
    if (view === 'settings') renderSettings();
    if (view === 'results') renderResults();
    if (view === 'work' && T.workspace) T.workspace.render();
    if (view === 'apa' && T.apaview) T.apaview.render();
    renderSteps();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }
  function renderSteps() {
    $$('.step').forEach(b => {
      const v = b.getAttribute('data-view');
      if (v === state.view) b.setAttribute('aria-current', 'step'); else b.removeAttribute('aria-current');
    });
  }
  function renderAll() {
    renderUpload();
    renderSettings();
    renderResults();
  }

  /* ---------- 事件 ---------- */
  function bind() {
    document.addEventListener('click', async e => {
      const a = e.target.closest('[data-action]');
      if (!a) return;
      const act = a.getAttribute('data-action');
      switch (act) {
        case 'goto': {
          const v = a.getAttribute('data-view');
          if (v === 'settings') readSettingsSafe();
          goto(v);
          break;
        }
        case 'paste': openPaste(a.getAttribute('data-role')); break;
        case 'preview': openPreview(a.getAttribute('data-id')); break;
        case 'remove': removeDoc(a.getAttribute('data-id')); break;
        case 'run': runComparison(); break;
        case 'rerun': goto('settings'); runComparison(); break;
        case 'tab': state.tab = a.getAttribute('data-tab'); state.shown = 20; state.filters = Object.assign(state.filters, { src: '', chapter: '', type: '', status: '' }); renderTabs(); renderFilters(); renderItems(); break;
        case 'status': setStatus(a.getAttribute('data-fp'), a.getAttribute('data-status')); break;
        case 'more': state.shown += 20; renderItems(); break;
        case 'export-items': exportItems(); break;
        case 'export-summary': exportSummary(); break;
        case 'open-features': openFeatures(); break;
        case 'show-phrases': openPhrases(); break;
        case 'close-dialog': a.closest('dialog').close(); break;
        case 'demo': loadDemo(a.getAttribute('data-scenario')); break;
        case 'rewrite-para': goto('work'); if (T.workspace) T.workspace.openPara(Number(a.getAttribute('data-para'))); break;
        case 'clear-all': clearAll(); break;
        default: break;
      }
    });

    // 檔案選擇與拖放
    $$('.dropzone').forEach(z => {
      const input = $('input[type=file]', z);
      const role = z.getAttribute('data-role');
      input.addEventListener('change', () => { addFiles(input.files, role); input.value = ''; });
      z.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); } });
      z.addEventListener('dragover', e => { e.preventDefault(); z.classList.add('drag'); });
      z.addEventListener('dragleave', () => z.classList.remove('drag'));
      z.addEventListener('drop', e => { e.preventDefault(); z.classList.remove('drag'); addFiles(e.dataTransfer.files, role); });
    });
    // 避免檔案拖到頁面其他地方時瀏覽器直接開啟它
    window.addEventListener('dragover', e => e.preventDefault());
    window.addEventListener('drop', e => e.preventDefault());

    $('#dlg-paste').addEventListener('close', () => {
      const dlg = $('#dlg-paste');
      if (dlg.returnValue !== 'ok') return;
      const text = $('#paste-text').value;
      if (!text.trim()) { toast('沒有貼上任何文字。'); return; }
      addPasted(text, $('#paste-name').value.trim() || (pasteRole === 'draft' ? '貼上的草稿' : '貼上的文字 ' + (state.sources.length + 1)), pasteRole);
    });

    // 來源的作者／年份
    document.addEventListener('change', e => {
      const k = e.target.getAttribute && e.target.getAttribute('data-key');
      if (k) {
        state.keyInput.set(k, e.target.value);
        refreshKeys();
        markStale();
        renderUpload();
        persistSoon();
        return;
      }
      const f = e.target.getAttribute && e.target.getAttribute('data-filter');
      if (f && f !== 'q') { state.filters[f] = e.target.value; state.shown = 20; renderItems(); return; }
      if (e.target.closest && e.target.closest('#view-settings')) {
        if (e.target.id === 'opt-persist') { togglePersist(e.target.checked); return; }
        readSettings();
        if (e.target.name === 'scope') $('#chapter-list').classList.toggle('off', state.settings.scope !== 'chapters');
        markStale();
        persistSoon();
      }
    });
    let qTimer = null;
    document.addEventListener('input', e => {
      if (e.target.getAttribute && e.target.getAttribute('data-filter') === 'q') {
        clearTimeout(qTimer);
        qTimer = setTimeout(() => { state.filters.q = e.target.value; state.shown = 20; renderItems(); }, 220);
        return;
      }
      const fp = e.target.getAttribute && e.target.getAttribute('data-note');
      if (fp) {
        const rv = state.reviews.get(fp) || { status: '未處理', note: '' };
        rv.note = e.target.value;
        rv.t = Date.now();
        state.reviews.set(fp, rv);
        persistSoon();
      }
    });

    window.addEventListener('beforeunload', e => {
      if (!state.persist && (state.draft || state.sources.length)) { e.preventDefault(); e.returnValue = ''; }
    });
  }

  function readSettingsSafe() { try { if (!$('#view-settings').hidden) readSettings(); } catch (e) { /* 略過 */ } }

  async function togglePersist(on) {
    state.persist = on;
    ST.flag(on);
    if (on) { await saveNow(); toast('已開啟保存：工作進度會存在這個瀏覽器。'); }
    else { await ST.wipe(); toast('已關閉保存，並刪除先前保存的進度。'); }
  }

  /* ---------- 啟動 ---------- */
  function init() {
    bind();
    renderAll();
    goto('upload');
    if (location.protocol === 'file:') $('#demo-note').textContent = '（以檔案方式開啟時，請從 test-docs 資料夾拖曳範例檔）';
    restore();
  }
  window.TCC_APP = { state, runComparison, addOne, addPasted, goto,
    ctx: { state, docsById, toast, confirmBox, goto, persistSoon, marked } };
  init();
})();

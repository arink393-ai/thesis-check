#!/usr/bin/env node
/* 自動測試：npm test
 * 1) 單元測試（引註、參考文獻、斷詞、ZIP、CSV）
 * 2) 以 test-docs 的兩個情境跑完整流程，確認每個設計好的案例都得到預期結果 */
'use strict';
const path = require('path');
const fs = require('fs');
const H = require('./harness.js');
const { T } = H;

let pass = 0, fail = 0;
const failures = [];
function ok(cond, name, detail) {
  if (cond) { pass++; return; }
  fail++;
  failures.push(name + (detail ? '\n      ' + detail : ''));
}
const A = path.join(H.ROOT, 'test-docs/scenario-A-zh/');
const B = path.join(H.ROOT, 'test-docs/scenario-B-en/');

function findSim(res, draft, needle) {
  return res.items.filter(x => x.cat === 'sim' && draft.paragraphs[x.paraIdx].text.includes(needle));
}

async function unit() {
  const cit = T.citations, tu = T.textutil;
  // 文內引註
  const s = '林志明（2019）指出：「學習動機很重要，教師應該重視這件事。」（頁 42）。另有研究（陳雅婷、王建國，2021；Harper, 2018, p. 113）也有類似看法。Okafor and Lindqvist (2020) argued this (e.g., Harper et al., 2018a; Smith, Lee, & Wong, 2019).';
  const c = cit.detectCitations(s);
  const kinds = c.map(x => x.kind + ':' + (x.first || x.locator || ''));
  ok(kinds.includes('narrative:林志明'), '中文敘述式引註', kinds.join(','));
  ok(kinds.includes('locator:頁 42'), '頁碼定位資訊', kinds.join(','));
  ok(c.some(x => x.kind === 'paren' && x.first === '陳雅婷' && x.yearBase === '2021'), '中文括號式多筆引註');
  ok(c.some(x => x.kind === 'paren' && x.first === 'Harper' && x.locator === 'p. 113'), '英文括號式引註含頁碼');
  ok(c.some(x => x.kind === 'narrative' && x.first === 'Okafor' && x.connector === 'and'), '英文敘述式兩位作者');
  ok(c.some(x => x.etAl && x.suffix === 'a'), 'et al. 與 a／b 年份');
  ok(c.some(x => x.authors && x.authors.length === 3), '三位以上作者');
  ok(!cit.detectCitations('調查於（2019年）進行，共（N = 120）人。').some(x => x.kind === 'paren'), '年份加「年」不是引註');
  // 參考文獻
  const r1 = cit.parseReference('Okafor, N., & Lindqvist, P. (2020). Self-regulated learning in secondary EFL classrooms: A review. Journal of Classroom Language Studies, 9(2), 45-67. doi:10.1234/jcls.2020.045');
  ok(r1.first === 'Okafor' && r1.year === '2020' && r1.volume === '9' && r1.issue === '2' && r1.pages === '45-67' && r1.doi === '10.1234/jcls.2020.045' && r1.type === 'journal', '英文期刊條目解析', JSON.stringify(r1));
  const r2 = cit.parseReference('林志明（2019）。國中學生英語學習動機之探討。語言教育研究期刊，12(3)，41–58。');
  ok(r2.first === '林志明' && r2.title === '國中學生英語學習動機之探討' && r2.pages === '41–58', '中文期刊條目解析', JSON.stringify(r2));
  ok(cit.keyFromFilename('Okafor_Lindqvist_2020_SRL_review.txt').display === 'Okafor & Lindqvist, 2020', '由檔名推測作者年份');
  ok(cit.keyFromInput('陳雅婷、王建國（2021）').display === '陳雅婷、王建國，2021', '手動輸入作者年份');
  // 斷詞：隱藏字元與形近字不影響比對
  const zw = String.fromCharCode(0x200B);
  const t1 = tu.tokenize('pla' + zw + 'giarism check');
  ok(t1.en.tok.join(' ') === 'plagiarism check', '零寬字元不切斷詞', t1.en.tok.join(' '));
  const cyrA = String.fromCharCode(0x0430);
  ok(tu.tokenize('st' + cyrA + 'tistics').en.tok[0] === 'statistics', '西里爾形近字還原');
  ok(tu.fixCompatIdeographs(String.fromCharCode(0x2F42) + '獻') === '文獻', '康熙部首還原');
  const sents = tu.splitSentences('Smith et al. (2019) found this. The next one starts here. 第三句。第四句！');
  ok(sents.length === 4, '中英文斷句', JSON.stringify(sents));
  // ZIP
  const z = await T.zip.createZip([{ name: 'a.txt', data: '測試內容 hello' }, { name: 'b/c.xml', data: '<x/>' }]);
  const rz = T.zip.readZip(z);
  ok((await T.zip.getText(rz, 'a.txt')) === '測試內容 hello' && rz.names.length === 2, 'ZIP 寫入與讀取');
  const rebuilt = T.zip.readZip(await T.zip.rebuildZip(rz, new Map([['b/c.xml', '<y/>']])));
  ok((await T.zip.getText(rebuilt, 'b/c.xml')) === '<y/>' && (await T.zip.getText(rebuilt, 'a.txt')) === '測試內容 hello', 'ZIP 重新打包保留未修改項目');
  // CSV
  ok(T.report.cell('=1+1') === "'=1+1" && T.report.cell('a,"b"') === '"a,""b"""', 'CSV 跳脫與公式防護');
  // index.html 引用的程式都存在且不是空檔（防止檔案被意外清空）
  const html = fs.readFileSync(path.join(H.ROOT, 'index.html'), 'utf8');
  for (const m of html.matchAll(/<script src="([^"]+)"/g)) {
    const f = path.join(H.ROOT, m[1]);
    ok(fs.existsSync(f) && fs.statSync(f).size > 500, '程式檔存在且非空：' + m[1]);
  }
  ok(/window\.TCC\.workspace = /.test(fs.readFileSync(path.join(H.ROOT, 'js/workspace.js'), 'utf8')), 'workspace.js 定義了改寫畫面模組');
  // 原始碼不得含隱藏字元（寫檔工具曾把 \u 跳脫轉成實體字元）
  for (const f of fs.readdirSync(path.join(H.ROOT, 'js'))) {
    const src = fs.readFileSync(path.join(H.ROOT, 'js', f), 'utf8');
    const bad = [...src].filter(ch => { const cp = ch.codePointAt(0); return (cp < 32 && cp !== 10 && cp !== 9 && cp !== 13) || (cp >= 0x200B && cp <= 0x200F) || cp === 0x2028 || cp === 0x2029 || cp === 0xFEFF || cp === 0x00AD; });
    ok(!bad.length, '原始碼無隱藏字元：' + f, bad.map(x => x.codePointAt(0).toString(16)).join(','));
  }
}

async function scenarioA() {
  const draft = await H.load(A + '草稿_國中英語學習動機研究.docx', 'draft');
  const names = ['林志明_2019_國中學生英語學習動機之探討.pdf', '陳雅婷、王建國_2021_自我調整學習策略與英語閱讀理解.docx', 'Harper_2018_Sustaining_Motivation.pdf', '掃描檔範例_無文字層.pdf'];
  const srcs = [];
  for (const n of names) { const d = await H.load(A + n, 'source'); H.autoKey(d, draft); srcs.push(d); }
  const [s1, s2, s3, scan] = srcs;
  ok(draft.status === 'ok' && draft.pageMode === 'docx-rendered', 'A：DOCX 草稿擷取與頁碼推算');
  ok(s1.meta.printedOffset === 40 && s3.meta.printedOffset === 111, 'A：PDF 版面頁碼推測（41、112 起）', s1.meta.printedOffset + ',' + s3.meta.printedOffset);
  ok(scan.status === 'failed' && scan.warnings.some(w => w.code === 'scanned'), 'A：掃描檔擷取失敗提示');
  ok(s1.sourceKey.display === '林志明，2019' && s2.sourceKey.display === '陳雅婷、王建國，2021' && s3.sourceKey.display === 'Harper, 2018', 'A：來源作者年份對應', [s1, s2, s3].map(s => s.sourceKey && s.sourceKey.display).join('／'));
  ok(s1.paragraphs.some(p => p.kind === 'reference') && s1.paragraphs.some(p => p.refHeading), 'A：PDF 來源的參考文獻區');
  const res = await T.matcher.run(draft, srcs, {});
  ok(res.ratio.pct > 30 && res.ratio.pct < 45, 'A：整體相似比例約 38%', res.ratio.pct.toFixed(1));
  const one = (needle, check, name) => {
    const it = findSim(res, draft, needle)[0];
    ok(!!it && check(it), name, it ? [it.type, it.citation.status, it.citation.relation, it.suggestion, it.priority].join(' / ') : '沒有項目');
  };
  one('學習動機是影響學生英語學習成效', it => it.type === 'verbatim' && it.suggestion === '需補引註' && it.priority === 'high', 'A1 逐字重合・未加引註');
  one('自我調整學習是指學習者能夠主動設定目標', it => it.type === 'verbatim' && it.citation.relation === 'next' && it.suggestion === '需檢查直接引語', 'A2 逐字重合・後一句有引註');
  one('自我決定論將動機分成', it => it.type === 'paraphrase' && it.tags.includes('nearCopy') && it.suggestion === '需補引註', 'A4 局部改寫・未加引註');
  one('研究指出，自我調整學習策略可分為', it => it.citation.status === 'mismatch' && it.suggestion === '需人工複核', 'A8 引註與來源不符');
  one('教師若在閱讀教學中明確示範', it => it.citation.status === 'matched-far' && it.suggestion === '需人工複核', 'A9 引註在同段但不相鄰');
  one('本研究採用問卷調查法，以立意取樣', it => it.type === 'common' && it.priority === 'low', 'A13 方法章常見用語降權');
  one('訪談資料也發現', it => it.citation.relation === 'prev' && it.suggestion === '需檢查直接引語', 'A15 前一句有引註');
  one('學習動機不是一成不變', it => it.type === 'paraphrase' && it.citation.status === 'matched' && it.suggestion === '已核對引註', 'A19 局部改寫・已加引註');
  ok(!findSim(res, draft, '青少年特別在意同學').length, 'A10 中譯英文來源不會被偵測（跨語比對未啟用）');
  ok(!findSim(res, draft, '本研究的對象是臺南市').length, 'A12 原創段落沒有項目');
  const quotes = res.items.filter(x => x.cat === 'quote');
  const q = needle => quotes.find(x => x.draftText.slice(x.draftChars[0], x.draftChars[1]).includes(needle));
  const q1 = q('教師若能提供清楚的學習目標');
  ok(q1 && q1.suggestion === '已核對引註' && q1.reasons.some(r => r.includes('頁碼一致')), 'A5 直接引語：引註與頁碼完整、頁碼一致');
  ok((q('Teachers who give learners time') || {}).suggestion === '需檢查直接引語', 'A6 直接引語缺頁碼');
  const q3 = q('學生不是不會');
  ok(q3 && q3.suggestion === '需補引註' && q3.reasons.some(r => r.includes('未在已上傳的來源中找到')), 'A7 直接引語無引註且找不到來源');
  ok((quotes.find(x => x.type === 'block') || {}).suggestion === '已核對引註', 'A11 區塊引文');
  const refs = res.items.filter(x => x.cat === 'ref');
  ok(refs.some(x => x.type === 'missing' && x.fingerprint.includes('吳美玲')), 'A：文內引註缺參考文獻（吳美玲 2016）');
  ok(refs.some(x => x.type === 'missing' && x.fingerprint.includes('okafor')), 'A：文內引註缺參考文獻（Okafor 2020）');
  ok(refs.some(x => x.type === 'uncited' && x.reasons[0].includes('黃淑芬')), 'A：參考文獻未在正文引用（黃淑芬 2017）');
  ok(res.coverage.excluded.refs.paras === 5 && res.coverage.excluded.quotes.count === 4, 'A：排除參考文獻與直接引語的統計');
  // 設定切換
  const res2 = await T.matcher.run(draft, srcs, { excludeRefs: false });
  ok(res2.items.some(x => x.cat === 'sim' && draft.paragraphs[x.paraIdx].kind === 'reference'), 'A：不排除參考文獻時，參考文獻列表會出現重合');
  const res3 = await T.matcher.run(draft, srcs, { fixedTerms: ['國中學生英語學習動機'] });
  const abs = findSim(res3, draft, '本研究旨在探討國中學生英語學習動機與自我調整')[0];
  ok(abs && abs.type === 'common', 'A：加入固定術語後，摘要項目改列常見用語', abs ? abs.type : '無');
  ok(Math.abs(res3.ratio.pct - res.ratio.pct) < 0.01, 'A：固定術語只影響排序，不改變相似比例', res3.ratio.pct + ' vs ' + res.ratio.pct);
  const res4 = await T.matcher.run(draft, srcs, { scope: 'chapters', chapters: [draft.paragraphs.find(p => p.text === '第二章 文獻探討').chapterKey] });
  ok(res4.items.filter(x => x.cat === 'sim').every(x => x.chapter === '第二章 文獻探討') && res4.coverage.excluded.chapters.paras > 0, 'A：只比對指定章節');
  // CSV
  const docs = new Map([[draft.id, draft]].concat(srcs.map(s => [s.id, s])));
  const csv = T.report.itemsCsv(res, new Map(), docs);
  ok(csv.charCodeAt(0) === 0xFEFF && csv.split('\r\n').length >= res.items.length + 1, 'A：審閱清單 CSV');
  const sum = T.report.summaryCsv(res, docs);
  ok(sum.includes('分母') && sum.includes('掃描檔範例_無文字層.pdf') && sum.includes('不可當作抄襲判定'), 'A：比對摘要 CSV 含分母、失敗檔案與聲明');
}

async function scenarioB() {
  const draft = await H.load(B + 'draft_peer_feedback_thesis.txt', 'draft');
  const srcs = [];
  for (const n of ['Harper_2018_Sustaining_Motivation.pdf', 'Okafor_Lindqvist_2020_SRL_review.txt']) { const d = await H.load(B + n, 'source'); H.autoKey(d, draft); srcs.push(d); }
  ok(srcs[1].sourceKey && srcs[1].sourceKey.display === 'Okafor & Lindqvist, 2020', 'B：TXT 來源不會被自己的參考文獻誤判作者', srcs[1].sourceKey && srcs[1].sourceKey.display);
  const res = await T.matcher.run(draft, srcs, {});
  ok(res.ratio.pct > 33 && res.ratio.pct < 47, 'B：整體相似比例約 40%', res.ratio.pct.toFixed(1));
  const one = (needle, check, name) => {
    const it = findSim(res, draft, needle)[0];
    ok(!!it && check(it), name, it ? [it.type, it.citation.status, it.suggestion, it.priority, it.metrics.ordered].join(' / ') : '沒有項目');
  };
  one('Motivation is widely regarded', it => it.type === 'verbatim' && it.suggestion === '需補引註' && it.priority === 'high', 'B1 逐字重合・未加引註');
  one('are particularly sensitive', it => it.type === 'verbatim' && it.citation.relation === 'same' && it.suggestion === '需檢查直接引語', 'B2 逐字重合・同句有引註');
  one('Self-regulated learning describes', it => it.type === 'paraphrase' && it.suggestion === '已核對引註' && it.metrics.ordered, 'B3 局部改寫・已加引註');
  one('When peers use a checklist', it => it.type === 'paraphrase' && !it.metrics.ordered && it.suggestion === '需補引註', 'B5 調整語序的改寫・未加引註');
  one('This study used a questionnaire survey', it => it.type === 'common' && it.priority === 'low', 'B6 方法描述常見用語');
  one('Learners who perceived steady teacher support', it => it.citation.status === 'mismatch', 'B7 引註與來源不符');
  const quote = res.items.find(x => x.cat === 'quote' && x.reasons.some(r => r.includes('40 字')));
  ok(quote && quote.suggestion === '已核對引註', 'B4 40 字以上英文引文：提示改用區塊引文');
  const refs = res.items.filter(x => x.cat === 'ref');
  ok(refs.some(x => x.type === 'missing' && x.fingerprint.includes('nguyen')), 'B：文內引註缺參考文獻（Nguyen 2019）');
  ok(refs.some(x => x.type === 'uncited' && x.reasons[0].includes('Smith')), 'B：參考文獻未在正文引用（Smith 2017）');
  ok(!refs.some(x => x.fingerprint.toLowerCase().includes('brennan')), 'B：個人通訊不要求列入參考文獻');
}

async function phase2() {
  const RW = T.rewrite, DF = T.diff, AI = T.ai, DW = T.docxwriter;
  // 逐句差異
  const rows = DF.rows('第一句。第二句是原文。第三句。', '第一句。第二句改過了。新增的一句。第三句。');
  ok(rows.map(r => r.kind).join(',') === 'same,changed,added,same', '逐句對齊（相同／修改／新增）', rows.map(r => r.kind).join(','));
  ok(DF.compose(rows, { 1: false, 2: false }) === '第一句。第二句是原文。第三句。', '逐句採用：全部保留原句');
  ok(DF.compose(rows, {}) === '第一句。第二句改過了。新增的一句。第三句。', '逐句採用：全部採用建議');
  // 情境 A
  const draft = await H.load(A + '草稿_國中英語學習動機研究.docx', 'draft');
  const srcs = [];
  for (const n of ['林志明_2019_國中學生英語學習動機之探討.pdf', '陳雅婷、王建國_2021_自我調整學習策略與英語閱讀理解.docx', 'Harper_2018_Sustaining_Motivation.pdf']) { const d = await H.load(A + n, 'source'); H.autoKey(d, draft); srcs.push(d); }
  const res = await T.matcher.run(draft, srcs, {});
  const cand = RW.candidates(res, new Map(), 20);
  const byText = t => draft.paragraphs.find(p => p.text.startsWith(t)).idx;
  const pMethods = byText('本研究採用問卷調查法，以立意取樣'), p5 = byText('我在國中代課時'), p12 = byText('自我決定論將動機分成'), p19 = byText('研究指出，自我調整學習策略');
  ok(cand.over && cand.batch.length >= 3 && cand.batchSum >= cand.need, '達到 20% 時列出本批改寫段落，合計貢獻足以降到目標以下', cand.batch.map(b => b.paraIdx).join(',') + ' sum=' + cand.batchSum.toFixed(1));
  ok(cand.batch[0].paraIdx === p5 && cand.batch.some(b => b.paraIdx === p12) && !cand.batch.some(b => b.paraIdx === pMethods), '依貢獻排序，只有常見用語的方法段落排在後面');
  const cand2 = RW.candidates(Object.assign({}, res, { ratio: Object.assign({}, res.ratio, { pct: 12 }) }), new Map(), 20);
  ok(!cand2.over && cand2.batch.length === 0, '低於目標時不主動建議改寫');
  const g = RW.guidance(draft.paragraphs[p5], res.items.filter(x => x.paraIdx === p5), new Map(srcs.map(s => [s.id, s])));
  ok(g.fn === '研究背景與動機' && g.needs.length === 1, '改寫指引：段落功能與需補引註', g.fn + ' / ' + g.needs.join(''));
  // 驗證規則
  const ctx = { refEntries: draft.refEntries, footnotes: draft.footnotes };
  const good = RW.validate(draft.paragraphs[p5], '我在國中代課時發現，學生對英語課的投入程度差異很大。林志明（2019）認為，學生是否願意花時間練習，和興趣與成就感有關。', ctx);
  ok(!good.errors.length && !good.warnings.length, '驗證：正常改寫通過', JSON.stringify(good));
  const zw = String.fromCharCode(0x200B), cyr = String.fromCharCode(0x0435);
  const bad = RW.validate(draft.paragraphs[p19], '學者認為學習策略分成三類' + zw + '，後設認知策略和閱讀理解最有關係，這明確證實了策略教學的重要（Smith, 2020）。', ctx);
  ok(bad.errors.some(x => x.includes('移除了原有的引註')), '驗證：刪除引註會被擋下');
  ok(bad.warnings.some(x => x.includes('Smith')), '驗證：新增不存在於參考文獻的引註會提醒');
  ok(bad.warnings.some(x => x.includes('強調語氣')), '驗證：加入原文沒有的強調語氣會提醒');
  ok(bad.hiddenRemoved === 1 && !bad.cleaned.includes(zw), '驗證：自動移除隱藏字元');
  ok(RW.validate(draft.paragraphs[p5], 'Th' + cyr + ' t' + cyr + 'st', ctx).errors.some(x => x.includes('外形')), '驗證：形近字會被擋下');
  const pq = draft.paragraphs.find(p => p.text.startsWith('林志明（2019）指出'));
  ok(RW.validate(pq, pq.text.replace(/[「」]/g, ''), ctx).errors.some(x => x.includes('去掉引號')), '驗證：去掉引號但仍逐字相同會被擋下');
  const pnum = draft.paragraphs.find(p => p.text.startsWith('由表 1 可知'));
  ok(RW.validate(pnum, pnum.text.replace('3.76', '3.8'), ctx).warnings.some(x => x.includes('3.76')), '驗證：研究數據被改動會提醒');
  ok(RW.validate(draft.paragraphs[p5], '我在國中代課時發現「學生對英語課的投入程度差異很大，有的很積極」。', ctx).warnings.some(x => x.includes('加引號')), '驗證：新增引號會提醒（引語不計入相似比例）');
  // 工作稿重算
  const work = new Map([[p5, { status: 'applied', text: good.cleaned }], [p19, { status: 'applied', text: '自我調整學習策略通常被分成三類（陳雅婷、王建國，2021）。和閱讀理解關係最密切的是後設認知策略，也就是讀者會先計畫、閱讀時監控自己有沒有讀懂，再調整做法（林志明，2019）。' }]]);
  const wd = RW.workingDoc(draft, work);
  const res2 = await T.matcher.run(wd, srcs, res.settings);
  ok(res2.ratio.pct < res.ratio.pct - 5 && draft.paragraphs[p5].text.startsWith('我在國中代課時發現，學生對英語課的投入程度差異很大。學習動機'), '以相同設定重算：相似率下降，原稿不變', res.ratio.pct.toFixed(1) + ' → ' + res2.ratio.pct.toFixed(1));
  ok(JSON.stringify(res2.settings) === JSON.stringify(res.settings), '重算使用完全相同的比對設定');
  // Word 工作稿
  const pfn = draft.paragraphs.find(p => p.text.includes('[註1]'));
  work.set(pfn.idx, { status: 'applied', text: '也有學者認為，同儕回饋可以幫助學生自我調整（Okafor & Lindqvist, 2020）。[註1]' });
  const out = await DW.exportDocx(draft, work, { notes: new Map([[p5, ['這裡可能需要說明成就感和練習時間的關係']]]) });
  const re = await T.extract.extractFile({ name: 'w.docx', arrayBuffer: async () => out.bytes.buffer.slice(out.bytes.byteOffset, out.bytes.byteOffset + out.bytes.length) }, 'draft');
  ok(out.changed === 3 && out.comments === 1 && re.paragraphs.length === draft.paragraphs.length, 'Word 工作稿：替換 3 段、加入 1 則註解');
  ok([p5, p19, pfn.idx].every(i => re.paragraphs[i].text === work.get(i).text) && re.paragraphs[pfn.idx].footnoteRuns.length === 1, 'Word 工作稿：文字正確、註腳參照保留');
  ok(re.paragraphs.every((p, i) => work.has(i) || p.text === draft.paragraphs[i].text), 'Word 工作稿：其他段落不變');
  const zz = T.zip.readZip(out.bytes);
  const fsx = require('fs'), os = require('os');
  const tmp = fsx.mkdtempSync(path.join(os.tmpdir(), 'tc-'));
  fsx.writeFileSync(path.join(tmp, 'd.xml'), await T.zip.getText(zz, 'word/document.xml'));
  fsx.writeFileSync(path.join(tmp, 'c.xml'), await T.zip.getText(zz, 'word/comments.xml'));
  try {
    require('child_process').execFileSync('python3', ['-c', 'import sys,xml.dom.minidom as m; [m.parse(f) for f in sys.argv[1:]]', path.join(tmp, 'd.xml'), path.join(tmp, 'c.xml')]);
    ok(true, 'Word 工作稿：XML 格式正確');
  } catch (e) { ok(false, 'Word 工作稿：XML 格式正確', String(e.stderr || e.message)); }
  fsx.rmSync(tmp, { recursive: true, force: true });
  // AI 請求（以 mock 測試，不連網）
  let seen = null;
  AI.setMock(async (mode, payload, params) => { seen = { mode, payload, params }; return { stop_reason: 'end_turn', model: params.model, content: [{ type: 'text', text: JSON.stringify({ paragraph_function: 'x', approach: 'y', rewrite: '新的段落。', kept_citations: [], needs_citation: [], advisor_questions: [], manual_review: [], topic_sentence_suggestion: '' }) }] }; });
  const p = draft.paragraphs[p12];
  const payload = AI.draftPayload(p, RW.guidance(p, res.items.filter(x => x.paraIdx === p12), new Map(srcs.map(s => [s.id, s]))), res.items.filter(x => x.paraIdx === p12), new Map(srcs.map(s => [s.id, s])), AI.styleSamples(draft, res, p, 3));
  const r = await AI.request('draft', payload);
  ok(r.data.rewrite === '新的段落。' && seen.params.model === 'claude-opus-5-5' && seen.params.fallbacks === 'default' && seen.params.betas[0] === 'server-side-fallback-2026-07-01', 'AI：預設 Claude Opus 5.5 並啟用伺服器端備援');
  ok(seen.params.output_config.format.type === 'json_schema' && seen.params.output_config.effort, 'AI：結構化 JSON 輸出與思考深度');
  ok(seen.params.system.includes('不得編造任何文獻') && seen.params.system.includes('指導教授前的初稿') && seen.params.system.includes('只改相關的句子'), 'AI：提示詞含不得編造文獻、初稿語氣與輕度編修原則');
  ok(payload.overlaps.length && payload.style_samples.length === 3 && payload.style_samples.every(t => !t.includes('學習動機是影響學生英語學習成效')), 'AI：送出重合來源摘錄與作者自己寫的語氣參考段落');
  await AI.request('draft', payload, { model: 'claude-haiku-5-5' });
  ok(!seen.params.fallbacks && !seen.params.betas, 'AI：Haiku 不送伺服器端備援參數');
  AI.setMock(async () => ({ stop_reason: 'refusal', stop_details: { category: 'test' }, content: [] }));
  let refused = '';
  try { await AI.request('draft', payload); } catch (e) { refused = e.code; }
  ok(refused === 'refusal', 'AI：處理拒絕回應');
  AI.setMock(null);
  ok(AI.describe(payload).some(x => x.startsWith('來源摘錄')), 'AI：送出前列出傳送內容');
  // 作者先寫
  const sc = RW.scopeCheck('準備時間會提升學生在全班討論時的發言意願。', '兩位學生說需要更多時間準備\n問卷顯示準備時間與發言次數有相關', '');
  ok(sc.causal && sc.missing.includes('發言意願'), '主題句範圍檢查：因果與相關、未被支持的詞', JSON.stringify(sc));
  ok(RW.thinkingPrompts('zh')[0] === '這一段最想說明什麼？', '主題句空白時的思考問題');
}

async function legacyPdf() {
  const d = await H.load(path.join(H.ROOT, 'tests/fixtures/legacy-cmap.pdf'), 'source');
  ok(d.status === 'ok' && d.paragraphs[0].text.startsWith('這是使用內建字型對照表的中文測試頁'), '舊式中文 PDF（內建 CMap）擷取', d.paragraphs.map(p => p.text).join('|'));
}

/* ---------------- 第三階段：APA 7 ---------------- */

const C = path.join(H.ROOT, 'test-docs/scenario-C-apa/');

function xmlWellFormed(parts) {
  const os = require('os');
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'tc-apa-'));
  parts.forEach((x, i) => fs.writeFileSync(path.join(tmp, 'p' + i + '.xml'), x));
  try {
    require('child_process').execFileSync('python3', ['-c', 'import sys,glob,xml.dom.minidom as m; [m.parse(f) for f in glob.glob(sys.argv[1] + "/*.xml")]', tmp]);
    return '';
  } catch (e) { return String(e.stderr || e.message); } finally { fs.rmSync(tmp, { recursive: true, force: true }); }
}

async function reload(bytes, name) {
  return T.extract.extractFile({ name: name || 'x.docx', arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.length) }, 'draft');
}

async function phase3() {
  const APA = T.apa, FX = T.docxfix, DW = T.docxwriter;
  // 大小寫
  ok(APA.sentenceCase('Sustaining Motivation in Adolescent Language Learners') === 'Sustaining motivation in adolescent language learners', 'APA：句首大寫');
  ok(APA.sentenceCase('Self-Regulated Learning in Secondary EFL Classrooms: A Review of English Studies') === 'Self-regulated learning in secondary EFL classrooms: A review of English studies', 'APA：句首大寫保留縮寫、冒號後大寫與專有名詞');
  ok(APA.titleCase('teacher support and anxiety in the classroom: a review') === 'Teacher Support and Anxiety in the Classroom: A Review', 'APA：每字大寫（短的虛詞小寫）');
  ok(APA.looksTitleCase('Sustaining Motivation in Adolescent Language Learners') && !APA.looksTitleCase('Planning time and oral fluency in EFL classrooms'), 'APA：辨識每字大寫的標題');
  ok(APA.zhNum('十二') === 12 && APA.zhNum('三') === 3 && APA.headingNumber('第四章 研究結果').n === 4 && APA.headingNumber('2.3 Method').kind === 'num2', 'APA：章節編號解析');
  const coll = new Intl.Collator('zh-Hant-TW-u-co-stroke').compare;
  ok(['黃淑芬', '陳雅婷', '林志明'].sort(coll).join('') === '林志明陳雅婷黃淑芬', 'APA：中文依筆畫排序（瀏覽器內建排序規則）');
  const rApa = APA.effectiveRules({ basis: 'apa', lineSpacing: 1.5, zhSort: 'zhuyin' });
  const rSchool = APA.effectiveRules({ basis: 'school', lineSpacing: 1.5, margins: { left: 99 }, firstIndent: { value: 2, unit: 'char' } });
  ok(rApa.lineSpacing === 2 && rApa.zhSort === 'zhuyin' && rSchool.lineSpacing === 1.5 && rSchool.margins.left === 2.54 && rSchool.firstIndent.unit === 'char', '規範：APA 版面固定、校系規範可覆蓋版面、不合理數值改回預設');

  // 情境 C：英文論文
  const c = await H.load(C + 'draft_apa_check_thesis.docx', 'draft');
  const r = APA.check(c, {});
  const has = (code, pred) => r.issues.find(x => x.code === code && (!pred || pred(x)));
  const byStart = t => c.paragraphs.find(p => p.text.startsWith(t));
  ok(has('cite-comma', x => x.after === '(Harper, 2018)'), 'C 引註：作者與年份之間補逗號');
  ok(has('cite-order', x => x.after === '(Adams, 2016; Harper, 2018; Wong, 2019)' && x.mode === 'auto'), 'C 引註：同括號多筆依字母排序');
  ok(has('cite-etal', x => x.after === '(Tanaka et al., 2017)') && has('cite-etal', x => x.after === 'Tanaka et al. (2017)'), 'C 引註：三位以上作者改為 et al.（括號式與敘述式）');
  ok(has('cite-and', x => x.after === 'Okafor and Lindqvist (2020)') && has('cite-amp', x => x.after.startsWith('(Okafor & Lindqvist, 2020;')), 'C 引註：敘述式用 and、括號式用 &');
  ok(has('cite-order', x => x.after === '(Lindqvist, 2019; Okafor & Lindqvist, 2020)'), 'C 引註：排序修正一併套用 & 的修正');
  ok(has('cite-suffix', x => x.mode === 'manual' && x.pending.includes('a／b 標記')), 'C 引註：同作者同年份缺 a／b 時列為待確認，不代為判斷');
  ok(has('cite-etal-form') && has('cite-page', x => x.after === '(Harper, 2018, p. 113)') && has('cite-page', x => x.after === '(Harper, 2018, p. 114)'), 'C 引註：et al. 與頁碼寫法');
  ok(has('cite-two-etal', x => x.mode === 'auto' && x.after === '(Okafor & Lindqvist, 2020)'), 'C 引註：兩位作者誤用 et al.（參考文獻中只有一筆對應條目，第二作者直接取自該條目）');
  ok(has('cite-personal', x => x.pending.includes('通訊日期')) && !has('cross-missing', x => /Brennan/.test(x.before)), 'C 引註：個人通訊只要求日期，不要求列入參考文獻');
  ok(!r.issues.some(x => x.cat === 'cite' && /Lindqvist, 2019a; Wong/.test(x.before || '')) && !r.issues.some(x => x.code === 'block-indent'), 'C：寫法正確的引註與區塊引文縮排不會被列出');
  ok(has('quote-period') && has('quote-page', x => x.pending.includes('頁碼')) && has('quote-nocite') && has('quote-long'), 'C 直接引語：句點位置、缺頁碼、缺引註、40 字以上');
  ok(has('block-marks') && has('block-cite-period'), 'C 區塊引文：不加引號、引註放在句點後');
  ok(has('ref-hanging', x => x.count === 11) && has('ref-order', x => x.fix && x.fix.reorder && x.fix.reorder.length), 'C 參考文獻：凸排與排序（可一鍵修正）');
  ok(has('ref-doi', x => x.after === 'https://doi.org/10.5555/jcls.2018.112') && has('ref-retrieved') && has('ref-end-period') && has('ref-dash') && has('ref-pp') && has('ref-vol-space') && has('ref-amp', x => x.after.startsWith('Okafor, N., & Lindqvist')), 'C 參考文獻：DOI、Retrieved from、句點、破折號、pp.、卷期、& 寫法');
  ok(has('ref-italic', x => /Journal of Classroom Language Studies, 7/.test(x.after)) && has('ref-italic', x => /Motivation in the language classroom/.test(x.before)) && has('ref-italic', x => x.before === 'Speaking anxiety in junior high classrooms'), 'C 參考文獻：期刊名與卷數、書名、學位論文題目斜體（不含方括號說明）');
  ok(has('ref-title-case', x => x.mode === 'auto' && x.after === 'Sustaining motivation in adolescent language learners'), 'C 參考文獻：句首大寫（改成小寫的字在論文中都以小寫出現過，直接修正）');
  ok(!has('ref-missing', x => /Okafor/.test(x.before)) && has('ref-missing', x => /Adams/.test(x.before) && x.pending.some(p => /資料庫/.test(p))), 'C 參考文獻：依類型標示缺少的資訊（不誤報）');
  ok(has('cross-year', x => /Morales, 2016/.test(x.before)) && has('cross-missing', x => /Nguyen/.test(x.before)) && has('cross-uncited', x => /Smith/.test(x.before)) && has('cross-personal'), 'C 雙向核對：年份不一致、缺條目、未引用、個人通訊列入參考文獻');
  ok(has('cross-year', x => x.mode === 'review' && x.after === '(Morales, 2015)') && has('cross-uncited', x => x.mode === 'review' && x.fix.paras[0].remove) && has('cross-personal', x => x.mode === 'auto' && x.fix.paras[0].remove) &&
    has('cross-missing', x => x.mode === 'manual' && !x.fix) && has('cite-personal', x => /Brennan, K\. \(2024\)/.test(x.reason)),
    'C 雙向核對：年份依唯一的參考文獻條目修正（需確認）、未引用的條目可刪除（需確認）、個人通訊條目直接刪除並在文內引註提示原本的日期；缺條目不代填');
  ok(['margins', 'line-spacing', 'para-spacing', 'first-indent', 'align', 'ref-newpage'].every(k => has(k, x => x.mode === 'auto')) && has('page-number', x => x.fix && x.fix.pageNumber), 'C 版面：邊界、行距、段距、首行縮排、對齊、參考文獻換頁、頁碼');
  ok(has('heading-format', x => /共 6 個/.test(x.loc)) && has('heading-nostyle', x => x.mode === 'auto') && has('heading-period') && has('heading-case', x => x.after === 'Instruments and Procedure' && x.mode === 'auto') && has('heading-skip', x => x.mode === 'review' && x.after === '改為第 2 級') && has('ref-heading-text'), 'C 標題：APA 第 1–3 級格式、標題樣式（其他同級標題已用同一樣式，直接套用）、句點、大小寫、跳級（可提升一級，需確認）、References');
  ok(['caption-number', 'caption-title', 'table-note', 'table-badmention', 'figure-nomention'].every(k => has(k)) && has('caption-case', x => x.mode === 'auto') &&
    has('figure-cap-place', x => x.mode === 'auto' && x.fix.paras.every(q => q.moveTo !== undefined)) && has('caption-oneline', x => x.mode === 'auto' && x.fix.paras[0].split.length === 2) &&
    has('quote-long', x => x.mode === 'review' && x.fix.paras[0].split.length === 2), 'C 表與圖、長引文：圖標題移到圖上方、編號與標題拆兩行（直接修正）；長引文拆成區塊引文（需確認）');
  ok(APA.titleCaseSafe('Instruments And Procedure', 'Instruments and Procedure') && APA.titleCaseSafe('participant background by class', 'Participant Background by Class') &&
    !APA.titleCaseSafe('Speaking Up In Class', APA.titleCase('Speaking Up In Class')) && !APA.titleCaseSafe('Tanaka et al. Revisited', APA.titleCase('Tanaka et al. Revisited')),
    'APA：每字大寫只改確定的虛詞時直接修正；Up、In 這類可能是副詞的字需要確認');

  // 一鍵套用全部可確定的修正 → 匯出 → 重新擷取
  const auto = r.issues.filter(x => x.mode === 'auto');
  const out = await DW.exportDocx(c, new Map(), { fixes: auto.map(x => ({ id: x.id, fix: x.fix })) });
  ok([...out.outcome.values()].every(o => o.ok), 'C 匯出：所有可一鍵修正都安全套用', [...out.outcome].filter(([, o]) => !o.ok).map(([k, o]) => k + ' ' + o.reason).join('；'));
  const c2 = await reload(out.bytes, 'c2.docx');
  const r2 = APA.check(c2, {});
  ok(!r2.issues.some(x => x.mode === 'auto'), 'C 匯出：重新檢查後沒有剩下可一鍵修正的問題', r2.issues.filter(x => x.mode === 'auto').map(x => x.code).join(','));
  ok(c2.paragraphs.length === c.paragraphs.length + 1 - 1 && c2.docx.tables.length === 1 && c2.docx.figures.length === 1, 'C 匯出：段落、表格與圖片都保留（圖標題拆成兩段 +1、個人通訊條目刪除 −1）');
  const fig2 = c2.docx.figures[0];
  const capA = c2.paragraphs[fig2.before - 2], capB = c2.paragraphs[fig2.before - 1];
  const fmt = (p, k) => p.segs.filter(g => g[k]).map(g => p.text.slice(g.start, g.end)).join('');
  ok(capA.text === 'Figure 1' && fmt(capA, 'b') === 'Figure 1' && capB.text === 'Research Framework' && fmt(capB, 'i') === 'Research Framework' && !fmt(capB, 'b'),
    'C 匯出：圖號與標題拆成兩段（粗體「Figure 1」、斜體標題）並移到圖的上方', capA.text + ' / ' + capB.text);
  ok(!c2.refEntries.some(e => /Brennan/.test(e.raw)) && c2.refEntries.some(e => /Smith/.test(e.raw)), 'C 匯出：個人通訊條目已刪除；未引用的條目（需確認）沒有加入就不刪除');
  const t2 = i => c2.paragraphs[i].text;
  const i7 = byStart('Previous studies').idx, i10 = byStart('The purpose of this study').idx, iq = c.paragraphs.find(p => p.blockQuote).idx;
  ok(t2(i7).includes('(Adams, 2016; Harper, 2018; Wong, 2019)') && t2(i7).includes('(Tanaka et al., 2017)') && t2(i10).includes('(Lindqvist, 2019; Okafor & Lindqvist, 2020)'), 'C 匯出：引註修正後的文字正確');
  ok(t2(iq).endsWith('including the quiet ones. (Harper, 2018, p. 114)') && !/[“”]/.test(t2(iq)), 'C 匯出：區塊引文去引號、句點移到引註前');
  const refs2 = c2.refEntries;
  const ital = p => p.segs.filter(g => g.i).map(g => p.text.slice(g.start, g.end)).join('');
  const harper2 = refs2.find(e => e.first === 'Harper');
  ok(refs2[0].first === 'Adams' && refs2[refs2.length - 1].first === 'Wong' && refs2.findIndex(e => e.year === '2019a') < refs2.findIndex(e => e.year === '2019b'), 'C 匯出：參考文獻依字母與年份排序');
  ok(ital(c2.paragraphs[harper2.paraIdx]) === 'Journal of Classroom Language Studies, 7' && harper2.raw.includes('112–129. https://doi.org/10.5555/jcls.2018.112'), 'C 匯出：期刊斜體、破折號、DOI');
  ok(refs2.every(e => c2.paragraphs[e.paraIdx].eff.ind.hanging === 720 && c2.paragraphs[e.paraIdx].eff.spacing.line === 480), 'C 匯出：參考文獻凸排與雙行間距');
  const sec = c2.docx.sections[0], hf = c2.docx.headerFooter;
  ok(sec.pgMar.left === 1440 && sec.pgMar.right === 1440 && hf.some(h => h.kind === 'header' && h.hasPage && h.jc === 'right'), 'C 匯出：邊界 2.54 公分、頁首右側加入頁碼');
  const refH = c2.paragraphs.find(p => p.refHeading);
  ok(refH.text === 'References' && refH.eff.jc === 'center' && refH.pPr.pageBreakBefore, 'C 匯出：References 標題置中並從新頁開始');
  const z2 = T.zip.readZip(out.bytes);
  const partNames = z2.names.filter(n => /\.(xml|rels)$/.test(n));
  const xmlErr = xmlWellFormed(await Promise.all(partNames.map(n => T.zip.getText(z2, n))));
  ok(!xmlErr, 'C 匯出：所有 XML 格式正確', xmlErr);
  ok(/rIdTCheader1/.test(await T.zip.getText(z2, 'word/_rels/document.xml.rels')) && /header_tc1\.xml/.test(await T.zip.getText(z2, '[Content_Types].xml')), 'C 匯出：新增頁首的關聯與內容類型');

  // 安全機制
  const p0 = byStart('Many junior high');
  const px = c.docx.documentXml.slice(p0.xmlStart, p0.xmlEnd);
  ok(!FX.applyParagraphOps(px, { edits: [{ start: 0, end: 4, text: 'X' }] }, { styles: c.docx.styles, pStyleId: p0.styleId, text: p0.text + '！' }).ok, '安全：段落文字對不上時不修改');
  const pfnA = (await H.load(A + '草稿_國中英語學習動機研究.docx', 'draft'));
  const pfn = pfnA.paragraphs.find(p => p.text.includes('[註1]'));
  const k = pfn.text.indexOf('[註1]');
  ok(!FX.applyParagraphOps(pfnA.docx.documentXml.slice(pfn.xmlStart, pfn.xmlEnd), { edits: [{ start: k - 1, end: k + 2, text: '' }] }, { styles: pfnA.docx.styles, pStyleId: pfn.styleId, text: pfn.text }).ok, '安全：修改範圍含註腳參照時不修改');
  const mf = DW.mergeFixes([{ id: 'a', fix: { paras: [{ idx: 1, edits: [{ start: 5, end: 20, text: 'x' }] }] } }, { id: 'b', fix: { paras: [{ idx: 1, edits: [{ start: 8, end: 9, text: 'y' }] }] } }, { id: 'c', fix: { paras: [{ idx: 1, edits: [{ start: 18, end: 25, text: 'z' }] }] } }]);
  ok(mf.outcome.get('a').ok && mf.outcome.get('b').ok && !mf.outcome.get('c').ok && mf.paras.get(1).edits.length === 1, '安全：被包含的修改視為已涵蓋，部分重疊的放棄');

  // 情境 A：中文論文（APA 版面與校系規範）
  const a = pfnA;
  const ra = APA.check(a, {});
  const hasA = (code, pred) => ra.issues.find(x => x.code === code && (!pred || pred(x)));
  ok(hasA('cite-amp', x => x.after === '（Okafor & Lindqvist, 2020）') && hasA('quote-page') && hasA('quote-nocite') && hasA('cross-missing', x => /吳美玲/.test(x.before)) && hasA('cross-uncited', x => /黃淑芬/.test(x.before)), 'A：引註、直接引語與雙向核對');
  ok(hasA('ref-doi') && hasA('ref-dash', x => x.after === '41–58') && hasA('ref-hanging', x => x.count === 5) && !hasA('ref-order'), 'A：中文參考文獻（中文在前、依筆畫）與格式');
  ok(hasA('page-number-place', x => x.mode === 'review' && x.fix.pageNumber.moveFrom[0] === 'word/footer1.xml') && hasA('first-indent', x => x.before === '首行縮排 2 字元') && hasA('line-spacing', x => /1\.5/.test(x.before)), 'A：依 APA 版面列出差異；頁碼在頁尾時可移到頁首右側（需確認）');
  ok(hasA('ref-title-case', x => x.mode === 'review' && /Adolescent/.test(x.reason)) && hasA('figure-number', x => x.mode === 'review') && hasA('figure-badmention', x => /一併解決/.test(x.reason)) &&
    hasA('figure-nomention', x => /一併解決/.test(x.reason)) && hasA('heading-skip', x => x.mode === 'manual') && hasA('figure-cap-place', x => x.mode === 'auto'),
    'A：句首大寫無法確定的字列出來（需確認）；圖重新編號（需確認）可一併解決正文提及；中文編號標題跳級不自動調整');
  ok(hasA('figure-badmention', x => x.before === '圖 1') && hasA('figure-number') && hasA('figure-cap-place') && hasA('heading-skip'), 'A：圖號、正文提及、圖標題位置與標題跳級');
  const school = { basis: 'school', margins: { top: 2.54, bottom: 2.54, left: 3.17, right: 2.54 }, lineSpacing: 1.5, firstIndent: { value: 2, unit: 'char' }, hanging: { value: 2, unit: 'char' }, blockIndent: { value: 2, unit: 'char' },
    paraSpacing: 0, align: 'both', pageNumber: 'footer-center', figureCaption: 'below', zhEmphasis: 'italic' };
  const rs = APA.check(a, { rules: school });
  ok(!rs.issues.some(x => x.cat === 'layout') && !rs.issues.some(x => x.code === 'figure-cap-place'), 'A 校系規範：版面與圖標題位置改依校系規範');
  const outA = await DW.exportDocx(a, new Map(), { fixes: rs.issues.filter(x => x.mode === 'auto').map(x => ({ id: x.id, fix: x.fix })) });
  const a2 = await reload(outA.bytes, 'a2.docx');
  const ra2 = APA.check(a2, { rules: school });
  const docA2 = await T.zip.getText(T.zip.readZip(outA.bytes), 'word/document.xml');
  ok(!ra2.issues.some(x => x.mode === 'auto') && /w:hangingChars="200"[^>]*w:firstLineChars="0"/.test(docA2) && a2.footnotes.size === 1, 'A 校系規範：以字元設定凸排並歸零繼承的首行縮排；註腳保留');

  // 情境 B：純文字草稿只提供建議
  const b = await H.load(B + 'draft_peer_feedback_thesis.txt', 'draft');
  const rb = APA.check(b, {});
  ok(rb.issues.length && rb.issues.every(x => x.mode === 'manual' && !x.exportable) && rb.issues.some(x => x.code === 'ref-amp' && x.after.startsWith('Okafor, N., &')) && rb.issues.some(x => x.code === 'quote-long'), 'B：TXT 草稿只列建議（無法匯出修正版）');

  // 與改寫整合
  const bq = c.paragraphs.find(p => p.blockQuote);
  const p8 = byStart('Tanaka, Brooks, and Ruiz (2017)');
  const work = new Map([
    [bq.idx, { status: 'applied', text: 'Harper (2018) argued that how motivated adolescents feel depends heavily on whether the classroom feels safe, so teachers should keep pressure at a level every student can handle.' }],
    [p8.idx, { status: 'applied', text: 'Even two minutes of planning time improved fluency in one study. Tanaka, Brooks, and Ruiz (2017) reported this result. Okafor & Lindqvist (2020) argued that self-regulation develops when learners can prepare.' }],
  ]);
  const v = T.rewrite.validate(p8, work.get(p8.idx).text, { refEntries: c.refEntries, footnotes: c.footnotes });
  ok(v.warnings.some(x => x.includes('原本在第 1 句，改寫後在第 2 句')), '整合：改寫後引註換句時提醒確認是否仍對應同一主張');
  const wd = T.rewrite.workingDoc(c, work);
  ok(wd.paragraphs[bq.idx].blockQuote === false && wd.paragraphs[bq.idx].wasBlockQuote, '整合：區塊引文改為轉述後，不再當作直接引語（相似率會計入）');
  const rw = APA.check(wd, { original: c, work });
  const b2p = rw.issues.find(x => x.code === 'block-to-para');
  const etalRw = rw.issues.find(x => x.code === 'cite-etal' && x.paraIdx === p8.idx);
  ok(b2p && b2p.mode === 'auto' && rw.issues.some(x => x.code === 'claim-moved' && x.paraIdx === p8.idx), '整合：APA 檢查列出改寫後的引註核對與區塊格式移除');
  const outW = await DW.exportDocx(c, work, { fixes: [b2p, etalRw].map(x => ({ id: x.id, fix: x.fix })) });
  const w2 = await reload(outW.bytes, 'w2.docx');
  ok(!w2.paragraphs[bq.idx].blockQuote && w2.paragraphs[bq.idx].eff.ind.firstLine === 720 && w2.paragraphs[p8.idx].text.includes('Tanaka et al. (2017) reported'), '整合：匯出時改寫與 APA 修正一起套用');
  // CSV
  const csv = APA.issuesCsv(r.issues, () => 'open');
  ok(csv.split('\n')[0].includes('原始寫法') && csv.includes('https://doi.org/10.5555/jcls.2018.112'), 'APA 問題清單 CSV');
  const log = APA.changeLogCsv(auto.map(x => ({ issue: x, ok: true, at: Date.now() })), [{ at: Date.now(), mode: '自行改寫', location: '第 8 段', before: 'a', after: 'b', ai: false }]);
  ok(log.includes('已套用') && log.includes('段落改寫'), 'APA 變更紀錄 CSV（含段落改寫）');
}

// 系統修正擴充：拆段、移動段落、刪除條目、移動頁碼、重新編號
async function systemFixes() {
  const APA = T.apa, FX = T.docxfix, DW = T.docxwriter;
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
  const textOf = x => FX.runModel(x).text;
  const paras = x => x.match(/<w:p\b[\s\S]*?<\/w:p>/g) || [];
  // 拆段：fldSimple 自動編號、書籤、定位字元
  const p1 = '<w:p w14:paraId="1A2B3C4D"><w:pPr><w:ind w:firstLine="720"/></w:pPr><w:bookmarkStart w:id="0" w:name="_Ref1"/><w:r><w:t xml:space="preserve">Figure </w:t></w:r>' +
    '<w:fldSimple w:instr=" SEQ Figure \\* ARABIC "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:bookmarkEnd w:id="0"/><w:r><w:t>.</w:t></w:r><w:r><w:tab/><w:t>Research framework</w:t></w:r></w:p>';
  const t1 = textOf(p1);
  const s1 = FX.splitParagraph(p1, { split: [{ start: 0, end: 8, styles: [{ start: 0, end: 8, set: { b: true } }] }, { start: 10, end: t1.length, edits: [{ start: 10, end: t1.length, text: 'Research Framework' }], styles: [{ start: 10, end: t1.length, set: { i: true } }] }] }, { text: t1 });
  const ps1 = s1.ok ? paras(s1.xml) : [];
  ok(t1 === 'Figure 1.\tResearch framework' && s1.ok && ps1.length === 2 && textOf(ps1[0]) === 'Figure 1' && textOf(ps1[1]) === 'Research Framework' &&
    /fldSimple/.test(ps1[0]) && !/fldSimple|bookmark|paraId/.test(ps1[1]) && /<w:b\/>/.test(ps1[0]) && /<w:i\/>/.test(ps1[1]) && /w14:paraId/.test(ps1[0]),
    '拆段：自動編號欄位與書籤留在第一段，第二段不重複；片段之間的定位字元一併移除', s1.reason || (s1.xml || '').slice(0, 300));
  // 拆段：複雜欄位（fldChar）的結果被拆到另一段時，整組欄位移除
  const p2 = '<w:p><w:r><w:t xml:space="preserve">Table </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> SEQ Table </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve">: Scores by group</w:t></w:r></w:p>';
  const t2 = textOf(p2);
  const s2 = FX.splitParagraph(p2, { split: [{ start: 0, end: 8 }, { start: 10, end: t2.length }] }, { text: t2 });
  const ps2 = s2.ok ? paras(s2.xml) : [];
  ok(s2.ok && /instrText/.test(ps2[0]) && !/fldChar|instrText/.test(ps2[1]) && textOf(ps2[1]) === 'Scores by group', '拆段：複雜欄位只留在含編號的那一段', s2.reason);
  ok(!FX.splitParagraph(p2, { split: [{ start: 0, end: 7 }, { start: 7, end: t2.length }] }, { text: t2 }).ok, '安全：拆段位置落在欄位結果中間時不拆');
  const fnA = await H.load(A + '草稿_國中英語學習動機研究.docx', 'draft');
  const pf = fnA.paragraphs.find(p => p.text.includes('[註1]'));
  ok(!FX.splitParagraph(fnA.docx.documentXml.slice(pf.xmlStart, pf.xmlEnd), { split: [{ start: 0, end: 5 }, { start: 6, end: pf.text.length }] }, { text: pf.text }).ok, '安全：含註腳參照的段落不拆');
  // 拆三段：區塊引文後的文字另起一段、第一行不縮排
  const p3 = '<w:p><w:pPr><w:ind w:firstLineChars="200" w:firstLine="480"/></w:pPr><w:r><w:t xml:space="preserve">Lead: "Quoted text" (p. 5). After text.</w:t></w:r></w:p>';
  const t3 = textOf(p3);
  const q0 = t3.indexOf('"'), q1 = t3.indexOf('"', q0 + 1), c1 = t3.indexOf(')') + 1, a0 = t3.indexOf('After');
  const s3 = FX.splitParagraph(p3, { split: [{ start: 0, end: q0 - 1 }, { start: q0 + 1, end: c1, edits: [{ start: q1, end: q1 + 1, text: '.' }], pPr: { ind: { left: 720, firstLine: 0, zero: ['w:firstLineChars'] } } },
    { start: a0, end: t3.length, pPr: { ind: { firstLine: 0, zero: ['w:firstLineChars'] } } }] }, { text: t3 });
  const ps3 = s3.ok ? paras(s3.xml) : [];
  ok(s3.ok && ps3.map(textOf).join('|') === 'Lead:|Quoted text. (p. 5)|After text.' && /w:left="720"/.test(ps3[1]) && /w:firstLineChars="0"/.test(ps3[2]) && !/w:firstLineChars="200"/.test(ps3[2]),
    '拆段：引文前、區塊引文、引文後三段，縮排各自設定（字元單位的首行縮排不殘留）', s3.reason || ps3.map(textOf).join('|'));
  // 頁尾頁碼移除
  const ftr = b => '<?xml version="1.0"?><w:ftr ' + W + '>' + b + '</w:ftr>';
  const pageRuns = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const f1 = FX.stripPageField(ftr('<w:p><w:pPr><w:jc w:val="center"/></w:pPr>' + pageRuns + '</w:p>'));
  const f2 = FX.stripPageField(ftr('<w:p><w:r><w:t xml:space="preserve">第 </w:t></w:r>' + pageRuns + '<w:r><w:t xml:space="preserve"> 頁</w:t></w:r></w:p>'));
  const f3 = FX.stripPageField(ftr('<w:p><w:r><w:t xml:space="preserve">國立臺灣科技大學 </w:t></w:r>' + pageRuns + '</w:p>'));
  const f4 = FX.stripPageField(ftr('<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Page Numbers (Bottom of Page)"/></w:docPartObj></w:sdtPr><w:sdtContent><w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>3</w:t></w:r></w:fldSimple></w:p></w:sdtContent></w:sdt>'));
  const f5 = FX.stripPageField(ftr('<w:tbl><w:tr><w:tc><w:p>' + pageRuns + '</w:p></w:tc></w:tr></w:tbl><w:p/>'));
  ok(f1.ok && !/instrText|PAGE/.test(f1.xml) && /w:jc w:val="center"/.test(f1.xml) && f2.ok && !/第|頁/.test(f2.xml) && !f3.ok && f4.ok && !/sdt|PAGE/.test(f4.xml) && !f5.ok,
    '頁碼：只有頁碼（或「第　頁」）的頁尾段落可以移除；還有校名、或放在表格中時放棄', [f1, f2, f3, f4, f5].map(x => x.ok ? 'ok' : x.reason).join(' / '));
  // 情境 C：可一鍵修正與需確認的修正全部套用
  const c = await H.load(path.join(H.ROOT, 'test-docs/scenario-C-apa/draft_apa_check_thesis.docx'), 'draft');
  const r = APA.check(c, {});
  const n = k => r.issues.filter(x => x.mode === k).length;
  ok(r.issues.length === 65 && n('auto') === 50 && n('review') === 4 && n('manual') === 11, 'C：65 項中可一鍵修正 50、需確認後套用 4、需人工確認 11', 'auto ' + n('auto') + ' review ' + n('review') + ' manual ' + n('manual'));
  const sel = r.issues.filter(x => x.mode !== 'manual');
  const out = await DW.exportDocx(c, new Map(), { fixes: sel.map(x => ({ id: x.id, fix: x.fix })) });
  ok([...out.outcome.values()].every(o => o.ok), 'C 全部系統修正：都安全套用', [...out.outcome].filter(([, o]) => !o.ok).map(([k, o]) => k + ' ' + o.reason).join('；'));
  const c3 = await reload(out.bytes, 'c3.docx');
  const r3 = APA.check(c3, {});
  ok(r3.issues.length === 10 && r3.issues.every(x => x.mode === 'manual'), 'C 全部系統修正：重新檢查剩 10 項，都是需要補資料的人工項目', r3.issues.map(x => x.code).join(','));
  const lead = c3.paragraphs.find(p => p.text === 'Okafor and Lindqvist (2020) put it this way:');
  const block = lead && c3.paragraphs[lead.idx + 1];
  ok(block && block.blockQuote && /before the teacher sees it\. \(p\. 52\)$/.test(block.text) && !/["“”]/.test(block.text) && block.eff.ind.left === 720, 'C 全部系統修正：長引文拆成區塊引文（去引號、句點在頁碼前、左縮排）', block && block.text.slice(-60));
  const sf = c3.paragraphs.find(p => p.text === 'Speaking Frequency');
  ok(sf.heading.level === 2 && sf.styleId === 'Heading2' && !fmt3(sf, 'i') && c3.paragraphs.some(p => /\(Morales, 2015\)/.test(p.text)) && !c3.refEntries.some(e => /Smith|Brennan/.test(e.raw)),
    'C 全部系統修正：跳級標題提升為第 2 級（粗體、非斜體）、引註年份依參考文獻修正、刪除未引用與個人通訊條目');
  const z3 = T.zip.readZip(out.bytes);
  const xmlErr = xmlWellFormed(await Promise.all(z3.names.filter(nm => /\.(xml|rels)$/.test(nm)).map(nm => T.zip.getText(z3, nm))));
  ok(!xmlErr, 'C 全部系統修正：所有 XML 格式正確', xmlErr);
  // 情境 A：頁碼移到頁首、圖重新編號並移到圖上方、刪除未引用條目
  const ra = APA.check(fnA, {});
  const outA = await DW.exportDocx(fnA, new Map(), { fixes: ra.issues.filter(x => x.mode !== 'manual').map(x => ({ id: x.id, fix: x.fix })) });
  ok([...outA.outcome.values()].every(o => o.ok), 'A 全部系統修正：都安全套用', [...outA.outcome].filter(([, o]) => !o.ok).map(([k, o]) => k + ' ' + o.reason).join('；'));
  const a3 = await reload(outA.bytes, 'a3.docx');
  const ra3 = APA.check(a3, {});
  const zA = T.zip.readZip(outA.bytes);
  const footer = await T.zip.getText(zA, 'word/footer1.xml');
  const figA = a3.docx.figures[0];
  ok(ra3.issues.length === 8 && ra3.issues.every(x => x.mode === 'manual') && !/PAGE/.test(footer) && a3.docx.headerFooter.some(h => h.kind === 'header' && h.hasPage && h.jc === 'right') &&
    a3.paragraphs[figA.before - 1].text === '圖 1　研究架構' && !ra3.issues.some(x => /^figure-/.test(x.code)) && !a3.refEntries.some(e => /黃淑芬/.test(e.raw)) && a3.footnotes.size === 1,
    'A 全部系統修正：頁碼從頁尾移到頁首右側、圖改為圖 1 並移到圖上方、刪除未引用條目，剩 8 項人工項目；註腳保留', ra3.issues.map(x => x.code).join(','));
  function fmt3(p, k) { return p.segs.filter(g => g[k]).map(g => p.text.slice(g.start, g.end)).join(''); }
}

// 上傳：草稿與引用文獻全文放在同一處，自動分辨哪一份是草稿
async function uploadRoles() {
  const cit = T.citations;
  const src = p => H.load(p, 'source');
  const aNames = ['林志明_2019_國中學生英語學習動機之探討.pdf', '掃描檔範例_無文字層.pdf', '草稿_國中英語學習動機研究.docx',
    '陳雅婷、王建國_2021_自我調整學習策略與英語閱讀理解.docx', 'Harper_2018_Sustaining_Motivation.pdf'];
  const aDocs = [];
  for (const n of aNames) aDocs.push(await src(A + n));
  const draftA = aDocs[2];
  const rA = cit.rankDrafts(aDocs);
  ok(rA[0].doc === draftA && rA[0].cites === 3 && rA.length === 4, '上傳：情境 A 五份一起放入，認出論文草稿（掃描檔不列入候選）', rA.map(r => r.doc.name + '=' + r.score).join('，'));
  const anon = aDocs.map((d, i) => Object.assign({}, d, { name: 'file' + i + '.' + d.format }));
  ok(cit.rankDrafts(anon)[0].doc === anon[2], '上傳：檔名沒有「草稿」字樣，也依參考文獻列表認出草稿');
  const bDocs = [await src(B + 'Harper_2018_Sustaining_Motivation.pdf'), await src(B + 'Okafor_Lindqvist_2020_SRL_review.txt'), await src(B + 'draft_peer_feedback_thesis.txt')];
  const cDraft = await src(C + 'draft_apa_check_thesis.docx');
  const rB = cit.rankDrafts(bDocs), rC = cit.rankDrafts([bDocs[1], cDraft, bDocs[0]]);
  ok(rB[0].doc === bDocs[2] && rC[0].doc === cDraft && rB.find(r => r.doc === bDocs[1]).cites === 1,
    '上傳：情境 B、C 的來源之間互相引用（Okafor 引用 Harper），仍認出草稿', rB.map(r => r.doc.name + '=' + r.score).join('，'));
  // 引用文獻全文對應到草稿參考文獻列表的條目
  const keyOf = s => cit.keyFromReferences(cit.headText(s), draftA.refEntries) || cit.keyFromFilename(s.name);
  const idx = [aDocs[0], aDocs[3], aDocs[4]].map(s => cit.refIndexOf(keyOf(s), draftA.refEntries));
  ok(idx.every(i => i >= 0) && new Set(idx).size === 3 && draftA.refEntries[idx[2]].raw.startsWith('Harper'), '上傳：引用文獻全文對應到草稿參考文獻列表的條目', JSON.stringify(idx));
  ok(cit.refIndexOf(cit.keyFromInput('Okafor & Lindqvist, 2020'), cDraft.refEntries) >= 0 && cit.refIndexOf(cit.keyFromInput('Nobody, 2001'), cDraft.refEntries) === -1,
    '上傳：手動輸入的作者年份也能對應；列表中沒有的作者回傳 -1');
  // 同一份草稿的新版本（例如 APA 修正版）
  const c = await H.load(C + 'draft_apa_check_thesis.docx', 'draft');
  const auto = T.apa.check(c, {}).issues.filter(x => x.mode === 'auto');
  const v2 = await reload((await T.docxwriter.exportDocx(c, new Map(), { fixes: auto.map(x => ({ id: x.id, fix: x.fix })) })).bytes, 'v2.docx');
  ok(cit.sameWork(c, v2) && !cit.sameWork(c, bDocs[0]) && !cit.sameWork(c, bDocs[1]) && !cit.sameWork(draftA, aDocs[0]) && !cit.sameWork(draftA, c),
    '上傳：認出同一份草稿的新版本，不會把引用文獻或另一份論文當成新版本');
  // 改變角色時，只和草稿有關的提示跟著更新
  const t = T.extract.extractPasted('第一段文字，內容不長。\n\n第二段文字，也不長。', '貼上的文字', 'source');
  const noChap = () => t.warnings.some(w => w.code === 'no-chapters');
  const before = noChap();
  t.role = 'draft'; T.extract.roleNotes(t);
  const asDraft = noChap();
  t.role = 'source'; T.extract.roleNotes(t);
  ok(!before && asDraft && !noChap(), '上傳：改為草稿或改回來源時，「未偵測到章節」提示跟著加上或移除');
}

(async () => {
  const t0 = Date.now();
  for (const [name, fn] of [['單元測試', unit], ['情境 A', scenarioA], ['情境 B', scenarioB], ['第二階段', phase2], ['舊式 PDF', legacyPdf], ['第三階段 APA', phase3], ['APA 系統修正', systemFixes], ['上傳自動分辨', uploadRoles]]) {
    try { await fn(); } catch (e) { fail++; failures.push(name + ' 發生例外：' + (e && e.stack || e)); }
  }
  console.log('\n通過 ' + pass + ' 項，失敗 ' + fail + ' 項（' + ((Date.now() - t0) / 1000).toFixed(1) + ' 秒）');
  for (const f of failures) console.log('  ✗ ' + f);
  process.exit(fail ? 1 : 0);
})();

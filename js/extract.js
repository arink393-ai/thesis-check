/* 文字擷取：TXT／貼上文字、DOCX（直接解析 WordprocessingML）、PDF（pdf.js）。
 * 所有處理都在瀏覽器本機完成。保留檔名、章節、段落與頁碼；無法確認時明確標示。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const tu = TCC.textutil;
  const zip = TCC.zip;

  let seq = 0;
  function newDoc(name, role, format, size) {
    seq++;
    return {
      id: 'doc' + seq + '_' + Math.random().toString(36).slice(2, 7), name, role, format, size: size || 0,
      status: 'ok', warnings: [], pageMode: 'none', pageCount: null, paragraphs: [], footnotes: new Map(),
      meta: {}, integrity: {}, sourceKey: null, createdAt: Date.now(),
    };
  }
  function warn(doc, level, code, msg) { doc.warnings.push({ level, code, msg }); }
  const chr = String.fromCharCode;
  const LINE_SEP_RE = new RegExp('[' + chr(0x2028) + chr(0x2029) + ']', 'g');
  const NBSP_RE = new RegExp(chr(0xA0), 'g');
  const GARBLED_RE = new RegExp('[' + chr(0xE000) + '-' + chr(0xF8FF) + chr(0xFFFD) + '\\x00-\\x08\\x0B\\x0C\\x0E-\\x1F]', 'g');

  function joinLines(a, b) {
    if (!a) return b;
    if (!b) return a;
    const last = a[a.length - 1], first = b[0];
    if (tu.isHan(last) || tu.isHan(first) || /[，。、；：！？「」『』（）《》〈〉]/.test(last) || /[，。、；：！？」』）》〉]/.test(first)) return a + b;
    if (last === '-' && /[A-Za-z]/.test(a[a.length - 2] || '') && /^[a-z]/.test(b)) return a.slice(0, -1) + b;
    return a + ' ' + b;
  }

  /* ---------------- TXT ---------------- */

  const TRAD_HINT = '這為個國們時來對會發動過說種後學經進電裡現實從業應開還關間樣與數體機當點將並無麼長門問題頭變價東車書';
  const SIMP_HINT = '这为个国们时来对会发动过说种后学经进电里现实从业应开还关间样与数体机当点将并无么长门问题头变价东车书';
  function scoreHint(text, hint) {
    let n = 0;
    const set = new Set(hint.split(''));
    for (const ch of text) if (set.has(ch)) n++;
    return n;
  }

  function decodeText(bytes) {
    if (bytes[0] === 0xEF && bytes[1] === 0xBB && bytes[2] === 0xBF) return { text: new TextDecoder('utf-8').decode(bytes.subarray(3)), enc: 'UTF-8' };
    if (bytes[0] === 0xFF && bytes[1] === 0xFE) return { text: new TextDecoder('utf-16le').decode(bytes.subarray(2)), enc: 'UTF-16LE' };
    if (bytes[0] === 0xFE && bytes[1] === 0xFF) return { text: new TextDecoder('utf-16be').decode(bytes.subarray(2)), enc: 'UTF-16BE' };
    try { return { text: new TextDecoder('utf-8', { fatal: true }).decode(bytes), enc: 'UTF-8' }; } catch (e) { /* 改試其他編碼 */ }
    const cands = [];
    for (const enc of ['big5', 'gb18030']) {
      try {
        const t = new TextDecoder(enc).decode(bytes);
        const bad = (t.match(/�/g) || []).length;
        const hint = scoreHint(t, enc === 'big5' ? TRAD_HINT : SIMP_HINT);
        cands.push({ text: t, enc: enc === 'big5' ? 'Big5' : 'GB18030', bad, hint });
      } catch (e) { /* 此瀏覽器不支援該編碼 */ }
    }
    if (!cands.length) return { text: new TextDecoder('utf-8').decode(bytes), enc: 'UTF-8（含無法解碼字元）', bad: 1 };
    cands.sort((a, b) => a.bad - b.bad || b.hint - a.hint);
    return cands[0];
  }

  function paragraphsFromPlain(text) {
    text = text.replace(/\r\n?/g, '\n').replace(LINE_SEP_RE, '\n');
    const pages = text.split('\f');
    const hasFF = pages.length > 1 && pages.some(p => p.trim());
    const out = [];
    pages.forEach((pg, pi) => {
      const blank = /\n[ \t　]*\n/.test(pg);
      const blocks = blank ? pg.split(/\n[ \t　]*\n+/) : [pg];
      for (const b of blocks) {
        const rawLines = b.split('\n');
        let cur = null;
        const push = () => { if (cur && cur.text.trim()) out.push(cur); cur = null; };
        for (const raw of rawLines) {
          const line = raw.replace(/\s+$/, '');
          const t = line.trim();
          if (!t) { if (!blank) push(); continue; }
          const indented = /^(?:[ \t]{2,}|　)/.test(line);
          const head = TCC.structure.patternHeading(t);
          if (!blank || head || indented || (cur && cur.head)) push();
          if (!cur) cur = { text: t, page: hasFF ? pi + 1 : null, lineCount: 1, head: !!head };
          else { cur.text = joinLines(cur.text, t); cur.lineCount++; }
          if (!blank) push();
        }
        push();
      }
    });
    return { paras: out, hasFF, pageCount: hasFF ? pages.length : null };
  }

  function extractPlain(text, name, role, format, size, enc) {
    const doc = newDoc(name, role, format, size);
    doc.meta.encoding = enc || 'UTF-8';
    const r = paragraphsFromPlain(text);
    r.paras.forEach((p, i) => {
      doc.paragraphs.push({ idx: i, text: p.text, page: p.page, pageEnd: p.page, lineCount: p.lineCount });
    });
    if (r.hasFF) { doc.pageMode = 'txt-ff'; doc.pageCount = r.pageCount; warn(doc, 'info', 'page-ff', '依文字檔中的分頁符號推算頁碼。'); }
    else { doc.pageMode = 'none'; warn(doc, 'info', 'no-page', format === 'paste' ? '貼上的文字沒有頁碼資訊，結果以段落位置標示。' : '純文字檔沒有頁碼資訊，結果以段落位置標示。'); }
    finish(doc);
    return doc;
  }

  function extractTxtBytes(bytes, name, role) {
    const d = decodeText(bytes);
    const doc = extractPlain(d.text, name, role, 'txt', bytes.length, d.enc);
    if (d.enc !== 'UTF-8') warn(doc, 'info', 'enc', '偵測到文字編碼為 ' + d.enc + '。');
    if (d.bad) warn(doc, 'warn', 'enc-bad', '有 ' + d.bad + ' 個字元無法解碼，可能出現亂碼；建議另存為 UTF-8 後重新上傳。');
    return doc;
  }

  function extractPasted(text, name, role) {
    return extractPlain(text, name || '貼上的文字', role, 'paste', text.length, 'UTF-8');
  }

  /* ---------------- DOCX ---------------- */

  function decodeEntities(s) {
    return s.replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-fA-F]+);/g, (m, e) => {
      if (e === 'lt') return '<';
      if (e === 'gt') return '>';
      if (e === 'amp') return '&';
      if (e === 'quot') return '"';
      if (e === 'apos') return "'";
      if (e[1] === 'x' || e[1] === 'X') return String.fromCodePoint(parseInt(e.slice(2), 16));
      return String.fromCodePoint(parseInt(e.slice(1), 10));
    });
  }

  function parseAttrs(str) {
    const o = {};
    if (!str) return o;
    const re = /([\w:.\-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
    let m;
    while ((m = re.exec(str))) o[m[1]] = decodeEntities(m[2] !== undefined ? m[2] : m[3]);
    return o;
  }

  /** 逐一產生 XML 標記（不建 DOM，可在瀏覽器與 Node 共用）。 */
  function xmlEach(xml, fn) {
    const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<(\/?)([^\s>\/]+)([^>]*?)(\/?)>|([^<]+)/g;
    let m;
    while ((m = re.exec(xml))) {
      if (m[6] !== undefined) { fn('text', null, m[6], m.index, m.index + m[0].length); continue; }
      if (m[1] !== undefined) { fn('text', null, m[1], m.index, m.index + m[0].length, true); continue; }
      if (!m[3]) continue;
      if (m[2]) fn('close', m[3], '', m.index, m.index + m[0].length);
      else fn(m[5] ? 'empty' : 'open', m[3], m[4], m.index, m.index + m[0].length);
    }
  }

  const ON = a => a === undefined || a === null ? true : !/^(0|false|off|none)$/i.test(a);
  const num = v => (v === undefined || v === null || v === '' ? null : Number(v));

  function parseStyles(xml) {
    const st = { byId: new Map(), defaults: { pPr: {}, rPr: {} }, defaultPara: null };
    if (!xml) return st;
    let cur = null, ctx = [];
    xmlEach(xml, (type, name, attr, s, e) => {
      if (type === 'text') return;
      if (type === 'close') { if (name === 'w:style') cur = null; ctx.pop(); return; }
      const a = parseAttrs(attr);
      const parent = ctx[ctx.length - 1];
      if (name === 'w:style') {
        cur = { id: a['w:styleId'], type: a['w:type'], isDefault: ON(a['w:default']) && a['w:default'] !== undefined, name: '', basedOn: null, pPr: {}, rPr: {} };
        st.byId.set(cur.id, cur);
        if (cur.type === 'paragraph' && cur.isDefault) st.defaultPara = cur.id;
      } else if (cur) {
        if (name === 'w:name') cur.name = a['w:val'] || '';
        else if (name === 'w:basedOn') cur.basedOn = a['w:val'];
        else if (parent === 'w:pPr') readPPrChild(cur.pPr, name, a);
        else if (parent === 'w:rPr') readRPrChild(cur.rPr, name, a);
      } else if (ctx.includes('w:docDefaults')) {
        if (parent === 'w:pPr') readPPrChild(st.defaults.pPr, name, a);
        else if (parent === 'w:rPr') readRPrChild(st.defaults.rPr, name, a);
      }
      if (type === 'open') ctx.push(name);
    });
    return st;
  }

  function readPPrChild(o, name, a) {
    if (name === 'w:ind') o.ind = Object.assign(o.ind || {}, {
      left: num(a['w:left'] !== undefined ? a['w:left'] : a['w:start']), right: num(a['w:right'] !== undefined ? a['w:right'] : a['w:end']),
      hanging: num(a['w:hanging']), firstLine: num(a['w:firstLine']), leftChars: num(a['w:leftChars'] !== undefined ? a['w:leftChars'] : a['w:startChars']),
      hangingChars: num(a['w:hangingChars']), firstLineChars: num(a['w:firstLineChars']), rightChars: num(a['w:rightChars'] !== undefined ? a['w:rightChars'] : a['w:endChars']),
    });
    else if (name === 'w:spacing') o.spacing = Object.assign(o.spacing || {}, { line: num(a['w:line']), lineRule: a['w:lineRule'] || (a['w:line'] ? 'auto' : undefined), before: num(a['w:before']), after: num(a['w:after']),
      beforeLines: num(a['w:beforeLines']), afterLines: num(a['w:afterLines']) });
    else if (name === 'w:jc') o.jc = a['w:val'];
    else if (name === 'w:outlineLvl') o.outlineLvl = num(a['w:val']);
    else if (name === 'w:pStyle') o.pStyle = a['w:val'];
    else if (name === 'w:numPr') o.numPr = true;
    else if (name === 'w:keepNext') o.keepNext = true;
    else if (name === 'w:pageBreakBefore') o.pageBreakBefore = ON(a['w:val']);
  }

  function readRPrChild(o, name, a) {
    if (name === 'w:i' || name === 'w:iCs') { if (name === 'w:i') o.i = ON(a['w:val']); }
    else if (name === 'w:b') o.b = ON(a['w:val']);
    else if (name === 'w:sz') o.sz = num(a['w:val']);
    else if (name === 'w:rFonts') o.font = a['w:ascii'] || a['w:hAnsi'] || a['w:eastAsia'] || o.font, o.fontEA = a['w:eastAsia'] || o.fontEA;
    else if (name === 'w:color') o.color = a['w:val'];
    else if (name === 'w:vanish') o.vanish = ON(a['w:val']);
    else if (name === 'w:rStyle') o.rStyle = a['w:val'];
    else if (name === 'w:vertAlign') o.vertAlign = a['w:val'];
  }

  function styleChain(styles, id) {
    const chain = [];
    let s = id ? styles.byId.get(id) : null;
    let guard = 0;
    while (s && guard++ < 20) { chain.unshift(s); s = s.basedOn ? styles.byId.get(s.basedOn) : null; }
    return chain;
  }

  function effectivePPr(styles, styleId, direct) {
    const out = { ind: {}, spacing: {}, jc: null, outlineLvl: null };
    const apply = p => {
      if (!p) return;
      if (p.ind) for (const k in p.ind) if (p.ind[k] !== null && p.ind[k] !== undefined) out.ind[k] = p.ind[k];
      if (p.spacing) for (const k in p.spacing) if (p.spacing[k] !== null && p.spacing[k] !== undefined) out.spacing[k] = p.spacing[k];
      if (p.jc) out.jc = p.jc;
      if (p.outlineLvl !== null && p.outlineLvl !== undefined) out.outlineLvl = p.outlineLvl;
    };
    apply(styles.defaults.pPr);
    for (const s of styleChain(styles, styleId || styles.defaultPara)) apply(s.pPr);
    apply(direct);
    return out;
  }

  function effectiveRPr(styles, pStyleId, rStyleId, direct) {
    const out = {};
    const apply = r => { if (r) for (const k in r) if (r[k] !== undefined && r[k] !== null) out[k] = r[k]; };
    apply(styles.defaults.rPr);
    for (const s of styleChain(styles, pStyleId || styles.defaultPara)) apply(s.rPr);
    if (rStyleId) for (const s of styleChain(styles, rStyleId)) apply(s.rPr);
    apply(direct);
    return out;
  }

  function parseNotes(xml, tag) {
    const map = new Map();
    if (!xml) return map;
    let cur = null, inT = false, ctx = [];
    xmlEach(xml, (type, name, attr, s, e) => {
      if (type === 'text') { if (cur && inT) cur.text += decodeEntities(attr); return; }
      if (type === 'close') {
        if (name === 'w:t') inT = false;
        else if (name === 'w:p' && cur) cur.text += ' ';
        else if (name === tag && cur) { if (!cur.sep) map.set(cur.id, cur.text.replace(/\s+/g, ' ').trim()); cur = null; }
        ctx.pop();
        return;
      }
      const a = parseAttrs(attr);
      if (name === tag) cur = { id: a['w:id'], text: '', sep: !!a['w:type'] && a['w:type'] !== 'normal' };
      else if (name === 'w:t' && type === 'open' && !ctx.includes('w:del')) inT = true;
      if (type === 'open') ctx.push(name);
    });
    return map;
  }

  function parseRels(xml) {
    const m = new Map();
    if (!xml) return m;
    xmlEach(xml, (type, name, attr) => {
      if (name === 'Relationship' && (type === 'empty' || type === 'open')) {
        const a = parseAttrs(attr);
        m.set(a.Id, { type: a.Type, target: a.Target, mode: a.TargetMode });
      }
    });
    return m;
  }

  async function extractDocx(bytes, name, role) {
    const doc = newDoc(name, role, 'docx', bytes.length);
    let z;
    try { z = zip.readZip(bytes); } catch (e) {
      doc.status = 'failed';
      warn(doc, 'error', 'zip', '無法讀取 DOCX：' + e.message + '（若是舊版 .doc，請在 Word 另存新檔為 .docx）');
      return doc;
    }
    const docXml = await zip.getText(z, 'word/document.xml');
    if (!docXml) { doc.status = 'failed'; warn(doc, 'error', 'nodoc', '檔案內找不到 word/document.xml，可能不是 Word 文件。'); return doc; }
    const stylesXml = await zip.getText(z, 'word/styles.xml');
    const styles = parseStyles(stylesXml);
    doc.footnotes = parseNotes(await zip.getText(z, 'word/footnotes.xml'), 'w:footnote');
    const endnotes = parseNotes(await zip.getText(z, 'word/endnotes.xml'), 'w:endnote');
    for (const [k, v] of endnotes) doc.footnotes.set('e' + k, v);
    const rels = parseRels(await zip.getText(z, 'word/_rels/document.xml.rels'));

    const paras = [];
    const tables = [];
    const figures = [];
    const sections = [];
    const tableStack = [];
    const ctx = [];
    const integ = { vanishRuns: 0, vanishSamples: [], whiteRuns: 0, whiteSamples: [], tinyRuns: 0 };
    let p = null, inRun = false, run = null, inT = false, tStart = -1;
    let skip = 0; // w:del、w:moveFrom、文字方塊、mc:Fallback
    let pPrDirect = null, inPPr = false, inRPr = false, rPrDirect = null;
    let rPage = 1, mPage = 1, rBreaks = 0, mBreaks = 0, empties = 0;
    let curSect = null;
    let fnRunStart = -1;
    const SKIP_TAGS = new Set(['w:del', 'w:moveFrom', 'w:txbxContent', 'mc:Fallback', 'w:delText', 'w:delInstrText',
      'w:pPrChange', 'w:rPrChange', 'w:sectPrChange', 'w:tblPrChange', 'w:trPrChange', 'w:tcPrChange', 'w:numberingChange']);

    xmlEach(docXml, (type, tag, attrStr, s, e) => {
      if (type === 'text') {
        if (skip || !p || !inT || !run) return;
        if (run.vanishEff) { integ.vanishRuns++; if (integ.vanishSamples.length < 3) integ.vanishSamples.push(decodeEntities(attrStr).slice(0, 40)); return; }
        const txt = decodeEntities(attrStr);
        const start = p.text.length;
        p.text += txt;
        p.segs.push({ start, end: p.text.length, xs: s, xe: e, i: !!run.eff.i, b: !!run.eff.b, sz: run.eff.sz || null, font: run.eff.font || null });
        if (run.white) { integ.whiteRuns++; if (integ.whiteSamples.length < 3) integ.whiteSamples.push(txt.slice(0, 40)); }
        if (run.tiny) integ.tinyRuns++;
        return;
      }
      if (type === 'close') {
        if (SKIP_TAGS.has(tag)) { skip = Math.max(0, skip - 1); ctx.pop(); return; }
        ctx.pop();
        if (skip) return;
        if (tag === 'w:t') { inT = false; return; }
        if (tag === 'w:pPr' && p) {
          inPPr = false;
          p.pPr = pPrDirect;
          p.pPrEnd = e;
          return;
        }
        if (tag === 'w:rPr' && inRun && run) {
          inRPr = false;
          run.direct = rPrDirect;
          run.eff = effectiveRPr(styles, p && p.styleId, rPrDirect.rStyle, rPrDirect);
          run.vanishEff = !!run.eff.vanish;
          run.white = /^(FFFFFF|white)$/i.test(run.eff.color || '');
          run.tiny = run.eff.sz && run.eff.sz <= 4;
          return;
        }
        if (tag === 'w:r') { if (run && run.fnRef) run.fnRef.runEnd = e; inRun = false; run = null; return; }
        if (tag === 'w:p' && p) {
          p.xmlEnd = e;
          finishPara(p);
          return;
        }
        if (tag === 'w:tbl') {
          const t = tableStack.pop();
          if (t) { t.xmlEnd = e; t.lastPara = paras.length - 1; }
          return;
        }
        if (tag === 'w:sectPr' && curSect) { curSect.xmlEnd = e; curSect = null; return; }
        return;
      }
      // open / empty
      if (type === 'open') ctx.push(tag);
      if (SKIP_TAGS.has(tag)) { if (type === 'open') skip++; return; }
      if (skip) return;
      const a = parseAttrs(attrStr);
      switch (tag) {
        case 'w:p':
          p = { text: '', segs: [], xmlStart: s, openEnd: e, xmlEnd: null, pPr: null, pPrStart: -1, pPrEnd: -1,
            inTable: tableStack.length > 0, tableIndex: tableStack.length ? tableStack[tableStack.length - 1].index : null,
            pageR: rPage, pageM: mPage, pageEndR: rPage, pageEndM: mPage, hasImage: false, footnoteRuns: [], fieldInstr: [], sectBreak: null };
          if (type === 'empty') { p.xmlEnd = e; finishPara(p); }
          return;
        case 'w:pPr':
          if (p && !inRun) { inPPr = true; pPrDirect = {}; p.pPrStart = s; if (type === 'empty') { inPPr = false; p.pPr = {}; p.pPrEnd = e; } }
          return;
        case 'w:rPr':
          if (inRun && run) { inRPr = true; rPrDirect = {}; if (type === 'empty') { inRPr = false; run.direct = {}; run.eff = effectiveRPr(styles, p && p.styleId, null, {}); } }
          return;
        case 'w:r':
          if (p) { inRun = true; run = { xs: s, eff: effectiveRPr(styles, p.pPr && p.pPr.pStyle, null, {}), vanishEff: false }; if (type === 'empty') { inRun = false; run = null; } }
          return;
        case 'w:t':
          if (p && inRun && type === 'open') inT = true;
          return;
        case 'w:tab':
          if (p && inRun && !inPPr) { p.text += '\t'; }
          return;
        case 'w:br':
          if (p && inRun) {
            if (a['w:type'] === 'page') { mPage++; mBreaks++; if (!p.text.length) p.pageM = mPage; else p.pageEndM = mPage; }
            p.text += '\n';
          }
          return;
        case 'w:cr':
          if (p && inRun) p.text += '\n';
          return;
        case 'w:noBreakHyphen':
          if (p && inRun) p.text += '-';
          return;
        case 'w:lastRenderedPageBreak':
          rPage++; rBreaks++;
          if (p) { if (!p.text.trim().length) p.pageR = rPage; else p.pageEndR = rPage; }
          return;
        case 'w:footnoteReference':
        case 'w:endnoteReference':
          if (p && inRun) {
            const id = a['w:id'];
            const marker = tag === 'w:footnoteReference' ? '[註' + id + ']' : '[尾註' + id + ']';
            const at = p.text.length;
            p.text += marker;
            p.footnoteRuns.push({ id, marker, textPos: at, runStart: run ? run.xs : s, runEnd: null });
            if (run) run.fnRef = p.footnoteRuns[p.footnoteRuns.length - 1];
          }
          return;
        case 'w:instrText':
          if (p && type === 'open') p.fieldInstr.push(s);
          return;
        case 'w:drawing':
        case 'w:pict':
        case 'w:object':
          if (p) p.hasImage = true;
          return;
        case 'w:tbl':
          tableStack.push({ index: tables.length, xmlStart: s, firstPara: paras.length, nested: tableStack.length > 0, rows: 0 });
          tables.push(tableStack[tableStack.length - 1]);
          return;
        case 'w:tr':
          if (tableStack.length) tableStack[tableStack.length - 1].rows++;
          return;
        case 'w:sectPr':
          curSect = { xmlStart: s, xmlEnd: type === 'empty' ? e : null, inPara: !!p && inPPr, pgMar: null, pgSz: null, type: 'nextPage', headers: [], footers: [], titlePg: false };
          sections.push(curSect);
          if (p && inPPr) p.sectBreak = curSect;
          if (type === 'empty') curSect = null;
          return;
        default:
          break;
      }
      if (curSect) {
        if (tag === 'w:pgMar') curSect.pgMar = { top: num(a['w:top']), right: num(a['w:right']), bottom: num(a['w:bottom']), left: num(a['w:left']), header: num(a['w:header']), footer: num(a['w:footer']), gutter: num(a['w:gutter']), xs: s, xe: e };
        else if (tag === 'w:pgSz') curSect.pgSz = { w: num(a['w:w']), h: num(a['w:h']), orient: a['w:orient'] || 'portrait' };
        else if (tag === 'w:type') curSect.type = a['w:val'] || 'nextPage';
        else if (tag === 'w:headerReference') curSect.headers.push({ type: a['w:type'] || 'default', rid: a['r:id'] });
        else if (tag === 'w:footerReference') curSect.footers.push({ type: a['w:type'] || 'default', rid: a['r:id'] });
        else if (tag === 'w:titlePg') curSect.titlePg = ON(a['w:val']);
        return;
      }
      if (inPPr && pPrDirect) { readPPrChild(pPrDirect, tag, a); if (tag === 'w:pStyle' && p) p.styleId = a['w:val']; return; }
      if (inRPr && rPrDirect) { readRPrChild(rPrDirect, tag, a); return; }
    });

    function finishPara(pp) {
      const text = pp.text.replace(NBSP_RE, ' ');
      pp.text = text;
      if (pp.pPr && pp.pPr.pageBreakBefore) { mPage++; mBreaks++; pp.pageM = mPage; pp.pageEndM = Math.max(pp.pageEndM, mPage); }
      if (pp.sectBreak && pp.sectBreak.type !== 'continuous') { mPage++; mBreaks++; }
      if (!text.trim()) {
        // 只有圖片的段落不列入段落清單，但記下位置供表圖檢查使用
        if (pp.hasImage) figures.push({ before: paras.length, xmlStart: pp.xmlStart, xmlEnd: pp.xmlEnd, inTable: pp.inTable, page: pp.pageR, pageM: pp.pageM });
        empties++; p = null; return;
      }
      if (pp.hasImage) figures.push({ para: paras.length, before: paras.length, xmlStart: pp.xmlStart, xmlEnd: pp.xmlEnd, inTable: pp.inTable, page: pp.pageR, pageM: pp.pageM, withText: true });
      paras.push(pp);
      p = null;
    }

    // 樣式與段落屬性
    const bodyLefts = [];
    for (const pp of paras) {
      const sid = pp.styleId || (pp.pPr && pp.pPr.pStyle) || styles.defaultPara;
      const st = sid ? styles.byId.get(sid) : null;
      const sname = st ? st.name : '';
      const eff = effectivePPr(styles, sid, pp.pPr);
      pp.styleName = sname;
      pp.eff = eff;
      const lname = sname.toLowerCase();
      let lv = null;
      const hm = /^heading\s*(\d)$/.exec(lname) || /^標題\s*(\d)$/.exec(sname);
      if (hm) lv = Number(hm[1]);
      else if (eff.outlineLvl !== null && eff.outlineLvl !== undefined && eff.outlineLvl < 9 && !/^toc|^目錄/i.test(lname)) lv = eff.outlineLvl + 1;
      pp.styleLevel = lv;
      pp.styleTitle = lname === 'title' || sname === '標題';
      pp.numbered = !!(pp.pPr && pp.pPr.numPr) || (st && st.pPr && st.pPr.numPr);
      pp.quoteStyle = /quote|引文|引用|block\s*text|區塊/i.test(sname);
      if (!lv && !pp.inTable && !pp.numbered) bodyLefts.push(eff.ind.left || 0);
    }
    const leftMode = mode(bodyLefts);
    for (const pp of paras) {
      const ind = pp.eff.ind;
      const hang = (ind.hanging || 0) > 0 || (ind.hangingChars || 0) > 0;
      const left = ind.left || 0, leftChars = ind.leftChars || 0;
      pp.blockQuote = pp.quoteStyle || (!pp.styleLevel && !pp.inTable && !pp.numbered && !hang && (left >= leftMode + 480 || leftChars >= 150));
    }

    // 頁碼模式
    let pageMode = 'none';
    if (rBreaks > 0) pageMode = 'docx-rendered';
    else if (mBreaks > 0) pageMode = 'docx-manual';
    doc.pageMode = pageMode;
    paras.forEach((pp, i) => {
      pp.idx = i;
      if (pageMode === 'docx-rendered') { pp.page = pp.pageR; pp.pageEnd = Math.max(pp.pageR, pp.pageEndR); }
      else if (pageMode === 'docx-manual') { pp.page = pp.pageM; pp.pageEnd = Math.max(pp.pageM, pp.pageEndM); }
      else { pp.page = null; pp.pageEnd = null; }
    });
    doc.pageCount = pageMode === 'docx-rendered' ? rPage : (pageMode === 'docx-manual' ? mPage : null);
    if (pageMode === 'docx-rendered') warn(doc, 'info', 'page-docx', '頁碼依 Word 最後一次排版時留下的分頁記錄推算，可能與實際列印頁碼略有出入。');
    else if (pageMode === 'docx-manual') warn(doc, 'warn', 'page-manual', '檔案沒有 Word 排版分頁記錄，頁碼只依手動分頁推算，實際頁數通常更多；請以段落位置為主。');
    else warn(doc, 'warn', 'page-none', '無法從此 DOCX 確認頁碼（檔案沒有分頁記錄），結果以章節與段落位置標示。');

    // 頁首頁尾的頁碼欄位
    const hf = [];
    sections.forEach((sec, si) => sec.index = si);
    for (const sec of sections) {
      for (const ref of sec.headers.concat(sec.footers)) {
        const rel = rels.get(ref.rid);
        if (!rel) continue;
        const path = 'word/' + rel.target.replace(/^\/?word\//, '').replace(/^\.\//, '');
        const x = await zip.getText(z, path);
        const hasPage = !!x && (/w:instr="\s*PAGE\b/i.test(x) || /<w:instrText[^>]*>\s*PAGE\b/i.test(x));
        let jc = null;
        if (hasPage) {
          const pm = /<w:p\b(?:(?!<\/w:p>)[\s\S])*?(?:w:instr="\s*PAGE\b|<w:instrText[^>]*>\s*PAGE\b)[\s\S]*?<\/w:p>/i.exec(x);
          const jm = pm && /<w:jc w:val="([^"]+)"/.exec(pm[0]);
          jc = jm ? jm[1] : null;
        }
        hf.push({ type: ref.type, kind: sec.headers.includes(ref) ? 'header' : 'footer', path, hasPage, section: sec.index, jc });
      }
    }

    doc.paragraphs = paras;
    doc.docx = { bytes, zip: z, documentXml: docXml, stylesXml, styles, sections, tables, figures, rels, headerFooter: hf, emptyParas: empties };
    doc.integrity = {
      vanishRuns: integ.vanishRuns, vanishSamples: integ.vanishSamples, whiteRuns: integ.whiteRuns,
      whiteSamples: integ.whiteSamples, tinyRuns: integ.tinyRuns,
    };
    if (integ.vanishRuns) warn(doc, 'warn', 'hidden-text', '偵測到 ' + integ.vanishRuns + ' 段 Word「隱藏文字」，列印時看不到，已排除在比對之外：' + integ.vanishSamples.join('／'));
    if (integ.whiteRuns || integ.tinyRuns) warn(doc, 'warn', 'white-text', '偵測到白色或極小字型的文字（' + (integ.whiteRuns + integ.tinyRuns) + ' 段），這類文字仍納入比對，請確認是否為誤植：' + integ.whiteSamples.join('／'));
    if (!paras.length) { doc.status = 'failed'; warn(doc, 'error', 'empty', '這份 DOCX 沒有可擷取的文字。'); }
    finish(doc);
    return doc;
  }

  function mode(arr) {
    if (!arr.length) return 0;
    const c = new Map();
    for (const v of arr) c.set(v, (c.get(v) || 0) + 1);
    let best = arr[0], n = 0;
    for (const [v, k] of c) if (k > n) { n = k; best = v; }
    return best;
  }

  /* ---------------- PDF ---------------- */

  let pdfjsPromise = null;
  let pdfjsOverride = null;
  let baseUrl = '';
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const s = document.createElement('script');
      s.src = src;
      s.onload = () => resolve();
      s.onerror = () => reject(new Error('無法載入 ' + src));
      document.head.appendChild(s);
    });
  }
  function b64ToBytes(b64) {
    const bin = atob(b64);
    const u = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
    return u;
  }
  class ScriptCMapReaderFactory {
    constructor(opts) { this.baseUrl = (opts && opts.baseUrl) || (baseUrl + 'vendor/pdfjs/cmaps-js/'); }
    async fetch({ name }) {
      if (!name) throw new Error('CMap name must be specified.');
      const store = root.TCC_CMAPS = root.TCC_CMAPS || {};
      if (!store[name]) await loadScript(this.baseUrl + encodeURIComponent(name) + '.js');
      if (!store[name]) throw new Error('Unable to load CMap ' + name);
      return { cMapData: b64ToBytes(store[name]), compressionType: 1 };
    }
  }
  async function ensurePdfjs() {
    if (pdfjsOverride) return pdfjsOverride;
    if (!pdfjsPromise) {
      pdfjsPromise = (async () => {
        if (!root.pdfjsLib) await loadScript(baseUrl + 'vendor/pdfjs/pdf.min.js');
        const lib = root.pdfjsLib;
        lib.GlobalWorkerOptions.workerSrc = baseUrl + 'vendor/pdfjs/pdf.worker.min.js';
        // file:// 不能建立 Web Worker：預先以 <script> 載入，pdf.js 會改在主執行緒處理
        if (typeof location !== 'undefined' && location.protocol === 'file:' && !root.pdfjsWorker) await loadScript(baseUrl + 'vendor/pdfjs/pdf.worker.min.js');
        return lib;
      })().catch(e => { pdfjsPromise = null; throw e; });
    }
    return pdfjsPromise;
  }

  function lineItems(items, pageNo) {
    const lines = [];
    let cur = null;
    const flush = () => { if (cur && cur.text.trim()) { cur.text = cur.text.replace(/\s+$/, ''); lines.push(cur); } cur = null; };
    for (const it of items) {
      if (typeof it.str !== 'string') continue;
      const str = tu.fixCompatIdeographs(it.str);
      const t = it.transform || [1, 0, 0, 1, 0, 0];
      const fs = Math.max(1, Math.hypot(t[2], t[3]) || it.height || 10);
      const x = t[4], y = t[5];
      if (str === '') { if (it.hasEOL) flush(); continue; }
      const rotated = Math.abs(t[1]) > 0.01;
      if (cur && !rotated && Math.abs(y - cur.y) <= Math.max(1.5, Math.min(fs, cur.fs0) * 0.45) && x >= cur.xMin - 2) {
        const gap = x - cur.xEnd;
        if (gap > Math.min(fs, cur.fs0) * 0.18 && needSpace(cur.text, str)) cur.text += ' ';
        cur.text += str;
        cur.xEnd = Math.max(cur.xEnd, x + (it.width || 0));
        cur.fsSum += fs * str.length; cur.chars += str.length;
      } else {
        flush();
        cur = { y, x, xMin: x, xEnd: x + (it.width || 0), text: str, fs0: fs, fsSum: fs * str.length, chars: str.length, page: pageNo, rotated };
      }
      if (it.hasEOL) flush();
    }
    flush();
    for (const l of lines) l.fs = l.fsSum / Math.max(1, l.chars);
    return lines;
  }

  function needSpace(a, b) {
    const last = a[a.length - 1] || '', first = b[0] || '';
    if (!last || /\s/.test(last) || /\s/.test(first)) return false;
    if (tu.isHan(last) || tu.isHan(first)) return false;
    if (/[，。、；：！？「」『』（）《》〈〉]/.test(last + first)) return false;
    return true;
  }

  const PAGE_NUM_RE = /^(?:[-–—~\s]*(\d{1,4})[-–—~\s]*|第\s*(\d{1,4})\s*頁|頁\s*(\d{1,4})|page\s+(\d{1,4})(?:\s+of\s+\d+)?|(\d{1,4})\s*\/\s*\d{1,4})$/i;

  function median(a) { if (!a.length) return 0; const s = a.slice().sort((x, y) => x - y); return s[Math.floor(s.length / 2)]; }
  function pct(a, q) { if (!a.length) return 0; const s = a.slice().sort((x, y) => x - y); return s[Math.min(s.length - 1, Math.floor(s.length * q))]; }

  function parasFromLines(lines) {
    const gaps = [];
    for (let i = 1; i < lines.length; i++) {
      const g = lines[i - 1].y - lines[i].y;
      if (g > 0 && g < lines[i].fs * 3) gaps.push(g);
    }
    const medGap = median(gaps) || 14;
    const leftMode = mode(lines.map(l => Math.round(l.xMin / 2) * 2));
    const rightMax = pct(lines.map(l => l.xEnd), 0.9);
    const paras = [];
    let cur = null;
    for (let i = 0; i < lines.length; i++) {
      const l = lines[i];
      const t = l.text.trim();
      const prev = lines[i - 1];
      const headLike = t.length <= 50 && !!TCC.structure.patternHeading(t);
      let brk = !cur;
      if (!brk) {
        const g = prev.y - l.y;
        const pt = prev.text.trim();
        const finalP = /[。！？!?：:」』”]$|[.]["”’)]?$/.test(pt);
        const prevShort = prev.xEnd < rightMax - prev.fs * 2.5;
        const indented = l.xMin > leftMode + l.fs * 1.2;
        if (g < -l.fs * 0.5 || g > medGap * 1.6) brk = true;
        else if (Math.abs(l.fs - prev.fs) >= 0.6) brk = true;
        else if (finalP && (prevShort || indented)) brk = true;
        else if (headLike || cur.head) brk = true;
      }
      if (brk) { cur = { text: t, page: l.page, head: headLike, lines: 1, xMin: l.xMin, fs: l.fs }; paras.push(cur); }
      else { cur.text = joinLines(cur.text, t); cur.lines++; }
    }
    return paras;
  }

  async function extractPdf(bytes, name, role, opts) {
    opts = opts || {};
    const doc = newDoc(name, role, 'pdf', bytes.length);
    let lib;
    try { lib = await ensurePdfjs(); } catch (e) {
      doc.status = 'failed'; warn(doc, 'error', 'pdfjs', 'PDF 元件載入失敗：' + e.message); return doc;
    }
    let pdf;
    let needsPassword = false;
    try {
      const params = {
        data: bytes.slice(), isEvalSupported: false, disableFontFace: true, useSystemFonts: false, verbosity: 0,
        CMapReaderFactory: opts.CMapReaderFactory || ScriptCMapReaderFactory,
        cMapUrl: opts.cMapUrl || (baseUrl + 'vendor/pdfjs/cmaps-js/'), cMapPacked: true,
      };
      if (opts.StandardFontDataFactory) params.StandardFontDataFactory = opts.StandardFontDataFactory;
      if (opts.standardFontDataUrl) params.standardFontDataUrl = opts.standardFontDataUrl;
      const task = lib.getDocument(params);
      task.onPassword = () => { needsPassword = true; task.destroy(); };
      pdf = await task.promise;
    } catch (e) {
      doc.status = 'failed';
      const msg = String(e && (e.name || '') + ' ' + (e.message || ''));
      if (needsPassword || /password/i.test(msg)) warn(doc, 'error', 'password', 'PDF 設有密碼保護，無法擷取文字。請先移除保護後再上傳。');
      else warn(doc, 'error', 'pdf-open', '無法開啟 PDF（' + (e.message || e) + '）。檔案可能損毀。');
      return doc;
    }
    const n = pdf.numPages;
    doc.pageCount = n;
    doc.pageMode = 'pdf';
    let labels = null;
    try { labels = await pdf.getPageLabels(); } catch (e) { labels = null; }
    const pages = [];
    const noText = [], garbled = [], imageOnly = [];
    for (let pn = 1; pn <= n; pn++) {
      if (opts.onProgress) opts.onProgress(pn, n);
      const page = await pdf.getPage(pn);
      const vp = page.getViewport({ scale: 1 });
      let tc;
      try { tc = await page.getTextContent({ includeMarkedContent: false }); } catch (e) { tc = { items: [] }; }
      const lines = lineItems(tc.items, pn);
      const textLen = lines.reduce((s, l) => s + l.text.replace(/\s/g, '').length, 0);
      if (textLen < 8) {
        let hasImg = false;
        try {
          const ops = await page.getOperatorList();
          const O = lib.OPS;
          hasImg = ops.fnArray.some(f => f === O.paintImageXObject || f === O.paintInlineImageXObject || f === O.paintImageMaskXObject || f === O.paintJpegXObject);
        } catch (e) { hasImg = false; }
        noText.push(pn);
        if (hasImg) imageOnly.push(pn);
      } else {
        const all = lines.map(l => l.text).join('');
        const bad = (all.match(GARBLED_RE) || []).length;
        if (bad / Math.max(1, all.length) > 0.05) garbled.push(pn);
      }
      pages.push({ pn, lines, h: vp.height, w: vp.width });
      page.cleanup();
    }
    await pdf.destroy();

    // 頁首頁尾：頂部／底部 8% 內、在多數頁面重複出現的行；單獨數字視為版面頁碼
    const zone = (l, h) => (l.y > h * 0.92 ? 'top' : (l.y < h * 0.08 ? 'bottom' : null));
    const counts = new Map();
    const textPages = pages.filter(pg => pg.lines.length);
    for (const pg of textPages) {
      const seen = new Set();
      for (const l of pg.lines) {
        if (!zone(l, pg.h)) continue;
        const k = l.text.replace(/\d+/g, '#').replace(/\s+/g, '');
        if (seen.has(k)) continue;
        seen.add(k);
        counts.set(k, (counts.get(k) || 0) + 1);
      }
    }
    const minRep = Math.max(2, Math.ceil(textPages.length * 0.5));
    const printed = new Map();
    let removedHF = 0;
    for (const pg of pages) {
      pg.body = [];
      for (const l of pg.lines) {
        const z = zone(l, pg.h);
        const t = l.text.trim();
        if (z) {
          const pm = PAGE_NUM_RE.exec(t);
          if (pm) { const v = Number(pm[1] || pm[2] || pm[3] || pm[4] || pm[5]); if (v) printed.set(pg.pn, v); removedHF++; continue; }
          const k = t.replace(/\d+/g, '#').replace(/\s+/g, '');
          if (textPages.length >= 2 && (counts.get(k) || 0) >= minRep) {
            removedHF++;
            const nums = t.match(/\b\d{1,4}\b/g);
            if (nums && !printed.has(pg.pn)) {
              // 頁首中的頁碼（如「12 | 期刊名」）
              const edge = /^(\d{1,4})\s*[|｜]/.exec(t) || /[|｜]\s*(\d{1,4})$/.exec(t);
              if (edge) printed.set(pg.pn, Number(edge[1]));
            }
            continue;
          }
        }
        pg.body.push(l);
      }
    }
    // 版面頁碼推測：多數頁面「印刷頁碼－PDF 頁序」為固定差值才採用
    let printedInfo = null;
    if (printed.size >= 2) {
      const offs = new Map();
      for (const [pn, v] of printed) offs.set(v - pn, (offs.get(v - pn) || 0) + 1);
      let bestOff = 0, bestN = 0;
      for (const [o, k] of offs) if (k > bestN) { bestN = k; bestOff = o; }
      if (bestN / printed.size >= 0.6) printedInfo = { offset: bestOff, source: 'footer' };
    }
    let labelInfo = null;
    if (labels && labels.some((l, i) => l && l !== String(i + 1))) labelInfo = labels;

    // 段落
    const paras = [];
    for (const pg of pages) {
      const ps = parasFromLines(pg.body);
      for (const pp of ps) paras.push({ text: pp.text, page: pg.pn, pageEnd: pg.pn, lineCount: pp.lines, head: pp.head });
    }
    // 跨頁接續
    const merged = [];
    for (const pp of paras) {
      const last = merged[merged.length - 1];
      if (last && pp.page === last.pageEnd + 1 && !last.head && !pp.head && !/[。！？!?：:」』”.]["”’)]?$/.test(last.text) &&
        (tu.isHan(pp.text[0]) || /^[a-z(（]/.test(pp.text))) {
        last.text = joinLines(last.text, pp.text);
        last.pageEnd = pp.page;
        last.lineCount += pp.lineCount;
        continue;
      }
      merged.push(Object.assign({}, pp));
    }
    merged.forEach((pp, i) => {
      pp.idx = i;
      pp.text = tu.fixCompatIdeographs(pp.text);
      if (labelInfo) { pp.printedPage = labelInfo[pp.page - 1] || null; pp.printedSource = 'labels'; }
      else if (printedInfo) { pp.printedPage = pp.page + printedInfo.offset; pp.printedSource = 'footer'; }
    });
    doc.paragraphs = merged;
    doc.meta.printed = labelInfo ? 'labels' : (printedInfo ? 'footer' : null);
    doc.meta.printedOffset = printedInfo ? printedInfo.offset : null;
    doc.meta.removedHeaderFooterLines = removedHF;
    doc.meta.pagesNoText = noText;
    doc.meta.pagesImageOnly = imageOnly;
    doc.meta.pagesGarbled = garbled;

    if (noText.length === n) {
      doc.status = 'failed';
      warn(doc, 'error', 'scanned', '整份 PDF 都沒有可擷取的文字' + (imageOnly.length ? '（頁面為影像，疑似掃描檔）' : '') + '。請先用 OCR 轉成可搜尋的 PDF，或改上傳 DOCX／TXT。本工具目前不提供 OCR。');
    } else if (noText.length) {
      doc.status = 'partial';
      warn(doc, 'warn', 'scanned-pages', '第 ' + compactPages(noText) + ' 頁沒有文字層' + (imageOnly.length ? '（其中 ' + compactPages(imageOnly) + ' 頁為影像，疑似掃描）' : '') + '，這些頁面未納入比對。');
    }
    if (garbled.length) {
      if (doc.status === 'ok') doc.status = 'partial';
      warn(doc, 'warn', 'garbled', '第 ' + compactPages(garbled) + ' 頁的文字可能是亂碼（字型缺少 Unicode 對應），比對結果可能不完整。');
    }
    if (labelInfo) warn(doc, 'info', 'page-labels', '頁碼同時顯示 PDF 頁序與檔案內建的頁碼標籤。');
    else if (printedInfo) warn(doc, 'info', 'page-printed', '從頁首／頁尾推測版面頁碼（PDF 第 1 頁 ≈ 版面第 ' + (1 + printedInfo.offset) + ' 頁）；引用頁碼請以原刊物為準。');
    else warn(doc, 'info', 'page-pdf', '頁碼以 PDF 頁序表示；未偵測到印刷頁碼，引用時請另行核對原刊物頁碼。');
    if (removedHF) warn(doc, 'info', 'hf', '已排除 ' + removedHF + ' 行頁首、頁尾或頁碼。');
    if (!merged.length && doc.status !== 'failed') { doc.status = 'failed'; warn(doc, 'error', 'empty', '沒有擷取到段落文字。'); }
    warn(doc, 'info', 'para-approx', 'PDF 段落是依版面位置重組的，段落編號僅供定位參考。');
    finish(doc);
    return doc;
  }

  function compactPages(arr) {
    const out = [];
    let a = null, b = null;
    for (const v of arr) {
      if (a === null) { a = b = v; continue; }
      if (v === b + 1) { b = v; continue; }
      out.push(a === b ? String(a) : a + '–' + b);
      a = b = v;
    }
    if (a !== null) out.push(a === b ? String(a) : a + '–' + b);
    return out.join('、');
  }

  /* ---------------- 共用 ---------------- */

  function finish(doc) {
    TCC.structure.annotate(doc);
    let chars = 0, units = 0;
    for (const p of doc.paragraphs) { chars += p.text.length; }
    for (const p of doc.paragraphs) if (p.kind === 'body') units += tu.unitsOf(p.text).total;
    doc.stats = { paragraphs: doc.paragraphs.length, chars, bodyUnits: units, headings: doc.paragraphs.filter(p => p.kind === 'heading').length,
      refs: doc.refEntries.length, toc: doc.paragraphs.filter(p => p.kind === 'toc').length };
    doc.textHash = tu.hash32(doc.paragraphs.map(p => p.text).join('\n'));
    if (doc.integrity && doc.integrity.hiddenChars) warn(doc, 'warn', 'hidden-chars', '文字中有 ' + doc.integrity.hiddenChars + ' 個零寬或隱藏控制字元；比對時已忽略，不影響相似比例。');
    if (doc.integrity && doc.integrity.confusableWords && doc.integrity.confusableWords.length) warn(doc, 'warn', 'confusable', '有英文詞混用了外形相似的西里爾／希臘字母（例如：' + doc.integrity.confusableWords.slice(0, 3).join('、') + '）；比對時已還原為一般字母。');
    roleNotes(doc);
  }

  /** 依文件目前的角色（草稿或來源）加上或移除只和草稿有關的提示；自動分辨或手動更換角色後也要呼叫 */
  function roleNotes(doc) {
    doc.warnings = doc.warnings.filter(w => w.code !== 'no-chapters');
    if (doc.role === 'draft' && doc.status !== 'failed' && doc.headingMode === 'pattern' && (doc.chapters || []).length <= 1) {
      warn(doc, 'info', 'no-chapters', '未偵測到章節標題，只能比對全文。可在 Word 使用「標題 1／標題 2」樣式，或以「第一章」「1. Introduction」等格式開頭。');
    }
  }

  async function extractFile(file, role, opts) {
    const name = file.name || '未命名';
    const ext = (name.split('.').pop() || '').toLowerCase();
    const bytes = new Uint8Array(await file.arrayBuffer());
    const magicPdf = bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46;
    const magicZip = bytes[0] === 0x50 && bytes[1] === 0x4B;
    if (ext === 'doc' && !magicZip) {
      const d = newDoc(name, role, 'doc', bytes.length);
      d.status = 'failed';
      warn(d, 'error', 'doc', '不支援舊版 Word（.doc）。請在 Word 選「另存新檔」→「Word 文件（.docx）」後再上傳。');
      return d;
    }
    if (ext === 'pdf' || magicPdf) return extractPdf(bytes, name, role, opts);
    if (ext === 'docx' || (magicZip && ext !== 'zip')) return extractDocx(bytes, name, role, opts);
    if (['txt', 'md', 'text', 'csv'].includes(ext) || file.type === 'text/plain') return extractTxtBytes(bytes, name, role);
    const d = newDoc(name, role, ext || 'unknown', bytes.length);
    d.status = 'failed';
    warn(d, 'error', 'format', '不支援這種檔案格式（.' + ext + '）。請上傳 PDF、DOCX 或 TXT，或直接貼上文字。');
    return d;
  }

  const api = {
    extractFile, extractPasted, extractTxtBytes, extractDocx, extractPdf, decodeText, paragraphsFromPlain, roleNotes,
    xmlEach, parseAttrs, decodeEntities, parseStyles, effectivePPr, effectiveRPr, joinLines, compactPages,
    setPdfjs(lib) { pdfjsOverride = lib; }, setBaseUrl(u) { baseUrl = u; }, ScriptCMapReaderFactory,
  };
  TCC.extract = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

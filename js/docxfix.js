/* Word 文件（DOCX）的低階修改：段落屬性（縮排、行距、對齊、樣式）、文字格式（斜體／粗體）、
 * run 內的文字替換、節（邊界、頁首／頁尾頁碼）。
 * 安全原則：修改一段之前，先用該段 XML 重建文字；與擷取到的文字完全一致才修改，修改後再重建一次核對，
 * 任何一步對不上就放棄這段（改列為人工處理），不會冒險改壞原文。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const chr = String.fromCharCode;
  const NBSP_RE = new RegExp(chr(0xA0), 'g');
  const BAD_XML = new RegExp('[' + chr(0) + '-' + chr(8) + chr(11) + chr(12) + chr(14) + '-' + chr(31) + chr(0xFFFE) + chr(0xFFFF) + ']', 'g');

  function escText(s) { return String(s).replace(BAD_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
  function escAttr(s) { return escText(s).replace(/"/g, '&quot;'); }
  function decode(s) {
    return String(s).replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-fA-F]+);/g, (m, e) => {
      if (e === 'lt') return '<';
      if (e === 'gt') return '>';
      if (e === 'amp') return '&';
      if (e === 'quot') return '"';
      if (e === 'apos') return "'";
      if (e[1] === 'x' || e[1] === 'X') return String.fromCodePoint(parseInt(e.slice(2), 16));
      return String.fromCodePoint(parseInt(e.slice(1), 10));
    });
  }

  // OOXML 子元素順序（Word 會檢查順序，放錯位置可能被視為損毀）
  const PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd',
    'tabs', 'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd',
    'snapToGrid', 'spacing', 'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment',
    'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange'].map(x => 'w:' + x);
  const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
    'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr',
    'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange'].map(x => 'w:' + x);
  const SECT_ORDER = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType',
    'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange'].map(x => 'w:' + x);
  const SKIP_TAGS = new Set(['w:del', 'w:moveFrom', 'w:txbxContent', 'mc:Fallback', 'w:delText', 'w:delInstrText',
    'w:pPrChange', 'w:rPrChange', 'w:sectPrChange', 'w:tblPrChange', 'w:trPrChange', 'w:tcPrChange', 'w:numberingChange']);

  const TAG_RE = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[[\s\S]*?\]\]>|<(\/?)([^\s>\/!?]+)([^>]*?)(\/?)>/g;

  /** 從 start（某個開始標籤的位置）找出該元素的結尾位置。 */
  function elementEnd(xml, start) {
    const re = new RegExp(TAG_RE.source, 'g');
    re.lastIndex = start;
    let depth = 0;
    let m;
    while ((m = re.exec(xml))) {
      if (!m[2]) continue;
      if (m[1]) { depth--; if (depth === 0) return re.lastIndex; }
      else if (m[4]) { if (depth === 0) return re.lastIndex; }
      else depth++;
    }
    return xml.length;
  }

  /** from～to 範圍內的直接子元素。 */
  function children(xml, from, to) {
    const out = [];
    const re = new RegExp(TAG_RE.source, 'g');
    re.lastIndex = from;
    let m;
    while ((m = re.exec(xml)) && m.index < to) {
      if (!m[2] || m[1]) continue;
      const end = m[4] ? re.lastIndex : elementEnd(xml, m.index);
      out.push({ name: m[2], start: m.index, end, openEnd: re.lastIndex, selfClosing: !!m[4], attrs: m[3] });
      re.lastIndex = end;
    }
    return out;
  }

  function parseAttrs(str) {
    const out = [];
    const re = /([\w:.\-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
    let m;
    while ((m = re.exec(str || ''))) out.push([m[1], decode(m[2] !== undefined ? m[2] : m[3])]);
    return out;
  }
  function attrsXml(list) { return list.map(([k, v]) => ' ' + k + '="' + escAttr(v) + '"').join(''); }
  function getAttr(list, k) { const x = list.find(a => a[0] === k); return x ? x[1] : undefined; }
  function setAttr(list, k, v) {
    const i = list.findIndex(a => a[0] === k);
    if (v === null || v === undefined) { if (i >= 0) list.splice(i, 1); return list; }
    if (i >= 0) list[i][1] = String(v); else list.push([k, String(v)]);
    return list;
  }

  /** 容器元素（如 <w:pPr>…</w:pPr>）的開頭、內容與結尾。 */
  function splitContainer(el) {
    const m = /^<([\w:.-]+)\b([^>]*?)(\/?)>/.exec(el);
    if (!m) return null;
    if (m[3]) return { tag: m[1], open: '<' + m[1] + m[2] + '>', inner: '', close: '</' + m[1] + '>' };
    const close = '</' + m[1] + '>';
    const ci = el.lastIndexOf(close);
    return { tag: m[1], open: m[0], inner: el.slice(m[0].length, ci < 0 ? el.length : ci), close };
  }

  function getChild(el, name) {
    const c = splitContainer(el);
    if (!c) return null;
    const k = children(c.inner, 0, c.inner.length).find(x => x.name === name);
    return k ? c.inner.slice(k.start, k.end) : null;
  }

  /** 在容器中設定（或刪除）子元素，依 schema 順序放到正確位置。 */
  function setChild(el, name, newChild, order) {
    const c = splitContainer(el);
    const kids = children(c.inner, 0, c.inner.length);
    const parts = kids.filter(k => k.name !== name).map(k => ({ name: k.name, xml: c.inner.slice(k.start, k.end) }));
    if (newChild) {
      const rank = order.indexOf(name);
      let at = parts.length;
      if (rank >= 0) {
        for (let i = 0; i < parts.length; i++) {
          const r = order.indexOf(parts[i].name);
          if (r > rank) { at = i; break; }
        }
      }
      parts.splice(at, 0, { name, xml: newChild });
    }
    return c.open + parts.map(p => p.xml).join('') + c.close;
  }

  function elAttrs(elXml) {
    const m = /^<[\w:.-]+\b([^>]*?)\/?>/.exec(elXml || '');
    return m ? parseAttrs(m[1]) : [];
  }

  /* ---------------- 段落屬性 ---------------- */

  /**
   * spec：{ left, leftChars, firstLine, hanging, firstLineChars, hangingChars, zero:[屬性名] }（單位：twip／百分之一字元）
   * Word 以「字元」為單位的值優先於 twip；改用 twip 時，若樣式原本用字元，要把該字元屬性設為 0（列在 zero）。
   */
  function buildInd(existing, spec) {
    const a = elAttrs(existing);
    for (const k of ['w:firstLine', 'w:hanging', 'w:firstLineChars', 'w:hangingChars']) setAttr(a, k, null);
    if (spec.left !== undefined) {
      if (getAttr(a, 'w:start') !== undefined) setAttr(a, 'w:start', spec.left); else setAttr(a, 'w:left', spec.left);
      if (spec.leftChars === undefined && (getAttr(a, 'w:leftChars') !== undefined || getAttr(a, 'w:startChars') !== undefined)) {
        setAttr(a, 'w:startChars', null);
        setAttr(a, 'w:leftChars', 0);
      }
    }
    if (spec.leftChars !== undefined) { setAttr(a, 'w:startChars', null); setAttr(a, 'w:leftChars', spec.leftChars); }
    for (const k of ['firstLine', 'hanging', 'firstLineChars', 'hangingChars']) if (spec[k] !== undefined && spec[k] !== null) setAttr(a, 'w:' + k, spec[k]);
    for (const k of (spec.zero || [])) if (getAttr(a, k) === undefined) setAttr(a, k, 0);
    return '<w:ind' + attrsXml(a) + '/>';
  }

  function buildSpacing(existing, spec) {
    const a = elAttrs(existing);
    if (spec.line !== undefined) { setAttr(a, 'w:line', spec.line); setAttr(a, 'w:lineRule', spec.lineRule || 'auto'); }
    if (spec.before !== undefined) {
      setAttr(a, 'w:before', spec.before);
      if (getAttr(a, 'w:beforeLines') !== undefined || spec.cancelLines) setAttr(a, 'w:beforeLines', 0);
      if (getAttr(a, 'w:beforeAutospacing') !== undefined) setAttr(a, 'w:beforeAutospacing', 0);
    }
    if (spec.after !== undefined) {
      setAttr(a, 'w:after', spec.after);
      if (getAttr(a, 'w:afterLines') !== undefined || spec.cancelLines) setAttr(a, 'w:afterLines', 0);
      if (getAttr(a, 'w:afterAutospacing') !== undefined) setAttr(a, 'w:afterAutospacing', 0);
    }
    return '<w:spacing' + attrsXml(a) + '/>';
  }

  /** 修改段落的 pPr。ops：{ pStyle, ind, spacing, jc, pageBreakBefore } */
  function applyPPr(pXml, ops) {
    const open = /^<w:p\b[^>]*?(\/?)>/.exec(pXml);
    if (!open) return null;
    let body = pXml;
    if (open[1]) body = pXml.slice(0, open[0].length - 2) + '></w:p>';
    const o = /^<w:p\b[^>]*>/.exec(body)[0];
    const kids = children(body, o.length, body.length);
    const first = kids[0];
    const hasPPr = first && first.name === 'w:pPr';
    let pPr = hasPPr ? body.slice(first.start, first.end) : '<w:pPr></w:pPr>';
    if (ops.pStyle !== undefined) pPr = setChild(pPr, 'w:pStyle', ops.pStyle ? '<w:pStyle w:val="' + escAttr(ops.pStyle) + '"/>' : null, PPR_ORDER);
    if (ops.pageBreakBefore) pPr = setChild(pPr, 'w:pageBreakBefore', '<w:pageBreakBefore/>', PPR_ORDER);
    if (ops.spacing) pPr = setChild(pPr, 'w:spacing', buildSpacing(getChild(pPr, 'w:spacing'), ops.spacing), PPR_ORDER);
    if (ops.ind) pPr = setChild(pPr, 'w:ind', buildInd(getChild(pPr, 'w:ind'), ops.ind), PPR_ORDER);
    if (ops.jc) pPr = setChild(pPr, 'w:jc', '<w:jc w:val="' + escAttr(ops.jc) + '"/>', PPR_ORDER);
    if (hasPPr) return body.slice(0, first.start) + pPr + body.slice(first.end);
    return o + pPr + body.slice(o.length);
  }

  /* ---------------- run 模型 ---------------- */

  function directRPr(rPrXml) {
    const out = {};
    if (!rPrXml) return out;
    const c = splitContainer(rPrXml);
    for (const k of children(c.inner, 0, c.inner.length)) {
      const v = getAttr(parseAttrs(k.attrs), 'w:val');
      const on = v === undefined || !/^(0|false|off|none)$/i.test(v);
      if (k.name === 'w:vanish') out.vanish = on;
      else if (k.name === 'w:rStyle') out.rStyle = v;
      else if (k.name === 'w:i') out.i = on;
      else if (k.name === 'w:b') out.b = on;
    }
    return out;
  }

  /**
   * 解析段落中的 run，重建段落文字（規則與 extract.js 相同：w:t 文字、w:tab→\t、w:br／w:cr→\n、
   * 註腳參照→[註n]；隱藏文字不計）。回傳 { text, runs, chars }。
   */
  function runModel(pXml, ctx) {
    ctx = ctx || {};
    const runs = [];
    const re = new RegExp(TAG_RE.source, 'g');
    let m, skip = 0;
    const skipStack = [];
    while ((m = re.exec(pXml))) {
      if (!m[2]) continue;
      const name = m[2];
      if (m[1]) { if (SKIP_TAGS.has(name) && skip) skip--; continue; }
      if (SKIP_TAGS.has(name)) { if (!m[4]) skip++; continue; }
      if (skip || name !== 'w:r') continue;
      const start = m.index;
      const end = m[4] ? re.lastIndex : elementEnd(pXml, start);
      const openTag = m[0];
      const inner0 = re.lastIndex;
      const innerEnd = m[4] ? inner0 : pXml.lastIndexOf('</w:r>', end);
      const kids = m[4] ? [] : children(pXml, inner0, innerEnd);
      const rPrK = kids.find(k => k.name === 'w:rPr');
      const rPrXml = rPrK ? pXml.slice(rPrK.start, rPrK.end) : '';
      const direct = directRPr(rPrXml);
      let eff = direct;
      if (ctx.styles && TCC.extract && TCC.extract.effectiveRPr) eff = TCC.extract.effectiveRPr(ctx.styles, ctx.pStyleId, direct.rStyle, direct);
      const run = { start, end, openTag: m[4] ? openTag.replace(/\/>$/, '>') : openTag, rPrXml, vanish: !!eff.vanish, items: [] };
      for (const k of kids) {
        if (k.name === 'w:rPr') continue;
        const xml = pXml.slice(k.start, k.end);
        let item = { name: k.name, xml, text: '' };
        if (k.name === 'w:t') {
          const raw = k.selfClosing ? '' : pXml.slice(k.openEnd, pXml.lastIndexOf('</w:t>', k.end));
          item = { name: 't', xml, text: run.vanish ? '' : decode(raw), hiddenText: run.vanish ? decode(raw) : '' };
        } else if (k.name === 'w:tab') item.text = '\t';
        else if (k.name === 'w:br' || k.name === 'w:cr') item.text = '\n';
        else if (k.name === 'w:noBreakHyphen') item.text = '-';
        else if (k.name === 'w:footnoteReference' || k.name === 'w:endnoteReference') {
          const id = getAttr(parseAttrs(k.attrs), 'w:id');
          item.text = (k.name === 'w:footnoteReference' ? '[註' : '[尾註') + id + ']';
        }
        run.items.push(item);
      }
      runs.push(run);
      re.lastIndex = end;
    }
    let text = '';
    const chars = [];
    runs.forEach((r, ri) => r.items.forEach((it, ii) => {
      for (let k = 0; k < it.text.length; k++) chars.push({ ri, ii, k, editable: it.name === 't' });
      it.charStart = text.length;
      text += it.text;
      it.charEnd = text.length;
    }));
    return { text: text.replace(NBSP_RE, ' '), runs, chars };
  }

  function rPrWith(rPrXml, set) {
    let r = rPrXml || '<w:rPr></w:rPr>';
    for (const [prop, cs] of [['i', 'iCs'], ['b', 'bCs']]) {
      if (set[prop] === undefined) continue;
      const el = set[prop] ? '<w:' + prop + '/>' : '<w:' + prop + ' w:val="0"/>';
      const elCs = set[prop] ? '<w:' + cs + '/>' : '<w:' + cs + ' w:val="0"/>';
      r = setChild(r, 'w:' + prop, el, RPR_ORDER);
      r = setChild(r, 'w:' + cs, elCs, RPR_ORDER);
    }
    return r;
  }

  function serializeRun(run, pieces) {
    // pieces：[{ set:{}, items:[xml...] }]，連續相同格式合併成一個 run
    const out = [];
    let cur = null;
    for (const pc of pieces) {
      const key = JSON.stringify(pc.set || {});
      if (!cur || cur.key !== key) { cur = { key, set: pc.set || {}, xml: [] }; out.push(cur); }
      cur.xml.push(pc.xml);
    }
    return out.filter(o => o.xml.join('')).map(o => {
      const rPr = Object.keys(o.set).length ? rPrWith(run.rPrXml, o.set) : run.rPrXml;
      return run.openTag + (rPr || '') + o.xml.join('') + '</w:r>';
    }).join('');
  }

  function tXml(s) { return s ? '<w:t xml:space="preserve">' + escText(s) + '</w:t>' : ''; }

  /** 依文字修改（edits，已依位置排序）換算位置。剛好插在範圍邊界的新文字不算在範圍內。 */
  function mapPos(x, edits, side) {
    let d = 0;
    for (const e of edits) {
      const len = e.text.length, span = e.end - e.start;
      if (span === 0) {
        if (e.start < x || (e.start === x && side === 'start')) d += len;
        continue;
      }
      if (e.end <= x) { d += len - span; continue; }
      if (e.start < x && x < e.end) return e.start + d + Math.min(x - e.start, len);
    }
    return x + d;
  }

  // 拆段時，片段之間被刪掉的定位字元與換行可以一併移除（註腳參照等其他非文字內容仍不可刪）
  const DROPPABLE = new Set(['w:tab', 'w:br', 'w:cr', 'w:noBreakHyphen']);

  /**
   * 對一段套用修改：edits（以段落文字位置表示的取代）、styles（範圍內設定斜體／粗體；prio 較大的後套用）、pPr。
   * ops.dropBreaks：純刪除的範圍可以包含定位字元與換行（拆段用）。
   * ctx：{ styles, pStyleId, text（預期的段落文字） }。回傳 { ok, xml, reason }。
   */
  function applyParagraphOps(pXml, ops, ctx) {
    ctx = ctx || {};
    const edits = (ops.edits || []).slice().sort((a, b) => a.start - b.start || a.end - b.end);
    const styles = ops.styles || [];
    let xml = pXml;
    if (edits.length || styles.length) {
      const model = runModel(pXml, ctx);
      if (ctx.text !== undefined && model.text !== String(ctx.text).replace(NBSP_RE, ' ')) return { ok: false, reason: '段落結構與擷取的文字對不上，未修改' };
      for (let i = 1; i < edits.length; i++) if (edits[i].start < edits[i - 1].end) return { ok: false, reason: '同一段的修改範圍重疊，未修改' };
      // 1) 文字修改：只能落在 w:t 文字上
      const itemEdits = new Map(); // "ri:ii" → [{s,e,text}]
      for (const e of edits) {
        if (e.end > e.start) {
          for (let x = e.start; x < e.end; x++) {
            const c = model.chars[x];
            if (!c) return { ok: false, reason: '修改範圍超出段落文字，未修改' };
            if (c.editable) continue;
            if (!(ops.dropBreaks && e.text === '' && DROPPABLE.has(model.runs[c.ri].items[c.ii].name))) return { ok: false, reason: '修改範圍包含定位字元或註腳，未修改' };
          }
          let first = true;
          for (let x = e.start; x < e.end;) {
            const c = model.chars[x];
            const it = model.runs[c.ri].items[c.ii];
            if (!c.editable) { it.drop = true; x = it.charEnd; continue; }
            const localS = x - it.charStart;
            const localE = Math.min(e.end, it.charEnd) - it.charStart;
            const key = c.ri + ':' + c.ii;
            if (!itemEdits.has(key)) itemEdits.set(key, []);
            itemEdits.get(key).push({ s: localS, e: localE, text: first ? e.text : '' });
            first = false;
            x = it.charStart + localE;
          }
        } else {
          // 插入：放在前一個文字字元之後，否則放在後一個文字字元之前
          const prev = model.chars[e.start - 1], next = model.chars[e.start];
          const host = prev && prev.editable ? prev : (next && next.editable ? next : null);
          if (!host) return { ok: false, reason: '插入位置不在文字中，未修改' };
          const it = model.runs[host.ri].items[host.ii];
          const local = e.start - it.charStart;
          const key = host.ri + ':' + host.ii;
          if (!itemEdits.has(key)) itemEdits.set(key, []);
          itemEdits.get(key).push({ s: local, e: local, text: e.text });
        }
      }
      for (const [key, list] of itemEdits) {
        const [ri, ii] = key.split(':').map(Number);
        const it = model.runs[ri].items[ii];
        let t = it.text;
        list.sort((a, b) => b.s - a.s || b.e - a.e);
        for (const x of list) t = t.slice(0, x.s) + x.text + t.slice(x.e);
        it.newText = t;
      }
      // 2) 格式：以修改後的文字位置表示（prio 小的先套用，相同時依原本順序）
      const ranges = styles.map(s => ({ start: mapPos(s.start, edits, 'start'), end: mapPos(s.end, edits, 'end'), set: s.set, prio: s.prio || 0 }))
        .sort((a, b) => a.prio - b.prio);
      let pos = 0;
      const changed = new Set();
      const newRuns = model.runs.map((run, ri) => {
        const pieces = [];
        let touched = false;
        run.items.forEach((it, ii) => {
          const text = it.newText !== undefined ? it.newText : it.text;
          if (it.newText !== undefined) touched = true;
          if (it.name !== 't') {
            if (it.drop) { touched = true; return; }
            const st = it.text ? styleAt(ranges, pos) : {};
            pieces.push({ set: st, xml: it.xml });
            pos += it.text.length;
            return;
          }
          if (run.vanish) { pieces.push({ set: {}, xml: it.xml }); return; }
          // 依格式邊界切開文字
          let k = 0;
          while (k < text.length) {
            const st = styleAt(ranges, pos + k);
            let j = k + 1;
            while (j < text.length && JSON.stringify(styleAt(ranges, pos + j)) === JSON.stringify(st)) j++;
            if (Object.keys(st).length) touched = true;
            pieces.push({ set: st, xml: it.newText !== undefined || Object.keys(st).length || j - k < text.length ? tXml(text.slice(k, j)) : it.xml });
            k = j;
          }
          if (!text.length && it.newText === undefined) pieces.push({ set: {}, xml: it.xml });
          pos += text.length;
        });
        if (!touched) return null;
        changed.add(ri);
        return serializeRun(run, pieces);
      });
      for (let ri = model.runs.length - 1; ri >= 0; ri--) {
        if (!changed.has(ri)) continue;
        const r = model.runs[ri];
        xml = xml.slice(0, r.start) + newRuns[ri] + xml.slice(r.end);
      }
      // 3) 核對：修改後的文字必須等於預期
      let expect = model.text;
      for (const e of edits.slice().reverse()) expect = expect.slice(0, e.start) + e.text + expect.slice(e.end);
      const check = runModel(xml, ctx);
      if (check.text !== expect) return { ok: false, reason: '修改後的文字核對不一致，未修改' };
    }
    if (ops.pPr && Object.keys(ops.pPr).length) {
      const r = applyPPr(xml, ops.pPr);
      if (!r) return { ok: false, reason: '段落結構無法辨識，未修改' };
      xml = r;
    }
    return { ok: true, xml };
  }

  function styleAt(ranges, x) {
    const st = {};
    for (const r of ranges) if (x >= r.start && x < r.end) Object.assign(st, r.set);
    return st;
  }

  /* ---------------- 拆段 ---------------- */

  function fldType(itemXml) { return getAttr(parseAttrs((/^<w:fldChar\b([^>]*)/.exec(itemXml) || [])[1] || ''), 'w:fldCharType'); }

  /** 段落中每個欄位（fldChar begin…end）在文字中的範圍；begin 與 end 數目不符時回傳 null。 */
  function fieldRanges(model) {
    const out = [], stack = [];
    let bad = false;
    for (const r of model.runs) for (const it of r.items) {
      if (it.name !== 'w:fldChar') continue;
      const t = fldType(it.xml);
      if (t === 'begin') stack.push(it.charStart);
      else if (t === 'end') { if (!stack.length) { bad = true; continue; } out.push({ start: stack.pop(), end: it.charStart }); }
    }
    return bad || stack.length ? null : out;
  }

  /** 移除已經沒有文字的欄位（結果文字被拆到別的片段）與空的 fldSimple、超連結。 */
  function dropEmptyFields(xml) {
    const model = runModel(xml);
    const stack = [];
    const remove = new Set();
    model.runs.forEach((r, ri) => {
      for (const it of r.items) {
        if (it.name === 'w:fldChar') {
          const t = fldType(it.xml);
          if (t === 'begin') stack.push({ first: ri, text: false });
          else if (t === 'end' && stack.length) {
            const g = stack.pop();
            if (!g.text) for (let k = g.first; k <= ri; k++) remove.add(k);
            else if (stack.length) stack[stack.length - 1].text = true;
          }
        } else if (it.text && stack.length) stack[stack.length - 1].text = true;
      }
    });
    for (let ri = model.runs.length - 1; ri >= 0; ri--) if (remove.has(ri)) xml = xml.slice(0, model.runs[ri].start) + xml.slice(model.runs[ri].end);
    const hasText = inner => /<w:t\b[^>]*>[^<]+<\/w:t>|<w:(tab|br|cr)\b/.test(inner);
    xml = xml.replace(/<w:fldSimple\b[^>]*\/>/g, '').replace(/<w:fldSimple\b[^>]*>([\s\S]*?)<\/w:fldSimple>/g, (m, inner) => (hasText(inner) ? m : ''));
    xml = xml.replace(/<w:hyperlink\b[^>]*>([\s\S]*?)<\/w:hyperlink>/g, (m, inner) => (/<w:r\b/.test(inner) ? m : ''));
    return xml;
  }

  const SPLIT_BLOCKERS = /<w:(footnoteReference|endnoteReference|drawing|pict|object|commentReference|commentRangeStart|commentRangeEnd|ins|del|moveFrom|moveTo|sdt|smartTag|customXml|txbxContent|sym|ruby)\b/;

  /**
   * 把一段拆成幾段（例如表圖編號與標題分兩行、長引文改為區塊引文）。
   * ops.split：[{ start, end, edits, styles, pPr }]，以原段落文字位置表示、依序且不重疊；片段之間的文字會刪除。
   * ops.edits／styles／pPr：同一段其他修正的內容，依位置分配到各片段（跨越拆段位置的修改會讓整個拆段放棄）。
   * 每個片段都以原段落為底、經 applyParagraphOps 產生並核對文字；第二段以後不重複書籤與段落 ID。
   * 含註腳、圖片、註解、修訂記錄、內容控制項、分節符號或項目編號的段落不拆。回傳 { ok, xml, count, reason }。
   */
  function splitParagraph(pXml, ops, ctx) {
    ctx = ctx || {};
    const fail = reason => ({ ok: false, reason });
    if (SPLIT_BLOCKERS.test(pXml)) return fail('段落含有註腳、圖片、註解或修訂記錄，無法安全拆段，未修改');
    const pPr = getChild(pXml, 'w:pPr') || '';
    if (/<w:sectPr\b/.test(pPr)) return fail('段落含有分節符號，無法安全拆段，未修改');
    if (/<w:numPr\b/.test(pPr)) return fail('段落有項目編號，無法安全拆段，未修改');
    const model = runModel(pXml, ctx);
    const text = model.text;
    if (ctx.text !== undefined && text !== String(ctx.text).replace(NBSP_RE, ' ')) return fail('段落結構與擷取的文字對不上，未修改');
    const pieces = (ops.split || []).filter(x => x.end > x.start).slice().sort((a, b) => a.start - b.start);
    if (!pieces.length || pieces[pieces.length - 1].end > text.length) return fail('拆段位置不正確，未修改');
    for (let i = 1; i < pieces.length; i++) if (pieces[i].start < pieces[i - 1].end) return fail('拆段範圍重疊，未修改');
    const fields = fieldRanges(model);
    if (!fields) return fail('段落中的欄位不完整，無法安全拆段，未修改');
    const cuts = [];
    for (const pc of pieces) cuts.push(pc.start, pc.end);
    if (fields.some(f => cuts.some(c => f.start < c && c < f.end))) return fail('拆段位置落在欄位（例如自動編號）中間，未修改');
    // 其他修正依位置分配；完全落在被刪除範圍的修改不需要套用
    const assigned = pieces.map(() => []);
    for (const e of (ops.edits || [])) {
      const k = pieces.findIndex(pc => pc.start <= e.start && e.end <= pc.end);
      if (k >= 0) { assigned[k].push(e); continue; }
      if (pieces.some(pc => e.start < pc.end && pc.start < e.end)) return fail('其他修正跨越拆段的位置，未修改');
    }
    const out = [];
    for (let i = 0; i < pieces.length; i++) {
      const pc = pieces[i];
      const edits = assigned[i].concat(pc.edits || []);
      if (pc.start > 0) edits.push({ start: 0, end: pc.start, text: '' });
      if (pc.end < text.length) edits.push({ start: pc.end, end: text.length, text: '' });
      const styles = (ops.styles || []).map(s => ({ start: Math.max(s.start, pc.start), end: Math.min(s.end, pc.end), set: s.set, prio: s.prio }))
        .filter(s => s.end > s.start).concat(pc.styles || []);
      // 片段自己的縮排整組取代其他修正的縮排（例如區塊引文：左縮排、第一行不縮排；字元單位的首行縮排不能殘留）
      const pp = Object.assign({}, ops.pPr || {});
      for (const [k, v] of Object.entries(pc.pPr || {})) pp[k] = k === 'spacing' && pp[k] ? Object.assign({}, pp[k], v) : v;
      const r = applyParagraphOps(pXml, { edits, styles, pPr: pp, dropBreaks: true }, ctx);
      if (!r.ok) return r;
      let x = dropEmptyFields(r.xml);
      if (out.length) {
        x = x.replace(/<w:bookmark(?:Start|End)\b[^>]*?\/>/g, '');
        x = x.replace(/^<w:p\b[^>]*>/, m => m.replace(/\s+w14:(?:paraId|textId)="[^"]*"/g, ''));
      }
      if (!runModel(x, ctx).text.trim()) continue;
      out.push(x);
    }
    if (!out.length) return fail('拆段後沒有文字，未修改');
    return { ok: true, xml: out.join(''), count: out.length };
  }

  /* ---------------- 頁首／頁尾中的頁碼 ---------------- */

  const isPageInstr = s => /^\s*PAGE(?:\s|\\|$)/i.test(s);
  const PAGE_DECOR = /[\s\-–—_~·•|()（）.]|第|頁|page/gi;

  /**
   * 移除頁首或頁尾中的頁碼欄位（PAGE）。只處理直接放在頁首／頁尾中的段落或內容控制項（Word「插入頁碼」的格式），
   * 而且該段除了頁碼只剩空白或「第　頁」「- -」之類的裝飾；其他情況（還有校名、其他欄位、表格或文字方塊）回傳失敗。
   */
  function stripPageField(partXml) {
    const fail = reason => ({ ok: false, reason });
    const root = /<w:(hdr|ftr)\b[^>]*>/.exec(partXml);
    if (!root) return fail('頁首頁尾的結構無法辨識');
    const close = partXml.lastIndexOf('</w:' + root[1] + '>');
    if (close < 0) return fail('頁首頁尾的結構無法辨識');
    const kids = children(partXml, root.index + root[0].length, close);
    let xml = partXml;
    let n = 0;
    for (const k of kids.slice().reverse()) {
      if (k.name !== 'w:p' && k.name !== 'w:sdt') continue;
      const el = partXml.slice(k.start, k.end);
      const instrs = [];
      el.replace(/<w:instrText\b[^>]*>([^<]*)<\/w:instrText>/g, (m, t) => { instrs.push(decode(t)); return m; });
      el.replace(/<w:fldSimple\b[^>]*?w:instr="([^"]*)"/g, (m, t) => { instrs.push(decode(t)); return m; });
      if (!instrs.some(isPageInstr)) continue;
      if (instrs.some(x => !isPageInstr(x))) return fail('頁碼所在的段落還有其他欄位');
      if (/<w:(tbl|txbxContent|drawing|pict)\b/.test(el)) return fail('頁碼放在表格、文字方塊或圖形中');
      const paras = k.name === 'w:p' ? [el] : (el.match(/<w:p\b[\s\S]*?<\/w:p>/g) || []);
      let rest = '';
      for (const px of paras) {
        const noSimple = px.replace(/<w:fldSimple\b[^>]*\/>|<w:fldSimple\b[^>]*>[\s\S]*?<\/w:fldSimple>/g, '');
        const m = runModel(noSimple);
        const fr = fieldRanges(m);
        if (!fr) return fail('頁碼欄位不完整');
        let t = m.text;
        for (const f of fr.slice().sort((a, b) => b.start - a.start)) t = t.slice(0, f.start) + t.slice(f.end);
        rest += t;
      }
      if (rest.replace(PAGE_DECOR, '')) return fail('頁碼所在的段落還有其他文字');
      // 只留下段落格式，讓頁首／頁尾保持有效（至少一個段落）
      const first = /^<w:p\b[^>]*>/.exec(paras[0] || '');
      const keepPPr = paras[0] ? (getChild(paras[0], 'w:pPr') || '') : '';
      const empty = (first ? first[0] : '<w:p>') + keepPPr + '</w:p>';
      xml = xml.slice(0, k.start) + empty + xml.slice(k.end);
      n++;
    }
    if (!n) return fail('找不到頁碼欄位');
    if (/<w:instrText\b[^>]*>\s*PAGE(?:\s|\\|<)/i.test(xml) || /w:instr="\s*PAGE(?:\s|\\|")/i.test(xml)) return fail('頁碼放在表格、文字方塊或其他無法處理的位置');
    return { ok: true, xml };
  }

  /* ---------------- 節：邊界、頁首／頁尾 ---------------- */

  /** 找出文件中各節的 sectPr（略過修訂記錄裡的舊設定）。 */
  function findSectPrs(xml) {
    const out = [];
    const re = new RegExp(TAG_RE.source, 'g');
    let m, skip = 0;
    while ((m = re.exec(xml))) {
      if (!m[2]) continue;
      const name = m[2];
      if (m[1]) { if ((name === 'w:sectPrChange' || name === 'w:pPrChange') && skip) skip--; continue; }
      if (name === 'w:sectPrChange' || name === 'w:pPrChange') { if (!m[4]) skip++; continue; }
      if (skip || name !== 'w:sectPr') continue;
      const end = m[4] ? re.lastIndex : elementEnd(xml, m.index);
      out.push({ start: m.index, end });
      re.lastIndex = end;
    }
    return out;
  }

  /** 修改所有節的邊界（twip）。保留頁首、頁尾距離與裝訂邊。 */
  function setMargins(xml, mar, onlyIndexes) {
    const secs = findSectPrs(xml);
    for (let i = secs.length - 1; i >= 0; i--) {
      if (onlyIndexes && !onlyIndexes.includes(i)) continue;
      const s = secs[i];
      let el = xml.slice(s.start, s.end);
      if (/\/>$/.test(el) && !/<\/w:sectPr>$/.test(el)) el = el.replace(/\/>$/, '></w:sectPr>');
      const cur = getChild(el, 'w:pgMar');
      const a = elAttrs(cur);
      for (const k of ['top', 'right', 'bottom', 'left']) if (mar[k] !== undefined) setAttr(a, 'w:' + k, Math.round(mar[k]));
      for (const [k, v] of [['w:header', 720], ['w:footer', 720], ['w:gutter', 0]]) if (getAttr(a, k) === undefined) setAttr(a, k, v);
      el = setChild(el, 'w:pgMar', '<w:pgMar' + attrsXml(a) + '/>', SECT_ORDER);
      xml = xml.slice(0, s.start) + el + xml.slice(s.end);
    }
    return xml;
  }

  /** 在第 index 個節加入頁首／頁尾參照（放在 sectPr 的最前面）。 */
  function addHdrFtrRef(xml, index, kind, rid) {
    const secs = findSectPrs(xml);
    const s = secs[index];
    if (!s) return xml;
    let el = xml.slice(s.start, s.end);
    if (/\/>$/.test(el) && !/<\/w:sectPr>$/.test(el)) el = el.replace(/\/>$/, '></w:sectPr>');
    const c = splitContainer(el);
    const ref = '<w:' + kind + 'Reference w:type="default" r:id="' + rid + '"/>';
    el = c.open + ref + c.inner + c.close;
    return xml.slice(0, s.start) + el + xml.slice(s.end);
  }

  const W_NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  function pageNumberPart(kind, jc) {
    const tag = kind === 'header' ? 'w:hdr' : 'w:ftr';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<' + tag + ' ' + W_NS + '><w:p><w:pPr><w:jc w:val="' + jc + '"/></w:pPr>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></' + tag + '>';
  }

  const api = {
    elementEnd, children, splitContainer, getChild, setChild, parseAttrs, attrsXml, buildInd, buildSpacing, applyPPr, runModel,
    applyParagraphOps, splitParagraph, fieldRanges, dropEmptyFields, stripPageField, mapPos, findSectPrs, setMargins, addHdrFtrRef, pageNumberPart,
    rPrWith, PPR_ORDER, RPR_ORDER, SECT_ORDER, escText, decode,
  };
  TCC.docxfix = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

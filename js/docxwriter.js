/* 匯出工作稿：以原 DOCX 為底，只替換已確認改寫的段落文字（保留段落格式、註腳參照、書籤），
 * 可選擇把私人審閱註記加為 Word 註解。原檔不會被修改；未變更的 ZIP 項目原封不動沿用。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};
  const chr = String.fromCharCode;
  const BAD_XML = new RegExp('[' + chr(0) + '-' + chr(8) + chr(11) + chr(12) + chr(14) + '-' + chr(31) + chr(0xFFFE) + chr(0xFFFF) + ']', 'g');

  function esc(s) { return String(s).replace(BAD_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }

  /** 找出從 start 開始的元素結尾（處理巢狀與自封閉標籤）。 */
  function elementEnd(xml, start) {
    const re = /<(\/?)([\w:.-]+)[^>]*?(\/?)>/g;
    re.lastIndex = start;
    let depth = 0;
    let m;
    while ((m = re.exec(xml))) {
      if (m[1]) { depth--; if (depth === 0) return re.lastIndex; }
      else if (m[3]) { if (depth === 0) return re.lastIndex; }
      else depth++;
    }
    return xml.length;
  }

  function childElements(xml, from, to) {
    const out = [];
    const re = /<(?!\/)([\w:.-]+)[^>]*?>/g;
    re.lastIndex = from;
    let m;
    while ((m = re.exec(xml)) && m.index < to) {
      const end = elementEnd(xml, m.index);
      out.push({ name: m[1], start: m.index, end, xml: xml.slice(m.index, end) });
      re.lastIndex = end;
    }
    return out;
  }

  function runText(rXml) {
    let t = '';
    rXml.replace(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g, (m, x) => { t += x; return m; });
    return t;
  }

  function textRuns(text, rPr) {
    const out = [];
    const lines = text.split('\n');
    lines.forEach((line, li) => {
      if (li > 0) out.push('<w:r>' + rPr + '<w:br/></w:r>');
      const parts = line.split('\t');
      parts.forEach((part, pi) => {
        if (pi > 0) out.push('<w:r>' + rPr + '<w:tab/></w:r>');
        if (part) out.push('<w:r>' + rPr + '<w:t xml:space="preserve">' + esc(part) + '</w:t></w:r>');
      });
    });
    return out.join('');
  }

  /** 以新文字重建段落 XML。p.footnoteRuns 記錄原本註腳參照所在的 run（絕對位置）。 */
  function rebuildParagraph(fullXml, p, newText) {
    const pXml = fullXml.slice(p.xmlStart, p.xmlEnd);
    const open = /^<w:p\b[^>]*>/.exec(pXml);
    if (!open) throw new Error('段落結構無法辨識');
    const bodyStart = open[0].length;
    const bodyEnd = pXml.lastIndexOf('</w:p>');
    const kids = childElements(pXml, bodyStart, bodyEnd < 0 ? pXml.length : bodyEnd);
    let pPr = '';
    const startAnchors = [], endAnchors = [], tailRuns = [];
    let best = null;
    for (const k of kids) {
      if (k.name === 'w:pPr') { pPr = k.xml; continue; }
      if (/^w:(bookmarkStart|commentRangeStart|permStart|moveFromRangeStart|moveToRangeStart)$/.test(k.name)) { startAnchors.push(k.xml); continue; }
      if (/^w:(bookmarkEnd|commentRangeEnd|permEnd|moveFromRangeEnd|moveToRangeEnd)$/.test(k.name)) { endAnchors.push(k.xml); continue; }
      if (k.name === 'w:r') {
        if (/<w:commentReference\b/.test(k.xml)) { tailRuns.push(k.xml); continue; }
        const t = runText(k.xml);
        if (t && (!best || t.length > best.len)) {
          const rp = /^<w:r\b[^>]*>\s*(<w:rPr\b[\s\S]*?<\/w:rPr>|<w:rPr\/>)/.exec(k.xml);
          best = { len: t.length, rPr: rp ? rp[1] : '' };
        }
      }
      if (/^w:(hyperlink|ins|smartTag|customXml|sdt|fldSimple)$/.test(k.name)) {
        // 包在其他元素內的 run：取第一個有文字的 run 格式作為參考
        const inner = /<w:r\b[^>]*>\s*(<w:rPr\b[\s\S]*?<\/w:rPr>)?[\s\S]*?<w:t[^>]*>([^<]+)<\/w:t>/.exec(k.xml);
        if (inner && (!best || inner[2].length > best.len)) best = { len: inner[2].length, rPr: inner[1] || '' };
      }
    }
    const rPr = best ? best.rPr : '';
    const fnRuns = new Map();
    for (const f of (p.footnoteRuns || [])) if (f.runStart >= 0 && f.runEnd) fnRuns.set(f.marker, fullXml.slice(f.runStart, f.runEnd));
    const pieces = [];
    const re = /\[(?:註|尾註)\d+\]/g;
    let last = 0;
    let m;
    while ((m = re.exec(newText))) {
      if (m.index > last) pieces.push(textRuns(newText.slice(last, m.index), rPr));
      if (fnRuns.has(m[0])) pieces.push(fnRuns.get(m[0]));
      last = m.index + m[0].length;
    }
    if (last < newText.length) pieces.push(textRuns(newText.slice(last), rPr));
    return open[0] + pPr + startAnchors.join('') + pieces.join('') + endAnchors.join('') + tailRuns.join('') + '</w:p>';
  }

  function addComment(pXml, id) {
    const open = /^<w:p\b[^>]*>/.exec(pXml);
    let insertAt = open[0].length;
    const after = pXml.slice(insertAt);
    if (/^<w:pPr\b/.test(after)) insertAt = elementEnd(pXml, insertAt);
    const end = pXml.lastIndexOf('</w:p>');
    return pXml.slice(0, insertAt) + '<w:commentRangeStart w:id="' + id + '"/>' + pXml.slice(insertAt, end) +
      '<w:commentRangeEnd w:id="' + id + '"/><w:r><w:commentReference w:id="' + id + '"/></w:r></w:p>';
  }

  function commentXml(id, text, author, date) {
    const paras = String(text).split(/\n+/).map(t => '<w:p><w:r><w:t xml:space="preserve">' + esc(t) + '</w:t></w:r></w:p>').join('');
    return '<w:comment w:id="' + id + '" w:author="' + esc(author) + '" w:date="' + date + '" w:initials="TC">' + paras + '</w:comment>';
  }

  /**
   * 合併多個 APA 修正。每個 fix：{ paras:[{idx, edits, styles, pPr, split, remove, moveTo}], margins, pageNumber, reorder }。
   * split：把這段拆成幾段；remove：刪除這段（例如不該列入的參考文獻）；moveTo：把這段移到文件 XML 的某個位置（例如圖的上方）。
   * 同一段的文字修改若互相重疊：範圍大的優先，被它完全包含的視為已涵蓋，部分重疊的放棄並記錄原因。
   */
  function mergeFixes(list) {
    const paras = new Map();
    const outcome = new Map();
    let margins = null, pageNumber = null;
    const pageNumberIds = [];
    const reorder = new Map();
    const remove = new Map();
    const moves = new Map();
    const allEdits = [];
    const failed = (id, reason) => outcome.set(id, { ok: false, reason });
    for (const item of list) {
      const f = item.fix || {};
      outcome.set(item.id, { ok: true, reason: '' });
      for (const p of (f.paras || [])) {
        if (p.remove) { if (!remove.has(p.idx)) remove.set(p.idx, item.id); continue; }
        if (p.moveTo !== undefined) {
          const m = moves.get(p.idx);
          if (m && m.at !== p.moveTo) failed(item.id, '和其他修正要移動同一段到不同位置，未套用');
          else if (!m) moves.set(p.idx, { at: p.moveTo, id: item.id });
        }
        if (!paras.has(p.idx)) paras.set(p.idx, { edits: [], styles: [], pPr: {}, ids: new Set() });
        const t = paras.get(p.idx);
        t.ids.add(item.id);
        if (p.split) {
          if (t.split) failed(item.id, '和同一段的其他拆段修正衝突，未套用');
          else t.split = { pieces: p.split, id: item.id };
        }
        for (const e of (p.edits || [])) allEdits.push({ idx: p.idx, e, id: item.id });
        for (const s of (p.styles || [])) t.styles.push(s);
        if (p.pPr) {
          for (const k of Object.keys(p.pPr)) {
            if (k === 'ind' || k === 'spacing') t.pPr[k] = Object.assign({}, t.pPr[k] || {}, p.pPr[k]);
            else t.pPr[k] = p.pPr[k];
          }
        }
      }
      if (f.margins) margins = Object.assign({}, margins || {}, f.margins);
      if (f.pageNumber) { pageNumber = f.pageNumber; pageNumberIds.push(item.id); }
      if (f.reorder) for (const [slot, src] of f.reorder) reorder.set(slot, src);
    }
    allEdits.sort((a, b) => (b.e.end - b.e.start) - (a.e.end - a.e.start));
    for (const x of allEdits) {
      const t = paras.get(x.idx);
      const clash = t.edits.find(y => x.e.start < y.end && y.start < x.e.end || (x.e.start === x.e.end && y.start < x.e.start && x.e.start < y.end));
      if (!clash) { t.edits.push(x.e); continue; }
      const inside = clash.start <= x.e.start && x.e.end <= clash.end;
      if (!inside) outcome.set(x.id, { ok: false, reason: '和同一段的其他修正重疊，未套用' });
    }
    return { paras, outcome, margins, pageNumber, pageNumberIds, reorder, remove, moves };
  }

  async function addPart(d, rels, ct, kind, xml, additions) {
    const names = new Set(d.zip.names || []);
    let n = 1;
    while (names.has('word/' + kind + '_tc' + n + '.xml') || additions.has('word/' + kind + '_tc' + n + '.xml')) n++;
    const target = kind + '_tc' + n + '.xml';
    additions.set('word/' + target, xml);
    let k = 1;
    while (rels.text.includes('Id="rIdTC' + kind + k + '"')) k++;
    const rid = 'rIdTC' + kind + k;
    rels.text = rels.text.replace('</Relationships>', '<Relationship Id="' + rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + kind + '" Target="' + target + '"/></Relationships>');
    ct.text = ct.text.replace('</Types>', '<Override PartName="/word/' + target + '" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.' + kind + '+xml"/></Types>');
    rels.changed = ct.changed = true;
    return rid;
  }

  /**
   * draft：原 DOCX 擷取結果（含 docx 模型）；work：Map(段落索引 → {status, text})；
   * opts.notes：Map(段落索引 → [註記])，有值時加入 Word 註解；
   * opts.fixes：[{ id, fix }]（APA 修正），套用在改寫後的文字上。原檔不會被修改。
   * 回傳 { bytes, changed, comments, outcome:Map(id → {ok, reason}) }。
   */
  async function exportDocx(draft, work, opts) {
    opts = opts || {};
    const d = draft.docx;
    if (!d) throw new Error('只有 DOCX 草稿可以匯出成 Word 檔');
    const zip = TCC.zip;
    const FX = TCC.docxfix;
    let xml = d.documentXml;
    const existingComments = await zip.getText(d.zip, 'word/comments.xml');
    let maxId = -1;
    for (const src of [xml, existingComments || '']) src.replace(/w:id="(\d+)"/g, (m, v) => { maxId = Math.max(maxId, Number(v)); return m; });
    let nextId = maxId + 1;
    const author = opts.author || '論文檢查工具（私人審閱註記）';
    const date = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    const newComments = [];
    const plan = mergeFixes(opts.fixes || []);
    const fail = (id, reason) => { if (plan.outcome.get(id) && plan.outcome.get(id).ok) plan.outcome.set(id, { ok: false, reason }); };
    const byIdx = new Map(draft.paragraphs.map(p => [p.idx, p]));
    // 刪除段落：含分節符號的段落不刪（否則會改變版面）
    for (const [idx, id] of [...plan.remove]) {
      const p = byIdx.get(idx);
      if (!p || p.xmlStart === undefined || /<w:sectPr\b/.test(xml.slice(p.xmlStart, p.xmlEnd))) { plan.remove.delete(idx); fail(id, '這段含有分節符號或無法定位，未刪除'); }
    }
    // 移動段落：目的地必須在段落之間（例如圖片段落的前後），不能落在其他段落裡
    for (const [idx, mv] of [...plan.moves]) {
      const p = byIdx.get(idx);
      const bad = !p || p.xmlStart === undefined || plan.remove.has(idx) || draft.paragraphs.some(q => q.xmlStart !== undefined && q.xmlStart < mv.at && mv.at < q.xmlEnd);
      if (bad) { plan.moves.delete(idx); fail(mv.id, '無法確定段落要移到的位置，未移動'); }
    }
    const newXml = new Map();
    let changed = 0;
    for (const p of draft.paragraphs) {
      if (plan.remove.has(p.idx)) continue;
      const w = work ? work.get(p.idx) : null;
      const notes = opts.notes ? (opts.notes.get(p.idx) || []).filter(Boolean) : [];
      const replace = w && w.status === 'applied' && typeof w.text === 'string' && w.text !== p.text;
      const ops = plan.paras.get(p.idx);
      if (!replace && !notes.length && !ops) continue;
      if (p.xmlStart === undefined || p.xmlEnd === undefined) continue;
      let px = replace ? rebuildParagraph(xml, p, w.text) : xml.slice(p.xmlStart, p.xmlEnd);
      if (replace) changed++;
      if (ops) {
        if (!FX) throw new Error('缺少 docxfix 模組');
        const fx = { styles: d.styles, pStyleId: p.styleId, text: replace ? w.text : p.text };
        let r = null;
        if (ops.split) {
          r = FX.splitParagraph(px, Object.assign({}, ops, { split: ops.split.pieces }), fx);
          // 拆段失敗時，只放棄拆段這一項，同一段的其他修正照常套用
          if (!r.ok) { fail(ops.split.id, r.reason); r = null; }
        }
        if (!r) {
          const rest = Object.assign({}, ops, { split: null });
          r = FX.applyParagraphOps(px, rest, fx);
          if (!r.ok) for (const id of ops.ids) fail(id, r.reason);
        }
        if (r.ok) px = r.xml;
      }
      if (notes.length) { const id = nextId++; newComments.push(commentXml(id, notes.join('\n'), author, date)); px = addComment(px, id); }
      newXml.set(p.idx, px);
    }
    // 依段落順序組回文件：參考文獻重新排序時交換段落位置；刪除的段落不輸出；移動的段落改在目的地輸出
    const contentOf = idx => { const q = byIdx.get(idx); return newXml.has(idx) ? newXml.get(idx) : xml.slice(q.xmlStart, q.xmlEnd); };
    const insertAt = new Map();
    for (const [idx, mv] of plan.moves) { if (!insertAt.has(mv.at)) insertAt.set(mv.at, []); insertAt.get(mv.at).push(idx); }
    for (const list of insertAt.values()) list.sort((a, b) => a - b);
    const offsets = [...insertAt.keys()].sort((a, b) => a - b);
    let oi = 0;
    const copyGap = (from, to) => {
      let s = '', pos = from;
      while (oi < offsets.length && offsets[oi] <= to) {
        const at = Math.max(offsets[oi], from);
        s += xml.slice(pos, at) + insertAt.get(offsets[oi]).map(contentOf).join('');
        pos = at;
        oi++;
      }
      return s + xml.slice(pos, to);
    };
    let out = '';
    let cur = 0;
    for (const p of draft.paragraphs) {
      if (p.xmlStart === undefined || p.xmlEnd === undefined) continue;
      const src = plan.reorder.has(p.idx) ? byIdx.get(plan.reorder.get(p.idx)) : p;
      out += copyGap(cur, p.xmlStart) + (plan.remove.has(src.idx) || plan.moves.has(src.idx) ? '' : contentOf(src.idx));
      cur = p.xmlEnd;
    }
    xml = out + copyGap(cur, xml.length);
    if (plan.margins) xml = FX.setMargins(xml, plan.margins);
    const replacements = new Map();
    const additions = new Map();
    const relsPath = 'word/_rels/document.xml.rels';
    const rels = { text: (await zip.getText(d.zip, relsPath)) || '', changed: false };
    const ct = { text: (await zip.getText(d.zip, '[Content_Types].xml')) || '', changed: false };
    let pageOk = !!(plan.pageNumber && rels.text && ct.text);
    // 移動頁碼：先移除原本頁首或頁尾中的頁碼欄位，全部成功才加入新的頁碼
    if (pageOk && plan.pageNumber.moveFrom) {
      const stripped = new Map();
      for (const path of plan.pageNumber.moveFrom) {
        const part = await zip.getText(d.zip, path);
        const r = part ? FX.stripPageField(part) : { ok: false, reason: '找不到頁首頁尾檔案' };
        if (!r.ok) { pageOk = false; for (const id of plan.pageNumberIds) fail(id, '原本的頁碼無法安全移除（' + r.reason + '），未移動'); break; }
        stripped.set(path, r.xml);
      }
      if (pageOk) for (const [path, x] of stripped) replacements.set(path, x);
    }
    if (pageOk) {
      const rid = await addPart(d, rels, ct, plan.pageNumber.kind, FX.pageNumberPart(plan.pageNumber.kind, plan.pageNumber.jc || 'right'), additions);
      xml = FX.addHdrFtrRef(xml, 0, plan.pageNumber.kind, rid);
      if (!/<w:document\b[^>]*\bxmlns:r=/.test(xml)) xml = xml.replace(/<w:document\b/, '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
    }
    replacements.set('word/document.xml', xml);
    if (newComments.length) {
      if (existingComments) {
        const i = existingComments.lastIndexOf('</w:comments>');
        replacements.set('word/comments.xml', existingComments.slice(0, i) + newComments.join('') + existingComments.slice(i));
      } else {
        additions.set('word/comments.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' + newComments.join('') + '</w:comments>');
        if (rels.text && !/relationships\/comments"/.test(rels.text)) {
          let n = 1;
          while (rels.text.includes('Id="rIdTC' + n + '"')) n++;
          rels.text = rels.text.replace('</Relationships>', '<Relationship Id="rIdTC' + n + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>');
          rels.changed = true;
        }
        if (ct.text && !/PartName="\/word\/comments\.xml"/.test(ct.text)) {
          ct.text = ct.text.replace('</Types>', '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>');
          ct.changed = true;
        }
      }
    }
    if (rels.changed) replacements.set(relsPath, rels.text);
    if (ct.changed) replacements.set('[Content_Types].xml', ct.text);
    const bytes = await zip.rebuildZip(d.zip, replacements, additions);
    return { bytes, changed, comments: newComments.length, outcome: plan.outcome };
  }

  /** 非 DOCX 草稿：匯出純文字工作稿（註記附在文末）。 */
  function exportText(draft, work, notes) {
    const out = [];
    for (const p of draft.paragraphs) {
      const w = work ? work.get(p.idx) : null;
      out.push(w && w.status === 'applied' ? w.text : p.text);
    }
    let s = out.join('\n\n') + '\n';
    if (notes && notes.size) {
      s += '\n\n【私人審閱註記】\n';
      for (const [idx, list] of notes) if (list && list.length) s += '\n第 ' + (idx + 1) + ' 段：\n' + list.map(x => '・' + x).join('\n') + '\n';
    }
    return s;
  }

  const api = { exportDocx, exportText, rebuildParagraph, elementEnd, mergeFixes };
  TCC.docxwriter = api;
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof self !== 'undefined' ? self : globalThis);

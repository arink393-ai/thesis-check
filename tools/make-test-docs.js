#!/usr/bin/env node
/* 產生自製測試文件（全部為虛構內容、虛構作者與期刊）。
 * DOCX 與 TXT 由本程式直接寫出；PDF 由 tools/make-pdfs.sh 以 Chrome 無頭模式列印 tools/test-src/*.html 產生。
 * 用法：node tools/make-test-docs.js && bash tools/make-pdfs.sh */
'use strict';
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
require('../js/zip.js');
const zip = globalThis.TCC.zip;
zip.deflateRawImpl = b => new Uint8Array(zlib.deflateRawSync(Buffer.from(b)));
zip.inflateRawImpl = b => new Uint8Array(zlib.inflateRawSync(Buffer.from(b)));

const ROOT = path.resolve(__dirname, '..');
const OUT_A = path.join(ROOT, 'test-docs/scenario-A-zh');
const OUT_B = path.join(ROOT, 'test-docs/scenario-B-en');
const OUT_C = path.join(ROOT, 'test-docs/scenario-C-apa');
const SRC = path.join(__dirname, 'test-src');
for (const d of [OUT_A, OUT_B, OUT_C, SRC]) fs.mkdirSync(d, { recursive: true });

const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/* ---------------- DOCX 產生器 ---------------- */

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

function runs(text) {
  // 標記：**粗體**、*斜體*、[[fn:N]] 註腳、[[pb]] Word 排版分頁記錄
  const out = [];
  const re = /\[\[fn:(\d+)\]\]|\[\[pb\]\]|\*\*([^*]+)\*\*|\*([^*]+)\*|([^*\[]+|\[)/g;
  let m;
  while ((m = re.exec(text))) {
    if (m[1]) out.push('<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="' + m[1] + '"/></w:r>');
    else if (m[0] === '[[pb]]') out.push('<w:r><w:lastRenderedPageBreak/></w:r>');
    else if (m[2]) out.push('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">' + esc(m[2]) + '</w:t></w:r>');
    else if (m[3]) out.push('<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">' + esc(m[3]) + '</w:t></w:r>');
    else out.push('<w:r><w:t xml:space="preserve">' + esc(m[4]) + '</w:t></w:r>');
  }
  return out.join('');
}

function para(spec) {
  if (typeof spec === 'string') spec = { text: spec };
  const ppr = [];
  if (spec.style) ppr.push('<w:pStyle w:val="' + spec.style + '"/>');
  if (spec.pageBreakBefore) ppr.push('<w:pageBreakBefore/>');
  if (spec.spacing) ppr.push(spec.spacing);
  if (spec.ind) ppr.push(spec.ind);
  if (spec.jc) ppr.push('<w:jc w:val="' + spec.jc + '"/>');
  return '<w:p>' + (ppr.length ? '<w:pPr>' + ppr.join('') + '</w:pPr>' : '') + runs(spec.text || '') + '</w:p>';
}

function table(rows) {
  const border = '<w:tblBorders><w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>';
  const grid = '<w:tblGrid>' + rows[0].map(() => '<w:gridCol w:w="2400"/>').join('') + '</w:tblGrid>';
  const trs = rows.map(r => '<w:tr>' + r.map(c => '<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>' +
    para({ text: c, ind: '<w:ind w:firstLine="0" w:firstLineChars="0"/>', jc: 'center' }) + '</w:tc>').join('') + '</w:tr>').join('');
  return '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:jc w:val="center"/>' + border + '</w:tblPr>' + grid + trs + '</w:tbl>';
}

function image(rid, cx, cy, name) {
  return '<w:p><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
    '<wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="1" name="' + esc(name) + '"/>' +
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
}

function stylesXml(opt) {
  const normalPPr = opt.normalPPr;
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles ' + NS + '>' +
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="' + opt.eastAsia + '" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-TW"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:pPr>' + normalPPr + '</w:pPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="240"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="' + (opt.h1Jc || 'center') + '"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="' + (opt.h1Sz || 32) + '"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="120"/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:ind w:firstLine="0" w:firstLineChars="0"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:left="720" w:right="720" w:firstLine="0" w:firstLineChars="0"/></w:pPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="22"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:line="240" w:lineRule="auto"/><w:ind w:firstLine="0" w:firstLineChars="0"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>' +
    '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="center"/></w:pPr></w:style>' +
    '</w:styles>';
}

async function buildDocx(file, body, opt) {
  const files = [];
  const hasFn = opt.footnotes && opt.footnotes.length;
  const ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
    (hasFn ? '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' : '') +
    (opt.footer ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' : '') +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>';
  files.push({ name: '[Content_Types].xml', data: ct });
  files.push({ name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>' });
  files.push({ name: 'docProps/core.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:title>' + esc(opt.title) + '</dc:title><dc:creator>測試文件產生器</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T09:00:00Z</dcterms:created></cp:coreProperties>' });
  files.push({ name: 'docProps/app.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>thesis-check test generator</Application></Properties>' });
  let rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>';
  if (hasFn) rels += '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>';
  if (opt.footer) rels += '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>';
  if (opt.image) rels += '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>';
  rels += '</Relationships>';
  files.push({ name: 'word/_rels/document.xml.rels', data: rels });
  files.push({ name: 'word/styles.xml', data: stylesXml(opt) });
  files.push({ name: 'word/settings.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings ' + NS + '><w:defaultTabStop w:val="480"/>' +
    (hasFn ? '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>' : '') + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>' });
  if (hasFn) {
    let fx = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes ' + NS + '>' +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>';
    opt.footnotes.forEach((t, i) => {
      fx += '<w:footnote w:id="' + (i + 1) + '"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> ' + esc(t) + '</w:t></w:r></w:p></w:footnote>';
    });
    fx += '</w:footnotes>';
    files.push({ name: 'word/footnotes.xml', data: fx });
  }
  if (opt.footer) {
    files.push({ name: 'word/footer1.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:ftr ' + NS + '><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>' +
      '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>' });
  }
  if (opt.image) files.push({ name: 'word/media/image1.png', data: opt.image });
  const sect = '<w:sectPr>' + (opt.footer ? '<w:footerReference w:type="default" r:id="rId4"/>' : '') +
    '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="' + opt.margins[0] + '" w:right="' + opt.margins[1] + '" w:bottom="' + opt.margins[2] + '" w:left="' + opt.margins[3] + '" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>';
  const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ' + NS + '><w:body>' + body.join('') + sect + '</w:body></w:document>';
  files.splice(2, 0, { name: 'word/document.xml', data: doc });
  const bytes = await zip.createZip(files);
  fs.writeFileSync(file, bytes);
  return bytes.length;
}

/* ---------------- PNG（研究架構示意圖） ---------------- */

function crc32(buf) { return zip.crc32(buf); }
function pngChunk(type, data) {
  const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
  const td = Buffer.concat([Buffer.from(type, 'ascii'), data]);
  const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(new Uint8Array(td)) >>> 0);
  return Buffer.concat([len, td, crc]);
}
function makePng(w, h, draw) {
  const raw = Buffer.alloc((w * 3 + 1) * h, 255);
  for (let y = 0; y < h; y++) {
    raw[y * (w * 3 + 1)] = 0;
    for (let x = 0; x < w; x++) {
      const c = draw(x, y);
      const o = y * (w * 3 + 1) + 1 + x * 3;
      raw[o] = c[0]; raw[o + 1] = c[1]; raw[o + 2] = c[2];
    }
  }
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(w, 0); ihdr.writeUInt32BE(h, 4); ihdr[8] = 8; ihdr[9] = 2; ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
  return new Uint8Array(Buffer.concat([Buffer.from([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]), pngChunk('IHDR', ihdr),
    pngChunk('IDAT', zlib.deflateSync(raw)), pngChunk('IEND', Buffer.alloc(0))]));
}
const figurePng = makePng(360, 120, (x, y) => {
  const box = (x0, y0, x1, y1) => (x >= x0 && x <= x1 && (y === y0 || y === y1 || y === y0 + 1 || y === y1 - 1) && y >= y0 && y <= y1) ||
    ((x === x0 || x === x1 || x === x0 + 1 || x === x1 - 1) && y >= y0 && y <= y1);
  if (box(20, 35, 120, 85) || box(240, 35, 340, 85)) return [40, 60, 110];
  if (y >= 58 && y <= 61 && x > 122 && x < 236) return [40, 60, 110];
  if (x >= 226 && x < 236 && Math.abs(y - 60) <= (236 - x) / 2) return [40, 60, 110];
  return [255, 255, 255];
});

/* ---------------- 內容：來源 ---------------- */

const S1 = {
  journal: '語言教育研究期刊　第 12 卷第 3 期（虛構期刊，測試用）', firstPage: 41,
  title: '國中學生英語學習動機之探討', author: '林志明（虛構作者，測試用）',
  pages: [
    [
      ['abs', '摘要：本研究旨在探討國中學生英語學習動機之現況，並分析不同背景學生在學習動機上的差異。研究以問卷調查法蒐集資料，共回收有效問卷 412 份。研究結果顯示，學生的內在動機普遍高於外在動機，且英語學習動機與課堂參與程度呈現顯著正相關。'],
      ['h', '壹、緒論'],
      ['p', '學習動機是影響學生英語學習成效的重要因素之一。當學生對英語本身感到好奇，或能在課堂中體會到進步的成就感時，往往願意投入更多時間練習，也比較能在遇到困難時持續努力。相反地，若學生只把英語視為升學考試的工具，一旦考試壓力消失，學習行為也容易隨之中斷。'],
      ['p', '近年來國中英語課堂逐漸重視溝通與表達，教師除了講解文法與字彙之外，也需要設計讓學生願意開口的活動。然而，教學現場常見的情況是，部分學生在小組活動中表現積極，在全班面前發言時卻顯得退縮。因此，了解學生學習動機的組成，有助於教師調整課堂活動的安排。'],
      ['h', '貳、文獻探討'],
      ['p', '自我決定論將動機區分為內在動機與外在動機。內在動機來自個體對活動本身的興趣與滿足感，外在動機則來自獎勵、讚美或避免懲罰等外部因素（Morales, 2015）。多數研究認為，內在動機較能預測長期而穩定的學習投入。'],
    ],
    [
      ['p', '在語言學習的情境中，教師的支持被視為維持學生動機的關鍵條件。教師若能提供清楚的學習目標、適時的回饋，並允許學生在低焦慮的環境中嘗試表達，學生較有可能將外在的要求內化為自己的學習目標。'],
      ['h', '參、研究方法'],
      ['p', '本研究採用問卷調查法，以立意取樣方式選取臺灣南部四所國中的七、八年級學生為研究對象。研究工具為自編之「國中學生英語學習動機量表」，採李克特五點量表計分，量表之 Cronbach\'s α 係數為 .89。資料分析使用描述性統計、獨立樣本 t 檢定、單因子變異數分析及皮爾森積差相關。'],
      ['h', '肆、研究結果'],
      ['p', '研究結果顯示，學生的內在動機平均數為 3.82，高於外在動機的 3.41。此外，英語學習動機與課堂參與程度呈現顯著正相關（r = .46, p < .001），顯示動機較高的學生在課堂活動中也有較多的參與行為。'],
      ['p', '值得注意的是，女學生在內在動機上的得分顯著高於男學生，但兩者在外在動機上沒有顯著差異。這項結果提醒教師，在設計課堂活動時，應同時考量不同學生對英語學習的期待。'],
    ],
    [
      ['h', '伍、結論與建議'],
      ['p', '綜合上述，學習動機並非固定不變的特質，而是會受到課堂經驗與師生互動影響的心理狀態。教師可以透過調整任務難度、提供選擇機會，以及肯定學生的努力，逐步提升學生的內在動機。'],
      ['h', '參考文獻'],
      ['ref', '黃淑芬（2017）。國中英語課堂的提問策略。英語教學論壇，5(1)，1–18。'],
      ['ref', 'Morales, T. (2015). Motivation in the language classroom: A practical guide. Northbridge Academic Press.'],
    ],
  ],
};

const S3 = {
  journal: 'Journal of Classroom Language Studies, 7(1) (fictional journal for testing)', firstPage: 112,
  title: 'Sustaining Motivation in Adolescent Language Learners', author: 'Lena Harper (fictional author for testing)',
  pages: [
    [
      ['abs', 'Abstract: This article examines how teachers can sustain the motivation of adolescent learners of English. The results indicated that learners who perceived steady teacher support reported higher engagement.'],
      ['h', 'Introduction'],
      ['p', 'Motivation is widely regarded as one of the most important factors in second language learning. Learners who see a personal reason to use the language tend to practice more often and recover more quickly from setbacks.'],
      ['p', 'Adolescent learners, however, are particularly sensitive to how their classmates and teachers react to their mistakes. A single embarrassing moment in front of the class can make a student reluctant to speak for weeks.'],
    ],
    [
      ['p', 'Teachers who give learners time to prepare before speaking create a safer space for participation. When students can rehearse their ideas with a partner first, the fear of making mistakes in public becomes less overwhelming. Over time, these small rehearsals can change how students see themselves as speakers of English.'],
      ['h', 'Method'],
      ['p', 'The study used a questionnaire survey with a five-point Likert scale. Descriptive statistics and an independent samples t-test were used to analyze the data. The internal consistency of the scale was acceptable (Cronbach\'s alpha = .84).'],
      ['h', 'Results'],
      ['p', 'The results indicated that learners who perceived steady teacher support reported higher engagement in speaking activities. Learners also noted that clear instructions helped them understand what was expected during group work.'],
    ],
    [
      ['h', 'Discussion'],
      ['p', 'These findings suggest that motivation in adolescence is closely tied to the social climate of the classroom. Teachers do not need to eliminate all pressure, but they should make sure that the pressure feels manageable.'],
      ['h', 'References'],
      ['ref', 'Morales, T. (2015). Motivation in the language classroom: A practical guide. Northbridge Academic Press.'],
    ],
  ],
};

function pdfHtml(src, lang) {
  const font = lang === 'zh' ? '"LiSong Pro", "Songti TC", serif' : '"Times New Roman", Times, serif';
  let html = '<!doctype html><html lang="' + (lang === 'zh' ? 'zh-Hant' : 'en') + '"><head><meta charset="utf-8"><style>' +
    '@page{size:A4;margin:0}html,body{margin:0;padding:0}body{font-family:' + font + ';color:#111}' +
    '.page{width:210mm;height:296mm;position:relative;overflow:hidden;page-break-after:always;break-after:page}' +
    '.hdr{position:absolute;top:12mm;left:22mm;right:22mm;font-size:9pt;color:#444;border-bottom:0.3pt solid #888;padding-bottom:1.5mm}' +
    '.ftr{position:absolute;bottom:10mm;left:0;right:0;text-align:center;font-size:10pt}' +
    '.body{position:absolute;top:24mm;left:24mm;right:24mm;font-size:11.5pt;line-height:1.75}' +
    'h1{font-size:17pt;text-align:center;margin:0 0 2mm}.au{text-align:center;font-size:10.5pt;margin:0 0 5mm}' +
    'h2{font-size:12.5pt;margin:5mm 0 2mm}p{margin:0 0 2.5mm;text-indent:' + (lang === 'zh' ? '2em' : '1.5em') + ';text-align:justify}' +
    '.abs{font-size:10.5pt;text-indent:0;margin-bottom:5mm;border:0.3pt solid #aaa;padding:2.5mm}.ref{text-indent:-2em;padding-left:2em}' +
    '</style></head><body>';
  src.pages.forEach((pg, i) => {
    html += '<div class="page"><div class="hdr">' + esc(src.journal) + '</div><div class="body">';
    if (i === 0) html += '<h1>' + esc(src.title) + '</h1><div class="au">' + esc(src.author) + '</div>';
    for (const [k, t] of pg) {
      if (k === 'h') html += '<h2>' + esc(t) + '</h2>';
      else if (k === 'abs') html += '<p class="abs">' + esc(t) + '</p>';
      else if (k === 'ref') html += '<p class="ref">' + esc(t) + '</p>';
      else html += '<p>' + esc(t) + '</p>';
    }
    html += '</div><div class="ftr">' + (src.firstPage + i) + '</div></div>';
  });
  return html + '</body></html>';
}

const SCAN_HTML = '<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><style>body{margin:0;background:#f4f1ea;font-family:"Songti TC",serif;}' +
  '.pg{width:1240px;height:1754px;box-sizing:border-box;padding:140px 150px;transform:rotate(-0.6deg);filter:contrast(1.1) blur(0.4px);color:#222;font-size:34px;line-height:1.9}' +
  'h1{text-align:center;font-size:46px}p{text-indent:2em;margin:0 0 24px}</style></head><body><div class="pg"><h1>掃描檔範例（測試用）</h1>' +
  '<p>這一頁是用圖片做成的 PDF，用來模擬從紙本掃描、沒有文字層的文件。系統應該提示這份檔案無法擷取文字，需要先進行 OCR。</p>' +
  '<p>本頁內容為虛構測試文字，不屬於任何真實文獻。若比對報告的涵蓋範圍中，這份檔案被列為擷取失敗，即表示判斷正確。</p></div></body></html>';
const SCAN_WRAP = '<!doctype html><html><head><meta charset="utf-8"><style>@page{size:A4;margin:0}html,body{margin:0}img{width:210mm;height:296mm;display:block}</style></head><body><img src="scan-page.png"></body></html>';

/* ---------------- 內容：S2（DOCX，中文來源） ---------------- */

function s2Body() {
  return [
    para({ style: 'Title', text: '自我調整學習策略與英語閱讀理解' }),
    para({ text: '陳雅婷、王建國（虛構作者，測試用）', jc: 'center', ind: '<w:ind w:firstLine="0" w:firstLineChars="0"/>' }),
    para({ style: 'Heading1', text: '壹、緒論' }),
    para('自我調整學習是指學習者能夠主動設定目標、選擇適當的策略，並在學習過程中監控與評估自己的表現。具備自我調整能力的學生，較能在缺乏教師即時指導的情況下持續學習。'),
    para('在英語閱讀課堂中，學生常常面對生字量大、文章結構複雜的挑戰。如果學生只依賴教師逐句翻譯，就很難發展出獨立閱讀的能力。'),
    para({ style: 'Heading1', text: '[[pb]]貳、文獻探討' }),
    para('研究指出，自我調整學習策略可分為認知策略、後設認知策略與資源經營策略三類。其中，後設認知策略包括計畫、監控與調整，被認為與閱讀理解的關係最為密切。[[fn:1]]'),
    para('教師若在閱讀教學中明確示範如何預測文章內容、檢查自己的理解並修正錯誤的推論，學生的閱讀理解表現通常會有明顯的進步。'),
    para({ style: 'Heading1', text: '參、研究方法' }),
    para('本研究採準實驗研究設計，以兩班國中八年級學生為研究對象，實驗組接受為期十週的自我調整閱讀策略教學，控制組則接受一般閱讀教學。研究工具包括英語閱讀理解測驗與自我調整學習策略量表。'),
    para({ style: 'Heading1', text: '[[pb]]肆、研究結果與討論' }),
    para('共變數分析的結果顯示，實驗組在閱讀理解後測的表現顯著優於控制組。訪談資料也發現，實驗組學生較常在閱讀時停下來檢查自己是否理解文意。'),
    para({ style: 'Heading1', text: '參考文獻' }),
    para({ text: 'Morales, T. (2015). *Motivation in the language classroom: A practical guide*. Northbridge Academic Press.', ind: '<w:ind w:left="720" w:hanging="720" w:firstLineChars="0"/>' }),
  ];
}

/* ---------------- 內容：情境 A 草稿（DOCX，中文論文） ---------------- */

function draftABody() {
  const body = [];
  const P = t => body.push(para(t));
  const H1 = (t, pb) => body.push(para({ style: 'Heading1', text: (pb ? '[[pb]]' : '') + t, pageBreakBefore: !!pb }));
  const H2 = t => body.push(para({ style: 'Heading2', text: t }));
  const H3 = t => body.push(para({ style: 'Heading3', text: t }));
  body.push(para({ style: 'Title', text: '國中學生英語學習動機與自我調整學習策略之相關研究（測試用草稿）' }));
  H1('摘要');
  P('本研究旨在探討國中學生英語學習動機與自我調整學習策略之關係。研究以問卷調查法蒐集資料，對象為臺南市兩所國中的八年級學生。研究結果顯示，學習動機與自我調整學習策略之間有顯著正相關。');
  H1('第一章 緒論', true);
  H2('第一節 研究背景與動機');
  P('我在國中代課時發現，學生對英語課的投入程度差異很大。學習動機是影響學生英語學習成效的重要因素之一。當學生對英語本身感到好奇，或能在課堂中體會到進步的成就感時，往往願意投入更多時間練習，也比較能在遇到困難時持續努力。這也是本研究想從動機切入的原因。');
  P('自我調整學習是指學習者能夠主動設定目標、選擇適當的策略，並在學習過程中監控與評估自己的表現。這個定義主要參考陳雅婷與王建國（2021）的說法。在國中階段，這種能力常常還在發展中。');
  P('國內也有研究指出，學生的英語焦慮會降低課堂參與（吳美玲，2016）。不過焦慮不是本研究的重點，這裡先不深入討論。');
  H2('第二節 研究目的與問題');
  P('根據上述研究背景，本研究的目的有三。第一，了解國中學生英語學習動機的現況。第二，了解學生使用自我調整學習策略的情形。第三，探討學習動機與自我調整學習策略的關係。');
  H1('第二章 文獻探討', true);
  H2('第一節 學習動機');
  P('自我決定論將動機分成內在動機與外在動機兩類。內在動機是個體對活動本身產生的興趣與滿足，外在動機則來自獎勵、稱讚或避免處罰等外在因素。不少研究指出，內在動機較能預測長期且穩定的學習投入。');
  P('林志明（2019）指出：「教師若能提供清楚的學習目標、適時的回饋，並允許學生在低焦慮的環境中嘗試表達，學生較有可能將外在的要求內化為自己的學習目標。」（頁 42）這段話提醒我，動機和課堂氣氛其實分不開。');
  P('Harper（2018）認為，“Teachers who give learners time to prepare before speaking create a safer space for participation.” 這和我在課堂上的觀察有些類似。');
  P('有老師形容這種情況是「學生不是不會，而是不敢在大家面前說錯」，這句話很貼切。');
  P('Harper 對青少年課堂氣氛的看法如下：');
  body.push(para({ style: 'Quote', text: 'These findings suggest that motivation in adolescence is closely tied to the social climate of the classroom. Teachers do not need to eliminate all pressure, but they should make sure that the pressure feels manageable. (Harper, 2018, p. 114)' }));
  H2('[[pb]]第二節 自我調整學習');
  P('研究指出，自我調整學習策略可分為認知策略、後設認知策略與資源經營策略三類。其中，後設認知策略包括計畫、監控與調整，被認為與閱讀理解的關係最為密切（林志明，2019）。');
  P('教師若在閱讀教學中明確示範如何預測文章內容、檢查自己的理解並修正錯誤的推論，學生的閱讀理解表現通常會有明顯的進步。這一點在國中課堂特別重要。因為學生的閱讀經驗還不多。教師需要花時間示範。這方面的實證研究可參考陳雅婷與王建國（2021）。');
  P('Harper（2018）也提到，青少年特別在意同學和老師如何看待他們的錯誤，只要一次在全班面前出糗，就可能好幾週都不願意開口。');
  P('也有學者認為同儕回饋可以幫助學生自我調整（Okafor and Lindqvist, 2020）。這部分可能需要再找更多文獻。[[fn:1]]');
  H1('第三章 研究方法', true);
  H2('第一節 研究對象');
  P('本研究的對象是臺南市兩所國中的八年級學生，共 236 人。兩所學校都位在市區，班級人數大約在 28 到 32 人之間。我選擇八年級學生，是因為他們已經有一年的國中英語學習經驗，比較能回答與學習策略有關的問題。');
  H2('第二節 研究工具與資料分析');
  P('本研究採用問卷調查法，以立意取樣方式選取研究對象。研究工具為「國中學生英語學習動機量表」與「自我調整學習策略量表」，兩份量表均採李克特五點量表計分。資料分析使用描述性統計、獨立樣本 t 檢定、單因子變異數分析及皮爾森積差相關。');
  P('量表題項示例如下：');
  P('1. 我上英文課時會主動回答老師的問題。');
  P('2. 我會為自己的英語學習設定目標。');
  P('3. 讀英文文章時，我會檢查自己有沒有看懂。');
  H1('第四章 研究結果與討論', true);
  H2('第一節 描述性統計');
  body.push(para({ style: 'Caption', text: '表 1　研究對象背景資料' }));
  body.push(table([['背景變項', '組別', '人數'], ['性別', '女', '121'], ['性別', '男', '115']]));
  P('由表 1 可知，女學生共 121 人，男學生 115 人。學習動機總分的平均數為 3.76（SD = 0.58），自我調整學習策略的平均數為 3.52（SD = 0.61），兩者的相關係數為 .52（p < .001）。如圖 1 所示，兩個變項之間的關係是本研究的核心。');
  body.push(image('rId5', 3291840, 1097280, '研究架構圖'));
  body.push(para({ style: 'Caption', text: '圖 2　研究架構' }));
  H2('第二節 討論');
  P('陳雅婷與王建國（2021）的研究也有類似的發現。訪談資料也發現，實驗組學生較常在閱讀時停下來檢查自己是否理解文意。本研究的學生在開放題中也提到類似的做法。');
  P('部分受訪者提到，兩人一組討論時比較敢說話。全班討論時就不太一樣。有兩位學生說，他們需要更多時間準備想說的內容。這可能和課堂的氣氛有關（Morales, 2015），但目前的資料還不足以確定。');
  H1('第五章 結論與建議', true);
  H3('一、結論');
  P('整體來說，學習動機不是一成不變的特質，它會隨著課堂經驗和師生互動而改變（林志明，2019）。教師可以調整任務難度、提供選擇的機會，並肯定學生的努力。');
  H1('參考文獻', true);
  const R = t => body.push(para({ text: t, ind: '<w:ind w:firstLine="0" w:firstLineChars="0"/>' }));
  R('林志明（2019）。國中學生英語學習動機之探討。*語言教育研究期刊，12*(3)，41-58。');
  R('陳雅婷、王建國（2021）。自我調整學習策略與英語閱讀理解。*教學實務學報，8*(2)，15–30。doi:10.5555/tps.2021.08.02.015');
  R('黃淑芬（2017）。國中英語課堂的提問策略。*英語教學論壇，5*(1)，1–18。');
  R('Harper, L. (2018). Sustaining Motivation in Adolescent Language Learners. Journal of Classroom Language Studies, 7(1), 112–129. Retrieved from https://example.org/jcls/harper2018');
  R('Morales, T. (2015). *Motivation in the language classroom: A practical guide*. Northbridge Academic Press.');
  return body;
}

/* ---------------- 內容：情境 C（DOCX，英文論文，APA 7 格式檢查） ---------------- */
// 刻意放入各類 APA 格式問題；預期結果見 test-docs/預期結果.md。

function draftCBody() {
  const body = [];
  const NOIND = '<w:ind w:firstLine="0" w:firstLineChars="0"/>';
  const P = t => body.push(para(t));
  const H1 = t => body.push(para({ style: 'Heading1', text: t }));
  const H2 = t => body.push(para({ style: 'Heading2', text: t }));
  const H3 = t => body.push(para({ style: 'Heading3', text: t }));
  const R = t => body.push(para({ text: t }));
  body.push(para({ style: 'Title', text: 'Pre-Task Planning and Willingness to Communicate in Junior High EFL Classes (TEST DRAFT)' }));
  body.push(para({ text: 'A fictional thesis draft for testing the APA 7 checker', jc: 'center', ind: NOIND }));
  H1('Abstract');
  body.push(para({ text: 'This study examined whether giving students time to plan before speaking increased their willingness to communicate in English. Forty-eight eighth graders completed a questionnaire before and after an eight-week intervention. The results suggested that planning time was associated with more frequent voluntary participation.', ind: NOIND }));
  H1('Introduction');
  P('Many junior high school students in Taiwan understand more English than they are willing to say aloud. In my own classes, students often prepared good answers in their notebooks but did not volunteer them. Speaking in front of classmates is risky for adolescents (Harper 2018).');
  P('Previous studies have linked willingness to communicate with classroom climate (Wong, 2019; Harper, 2018; Adams, 2016). Teachers who reduce public pressure may help students speak more often (Tanaka, Brooks, & Ruiz, 2017).');
  P('Tanaka, Brooks, and Ruiz (2017) found that even two minutes of planning time improved fluency. Okafor & Lindqvist (2020) argued that self-regulation develops when learners can prepare and check their own performance.');
  H2('Purpose of the Study');
  P('The purpose of this study was to examine whether pre-task planning changes how often students volunteer to speak. Peer routines are also relevant here (Okafor and Lindqvist, 2020; Lindqvist, 2019).');
  H1('Literature Review');
  H2('Willingness to Communicate');
  P('Willingness to communicate is often described as a readiness to speak at a particular time with a specific person (Mendes et al 2021). Mendes et al. (2021) also noted that adolescents weigh social risks before they speak.');
  P('One review concluded that "teachers who give learners time to prepare before speaking create a safer space for participation." (Harper, 2018, p.113)');
  P('Harper (2018) also warned that "a single embarrassing moment in front of the class can make a student reluctant to speak for weeks."');
  P('Some teachers use a checklist so that peers avoid "vague comments such as good job" during speaking tasks.');
  P('Okafor and Lindqvist (2020) put it this way: "Peer feedback can support self-regulation because it asks students to compare their own work with clear criteria. When feedback is structured with a checklist, students are less likely to give vague comments, and they become more willing to revise their work before the teacher sees it" (p. 52).');
  P('Harper (2018) summarized the classroom implications as follows:');
  body.push(para({ style: 'Quote', text: '“These findings suggest that motivation in adolescence is closely tied to the social climate of the classroom. Teachers do not need to eliminate all pressure, but they should make sure that the pressure feels manageable for every learner in the room, including the quiet ones” (Harper, 2018, pp. 114).' }));
  H2('Planning Time and Speaking');
  P('Planning time appears to matter most for lower-proficiency learners (Morales, 2016). Two-author studies are sometimes cited incorrectly as well (Okafor et al., 2020).');
  P('Recent work in Korea reached similar conclusions (Nguyen, 2019). One colleague suggested shortening the speaking checklist (K. Brennan, personal communication).');
  P('Peer routines were described in detail by Lindqvist (2019a) and extended to feedback literacy by Lindqvist (2019b).');
  body.push(para({ text: '**Method**', jc: 'center', ind: NOIND }));
  H2('Participants');
  P('The participants were 48 eighth graders from two intact classes in a public junior high school. As shown in Table 1, the two classes were similar in size and gender distribution.');
  body.push(para({ text: 'Table 1', ind: NOIND }));
  body.push(para({ text: 'participant background by class', ind: NOIND }));
  body.push(table([['Class', 'Girls', 'Boys'], ['A', '12', '12'], ['B', '11', '13']]));
  body.push(para({ text: 'Note: N = 48.', ind: NOIND }));
  H3('Instruments And Procedure.');
  P('Students completed a twelve-item questionnaire before and after the intervention. Table 2 lists the questionnaire items.');
  body.push(image('rId5', 3291840, 1097280, 'Research framework'));
  body.push(para({ text: 'Figure 1. Research framework', ind: NOIND, jc: 'center' }));
  H1('Results');
  H3('Speaking Frequency');
  P('After eight weeks, the mean number of voluntary turns per lesson rose from 1.4 (SD = 0.9) to 2.3 (SD = 1.1).');
  H1('Discussion');
  P('These results are consistent with earlier classroom studies (Lindqvist, 2019a; Wong, 2019). The sample was small, so the findings should be read with caution.');
  H1('Reference');
  R('Wong, K. (2019). Teacher talk and student silence. Retrieved from https://example.org/wong2019');
  R('Harper, L. (2018). Sustaining Motivation in Adolescent Language Learners. Journal of Classroom Language Studies, 7(1), 112-129. doi:10.5555/jcls.2018.112');
  R('Adams, C. (2016). Speaking anxiety in junior high classrooms [Master’s thesis, Eastfield University].');
  R('Okafor, N. and Lindqvist, P. (2020). Self-regulated learning in secondary EFL classrooms: A review. *Journal of Classroom Language Studies, 9*(2), pp. 45–67. https://doi.org/10.5555/jcls.2020.045.');
  R('Tanaka, R., Brooks, S., & Ruiz, M. (2017). *Planning time and oral fluency in EFL classrooms*. Westbrook University Press.');
  R('Mendes, A., Okoro, B., & Park, J. (2021). Willingness to communicate among adolescent learners. In L. Harper (Ed.), *Classroom voices in language education* (pp. 33-58). Northbridge Academic Press.');
  R('Lindqvist, P. (2019b). Feedback literacy for teenage learners. *Journal of Classroom Language Studies, 8*(3), 77–95.');
  R('Lindqvist, P. (2019a). Peer review routines in lower secondary schools. *Journal of Classroom Language Studies, 8*(1), 1–19.');
  R('Morales, T. (2015). Motivation in the language classroom: A practical guide. Northbridge Academic Press.');
  R('Smith, J. (2017). Speaking anxiety in EFL classrooms. Language Teaching Notes, 3 (4), 20–31.');
  R('Brennan, K. (2024). Personal communication.');
  return body;
}

/* ---------------- 內容：情境 B（TXT，英文論文與來源） ---------------- */

const DRAFT_B = `Peer Feedback and Speaking Confidence in a Junior High EFL Class (TEST DRAFT)

Abstract

The purpose of this study was to investigate how structured peer feedback affects the speaking confidence of junior high school students. The results indicated that students who practiced with a partner before speaking felt more confident.

1. Introduction

Motivation is widely regarded as one of the most important factors in second language learning. Learners who see a personal reason to use the language tend to practice more often and recover more quickly from setbacks. In my class, this was easy to notice during speaking tasks.

Adolescent learners are particularly sensitive to how their classmates and teachers react to their mistakes (Harper, 2018). The participants in this study were thirteen and fourteen years old. The participants were also preparing for an important exam.

2. Literature Review

Self-regulated learning describes how learners plan their work, check their progress, and evaluate their own learning. Okafor and Lindqvist (2020) point out that in secondary EFL classrooms this is often limited by exam preparation and teacher-centered routines.

Harper (2018) explained this point in detail: "Teachers who give learners time to prepare before speaking create a safer space for participation. When students can rehearse their ideas with a partner first, the fear of making mistakes in public becomes less overwhelming. Over time, these small rehearsals can change how students see themselves as speakers of English" (p. 113).

When peers use a checklist to give feedback, they are less likely to write vague comments like "good job." Peer feedback can support self-regulation because students compare their work with clear criteria.

3. Method

This study used a questionnaire survey with a five-point Likert scale. Descriptive statistics and an independent samples t-test were used to analyze the data. The internal consistency of the scale was acceptable (Cronbach's alpha = .81).

4. Results

Learners who perceived steady teacher support reported higher engagement in speaking activities (Okafor & Lindqvist, 2020).

In the post-survey, the mean score for speaking confidence was 3.68 (SD = 0.71). The mean score in the pre-survey was 3.12 (SD = 0.80). The participants said they liked working in pairs. The participants also said the checklist was a little long.

5. Discussion

Several participants said they felt comfortable talking in pairs. This was less clear in whole-class discussions. Two participants said they needed more time to prepare what they wanted to say. This result is similar to what Harper (2018) described, although my sample was small.

One teacher in the school suggested shortening the checklist (K. Brennan, personal communication, March 5, 2024).

Similar results were reported in a study of Korean middle school students (Nguyen, 2019).

References

Harper, L. (2018). Sustaining motivation in adolescent language learners. Journal of Classroom Language Studies, 7(1), 112-129. https://doi.org/10.5555/jcls.2018.112

Smith, J. (2017). Speaking anxiety in EFL classrooms. Language Teaching Notes, 3(4), 20–31.

Okafor, N., and Lindqvist, P. (2020). Self-regulated learning in secondary EFL classrooms: A review. Journal of Classroom Language Studies, 9(2), 45–67. DOI: 10.5555/jcls.2020.045
`;

const S4 = `Self-Regulated Learning in Secondary EFL Classrooms: A Review
Nkem Okafor and Petra Lindqvist (fictional authors for testing)
Journal of Classroom Language Studies, 9(2) (fictional journal)

Introduction

Self-regulated learning refers to the ways in which learners plan, monitor, and evaluate their own learning. In secondary EFL classrooms, self-regulation is often limited by heavy exam preparation and teacher-centered routines.

Several studies have found that students who keep learning journals become more aware of which strategies actually help them. Over time, these students are more willing to adjust their study plans without waiting for the teacher's instructions.

Review of the Literature

Peer feedback can support self-regulation because it asks students to compare their own work with clear criteria. When feedback is structured with a checklist, students are less likely to give vague comments such as "good job."

However, peer feedback does not automatically lead to better writing. Students need explicit training in how to give specific suggestions, and teachers need to monitor whether the feedback is accurate.

Conclusion

Overall, the review suggests that self-regulated learning is best developed through repeated, guided practice rather than one-time strategy instruction.

References

Harper, L. (2018). Sustaining motivation in adolescent language learners. Journal of Classroom Language Studies, 7(1), 112–129.
`;

(async () => {
  const A_DRAFT = '草稿_國中英語學習動機研究.docx';
  const S2_NAME = '陳雅婷、王建國_2021_自我調整學習策略與英語閱讀理解.docx';
  const zhNormal = '<w:spacing w:line="360" w:lineRule="auto"/><w:ind w:firstLineChars="200" w:firstLine="480"/><w:jc w:val="both"/>';
  const s1 = await buildDocx(path.join(OUT_A, A_DRAFT), draftABody(), {
    title: '國中學生英語學習動機與自我調整學習策略之相關研究（測試用草稿）', eastAsia: '新細明體', normalPPr: zhNormal,
    footnotes: ['同儕回饋的部分目前只找到一篇英文文獻，之後可能需要補充國內研究。'], footer: true, image: figurePng,
    margins: [1440, 1440, 1440, 1800],
  });
  const s2 = await buildDocx(path.join(OUT_A, S2_NAME), s2Body(), {
    title: '自我調整學習策略與英語閱讀理解（測試用來源）', eastAsia: '新細明體', normalPPr: zhNormal,
    footnotes: ['有關策略分類的討論，可參考 Morales（2015）。'], footer: false, margins: [1440, 1440, 1440, 1440],
  });
  const C_DRAFT = 'draft_apa_check_thesis.docx';
  const enNormal = '<w:spacing w:after="160" w:line="240" w:lineRule="auto"/><w:jc w:val="both"/>';
  const s3 = await buildDocx(path.join(OUT_C, C_DRAFT), draftCBody(), {
    title: 'Pre-Task Planning and Willingness to Communicate (test draft)', eastAsia: 'PMingLiU', normalPPr: enNormal,
    footer: false, image: figurePng, margins: [1440, 1800, 1440, 1800], h1Jc: 'left', h1Sz: 24,
  });
  console.log('DOCX：' + C_DRAFT + '（' + s3 + ' bytes）');
  fs.writeFileSync(path.join(OUT_B, 'draft_peer_feedback_thesis.txt'), DRAFT_B);
  fs.writeFileSync(path.join(OUT_B, 'Okafor_Lindqvist_2020_SRL_review.txt'), S4);
  fs.writeFileSync(path.join(SRC, 'S1_lin2019.html'), pdfHtml(S1, 'zh'));
  fs.writeFileSync(path.join(SRC, 'S3_harper2018.html'), pdfHtml(S3, 'en'));
  fs.writeFileSync(path.join(SRC, 'scan-page.html'), SCAN_HTML);
  fs.writeFileSync(path.join(SRC, 'scan-wrap.html'), SCAN_WRAP);
  console.log('DOCX：' + A_DRAFT + '（' + s1 + ' bytes）、' + S2_NAME + '（' + s2 + ' bytes）');
  console.log('TXT：draft_peer_feedback_thesis.txt、Okafor_Lindqvist_2020_SRL_review.txt');
  console.log('HTML（待轉 PDF）：tools/test-src/');
})();

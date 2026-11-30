#!/usr/bin/env node
/* 產生測試用 PDF：中文使用未嵌入的 MSung-Light 與內建 CMap（UniCNS-UCS2-H），模擬較舊的中文 PDF。
 * 這類檔案需要 pdf.js 的 CJK 對照表（vendor/pdfjs/cmaps-js）才能擷取文字。 */
'use strict';
const fs = require('fs');
const path = require('path');
const zh = '這是使用內建字型對照表的中文測試頁。學習動機是影響學生英語學習成效的重要因素之一。';
const hex = Buffer.from(zh, 'utf16le').swap16().toString('hex').toUpperCase();
const content = 'BT /F1 14 Tf 72 760 Td <' + hex + '> Tj ET\nBT /F2 12 Tf 72 730 Td (Legacy CJK CMap test page.) Tj ET\n';
const objs = [
  '<< /Type /Catalog /Pages 2 0 R >>',
  '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
  '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 4 0 R /F2 7 0 R >> >> /Contents 5 0 R >>',
  '<< /Type /Font /Subtype /Type0 /BaseFont /MSung-Light /Encoding /UniCNS-UCS2-H /DescendantFonts [6 0 R] >>',
  '<< /Length ' + Buffer.byteLength(content) + ' >>\nstream\n' + content + 'endstream',
  '<< /Type /Font /Subtype /CIDFontType0 /BaseFont /MSung-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (CNS1) /Supplement 0 >> /FontDescriptor 8 0 R /DW 1000 >>',
  '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>',
  '<< /Type /FontDescriptor /FontName /MSung-Light /Flags 6 /FontBBox [-160 -249 1015 1071] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 880 /StemV 93 >>',
];
let out = '%PDF-1.4\n';
const offs = [];
objs.forEach((o, i) => { offs.push(Buffer.byteLength(out)); out += (i + 1) + ' 0 obj\n' + o + '\nendobj\n'; });
const xref = Buffer.byteLength(out);
out += 'xref\n0 ' + (objs.length + 1) + '\n0000000000 65535 f \n' + offs.map(o => String(o).padStart(10, '0') + ' 00000 n \n').join('');
out += 'trailer\n<< /Size ' + (objs.length + 1) + ' /Root 1 0 R >>\nstartxref\n' + xref + '\n%%EOF\n';
const file = path.join(__dirname, '../tests/fixtures/legacy-cmap.pdf');
fs.writeFileSync(file, out, 'latin1');
console.log('wrote', file, Buffer.byteLength(out, 'latin1'), 'bytes');

/* Node 測試用：載入與瀏覽器相同的程式碼，PDF 以 pdfjs-dist legacy build 處理。 */
'use strict';
const path = require('path');
const fs = require('fs');
const zlib = require('zlib');

globalThis.self = globalThis;
const ROOT = path.resolve(__dirname, '..');
const MODULES = ['zip', 'textutil', 'phrases', 'citations', 'structure', 'extract', 'matcher', 'report', 'diff', 'rewrite', 'ai', 'docxfix', 'docxwriter', 'apa'];
for (const m of MODULES) {
  const f = path.join(ROOT, 'js', m + '.js');
  if (fs.existsSync(f)) require(f);
}
const T = globalThis.TCC;
T.zip.inflateRawImpl = b => new Uint8Array(zlib.inflateRawSync(Buffer.from(b)));
T.zip.deflateRawImpl = b => new Uint8Array(zlib.deflateRawSync(Buffer.from(b)));

const pdfjs = require('pdfjs-dist/legacy/build/pdf.js');
pdfjs.GlobalWorkerOptions.workerSrc = require.resolve('pdfjs-dist/legacy/build/pdf.worker.js');
T.extract.setPdfjs(pdfjs);
const CMAP_DIR = path.join(ROOT, 'node_modules/pdfjs-dist/cmaps');
class NodeCMapReader {
  constructor() {}
  async fetch({ name }) {
    return { cMapData: new Uint8Array(fs.readFileSync(path.join(CMAP_DIR, name + '.bcmap'))), compressionType: 1 };
  }
}

function fileOf(p) {
  const buf = fs.readFileSync(p);
  return { name: path.basename(p), type: '', arrayBuffer: async () => buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.length) };
}

async function load(p, role) {
  return T.extract.extractFile(fileOf(p), role, { CMapReaderFactory: NodeCMapReader, cMapUrl: CMAP_DIR + '/' });
}

function autoKey(src, draft) {
  const head = src.paragraphs.filter(p => p.kind !== 'reference' && !p.refHeading).slice(0, 12).map(p => p.text).join('\n').slice(0, 3000);
  src.sourceKey = T.citations.keyFromReferences(head, draft.refEntries) || T.citations.keyFromFilename(src.name);
  return src.sourceKey;
}

module.exports = { T, ROOT, load, autoKey, fileOf, NodeCMapReader, CMAP_DIR };

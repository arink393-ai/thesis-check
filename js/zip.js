/* 精簡 ZIP 讀寫（DOCX 用）。讀取支援 stored / deflate；寫出時未修改的項目原封不動沿用原壓縮資料。
 * 解壓用瀏覽器內建 DecompressionStream('deflate-raw')；Node 測試可設定 TCC.zip.inflateRawImpl / deflateRawImpl。 */
(function (root) {
  'use strict';
  const TCC = root.TCC = root.TCC || {};

  const CRC_TABLE = (() => {
    const t = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();

  function crc32(u8) {
    let c = 0xFFFFFFFF;
    for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  async function streamTransform(bytes, Ctor, format) {
    const stream = new Blob([bytes]).stream().pipeThrough(new Ctor(format));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function inflateRaw(bytes) {
    if (zip.inflateRawImpl) return zip.inflateRawImpl(bytes);
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('此瀏覽器不支援解壓縮（DecompressionStream），請改用新版 Chrome、Edge、Safari 或 Firefox。');
    }
    return streamTransform(bytes, DecompressionStream, 'deflate-raw');
  }

  async function deflateRaw(bytes) {
    if (zip.deflateRawImpl) return zip.deflateRawImpl(bytes);
    if (typeof CompressionStream === 'undefined') return null; // 改用 stored
    return streamTransform(bytes, CompressionStream, 'deflate-raw');
  }

  const utf8 = new TextDecoder('utf-8');

  /** 讀取 ZIP 目錄。回傳 { entries: Map(name → entry), names: [依原順序] } */
  function readZip(u8) {
    if (!(u8 instanceof Uint8Array)) u8 = new Uint8Array(u8);
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    // 從尾端找 End of Central Directory
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 22 - 65535); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('不是有效的 ZIP／DOCX 檔案（找不到目錄結構）。');
    const count = dv.getUint16(eocd + 10, true);
    const cdOffset = dv.getUint32(eocd + 16, true);
    const entries = new Map();
    const names = [];
    let p = cdOffset;
    for (let n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('ZIP 目錄損毀。');
      const flags = dv.getUint16(p + 8, true);
      const method = dv.getUint16(p + 10, true);
      const time = dv.getUint16(p + 12, true);
      const date = dv.getUint16(p + 14, true);
      const crc = dv.getUint32(p + 16, true);
      const csize = dv.getUint32(p + 20, true);
      const usize = dv.getUint32(p + 24, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const commentLen = dv.getUint16(p + 32, true);
      const extAttr = dv.getUint32(p + 38, true);
      const localOffset = dv.getUint32(p + 42, true);
      const nameBytes = u8.subarray(p + 46, p + 46 + nameLen);
      const name = (flags & 0x800) ? utf8.decode(nameBytes) : utf8.decode(nameBytes);
      // 資料起點以 local header 的長度為準
      const lNameLen = dv.getUint16(localOffset + 26, true);
      const lExtraLen = dv.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      entries.set(name, {
        name, flags, method, time, date, crc, csize, usize, extAttr,
        raw: u8.subarray(dataStart, dataStart + csize),
      });
      names.push(name);
      p += 46 + nameLen + extraLen + commentLen;
    }
    return { entries, names };
  }

  async function getBytes(z, name) {
    const e = z.entries.get(name);
    if (!e) return null;
    if (e.method === 0) return e.raw.slice();
    if (e.method === 8) return inflateRaw(e.raw);
    throw new Error('不支援的 ZIP 壓縮方式：' + e.method);
  }

  async function getText(z, name) {
    const b = await getBytes(z, name);
    return b ? utf8.decode(b) : null;
  }

  function dosDateTime(d) {
    const time = (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2);
    const date = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    return { time, date };
  }

  /**
   * 依原 ZIP 重新打包：replacements 為 Map(name → Uint8Array|string) 的新內容；additions 同格式（新增項目）。
   * 未變更的項目直接沿用原壓縮資料與 CRC，避免任何位元差異。
   */
  async function rebuildZip(z, replacements, additions) {
    replacements = replacements || new Map();
    additions = additions || new Map();
    const enc = new TextEncoder();
    const now = dosDateTime(new Date());
    const items = [];
    const pushNew = async (name, content, base) => {
      const data = typeof content === 'string' ? enc.encode(content) : content;
      const crc = crc32(data);
      let raw = await deflateRaw(data);
      let method = 8;
      if (!raw || raw.length >= data.length) { raw = data; method = 0; }
      items.push({ name, method, crc, csize: raw.length, usize: data.length, raw,
        time: base ? base.time : now.time, date: base ? base.date : now.date, extAttr: base ? base.extAttr : 0 });
    };
    for (const name of z.names) {
      const e = z.entries.get(name);
      if (replacements.has(name)) await pushNew(name, replacements.get(name), e);
      else items.push({ name, method: e.method, crc: e.crc, csize: e.csize, usize: e.usize, raw: e.raw,
        time: e.time, date: e.date, extAttr: e.extAttr });
    }
    for (const [name, content] of additions) if (!z.entries.has(name)) await pushNew(name, content, null);
    return writeEntries(items);
  }

  /** 由 {name, data} 清單建立新 ZIP（測試文件產生器用）。 */
  async function createZip(files) {
    const enc = new TextEncoder();
    const now = dosDateTime(new Date(2026, 0, 1, 9, 0, 0));
    const items = [];
    for (const f of files) {
      const data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
      const crc = crc32(data);
      let raw = await deflateRaw(data);
      let method = 8;
      if (!raw || raw.length >= data.length) { raw = data; method = 0; }
      items.push({ name: f.name, method, crc, csize: raw.length, usize: data.length, raw, time: now.time, date: now.date, extAttr: 0 });
    }
    return writeEntries(items);
  }

  function writeEntries(items) {
    const enc = new TextEncoder();
    let size = 22;
    const nameBytes = items.map(it => enc.encode(it.name));
    items.forEach((it, i) => { size += 30 + nameBytes[i].length + it.raw.length + 46 + nameBytes[i].length; });
    const out = new Uint8Array(size);
    const dv = new DataView(out.buffer);
    let p = 0;
    const offsets = [];
    items.forEach((it, i) => {
      const nb = nameBytes[i];
      const utf8Flag = /[^\x00-\x7F]/.test(it.name) ? 0x800 : 0;
      offsets.push(p);
      dv.setUint32(p, 0x04034b50, true);
      dv.setUint16(p + 4, 20, true);
      dv.setUint16(p + 6, utf8Flag, true);
      dv.setUint16(p + 8, it.method, true);
      dv.setUint16(p + 10, it.time, true);
      dv.setUint16(p + 12, it.date, true);
      dv.setUint32(p + 14, it.crc, true);
      dv.setUint32(p + 18, it.csize, true);
      dv.setUint32(p + 22, it.usize, true);
      dv.setUint16(p + 26, nb.length, true);
      dv.setUint16(p + 28, 0, true);
      out.set(nb, p + 30);
      out.set(it.raw, p + 30 + nb.length);
      p += 30 + nb.length + it.raw.length;
    });
    const cdStart = p;
    items.forEach((it, i) => {
      const nb = nameBytes[i];
      const utf8Flag = /[^\x00-\x7F]/.test(it.name) ? 0x800 : 0;
      dv.setUint32(p, 0x02014b50, true);
      dv.setUint16(p + 4, 20, true);
      dv.setUint16(p + 6, 20, true);
      dv.setUint16(p + 8, utf8Flag, true);
      dv.setUint16(p + 10, it.method, true);
      dv.setUint16(p + 12, it.time, true);
      dv.setUint16(p + 14, it.date, true);
      dv.setUint32(p + 16, it.crc, true);
      dv.setUint32(p + 20, it.csize, true);
      dv.setUint32(p + 24, it.usize, true);
      dv.setUint16(p + 28, nb.length, true);
      dv.setUint16(p + 30, 0, true);
      dv.setUint16(p + 32, 0, true);
      dv.setUint16(p + 34, 0, true);
      dv.setUint16(p + 36, 0, true);
      dv.setUint32(p + 38, it.extAttr || 0, true);
      dv.setUint32(p + 42, offsets[i], true);
      out.set(nb, p + 46);
      p += 46 + nb.length;
    });
    const cdSize = p - cdStart;
    dv.setUint32(p, 0x06054b50, true);
    dv.setUint16(p + 4, 0, true);
    dv.setUint16(p + 6, 0, true);
    dv.setUint16(p + 8, items.length, true);
    dv.setUint16(p + 10, items.length, true);
    dv.setUint32(p + 12, cdSize, true);
    dv.setUint32(p + 16, cdStart, true);
    dv.setUint16(p + 20, 0, true);
    return out;
  }

  const zip = { crc32, readZip, getBytes, getText, rebuildZip, createZip, inflateRaw, deflateRaw,
    inflateRawImpl: null, deflateRawImpl: null };
  TCC.zip = zip;
  if (typeof module === 'object' && module.exports) module.exports = zip;
})(typeof self !== 'undefined' ? self : globalThis);

/*!
 * 초소형 ZIP 생성기 (무압축 store 방식)
 * 브라우저에서 만든 파일 여러 개를 한 번에 내려받기 위한 최소 구현.
 * 외부 라이브러리 없이, 파일은 서버를 거치지 않는다.
 */
(function (root) {
  'use strict';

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

  function dosDateTime(d) {
    const time = ((d.getHours() & 31) << 11) | ((d.getMinutes() & 63) << 5) | ((d.getSeconds() / 2) & 31);
    const date = (((d.getFullYear() - 1980) & 127) << 9) | (((d.getMonth() + 1) & 15) << 5) | (d.getDate() & 31);
    return { time, date };
  }

  function createZip(files, when) {
    const enc = new TextEncoder();
    const stamp = dosDateTime(when || new Date());
    const entries = files.map((f) => {
      const name = enc.encode(f.name);
      const data = f.data instanceof Uint8Array ? f.data : new Uint8Array(f.data);
      return { name, data, crc: crc32(data) };
    });

    let size = 0;
    entries.forEach((e) => { size += 30 + e.name.length + e.data.length + 46 + e.name.length; });
    size += 22;
    const out = new Uint8Array(size);
    const view = new DataView(out.buffer);
    let p = 0;
    const offsets = [];

    entries.forEach((e) => {
      offsets.push(p);
      view.setUint32(p, 0x04034b50, true); p += 4;
      view.setUint16(p, 20, true); p += 2;
      view.setUint16(p, 0x0800, true); p += 2;   // UTF-8 파일명
      view.setUint16(p, 0, true); p += 2;        // 무압축
      view.setUint16(p, stamp.time, true); p += 2;
      view.setUint16(p, stamp.date, true); p += 2;
      view.setUint32(p, e.crc, true); p += 4;
      view.setUint32(p, e.data.length, true); p += 4;
      view.setUint32(p, e.data.length, true); p += 4;
      view.setUint16(p, e.name.length, true); p += 2;
      view.setUint16(p, 0, true); p += 2;
      out.set(e.name, p); p += e.name.length;
      out.set(e.data, p); p += e.data.length;
    });

    const cdStart = p;
    entries.forEach((e, i) => {
      view.setUint32(p, 0x02014b50, true); p += 4;
      view.setUint16(p, 20, true); p += 2;
      view.setUint16(p, 20, true); p += 2;
      view.setUint16(p, 0x0800, true); p += 2;
      view.setUint16(p, 0, true); p += 2;
      view.setUint16(p, stamp.time, true); p += 2;
      view.setUint16(p, stamp.date, true); p += 2;
      view.setUint32(p, e.crc, true); p += 4;
      view.setUint32(p, e.data.length, true); p += 4;
      view.setUint32(p, e.data.length, true); p += 4;
      view.setUint16(p, e.name.length, true); p += 2;
      view.setUint16(p, 0, true); p += 2;  // extra
      view.setUint16(p, 0, true); p += 2;  // comment
      view.setUint16(p, 0, true); p += 2;  // disk
      view.setUint16(p, 0, true); p += 2;  // internal attr
      view.setUint32(p, 0, true); p += 4;  // external attr
      view.setUint32(p, offsets[i], true); p += 4;
      out.set(e.name, p); p += e.name.length;
    });
    const cdSize = p - cdStart;

    view.setUint32(p, 0x06054b50, true); p += 4;
    view.setUint16(p, 0, true); p += 2;
    view.setUint16(p, 0, true); p += 2;
    view.setUint16(p, entries.length, true); p += 2;
    view.setUint16(p, entries.length, true); p += 2;
    view.setUint32(p, cdSize, true); p += 4;
    view.setUint32(p, cdStart, true); p += 4;
    view.setUint16(p, 0, true); p += 2;

    return out;
  }

  root.MagamZip = { createZip, crc32 };
})(typeof window !== 'undefined' ? window : globalThis);

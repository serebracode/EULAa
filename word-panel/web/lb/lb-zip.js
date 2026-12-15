// License Builder — ZIP reading and writing for DOCX packages.
// Uses the web stream compression APIs (DecompressionStream / CompressionStream, raw deflate),
// which Word's task pane views and Node both provide, so tests run the very same code.
(function (root) {
  'use strict';
  const LB = root.LB;
  const encoder = new TextEncoder(), decoder = new TextDecoder();

  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let value = n;
      for (let k = 0; k < 8; k++) value = value & 1 ? 0xEDB88320 ^ (value >>> 1) : value >>> 1;
      table[n] = value >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let value = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) value = CRC_TABLE[(value ^ bytes[i]) & 0xFF] ^ (value >>> 8);
    return (value ^ 0xFFFFFFFF) >>> 0;
  }

  function through(data, kind, action) {
    const Constructor = kind === 'inflate' ? root.DecompressionStream : root.CompressionStream;
    if (!Constructor) return Promise.reject(new LB.LbError('zip', 'Эта среда не поддерживает упаковку DOCX (CompressionStream).'));
    return new Promise((resolve, reject) => {
      const stream = new Blob([data]).stream().pipeThrough(new Constructor('deflate-raw'));
      const reader = stream.getReader(); const chunks = [];
      const pump = () => reader.read().then(step => {
        if (step.done) return;
        chunks.push(step.value); return pump();
      });
      pump().then(() => {
        const size = chunks.reduce((sum, chunk) => sum + chunk.length, 0);
        const out = new Uint8Array(size); let at = 0;
        for (const chunk of chunks) { out.set(chunk, at); at += chunk.length; }
        resolve(out);
      }, () => reject(new LB.LbError('zip', action === 'pack' ? 'Не удалось упаковать документ.' : 'Не удалось распаковать документ: пакет повреждён.')));
    });
  }

  async function readZip(bytes) {
    const view = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    const u16 = at => view[at] | (view[at + 1] << 8);
    const u32 = at => (view[at] | view[at + 1] << 8 | view[at + 2] << 16 | view[at + 3] << 24) >>> 0;
    let end = -1;
    for (let at = view.length - 22; at >= Math.max(0, view.length - 22 - 65535); at--) if (u32(at) === 0x06054b50) { end = at; break; }
    if (end < 0) throw new LB.LbError('zip', 'Файл не является документом Word (ZIP-пакет не найден).');
    const count = u16(end + 10);
    let at = u32(end + 16);
    if (count === 0xFFFF || at === 0xFFFFFFFF) throw new LB.LbError('zip', 'Пакет слишком велик (ZIP64 не поддерживается).');
    const parts = new Map();
    for (let n = 0; n < count; n++) {
      if (u32(at) !== 0x02014b50) throw new LB.LbError('zip', 'Каталог ZIP-пакета повреждён.');
      const method = u16(at + 10), expected = u32(at + 16), packed = u32(at + 20), size = u32(at + 24);
      const nameLength = u16(at + 28), extraLength = u16(at + 30), commentLength = u16(at + 32), local = u32(at + 42);
      const name = decoder.decode(view.subarray(at + 46, at + 46 + nameLength));
      if (packed === 0xFFFFFFFF || size === 0xFFFFFFFF || local === 0xFFFFFFFF) throw new LB.LbError('zip', 'Пакет слишком велик (ZIP64 не поддерживается).');
      if (u32(local) !== 0x04034b50) throw new LB.LbError('zip', 'Заголовок файла в ZIP-пакете повреждён.');
      const start = local + 30 + u16(local + 26) + u16(local + 28);
      const data = view.subarray(start, start + packed);
      let content;
      if (method === 0) content = data.slice();
      else if (method === 8) content = await through(data, 'inflate', 'unpack');
      else throw new LB.LbError('zip', `Неподдерживаемый метод сжатия ${method} в ${name}.`);
      if (content.length !== size || crc32(content) !== expected) throw new LB.LbError('zip', `Часть ${name} повреждена.`);
      if (!name.endsWith('/')) parts.set(name, content);
      at += 46 + nameLength + extraLength + commentLength;
    }
    return parts;
  }

  async function writeZip(parts) {
    const now = new Date();
    const year = Math.max(1980, now.getFullYear());
    const time = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    const date = ((year - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    const chunks = [], directory = [];
    let offset = 0, count = 0;
    for (const [name, data] of parts) {
      const nameBytes = encoder.encode(name);
      const packed = await through(data, 'pack', 'pack');
      const deflate = packed.length < data.length;
      const body = deflate ? packed : data;
      const checksum = crc32(data);
      const local = new Uint8Array(30 + nameBytes.length); const head = new DataView(local.buffer);
      head.setUint32(0, 0x04034b50, true); head.setUint16(4, 20, true); head.setUint16(6, 0x0800, true); head.setUint16(8, deflate ? 8 : 0, true);
      head.setUint16(10, time, true); head.setUint16(12, date, true); head.setUint32(14, checksum, true);
      head.setUint32(18, body.length, true); head.setUint32(22, data.length, true); head.setUint16(26, nameBytes.length, true);
      local.set(nameBytes, 30);
      const entry = new Uint8Array(46 + nameBytes.length); const center = new DataView(entry.buffer);
      center.setUint32(0, 0x02014b50, true); center.setUint16(4, 20, true); center.setUint16(6, 20, true); center.setUint16(8, 0x0800, true);
      center.setUint16(10, deflate ? 8 : 0, true); center.setUint16(12, time, true); center.setUint16(14, date, true); center.setUint32(16, checksum, true);
      center.setUint32(20, body.length, true); center.setUint32(24, data.length, true); center.setUint16(28, nameBytes.length, true);
      center.setUint32(42, offset, true); entry.set(nameBytes, 46);
      chunks.push(local, body); directory.push(entry);
      offset += local.length + body.length; count++;
    }
    const size = directory.reduce((sum, entry) => sum + entry.length, 0);
    const end = new Uint8Array(22); const tail = new DataView(end.buffer);
    tail.setUint32(0, 0x06054b50, true); tail.setUint16(8, count, true); tail.setUint16(10, count, true);
    tail.setUint32(12, size, true); tail.setUint32(16, offset, true);
    return new Uint8Array(await new Blob([...chunks, ...directory, end]).arrayBuffer());
  }

  Object.assign(LB, { zip: { readZip, writeZip, crc32, encodeText: text => encoder.encode(text), decodeText: bytes => decoder.decode(bytes) } });
})(typeof globalThis !== 'undefined' ? globalThis : this);

// A small zip reader and writer for Office files: stored and deflated entries, no ZIP64, no encryption.
// No Node imports: the caller passes `inflateRaw`, `deflateRaw` and `crc32`, so it runs anywhere.
// The writer is deterministic: entries keep their order, every date is 1980-01-01 and the zip comment
// is dropped, so a scrubbed file carries no timestamp of its own.

export class ZipError extends Error {
  constructor(message) { super(message); this.name = "ZipError"; }
}

const u16 = (b, o) => b[o] | (b[o + 1] << 8);
const u32 = (b, o) => (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
const dec = new TextDecoder();
const enc = new TextEncoder();

export const isZip = (b) => b.length >= 4 && b[0] === 0x50 && b[1] === 0x4b && b[2] === 3 && b[3] === 4;

/** @returns {Map<string, Uint8Array>} entry name -> uncompressed bytes, in the archive's order */
export function readZip(bytes, { inflateRaw }) {
  const b = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let eocd = -1;
  for (let i = b.length - 22; i >= Math.max(0, b.length - 65557); i--) {
    if (u32(b, i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new ZipError("not a zip file (no end of central directory)");
  const count = u16(b, eocd + 10);
  let p = u32(b, eocd + 16);
  if (count === 0xffff || p === 0xffffffff) throw new ZipError("ZIP64 archives are not supported");
  const out = new Map();
  for (let i = 0; i < count; i++) {
    if (u32(b, p) !== 0x02014b50) throw new ZipError("damaged central directory");
    const flags = u16(b, p + 8);
    const method = u16(b, p + 10);
    const compSize = u32(b, p + 20);
    const size = u32(b, p + 24);
    const nameLen = u16(b, p + 28);
    const extraLen = u16(b, p + 30);
    const commentLen = u16(b, p + 32);
    const local = u32(b, p + 42);
    const name = dec.decode(b.subarray(p + 46, p + 46 + nameLen));
    p += 46 + nameLen + extraLen + commentLen;
    if (compSize === 0xffffffff || size === 0xffffffff || local === 0xffffffff) throw new ZipError("ZIP64 archives are not supported");
    if (flags & 1) throw new ZipError("encrypted (password-protected) files are not supported");
    if (name.endsWith("/")) continue;
    if (u32(b, local) !== 0x04034b50) throw new ZipError(`damaged entry ${name}`);
    const start = local + 30 + u16(b, local + 26) + u16(b, local + 28);
    const raw = b.subarray(start, start + compSize);
    let data;
    if (method === 0) data = raw.slice();
    else if (method === 8) data = inflateRaw(raw);
    else throw new ZipError(`unsupported compression method ${method} in ${name}`);
    if (data.length !== size) throw new ZipError(`entry ${name} is damaged`);
    out.set(name, data);
  }
  return out;
}

/** @param {Map<string, Uint8Array>} entries */
export function writeZip(entries, { deflateRaw, crc32 }) {
  const chunks = [];
  const central = [];
  let offset = 0;
  for (const [name, data] of entries) {
    const nameBytes = enc.encode(name);
    const utf8 = /[^\x20-\x7e]/.test(name) ? 0x800 : 0;
    const crc = crc32(data) >>> 0;
    let comp = data.length > 0 ? deflateRaw(data) : data;
    let method = 8;
    if (comp.length >= data.length) { comp = data; method = 0; }
    const head = new Uint8Array(30 + nameBytes.length);
    const h = new DataView(head.buffer);
    h.setUint32(0, 0x04034b50, true);
    h.setUint16(4, 20, true);
    h.setUint16(6, utf8, true);
    h.setUint16(8, method, true);
    h.setUint16(10, 0, true); // time 00:00:00
    h.setUint16(12, 0x21, true); // date 1980-01-01
    h.setUint32(14, crc, true);
    h.setUint32(18, comp.length, true);
    h.setUint32(22, data.length, true);
    h.setUint16(26, nameBytes.length, true);
    head.set(nameBytes, 30);
    const cd = new Uint8Array(46 + nameBytes.length);
    const c = new DataView(cd.buffer);
    c.setUint32(0, 0x02014b50, true);
    c.setUint16(4, 20, true);
    c.setUint16(6, 20, true);
    c.setUint16(8, utf8, true);
    c.setUint16(10, method, true);
    c.setUint16(12, 0, true);
    c.setUint16(14, 0x21, true);
    c.setUint32(16, crc, true);
    c.setUint32(20, comp.length, true);
    c.setUint32(24, data.length, true);
    c.setUint16(28, nameBytes.length, true);
    c.setUint32(42, offset, true);
    cd.set(nameBytes, 46);
    if (offset + head.length + comp.length > 0xfffffffe) throw new ZipError("file too large (ZIP64 is not supported)");
    chunks.push(head, comp);
    central.push(cd);
    offset += head.length + comp.length;
  }
  const cdSize = central.reduce((n, x) => n + x.length, 0);
  const end = new Uint8Array(22);
  const e = new DataView(end.buffer);
  e.setUint32(0, 0x06054b50, true);
  e.setUint16(8, entries.size, true);
  e.setUint16(10, entries.size, true);
  e.setUint32(12, cdSize, true);
  e.setUint32(16, offset, true);
  const all = [...chunks, ...central, end];
  const out = new Uint8Array(all.reduce((n, x) => n + x.length, 0));
  let p = 0;
  for (const x of all) { out.set(x, p); p += x.length; }
  return out;
}

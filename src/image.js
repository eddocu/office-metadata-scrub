// Metadata in pictures: JPEG EXIF, XMP, IPTC and comments; PNG text, EXIF and time chunks.
// Pure functions on bytes, no Node imports.

const latin1 = (b, from, to) => String.fromCharCode(...b.subarray(from, Math.min(to, b.length)));

const TIFF_TAGS = {
  0x010e: "ImageDescription", 0x010f: "Make", 0x0110: "Model", 0x0131: "Software", 0x0132: "DateTime",
  0x013b: "Artist", 0x013c: "HostComputer", 0x8298: "Copyright", 0x9c9b: "XPTitle", 0x9c9c: "XPComment",
  0x9c9d: "XPAuthor", 0x9c9e: "XPKeywords", 0x9c9f: "XPSubject",
};
const EXIF_TAGS = {
  0x9003: "DateTimeOriginal", 0x9004: "DateTimeDigitized", 0x9286: "UserComment", 0xa430: "CameraOwnerName",
  0xa431: "BodySerialNumber", 0xa433: "LensMake", 0xa434: "LensModel", 0xa420: "ImageUniqueID",
};

/** Reads the interesting tags of a TIFF/EXIF block. */
function readExif(b, start, end) {
  const fields = [];
  let orientation = 1;
  if (end - start < 8) return { fields, orientation };
  const le = b[start] === 0x49;
  const u16 = (o) => (o + 2 > end ? 0 : le ? b[o] | (b[o + 1] << 8) : (b[o] << 8) | b[o + 1]);
  const u32 = (o) => (o + 4 > end ? 0 : (le ? b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24) : (b[o] << 24) | (b[o + 1] << 16) | (b[o + 2] << 8) | b[o + 3]) >>> 0);
  const seen = new Set();
  const ifd = (off, names, depth) => {
    const at = start + off;
    if (off < 8 || at + 2 > end || seen.has(off) || depth > 3) return;
    seen.add(off);
    const n = Math.min(u16(at), 512);
    for (let i = 0; i < n; i++) {
      const e = at + 2 + i * 12;
      if (e + 12 > end) break;
      const tag = u16(e);
      const type = u16(e + 2);
      const count = u32(e + 4);
      if (tag === 0x0112) orientation = u16(e + 8) || 1;
      else if (tag === 0x8769) ifd(u32(e + 8), EXIF_TAGS, depth + 1);
      else if (tag === 0x8825) fields.push({ tag: "GPS", value: "location where the picture was taken" });
      else if (names[tag]) {
        const size = count * ([0, 1, 1, 2, 4, 8, 1, 1, 2, 4, 8, 4, 8][type] ?? 1);
        const vo = size <= 4 ? e + 8 : start + u32(e + 8);
        let value = "";
        if (type === 2 || type === 7 || type === 1) {
          const raw = b.subarray(vo, Math.min(vo + size, end));
          value = tag >= 0x9c9b && tag <= 0x9c9f ? new TextDecoder("utf-16le").decode(raw) : latin1(raw, 0, raw.length);
          value = value.replace(/\0+$/, "").replace(/^(ASCII|UNICODE)\0+/, "").trim().slice(0, 80);
        }
        fields.push({ tag: names[tag], value });
      }
    }
  };
  ifd(u32(start + 4), TIFF_TAGS, 0);
  return { fields, orientation };
}

/** JPEG segments before the picture data. */
function jpegSegments(b) {
  if (b.length < 4 || b[0] !== 0xff || b[1] !== 0xd8) return null;
  const segs = [];
  let p = 2;
  while (p + 4 <= b.length && b[p] === 0xff) {
    const marker = b[p + 1];
    if (marker === 0xff) { p++; continue; }
    if (marker === 0xda || marker === 0xd9) return { segs, rest: p };
    if ((marker >= 0xd0 && marker <= 0xd7) || marker === 0x01) { segs.push({ marker, start: p, end: p + 2 }); p += 2; continue; }
    const len = (b[p + 2] << 8) | b[p + 3];
    segs.push({ marker, start: p, end: p + 2 + len });
    p += 2 + len;
  }
  return { segs, rest: p };
}

function jpegKind(b, s) {
  const head = latin1(b, s.start + 4, s.start + 4 + 40);
  if (s.marker === 0xe1 && head.startsWith("Exif\0")) return "exif";
  if (s.marker === 0xe1 && head.startsWith("http://ns.adobe.com/xap/1.0/")) return "xmp";
  if (s.marker === 0xe1 && head.startsWith("http://ns.adobe.com/xmp/extension/")) return "xmp";
  if (s.marker === 0xed) return "iptc";
  if (s.marker === 0xfe) return "comment";
  return null;
}

const PNG_SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
const PNG_META = new Set(["tEXt", "zTXt", "iTXt", "eXIf", "tIME"]);
const isPng = (b) => b.length > 8 && PNG_SIG.every((v, i) => b[i] === v);

function pngChunks(b) {
  const out = [];
  let p = 8;
  while (p + 12 <= b.length) {
    const len = ((b[p] << 24) | (b[p + 1] << 16) | (b[p + 2] << 8) | b[p + 3]) >>> 0;
    const type = latin1(b, p + 4, p + 8);
    out.push({ type, start: p, end: p + 12 + len, data: p + 8 });
    p += 12 + len;
    if (type === "IEND") break;
  }
  return out;
}

/**
 * What metadata a picture carries.
 * @returns {{format: "jpeg"|"png"|null, items: {kind: string, fields?: {tag: string, value: string}[], keyword?: string}[]}}
 */
export function auditImage(b) {
  const j = jpegSegments(b);
  if (j) {
    const items = [];
    for (const s of j.segs) {
      const kind = jpegKind(b, s);
      if (!kind) continue;
      if (kind === "exif") {
        const { fields } = readExif(b, s.start + 10, s.end);
        if (fields.length || s.end - s.start > 40) items.push({ kind, fields }); // an orientation-only EXIF is what scrub keeps
      } else items.push({ kind });
    }
    return { format: "jpeg", items };
  }
  if (isPng(b)) {
    const items = [];
    for (const c of pngChunks(b)) {
      if (!PNG_META.has(c.type)) continue;
      if (c.type === "eXIf") items.push({ kind: "exif", fields: readExif(b, c.data, c.end - 4).fields });
      else if (c.type === "tIME") items.push({ kind: "time" });
      else {
        const kw = latin1(b, c.data, Math.min(c.data + 80, c.end - 4)).split("\0")[0];
        items.push({ kind: kw.startsWith("XML:com.adobe.xmp") ? "xmp" : "text", keyword: kw });
      }
    }
    return { format: "png", items };
  }
  return { format: null, items: [] };
}

/** The picture without its metadata. JPEG keeps a minimal EXIF holding only the orientation when it is not 1. */
export function stripImage(b) {
  const j = jpegSegments(b);
  if (j) {
    let orientation = 1;
    const keep = [];
    for (const s of j.segs) {
      const kind = jpegKind(b, s);
      if (kind === "exif") orientation = readExif(b, s.start + 10, s.end).orientation;
      if (!kind) keep.push(b.subarray(s.start, s.end));
    }
    if (keep.length === j.segs.length) return b;
    if (orientation > 1 && orientation <= 8) {
      const app1 = Uint8Array.from([
        0xff, 0xe1, 0, 34, 0x45, 0x78, 0x69, 0x66, 0, 0, // APP1, length 34, "Exif\0\0"
        0x4d, 0x4d, 0, 0x2a, 0, 0, 0, 8, // big-endian TIFF header, IFD at 8
        0, 1, 0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, // one entry: Orientation, SHORT, 1
        0, 0, 0, 0, // no next IFD
      ]);
      const jfif = keep.length && keep[0][1] === 0xe0 ? 1 : 0;
      keep.splice(jfif, 0, app1);
    }
    const parts = [b.subarray(0, 2), ...keep, b.subarray(j.rest)];
    return concat(parts);
  }
  if (isPng(b)) {
    const chunks = pngChunks(b);
    if (!chunks.some((c) => PNG_META.has(c.type))) return b;
    const last = chunks.at(-1);
    return concat([b.subarray(0, 8), ...chunks.filter((c) => !PNG_META.has(c.type)).map((c) => b.subarray(c.start, c.end)), b.subarray(last ? last.end : 8)]);
  }
  return b;
}

function concat(parts) {
  const out = new Uint8Array(parts.reduce((n, x) => n + x.length, 0));
  let p = 0;
  for (const x of parts) { out.set(x, p); p += x.length; }
  return out;
}

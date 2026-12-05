// Hidden metadata in PDFs: the Info dictionary, XMP metadata (the document's and its objects'), markup
// annotations' authors and dates, page-piece data and earlier saved revisions. Pure functions on bytes; the
// caller passes `inflate` (zlib bytes in, bytes out).

import { PdfFile, PdfError, Dict, Stream, Ref, Name, PdfString, isName, nameOf } from "./pdf-reader.js";

const INFO_CATEGORY = { Author: "author", Creator: "software", Producer: "software", CreationDate: "dates", ModDate: "dates", Title: "document-properties", Subject: "document-properties", Keywords: "document-properties", Trapped: null };
const XMP_FIELDS = {
  "dc:creator": "author", "xmp:CreatorTool": "software", "pdf:Producer": "software", "xmp:CreateDate": "dates",
  "xmp:ModifyDate": "dates", "xmp:MetadataDate": "dates", "xmpMM:DocumentID": "ids", "xmpMM:InstanceID": "ids",
  "xmpMM:OriginalDocumentID": "ids", "photoshop:AuthorsPosition": "author", "xmpRights:Owner": "author",
  "pdf:Keywords": "document-properties", "dc:title": "document-properties", "dc:description": "document-properties",
};
const MARKUP = new Set(["Text", "FreeText", "Line", "Square", "Circle", "Polygon", "PolyLine", "Highlight", "Underline", "Squiggly", "StrikeOut", "Stamp", "Caret", "Ink", "FileAttachment", "Sound", "Redact", "Popup"]);
const DROP_KEYS = new Set(["Metadata", "PieceInfo", "LastModified"]);

const str = (v) => (v instanceof PdfString ? v.text() : v instanceof Name ? v.name : v == null ? "" : String(v));
const dec = new TextDecoder();

/** XMP fields worth reporting, from the packet's text. */
export function xmpFields(xml) {
  const out = [];
  for (const [field, category] of Object.entries(XMP_FIELDS)) {
    const el = new RegExp(`<${field}\\b[^>]*>([\\s\\S]*?)</${field}>`).exec(xml);
    const at = new RegExp(`\\s${field}="([^"]*)"`).exec(xml);
    let value = el ? el[1].replace(/<[^>]+>/g, " ").replace(/\s+/g, " ").trim() : at ? at[1] : "";
    if (value) out.push({ field, category, value: value.replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").slice(0, 200) });
  }
  const history = (xml.match(/<rdf:li\b[^>]*stEvt:action|stEvt:action="/g) ?? []).length;
  if (history) out.push({ field: "xmpMM:History", category: "history", value: `${history} saved steps`, count: history });
  return out;
}

const pdfaOf = (xml) => {
  const part = /pdfaid:part(?:="|>)\s*(\d)/.exec(xml)?.[1];
  const conf = /pdfaid:conformance(?:="|>)\s*([abuABU])/.exec(xml)?.[1];
  return part ? { part, conformance: conf ? conf.toUpperCase() : null } : null;
};

/** Every object the file still lists, as [num, value]. */
function* allObjects(pdf) {
  for (const num of pdf.xref.keys()) {
    const v = pdf.get(new Ref(num, 0));
    if (v != null) yield [num, v];
  }
}

/**
 * @returns {{kind: "pdf", findings: object[], encrypted: boolean, pdfa: {part, conformance}|null}}
 * Findings have the same shape as auditOffice's.
 */
export function auditPdfMetadata(bytes, { inflate }) {
  const pdf = new PdfFile(bytes, { inflate });
  const f = [];
  if (pdf.encrypted) {
    f.push({ category: "encryption", part: "trailer", field: "Encrypt", action: "keep", note: "encrypted: metadata strings cannot be read, and scrub refuses the file; remove the password first" });
    return { kind: "pdf", findings: f, encrypted: true, pdfa: null };
  }
  const info = pdf.get(pdf.trailer.raw("Info"));
  if (info instanceof Dict) {
    for (const key of info.keys()) {
      const value = str(pdf.get(info.raw(key))).trim();
      if (!value) continue;
      const category = key in INFO_CATEGORY ? INFO_CATEGORY[key] ?? "document-properties" : "custom-properties";
      f.push({ category, part: "Info", field: key, value: value.slice(0, 200), action: "remove" });
    }
  }
  let pdfa = null;
  const meta = pdf.get(pdf.catalog.raw("Metadata"));
  if (meta instanceof Stream) {
    const data = pdf.decode(meta);
    const xml = data ? dec.decode(data) : "";
    pdfa = pdfaOf(xml);
    const fields = xmpFields(xml);
    for (const x of fields) f.push({ ...x, part: "XMP", action: "remove" });
    if (!fields.length && !pdfa) f.push({ category: "xmp", part: "XMP", field: "metadata packet", action: "remove" });
    if (pdfa) f.push({ category: "standards", part: "XMP", field: "pdfaid", value: `PDF/A-${pdfa.part}${(pdfa.conformance ?? "").toLowerCase()}`, action: "keep", note: "the PDF/A claim is kept in a minimal packet" });
  }
  const rootNum = pdf.trailer.raw("Root") instanceof Ref ? pdf.trailer.raw("Root").num : -1;
  let objectMeta = 0;
  let pieceInfo = 0;
  const authors = new Set();
  let annotDates = 0;
  for (const [num, v] of allObjects(pdf)) {
    const d = v instanceof Stream ? v.dict : v;
    if (!(d instanceof Dict)) continue;
    if (d.has("Metadata") && num !== rootNum) objectMeta++;
    if (d.has("PieceInfo")) pieceInfo++;
    if (isName(pdf.get(d.raw("Type")), "Annot") || (d.has("Subtype") && d.has("Rect"))) {
      if (!MARKUP.has(nameOf(pdf.get(d.raw("Subtype"))))) continue;
      const t = str(pdf.get(d.raw("T"))).trim();
      if (t && t !== "Author") authors.add(t);
      if (d.has("M") || d.has("CreationDate")) annotDates++;
    }
  }
  if (objectMeta) f.push({ category: "xmp", part: "objects", field: "object metadata", count: objectMeta, action: "remove", note: "XMP on pictures, pages or fonts" });
  if (pieceInfo) f.push({ category: "software", part: "objects", field: "PieceInfo", count: pieceInfo, action: "remove", note: "private data of the program that made the file" });
  if (authors.size) f.push({ category: "author", part: "annotations", field: "comment authors", value: [...authors].join(", "), action: "replace" });
  if (annotDates) f.push({ category: "dates", part: "annotations", field: "comment dates", count: annotDates, action: "remove" });
  if (pdf.revisions > 1) f.push({ category: "revisions", part: "file", field: "earlier revisions", count: pdf.revisions - 1, action: "remove", note: "older saved versions inside the file; they can still hold earlier text and metadata" });
  return { kind: "pdf", findings: f, encrypted: false, pdfa };
}

// ---- writing ----

const enc = new TextEncoder();
const hex = (bytes) => Array.from(bytes, (c) => c.toString(16).padStart(2, "0")).join("");
const nameOut = (n) => "/" + [...enc.encode(n)].map((c) => (c > 0x20 && c < 0x7f && !"#()<>[]{}/%".includes(String.fromCharCode(c)) ? String.fromCharCode(c) : "#" + c.toString(16).padStart(2, "0"))).join("");
const numOut = (n) => (Number.isInteger(n) ? String(n) : String(Number(n.toFixed(6))));

/**
 * A copy of the PDF with the metadata removed, rewritten from the objects the document uses: the Info
 * dictionary, every XMP packet, page-piece data, markup annotations' authors and dates, unused objects and
 * earlier revisions are gone. A PDF/A claim is kept in a minimal XMP packet. Encrypted files are refused.
 */
export function scrubPdf(bytes, { inflate, random = (n) => crypto.getRandomValues(new Uint8Array(n)) }) {
  const pdf = new PdfFile(bytes, { inflate });
  if (pdf.encrypted) throw new PdfError("encrypted", "encrypted PDF: remove the password first, then scrub");
  const catalogRef = pdf.trailer.raw("Root");
  const meta = pdf.get(pdf.catalog.raw("Metadata"));
  const metaData = meta instanceof Stream ? pdf.decode(meta) : null;
  const pdfa = metaData ? pdfaOf(dec.decode(metaData)) : null;

  const numbers = new Map(); // old num -> new num
  const order = [];
  // The catalog is object 1; a kept PDF/A claim's minimal XMP packet is object 2.
  let next = pdfa ? 3 : 2;
  const visit = (ref) => {
    if (!(ref instanceof Ref) || numbers.has(ref.num)) return;
    if (pdf.get(ref) == null) return;
    numbers.set(ref.num, ref === catalogRef ? 1 : next++);
    order.push(ref);
  };
  visit(catalogRef);
  const chunks = [];
  let length = 0;
  const push = (x) => { const b = typeof x === "string" ? latin1Bytes(x) : x; chunks.push(b); length += b.length; };
  push(`%PDF-${pdf.headerVersion}\n%\xe2\xe3\xcf\xd3\n`);
  const offsets = []; // by new object number

  const isMarkup = (d) => d.has("Rect") && MARKUP.has(nameOf(pdf.get(d.raw("Subtype"))));
  const valueOut = (v, depth = 0) => {
    if (depth > 200 || v === null || v === undefined) return "null";
    if (v === true) return "true";
    if (v === false) return "false";
    if (typeof v === "number") return numOut(v);
    if (v instanceof Name) return nameOut(v.name);
    if (v instanceof PdfString) return `<${hex(v.bytes)}>`;
    if (v instanceof Ref) {
      visit(v);
      return numbers.has(v.num) ? `${numbers.get(v.num)} 0 R` : "null";
    }
    if (Array.isArray(v)) return `[${v.map((x) => valueOut(x, depth + 1)).join(" ")}]`;
    if (v instanceof Dict) return dictOut(v, depth, null);
    return "null";
  };
  const dictOut = (d, depth, extra) => {
    const markup = isMarkup(d);
    const parts = [];
    for (const k of d.keys()) {
      if (DROP_KEYS.has(k) || (extra && k in extra)) continue;
      if (markup && (k === "M" || k === "CreationDate")) continue;
      if (markup && k === "T") { parts.push("/T (Author)"); continue; }
      parts.push(`${nameOut(k)} ${valueOut(d.raw(k), depth + 1)}`);
    }
    if (extra) for (const [k, v] of Object.entries(extra)) parts.push(`${nameOut(k)} ${v}`);
    return `<< ${parts.join(" ")} >>`;
  };

  // `order` grows while objects are written: every reference met is queued behind them.
  for (let i = 0; i < order.length; i++) {
    const ref = order[i];
    const v = pdf.get(ref);
    const num = numbers.get(ref.num);
    offsets[num] = length;
    if (v instanceof Stream) {
      const data = v.raw;
      push(`${num} 0 obj\n${dictOut(v.dict, 0, { Length: String(data.length) })}\nstream\n`);
      push(data);
      push("\nendstream\nendobj\n");
    } else if (num === 1 && v instanceof Dict) {
      push(`1 0 obj\n${dictOut(v, 0, pdfa ? { Metadata: "2 0 R" } : null)}\nendobj\n`);
      if (pdfa) {
        const xmp = enc.encode(minimalXmp(pdfa));
        offsets[2] = length;
        push(`2 0 obj\n<< /Type /Metadata /Subtype /XML /Length ${xmp.length} >>\nstream\n`);
        push(xmp);
        push("\nendstream\nendobj\n");
      }
    } else {
      push(`${num} 0 obj\n${valueOut(v)}\nendobj\n`);
    }
  }
  const size = next;
  const xrefAt = length;
  let xref = `xref\n0 ${size}\n0000000000 65535 f \n`;
  for (let n = 1; n < size; n++) xref += `${String(offsets[n]).padStart(10, "0")} 00000 n \n`;
  const id = hex(random(16));
  xref += `trailer\n<< /Size ${size} /Root 1 0 R /ID [<${id}> <${id}>] >>\nstartxref\n${xrefAt}\n%%EOF\n`;
  push(xref);
  const out = new Uint8Array(length);
  let p = 0;
  for (const c of chunks) { out.set(c, p); p += c.length; }
  return out;
}

function minimalXmp({ part, conformance }) {
  return `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/"><pdfaid:part>${part}</pdfaid:part>${conformance ? `<pdfaid:conformance>${conformance}</pdfaid:conformance>` : ""}</rdf:Description>
</rdf:RDF></x:xmpmeta>
<?xpacket end="w"?>`;
}

function latin1Bytes(s) {
  const b = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) b[i] = s.charCodeAt(i) & 255;
  return b;
}

export { PdfError };

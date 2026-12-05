// Builds the test files: a Word, PowerPoint and Excel file full of hidden metadata, a clean one, pictures
// with EXIF and PNG text, and PDFs with Info, XMP, annotation authors and an earlier revision. Plain XML
// and plain PDF, so each fixture can be read in a text editor. `node test/make-fixtures.js` writes them out.
import { deflateRawSync, inflateRawSync, crc32 } from "node:zlib";
import { mkdirSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { writeZip } from "../src/zip.js";
import { PdfWriter } from "./pdf-writer.js";

const zipIo = { deflateRaw: (d) => new Uint8Array(deflateRawSync(d)), inflateRaw: (d) => new Uint8Array(inflateRawSync(d)), crc32 };
const enc = new TextEncoder();
const zip = (files) => Buffer.from(writeZip(new Map(Object.entries(files).map(([k, v]) => [k, typeof v === "string" ? enc.encode(v) : v])), zipIo));

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const core = (extra = "") => `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Quarterly plan</dc:title><dc:creator>Jane Doe</dc:creator><cp:keywords>internal draft</cp:keywords><cp:lastModifiedBy>John Smith</cp:lastModifiedBy><cp:revision>42</cp:revision><cp:lastPrinted>2025-03-01T09:00:00Z</cp:lastPrinted><dcterms:created xsi:type="dcterms:W3CDTF">2025-01-02T03:04:05Z</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2025-02-03T04:05:06Z</dcterms:modified>${extra}</cp:coreProperties>`;
const app = (application) => `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Template>C:\\Users\\jdoe\\AppData\\Roaming\\Microsoft\\Templates\\Acme Letter.dotm</Template><TotalTime>317</TotalTime><Application>${application}</Application><Manager>Mary Major</Manager><Company>Acme Secret Projects Ltd</Company><HyperlinkBase>\\\\fileserver\\legal\\</HyperlinkBase></Properties>`;
const custom = `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="ClientMatter"><vt:lpwstr>ACME-2025-0193</vt:lpwstr></property></Properties>`;
const rootRels = (main) => `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${main}"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>`;
const types = (main, mainType, extra = "") => `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png" ContentType="image/png"/><Override PartName="/${main}" ContentType="${mainType}"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/><Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>${extra}</Types>`;

/** A JPEG whose header carries JFIF, EXIF (camera, owner, GPS, orientation 6), XMP and a comment. */
export function exifJpeg({ orientation = 6 } = {}) {
  const be16 = (n) => [(n >> 8) & 255, n & 255];
  const be32 = (n) => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
  const ascii = (s) => [...Buffer.from(s + "\0", "latin1")];
  // TIFF (big-endian): IFD0 with Make, Model, Orientation, Artist, ExifIFD, GPS; ExifIFD with CameraOwnerName.
  const make = ascii("Canon"), model = ascii("EOS 5D Mark IV"), artist = ascii("Jane Doe"), owner = ascii("Jane's camera");
  const ifd0At = 8, ifd0Count = 6, ifd0Size = 2 + ifd0Count * 12 + 4;
  const exifAt = ifd0At + ifd0Size, exifSize = 2 + 12 + 4;
  const gpsAt = exifAt + exifSize, gpsSize = 2 + 12 + 4;
  let dataAt = gpsAt + gpsSize;
  const blobs = [];
  const place = (bytes) => { const at = dataAt; blobs.push(...bytes); dataAt += bytes.length; return at; };
  const makeAt = place(make), modelAt = place(model), artistAt = place(artist), ownerAt = place(owner);
  const entry = (tag, type, count, value) => [...be16(tag), ...be16(type), ...be32(count), ...value];
  const tiff = [
    0x4d, 0x4d, 0, 42, ...be32(ifd0At),
    ...be16(ifd0Count),
    ...entry(0x010f, 2, make.length, be32(makeAt)),
    ...entry(0x0110, 2, model.length, be32(modelAt)),
    ...entry(0x0112, 3, 1, [...be16(orientation), 0, 0]),
    ...entry(0x013b, 2, artist.length, be32(artistAt)),
    ...entry(0x8769, 4, 1, be32(exifAt)),
    ...entry(0x8825, 4, 1, be32(gpsAt)),
    ...be32(0),
    ...be16(1), ...entry(0xa430, 2, owner.length, be32(ownerAt)), ...be32(0),
    ...be16(1), ...entry(0x0000, 1, 4, [2, 3, 0, 0]), ...be32(0), // GPSVersionID
    ...blobs,
  ];
  const seg = (marker, payload) => [0xff, marker, ...be16(payload.length + 2), ...payload];
  const xmp = [...Buffer.from('http://ns.adobe.com/xap/1.0/\0<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"/></x:xmpmeta>', "latin1")];
  return Buffer.from([
    0xff, 0xd8,
    ...seg(0xe0, [...Buffer.from("JFIF\0", "latin1"), 1, 1, 0, 0, 72, 0, 72, 0, 0]),
    ...seg(0xe1, [...Buffer.from("Exif\0\0", "latin1"), ...tiff]),
    ...seg(0xe1, xmp),
    ...seg(0xfe, [...Buffer.from("taken at 12 Elm Street", "latin1")]),
    ...seg(0xdb, new Array(65).fill(1)), // a quantisation table: kept
    0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0, 0x12, 0x34, 0x56, 0xff, 0xd9, // scan header and data
  ]);
}

/** A PNG with tEXt (Author), iTXt XMP and tIME chunks around a 1x1 picture. */
export function textPng() {
  const chunk = (type, data) => {
    const body = Buffer.concat([Buffer.from(type, "latin1"), Buffer.from(data)]);
    const len = Buffer.alloc(4); len.writeUInt32BE(data.length);
    const crc = Buffer.alloc(4); crc.writeUInt32BE(crc32(body));
    return Buffer.concat([len, body, crc]);
  };
  const ihdr = Buffer.from([0, 0, 0, 1, 0, 0, 0, 1, 8, 0, 0, 0, 0]);
  const idat = deflateRawSync(Buffer.from([0, 128]));
  const zlibIdat = Buffer.concat([Buffer.from([0x78, 0x01]), idat, Buffer.from([0, 0x81, 0, 0x81])]);
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk("IHDR", ihdr),
    chunk("tEXt", Buffer.from("Author\0Jane Doe", "latin1")),
    chunk("iTXt", Buffer.from("XML:com.adobe.xmp\0\0\0\0\0<x:xmpmeta/>", "latin1")),
    chunk("tIME", Buffer.from([7, 233, 1, 2, 3, 4, 5])),
    chunk("IDAT", zlibIdat),
    chunk("IEND", Buffer.alloc(0)),
  ]);
}

export function dirtyDocx() {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  return zip({
    "[Content_Types].xml": types("word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
      '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/><Override PartName="/word/people.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'),
    "_rels/.rels": rootRels("word/document.xml"),
    "docProps/core.xml": core(),
    "docProps/app.xml": app("Microsoft Office Word"),
    "docProps/custom.xml": custom,
    "word/document.xml": `${XML}<w:document ${W}><w:body><w:p w:rsidR="00A1B2C3" w:rsidRDefault="00D4E5F6"><w:r><w:t>Price: </w:t></w:r><w:del w:id="1" w:author="John Smith" w:date="2025-02-01T10:00:00Z"><w:r><w:delText>$900</w:delText></w:r></w:del><w:ins w:id="2" w:author="John Smith" w:date="2025-02-01T10:00:00Z"><w:r><w:t>$1,200</w:t></w:r></w:ins><w:commentRangeStart w:id="0"/><w:r><w:t> per unit.</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p><w:sectPr w:rsidR="00A1B2C3"/></w:body></w:document>`,
    "word/_rels/document.xml.rels": `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/><Relationship Id="rId3" Type="http://schemas.microsoft.com/office/2011/relationships/people" Target="people.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.jpeg"/></Relationships>`,
    "word/comments.xml": `${XML}<w:comments ${W}><w:comment w:id="0" w:author="Jane Doe" w:date="2025-02-02T11:00:00Z" w:initials="JD"><w:p><w:r><w:t>Can we go higher?</w:t></w:r></w:p></w:comment></w:comments>`,
    "word/people.xml": `${XML}<w15:people ${W}><w15:person w15:author="Jane Doe"><w15:presenceInfo w15:providerId="AD" w15:userId="S::jane.doe@acme.example::1b2c3d"/></w15:person></w15:people>`,
    "word/settings.xml": `${XML}<w:settings ${W}><w:attachedTemplate r:id="rId1"/><w:rsids><w:rsidRoot w:val="00A1B2C3"/><w:rsid w:val="00D4E5F6"/></w:rsids><w14:docId w14:val="5A6B7C8D"/><w15:docId w15:val="{11111111-2222-3333-4444-555555555555}"/></w:settings>`,
    "word/_rels/settings.xml.rels": `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/attachedTemplate" Target="file:///C:\\Users\\jdoe\\Templates\\Acme%20Letter.dotm" TargetMode="External"/></Relationships>`,
    "word/media/image1.jpeg": exifJpeg(),
    "docProps/thumbnail.jpeg": exifJpeg({ orientation: 1 }),
  });
}

export function dirtyPptx() {
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"';
  return zip({
    "[Content_Types].xml": types("ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"),
    "_rels/.rels": rootRels("ppt/presentation.xml"),
    "docProps/core.xml": core(),
    "docProps/app.xml": app("Microsoft Office PowerPoint"),
    "docProps/custom.xml": custom,
    "ppt/presentation.xml": `${XML}<p:presentation ${P}/>`,
    "ppt/commentAuthors.xml": `${XML}<p:cmAuthorLst ${P}><p:cmAuthor id="1" name="Jane Doe" initials="JD" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>`,
    "ppt/authors.xml": `${XML}<p188:authorLst ${P}><p188:author id="{AAAA}" name="John Smith" initials="JS" userId="john.smith@acme.example" providerId="AD"/></p188:authorLst>`,
    "ppt/comments/comment1.xml": `${XML}<p:cmLst ${P}><p:cm authorId="1" dt="2025-02-02T11:00:00.000" idx="1"><p:pos x="10" y="10"/><p:text>Too optimistic</p:text></p:cm></p:cmLst>`,
    "ppt/comments/modernComment_1.xml": `${XML}<p188:cmLst ${P}><p188:cm id="{BBBB}" authorId="{AAAA}" created="2025-02-03T12:00:00.000"><p188:txBody/></p188:cm></p188:cmLst>`,
    "ppt/media/image1.png": textPng(),
  });
}

export function dirtyXlsx() {
  const X = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"';
  return zip({
    "[Content_Types].xml": types("xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"),
    "_rels/.rels": rootRels("xl/workbook.xml"),
    "docProps/core.xml": core(),
    "docProps/app.xml": app("Microsoft Excel"),
    "docProps/custom.xml": custom,
    "xl/workbook.xml": `${XML}<workbook ${X} mc:Ignorable="x15ac"><fileVersion appName="xl"/><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x15ac"><x15ac:absPath url="C:\\Users\\jdoe\\Desktop\\Acme deals\\" xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/></mc:Choice></mc:AlternateContent><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></sheets></workbook>`,
    "xl/worksheets/sheet1.xml": `${XML}<worksheet ${X}><sheetData/></worksheet>`,
    "xl/comments1.xml": `${XML}<comments ${X}><authors><author>Jane Doe</author><author>tc={CCCC}</author></authors><commentList/></comments>`,
    "xl/persons/person.xml": `${XML}<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="John Smith" id="{DDDD}" userId="S::john.smith@acme.example::9f" providerId="AD"/></personList>`,
    "xl/threadedComments/threadedComment1.xml": `${XML}<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A1" dT="2025-02-04T13:00:00.00" personId="{DDDD}" id="{EEEE}"><text>Check this</text></threadedComment></ThreadedComments>`,
    "xl/media/image1.jpeg": exifJpeg({ orientation: 1 }),
  });
}

/** A Word file with nothing hidden: no core or app properties beyond the program's name. */
export function cleanDocx() {
  return zip({
    "[Content_Types].xml": types("word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"),
    "_rels/.rels": rootRels("word/document.xml").replace(/<Relationship Id="rId4"[^>]*\/>/, ""),
    "docProps/core.xml": `${XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Plan</dc:title></cp:coreProperties>`,
    "docProps/app.xml": `${XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Eddocu</Application><TotalTime>0</TotalTime></Properties>`,
    "word/document.xml": `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello</w:t></w:r></w:p></w:body></w:document>`,
  });
}

const TEXT = "BT /F1 12 Tf 72 720 Td (Hello) Tj ET";
const XMP_PACKET = (pdfa) => `<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:xmp="http://ns.adobe.com/xap/1.0/" xmlns:pdf="http://ns.adobe.com/pdf/1.3/" xmlns:xmpMM="http://ns.adobe.com/xap/1.0/mm/" xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/" xmp:CreatorTool="Acme Writer 9" xmp:CreateDate="2025-01-02T03:04:05Z" xmpMM:DocumentID="uuid:1234-5678"${pdfa ? ' pdfaid:part="2" pdfaid:conformance="B"' : ""}><dc:creator><rdf:Seq><rdf:li>Jane Doe</rdf:li></rdf:Seq></dc:creator><pdf:Producer>Acme PDF Library 3.1</pdf:Producer></rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>`;

/**
 * A PDF with an Info dict, XMP (with a PDF/A-2b claim when `pdfa`), a sticky note by "John Smith", PieceInfo
 * and picture XMP; then an incremental update that changes the Author, so the old one stays in the file.
 */
export function dirtyPdf({ pdfa = true } = {}) {
  const w = new PdfWriter();
  const catalog = w.reserve();
  const pages = w.reserve();
  const font = w.add("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  const content = w.stream("", TEXT);
  const picMeta = w.stream("/Type /Metadata /Subtype /XML", '<x:xmpmeta xmlns:x="adobe:ns:meta/"><dc:creator>Photographer</dc:creator></x:xmpmeta>');
  const pic = w.stream(`/Type /XObject /Subtype /Image /Width 1 /Height 1 /ColorSpace /DeviceGray /BitsPerComponent 8 /Metadata ${picMeta} 0 R`, "\x80");
  const note = w.add("<< /Type /Annot /Subtype /Text /Rect [72 700 92 720] /T (John Smith) /Contents (Is this final?) /M (D:20250205120000Z) /CreationDate (D:20250205120000Z) >>");
  const field = w.add("<< /Type /Annot /Subtype /Widget /FT /Tx /T (customer_name) /Rect [72 600 272 620] /V (Acme) >>");
  const page = w.add(`<< /Type /Page /Parent ${pages} 0 R /MediaBox [0 0 612 792] /Contents ${content} 0 R /Resources << /Font << /F1 ${font} 0 R >> /XObject << /Im1 ${pic} 0 R >> >> /Annots [${note} 0 R ${field} 0 R] /PieceInfo << /Illustrator << /Private (layers) >> >> /LastModified (D:20250205120000Z) >>`);
  w.set(pages, `<< /Type /Pages /Kids [${page} 0 R] /Count 1 >>`);
  const meta = w.stream("/Type /Metadata /Subtype /XML", XMP_PACKET(pdfa));
  w.set(catalog, `<< /Type /Catalog /Pages ${pages} 0 R /Metadata ${meta} 0 R /AcroForm << /Fields [${field} 0 R] >> >>`);
  const info = w.add("<< /Author (Jane Doe) /Creator (Acme Writer 9) /Producer (Acme PDF Library 3.1) /Title (Quarterly plan) /CreationDate (D:20250102030405Z) /ClientMatter (ACME-2025-0193) >>");
  const first = w.toBuffer(catalog, `/Info ${info} 0 R`).toString("latin1");
  // Incremental update: a new Info object replacing the old one; the old Author is still in the bytes.
  const prevXref = Number(/startxref\n(\d+)/.exec(first)[1]);
  const size = w.objects.length + 1;
  const newInfoNum = size;
  const at = first.length;
  let upd = `${newInfoNum} 0 obj\n<< /Author (J. Doe) /Producer (Acme PDF Library 3.1) /ModDate (D:20250301000000Z) >>\nendobj\n`;
  const xrefAt = at + upd.length;
  upd += `xref\n${newInfoNum} 1\n${String(at).padStart(10, "0")} 00000 n \ntrailer\n<< /Size ${size + 1} /Root ${catalog} 0 R /Info ${newInfoNum} 0 R /Prev ${prevXref} >>\nstartxref\n${xrefAt}\n%%EOF\n`;
  return Buffer.from(first + upd, "latin1");
}

/** An encrypted PDF (the Encrypt dict is all that matters: the tool refuses to scrub it). */
export function encryptedPdf() {
  const w = new PdfWriter();
  const catalog = w.reserve();
  const pages = w.add("<< /Type /Pages /Kids [] /Count 0 >>");
  w.set(catalog, `<< /Type /Catalog /Pages ${pages} 0 R >>`);
  const enc = w.add("<< /Filter /Standard /V 2 /R 3 /Length 128 /P -3392 /O <00> /U <00> >>");
  return w.toBuffer(catalog, `/Encrypt ${enc} 0 R /ID [<00112233445566778899aabbccddeeff> <00112233445566778899aabbccddeeff>]`);
}

export const FIXTURES = {
  "dirty.docx": dirtyDocx,
  "dirty.pptx": dirtyPptx,
  "dirty.xlsx": dirtyXlsx,
  "clean.docx": cleanDocx,
  "dirty-pdfa.pdf": dirtyPdf,
  "dirty.pdf": () => dirtyPdf({ pdfa: false }),
  "encrypted.pdf": encryptedPdf,
  "exif.jpeg": exifJpeg,
  "text.png": textPng,
};

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const dir = fileURLToPath(new URL("fixtures/", import.meta.url));
  mkdirSync(dir, { recursive: true });
  for (const [name, make] of Object.entries(FIXTURES)) writeFileSync(dir + name, make());
  console.log(`wrote ${Object.keys(FIXTURES).length} fixtures to ${dir}`);
}

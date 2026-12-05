import { test } from "node:test";
import assert from "node:assert/strict";
import { auditPdfMetadata, scrubPdf } from "../src/pdf.js";
import { auditImage, stripImage } from "../src/image.js";
import { nodeInflate } from "../src/index.js";
import { dirtyPdf, encryptedPdf, exifJpeg, textPng } from "./make-fixtures.js";

const io = { inflate: nodeInflate };
const field = (r, f) => r.findings.find((x) => x.field === f);
const latin = (b) => Buffer.from(b).toString("latin1");

test("PDF: Info, XMP, object XMP, PieceInfo, comment authors and earlier revisions", () => {
  const r = auditPdfMetadata(dirtyPdf(), io);
  assert.equal(field(r, "Author").value, "J. Doe");
  assert.equal(field(r, "Author").part, "Info");
  assert.equal(field(r, "dc:creator").value, "Jane Doe");
  assert.equal(field(r, "xmp:CreatorTool").value, "Acme Writer 9");
  assert.equal(field(r, "xmpMM:DocumentID").value, "uuid:1234-5678");
  assert.equal(field(r, "object metadata").count, 1);
  assert.equal(field(r, "PieceInfo").count, 1);
  assert.equal(field(r, "comment authors").value, "John Smith");
  assert.equal(field(r, "earlier revisions").count, 1);
  assert.deepEqual(r.pdfa, { part: "2", conformance: "B" });
});

test("PDF: scrub rewrites the file without any of it, form fields and the PDF/A claim kept", () => {
  const input = dirtyPdf();
  assert.match(latin(input), /Jane Doe/);
  const out = scrubPdf(input, io);
  const text = latin(out);
  for (const leak of ["Jane Doe", "J. Doe", "John Smith", "Acme Writer", "Acme PDF", "uuid:1234", "Illustrator", "Photographer", "ACME-2025", "D:2025"]) assert.ok(!text.includes(leak), leak);
  assert.equal(text.match(/%%EOF/g).length, 1, "one revision");
  assert.match(text, /\/T \(Author\)/);
  assert.match(text, /\/T <637573746f6d65725f6e616d65>/, "the form field keeps its name");
  const after = auditPdfMetadata(out, io);
  assert.deepEqual(after.findings.filter((x) => x.action !== "keep"), []);
  assert.deepEqual(after.pdfa, { part: "2", conformance: "B" });
  const plain = scrubPdf(dirtyPdf({ pdfa: false }), io);
  assert.doesNotMatch(latin(plain), /Metadata/);
  assert.notDeepEqual(scrubPdf(input, io).subarray(-120), out.subarray(-120), "a new random /ID each time");
});

test("PDF: encrypted files are reported and refused", () => {
  assert.equal(auditPdfMetadata(encryptedPdf(), io).encrypted, true);
  assert.throws(() => scrubPdf(encryptedPdf(), io), /encrypted/);
});

test("JPEG: EXIF fields are read; strip keeps the picture and only the orientation", () => {
  const jpeg = exifJpeg();
  const a = auditImage(jpeg);
  assert.equal(a.format, "jpeg");
  assert.deepEqual(a.items.map((i) => i.kind), ["exif", "xmp", "comment"]);
  assert.deepEqual(a.items[0].fields.map((f) => f.tag), ["Make", "Model", "Artist", "CameraOwnerName", "GPS"]);
  const s = stripImage(jpeg);
  assert.deepEqual(auditImage(s).items, []);
  assert.ok(!latin(s).includes("Canon") && !latin(s).includes("Elm Street"));
  assert.deepEqual([...s.subarray(-15)], [...jpeg.subarray(-15)], "picture data unchanged");
  assert.ok(latin(s).includes("JFIF") && latin(s).includes("Exif"), "JFIF kept, orientation-only EXIF added");
  assert.equal(s.indexOf(0xe1) > s.indexOf(0xe0), true);
  const upright = stripImage(exifJpeg({ orientation: 1 }));
  assert.ok(!latin(upright).includes("Exif"));
});

test("PNG: text, XMP and time chunks are removed, the picture stays", () => {
  const png = textPng();
  assert.deepEqual(auditImage(png).items.map((i) => i.keyword ?? i.kind), ["Author", "XML:com.adobe.xmp", "time"]);
  const s = stripImage(png);
  assert.deepEqual(auditImage(s).items, []);
  assert.ok(latin(s).includes("IHDR") && latin(s).includes("IDAT") && latin(s).includes("IEND"));
  assert.equal(stripImage(s), s, "nothing to strip: the same bytes");
});

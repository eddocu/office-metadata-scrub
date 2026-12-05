import { test } from "node:test";
import assert from "node:assert/strict";
import { inflateRawSync, deflateRawSync, crc32 } from "node:zlib";
import { readZip, writeZip } from "../src/zip.js";
import { auditOffice, scrubOffice } from "../src/office.js";
import { audit, scrub } from "../src/index.js";
import { dirtyDocx, dirtyPptx, dirtyXlsx, cleanDocx } from "./make-fixtures.js";

const io = { inflateRaw: (d) => new Uint8Array(inflateRawSync(d)), deflateRaw: (d) => new Uint8Array(deflateRawSync(d)), crc32 };
const parts = (bytes) => readZip(bytes, io);
const xml = (entries, name) => new TextDecoder().decode(entries.get(name));
const find = (r, field) => r.findings.filter((x) => x.field === field);
const removable = (r, rsid = false) => r.findings.filter((x) => x.action === "remove" || x.action === "replace" || (rsid && x.action === "rsid"));
const allText = (entries) => [...entries.values()].map((b) => Buffer.from(b).toString("latin1")).join("\n");

test("zip: round trip keeps every entry, with fixed dates and no comment", () => {
  const entries = new Map([["a.xml", new TextEncoder().encode("<a/>".repeat(100))], ["b.bin", new Uint8Array([1, 2, 3])], ["ü/name.xml", new Uint8Array(0)]]);
  const z = writeZip(entries, io);
  assert.deepEqual([...readZip(z, io)].map(([k, v]) => [k, [...v]]), [...entries].map(([k, v]) => [k, [...v]]));
  assert.deepEqual(writeZip(entries, io), z, "deterministic");
  assert.throws(() => readZip(new Uint8Array(30), io), /not a zip/);
});

test("Word: every kind of hidden metadata is found", () => {
  const r = auditOffice(parts(dirtyDocx()));
  assert.equal(r.kind, "docx");
  assert.equal(find(r, "creator")[0].value, "Jane Doe");
  assert.equal(find(r, "lastModifiedBy")[0].value, "John Smith");
  assert.equal(find(r, "revision")[0].value, "42");
  assert.equal(find(r, "Company")[0].value, "Acme Secret Projects Ltd");
  assert.match(find(r, "Template")[0].value, /Acme Letter\.dotm/);
  assert.equal(find(r, "ClientMatter")[0].value, "ACME-2025-0193");
  assert.match(find(r, "attachedTemplate")[0].value, /^file:\/\/\/C:/);
  const authors = find(r, "comment and change authors").map((x) => `${x.part}=${x.value}`).sort();
  assert.deepEqual(authors, ["word/comments.xml=Jane Doe", "word/document.xml=John Smith", "word/people.xml=Jane Doe"]);
  assert.equal(find(r, "presenceInfo")[0].count, 1);
  assert.equal(find(r, "tracked changes")[0].count, 2);
  assert.equal(find(r, "rsid")[0].count, 3);
  assert.equal(find(r, "docId").length, 2);
  const exif = r.findings.find((x) => x.part === "word/media/image1.jpeg" && x.field === "exif");
  assert.match(exif.value, /Make: Canon/);
  assert.match(exif.value, /GPS/);
  assert.equal(find(r, "thumbnail")[0].action, "keep");
  assert.equal(find(r, "title")[0].action, "keep");
});

test("Word: scrub removes it, keeps content, and only removes rsids when asked", () => {
  const before = parts(dirtyDocx());
  const out = scrubOffice(before);
  const text = allText(out);
  for (const leak of ["Jane Doe", "John Smith", "Acme Secret", "jdoe", "ACME-2025", "Mary Major", "jane.doe@", "2025-02-01T10", "Canon"]) assert.ok(!text.includes(leak), leak);
  assert.ok(!out.has("docProps/custom.xml"));
  assert.doesNotMatch(xml(out, "_rels/.rels"), /custom\.xml/);
  assert.doesNotMatch(xml(out, "[Content_Types].xml"), /custom\.xml/);
  assert.doesNotMatch(xml(out, "word/settings.xml"), /attachedTemplate/);
  assert.match(xml(out, "word/document.xml"), /<w:del w:id="1" w:author="Author">/);
  assert.match(xml(out, "word/document.xml"), /\$1,200/);
  assert.match(xml(out, "word/comments.xml"), /w:author="Author"[^>]*w:initials="A"/);
  assert.match(xml(out, "word/comments.xml"), /Can we go higher\?/);
  assert.match(xml(out, "docProps/core.xml"), /<dc:title>Quarterly plan<\/dc:title>/);
  assert.match(xml(out, "word/document.xml"), /w:rsidR=/);
  const after = auditOffice(out);
  assert.deepEqual(removable(after), []);
  assert.equal(removable(after, true).length, 3);
  const withRsid = scrubOffice(before, { rsid: true });
  assert.doesNotMatch(xml(withRsid, "word/document.xml"), /rsid/);
  assert.doesNotMatch(xml(withRsid, "word/settings.xml"), /rsids|docId/);
  assert.deepEqual(removable(auditOffice(withRsid), true), []);
  assert.equal(before.get("word/document.xml").length > 0, true, "the input map is not changed");
  assert.match(xml(before, "docProps/core.xml"), /Jane Doe/);
});

test("PowerPoint: comment authors, account ids, dates and PNG text", () => {
  const entries = parts(dirtyPptx());
  const r = auditOffice(entries);
  assert.equal(r.kind, "pptx");
  assert.deepEqual(find(r, "comment and change authors").map((x) => x.value).sort(), ["Jane Doe", "John Smith"]);
  assert.equal(find(r, "userId")[0].value, "john.smith@acme.example");
  assert.equal(find(r, "comment dates")[0].count, 2);
  assert.deepEqual(r.findings.filter((x) => x.category === "picture-metadata").map((x) => x.field), ["text", "xmp", "time"]);
  const out = scrubOffice(entries);
  assert.match(xml(out, "ppt/authors.xml"), /name="Author" initials="A" userId="Author" providerId="None"/);
  assert.match(xml(out, "ppt/comments/comment1.xml"), /dt="2000-01-01T00:00:00Z"/);
  assert.match(xml(out, "ppt/comments/comment1.xml"), /Too optimistic/);
  assert.deepEqual(removable(auditOffice(out)), []);
});

test("Excel: saved-in folder, comment authors (threaded links kept) and persons", () => {
  const entries = parts(dirtyXlsx());
  const r = auditOffice(entries);
  assert.equal(r.kind, "xlsx");
  assert.equal(find(r, "absPath")[0].value, "C:\\Users\\jdoe\\Desktop\\Acme deals\\");
  assert.deepEqual(find(r, "comment and change authors").map((x) => x.value).sort(), ["Jane Doe", "John Smith"]);
  const out = scrubOffice(entries);
  const wb = xml(out, "xl/workbook.xml");
  assert.doesNotMatch(wb, /absPath|AlternateContent/);
  assert.match(wb, /<sheets>/);
  assert.match(xml(out, "xl/comments1.xml"), /<author>Author<\/author><author>tc=\{CCCC\}<\/author>/);
  assert.match(xml(out, "xl/persons/person.xml"), /displayName="Author" id="\{DDDD\}" userId="Author" providerId="None"/);
  assert.deepEqual(removable(auditOffice(out)), []);
});

test("a clean file has nothing to remove and is not a different file after scrub", async () => {
  const r = await audit(cleanDocx());
  assert.deepEqual(removable(r), []);
  const again = await scrub(cleanDocx());
  assert.deepEqual([...parts(again).keys()], [...parts(cleanDocx()).keys()]);
});

test("not an Office file", () => {
  assert.throws(() => auditOffice(new Map([["x.txt", new Uint8Array(1)]])), /not a Word/);
});

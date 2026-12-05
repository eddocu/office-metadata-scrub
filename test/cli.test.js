import { test } from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync, readFileSync, existsSync, mkdirSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { dirtyDocx, dirtyXlsx, cleanDocx, dirtyPdf, encryptedPdf } from "./make-fixtures.js";

const BIN = fileURLToPath(new URL("../bin/office-metadata-scrub.js", import.meta.url));
const run = (args, input) => spawnSync(process.execPath, [BIN, ...args], { encoding: "utf8", input });
const dir = mkdtempSync(path.join(tmpdir(), "oms-"));
const p = (n) => path.join(dir, n);
writeFileSync(p("dirty.docx"), dirtyDocx());
writeFileSync(p("clean.docx"), cleanDocx());
writeFileSync(p("dirty.pdf"), dirtyPdf());
writeFileSync(p("locked.pdf"), encryptedPdf());
writeFileSync(p("notes.txt"), "hello");
mkdirSync(p("folder/sub"), { recursive: true });
writeFileSync(p("folder/sub/book.xlsx"), dirtyXlsx());

test("audit: exit 1 when metadata is found, 0 when clean", () => {
  const r = run(["audit", p("dirty.docx")]);
  assert.equal(r.status, 1);
  assert.match(r.stdout, /dirty\.docx: \d+ to remove \(docx\)/);
  assert.match(r.stdout, /Company: Acme Secret Projects Ltd/);
  assert.equal(run(["audit", p("clean.docx")]).status, 0);
  assert.equal(run(["audit", p("folder")]).status, 1, "folders are searched");
});

test("audit: errors exit 2, encrypted PDFs included; stdin works", () => {
  assert.equal(run(["audit", p("notes.txt")]).status, 2);
  const locked = run(["audit", p("locked.pdf")]);
  assert.equal(locked.status, 2);
  assert.match(locked.stdout, /encrypted PDF/);
  assert.equal(run(["audit", p("notes.txt"), p("dirty.pdf")]).status, 1);
  assert.equal(run(["audit", "-"], readFileSync(p("clean.docx"))).status, 0);
});

test("audit --json and --rsid", () => {
  const r = JSON.parse(run(["audit", "--json", p("dirty.docx"), p("clean.docx")]).stdout);
  assert.equal(r.tool, "office-metadata-scrub");
  assert.deepEqual(r.summary, { files: 2, withMetadata: 1, clean: 1, errors: 0 });
  assert.ok(r.files[0].findings.some((x) => x.field === "creator" && x.value === "Jane Doe"));
});

test("scrub: never in place without --in-place; writes a clean copy", () => {
  assert.equal(run(["scrub", p("dirty.docx")]).status, 2);
  assert.equal(run(["scrub", "--out", p("dirty.docx"), p("dirty.docx")]).status, 2);
  const before = readFileSync(p("dirty.docx"));
  const r = run(["scrub", "--out", p("clean-copy.docx"), p("dirty.docx")]);
  assert.equal(r.status, 0, r.stderr + r.stdout);
  assert.deepEqual(readFileSync(p("dirty.docx")), before, "input untouched");
  assert.equal(run(["audit", p("clean-copy.docx")]).status, 0);
  assert.equal(run(["audit", "--rsid", p("clean-copy.docx")]).status, 1, "rsids stay without --rsid");
  run(["scrub", "--rsid", "--out", p("clean-copy.docx"), p("dirty.docx")]);
  assert.equal(run(["audit", "--rsid", p("clean-copy.docx")]).status, 0);
});

test("scrub: several files into a folder, PDFs too; encrypted refused", () => {
  const r = run(["scrub", "--json", "--out", p("out"), p("dirty.docx"), p("dirty.pdf"), p("folder")]);
  assert.equal(r.status, 0, r.stdout);
  const j = JSON.parse(r.stdout);
  assert.deepEqual(j.summary, { files: 3, cleaned: 3, errors: 0 });
  for (const n of ["dirty.docx", "dirty.pdf", "book.xlsx"]) assert.ok(existsSync(p(`out/${n}`)), n);
  assert.equal(run(["audit", p("out")]).status, 0);
  assert.equal(run(["scrub", "--out", p("out2"), p("locked.pdf")]).status, 2);
});

test("scrub --in-place", () => {
  writeFileSync(p("inplace.pdf"), dirtyPdf());
  assert.equal(run(["scrub", "--in-place", p("inplace.pdf")]).status, 0);
  assert.equal(run(["audit", p("inplace.pdf")]).status, 0);
  assert.ok(!readFileSync(p("inplace.pdf"), "latin1").includes("Jane Doe"));
});

test("bad usage exits 2", () => {
  assert.equal(run([]).status, 2);
  assert.equal(run(["clean", p("dirty.docx")]).status, 2);
  assert.equal(run(["audit"]).status, 2);
  assert.equal(run(["scrub", "--in-place", "--out", "x", p("dirty.docx")]).status, 2);
});

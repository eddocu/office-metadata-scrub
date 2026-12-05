#!/usr/bin/env node
import { readdir, stat, writeFile, mkdir, rename } from "node:fs/promises";
import path from "node:path";
import { audit, scrub } from "../src/index.js";

const VERSION = "0.1.0";
const EXT = /\.(docx|docm|dotx|dotm|pptx|pptm|potx|potm|xlsx|xlsm|xltx|xltm|pdf)$/i;
const HELP = `office-metadata-scrub ${VERSION}
Find and remove hidden metadata in Word, PowerPoint, Excel and PDF files: authors, company,
template paths, dates, revision counts, custom properties, comment authors, account ids,
picture EXIF (GPS, camera) and PDF Info/XMP.

Usage:
  office-metadata-scrub audit [options] <file | directory | ->...
  office-metadata-scrub scrub [options] (--out <file|dir> | --in-place) <file | directory>...

Options:
  --out <path>     Where clean copies go: a file (one input) or a directory
  --in-place       Overwrite the inputs (scrub only)
  --rsid           Word: also remove editing-session ids (rsid) and document ids
  --json           Print one JSON report on stdout
  -q, --quiet      audit: print only files with something to remove, or errors
  -h, --help       Show this help
  -v, --version    Print the version

Exit codes:
  audit  0 nothing to remove   1 metadata found in a file   2 a file could not be read (or bad usage)
  scrub  0 every file cleaned  2 a file could not be cleaned (or bad usage)
`;

function parseArgs(argv) {
  const o = { cmd: argv[0], files: [], out: null, inPlace: false, rsid: false, json: false, quiet: false };
  for (let i = 1; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--out") o.out = argv[++i] ?? null;
    else if (a === "--in-place") o.inPlace = true;
    else if (a === "--rsid") o.rsid = true;
    else if (a === "--json") o.json = true;
    else if (a === "-q" || a === "--quiet") o.quiet = true;
    else if (a === "-" || !a.startsWith("-")) o.files.push(a);
    else throw new Error(`unknown option ${a}`);
  }
  return o;
}

async function expand(inputs) {
  const out = [];
  for (const p of inputs) {
    if (p === "-") { out.push(p); continue; }
    let s;
    try { s = await stat(p); } catch { out.push(p); continue; }
    if (s.isDirectory()) {
      for (const e of await readdir(p, { recursive: true, withFileTypes: true })) {
        if (e.isFile() && EXT.test(e.name) && !e.name.startsWith("~$")) out.push(path.join(e.parentPath ?? e.path, e.name));
      }
    } else out.push(p);
  }
  return out;
}

const readStdin = async () => {
  const chunks = [];
  for await (const c of process.stdin) chunks.push(c);
  return Buffer.concat(chunks);
};
const errText = (e) => (e?.code === "ENOENT" ? "no such file or directory" : e?.message ?? String(e));
const removable = (findings, rsid) => findings.filter((x) => x.action === "remove" || x.action === "replace" || (rsid && x.action === "rsid"));

function line(x) {
  const what = x.value ? `${x.field}: ${x.value}` : x.count ? `${x.field}: ${x.count}` : x.field;
  const tag = { remove: "remove ", replace: "replace", rsid: "--rsid ", keep: "kept   " }[x.action];
  return `  ${tag}  ${x.category.padEnd(19)} ${what}${x.note ? ` (${x.note})` : ""}  [${x.part}]`;
}

async function main() {
  const argv = process.argv.slice(2);
  if (argv[0] === "-h" || argv[0] === "--help") { process.stdout.write(HELP); return 0; }
  if (argv[0] === "-v" || argv[0] === "--version") { process.stdout.write(VERSION + "\n"); return 0; }
  let o;
  try {
    o = parseArgs(argv);
    if (o.cmd !== "audit" && o.cmd !== "scrub") throw new Error("the first argument is audit or scrub");
    if (!o.files.length) throw new Error("no files given");
    if (o.cmd === "scrub") {
      if (!o.out && !o.inPlace) throw new Error("scrub needs --out <file|dir> or --in-place; it never overwrites a file otherwise");
      if (o.out && o.inPlace) throw new Error("--out and --in-place cannot be used together");
      if (o.files.includes("-")) throw new Error("scrub reads files, not stdin");
    }
  } catch (e) {
    process.stderr.write(`office-metadata-scrub: ${e.message}\n\n${HELP}`);
    return 2;
  }
  const files = await expand(o.files);
  const results = [];
  if (o.cmd === "audit") {
    for (const file of files) {
      try {
        const r = await audit(file === "-" ? await readStdin() : file);
        const toRemove = removable(r.findings, o.rsid);
        results.push({ file, ok: true, kind: r.kind, clean: toRemove.length === 0, findings: r.findings, error: null });
      } catch (e) {
        results.push({ file, ok: false, kind: null, clean: null, findings: [], error: errText(e) });
      }
    }
  } else {
    let outIsDir = false;
    if (o.out) {
      const s = await stat(o.out).catch(() => null);
      outIsDir = s?.isDirectory() || files.length > 1 || o.out.endsWith(path.sep);
      if (outIsDir) await mkdir(o.out, { recursive: true });
    }
    for (const file of files) {
      try {
        const before = await audit(file);
        const clean = await scrub(file, { rsid: o.rsid });
        const target = o.inPlace ? file : outIsDir ? path.join(o.out, path.basename(file)) : o.out;
        if (path.resolve(target) === path.resolve(file) && !o.inPlace) throw new Error("--out is the input itself; use --in-place to overwrite it");
        if (o.inPlace) {
          const tmp = `${file}.scrub-${process.pid}.tmp`;
          await writeFile(tmp, clean);
          await rename(tmp, file);
        } else await writeFile(target, clean);
        const after = await audit(clean);
        results.push({ file, ok: true, kind: before.kind, out: target, removed: removable(before.findings, o.rsid), remaining: after.findings, error: null });
      } catch (e) {
        results.push({ file, ok: false, kind: null, out: null, removed: [], remaining: [], error: errText(e) });
      }
    }
  }
  const errors = results.filter((r) => !r.ok).length;
  if (o.json) {
    const summary = o.cmd === "audit"
      ? { files: results.length, withMetadata: results.filter((r) => r.ok && !r.clean).length, clean: results.filter((r) => r.clean).length, errors }
      : { files: results.length, cleaned: results.length - errors, errors };
    process.stdout.write(JSON.stringify({ tool: "office-metadata-scrub", version: VERSION, command: o.cmd, rsid: o.rsid, files: results, summary }, null, 2) + "\n");
  } else {
    for (const r of results) {
      if (!r.ok) { process.stdout.write(`${r.file}: error: ${r.error}\n`); continue; }
      if (o.cmd === "audit") {
        const n = removable(r.findings, o.rsid).length;
        if (o.quiet && n === 0) continue;
        process.stdout.write(`${r.file}: ${n ? `${n} to remove` : "nothing to remove"} (${r.kind})\n`);
        for (const x of r.findings) process.stdout.write(line(x) + "\n");
      } else {
        process.stdout.write(`${r.file} -> ${r.out}: removed ${r.removed.length}\n`);
        for (const x of r.remaining) process.stdout.write(line(x) + "\n");
      }
    }
  }
  if (errors) return o.cmd === "audit" && results.some((r) => r.ok && !r.clean) ? 1 : 2;
  if (o.cmd === "audit") return results.some((r) => !r.clean) ? 1 : 0;
  return 0;
}

process.stdout.on("error", (e) => { if (e.code === "EPIPE") process.exit(process.exitCode ?? 0); else throw e; });
process.exitCode = await main();

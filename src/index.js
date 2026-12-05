// Node entry: reads files, wires zlib into the pure cores, writes clean copies.
import { readFile } from "node:fs/promises";
import { inflateSync, inflateRawSync, deflateRawSync, crc32, constants } from "node:zlib";
import { readZip, writeZip, isZip } from "./zip.js";
import { auditOffice, scrubOffice } from "./office.js";
import { auditPdfMetadata, scrubPdf } from "./pdf.js";

export const nodeInflate = (data) => {
  try {
    return new Uint8Array(inflateSync(data, { finishFlush: constants.Z_SYNC_FLUSH }));
  } catch {
    try { return new Uint8Array(inflateRawSync(data, { finishFlush: constants.Z_SYNC_FLUSH })); } catch { return new Uint8Array(0); }
  }
};
const zipIo = {
  inflateRaw: (d) => new Uint8Array(inflateRawSync(d)),
  deflateRaw: (d) => new Uint8Array(deflateRawSync(d, { level: 9 })),
  crc32: (d) => crc32(d),
};

const isPdf = (b) => b.length >= 5 && String.fromCharCode(...b.subarray(0, Math.min(1024, b.length))).includes("%PDF-");
const load = async (input) => (typeof input === "string" ? new Uint8Array(await readFile(input)) : new Uint8Array(input));

export class UnsupportedError extends Error {}

/** @returns {Promise<{kind: "docx"|"pptx"|"xlsx"|"pdf", findings: object[]}>} */
export async function audit(input) {
  const bytes = await load(input);
  if (isZip(bytes)) return auditOffice(readZip(bytes, zipIo));
  if (isPdf(bytes)) {
    const { kind, findings, encrypted } = auditPdfMetadata(bytes, { inflate: nodeInflate });
    if (encrypted) throw new UnsupportedError("encrypted PDF: its metadata cannot be read; remove the password first");
    return { kind, findings };
  }
  throw new UnsupportedError("not a Word, PowerPoint, Excel or PDF file");
}

/** @returns {Promise<Uint8Array>} the clean copy's bytes */
export async function scrub(input, { rsid = false } = {}) {
  const bytes = await load(input);
  if (isZip(bytes)) {
    const entries = readZip(bytes, zipIo);
    const clean = scrubOffice(entries, { rsid });
    // [Content_Types].xml first, as Office writes it.
    const ordered = new Map([...clean].sort(([a], [b]) => (a === "[Content_Types].xml" ? -1 : b === "[Content_Types].xml" ? 1 : 0)));
    return writeZip(ordered, zipIo);
  }
  if (isPdf(bytes)) return scrubPdf(bytes, { inflate: nodeInflate });
  throw new UnsupportedError("not a Word, PowerPoint, Excel or PDF file");
}

export { auditOffice, scrubOffice, auditPdfMetadata, scrubPdf, readZip, writeZip };

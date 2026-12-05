// Hidden metadata in Word, PowerPoint and Excel files (.docx, .pptx, .xlsx and their macro/template kinds).
// Pure functions on the package's parts (`Map<name, bytes>`): no zip, no Node imports, so the same code runs
// in a browser. The XML is edited in place with narrow patterns, never re-serialised, so everything this tool
// does not touch stays byte for byte as it was.

import { auditImage, stripImage } from "./image.js";

const dec = new TextDecoder();
const enc = new TextEncoder();
const text = (entries, name) => (entries.has(name) ? dec.decode(entries.get(name)) : null);
const unxml = (s) => s.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");

export const AUTHOR = "Author";
export const INITIALS = "A";
/** What comment dates are set to where the format requires one. */
export const NEUTRAL_DATE = "2000-01-01T00:00:00Z";

/** "docx" | "pptx" | "xlsx" | null */
export function officeKind(entries) {
  if (entries.has("word/document.xml")) return "docx";
  if (entries.has("ppt/presentation.xml")) return "pptx";
  if (entries.has("xl/workbook.xml")) return "xlsx";
  return null;
}

// Core properties: removed, or kept because they are a visible part of the document.
const CORE_REMOVE = ["creator", "lastModifiedBy", "revision", "created", "modified", "lastPrinted", "keywords", "description", "category", "contentStatus", "identifier", "version"];
const CORE_KEEP = ["title", "subject"];
const CORE_CATEGORY = { creator: "author", lastModifiedBy: "author", created: "dates", modified: "dates", lastPrinted: "dates", revision: "revision" };
const APP_REMOVE = ["Company", "Manager", "Template", "TotalTime", "HyperlinkBase"];
const APP_CATEGORY = { Company: "organisation", Manager: "organisation", Template: "template", TotalTime: "editing-time", HyperlinkBase: "file-path" };

const elementRe = (local) => new RegExp(`<(\\w+:)?${local}\\b[^>]*?(?:/>|>([\\s\\S]*?)</\\1?${local}>)`, "g");

const xmlParts = (entries, prefix) => [...entries.keys()].filter((n) => n.startsWith(prefix) && /\.(xml|rels)$/.test(n));
const isMedia = (n) => /^(word|ppt|xl)\/media\//.test(n) || /^docProps\/thumbnail\./.test(n);

/**
 * Every piece of hidden metadata found.
 * @param {Map<string, Uint8Array>} entries
 * @returns {{kind: string, findings: Finding[]}}
 * Finding: {category, part, field, value?, count?, action: "remove"|"replace"|"rsid"|"keep", note?}
 *   action says what `scrub` does: "rsid" only with the rsid option, "keep" never.
 */
export function auditOffice(entries) {
  const kind = officeKind(entries);
  if (!kind) throw new Error("not a Word, PowerPoint or Excel file");
  const f = [];
  const add = (x) => f.push(x);

  const core = text(entries, "docProps/core.xml");
  if (core) {
    for (const local of [...CORE_REMOVE, ...CORE_KEEP]) {
      for (const m of core.matchAll(elementRe(local))) {
        const value = unxml((m[2] ?? "").trim());
        if (!value) continue;
        const keep = CORE_KEEP.includes(local);
        add({ category: keep ? "document-properties" : CORE_CATEGORY[local] ?? "document-properties", part: "docProps/core.xml", field: local, value, action: keep ? "keep" : "remove", ...(keep ? { note: "visible document property; kept" } : {}) });
      }
    }
  }
  const app = text(entries, "docProps/app.xml");
  if (app) {
    for (const local of APP_REMOVE) {
      for (const m of app.matchAll(elementRe(local))) {
        const value = unxml((m[2] ?? "").trim());
        if (!value || (local === "TotalTime" && value === "0")) continue;
        add({ category: APP_CATEGORY[local], part: "docProps/app.xml", field: local, value, action: "remove" });
      }
    }
    const appName = /<Application>([^<]*)<\/Application>/.exec(app);
    if (appName) add({ category: "software", part: "docProps/app.xml", field: "Application", value: unxml(appName[1]), action: "keep", note: "names the program only; kept" });
  }
  const custom = text(entries, "docProps/custom.xml");
  if (custom != null) {
    const props = [...custom.matchAll(/<property\b[^>]*\bname="([^"]*)"[^>]*>([\s\S]*?)<\/property>/g)];
    for (const m of props) add({ category: "custom-properties", part: "docProps/custom.xml", field: unxml(m[1]), value: unxml(m[2].replace(/<[^>]+>/g, "").trim()), action: "remove" });
    if (!props.length) add({ category: "custom-properties", part: "docProps/custom.xml", field: "custom properties", value: "", action: "remove" });
  }

  // People: comment and tracked-change authors, their initials, account ids.
  const authorParts = new Map();
  const noteAuthor = (part, name) => {
    if (!name) return;
    if (!authorParts.has(part)) authorParts.set(part, new Set());
    authorParts.get(part).add(name);
  };
  if (kind === "docx") {
    let changes = 0;
    let dates = 0;
    for (const part of xmlParts(entries, "word/")) {
      const x = text(entries, part);
      for (const m of x.matchAll(/\bw(?:15)?:author="([^"]*)"/g)) noteAuthor(part, unxml(m[1]));
      if (part === "word/document.xml" || /word\/(header|footer|footnotes|endnotes)/.test(part)) changes += (x.match(/<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b/g) ?? []).length;
      dates += (x.match(/\s(w:date|w16du:dateUtc|w16cex:dateUtc)="[^"]*"/g) ?? []).length;
      const ids = (x.match(/<w15:presenceInfo\b/g) ?? []).length;
      if (ids) add({ category: "accounts", part, field: "presenceInfo", count: ids, action: "remove", note: "sign-in account ids of commenters" });
    }
    if (changes) add({ category: "tracked-changes", part: "word/document.xml", field: "tracked changes", count: changes, action: "keep", note: "their authors and dates are removed; the changes themselves stay until you accept or reject them" });
    if (dates) add({ category: "dates", part: "word/", field: "comment and change dates", count: dates, action: "remove" });
    if (entries.has("word/comments.xml")) {
      const n = (text(entries, "word/comments.xml").match(/<w:comment\b/g) ?? []).length;
      if (n) add({ category: "comments", part: "word/comments.xml", field: "comments", count: n, action: "keep", note: "comment text stays; authors and dates are removed" });
    }
    let rsids = 0;
    for (const part of xmlParts(entries, "word/")) rsids += (text(entries, part).match(/\sw:rsid\w*="[^"]*"/g) ?? []).length;
    if (rsids) add({ category: "rsid", part: "word/", field: "rsid", count: rsids, action: "rsid", note: "editing-session ids: they can show two files share an origin" });
    const settings = text(entries, "word/settings.xml") ?? "";
    for (const m of settings.matchAll(/<w1[45]:docId\b[^>]*w1[45]:val="([^"]*)"/g)) add({ category: "rsid", part: "word/settings.xml", field: "docId", value: m[1], action: "rsid", note: "a document id shared by every copy" });
    const tplRels = text(entries, "word/_rels/settings.xml.rels") ?? "";
    for (const m of tplRels.matchAll(/<Relationship\b[^>]*Type="[^"]*\/attachedTemplate"[^>]*>/g)) {
      add({ category: "template", part: "word/_rels/settings.xml.rels", field: "attachedTemplate", value: unxml(/Target="([^"]*)"/.exec(m[0])?.[1] ?? ""), action: "remove" });
    }
    for (const m of settings.matchAll(/<w:mailMerge\b[\s\S]*?<\/w:mailMerge>/g)) {
      const src = /<w:(dataSource|query|connectString)\b[^>]*w:val="([^"]*)"/.exec(m[0]);
      add({ category: "file-path", part: "word/settings.xml", field: "mailMerge", value: src ? unxml(src[2]) : "", action: "keep", note: "mail-merge data source; remove it in Word (Mailings) to keep the merge from breaking" });
    }
  } else if (kind === "pptx") {
    for (const part of ["ppt/commentAuthors.xml", "ppt/authors.xml"]) {
      const x = text(entries, part);
      if (!x) continue;
      for (const m of x.matchAll(/<p(?:188)?:(?:cmAuthor|author)\b[^>]*\bname="([^"]*)"/g)) noteAuthor(part, unxml(m[1]));
      const ids = [...x.matchAll(/\buserId="([^"]*)"/g)].map((m) => unxml(m[1])).filter((v) => v && v !== AUTHOR);
      if (ids.length) add({ category: "accounts", part, field: "userId", value: [...new Set(ids)].join(", "), action: "remove" });
    }
    let dates = 0;
    let comments = 0;
    for (const part of xmlParts(entries, "ppt/comments/")) {
      const x = text(entries, part);
      comments += (x.match(/<p(?:188)?:cm\b/g) ?? []).length;
      dates += [...x.matchAll(/\s(?:dt|created)="([^"]*)"/g)].filter((m) => m[1] !== NEUTRAL_DATE).length;
    }
    if (comments) add({ category: "comments", part: "ppt/comments/", field: "comments", count: comments, action: "keep", note: "comment text stays; authors and dates are neutralised" });
    if (dates) add({ category: "dates", part: "ppt/comments/", field: "comment dates", count: dates, action: "replace" });
  } else {
    for (const part of xmlParts(entries, "xl/")) {
      const x = text(entries, part);
      if (/^xl\/comments\d*\.xml$/.test(part)) for (const m of x.matchAll(/<author>([^<]*)<\/author>/g)) if (!m[1].startsWith("tc=")) noteAuthor(part, unxml(m[1]));
      if (/^xl\/persons\//.test(part)) {
        for (const m of x.matchAll(/<person\b[^>]*\bdisplayName="([^"]*)"/g)) noteAuthor(part, unxml(m[1]));
        const ids = [...x.matchAll(/\buserId="([^"]*)"/g)].map((m) => unxml(m[1])).filter((v) => v && v !== AUTHOR);
        if (ids.length) add({ category: "accounts", part, field: "userId", value: [...new Set(ids)].join(", "), action: "remove" });
      }
      if (/^xl\/threadedComments\//.test(part)) {
        const n = [...x.matchAll(/\sdT="([^"]*)"/g)].filter((m) => m[1] !== NEUTRAL_DATE).length;
        if (n) add({ category: "dates", part, field: "comment dates", count: n, action: "replace" });
      }
    }
    const wb = text(entries, "xl/workbook.xml") ?? "";
    for (const m of wb.matchAll(/<x15ac:absPath\b[^>]*\burl="([^"]*)"/g)) add({ category: "file-path", part: "xl/workbook.xml", field: "absPath", value: unxml(m[1]), action: "remove", note: "the folder the workbook was last saved in" });
  }
  for (const [part, names] of authorParts) {
    const real = [...names].filter((n) => n !== AUTHOR);
    if (real.length) add({ category: "author", part, field: "comment and change authors", value: real.join(", "), action: "replace" });
  }

  for (const [name, bytes] of entries) {
    if (!isMedia(name)) continue;
    const { items } = auditImage(bytes);
    for (const it of items) {
      add({ category: "picture-metadata", part: name, field: it.kind, value: it.fields ? it.fields.map((x) => (x.value ? `${x.tag}: ${x.value}` : x.tag)).join("; ") : it.keyword ?? "", action: "remove" });
    }
    if (name.startsWith("docProps/thumbnail.")) add({ category: "thumbnail", part: name, field: "thumbnail", action: "keep", note: "a picture of the first page, shown by file browsers; kept" });
  }
  const customXml = [...entries.keys()].filter((n) => /^customXml\/item\d+\.xml$/.test(n));
  if (customXml.length) add({ category: "custom-xml", part: "customXml/", field: "data parts", count: customXml.length, action: "keep", note: "can hold server or workflow data; kept because content controls may be bound to it" });
  const printers = [...entries.keys()].filter((n) => /printerSettings\d*\.bin$/.test(n));
  if (printers.length) add({ category: "printer", part: printers[0], field: "printer settings", count: printers.length, action: "keep", note: "can name the printer used; kept" });
  return { kind, findings: f };
}

/**
 * A copy of the parts with the hidden metadata removed.
 * @param {Map<string, Uint8Array>} entries
 * @param {{rsid?: boolean}} options rsid: also remove editing-session ids and document ids (Word)
 * @returns {Map<string, Uint8Array>}
 */
export function scrubOffice(entries, { rsid = false } = {}) {
  const kind = officeKind(entries);
  if (!kind) throw new Error("not a Word, PowerPoint or Excel file");
  const out = new Map(entries);
  const edit = (name, fn) => {
    const x = text(out, name);
    if (x == null) return;
    const y = fn(x);
    if (y !== x) out.set(name, enc.encode(y));
  };
  edit("docProps/core.xml", (x) => {
    for (const local of CORE_REMOVE) x = x.replace(elementRe(local), "");
    return x;
  });
  edit("docProps/app.xml", (x) => {
    for (const local of APP_REMOVE) x = x.replace(elementRe(local), "");
    return x;
  });
  if (out.has("docProps/custom.xml")) {
    out.delete("docProps/custom.xml");
    edit("_rels/.rels", (x) => x.replace(/<Relationship\b[^>]*Target="\/?docProps\/custom\.xml"[^>]*\/>/g, ""));
    edit("[Content_Types].xml", (x) => x.replace(/<Override\b[^>]*PartName="\/docProps\/custom\.xml"[^>]*\/>/g, ""));
  }
  if (kind === "docx") {
    for (const part of xmlParts(out, "word/")) {
      edit(part, (x) => {
        x = x.replace(/(\bw(?:15)?:author=")[^"]*"/g, `$1${AUTHOR}"`).replace(/(\bw:initials=")[^"]*"/g, `$1${INITIALS}"`);
        x = x.replace(/\s(w:date|w16du:dateUtc|w16cex:dateUtc)="[^"]*"/g, "");
        x = x.replace(/<w15:presenceInfo\b[^>]*\/>/g, "");
        if (rsid) x = x.replace(/\sw:rsid\w*="[^"]*"/g, "").replace(/<w:rsids>[\s\S]*?<\/w:rsids>/g, "").replace(/<w1[45]:docId\b[^>]*\/>/g, "");
        return x;
      });
    }
    let tplIds = [];
    edit("word/_rels/settings.xml.rels", (x) => x.replace(/<Relationship\b[^>]*Type="[^"]*\/attachedTemplate"[^>]*\/>/g, (m) => {
      tplIds.push(/Id="([^"]*)"/.exec(m)?.[1]);
      return "";
    }));
    if (tplIds.length) edit("word/settings.xml", (x) => x.replace(/<w:attachedTemplate\b[^>]*\/>/g, (m) => (tplIds.some((id) => id && m.includes(`"${id}"`)) ? "" : m)));
  } else if (kind === "pptx") {
    for (const part of ["ppt/commentAuthors.xml", "ppt/authors.xml"]) {
      edit(part, (x) => x.replace(/<p(?:188)?:(?:cmAuthor|author)\b[^>]*>/g, (tag) => tag
        .replace(/\bname="[^"]*"/, `name="${AUTHOR}"`)
        .replace(/\binitials="[^"]*"/, `initials="${INITIALS}"`)
        .replace(/\buserId="[^"]*"/, `userId="${AUTHOR}"`)
        .replace(/\bproviderId="[^"]*"/, 'providerId="None"')));
    }
    for (const part of xmlParts(out, "ppt/comments/")) edit(part, (x) => x.replace(/(\s(?:dt|created)=")[^"]*"/g, `$1${NEUTRAL_DATE}"`));
  } else {
    for (const part of xmlParts(out, "xl/")) {
      if (/^xl\/comments\d*\.xml$/.test(part)) edit(part, (x) => x.replace(/<author>(?!tc=)[^<]*<\/author>/g, `<author>${AUTHOR}</author>`)); // "tc={id}" links a threaded comment: kept
      if (/^xl\/persons\//.test(part)) edit(part, (x) => x.replace(/<person\b[^>]*>/g, (tag) => tag
        .replace(/\bdisplayName="[^"]*"/, `displayName="${AUTHOR}"`)
        .replace(/\buserId="[^"]*"/, `userId="${AUTHOR}"`)
        .replace(/\bproviderId="[^"]*"/, 'providerId="None"')));
      if (/^xl\/threadedComments\//.test(part)) edit(part, (x) => x.replace(/(\sdT=")[^"]*"/g, `$1${NEUTRAL_DATE}"`));
    }
    edit("xl/workbook.xml", (x) => x
      .replace(/<mc:AlternateContent\b[^>]*>(?:(?!<\/mc:AlternateContent>)[\s\S])*?<x15ac:absPath\b[\s\S]*?<\/mc:AlternateContent>/g, "")
      .replace(/<x15ac:absPath\b[^>]*\/>/g, ""));
  }
  for (const [name, bytes] of out) if (isMedia(name)) out.set(name, stripImage(bytes));
  return out;
}


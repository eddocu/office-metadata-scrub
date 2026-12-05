# office-metadata-scrub

Find and remove the hidden metadata in Word, PowerPoint, Excel and PDF files before you send them.

A contract sent to the other side, a deck sent to a client, a spreadsheet posted on a website: each one
carries the author's name, whoever saved it last, the company, the template path on someone's laptop, how
many times it was saved, how many minutes were spent editing, the account ids of everyone who commented,
and the GPS position inside every phone photo pasted in. `office-metadata-scrub` lists all of it and
writes a clean copy, on your machine.

```console
$ node bin/office-metadata-scrub.js audit proposal.docx
proposal.docx: 14 to remove (docx)
  remove   author              creator: Jane Doe  [docProps/core.xml]
  remove   author              lastModifiedBy: John Smith  [docProps/core.xml]
  remove   revision            revision: 42  [docProps/core.xml]
  remove   organisation        Company: Acme Secret Projects Ltd  [docProps/app.xml]
  remove   template            Template: C:\Users\jdoe\AppData\Roaming\Microsoft\Templates\Acme Letter.dotm  [docProps/app.xml]
  remove   custom-properties   ClientMatter: ACME-2025-0193  [docProps/custom.xml]
  replace  author              comment and change authors: John Smith  [word/document.xml]
  remove   picture-metadata    exif: Make: Apple; Model: iPhone 15; GPS: location where the picture was taken  [word/media/image1.jpeg]
  ...
$ node bin/office-metadata-scrub.js scrub --out clean/ proposal.docx
proposal.docx -> clean/proposal.docx: removed 14
```

## What it finds and removes

| Where | What | `scrub` |
|---|---|---|
| Core properties | creator, last modified by, revision count, created, modified and last printed dates, keywords, description, category, status | removed (title and subject are kept: they are a visible part of the document) |
| App properties | Company, Manager, Template path, total editing time, hyperlink base | removed (the program's name is kept) |
| Custom properties | every `docProps/custom.xml` property (matter numbers, client names, workflow fields) | the part is removed |
| Comments and tracked changes | author names, initials, dates; Word's `people.xml`, PowerPoint's comment authors, Excel's comment authors and persons; sign-in account ids | names become "Author", initials "A", account ids go, dates are removed or set to 2000-01-01 where the format requires one; the comments and changes themselves stay |
| Word settings | the attached template's path; editing-session ids (`rsid`) and document ids | template removed; rsids and document ids with `--rsid` |
| Excel workbook | the folder the workbook was last saved in (`x15ac:absPath`) | removed |
| Pictures (`media/`, thumbnail) | JPEG EXIF (camera, owner, serial number, GPS, dates), XMP, IPTC, comments; PNG text, XMP, EXIF and time chunks | removed; a JPEG keeps a minimal EXIF holding only its orientation, so it is not turned sideways |
| PDF | the Info dictionary (Author, Creator, Producer, dates, custom keys), the XMP packet, XMP on pictures and pages, page-piece data (`PieceInfo`), sticky-note authors and dates, earlier saved revisions | the file is rewritten from the objects it uses, with a new `/ID`; a PDF/A claim is kept in a minimal XMP packet |

Reported but kept: the thumbnail picture (it shows the first page), the comments' and tracked changes'
text, mail-merge data sources, `customXml/` data parts (content controls may be bound to them) and printer
settings.

Office XML is edited in place with narrow patterns, never re-serialised, so everything else in the file stays
byte for byte as it was. The zip is rewritten with every date set to 1980-01-01 and no comment.

## Install

With Homebrew (macOS and Linux; it brings Node along):

```sh
brew install yeargun/tap/office-metadata-scrub
office-metadata-scrub --help
```

Or without installing, with Node 22.13 or later: `npx github:eddocu/office-metadata-scrub --help` (it is not on the npm
registry yet, so `npx` runs it straight from this repository).

## Use

The examples use a clone (`node bin/office-metadata-scrub.js`); with Homebrew, type `office-metadata-scrub` instead.

```sh
git clone https://github.com/eddocu/office-metadata-scrub && cd office-metadata-scrub
node bin/office-metadata-scrub.js audit report.docx deck.pptx book.xlsx paper.pdf
node bin/office-metadata-scrub.js audit --json outgoing/ > report.json
node bin/office-metadata-scrub.js scrub --out clean.docx report.docx        # one file
node bin/office-metadata-scrub.js scrub --out clean/ outgoing/              # a folder, recursively
node bin/office-metadata-scrub.js scrub --in-place --rsid outgoing/         # overwrite the inputs
```

`scrub` never writes over a file unless you pass `--in-place`. After scrubbing it audits the copy it wrote
and prints whatever is left (only the kept items above).

Options:

```
--out <path>     Where clean copies go: a file (one input) or a directory
--in-place       Overwrite the inputs (scrub only)
--rsid           Word: also remove editing-session ids (rsid) and document ids
--json           Print one JSON report on stdout
-q, --quiet      audit: print only files with something to remove, or errors
```

Exit codes:

| Command | 0 | 1 | 2 |
|---|---|---|---|
| `audit` | nothing to remove | metadata found in at least one file | a file could not be read, and none had metadata (or bad usage) |
| `scrub` | every file cleaned | | a file could not be cleaned (or bad usage) |

### In CI

Fail a pull request that adds a document with someone's name, company or GPS position in it:

```yaml
# .github/workflows/metadata.yml
on: [pull_request]
jobs:
  metadata:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v4
      - uses: actions/checkout@v4
        with: { repository: eddocu/office-metadata-scrub, path: .office-metadata-scrub }
      - uses: actions/setup-node@v4
        with: { node-version: 22 }
      - run: node .office-metadata-scrub/bin/office-metadata-scrub.js audit --quiet public/downloads/
```

### As a library

```js
import { audit, scrub } from "./src/index.js";

const { kind, findings } = await audit("deck.pptx"); // a path, Buffer or Uint8Array
const clean = await scrub("deck.pptx", { rsid: true }); // Uint8Array
```

`src/office.js`, `src/pdf.js` and `src/image.js` have no Node imports: `auditOffice` and `scrubOffice` work on
a `Map` of the package's parts, the PDF functions take an `inflate` function, so they run in a browser too.

### JSON

`audit --json` prints `{ tool, version, command, rsid, files, summary }`. Each file has `kind` (docx, pptx,
xlsx or pdf), `clean` and `findings`: `{ category, part, field, value?, count?, action, note? }`, where
`action` is what `scrub` does with it: `remove`, `replace`, `rsid` (only with `--rsid`) or `keep`.
`scrub --json` lists `removed` and `remaining` findings and the `out` path per file.

## What it does not do

- It does not touch what you can see: document text, comment text, tracked changes (accept or reject them
  first), hidden slides, hidden rows and sheets, speaker notes, cropped-away parts of pictures, white text.
- It does not read encrypted files: remove the password first. Old binary `.doc`, `.ppt`, `.xls` files and
  OpenDocument files are not supported.
- Embedded objects (a spreadsheet inside a deck, a PDF attachment) are not opened and scrubbed inside.
- PDF: annotation authors are neutralised only on markup annotations (notes, highlights, stamps...); form
  field names stay. The PDF/A claim is kept but the file is not re-validated: run your validator again.
  The PDF Title is removed with the rest of the Info dictionary.
- Pictures in formats other than JPEG and PNG (TIFF, HEIC, EMF) are not cleaned.

## Develop

```sh
npm test             # zip, Office, PDF, pictures and the CLI against generated fixtures
npm run fixtures     # write the fixtures to test/fixtures/ to open them
```

`test/make-fixtures.js` builds every fixture as plain XML and plain PDF, so you can read what each one holds.

Made by [Eddocu](https://eddocu.com), a document editor for PDFs and office files. MIT licensed.

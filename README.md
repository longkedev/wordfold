# wordfold

Bounded-memory **.docx streaming** for Node.js: write huge Word documents (hundreds of thousands of table rows) without the process growing, read any `.docx` back as a stream of paragraphs and table rows, **render a designed Word template with format fidelity** (clone the placeholder table row per dataset record, fill `${field}` scalars in body, headers and footers in place, copy every other package part byte-for-byte), **batch-print certificates** — one complete `.docx` per record straight from an Excel `.xlsx`/CSV/JSONL list — **split** a large document set into parts with a manifest, and **merge** the parts back, all with flat memory.

> The pain it targets: generating / importing very large Word reports without OOM, and without a human manually cutting the data into several `.docx` files and stitching them back together.
>
> Spreadsheets are covered by the sibling project [`sheetfold`](https://github.com/longkedev/sheetfold). `wordfold` follows the same design rules: values only, streaming everywhere, bounded memory, an explicit manifest, honest errors for formats it does not read.

## Why this exists

Word imposes hard limits that no library can code around:

| Limit | Value |
|---|---|
| Largest `.docx` Word can open | **512 MB** |
| Largest document **text** | **32 MB** (graphics excluded) |
| Tables | no hard row cap, but Word's layout engine slows down sharply on very large tables |

And every mainstream generator/reader is an in-memory document tree:

- `docx` (npm, ~12.8M downloads/week) builds the whole `Document` AST and packs it at the end.
- `docxtemplater` (~1.6M/week) expands the loop array in memory (issue #550: 400-page template with 30k fields OOMs a 4 GB container).
- `python-docx` (`Document` holds every paragraph/table; `save()` serializes the whole tree).
- `mammoth` (17.8M/week) converts the whole document to HTML/raw text in memory.
- PHPWord, Apache POI `XWPFDocument`, docx4j: same full-DOM model.

`wordfold` does not build a document tree. It serializes rows straight into the deflated `word/document.xml` entry and parses `word/document.xml` as a stream. A part is therefore bounded by how much text it holds — which is why **automatic splitting** and **lossless merge** are part of the library, not an afterthought.

Template engines for Word (`docxtemplater`, `python-docx-template`, PHPWord `cloneRow`, docx-templates) loop a table row by cloning its `<w:tr>` — the only way Word can repeat records in a table. They do it **in memory** (whole document parsed or cloned) and usually need the row count up front. `renderTemplate()` takes the same idea but streams the template: one prototype row is compiled once, records are pulled lazily from any iterable/async iterable, and the layout is never rebuilt — only `<w:t>` text is edited in place, while every other package part (styles, headers/footers, images, theme) is copied through untouched. Placeholders outside the loop row — body text, title/summary rows, headers, footers — are filled from `vars` without leaving the template.

## Install

Requires **Node.js 20+**. ESM only (`import`). The only runtime dependency is `fflate`.

```bash
# not on npm yet — install from GitHub:
npm install github:longkedev/wordfold
# once published:
npm install wordfold
```

CLI: `npx wordfold …` (or `node bin/wordfold.js …`).

## Quick start

```js
import { writeTableDoc, readRows, readBlocks } from 'wordfold';

// 1. Write: rows -> a single .docx with a repeated header row and a title
await writeTableDoc(rows, {
  out: './report.docx',
  header: ['id', 'name', 'city', 'amount'],
  title: '2026 Q4 report',
});

// 2. Read any .docx (yours, Word's, WPS's, LibreOffice's, python-docx's) as a stream
for await (const { tableIndex, rowNumber, values } of readRows('./report.docx')) {
  // rowNumber is 1-based inside the table; the header row is row 1
}

// 3. Or read the whole body as blocks in document order
for await (const block of readBlocks('./report.docx')) {
  // { type: 'heading', level, text, style } | { type: 'paragraph', text, style }
  // { type: 'pagebreak' }
  // { type: 'tableStart', tableIndex, columns } | { type: 'row', ... } | { type: 'tableEnd', tableIndex, rows }
}
```

```js
import { writeSet, importSet, verifySet, locateRow, mergeSet } from 'wordfold';

// 1,000,000 rows -> part-0001.docx … part-0020.docx + manifest.json (50k rows each, ~3 MB text per part)
const manifest = await writeSet(rows, {
  outDir: './out',
  rowsPerFile: 50_000,
  header: ['id', 'user', 'city', 'email', 'amount', 'note'],
  partHeading: 'Part {n}',
});

// Read all parts back as one ordered row stream
for await (const { index, rowNumber, values, part, fileIndex } of importSet('./out/manifest.json')) {
  // index     : 0-based global data-row index across all parts
  // part      : which .docx the row lives in; rowNumber is its in-table row (header = 1)
  // locateRow(manifest, index) -> { part, fileIndex, tableIndex, rowNumber }
}

// Verify sha256 / sizes / row counts / index continuity
const problems = await verifySet('./out/manifest.json'); // [] = consistent

// Merge the 20 parts back into one .docx, streaming part bodies into the output zip
await mergeSet('./out/manifest.json', './merged.docx');
```

```js
import { renderTemplate } from 'wordfold';

// Your template is a normal .docx: one table row contains ${name} / {{ qty }} placeholders.
// That row is repeated for every record; the template's styles, header/footer and images stay.
const summary = await renderTemplate('./invoice-template.docx', records, {
  out: './invoice.docx',
  // table: 0,        // optional: only use table 0
  // strict: true,    // throw ERR_TEMPLATE_MISSING_FIELD instead of writing "" for a missing field
});
// summary: { rows, placeholders, table, bytes, sha256, file }
```

```js
import { openXlsxTable, renderEach } from 'wordfold';

// One certificate per winner: every record renders the whole template into its own .docx.
const winners = await openXlsxTable('./获奖名单.xlsx'); // first non-blank row = header
const batch = await renderEach('./certificate-template.docx', winners.rows, {
  outDir: './certificates',
  columns: winners.header,
  name: '证书-${cert_no}-${name}.docx',
});
// batch.count, batch.files, batch.errors, batch.manifest
```

```bash
wordfold split big.csv --out ./out --rows-per-file 50000 --title "Q4 report"
wordfold verify ./out/manifest.json
wordfold tables ./out/part-0001.docx
wordfold read ./out/part-0001.docx --table 0 --limit 5
wordfold merge ./out/manifest.json ./merged.docx
wordfold render invoice-template.docx orders.csv --out invoice.docx
wordfold render-each certificate-template.docx 获奖名单.xlsx --out-dir ./certificates --name '证书-${cert_no}-${name}.docx'
```

## Usage

### 1. Split a CSV / JSONL file into Word parts (CLI, no code)

```bash
wordfold split orders.csv \
  --out ./orders-parts \
  --rows-per-file 50000 \
  --title "Orders export" \
  --part-heading "Part {n}"

# rows      : 1000000
# parts     : 20
# bytes     : 28855066
# elapsed   : 17.34s
# manifest  : /abs/path/orders-parts/manifest.json
```

CSV is parsed streaming (RFC 4180 quotes, doubled quotes, embedded newlines, CRLF, BOM). `*.tsv` uses a tab delimiter; `.jsonl` / `.ndjson` accepts arrays or objects (object keys become the header). JSONL without a header is treated as raw arrays.

Output:

```
orders-parts/
├── manifest.json
├── part-0001.docx   # heading "Part 1", header row, rows 1–50000
├── part-0002.docx
└── …
```

A part contains: an optional heading (`partHeading` with `{n}`, otherwise `title`), the header row (marked `<w:tblHeader/>`, so Word repeats it at the top of every page), and one table with at most `rowsPerFile` data rows.

### 2. Write a document from application code

`writeTableDoc(rows, options)` — single table with an optional title:

```js
import { writeTableDoc } from 'wordfold';

async function* rows() {
  for await (const order of db.stream('SELECT id, user, city, email, amount, note FROM orders')) {
    yield [order.id, order.user, order.city, order.email, order.amount, order.note];
  }
}

const stats = await writeTableDoc(rows(), {
  out: './orders.docx',
  header: ['id', 'user', 'city', 'email', 'amount', 'note'],
  title: 'Orders',
  titleLevel: 1,          // 1–6, default 1
  columns: 6,             // optional; defaults to header.length, then first row length
  compress: true,         // default true
  level: 1,               // zlib deflate level 0–9, default 1 (fast)
  mtime: new Date(),      // optional; pin it for deterministic output
});
// stats: { file, bytes, sha256, blocks, paragraphs, headings, tables, rows }
```

`rows` is any iterable / async iterable of **arrays**. Cells are converted with `String(value)`; `null`/`undefined`/`''` become empty cells. `\n` inside a cell becomes `<w:br/>` (a line break inside the cell), `\t` becomes `<w:tab/>`; illegal XML 1.0 control characters are stripped. Rows shorter than `columns` are padded with empty cells; rows longer than `columns` still keep their extra cells.

`writeDocx(blocks, options)` — full control over the body:

```js
import { writeDocx } from 'wordfold';

await writeDocx(
  (async function* () {
    yield { type: 'heading', level: 1, text: 'Quarterly report' };
    yield { type: 'paragraph', text: 'Prepared automatically.\nSecond line.', bold: true };
    yield { type: 'heading', level: 2, text: 'Details' };
    yield { type: 'pagebreak' };
    yield {
      type: 'table',
      header: ['id', 'name', 'note'],
      rows: (async function* () {
        for (let i = 0; i < 100_000; i++) yield [i, `user-${i}`, i % 2 ? '广州' : '杭州'];
      })(),
    };
    yield { type: 'paragraph', text: 'End of report.' };
  })(),
  { out: './report.docx' },
);
```

Block types:

| Block | Fields | Notes |
|---|---|---|
| `heading` | `text`, `level?` (1–6, default 1) | Uses built-in styles `Heading1`–`Heading6`, so Word's navigation pane and TOC see them |
| `paragraph` | `text`, `style?`, `bold?`, `italic?` | `style` is a raw Word style id (must exist in the document's styles to render specially; built-ins are `Normal`, `Heading1`–`6`, `Title`) |
| `pagebreak` | — | `<w:br w:type="page"/>` in its own paragraph |
| `table` | `rows`, `header?`, `columns?`, `repeatedHeader?` (default `true`) | `rows` is an iterable of arrays |
| `tableStart` / `row` / `tableEnd` | `columns?`, `header?` / `values` / — | Flat form; **exactly what `readBlocks()` emits**, so `writeDocx(readBlocks(src), { out })` is a streaming copy |

Strings are not accepted as rows (`row` must be an array) and unknown block types throw. If anything throws during `writeDocx` / `writeTableDoc`, the partial `.docx` is deleted — no half-written file is left behind.

For the lowest-level control there is `DocxWriter`:

```js
const w = new DocxWriter('./out.docx');
w.begin();
w.heading('Title', 1);
w.paragraph('plain', { style: 'Normal' });
w.beginTable({ header: ['a', 'b'], columns: 2 });
w.row([1, 2]);
w.row([3, 4]);
w.endTable();
w.pageBreak();
const stats = w.end(); // or w.abort() on error, which removes the file
```

### 3. Read an existing `.docx` without loading it

`readBlocks(input, options)` streams the body in document order. `input` can be a file path, `Buffer` / `Uint8Array`, `Blob`, or a readable stream (buffers/streams are written to a temp file and cleaned up).

```js
import { readBlocks, readRows, readParagraphs, listTables } from 'wordfold';

for await (const block of readBlocks('./incoming.docx')) { /* see events below */ }

// rows of one table (or all tables)
for await (const row of readRows('./incoming.docx', { table: 0 })) { /* { tableIndex, rowNumber, values } */ }
for await (const row of readRows('./incoming.docx', { table: 'all' })) { /* default table: 0 */ }

// paragraphs and headings only
for await (const p of readParagraphs('./incoming.docx')) { /* { type, level?, text, style } */ }

// table inventory without keeping rows
const tables = await listTables('./incoming.docx'); // [{ index, rows, columns }]
```

Events from `readBlocks`:

| Event | Shape |
|---|---|
| heading | `{ type: 'heading', level: 1..6, text, style }` |
| paragraph | `{ type: 'paragraph', text, style }` (`style` may be `null`) |
| page break | `{ type: 'pagebreak' }` |
| table start | `{ type: 'tableStart', tableIndex, columns }` — `tableIndex` is 0-based, `columns` is the `<w:gridCol>` count (or 0 when the table has no grid) |
| table row | `{ type: 'row', tableIndex, rowNumber, values }` — `rowNumber` is 1-based within the table; `values` is `string[]` |
| table end | `{ type: 'tableEnd', tableIndex, rows }` |

Options: `includeEmpty` (default `false`; empty paragraphs are skipped), `chunkSize` (zip inflate chunk, default 32 KB — only useful for testing), `highWater` (event queue high-water mark, default 4000).

How text is interpreted (verified against Word, LibreOffice, python-docx):

- **Any** standard `.docx`/`.docm` is read, not just wordfold files. The main part is located through `_rels/.rels` (so `word/document2.xml` works), and styles through the main part's relationships (`word/_rels/document.xml.rels`).
- Heading detection: style name `heading N` / `标题 N` (covers localized Word that stores style id `"1"` with name `heading 1`), style id `HeadingN` as fallback, a style whose definition has `w:outlineLvl` 0–5, or a paragraph-level `w:outlineLvl` 0–5. Everything else is a paragraph (a `Title` style stays a paragraph with `style: 'Title'`).
- A table cell becomes one string: multiple paragraphs inside the cell are joined with `\n`, `<w:br/>` / `<w:cr/>` with `\n`, `<w:tab/>` with `\t`.
- Kept: field **results**, `w:fldSimple` results, tracked insertions (`w:ins`), hyperlink text, content controls (`w:sdt`), phonetic guide **base** text (`w:rubyBase`).
- Skipped: deleted revisions (`w:del`), field instructions (`w:instrText`), text boxes (`w:txbxContent`), `mc:AlternateContent` (so text-box fallbacks are not duplicated), phonetic annotations (`w:rt`).
- Nested tables are flattened into the parent cell's text; they are not reported as separate tables or rows.
- `includeEmpty: true` also emits empty paragraphs (and skips a paragraph that only holds a page break in favour of the `pagebreak` event).
- A table without rows still emits `tableStart` + `tableEnd` with `rows: 0`.

### 4. Split, re-import, address and verify a part set

```js
import { writeSet, importSet, verifySet, locateRow, loadManifest, mergeSet } from 'wordfold';

const manifest = await writeSet(rows, {
  outDir: './out',              // required
  rowsPerFile: 50_000,          // default 100 000; one part = one table with at most this many data rows
  header: ['id', 'name'],       // optional, written once per part and repeated on every page
  columns: undefined,           // optional, defaults to header.length
  title: 'Orders',              // optional heading on every part
  partHeading: 'Part {n}',      // optional per-part heading; overrides title when both given
  prefix: 'part-',              // part-0001.docx, part-0002.docx, …
  compress: true,
  level: 1,
});

// Ordered stream over all parts (skips the header row unless skipHeader: false)
for await (const row of importSet('./out/manifest.json', {
  verify: false,                // true: sha256 of each part before reading it
  skipHeader: undefined,        // default: manifest.hasHeader
  baseDir: undefined,           // default: directory of the manifest
  readOptions: {},              // forwarded to readRows (e.g. { chunkSize })
})) {
  // { index, rowNumber, values, part, fileIndex }
}

// Where does global data row `index` live?
locateRow('./out/manifest.json', 50000);
// { part: 'part-0002.docx', fileIndex: 2, tableIndex: 0, rowNumber: 2 }

// Consistency check: existence, byte size, sha256, row count per part, startIndex continuity, totalRows
const problems = await verifySet('./out/manifest.json', { checkRows: true });
// [] when consistent, else strings like 'part-0002.docx: sha256 mismatch'

// Merge parts back into a single .docx
const merged = await mergeSet('./out/manifest.json', './merged.docx', {
  verify: true,                 // check size + sha256 of every part before merging (default true)
  pageBreak: true,              // page break between consecutive parts (default true)
});
// { file, bytes, sha256, parts, rows }
```

`manifest.json` (`wordfold/1`):

```json
{
  "format": "wordfold/1",
  "createdAt": "2026-12-31T14:28:05.000Z",
  "title": null,
  "hasHeader": true,
  "header": ["id", "user", "city", "email", "amount", "note"],
  "totalRows": 1000000,
  "parts": [
    {
      "file": "part-0001.docx",
      "bytes": 1442753,
      "sha256": "…",
      "rows": 50000,
      "startIndex": 0,
      "firstDataRow": 2
    }
  ]
}
```

- `rows` = number of data rows in the part; `startIndex` = global index of its first data row; `firstDataRow` = `rowNumber` of its first data row in the table (2 with a header, 1 without) — so `locateRow` returns a `rowNumber` you can show next to the part name.
- Zero data rows **with** a header writes one part containing only the header (`rows: 0`); zero rows without a header writes no parts at all (`parts: []`, `totalRows: 0`).
- If a row source throws mid-way, `writeSet` deletes every part it created this run and does not write `manifest.json`, so a retry starts clean.
- `loadManifest(path)` throws unless the file is a `wordfold/1` manifest with a `parts` array.
- `mergeSet` only accepts parts written by wordfold (it streams each part's `<w:body>` content up to the final `<w:sectPr>`; parts share identical `styles.xml`, so nothing collides). It is therefore a lossless merge for everything wordfold writes — headings, paragraphs, page breaks, tables — and **not** a general-purpose merger of arbitrary Word documents with differing styles, numbering and images.

### 5. Low-level helpers

```js
import { parseCsv, detectFormat, sha256File, scanZip, readZipEntryText, ZipWriter } from 'wordfold';

for await (const fields of parseCsv(readableStream, { delimiter: ',' })) { /* string[] */ }
detectFormat('./mystery-file'); // 'docx' | 'docm' | 'doc' | 'odt' | 'rtf' | 'html' | 'xlsx' | 'zip' | 'empty' | …
await sha256File('./part-0001.docx');
```

`ZipWriter` and `scanZip` are the same streaming zip primitives used internally (standard local headers with patched CRC/sizes — no bit-3 data descriptors, so Word/LibreOffice accept every entry).

### 6. Render a Word template — format fidelity first

Design the document in Word (or LibreOffice, python-docx, …): fonts, colours, merged cells, column widths, cell shading, row heights, headers/footers, images, page setup. Write `${field}` or `{{ field }}` where data belongs. wordfold edits **text in place**: it never rebuilds the layout, so the output looks like the template.

| Placeholder location | Filled from | Effect |
|---|---|---|
| one table row (the **prototype row**) | each record in turn | that row is cloned once per record |
| everywhere else — paragraphs, title/summary rows, non-looping tables — and in **headers, footers, footnotes, endnotes** | `vars[field]` | replaced in place, once |

```js
import { renderTemplate } from 'wordfold';

const result = await renderTemplate('./invoice-template.docx', records, {
  out: './invoice.docx',
  vars: { customer: 'ACME Ltd', period: '2026-12', total: '1,230.00' }, // document-level scalars
  // row: 2,       // optional: 0-based row index in the table (header row = 0)
  // table: 0,     // optional: default = the table that has a placeholder row
  // strict: true, // unknown placeholders / missing record fields throw instead of staying literal
});
// result.rows         -> cloned rows emitted
// result.placeholders -> fields used in the prototype row
// result.vars         -> scalar fields filled outside the loop row
// result.parts        -> package parts that were edited (main document + headers/footers/…)
```

```bash
wordfold render invoice-template.docx orders.csv --out invoice.docx \
  --vars '{"customer":"ACME Ltd","period":"2026-12","total":"1,230.00"}'
wordfold render invoice-template.docx --out letter.docx --vars-file vars.json   # no rows: scalars only
```

**Which row is the prototype row?**

1. an explicit `row` option (0-based among all rows of `table`, header included), otherwise
2. a row containing `${#rows}` or `{{#rows}}` — the marker is stripped from the output, otherwise
3. the placeholder row with the **most distinct fields** (first row wins a tie).

Rule 3 means an invoice whose title row reads `明细表 ${period}` and whose summary row reads `合计 ${total}` loops the real data row (`${name}`, `${qty}`, `${price}`, `${note}`) instead of a title row. If two rows tie on field count, mark the one you mean with `${#rows}`. Rows with a vertical merge (`w:vMerge`) are rejected with `ERR_TEMPLATE_MERGED_ROW` rather than cloned into a broken layout.

**What "fidelity" means here — and what is guaranteed**

- **Parts with no placeholder are copied byte-for-byte**: `styles.xml`, theme, numbering, images, fonts, `settings.xml`, custom XML. The output inherits the template's page setup, compatibility mode and document properties.
- **In edited parts only `<w:t>` text changes.** Table properties (`w:tblPr`, borders, `w:tblStyle`, `w:tblGrid` column widths), section properties (`w:sectPr`), row properties (`w:trPr` — heights, repeated-header), cell properties (`w:tcPr` — widths, shading, vertical alignment, `gridSpan`) and run properties (`w:rPr` — font, size, colour, bold, italic) are untouched. A cloned row is the prototype row XML with its placeholders swapped, so whatever the designer styled on that row repeats for every record.
- **Placeholders split across Word runs** (`<w:t>${na</w:t>` + `<w:t>me}</w:t>`, which Word does for spell-check marks or partial formatting) are joined per paragraph/cell and the value is written into the run where the placeholder starts, keeping that run's formatting. A placeholder never spans cells or paragraphs.
- **Headers, footers, footnotes and endnotes** are edited in place the same way (located through the main part's `.rels`), so `${customer}` in a header or `${total}` in a footer is filled from `vars` without touching their layout.
- **Unresolved placeholders stay literal** (`${unknown}` remains `${unknown}`), so documents that legitimately contain `${…}` text survive untouched; `strict: true` turns them into `ERR_TEMPLATE_MISSING_VAR` (scalar) or `ERR_TEMPLATE_MISSING_FIELD` (record).
- **Values are plain text** (XML-escaped); `\n` becomes `<w:br/>`, `\t` becomes `<w:tab/>`. Record lookup supports properties, dotted paths (`user.address.city`) and column names when records are arrays with `columns`; inside the prototype row a missing record field falls back to `vars` (so `${period}` can sit in a loop row), then `""`. Scalars only read `vars`.
- **Bounded memory**: the template is streamed in 32 KB chunks — pass 0 finds the prototype row, pass 1 transforms each edited part (holding at most one row or paragraph plus a ~1 MB output window), pass 2 copies the package. 100,000 records × 6 columns: **1.8 s / 197 MiB** peak RSS, 0 mismatches on read-back (`bench/render.js`).
- **Errors** (output file removed, no temp files left): `ERR_NO_TEMPLATE_ROW`, `ERR_TEMPLATE_MISSING_FIELD`, `ERR_TEMPLATE_MISSING_VAR`, `ERR_TEMPLATE_MERGED_ROW`, `ERR_TEMPLATE_ROW` (truncated part), `ERR_TEMPLATE_RECORD`, and `ERR_NO_TEMPLATE_ROW` when neither a loop row nor any scalar placeholder resolves.
- **Page numbers**: a footer should use Word's own `PAGE` / `NUMPAGES` fields, which pass through untouched. `${page}` is just a scalar: it is only filled if you put `page` in `vars`.

Compared with PHPWord's `cloneRow()`: no row count up front, no `${field#1}…${field#N}` second pass, no whole-document string in memory, it works on any table row regardless of how Word split the runs, and scalars in headers/footers/summary rows are filled too. Compared with docxtemplater / python-docx-template: one loop row per document and no conditionals, nested loops, filters or per-cell rich values (see limitations).

### 7. Batch: one complete document per record (certificates from an Excel list)

Certificate and award-letter printing is the reverse of a row loop: you have **one designed document** (A4 landscape, page border, logo, seal image, title, signature area) and an Excel list of winners. Every winner needs **their own `.docx`**, same layout, their own `${name}`, `${award}`, `${cert_no}`, `${date}`.

`renderEach()` renders the whole template for every record and writes one file per record. Placeholders anywhere — body paragraphs, table cells, headers, footers, footnotes, endnotes — are ordinary fields taken from that record, then from `vars`. There is **no row loop**: a placeholder inside a layout-table cell such as `指导老师：${teacher}` is simply filled, never cloned.

```js
import { openXlsxTable, renderEach } from 'wordfold';

const winners = await openXlsxTable('./获奖名单.xlsx');   // first non-blank row = header
const result = await renderEach('./certificate-template.docx', winners.rows, {
  outDir: './certificates',
  columns: winners.header,                 // required when records are arrays (xlsx/csv rows)
  name: '证书-${cert_no}-${name}.docx',     // pattern string or (record, index) => name
  // vars: { issuer: '某某教育基金会' },      // fallback for blank / missing record fields
  // strict: true,                          // every placeholder must have a non-empty value
  // skipErrors: true,                      // keep good documents, report failures in result.errors
});
// result.count, result.files[{ index, name, file, bytes, sha256, values }], result.errors, result.manifest
```

```bash
wordfold render-each certificate-template.docx 获奖名单.xlsx \
  --out-dir ./certificates --name '证书-${cert_no}-${name}.docx'
wordfold render-each certificate-template.docx 获奖名单.xlsx \
  --out-dir ./certificates --name '证书-${cert_no}-${name}.docx' --strict --skip-errors
```

**Reading Excel (`.xlsx` / `.xlsm`)**

`openXlsxTable(path, { sheet })` returns `{ sheet, sheets, header, rows }`; `sheet` is a 0-based index or a sheet name (default `0`) and `rows` is an async iterable of string arrays aligned to `header`.

- The first non-blank row is the header; names are trimmed and a blank header cell falls back to its column letter (`A`, `B`, …). Fully blank rows are skipped; values keep their spaces.
- Cells: shared strings (rich-text runs joined, phonetic `rPh` ignored), inline strings, numbers, booleans (`TRUE` / `FALSE`), error literals (`#N/A`), cached formula results. Dates/times stored as Excel serial numbers are converted: custom formats such as `yyyy"年"m"月"d"日"` → `2026年12月20日`, built-in short date → `2026-12-20`, `h:mm` → `12:00`; both the 1900 and 1904 date systems are handled.
- Not supported: evaluating formulas (no cached value → `""`), merged-cell geometry, `.xls` / `.xlsb` / `.ods` (rejected with a conversion hint), and number formats other than dates/times — a currency or percent cell yields its raw stored number (e.g. `1234.5`).
- The same reader feeds `wordfold render …` (the table-row loop) with `--sheet NAME|N`. CSV needs a header row; JSONL rows are objects. `split` still takes CSV/JSONL only.

**File names**

- `name` (CLI `--name`) is a pattern using `${field}` / `{{ field }}`, or a function `(record, index) => string`; default `document-${index}.docx`.
- `${index}` is 1-based and zero-padded to 4 digits (`0001`) unless the record has its own `index` field.
- Illegal characters (`\ / : * ? " < > |`, control characters) become `_`; leading dots and `..` are neutralised; Windows reserved names (`CON`, `NUL`, `COM1` …) are prefixed with `_`; base names over 100 characters are cut; `.docx` is appended when missing.
- Colliding names inside one batch get `-2`, `-3`, …; files are always written directly inside `outDir` (a pattern can never escape it).
- Existing files are replaced by default; `overwrite: false` / `--no-overwrite` throws `ERR_BATCH_EXISTS` instead.

**Failures**

- Missing field: non-strict writes `""` (a printed certificate must never show `${award}`); `strict: true` throws `ERR_TEMPLATE_MISSING_FIELD` with `err.recordIndex` (0-based) and `err.field`. An empty or whitespace-only cell counts as missing; blank record cells fall back to `vars` first.
- Fail-fast (default): on any error, every document written by this call and the manifest are removed and the error is rethrown. Pre-existing files that were overwritten are not restored.
- `skipErrors: true` / `--skip-errors`: keeps the good documents and reports `{ index, file, error: { code, message } }` in `result.errors` and the manifest; the CLI exits `1` if anything failed.
- A template without any placeholder throws `ERR_NO_TEMPLATE_FIELD`; an unsupported template throws `ERR_UNSUPPORTED_FORMAT` with a conversion hint.

**Manifest** — `outDir/manifest.json` (`manifest: false` / `--no-manifest` to skip; `format: "wordfold-batch/1"`):

```json
{
  "format": "wordfold-batch/1",
  "createdAt": "2026-12-31T17:31:09.003Z",
  "template": "cert-template.docx",
  "documents": 3,
  "fields": ["name", "competition", "award", "teacher", "date", "issuer", "cert_no"],
  "files": [
    { "index": 1, "file": "证书-A2026-0001-张伟.docx", "bytes": 69225, "sha256": "…",
      "values": { "name": "张伟", "award": "一等奖", "cert_no": "A2026-0001", "date": "2026年12月20日" } }
  ],
  "errors": []
}
```

**How much formatting survives?** The same rule as `renderTemplate()`: every package part without a placeholder is copied byte-for-byte (styles, theme, numbering, images, fonts, settings, document properties); in the parts that hold placeholders (main document, headers, footers, footnotes, endnotes) only the text inside `<w:t>` changes. `renderEach()` reads and compiles the template once, reuses the already-compressed bytes of the unchanged entries, and only renders + compresses the placeholder parts per record — every certificate is laid out exactly like the template.

In `test/batch.test.js` a certificate template (A4 landscape, double gold page border, logo and seal PNGs, red title, red bold name, red bold award, borderless 2×2 signature table whose cells contain placeholders, header and footer) rendered for 3 winners gives:

- entry order identical; of 21 package entries only `word/document.xml` and `word/footer1.xml` differ (the parts that hold placeholders). Logo/seal PNGs, styles, theme, settings are byte-identical.
- `w:pgBorders`, `w:tblBorders`, both `w:drawing` elements and every `<w:tr>` row are still there; the `<w:rPr>` of the placeholder runs (colour `B31B1E`, bold, size 32/48, letter spacing 60) is untouched.
- header and footer placeholders resolved, no `${…}` left anywhere, and another winner's name never appears.

**Speed and memory** (same machine as the benchmark below; 44.9 KB certificate template with two images, 1,000-row `.xlsx` list, 7 fields, 1,000 output documents):

| Tool | 1,000 certificates | Peak RSS | Output |
|---|---:|---:|---:|
| **wordfold `renderEach`** (CLI, default level 1) | **1.9 s** | **143 MiB** | 67 MB |
| wordfold `renderEach --level 6` | 3.0 s | 139 MiB | 55 MB |
| `python-docx` 1.2.0 (re-open template per record, replace, save) | 47.3 s | 288 MiB | 43 MB |

python-docx writes smaller files because it recompresses the whole package (zipfile default level), while wordfold defaults to fast level 1; use `--level 6` for a size closer to the original. `bench/batch.js` renders 1,000 documents from a generated template and reads every one back (1.3 s, 0 mismatches).

**Printing**: each output is a normal `.docx` (the sample template is one A4 landscape page) — print from Word/WPS, or convert the folder to PDF with `soffice --headless --convert-to pdf --outdir ./pdf ./certificates/*.docx` and print/send the PDFs. wordfold does not drive a printer or produce PDF itself.

### 8. Errors and unsupported formats

Reading never trusts the file extension. `detectFormat()` sniffs magic bytes, and zip packages are classified through their contents (`_rels/.rels` target, `[Content_Types]`, ODF `mimetype`):

```js
try {
  for await (const row of readRows('./something.docx')) { /* … */ }
} catch (err) {
  err.code;    // 'ERR_UNSUPPORTED_FORMAT'
  err.format;  // 'doc' | 'rtf' | 'html' | 'odt' | 'xlsx' | 'zip' | 'empty' | …
  err.message; // actionable, e.g. "legacy Word 97-2003 binary … Convert it once: soffice --headless --convert-to docx …"
}
```

- `.docm` is read like `.docx` (macro part ignored). `.docx` with `vbaProject.bin` is reported as `docm`.
- Rejected with conversion hints: `.doc` (OLE2), `.odt`, `.rtf`, HTML/WordML/XML renamed to `.doc(x)`, spreadsheets/presentations, plain zip, empty and binary files.
- Write errors: missing `out` / `outDir`, non-positive `rowsPerFile`, non-array row, invalid `columns`, unknown block type — all throw, and leave no partial output.

## CLI reference

```
wordfold split <input.csv|input.jsonl> [options]
  --out dir                 output directory (default: <input>-wordfold)
  --rows-per-file N         data rows per part (default 50000)
  --title T                 heading on every part
  --part-heading "Part {n}" per-part heading (overrides --title)
  --prefix P                file prefix (default "part-")
  --columns N               fixed column count
  --no-header               CSV has no header row (JSONL always uses object keys as header)
  --delimiter C             CSV delimiter (default "," or tab for .tsv)
  --format csv|jsonl        force input format (default: by extension)
  --level N                 deflate level 0–9 (default 1)

wordfold render <template.docx> [data.xlsx|data.csv|data.jsonl] --out <file.docx> [options]
  --table N                 table holding the prototype row (default: the table that has one)
  --row N                   0-based row index in that table (header row = 0); overrides auto-selection
  --sheet NAME|N            xlsx worksheet, index or name (default: first sheet)
  --vars JSON               scalar values for ${field} outside the loop row (body, headers, footers)
  --vars-file file          read the vars JSON object from a file
  --strict                  fail on unknown placeholders / missing record fields (default: leave literal / "")
  --delimiter C             CSV delimiter (default "," or tab for .tsv)
  --format xlsx|csv|jsonl   force input format (default: by extension / magic)
  --level N                 deflate level 0–9 (default 1)

wordfold render-each <template.docx> <data.xlsx|data.csv|data.jsonl> --out-dir dir [options]
  --name PATTERN            file name pattern, e.g. "证书-${cert_no}-${name}.docx" (default: document-${index}.docx)
  --sheet NAME|N            xlsx worksheet, index or name (default: first sheet)
  --vars JSON               fallback values for blank / missing record fields
  --vars-file file          read the vars JSON object from a file
  --strict                  every placeholder must resolve to a non-empty value
  --skip-errors             keep good documents, report failures in the manifest, exit 1 at the end
  --no-overwrite            refuse to replace existing files (ERR_BATCH_EXISTS)
  --no-manifest             do not write outDir/manifest.json
  --delimiter C             CSV delimiter (default "," or tab for .tsv)
  --format xlsx|csv|jsonl   force input format (default: by extension / magic)
  --level N                 deflate level 0–9 (default 1)

wordfold read <file.docx> [options]
  --table N                 print rows of table N as JSON arrays (default: print all block events)
  --limit N                 stop after N lines/events
  --text                    plain text output instead of JSON (headings as "# …", rows tab-separated)
  --empty                   include empty paragraphs (block mode)

wordfold tables <file.docx>           # lines: index<TAB>rows<TAB>columns
wordfold merge <manifest.json> <out.docx> [--no-page-break] [--no-verify]
wordfold verify <manifest.json> [--no-rows]
```

`verify` exits non-zero when any hash, size, row count or index is off. `read` prints the count summary on stderr so stdout stays machine-readable.

## Common recipes

**Generate parts from a database cursor, then verify:**

```js
const manifest = await writeSet(dbRows(), { outDir: './out', rowsPerFile: 50_000, header: HEADER });
const problems = await verifySet('./out/manifest.json');
if (problems.length) throw new Error(problems.join('\n'));
```

**Turn bad rows into an error receipt that points at the exact Word cell:**

```js
import { writeFileSync } from 'node:fs';
import { importSet, locateRow, loadManifest } from 'wordfold';

const manifestPath = './out/manifest.json';
const manifest = loadManifest(manifestPath);
const bad = [];
for await (const { index, values } of importSet(manifestPath)) {
  const reason = validate(values); // your rules
  if (!reason) continue;
  const { part, rowNumber } = locateRow(manifest, index);
  bad.push([index, part, rowNumber, reason, ...values]);
}
writeFileSync('errors.csv', bad.map((r) => r.map(csvCell).join(',')).join('\n'));
// part-0002.docx, row 17 = the exact table row a human can jump to in Word
```

**Extract a table from a document someone sent you (any .docx), as JSONL:**

```js
import { readRows } from 'wordfold';
for await (const { values } of readRows('./from-vendor.docx', { table: 0 })) {
  console.log(JSON.stringify(values));
}
```

**Convert any `.docx` into a wordfold document (drop text boxes, deleted revisions, keep text + tables):**

```js
import { readBlocks, writeDocx } from 'wordfold';
await writeDocx(readBlocks('./old.docx'), { out: './clean.docx' });
```

**Print certificates from an Excel list (one `.docx` per winner):**

```bash
# 1. design cert-template.docx in Word: ${name}, ${award}, ${cert_no}, ${date} anywhere, incl. headers/footers
# 2. 获奖名单.xlsx: first row = column names
wordfold render-each cert-template.docx 获奖名单.xlsx \
  --out-dir ./certificates --name '${cert_no}-${name}.docx' --strict --skip-errors
# 3. optional: turn the folder into PDFs for printing
soffice --headless --convert-to pdf --outdir ./pdf ./certificates/*.docx
```

```js
import { openXlsxTable, renderEach } from 'wordfold';
const list = await openXlsxTable('./获奖名单.xlsx', { sheet: '获奖名单' });
const res = await renderEach('./cert-template.docx', list.rows, {
  outDir: './certificates', columns: list.header, name: '${cert_no}-${name}.docx', strict: true,
});
if (res.errors.length) console.error('not printed:', res.errors.map((e) => e.index));
```

**Split, distribute 20 parts to 20 workers, re-import in any order:** each worker owns `manifest.parts[i]`; `importSet` is the ordered view; `locateRow` maps any global index back to the worker/part.

**Tune memory:** the writer flushes when its XML buffer reaches 256 KB; the reader's queue holds at most `highWater` (default 4000) events. On very large single rows, lower `highWater`. Node's reported RSS includes V8 GC headroom — heap usage stays flat, RSS plateaus a few hundred MB.

## Benchmark

Same machine, same data for every tool: macOS x64, 12 cores, 64 GB RAM; Node 22.23.4, Python 3.13, `docx` 9.23.0, `mammoth` 1.13.1, `python-docx` 1.2.0. Data shape: 6 columns (`id, user, city, email, amount, note`) with Chinese city names and one unique email per row. Peak RSS is `/usr/bin/time -l` maximum resident set size. Full report: `wordfold-compare-2026-12-31.md` and `wordfold-compare-scripts/` (kept in the workspace where this was built, not in this repo).

**Write 100,000 rows (one table)**

| Writer | Time | Peak RSS | Output |
|---|---:|---:|---:|
| **wordfold** | **2.19 s** | **128 MiB** | 2.7 MiB |
| `docx` 9.23.0 (in-memory AST) | 29.4 s | 3,508 MiB | 1.6 MiB |
| `python-docx` 1.2.0 | 657.2 s | 1,029 MiB | 1.6 MiB |

**Write 1,000,000 rows** — wordfold only, as a 20-part set (`rowsPerFile: 50_000`): **17.65 s, 174 MiB peak RSS**, 20 parts, 27.5 MiB total, 0 mismatches on read-back. The in-memory libraries cannot do this on a normal machine: `docx` needs ~3.5 GiB for 100k rows and its memory grows linearly with rows; `python-docx` likewise (and is ~200× slower than wordfold at 100k rows). Word itself could not open a single 1M-row file anyway: its text would exceed the 32 MB document-text limit.

**Read 100,000 rows (the same 2.7 MiB `.docx` written by wordfold), all 600,000 cells verified**

| Reader | Time | Peak RSS | Result |
|---|---:|---:|---|
| **wordfold** | **5.0 s** | **255 MiB** | 0 differences |
| `python-docx` 1.2.0 | 82.9 s | 1,153 MiB | 0 differences |
| `mammoth` 1.13.1 (Python, raw text) | 117.1 s | 3,873 MiB | text only, no rows |
| `mammoth` 1.13.1 (Node, raw text) | >5 min, heap OOM (RC=134) | 4,373 MiB | failed — no rows |

**wordfold set operations, 1,000,000 rows / 20 parts**

| Operation | Time | Peak RSS | Result |
|---|---:|---:|---|
| `writeSet` (20 parts) | 17.7 s | 174 MiB | 20 parts, 27.5 MiB |
| `importSet` (all 1M rows, every cell checked) | 36.2 s | 324 MiB | 1,000,000 rows, 0 mismatches |
| `mergeSet` (20 parts → one 27.4 MiB `.docx`) | 22.9 s | 291 MiB | 20 parts merged |
| `verifySet` (size + sha256 + full row recount) | 33.3 s | 330 MiB | 0 problems (0.26 s with `checkRows: false`) |

Reading 10× more rows did not multiply memory: 100k single file 255 MiB → 1M across 20 parts 324 MiB (the difference is V8 GC headroom, not retained data). Writing 1M rows uses 174 MiB vs 128 MiB for 100k.

**Batch certificates — 1,000 records → 1,000 `.docx`** (44.9 KB template with logo + seal images, 7 fields, 1,000-row `.xlsx` input)

| Tool | Time | Peak RSS | Output |
|---|---:|---:|---:|
| **wordfold `renderEach`** (CLI, level 1) | **1.9 s** | **143 MiB** | 67 MB |
| wordfold `renderEach --level 6` | 3.0 s | 139 MiB | 55 MB |
| `python-docx` 1.2.0 (per-record open + replace + save) | 47.3 s | 288 MiB | 43 MB |

Compared with python-docx, wordfold is ~25× faster and ~2× lighter here; python-docx's smaller output reflects zipfile's default compression level versus wordfold's level 1 default. The comparison is not about row volume — each certificate is a separate complete file — but about how often the layout is rebuilt. wordfold renders and compresses only the 2–3 placeholder-bearing XML parts per document and copies the already-compressed unchanged entries; python-docx parses the whole package (styles, images, theme) for every record.

Caveats: single machine, single data shape, default settings, no tuning of competitors. `docx` produces a smaller file because it uses compact runs and table styles; wordfold writes each cell with explicit borders and cell properties. mammoth extracts raw text (not table rows), so its numbers show the cost of a full in-memory conversion, not a like-for-like row reader — and the Node build could not finish this 100k-row file at all: V8's default heap is exhausted (`RC=134`); the Python build finished with almost 3.9 GiB RSS. Neither is a row-shaped API; they are included as the popular "just parse the .docx" baseline.

## Real-world conformance

- **Fixtures in `test/fixtures/`**: `python-docx.docx` (headings, paragraphs, table, multi-paragraph cell) and `libreoffice.docx` (HTML → LibreOffice Writer → docx). wordfold's paragraphs/headings/tables match python-docx's own view cell-for-cell; `npm test` asserts it.
- **Apache POI test corpus** (45 real `.docx`/`.docm` files, 1.1 MB, incl. `.docm`, content controls, fields, nested tables, ruby text, DTD with an external entity, tracked changes, cover pages): wordfold read **all 45 without error**; python-docx read 42 (it rejects `.docm` and crashed on one file). 29/45 matched python-docx exactly (paragraph text+level and tables). The 13 differences are all explained and intentional:
  - 10 files: python-docx skips content-control (`w:sdt`) content, `w:fldSimple` results or phonetic base text; wordfold keeps them (matching what Word displays).
  - 1 file: nested table text is flattened into the parent cell by wordfold, python-docx leaves the cell empty.
  - 1 file: a custom style with `w:outlineLvl` 0 (or a paragraph-level `w:outlineLvl`) is reported as a heading by wordfold; python-docx only recognises styles named "Heading N".
  - 1 file: external DTD entity (`&testent;` pointing at a URL) is kept as the literal text `&testent;` by wordfold — no external fetch, no XXE; python-docx truncated the text at that point.
- **Real Word**: files written by wordfold open in Microsoft Word 16.114 (macOS) with no repair prompt and no "Compatibility Mode" banner (`compatSetting compatibilityMode=15`); headings, table borders, repeated header rows, Chinese text, line breaks and tabs render correctly.
- **Batch certificates in real Word**: `test/fixtures/certificate-template.docx` (python-docx-authored: A4 landscape, double gold page border, 720×150 logo PNG, 280×280 seal PNG, red title, red bold name, red 24 pt award, borderless 2×2 signature table with `${teacher}` / `${date}` / `${issuer}` inside cells, header and footer with `${cert_no}`) rendered through `renderEach()` for 3 winners opens in Word 16.114 with no repair prompt and no Compatibility Mode banner (1 page, 122 characters), with the border, logo, red title, red name, award, seal and signature table exactly as designed; LibreOffice 25.2 converts the same file to a 1-page PDF, and python-docx reads back page size 29.7×21 cm, 2.2/1.6 cm margins, 2 inline images (7.2 cm and 2.9 cm), header/footer text and the table cells. `test/fixtures/winners-libreoffice.xlsx` (a workbook saved by LibreOffice) is read with its Chinese date format intact (`2026年12月20日`).
- **Template fidelity in real Word**: `test/fixtures/invoice-template.docx` (python-docx-authored: A4 with 2 cm margins, Microsoft YaHei body font, a custom table with a horizontally merged title row, shaded header row, shaded and 480-twip-tall data row, bold first cell, right-aligned price, red body run, header and footer with placeholders) rendered with 2 records and `vars` opens in Word 16.114 / LibreOffice 25.2 / python-docx 1.2.0 with all of that intact: the merged title row and summary row stay, the data row repeats with its shading, height, bold and alignment, header/footer placeholders are filled, the red run keeps its colour, and every package part without a placeholder is byte-identical to the template. `test/fidelity.test.js` asserts each of these properties.
- **LibreOffice 25.2**: opens wordfold parts and merged documents; `soffice --convert-to txt` of a merged 3-part set returns exactly 1,050 data rows in order.
- **Writer correctness**: every zip entry uses a standard local header (no data descriptors); 1,000,000-row set round-trips through `importSet` with 0 mismatches, cross-read in LibreOffice and the merged file is re-read by wordfold.

## What's in the box

```
src/
  writer.js     DocxWriter, writeDocx, writeTableDoc (streaming document.xml + package parts)
  reader.js     readBlocks, readRows, readParagraphs, listTables, materialize (streaming XML tokenizer)
  set.js        writeSet, importSet, verifySet, locateRow, loadManifest, mergeSet, sha256File
  template.js   compileRow, renderTemplate (streaming template row loop, in-place scalars in body/headers/footers, split-run repair)
  batch.js      renderEach (one complete .docx per record: template compiled once, file naming, manifest, strict/skipErrors)
  xlsx.js       openXlsxTable, readWorkbookInfo (streaming worksheet reader: shared/inline strings, dates, sheet selection)
  sniff.js      detectFormat (magic bytes + zip/rels/ODF classification) and error messages
  zip.js        ZipWriter, scanZip, readZipEntryText (streaming, standard headers)
  xml.js        escapeXml, decodeXml, decodeText, getAttr
  csv.js        parseCsv
  index.js      public exports
bin/wordfold.js CLI: split, render, render-each, read, tables, merge, verify
test/           unit, real-world fixtures, CLI, fidelity, batch and xlsx tests (node --test)
bench/bench.js  N-row write/verify/import/merge benchmark
bench/render.js N-record template row loop benchmark
bench/batch.js  N-record one-document-per-record batch benchmark
```

## Honest limitations (v0.4)

- **wordfold's own writer is values only.** `writeTableDoc` / `writeSet` emit plain paragraphs, headings (`Heading1`–`Heading6`, `Title`), page breaks and bordered tables — no images, headers/footers, footnotes, comments, lists/numbering, hyperlinks, TOC fields, colours, column widths, merged cells or custom styles. If the document has a designed look, start from a template and use `renderTemplate()`: everything you drew is kept, and only placeholder text is replaced (plain text only — no images, rich text or formulas chosen by the data).
- **Merging is wordfold-only.** `mergeSet` concatenates the bodies of parts written by wordfold (which share one `styles.xml`). It does not reconcile numbering, styles or media of arbitrary Word files. Merging documents from different sources is a different problem (altChunk, style remapping, rId collisions) and is out of scope.
- **Template rendering is deliberately small.** `renderTemplate()` repeats **one** table row per document (pick it with `row`, mark it with `${#rows}`, or let the most-placeholder row win). No conditionals, nested loops, filters, computed totals or expressions — `${field}` and dotted paths only. Placeholders are matched inside `<w:t>` text runs, so values live in field codes (`w:instrText`), alt text, comments or attribute values are not touched. A prototype row with vertical merges (`w:vMerge`) is rejected; horizontal merges (`w:gridSpan`) are cloned fine. Template + split into parts is not wired together yet: `renderTemplate()` writes a single `.docx` (keep it under Word's 32 MB text limit; for 1M rows use `writeSet`, or render chunk by chunk yourself), and `mergeSet` cannot merge template outputs that carry different headers/footers/images.
- **Batch rendering (`renderEach`) is one template, one document per record.** No per-record PDF/printing and no multi-template jobs; it does not merge the outputs (`mergeSet` only merges wordfold row sets). Template entries are held in memory for the duration of the call — memory is O(template size + one record), independent of the record count, but a template carrying very large embedded media raises that baseline. `strict` treats empty/whitespace cells as missing (a blank Excel cell is not a filled placeholder); there is no way to say "blank is OK for this field" other than turning `strict` off. Existing files are overwritten by default, and a failed strict run removes only what that call wrote. `manifest.json` in `outDir` is overwritten when present (the previous manifest is replaced).
- **Excel reading is table reading, not a spreadsheet engine.** One worksheet per call (`sheet`), first non-blank row as header, string results only: formulas are not evaluated (cached value or `""`), merged cells are ignored, only date/time number formats are interpreted (currency/percent/fraction formats return the raw number), `.xls`/`.xlsb`/`.ods` are rejected. Shared strings and cell styles are loaded whole (bounded by the workbook's shared-string table, normally small); the worksheet itself streams row by row.
- **Reading flattens structure.** Cells become strings (newlines for paragraphs/breaks), nested tables are flattened, images/objects are ignored, text boxes and `mc:AlternateContent` are skipped. There is no cell formatting, no merged-cell geometry, no section/header/footer access, no revision tracking metadata.
- **Heading detection has a heuristic.** Styles with an outline level (or paragraph-level outline levels, common on cover pages) are reported as headings even if the style is not called "Heading N". Pass your own filter over `style` if that is not what you want.
- **Single part must stay under 4 GB** (32-bit zip, no Zip64) and under Word's own 512 MB / 32 MB-text limits. Keep parts at ~50k rows (a few MB of text) for Word to open comfortably; that is the point of `writeSet`.
- **Writer is single-threaded** and roughly 55k rows/s for 6 short columns on this machine. 100M rows needs your own partitioning across processes; the manifest format already lets you address rows globally.
- **Not on npm/Packagist yet**; only Node (a PHP port is not written). WPS and Windows Word were not tested; macOS Word 16.114, LibreOffice 25.2 and python-docx 1.2.0 were.
- **Cross-file interop**: the manifest is `wordfold/1`; it is unrelated to `sheetfold/1` (different `format`, different parts). Only the zip/XML primitives are shared.

## Development

```bash
npm install          # fflate only
npm test             # 70 tests, no test framework beyond node:test
node bench/bench.js 100000 50000   # write 100k rows as 2 parts, verify, import, merge, read
node bench/bench.js 1000000 50000  # 1M rows as 20 parts
node bench/render.js 100000        # render a template with 100k records, verify every row
node bench/batch.js 1000           # render one .docx per record (1,000 documents), verify each
```

Fixtures in `test/fixtures/` were produced by `python-docx` 1.2.0 and LibreOffice 25.2 (HTML → docx). The corpus differential run against Apache POI test-data is described above; the POI files are not vendored.

## License

MIT

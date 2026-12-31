# wordfold

Bounded-memory **.docx streaming** for Node.js: write huge Word documents (hundreds of thousands of table rows) without the process growing, read any `.docx` back as a stream of paragraphs and table rows, **render a Word template by repeating one placeholder table row per dataset record**, **split** a large document set into parts with a manifest, and **merge** the parts back — all with flat memory.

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

Template engines for Word (`docxtemplater`, `python-docx-template`, PHPWord `cloneRow`, docx-templates) loop a table row by cloning its `<w:tr>` — the only way Word can repeat records in a table. They do it **in memory** (whole document parsed or cloned) and usually need the row count up front. `renderTemplate()` takes the same idea but streams the template: one prototype row is compiled once, records are pulled lazily from any iterable/async iterable, and every other package part (styles, headers, footers, images, theme) is copied through untouched.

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

```bash
wordfold split big.csv --out ./out --rows-per-file 50000 --title "Q4 report"
wordfold verify ./out/manifest.json
wordfold tables ./out/part-0001.docx
wordfold read ./out/part-0001.docx --table 0 --limit 5
wordfold merge ./out/manifest.json ./merged.docx
wordfold render invoice-template.docx orders.csv --out invoice.docx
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

### 6. Render a Word template: repeat one table row per record

Design the template in Word (or LibreOffice): put a table in it, keep the header row(s) as plain text, and write `${field}` or `{{ field }}` in one row — that is the prototype row:

| Name | Qty | Price |
|---|---|---|
| `${name}` | `${qty}` | `{{ price }}` |

```js
import { renderTemplate } from 'wordfold';

const result = await renderTemplate('./invoice-template.docx', records, {
  out: './invoice.docx',
  table: 0,      // optional; default is the first table row with a placeholder
  strict: false, // true -> throw when a record lacks a field
});
// result.rows === how many rows were emitted
```

```bash
wordfold render invoice-template.docx orders.csv --out invoice.docx
wordfold render invoice-template.docx data.jsonl --out invoice.docx --table 0 --strict
```

Rules and behaviour:

- **The first table row containing a placeholder** (in `table`, if given) is replaced by one cloned row per record; the prototype row itself is not emitted. With an empty dataset the row is simply removed; the header stays. Other rows — before and after — are copied unchanged.
- **Placeholders may be split across Word runs.** If Word stored `${name}` as `<w:t>${na</w:t>` + `<w:t>me}</w:t>` (it does this when part of the text has different formatting, spell-check marks, etc.), wordfold joins the text of a paragraph/cell, replaces the token, and puts the value in the run where the placeholder starts (so that run's formatting is kept). Placeholders never span cells or paragraphs.
- **Everything else in the template is copied byte-for-byte**: `styles.xml`, header/footer parts, images, theme, numbering, settings. If your template opens without "Compatibility Mode" in Word, output does too.
- **Field lookup**: record properties (`name`), dotted paths (`user.address.city`), or column indices when records are arrays and `columns: ['name', 'qty', …]` is given. Missing / `null` fields render as `""` unless `strict: true` (then `ERR_TEMPLATE_MISSING_FIELD`). Values are converted with `String()` (`Date` → ISO, other objects → JSON).
- **Values are plain text**: XML-escaped; `\n` becomes `<w:br/>`, `\t` becomes `<w:tab/>`.
- **Errors**: `ERR_NO_TEMPLATE_ROW` when no row has a placeholder (message names the table if `table` was set), `ERR_TEMPLATE_MISSING_FIELD` in strict mode, `ERR_TEMPLATE_ROW` for a truncated document part. On any error the output file is removed and no temporary files are left.
- **Bounded memory**: the template's `document.xml` is scanned once in 32 KB chunks holding at most one row; rendered rows are pulled lazily and flushed through a ~1 MB output window. 100,000 records × 6 columns render in **1.7 s / 196 MiB** (peak RSS, single output) with 0 mismatches on read-back — see `bench/render.js`.

Compared with PHPWord's `cloneRow()`: no need to know the row count up front, no `${field#1}…${field#N}` second pass, no whole-document string in memory, and it works on any table row regardless of how Word split the runs. Compared with docxtemplater / python-docx-template: only table-row loops — no conditionals, nested loops or filters (see limitations).

### 7. Errors and unsupported formats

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

wordfold render <template.docx> <data.csv|data.jsonl> --out <file.docx> [options]
  --table N                 table holding the placeholder row (default: first table with one)
  --strict                  fail when a record lacks a field (default: "")
  --delimiter C             CSV delimiter (default "," or tab for .tsv)
  --format csv|jsonl        force input format (default: by extension)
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

Caveats: single machine, single data shape, default settings, no tuning of competitors. `docx` produces a smaller file because it uses compact runs and table styles; wordfold writes each cell with explicit borders and cell properties. mammoth extracts raw text (not table rows), so its numbers show the cost of a full in-memory conversion, not a like-for-like row reader — and the Node build could not finish this 100k-row file at all: V8's default heap is exhausted (`RC=134`); the Python build finished with almost 3.9 GiB RSS. Neither is a row-shaped API; they are included as the popular "just parse the .docx" baseline.

## Real-world conformance

- **Fixtures in `test/fixtures/`**: `python-docx.docx` (headings, paragraphs, table, multi-paragraph cell) and `libreoffice.docx` (HTML → LibreOffice Writer → docx). wordfold's paragraphs/headings/tables match python-docx's own view cell-for-cell; `npm test` asserts it.
- **Apache POI test corpus** (45 real `.docx`/`.docm` files, 1.1 MB, incl. `.docm`, content controls, fields, nested tables, ruby text, DTD with an external entity, tracked changes, cover pages): wordfold read **all 45 without error**; python-docx read 42 (it rejects `.docm` and crashed on one file). 29/45 matched python-docx exactly (paragraph text+level and tables). The 13 differences are all explained and intentional:
  - 10 files: python-docx skips content-control (`w:sdt`) content, `w:fldSimple` results or phonetic base text; wordfold keeps them (matching what Word displays).
  - 1 file: nested table text is flattened into the parent cell by wordfold, python-docx leaves the cell empty.
  - 1 file: a custom style with `w:outlineLvl` 0 (or a paragraph-level `w:outlineLvl`) is reported as a heading by wordfold; python-docx only recognises styles named "Heading N".
  - 1 file: external DTD entity (`&testent;` pointing at a URL) is kept as the literal text `&testent;` by wordfold — no external fetch, no XXE; python-docx truncated the text at that point.
- **Real Word**: files written by wordfold open in Microsoft Word 16.114 (macOS) with no repair prompt and no "Compatibility Mode" banner (`compatSetting compatibilityMode=15`); headings, table borders, repeated header rows, Chinese text, line breaks and tabs render correctly.
- **LibreOffice 25.2**: opens wordfold parts and merged documents; `soffice --convert-to txt` of a merged 3-part set returns exactly 1,050 data rows in order.
- **Writer correctness**: every zip entry uses a standard local header (no data descriptors); 1,000,000-row set round-trips through `importSet` with 0 mismatches, cross-read in LibreOffice and the merged file is re-read by wordfold.

## What's in the box

```
src/
  writer.js     DocxWriter, writeDocx, writeTableDoc (streaming document.xml + package parts)
  reader.js     readBlocks, readRows, readParagraphs, listTables, materialize (streaming XML tokenizer)
  set.js        writeSet, importSet, verifySet, locateRow, loadManifest, mergeSet, sha256File
  template.js   compileRow, renderTemplate (streaming template row loop with split-run repair)
  sniff.js      detectFormat (magic bytes + zip/rels/ODF classification) and error messages
  zip.js        ZipWriter, scanZip, readZipEntryText (streaming, standard headers)
  xml.js        escapeXml, decodeXml, decodeText, getAttr
  csv.js        parseCsv
  index.js      public exports
bin/wordfold.js CLI: split, render, read, tables, merge, verify
test/           unit, real-world fixtures, CLI tests (node --test)
bench/bench.js  N-row write/verify/import/merge benchmark
bench/render.js N-record template row loop benchmark
```

## Honest limitations (v0.2)

- **Values only.** wordfold's own writer emits plain paragraphs, headings (`Heading1`–`Heading6`, `Title`), page breaks and bordered tables. No images, headers/footers, footnotes, comments, lists/numbering, hyperlinks, TOC fields, colours, column widths, merged cells, or custom styles in the output. For a designed document use `renderTemplate()` with a template you made in Word: it keeps the template's styles, header/footer and images, but a placeholder only ever becomes plain text (no images, rich text, formulas or formatting chosen by the data).
- **Merging is wordfold-only.** `mergeSet` concatenates the bodies of parts written by wordfold (which share one `styles.xml`). It does not reconcile numbering, styles or media of arbitrary Word files. Merging documents from different sources is a different problem (altChunk, style remapping, rId collisions) and is out of scope.
- **Template loops are deliberately small.** `renderTemplate()` repeats **one** table row per document — the first row that contains a placeholder (use `table` to pick a table). No conditionals, nested loops, filters, totals, or placeholders outside the loop row (including headers/footers) — those are left as-is. `mergeSet` cannot merge arbitrary template outputs, and template + split into parts is not wired together yet: `renderTemplate()` writes a single `.docx` (keep it under Word's 32 MB text limit; for 1M rows use `writeSet` or render per chunk yourself). A placeholder is replaced by text only; the output keeps the template's own formatting elsewhere.
- **Reading flattens structure.** Cells become strings (newlines for paragraphs/breaks), nested tables are flattened, images/objects are ignored, text boxes and `mc:AlternateContent` are skipped. There is no cell formatting, no merged-cell geometry, no section/header/footer access, no revision tracking metadata.
- **Heading detection has a heuristic.** Styles with an outline level (or paragraph-level outline levels, common on cover pages) are reported as headings even if the style is not called "Heading N". Pass your own filter over `style` if that is not what you want.
- **Single part must stay under 4 GB** (32-bit zip, no Zip64) and under Word's own 512 MB / 32 MB-text limits. Keep parts at ~50k rows (a few MB of text) for Word to open comfortably; that is the point of `writeSet`.
- **Writer is single-threaded** and roughly 55k rows/s for 6 short columns on this machine. 100M rows needs your own partitioning across processes; the manifest format already lets you address rows globally.
- **Not on npm/Packagist yet**; only Node (a PHP port is not written). WPS and Windows Word were not tested; macOS Word 16.114, LibreOffice 25.2 and python-docx 1.2.0 were.
- **Cross-file interop**: the manifest is `wordfold/1`; it is unrelated to `sheetfold/1` (different `format`, different parts). Only the zip/XML primitives are shared.

## Development

```bash
npm install          # fflate only
npm test             # 45 tests, no test framework beyond node:test
node bench/bench.js 100000 50000   # write 100k rows as 2 parts, verify, import, merge, read
node bench/bench.js 1000000 50000  # 1M rows as 20 parts
node bench/render.js 100000        # render a template with 100k records, verify every row
```

Fixtures in `test/fixtures/` were produced by `python-docx` 1.2.0 and LibreOffice 25.2 (HTML → docx). The corpus differential run against Apache POI test-data is described above; the POI files are not vendored.

## License

MIT

// Bounded-memory docx writer.
//
// Everything is serialized straight into the deflated `word/document.xml` zip entry: a row
// is built as one small string, appended to a ~256 KB buffer and flushed. Nothing keeps a
// reference to earlier content, so memory stays flat whether the document has 10 rows or
// 10 million.
//
// Scope (same philosophy as sheetfold): values only — headings, paragraphs, page breaks and
// tables. No styles beyond the built-in heading levels, no images, no headers/footers.

import { rmSync } from 'node:fs';
import { ZipWriter } from './zip.js';
import { escapeXml } from './xml.js';

export const VERSION = '0.1.0';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const FLUSH_AT = 1 << 18;
// A4 with 1 inch margins: 11906 - 2 * 1440 = 9026 twips of usable width.
const USABLE_WIDTH = 9026;
const PAGE_WIDTH = 11906;
const PAGE_HEIGHT = 16838;

const CONTENT_TYPES_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
  '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
  '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
  '</Types>';

const ROOT_RELS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  '</Relationships>';

const DOCUMENT_RELS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
  '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
  '</Relationships>';

// compatSetting compatibilityMode=15 tells Word this is a Word 2013+ document, so it opens
// without the "Compatibility Mode" banner.
const SETTINGS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<w:settings xmlns:w="${W_NS}">` +
  '<w:zoom w:percent="100"/><w:defaultTabStop w:val="420"/><w:characterSpacingControl w:val="doNotCompress"/>' +
  '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' +
  '<w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/>' +
  '</w:settings>';

function headingStyle(level, size, before, after) {
  return (
    `<w:style w:type="paragraph" w:styleId="Heading${level}">` +
    `<w:name w:val="heading ${level}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
    `<w:pPr><w:keepNext/><w:spacing w:before="${before}" w:after="${after}"/><w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
    `<w:rPr><w:b/><w:bCs/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>` +
    '</w:style>'
  );
}

const STYLES_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<w:styles xmlns:w="${W_NS}">` +
  '<w:docDefaults><w:rPrDefault><w:rPr>' +
  '<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun" w:cs="Times New Roman"/>' +
  '<w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>' +
  '</w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="80" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
  '</w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  headingStyle(1, 32, 240, 120) +
  headingStyle(2, 28, 200, 100) +
  headingStyle(3, 24, 160, 80) +
  headingStyle(4, 22, 120, 60) +
  headingStyle(5, 21, 120, 60) +
  headingStyle(6, 21, 120, 60) +
  '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/>' +
  '<w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:after="160"/></w:pPr>' +
  '<w:rPr><w:b/><w:bCs/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>' +
  '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/>' +
  '<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/>' +
  '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar>' +
  '<w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>' +
  '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/>' +
  '</w:tblCellMar></w:tblPr></w:style>' +
  '</w:styles>';

export const DOC_PROLOG =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>`;

export const DOC_EPILOG =
  `<w:sectPr><w:pgSz w:w="${PAGE_WIDTH}" w:h="${PAGE_HEIGHT}"/>` +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
  '</w:sectPr></w:body></w:document>';

/** Write the small package parts that precede word/document.xml. */
export function writePackageHeader(zip) {
  zip.writeText('[Content_Types].xml', CONTENT_TYPES_XML);
  zip.writeText('_rels/.rels', ROOT_RELS_XML);
  zip.writeText('word/_rels/document.xml.rels', DOCUMENT_RELS_XML);
  zip.writeText('word/styles.xml', STYLES_XML);
  zip.writeText('word/settings.xml', SETTINGS_XML);
}

const XML_INVALID = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;

function cleanText(value) {
  const text = value === null || value === undefined ? '' : typeof value === 'string' ? value : String(value);
  return text.replace(XML_INVALID, '');
}

/**
 * Serialize text into one or more runs. `\n` becomes <w:br/>, `\t` becomes <w:tab/> and runs
 * of text become <w:t xml:space="preserve">. Surrogate pairs and CJK pass through unchanged.
 */
function runsXml(text, { bold = false, italic = false } = {}) {
  if (text === '') return '';
  const rPr = `${bold ? '<w:b/><w:bCs/>' : ''}${italic ? '<w:i/><w:iCs/>' : ''}`;
  const open = rPr ? `<w:r><w:rPr>${rPr}</w:rPr>` : '<w:r>';
  let out = '';
  let buf = '';
  let hasBreak = false;
  const flushText = () => {
    if (buf !== '') {
      out += `${open}<w:t xml:space="preserve">${escapeXml(buf)}</w:t></w:r>`;
      buf = '';
      hasBreak = false;
    }
  };
  for (const ch of text) {
    if (ch === '\n') {
      flushText();
      out += '<w:r><w:br/></w:r>';
    } else if (ch === '\r') {
      // swallow CR, the following LF becomes the break
    } else if (ch === '\t') {
      flushText();
      out += `${open}<w:tab/></w:r>`;
    } else {
      buf += ch;
    }
  }
  flushText();
  return out;
}

function paragraphXml(text, { style, bold, italic } = {}) {
  const runs = runsXml(text, { bold, italic });
  const pStyle = style ? `<w:pPr><w:pStyle w:val="${escapeXml(style)}"/></w:pPr>` : '';
  if (!runs && !pStyle) return '<w:p/>';
  return `<w:p>${pStyle}${runs}</w:p>`;
}

function cellXml(value) {
  const text = cleanText(value);
  if (text === '') return '<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p/></w:tc>';
  return `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/></w:tcPr><w:p>${runsXml(text)}</w:p></w:tc>`;
}

function rowXml(values, { columns, header = false } = {}) {
  const width = Math.max(values.length, columns || 0);
  let cells = '';
  for (let i = 0; i < width; i++) cells += cellXml(i < values.length ? values[i] : '');
  if (cells === '') cells = cellXml('');
  const trPr = header ? '<w:trPr><w:tblHeader/></w:trPr>' : '';
  return `<w:tr>${trPr}${cells}</w:tr>`;
}

const TABLE_BORDERS =
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
    .join('') +
  '</w:tblBorders>';

function tablePrologXml(columns) {
  const n = Math.max(1, columns | 0);
  const width = Math.max(1, Math.floor(USABLE_WIDTH / n));
  let grid = '';
  for (let i = 0; i < n; i++) grid += `<w:gridCol w:w="${width}"/>`;
  return (
    '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>' +
    TABLE_BORDERS +
    '<w:tblLayout w:type="autofit"/>' +
    '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>' +
    `</w:tblPr><w:tblGrid>${grid}</w:tblGrid>`
  );
}

/**
 * Low-level streaming docx writer. Call begin(), add content, then end().
 * `end()` returns `{ file, bytes, sha256, blocks, paragraphs, headings, tables, rows }`.
 */
export class DocxWriter {
  constructor(file, { compress = true, level = 1, mtime } = {}) {
    this.file = file;
    this.zip = new ZipWriter(file, { compress, level, mtime });
    this.stats = { blocks: 0, paragraphs: 0, headings: 0, tables: 0, rows: 0 };
    this.pending = '';
    this.push = null;
    this.opened = false;
    this.table = null;
    this.finished = false;
  }

  begin() {
    if (this.opened) throw new Error('wordfold: writer already started');
    if (this.finished) throw new Error('wordfold: writer already closed');
    this.opened = true;
    writePackageHeader(this.zip);
    this.push = this.zip.beginEntry('word/document.xml');
    this.pending = DOC_PROLOG;
    return this;
  }

  #emit(xml) {
    if (!this.opened || this.finished) throw new Error('wordfold: writer is not open');
    this.pending += xml;
    if (this.pending.length >= FLUSH_AT) {
      this.push(this.pending, false);
      this.pending = '';
    }
  }

  heading(text, level = 1) {
    const lvl = Math.min(6, Math.max(1, Number.isInteger(level) ? level : 1));
    this.#emit(paragraphXml(cleanText(text), { style: `Heading${lvl}` }));
    this.stats.blocks++;
    this.stats.headings++;
    return this;
  }

  paragraph(text, { style, bold = false, italic = false } = {}) {
    const value = cleanText(text);
    this.#emit(paragraphXml(value, { style, bold, italic }));
    this.stats.blocks++;
    this.stats.paragraphs++;
    return this;
  }

  pageBreak() {
    this.#emit('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
    this.stats.blocks++;
    return this;
  }

  /**
   * Start a table. The table XML is only emitted once the first row (or the header) arrives,
   * so `columns` may be left out: it then falls back to header.length, then first row length.
   */
  beginTable({ columns, header, repeatedHeader = true } = {}) {
    if (this.table) throw new Error('wordfold: a table is already open');
    if (columns !== undefined && (!Number.isInteger(columns) || columns < 1)) {
      throw new Error('wordfold: table columns must be a positive integer');
    }
    if (header !== undefined && header !== null && !Array.isArray(header)) {
      throw new TypeError('wordfold: table header must be an array');
    }
    this.table = {
      columns: columns ?? null,
      headerRows: header && header.length ? header : null,
      repeatedHeader,
      opened: false,
      rows: 0,
    };
    return this;
  }

  #openTable() {
    const table = this.table;
    if (table.opened) return;
    if (table.columns == null) {
      table.columns = table.headerRows ? table.headerRows.length : 1;
    }
    this.#emit(tablePrologXml(table.columns));
    table.opened = true;
    if (table.headerRows) {
      this.#emit(rowXml(table.headerRows.map(cleanText), { columns: table.columns, header: table.repeatedHeader }));
    }
  }

  /** Append one data row. `values` must be an array (numbers/booleans/dates are stringified). */
  row(values) {
    if (!this.table) throw new Error('wordfold: row() called outside a table');
    if (!Array.isArray(values)) throw new TypeError('wordfold: a row must be an array of cell values');
    if (!this.table.opened) {
      if (this.table.columns == null) this.table.columns = Math.max(1, values.length);
      this.#openTable();
    }
    this.#emit(rowXml(values, { columns: this.table.columns }));
    this.table.rows++;
    this.stats.rows++;
    return this;
  }

  endTable() {
    const table = this.table;
    if (!table) return this;
    if (!table.opened) {
      if (!table.headerRows) {
        this.table = null;
        return this;
      }
      this.#openTable();
    }
    // Word expects a paragraph after a table; an empty one keeps the next table/heading apart.
    this.#emit('</w:tbl><w:p/>');
    this.table = null;
    this.stats.tables++;
    return this;
  }

  end() {
    if (this.finished) return this.zip.summary();
    if (!this.opened) throw new Error('wordfold: writer was never started');
    this.endTable();
    this.#emit(DOC_EPILOG);
    this.push(this.pending, true);
    this.pending = '';
    this.finished = true;
    const result = this.zip.end();
    return { ...result, ...this.stats };
  }

  /** Abort the write and remove the partial file, so no half-written docx is left behind. */
  abort() {
    if (this.finished) return;
    this.finished = true;
    try {
      this.zip.abort();
    } finally {
      try {
        rmSync(this.file, { force: true });
      } catch {
        /* ignore */
      }
    }
  }
}

function toAsync(iterable) {
  if (iterable && typeof iterable[Symbol.asyncIterator] === 'function') return iterable;
  if (iterable && typeof iterable[Symbol.iterator] === 'function') {
    return (async function* () {
      for (const item of iterable) yield item;
    })();
  }
  throw new TypeError('wordfold: expected an iterable or async iterable');
}

/**
 * Write a docx from a stream of blocks.
 *
 * Block shapes (a block stream may mix them freely):
 *   { type: 'heading', text, level? }                      heading level 1-6
 *   { type: 'paragraph', text, style?, bold?, italic? }
 *   { type: 'pagebreak' }
 *   { type: 'table', header?, columns?, rows }             rows: iterable / async iterable of arrays
 *   { type: 'tableStart', header?, columns? }  ...  { type: 'row', values }  ...  { type: 'tableEnd' }
 *
 * The flat tableStart/row/tableEnd form is exactly what readBlocks() emits, so
 * `writeDocx(readBlocks(src), { out })` is a streaming copy.
 *
 * @param {Iterable|AsyncIterable} blocks
 * @param {{ out: string, compress?: boolean, level?: number }} options
 */
export async function writeDocx(blocks, options = {}) {
  const { out, compress = true, level = 1, mtime } = options;
  if (!out) throw new Error('wordfold: writeDocx requires an `out` file path');
  const writer = new DocxWriter(out, { compress, level, mtime });
  let ok = false;
  try {
    writer.begin();
    for await (const block of toAsync(blocks)) {
      if (!block || typeof block !== 'object') throw new TypeError('wordfold: each block must be an object');
      switch (block.type) {
        case 'heading':
          writer.heading(block.text, block.level ?? 1);
          break;
        case 'paragraph':
          writer.paragraph(block.text, { style: block.style, bold: block.bold, italic: block.italic });
          break;
        case 'pagebreak':
          writer.pageBreak();
          break;
        case 'table': {
          if (block.rows === undefined || block.rows === null) throw new TypeError('wordfold: a table block needs `rows`');
          writer.beginTable({ columns: block.columns, header: block.header, repeatedHeader: block.repeatedHeader });
          for await (const values of toAsync(block.rows)) writer.row(values);
          writer.endTable();
          writer.stats.blocks++;
          break;
        }
        case 'tableStart':
          writer.beginTable({ columns: block.columns, header: block.header, repeatedHeader: block.repeatedHeader });
          writer.stats.blocks++;
          break;
        case 'row':
          writer.row(block.values);
          break;
        case 'tableEnd':
          writer.endTable();
          break;
        default:
          throw new Error(`wordfold: unknown block type "${block.type}"`);
      }
    }
    const result = writer.end();
    ok = true;
    return result;
  } finally {
    if (!ok) writer.abort();
  }
}

/**
 * Write a single table document: optional title heading, optional header row, then rows.
 *
 * @param {Iterable|AsyncIterable<Array>} rows
 * @param {{ out: string, header?: string[], title?: string, titleLevel?: number, columns?: number,
 *           compress?: boolean, level?: number, mtime?: Date }} options
 */
export async function writeTableDoc(rows, options = {}) {
  const { out, header, title, titleLevel = 1, columns, compress = true, level = 1, mtime } = options;
  if (!out) throw new Error('wordfold: writeTableDoc requires an `out` file path');
  async function* blocks() {
    if (title !== undefined && title !== null && title !== '') yield { type: 'heading', level: titleLevel, text: title };
    yield {
      type: 'table',
      header: header && header.length ? header : undefined,
      columns: columns ?? (header && header.length ? header.length : undefined),
      rows,
    };
  }
  return writeDocx(blocks(), { out, compress, level, mtime });
}

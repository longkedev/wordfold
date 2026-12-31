// Streaming docx reader.
//
// `word/document.xml` is inflated chunk by chunk and fed through a small XML tokenizer that
// tracks just enough structure (body → table → row → cell → paragraph → run text) to emit
// blocks as they complete. Nothing accumulates the document: a paragraph is released the
// moment its </w:p> arrives, a table row the moment its </w:tr> arrives. Works on any
// standard docx (Word, WPS, LibreOffice, python-docx, docx-js, Google Docs), not only files
// written by wordfold.

import { closeSync, mkdtempSync, openSync, readFileSync, rmSync, writeSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join, posix } from 'node:path';
import { scanZip, readZipEntryText } from './zip.js';
import { decodeXml, getAttr } from './xml.js';
import { detectFormat, isSupportedFormat, unsupportedFormatMessage } from './sniff.js';

const decoder = new TextDecoder('utf-8');

/** Throw a clear, actionable error unless `filePath` is a real .docx/.docm package. */
export function assertSupported(filePath) {
  const format = detectFormat(filePath);
  if (!isSupportedFormat(format)) {
    const err = new Error(unsupportedFormatMessage(filePath, format));
    err.code = 'ERR_UNSUPPORTED_FORMAT';
    err.format = format;
    throw err;
  }
  return format;
}

/** Turn a path / Buffer / Blob / stream into a file path we can re-read. */
export async function materialize(input) {
  if (typeof input === 'string') {
    readFileSync(input, { flag: 'r' }); // fail early with a clear error
    assertSupported(input);
    return { path: input, cleanup: () => {} };
  }
  const tmpDir = mkdtempSync(join(tmpdir(), 'wordfold-input-'));
  const path = join(tmpDir, 'input.docx');
  const cleanup = () => rmSync(tmpDir, { recursive: true, force: true });
  const fd = openSync(path, 'w');
  try {
    if (Buffer.isBuffer(input) || input instanceof Uint8Array) {
      writeSync(fd, input);
    } else if (input && typeof input.arrayBuffer === 'function') {
      writeSync(fd, new Uint8Array(await input.arrayBuffer()));
    } else if (input && typeof input[Symbol.asyncIterator] === 'function') {
      for await (const chunk of input) writeSync(fd, typeof chunk === 'string' ? Buffer.from(chunk) : chunk);
    } else if (input && typeof input[Symbol.iterator] === 'function') {
      for (const chunk of input) writeSync(fd, typeof chunk === 'string' ? Buffer.from(chunk) : chunk);
    } else {
      throw new TypeError('wordfold: input must be a file path, Buffer, Blob, or readable stream');
    }
  } catch (err) {
    closeSync(fd);
    cleanup();
    throw err;
  }
  closeSync(fd);
  try {
    assertSupported(path);
  } catch (err) {
    cleanup();
    throw err;
  }
  return { path, cleanup };
}

function normPath(p) {
  return p.replace(/\\/g, '/').replace(/^\/+/, '');
}

function relTargets(xml) {
  const out = [];
  const re = /<Relationship\b([^>]*?)\/?>/g;
  let match;
  while ((match = re.exec(xml)) !== null) {
    const attrs = match[1];
    const type = /\bType="([^"]*)"/.exec(attrs)?.[1] ?? '';
    const target = /\bTarget="([^"]*)"/.exec(attrs)?.[1];
    if (target) out.push({ type: type.toLowerCase(), target: decodeXml(target) });
  }
  return out;
}

/** Locate the main document part through _rels/.rels (default word/document.xml). */
export async function resolveMainEntry(filePath) {
  let rels = '';
  try {
    rels = await readZipEntryText(filePath, '_rels/.rels');
  } catch {
    /* no root rels: fall back to the conventional location */
  }
  for (const rel of relTargets(rels)) {
    if (rel.type.endsWith('/officedocument')) return normPath(rel.target);
  }
  return 'word/document.xml';
}

/**
 * Resolve auxiliary parts related to the main document (headers, footers, footnotes, endnotes)
 * through the main part's relationships file. Returns normalised package paths in rel order.
 */
export async function listRelatedParts(filePath, mainEntry, kinds = ['header', 'footer', 'footnotes', 'endnotes']) {
  const dir = posix.dirname(mainEntry);
  let rels = '';
  try {
    rels = await readZipEntryText(filePath, posix.join(dir, '_rels', `${basename(mainEntry)}.rels`));
  } catch {
    return [];
  }
  const wanted = new Set(kinds);
  const out = [];
  for (const rel of relTargets(rels)) {
    const kind = rel.type.split('/').pop();
    if (!wanted.has(kind) || /^[a-z][a-z0-9+.-]*:/i.test(rel.target)) continue;
    const resolved = rel.target.startsWith('/') ? normPath(rel.target) : normPath(posix.normalize(posix.join(dir, rel.target)));
    if (!out.includes(resolved)) out.push(resolved);
  }
  return out;
}

/** Read styles.xml and map styleId -> { name, outline } so headings are recognised. */
async function loadStyleMap(filePath, mainEntry) {
  const map = new Map();
  const dir = posix.dirname(mainEntry);
  let stylesEntry = null;
  try {
    const rels = await readZipEntryText(filePath, posix.join(dir, '_rels', `${basename(mainEntry)}.rels`));
    for (const rel of relTargets(rels)) {
      if (rel.type.endsWith('/styles')) {
        stylesEntry = posix.normalize(posix.join(dir, rel.target));
        break;
      }
    }
  } catch {
    /* no document rels */
  }
  if (!stylesEntry) stylesEntry = 'word/styles.xml';
  let xml = '';
  try {
    xml = await readZipEntryText(filePath, stylesEntry);
  } catch {
    return map;
  }
  if (!xml) return map;
  const re = /<w:style\b([^>]*)>([\s\S]*?)<\/w:style>/g;
  let match;
  while ((match = re.exec(xml)) !== null) {
    const styleId = getAttr(match[1], 'w:styleId');
    if (!styleId) continue;
    const body = match[2];
    const name = /<w:name\b[^>]*\bw:val="([^"]*)"/.exec(body)?.[1] ?? null;
    const outlineMatch = /<w:outlineLvl\b[^>]*\bw:val="(\d+)"/.exec(body);
    map.set(styleId, {
      name: name === null ? null : decodeXml(name),
      outline: outlineMatch ? Number(outlineMatch[1]) : null,
    });
  }
  return map;
}

function headingLevel(styleId, styleMap) {
  if (!styleId) return 0;
  const info = styleMap.get(styleId);
  const name = (info?.name || styleId).toLowerCase().replace(/\s+/g, '');
  let m = /^heading([1-6])$/.exec(name) || /^标题([1-6])$/.exec(name);
  if (m) return Number(m[1]);
  if (info && info.outline !== null && info.outline >= 0 && info.outline <= 5) return info.outline + 1;
  m = /^heading([1-6])$/i.exec(styleId);
  if (m) return Number(m[1]);
  return 0;
}

const SKIP_TAGS = new Set(['txbxContent', 'del', 'instrText', 'moveFrom', 'rt']);

/** Incremental block parser for word/document.xml. Calls `emit(event)` synchronously. */
class DocumentParser {
  constructor({ styleMap, emit, includeEmpty }) {
    this.styleMap = styleMap;
    this.emit = emit;
    this.includeEmpty = includeEmpty;
    this.buf = '';
    this.inBody = false;
    this.tblDepth = 0;
    this.row = null;
    this.cellText = '';
    this.cellHasPara = false;
    this.para = null;
    this.inText = false;
    this.inPPr = false;
    this.inGrid = false;
    this.skipStack = [];
    this.tableIndex = -1;
    this.tableRows = 0;
    this.tableColumns = 0;
    this.tableStarted = false;
  }

  feed(text) {
    if (text) {
      this.buf += text;
      this.#run(false);
    }
  }

  end() {
    this.#run(true);
    if (this.para) this.#finishPara();
  }

  #run(final) {
    const buf = this.buf;
    let pos = 0;
    const len = buf.length;
    while (pos < len) {
      const lt = buf.indexOf('<', pos);
      if (lt === -1) {
        if (final) {
          this.#text(decodeXml(buf.slice(pos)));
          pos = len;
          break;
        }
        // Hold back a trailing partial entity reference ("&am", "&#x4e") until more arrives.
        const rest = buf.slice(pos);
        let keepFrom = rest.length;
        const amp = rest.lastIndexOf('&');
        if (amp !== -1 && rest.indexOf(';', amp) === -1 && rest.length - amp <= 12) keepFrom = amp;
        if (keepFrom > 0) this.#text(decodeXml(rest.slice(0, keepFrom)));
        pos += keepFrom;
        break;
      }
      if (lt > pos) this.#text(decodeXml(buf.slice(pos, lt)));
      // buf[lt] === '<'
      if (buf.startsWith('<!--', lt)) {
        const end = buf.indexOf('-->', lt + 4);
        if (end === -1) {
          if (final) { pos = len; break; }
          pos = lt;
          break;
        }
        pos = end + 3;
        continue;
      }
      if (buf.startsWith('<![CDATA[', lt)) {
        const end = buf.indexOf(']]>', lt + 9);
        if (end === -1) {
          if (final) { pos = len; break; }
          pos = lt;
          break;
        }
        this.#text(buf.slice(lt + 9, end));
        pos = end + 3;
        continue;
      }
      if (buf.startsWith('<?', lt)) {
        const end = buf.indexOf('?>', lt + 2);
        if (end === -1) { if (final) { pos = len; break; } pos = lt; break; }
        pos = end + 2;
        continue;
      }
      if (buf.startsWith('<!', lt)) {
        const end = buf.indexOf('>', lt + 2);
        if (end === -1) { if (final) { pos = len; break; } pos = lt; break; }
        pos = end + 1;
        continue;
      }
      // Generic tag: find '>' outside quotes.
      let j = lt + 1;
      let quote = 0;
      while (j < len) {
        const ch = buf.charCodeAt(j);
        if (quote) {
          if (ch === quote) quote = 0;
        } else if (ch === 34 || ch === 39) {
          quote = ch;
        } else if (ch === 62) {
          break;
        }
        j++;
      }
      if (j >= len) { if (final) pos = len; else pos = lt; break; }
      this.#tag(buf.slice(lt + 1, j));
      pos = j + 1;
    }
    this.buf = pos < len ? buf.slice(pos) : '';
  }

  #tag(raw) {
    let rest = raw.trim();
    if (!rest) return;
    let isEnd = false;
    let selfClose = false;
    if (rest.charCodeAt(0) === 47) {
      isEnd = true;
      rest = rest.slice(1).trimStart();
    } else if (rest.endsWith('/')) {
      selfClose = true;
      rest = rest.slice(0, -1).trimEnd();
    }
    let split = 0;
    while (split < rest.length && !/\s/.test(rest[split])) split++;
    const name = rest.slice(0, split);
    const attrs = split < rest.length ? rest.slice(split + 1) : '';

    if (name === 'mc:AlternateContent') {
      if (isEnd) {
        if (this.skipStack[this.skipStack.length - 1] === name) this.skipStack.pop();
      } else if (!selfClose) {
        this.skipStack.push(name);
      }
      return;
    }
    if (!name.startsWith('w:')) return;
    const tag = name.slice(2);

    if (SKIP_TAGS.has(tag)) {
      if (isEnd) {
        if (this.skipStack[this.skipStack.length - 1] === tag) this.skipStack.pop();
      } else if (!selfClose) {
        this.skipStack.push(tag);
      }
      return;
    }
    if (this.skipStack.length) return;

    if (!this.inBody) {
      if (!isEnd && !selfClose && tag === 'body') this.inBody = true;
      return;
    }
    if (isEnd && tag === 'body') {
      this.inBody = false;
      return;
    }

    switch (tag) {
      case 'tbl':
        if (!isEnd) {
          if (selfClose) break;
          this.tblDepth++;
          if (this.tblDepth === 1) {
            this.tableIndex++;
            this.tableRows = 0;
            this.tableColumns = 0;
            this.tableStarted = false;
          }
        } else {
          if (this.tblDepth === 1) {
            this.#startTable();
            this.emit({ type: 'tableEnd', tableIndex: this.tableIndex, rows: this.tableRows });
          }
          this.tblDepth = Math.max(0, this.tblDepth - 1);
        }
        break;
      case 'tblGrid':
        if (!isEnd) this.inGrid = this.tblDepth === 1 && !selfClose;
        else {
          this.inGrid = false;
          if (this.tblDepth === 1) this.#startTable();
        }
        break;
      case 'gridCol':
        if (!isEnd && this.inGrid) this.tableColumns++;
        break;
      case 'tr':
        if (this.tblDepth !== 1) break;
        if (!isEnd) {
          this.#startTable();
          this.row = [];
        } else if (this.row) {
          const values = this.row;
          this.row = null;
          this.tableRows++;
          this.emit({ type: 'row', tableIndex: this.tableIndex, rowNumber: this.tableRows, values });
        }
        break;
      case 'tc':
        if (this.tblDepth !== 1) break;
        if (!isEnd) {
          this.cellText = '';
          this.cellHasPara = false;
        } else if (this.row) {
          this.row.push(this.cellText);
          this.cellText = '';
        }
        break;
      case 'p':
        if (this.tblDepth >= 1) {
          if (!isEnd && this.tblDepth === 1) {
            if (this.cellHasPara) this.cellText += '\n';
            this.cellHasPara = true;
          }
        } else if (isEnd) {
          if (this.para) this.#finishPara();
        } else if (selfClose) {
          if (this.includeEmpty) this.emit({ type: 'paragraph', text: '', style: null });
        } else {
          this.para = { style: null, text: '', outline: null, pageBreak: false };
          this.inPPr = false;
        }
        break;
      case 'pPr':
        this.inPPr = !isEnd && !selfClose && this.tblDepth === 0;
        break;
      case 'pStyle':
        if (this.para && this.tblDepth === 0) {
          const val = getAttr(attrs, 'w:val');
          if (val !== undefined) this.para.style = val;
        }
        break;
      case 'outlineLvl':
        if (this.para && this.inPPr && this.tblDepth === 0) {
          const val = Number(getAttr(attrs, 'w:val'));
          if (Number.isInteger(val)) this.para.outline = val;
        }
        break;
      case 't':
        if (!selfClose) this.inText = !isEnd;
        break;
      case 'tab':
        if (!isEnd) this.#appendText('\t');
        break;
      case 'br':
      case 'cr':
        if (!isEnd) {
          if (tag === 'br' && /w:type="page"/.test(attrs) && this.para && this.tblDepth === 0) {
            this.para.pageBreak = true;
          } else {
            this.#appendText('\n');
          }
        }
        break;
      default:
        break;
    }
  }

  #startTable() {
    if (this.tableStarted) return;
    this.tableStarted = true;
    this.emit({ type: 'tableStart', tableIndex: this.tableIndex, columns: this.tableColumns });
  }

  #appendText(value) {
    if (this.tblDepth >= 1) {
      if (this.row) this.cellText += value;
    } else if (this.para) {
      this.para.text += value;
    }
  }

  #text(value) {
    if (!value || !this.inBody || !this.inText || this.skipStack.length) return;
    this.#appendText(value);
  }

  #finishPara() {
    const p = this.para;
    this.para = null;
    this.inPPr = false;
    let level = headingLevel(p.style, this.styleMap);
    if (!level && p.outline !== null && p.outline >= 0 && p.outline <= 5) level = p.outline + 1;
    const text = p.text;
    if (text !== '') {
      if (level) this.emit({ type: 'heading', level, text, style: p.style });
      else this.emit({ type: 'paragraph', text, style: p.style });
    } else if (this.includeEmpty && !p.pageBreak) {
      this.emit({ type: 'paragraph', text: '', style: p.style });
    }
    if (p.pageBreak) this.emit({ type: 'pagebreak' });
  }
}

const STOP = Symbol('wordfold-stop');

/** Small async queue with a high-water mark, so a fast inflater cannot run away. */
class EventQueue {
  constructor(highWater = 4000) {
    this.items = [];
    this.waiters = [];
    this.roomWaiters = [];
    this.highWater = highWater;
    this.done = false;
    this.error = null;
  }

  push(item) {
    this.items.push(item);
    const waiter = this.waiters.shift();
    if (waiter) waiter();
  }

  fail(err) {
    this.error = err;
    this.done = true;
    while (this.waiters.length) this.waiters.shift()();
  }

  close() {
    this.done = true;
    while (this.waiters.length) this.waiters.shift()();
    while (this.roomWaiters.length) this.roomWaiters.shift()();
  }

  async room() {
    while (!this.done && this.items.length >= this.highWater) {
      await new Promise((resolve) => this.roomWaiters.push(resolve));
    }
  }

  async *drain(onCancel) {
    try {
      while (true) {
        if (this.items.length) {
          const item = this.items.shift();
          while (this.roomWaiters.length) this.roomWaiters.shift()();
          yield item;
          continue;
        }
        if (this.done) {
          if (this.error) throw this.error;
          return;
        }
        await new Promise((resolve) => this.waiters.push(resolve));
      }
    } finally {
      if (onCancel) onCancel();
    }
  }
}

/**
 * Stream the body of a docx as blocks in document order.
 *
 * Events:
 *   { type: 'heading', level, text, style }
 *   { type: 'paragraph', text, style }
 *   { type: 'pagebreak' }
 *   { type: 'tableStart', tableIndex, columns }
 *   { type: 'row', tableIndex, rowNumber, values }       rowNumber is 1-based inside the table
 *   { type: 'tableEnd', tableIndex, rows }
 *
 * Table cells are flattened to plain text: multiple paragraphs inside a cell are joined with
 * "\n", tabs with "\t", line breaks with "\n". Text boxes, deleted revisions (w:del),
 * field codes (w:instrText), phonetic guide annotations (w:rt, the ruby base text is kept)
 * and mc:AlternateContent fallbacks are skipped. Field results, w:fldSimple results,
 * tracked insertions (w:ins) and content controls are kept. Nested tables are flattened
 * into the parent cell's text; their own rows are not emitted separately.
 *
 * @param {string|Buffer|Uint8Array|Blob|AsyncIterable} input
 * @param {{ includeEmpty?: boolean, chunkSize?: number, highWater?: number }} [options]
 */
export async function* readBlocks(input, options = {}) {
  const includeEmpty = options.includeEmpty ?? false;
  const { path, cleanup } = await materialize(input);
  const queue = new EventQueue(options.highWater ?? 4000);
  let cancelled = false;
  let scanning = null;
  try {
    const mainEntry = await resolveMainEntry(path);
    const styleMap = await loadStyleMap(path, mainEntry);
    const parser = new DocumentParser({ styleMap, emit: (event) => queue.push(event), includeEmpty });
    scanning = (async () => {
      try {
        await scanZip(
          path,
          (name, chunk, isFinal) => {
            if (chunk && chunk.length) parser.feed(decoder.decode(chunk, { stream: !isFinal }));
            if (isFinal) parser.end();
          },
          {
            only: (name) => name === mainEntry,
            chunkSize: options.chunkSize,
            beforeChunk: async () => {
              if (cancelled) throw STOP;
              await queue.room();
            },
          },
        );
        queue.close();
      } catch (err) {
        if (err !== STOP) queue.fail(err);
        else queue.close();
      }
    })();
    for await (const event of queue.drain(() => { cancelled = true; })) yield event;
  } finally {
    cancelled = true;
    queue.close();
    if (scanning) await scanning.catch(() => {});
    cleanup();
  }
}

/**
 * Stream the rows of one table (or all tables).
 *
 * @param {string|Buffer|Uint8Array|Blob|AsyncIterable} input
 * @param {{ table?: number|'all', includeEmpty?: boolean }} [options] `table` is 0-based and defaults to 0.
 * @returns {AsyncGenerator<{ tableIndex: number, rowNumber: number, values: string[] }>}
 */
export async function* readRows(input, options = {}) {
  const table = options.table ?? 0;
  for await (const event of readBlocks(input, options)) {
    if (event.type !== 'row') continue;
    if (table === 'all' || table === null || event.tableIndex === table) yield event;
  }
}

/** Stream only paragraphs and headings. */
export async function* readParagraphs(input, options = {}) {
  for await (const event of readBlocks(input, options)) {
    if (event.type === 'paragraph' || event.type === 'heading') yield event;
  }
}

/** List the tables of a document: `[{ index, rows, columns }]` (index is 0-based). */
export async function listTables(input, options = {}) {
  const tables = [];
  for await (const event of readBlocks(input, options)) {
    if (event.type === 'tableStart') {
      tables.push({ index: event.tableIndex, rows: 0, columns: event.columns || 0 });
    } else if (event.type === 'row') {
      const table = tables[tables.length - 1];
      if (!table) continue;
      table.rows++;
      if (event.values.length > table.columns) table.columns = event.values.length;
    } else if (event.type === 'tableEnd') {
      const table = tables[tables.length - 1];
      if (table) table.rows = event.rows;
    }
  }
  return tables;
}

// Template-driven table row loop.
//
// A template is any .docx/.docm; its first table row that contains a placeholder
// (`${field}` or `{{ field }}`) is the prototype row. That row is replaced by one rendered row
// per record, while everything else in the package (styles, headers/footers, images, settings,
// theme) is copied through unchanged. Only one row and a ~1 MB output window are held in memory,
// so the number of records is not bounded by RAM.
//
// Placeholders may be split across `<w:r>` runs by Word (e.g. `${na` + `me}`); the compiler
// concatenates text across runs inside a paragraph/cell, replaces the whole token, and keeps the
// formatting of the run where the placeholder starts.

import { closeSync, createWriteStream, existsSync, mkdtempSync, openSync, readSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { ZipWriter, scanZip } from './zip.js';
import { materialize, resolveMainEntry } from './reader.js';
import { decodeText, escapeXml } from './xml.js';

const decoder = new TextDecoder('utf-8');
const PLACEHOLDER = /\$\{\s*([^{}\s]+)\s*\}|\{\{\s*([^{}\s]+)\s*\}\}/g;
// Tags that end a text run group: a placeholder must not span paragraphs, cells, rows or breaks.
const BOUNDARY = /<(?:\/)?w:(?:p|br|cr|tab|tc|tr|tbl|drawing|pict|object)\b/;

function tplError(code, message) {
  const err = new Error(message);
  err.code = code;
  return err;
}

/** Read one XML token starting at `<`; null if the token is not complete yet. */
function readTag(s, start) {
  if (s.charCodeAt(start) !== 60) return null;
  if (s.startsWith('<!--', start)) {
    const e = s.indexOf('-->', start + 4);
    if (e === -1) return null;
    return { type: 'comment', name: '', selfClosing: false, raw: s.slice(start, e + 3), end: e + 3 };
  }
  if (s.startsWith('<![CDATA[', start)) {
    const e = s.indexOf(']]>', start + 9);
    if (e === -1) return null;
    return { type: 'cdata', name: '', selfClosing: false, raw: s.slice(start, e + 3), end: e + 3 };
  }
  if (s.startsWith('<?', start)) {
    const e = s.indexOf('?>', start + 2);
    if (e === -1) return null;
    return { type: 'pi', name: '', selfClosing: false, raw: s.slice(start, e + 2), end: e + 2 };
  }
  if (s.startsWith('<!', start)) {
    const e = s.indexOf('>', start + 2);
    if (e === -1) return null;
    return { type: 'decl', name: '', selfClosing: false, raw: s.slice(start, e + 1), end: e + 1 };
  }
  let i = start + 1;
  let quote = '';
  for (; i < s.length; i++) {
    const ch = s[i];
    if (quote) {
      if (ch === quote) quote = '';
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      break;
    }
  }
  if (i >= s.length) return null;
  const raw = s.slice(start, i + 1);
  let body = raw.slice(1, -1);
  const selfClosing = /\/\s*$/.test(body);
  if (selfClosing) body = body.replace(/\/\s*$/, '');
  const m = /^\s*(\/?)\s*([^\s/>]+)/.exec(body);
  return {
    type: m && m[1] === '/' ? 'close' : 'open',
    name: m ? m[2] : '',
    selfClosing,
    raw,
    end: i + 1,
  };
}

function findTagEnd(s, start) {
  let i = start + 1;
  let quote = '';
  for (; i < s.length; i++) {
    const ch = s[i];
    if (quote) {
      if (ch === quote) quote = '';
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i + 1;
    }
  }
  return -1;
}

/** Locate non-self-closing `<w:t>` nodes in an XML fragment. */
function findTextNodes(xml) {
  const nodes = [];
  let pos = 0;
  while (pos < xml.length) {
    const lt = xml.indexOf('<w:t', pos);
    if (lt === -1) break;
    const next = xml[lt + 4];
    if (!(next === '>' || next === ' ' || next === '\t' || next === '\r' || next === '\n' || next === '/')) {
      pos = lt + 4;
      continue;
    }
    const openEnd = findTagEnd(xml, lt);
    if (openEnd === -1) break;
    const openTag = xml.slice(lt, openEnd);
    if (/\/\s*>$/.test(openTag)) {
      pos = openEnd;
      continue;
    }
    const close = xml.indexOf('</w:t>', openEnd);
    if (close === -1) break;
    nodes.push({ openStart: lt, openEnd, openTag, contentStart: openEnd, contentEnd: close, closeEnd: close + 6 });
    pos = close + 6;
  }
  return nodes;
}

function ensurePreserve(openTag) {
  if (/\bxml:space\s*=/.test(openTag)) return openTag.replace(/xml:space\s*=\s*("[^"]*"|'[^']*')/, 'xml:space="preserve"');
  return openTag.replace(/>$/, ' xml:space="preserve">');
}

/**
 * Compile a table row into static XML chunks and value slots. Returns null when the row has no
 * placeholder. The result can be rendered for many records without re-parsing the row.
 *
 * @param {string} xml a `<w:tr>...</w:tr>` fragment
 * @returns {{ chunks: Array<string|{field: string}>, fields: string[] }|null}
 */
export function compileRow(xml) {
  const nodes = findTextNodes(xml);
  if (!nodes.length) return null;

  // Group text nodes that belong to the same paragraph (or cell); Word splits a single
  // placeholder across several runs of the same paragraph.
  const groups = [];
  let groupStart = 0;
  for (let i = 1; i < nodes.length; i++) {
    const between = xml.slice(nodes[i - 1].closeEnd, nodes[i].openStart);
    if (BOUNDARY.test(between)) {
      groups.push(nodes.slice(groupStart, i));
      groupStart = i;
    }
  }
  groups.push(nodes.slice(groupStart));

  const piecesByNode = new Map();
  const fields = [];
  let matched = 0;

  for (const group of groups) {
    const texts = [];
    const offsets = [];
    let len = 0;
    for (const node of group) {
      const text = decodeText(xml.slice(node.contentStart, node.contentEnd));
      texts.push(text);
      offsets.push(len);
      len += text.length;
    }
    const full = texts.join('');
    if (full.indexOf('${') === -1 && full.indexOf('{{') === -1) continue;

    const ops = [];
    PLACEHOLDER.lastIndex = 0;
    let m;
    while ((m = PLACEHOLDER.exec(full)) !== null) {
      const field = m[1] ?? m[2];
      ops.push({ start: m.index, end: m.index + m[0].length, field });
      if (!fields.includes(field)) fields.push(field);
    }
    if (!ops.length) continue;
    matched += ops.length;

    for (let k = 0; k < group.length; k++) {
      const node = group[k];
      const gs = offsets[k];
      const ge = gs + texts[k].length;
      const overlapping = ops.filter((op) => op.start < ge && op.end > gs);
      if (!overlapping.length) continue;
      const pieces = [];
      let pos = gs;
      for (const op of overlapping) {
        if (op.start >= gs) {
          if (op.start > pos) pieces.push(full.slice(pos, op.start));
          pieces.push({ field: op.field });
          pos = Math.min(op.end, ge);
        } else {
          pos = Math.max(pos, Math.min(op.end, ge));
        }
      }
      if (pos < ge) pieces.push(full.slice(pos, ge));
      piecesByNode.set(node, pieces);
    }
  }

  if (!matched) return null;

  const chunks = [];
  const append = (item) => {
    if (typeof item === 'string') {
      if (item) chunks.push(item);
    } else {
      chunks.push(item);
    }
  };
  let last = 0;
  for (const node of nodes) {
    const pieces = piecesByNode.get(node);
    if (!pieces) continue;
    append(xml.slice(last, node.openStart));
    append(ensurePreserve(node.openTag));
    for (const piece of pieces) {
      if (typeof piece === 'string') append(escapeXml(piece));
      else append(piece);
    }
    append('</w:t>');
    last = node.closeEnd;
  }
  append(xml.slice(last));
  return { chunks, fields };
}

/** Render a slot value into the inside of a `<w:t xml:space="preserve">` element. */
function slotXml(value) {
  return escapeXml(value)
    .replace(/\r\n|\r|\n/g, '</w:t><w:br/><w:t xml:space="preserve">')
    .replace(/\t/g, '</w:t><w:tab/><w:t xml:space="preserve">');
}

function lookupField(record, field, columnIndex) {
  if (Array.isArray(record)) {
    if (columnIndex) {
      const i = columnIndex.get(field);
      return i === undefined ? undefined : record[i];
    }
    return /^\d+$/.test(field) ? record[Number(field)] : undefined;
  }
  if (record && typeof record === 'object') {
    if (Object.hasOwn(record, field)) return record[field];
    if (field.includes('.')) {
      let value = record;
      for (const part of field.split('.')) {
        if (value === null || typeof value !== 'object' || !Object.hasOwn(value, part)) return undefined;
        value = value[part];
      }
      return value;
    }
    return undefined;
  }
  throw tplError(
    'ERR_TEMPLATE_RECORD',
    `wordfold: each record must be an object (or an array when \`columns\` is given), got ${record === null ? 'null' : typeof record}`,
  );
}

function valueToString(value) {
  if (value instanceof Date) return value.toISOString();
  if (typeof value === 'object') return JSON.stringify(value);
  return String(value);
}

/**
 * Streaming XML transformer: copies document.xml text, buffer-catching table rows until one with
 * placeholders is found, then replaces it with one rendered row per record.
 */
class RowLoopTransformer {
  constructor({ rows, table, columns, strict, write }) {
    this.rows = rows;
    this.table = table;
    this.strict = strict;
    this.write = write;
    this.columnIndex = columns ? new Map(columns.map((c, i) => [String(c), i])) : null;

    this.buf = '';
    this.out = '';
    this.capturing = false;
    this.rowBuf = '';
    this.rowDepth = 0;
    this.rowTable = -1;
    this.topTable = -1;
    this.tblDepth = 0;
    this.tableCounter = 0;

    this.loopDone = false;
    this.templateTable = null;
    this.fields = [];
    this.rendered = 0;
  }

  emit(xml) {
    if (xml) this.out += xml;
  }

  async flush(force = false) {
    if (this.out.length === 0) return;
    if (!force && this.out.length < 1 << 20) return;
    const text = this.out;
    this.out = '';
    await this.write(text);
  }

  async feed(text) {
    if (!text) return;
    this.buf += text;
    await this.#process();
  }

  async end() {
    await this.#process();
    if (this.capturing) throw tplError('ERR_TEMPLATE_ROW', 'wordfold: template document ends inside an unclosed table row');
    if (!this.loopDone) {
      throw tplError(
        'ERR_NO_TEMPLATE_ROW',
        this.table === undefined
          ? 'wordfold: no table row containing a placeholder (${field} or {{ field }}) was found in the template'
          : `wordfold: no table row containing a placeholder was found in table ${this.table} of the template`,
      );
    }
    await this.flush(true);
  }

  async #process() {
    const buf = this.buf;
    let pos = 0;
    while (pos < buf.length) {
      if (!this.capturing) {
        const lt = buf.indexOf('<', pos);
        if (lt === -1) {
          this.emit(buf.slice(pos));
          pos = buf.length;
          break;
        }
        if (lt > pos) {
          this.emit(buf.slice(pos, lt));
          pos = lt;
        }
        const tok = readTag(buf, pos);
        if (!tok) break;
        if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tbl') {
          this.tblDepth++;
          if (this.tblDepth === 1) this.topTable = this.tableCounter++;
        } else if (tok.type === 'close' && tok.name === 'w:tbl') {
          if (this.tblDepth > 0) this.tblDepth--;
          if (this.tblDepth === 0) this.topTable = -1;
        } else if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tr') {
          this.capturing = true;
          this.rowBuf = tok.raw;
          this.rowDepth = 1;
          this.rowTable = this.topTable;
          pos = tok.end;
          continue;
        }
        this.emit(tok.raw);
        pos = tok.end;
      } else {
        const lt = buf.indexOf('<', pos);
        if (lt === -1) {
          this.rowBuf += buf.slice(pos);
          pos = buf.length;
          break;
        }
        if (lt > pos) {
          this.rowBuf += buf.slice(pos, lt);
          pos = lt;
        }
        const tok = readTag(buf, pos);
        if (!tok) break;
        this.rowBuf += tok.raw;
        if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tr') {
          this.rowDepth++;
        } else if (tok.type === 'close' && tok.name === 'w:tr') {
          this.rowDepth--;
          if (this.rowDepth === 0) {
            this.capturing = false;
            const rowXml = this.rowBuf;
            this.rowBuf = '';
            await this.#handleRow(rowXml);
          }
        }
        pos = tok.end;
      }
    }
    this.buf = buf.slice(pos);
    await this.flush();
  }

  async #handleRow(rowXml) {
    if (!this.loopDone && (this.table === undefined || this.table === this.rowTable)) {
      const compiled = compileRow(rowXml);
      if (compiled) {
        this.loopDone = true;
        this.templateTable = this.rowTable;
        this.fields = compiled.fields;
        let index = 0;
        for (;;) {
          const step = await this.rows.next();
          if (step.done) break;
          this.emit(this.#renderRow(compiled, step.value, index));
          index++;
          this.rendered++;
          if (this.out.length >= 1 << 20) await this.flush(true);
        }
        return; // drop the prototype row; its clones have been emitted
      }
    }
    this.emit(rowXml);
  }

  #renderRow(compiled, record, index) {
    let out = '';
    for (const chunk of compiled.chunks) {
      if (typeof chunk === 'string') {
        out += chunk;
        continue;
      }
      let value = lookupField(record, chunk.field, this.columnIndex);
      if (value === undefined || value === null) {
        if (this.strict) {
          throw tplError('ERR_TEMPLATE_MISSING_FIELD', `wordfold: record ${index} has no field "${chunk.field}" (strict mode)`);
        }
        value = '';
      } else {
        value = valueToString(value);
      }
      out += slotXml(value);
    }
    return out;
  }
}

/**
 * Render a Word template: replace the first table row that contains placeholders with one row
 * per record, keeping the template's formatting and all other package parts.
 *
 * Placeholder syntax: `${field}` or `{{ field }}`; `field` is a record property (dotted paths
 * allowed) or a column name when records are arrays and `columns` is given. Values are plain text
 * (XML-escaped); `\n` becomes a line break and `\t` a tab. Missing fields render as "" unless
 * `strict` is true.
 *
 * @param {string|Buffer|Uint8Array|Blob|AsyncIterable} template path or readable input
 * @param {Iterable|AsyncIterable<object|Array>} records
 * @param {{ out: string, table?: number, columns?: string[], strict?: boolean,
 *           compress?: boolean, level?: number, mtime?: Date }} options
 * @returns {Promise<{ file: string, bytes: number, sha256: string, rows: number,
 *                     placeholders: string[], table: number }>}
 */
export async function renderTemplate(template, records, options = {}) {
  const { out, table, columns, strict = false, compress = true, level = 1, mtime } = options;
  if (!out) throw new Error('wordfold: renderTemplate requires an `out` file path');
  if (columns !== undefined && !Array.isArray(columns)) throw new TypeError('wordfold: columns must be an array of field names');
  if (table !== undefined && (!Number.isInteger(table) || table < 0)) throw new TypeError('wordfold: table must be a non-negative integer');

  let iterator;
  if (records && typeof records[Symbol.asyncIterator] === 'function') iterator = records[Symbol.asyncIterator]();
  else if (records && typeof records[Symbol.iterator] === 'function' && typeof records !== 'string') iterator = records[Symbol.iterator]();
  else throw new TypeError('wordfold: records must be an iterable or async iterable');

  const materialized = await materialize(template);
  const templatePath = materialized.path;
  if (resolve(templatePath) === resolve(out)) {
    materialized.cleanup();
    throw new Error('wordfold: template and output must be different files');
  }

  const tmpDir = mkdtempSync(join(tmpdir(), 'wordfold-template-'));
  const tmpDoc = join(tmpDir, 'document.xml');
  let stream = null;
  let zip = null;
  let finished = false;

  try {
    stream = createWriteStream(tmpDoc);
    let streamError = null;
    stream.on('error', (err) => {
      streamError = err;
    });
    const write = (text) =>
      new Promise((resolveWrite, rejectWrite) => {
        if (streamError) {
          rejectWrite(streamError);
          return;
        }
        if (stream.write(text)) {
          resolveWrite();
          return;
        }
        const onDrain = () => {
          stream.off('error', onError);
          resolveWrite();
        };
        const onError = (err) => {
          stream.off('drain', onDrain);
          rejectWrite(err);
        };
        stream.once('drain', onDrain);
        stream.once('error', onError);
      });

    const mainEntry = await resolveMainEntry(templatePath);
    const transformer = new RowLoopTransformer({ rows: iterator, table, columns, strict, write });

    // Pass 1: stream the template's main document part once, buffering at most one table row.
    let pending = '';
    let sawMain = false;
    await scanZip(
      templatePath,
      (name, chunk, final) => {
        if (name !== mainEntry) return;
        sawMain = true;
        if (chunk && chunk.length) pending += decoder.decode(chunk, { stream: !final });
      },
      {
        only: (name) => name === mainEntry,
        beforeChunk: async () => {
          if (!pending) return;
          const text = pending;
          pending = '';
          await transformer.feed(text);
        },
      },
    );
    if (!sawMain) throw new Error(`wordfold: template has no main document part (${mainEntry})`);
    if (pending) {
      const text = pending;
      pending = '';
      await transformer.feed(text);
    }
    await transformer.end();
    if (streamError) throw streamError;
    await new Promise((resolveEnd, rejectEnd) => {
      stream.end(() => resolveEnd());
      stream.once('error', rejectEnd);
    });
    stream = null;

    // Pass 2: copy every package entry to the output, substituting the transformed main part.
    zip = new ZipWriter(out, { compress, level, mtime });
    let currentName = null;
    let currentPush = null;
    let currentFinished = false;
    await scanZip(templatePath, (name, chunk, final) => {
      if (currentName !== name) {
        if (currentPush && !currentFinished) currentPush('', true);
        currentName = name;
        currentFinished = false;
        currentPush = zip.beginEntry(name);
      }
      if (name === mainEntry) {
        if (!final) return;
        const fd = openSync(tmpDoc, 'r');
        try {
          const buf = Buffer.allocUnsafe(1 << 16);
          for (;;) {
            const n = readSync(fd, buf, 0, buf.length, null);
            if (n <= 0) break;
            currentPush(buf.subarray(0, n), false);
          }
        } finally {
          closeSync(fd);
        }
        currentPush('', true);
        currentFinished = true;
        return;
      }
      currentPush(chunk || new Uint8Array(0), !!final);
      if (final) currentFinished = true;
    });
    const result = zip.end();
    finished = true;
    return {
      file: result.file,
      bytes: result.bytes,
      sha256: result.sha256,
      rows: transformer.rendered,
      placeholders: transformer.fields,
      table: transformer.templateTable,
    };
  } finally {
    if (!finished) {
      if (zip) {
        try {
          zip.abort();
        } catch {
          /* ignore */
        }
      }
      if (existsSync(out)) {
        try {
          rmSync(out, { force: true });
        } catch {
          /* ignore */
        }
      }
    }
    if (stream) {
      try {
        stream.destroy();
      } catch {
        /* ignore */
      }
    }
    try {
      rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      /* ignore */
    }
    materialized.cleanup();
  }
}

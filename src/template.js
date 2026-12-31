// Template-driven rendering with format fidelity.
//
// A template is any .docx/.docm. Rendering never rebuilds the document from a value model:
// every package part (styles, theme, numbering, images, settings, section properties, table
// borders/widths, cell shading, run formatting …) is either copied through unchanged or edited
// in place at the text level. Only `<w:t>` text changes; the XML around it — and the run that
// holds the placeholder — stays byte-for-byte what the designer drew.
//
// Two kinds of placeholders (`${field}` or `{{ field }}`) are supported:
//
//   * Row loop  — the prototype table row is cloned once per record. The row to clone is chosen
//                 as: explicit `row` option > a row marked with `${#rows}` > the row with the
//                 most distinct placeholders (first on a tie). This keeps title/summary rows
//                 that mention `${period}` or `${total}` from being mistaken for data rows.
//   * Scalars   — placeholders anywhere else (body paragraphs, header rows, summary rows,
//                 headers/footers, footnotes/endnotes) are filled from `vars`, in place.
//
// Placeholders split across `<w:r>` runs by Word are joined per paragraph/cell and the value is
// written into the run where the placeholder starts, keeping that run's formatting. A placeholder
// that cannot be resolved is left untouched (so documents that legitimately contain `${…}` text
// survive unchanged), unless `strict: true`. Memory stays flat: one paragraph or one table row
// plus a ~1 MB output window, no matter how many records are streamed.

import { closeSync, existsSync, mkdtempSync, openSync, readSync, rmSync, writeSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { ZipWriter, scanZip } from './zip.js';
import { listRelatedParts, materialize, resolveMainEntry } from './reader.js';
import { decodeText, escapeXml } from './xml.js';

const LOOP_MARKER = '#rows';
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
 * Compile an XML fragment (a table row, a paragraph, any subtree) into static XML chunks and
 * value slots. Returns null when the fragment has no placeholder. The result can be rendered for
 * many records without re-parsing the fragment.
 *
 * @param {string} xml a `<w:tr>…</w:tr>` or `<w:p>…</w:p>` fragment
 * @returns {{ chunks: Array<string|{field: string, raw: string}>, fields: string[] }|null}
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
      ops.push({ start: m.index, end: m.index + m[0].length, field, raw: m[0] });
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
          pieces.push({ field: op.field, raw: op.raw });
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
export function slotXml(value) {
  return escapeXml(value)
    .replace(/\r\n|\r|\n/g, '</w:t><w:br/><w:t xml:space="preserve">')
    .replace(/\t/g, '</w:t><w:tab/><w:t xml:space="preserve">');
}

function dottedLookup(obj, field) {
  if (!obj || typeof obj !== 'object') return undefined;
  if (Object.hasOwn(obj, field)) return obj[field];
  if (!field.includes('.')) return undefined;
  let value = obj;
  for (const part of field.split('.')) {
    if (value === null || typeof value !== 'object' || !Object.hasOwn(value, part)) return undefined;
    value = value[part];
  }
  return value;
}

export function lookupField(record, field, columnIndex) {
  if (Array.isArray(record)) {
    if (columnIndex) {
      const i = columnIndex.get(field);
      return i === undefined ? undefined : record[i];
    }
    return /^\d+$/.test(field) ? record[Number(field)] : undefined;
  }
  if (record && typeof record === 'object') return dottedLookup(record, field);
  throw tplError(
    'ERR_TEMPLATE_RECORD',
    `wordfold: each record must be an object (or an array when \`columns\` is given), got ${record === null ? 'null' : typeof record}`,
  );
}

export function lookupVar(vars, field) {
  if (!vars || typeof vars !== 'object') return undefined;
  if (Array.isArray(vars)) return /^\d+$/.test(field) ? vars[Number(field)] : undefined;
  return dottedLookup(vars, field);
}

export function valueToString(value) {
  if (value instanceof Date) return value.toISOString();
  if (typeof value === 'object') return JSON.stringify(value);
  return String(value);
}

/** Row coordinates in a document: top-level tables are numbered 0.., rows inside them 0.. */
function rowCoord(tblCtx) {
  return tblCtx ? { table: tblCtx.index, row: tblCtx.rows } : { table: -1, row: -1 };
}

function bumpRow(tblCtx) {
  const coord = rowCoord(tblCtx);
  if (tblCtx) tblCtx.rows++;
  return coord;
}

/** Pass 0: collect every table row that contains a placeholder, without buffering whole tables. */
class LoopRowFinder {
  constructor() {
    this.buf = '';
    this.capture = null;
    this.tableCounter = 0;
    this.tblCtx = null;
    this.candidates = [];
  }

  feed(text) {
    this.buf += text;
    this.#process();
  }

  end() {
    this.#process();
  }

  #process() {
    const buf = this.buf;
    let pos = 0;
    while (pos < buf.length) {
      const cap = this.capture;
      if (!cap) {
        const lt = buf.indexOf('<', pos);
        if (lt === -1) {
          pos = buf.length;
          break;
        }
        pos = lt;
        const tok = readTag(buf, pos);
        if (!tok) break;
        if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tbl') {
          this.tblCtx = { index: this.tableCounter++, rows: 0 };
        } else if (tok.type === 'close' && tok.name === 'w:tbl') {
          this.tblCtx = null;
        } else if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tr') {
          this.capture = { buf: tok.raw, depth: 1, coord: bumpRow(this.tblCtx) };
        }
        pos = tok.end;
      } else {
        const lt = buf.indexOf('<', pos);
        if (lt === -1) {
          cap.buf += buf.slice(pos);
          pos = buf.length;
          break;
        }
        if (lt > pos) {
          cap.buf += buf.slice(pos, lt);
          pos = lt;
        }
        const tok = readTag(buf, pos);
        if (!tok) break;
        cap.buf += tok.raw;
        if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tr') {
          cap.depth++;
        } else if (tok.type === 'close' && tok.name === 'w:tr') {
          cap.depth--;
          if (cap.depth === 0) {
            this.capture = null;
            const compiled = compileRow(cap.buf);
            if (compiled) {
              this.candidates.push({
                table: cap.coord.table,
                row: cap.coord.row,
                fields: compiled.fields.filter((f) => f !== LOOP_MARKER),
                hasMarker: compiled.fields.includes(LOOP_MARKER),
              });
            }
          }
        }
        pos = tok.end;
      }
    }
    this.buf = buf.slice(pos);
  }
}

async function findLoopCandidates(filePath, mainEntry) {
  const finder = new LoopRowFinder();
  const dec = new TextDecoder('utf-8');
  let pending = '';
  await scanZip(
    filePath,
    (name, chunk, final) => {
      if (chunk && chunk.length) pending += dec.decode(chunk, { stream: !final });
    },
    {
      only: (name) => name === mainEntry,
      beforeChunk: () => {
        if (pending) {
          finder.feed(pending);
          pending = '';
        }
      },
    },
  );
  if (pending) finder.feed(pending);
  finder.end();
  return finder.candidates;
}

function pickLoopRow(candidates, table, row) {
  let list = candidates;
  if (table !== undefined) list = list.filter((c) => c.table === table);
  if (row !== undefined) list = list.filter((c) => c.row === row);
  if (!list.length) return null;
  const marked = list.find((c) => c.hasMarker);
  if (marked) return marked;
  if (row !== undefined) return list[0];
  let best = null;
  for (const c of list) {
    if (c.fields.length === 0) continue;
    if (!best || c.fields.length > best.fields.length) best = c;
  }
  return best;
}

function noRowError(table, row) {
  const where = row !== undefined ? `row ${row} of table ${table}` : table !== undefined ? `table ${table}` : 'the template';
  return tplError(
    'ERR_NO_TEMPLATE_ROW',
    `wordfold: no table row containing a placeholder (\${field} or {{ field }}) was found in ${where}`,
  );
}

/** Buffered file sink for one transformed XML part. */
function createSink(file) {
  const fd = openSync(file, 'w');
  let closed = false;
  return {
    file,
    write(text) {
      if (text) writeSync(fd, text);
    },
    close() {
      if (!closed) {
        closed = true;
        closeSync(fd);
      }
    },
    abort() {
      if (!closed) {
        closed = true;
        try {
          closeSync(fd);
        } catch {
          /* ignore */
        }
      }
    },
  };
}

/**
 * Streaming XML transformer for one part. It never rebuilds the XML tree: it copies tokens and
 * only rewrites `<w:t>` text of complete paragraphs (and, in the main document, the loop row).
 */
class PartTransformer {
  constructor({ vars, strict, columns, rows, loop, write }) {
    this.vars = vars ?? null;
    this.strict = strict;
    this.columnIndex = columns ? new Map(columns.map((c, i) => [String(c), i])) : null;
    this.rows = rows;
    this.loop = loop; // { table, row } or null
    this.write = write;
    this.out = '';
    this.buf = '';
    this.capture = null;
    this.tableCounter = 0;
    this.tblCtx = null;
    this.loopDone = false;
    this.templateTable = null;
    this.fields = [];
    this.rendered = 0;
    this.usedVars = new Set();
  }

  emit(xml) {
    if (xml) this.out += xml;
  }

  flush(force = false) {
    if (!this.out.length) return;
    if (!force && this.out.length < 1 << 20) return;
    const text = this.out;
    this.out = '';
    this.write(text);
  }

  async feed(text) {
    if (!text) return;
    this.buf += text;
    await this.#process();
  }

  async end() {
    await this.#process();
    if (this.capture) throw tplError('ERR_TEMPLATE_ROW', 'wordfold: template document ends inside an unclosed paragraph or table row');
    if (this.loop && !this.loopDone) throw noRowError(this.loop.table, this.loop.row);
    this.flush(true);
  }

  async #process() {
    const buf = this.buf;
    let pos = 0;
    while (pos < buf.length) {
      const cap = this.capture;
      if (!cap) {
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
        if (this.loop) {
          if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tbl') {
            this.tblCtx = { index: this.tableCounter++, rows: 0 };
          } else if (tok.type === 'close' && tok.name === 'w:tbl') {
            this.tblCtx = null;
          } else if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:tr') {
            this.capture = { kind: 'row', buf: tok.raw, depth: 1, tag: 'w:tr', coord: bumpRow(this.tblCtx) };
            pos = tok.end;
            continue;
          }
        }
        if (tok.type === 'open' && !tok.selfClosing && tok.name === 'w:p') {
          this.capture = { kind: 'para', buf: tok.raw, depth: 1, tag: 'w:p', coord: null };
          pos = tok.end;
          continue;
        }
        this.emit(tok.raw);
        pos = tok.end;
      } else {
        const lt = buf.indexOf('<', pos);
        if (lt === -1) {
          cap.buf += buf.slice(pos);
          pos = buf.length;
          break;
        }
        if (lt > pos) {
          cap.buf += buf.slice(pos, lt);
          pos = lt;
        }
        const tok = readTag(buf, pos);
        if (!tok) break;
        cap.buf += tok.raw;
        if (tok.type === 'open' && !tok.selfClosing && tok.name === cap.tag) {
          cap.depth++;
        } else if (tok.type === 'close' && tok.name === cap.tag) {
          cap.depth--;
          if (cap.depth === 0) {
            this.capture = null;
            pos = tok.end;
            await this.#finish(cap);
            continue;
          }
        }
        pos = tok.end;
      }
    }
    this.buf = buf.slice(pos);
    this.flush();
  }

  async #finish(cap) {
    if (cap.kind === 'row' && this.loop && !this.loopDone && cap.coord.table === this.loop.table && cap.coord.row === this.loop.row) {
      if (/<w:vMerge\b/.test(cap.buf)) {
        throw tplError(
          'ERR_TEMPLATE_MERGED_ROW',
          'wordfold: the template row contains vertically merged cells (w:vMerge); cloning that row would break the table layout. Unmerge that row, or mark a row without vertical merges with ${#rows}.',
        );
      }
      const compiled = compileRow(cap.buf);
      if (!compiled) throw noRowError(this.loop.table, this.loop.row);
      this.loopDone = true;
      this.templateTable = this.loop.table;
      this.fields = compiled.fields.filter((f) => f !== LOOP_MARKER);
      for (;;) {
        const step = await this.rows.next();
        if (step.done) break;
        this.emit(this.#renderCompiled(compiled, 'row', step.value, this.rendered));
        this.rendered++;
        this.flush();
      }
      return; // drop the prototype row; its clones have been emitted
    }
    this.emit(this.#scalarXml(cap.buf));
  }

  #scalarXml(xml) {
    const compiled = compileRow(xml);
    if (!compiled) return xml;
    return this.#renderCompiled(compiled, 'scalar', null, 0);
  }

  #renderCompiled(compiled, mode, record, index) {
    let out = '';
    for (const chunk of compiled.chunks) {
      if (typeof chunk === 'string') {
        out += chunk;
        continue;
      }
      const field = chunk.field;
      if (field === LOOP_MARKER) continue;
      let value;
      let fromVars = false;
      if (mode === 'row') {
        value = lookupField(record, field, this.columnIndex);
        if (value === undefined || value === null) {
          value = lookupVar(this.vars, field);
          fromVars = value !== undefined && value !== null;
        }
      } else {
        value = lookupVar(this.vars, field);
        fromVars = value !== undefined && value !== null;
      }
      if (value === undefined || value === null) {
        if (this.strict) {
          if (mode === 'row') {
            throw tplError('ERR_TEMPLATE_MISSING_FIELD', `wordfold: record ${index} has no field "${field}" (strict mode)`);
          }
          throw tplError(
            'ERR_TEMPLATE_MISSING_VAR',
            `wordfold: no value for placeholder "${chunk.raw}" (strict mode) — pass it in \`vars\``,
          );
        }
        if (mode === 'scalar') out += chunk.raw;
        continue;
      }
      if (fromVars) this.usedVars.add(field);
      out += slotXml(valueToString(value));
    }
    return out;
  }
}

/**
 * Render a Word template: clone the prototype table row once per record and fill scalar
 * placeholders in place, keeping the template's formatting and all other package parts.
 *
 * Placeholder syntax: `${field}` or `{{ field }}`.
 *   - Inside the prototype row, fields come from each record (dotted paths allowed; column names
 *     when records are arrays and `columns` is given), falling back to `vars`.
 *   - Everywhere else (paragraphs, title/summary rows, headers, footers, footnotes/endnotes),
 *     fields come from `vars`; unresolved placeholders are left as they are.
 *   - `${#rows}` (or `{{#rows}}`) marks the prototype row explicitly and is removed from output.
 *
 * @param {string|Buffer|Uint8Array|Blob|AsyncIterable} template path or readable input
 * @param {Iterable|AsyncIterable<object|Array>} records
 * @param {{ out: string, table?: number, row?: number, vars?: object, columns?: string[],
 *           strict?: boolean, compress?: boolean, level?: number, mtime?: Date }} options
 * @returns {Promise<{ file: string, bytes: number, sha256: string, rows: number,
 *                     placeholders: string[], vars: string[], parts: string[], table: number|null }>}
 */
export async function renderTemplate(template, records, options = {}) {
  const { out, columns, strict = false, compress = true, level = 1, mtime } = options;
  let { table, row } = options;
  const vars = options.vars ?? null;
  if (!out) throw new Error('wordfold: renderTemplate requires an `out` file path');
  if (columns !== undefined && !Array.isArray(columns)) throw new TypeError('wordfold: columns must be an array of field names');
  if (table !== undefined && (!Number.isInteger(table) || table < 0)) throw new TypeError('wordfold: table must be a non-negative integer');
  if (row !== undefined && (!Number.isInteger(row) || row < 0)) throw new TypeError('wordfold: row must be a non-negative integer');
  if (vars !== null && (typeof vars !== 'object' || Array.isArray(vars))) throw new TypeError('wordfold: vars must be an object');
  if (row !== undefined && table === undefined) table = 0;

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
  const sinks = new Map();
  const transformers = new Map();
  let zip = null;
  let finished = false;

  try {
    const mainEntry = await resolveMainEntry(templatePath);
    const auxParts = await listRelatedParts(templatePath, mainEntry, ['header', 'footer', 'footnotes', 'endnotes']);
    const targets = new Set([mainEntry, ...auxParts]);

    const candidates = await findLoopCandidates(templatePath, mainEntry);
    const loopRow = pickLoopRow(candidates, table, row);
    if (!loopRow) {
      if (table !== undefined || row !== undefined || vars === null) throw noRowError(table, row);
      // No row loop, explicit vars: a plain "fill the blanks" pass over paragraphs/headers/footers.
    }
    const loop = loopRow ? { table: loopRow.table, row: loopRow.row } : null;
    const makeTransformer = (name, sink) =>
      new PartTransformer({
        vars,
        strict,
        columns,
        rows: name === mainEntry && loop ? iterator : null,
        loop: name === mainEntry ? loop : null,
        write: (text) => sink.write(text),
      });

    // Pass 1: stream each transformed part, writing its result to a temporary file.
    let active = null;
    const closing = [];
    let sawMain = false;

    const drain = async (part, force = false) => {
      if (part.pending) {
        const text = part.pending;
        part.pending = '';
        await part.transformer.feed(text);
      }
      if (!part.closed && (part.final || force)) {
        part.closed = true;
        await part.transformer.end();
        part.sink.close();
      }
    };

    await scanZip(
      templatePath,
      (name, chunk, final) => {
        if (!targets.has(name)) return;
        if (name === mainEntry) sawMain = true;
        if (!active || active.name !== name) {
          if (active && !active.closed) closing.push(active);
          if (!transformers.has(name)) {
            const sink = createSink(join(tmpDir, `part-${sinks.size}.xml`));
            sinks.set(name, sink);
            transformers.set(name, makeTransformer(name, sink));
          }
          active = {
            name,
            transformer: transformers.get(name),
            sink: sinks.get(name),
            decoder: new TextDecoder('utf-8'),
            pending: '',
            final: false,
            closed: false,
          };
        }
        if (chunk && chunk.length) active.pending += active.decoder.decode(chunk, { stream: !final });
        if (final) active.final = true;
      },
      {
        only: (name) => targets.has(name),
        beforeChunk: async () => {
          while (closing.length) await drain(closing.shift(), true);
          if (active && (active.pending || active.final)) await drain(active);
        },
      },
    );
    while (closing.length) await drain(closing.shift(), true);
    if (active) await drain(active, true);
    // A part with zero chunks never went through onEntry: nothing to transform.
    if (!sawMain) throw new Error(`wordfold: template has no main document part (${mainEntry})`);

    let loopFields = [];
    let usedVars = new Set();
    let rendered = 0;
    let templateTable = null;
    for (const [name, tf] of transformers) {
      if (tf.usedVars) for (const v of tf.usedVars) usedVars.add(v);
      if (name === mainEntry) {
        loopFields = tf.fields;
        rendered = tf.rendered;
        templateTable = tf.templateTable;
      }
    }
    if (!loop && usedVars.size === 0) throw noRowError(table, row);

    // Pass 2: copy every package entry to the output, substituting transformed parts.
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
      const sink = sinks.get(name);
      if (sink) {
        if (!final) return;
        const fd = openSync(sink.file, 'r');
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
      rows: rendered,
      placeholders: loopFields,
      vars: [...usedVars],
      parts: [...sinks.keys()],
      table: loop ? templateTable : null,
    };
  } finally {
    for (const sink of sinks.values()) sink.abort();
    for (const tf of transformers.values()) {
      if (tf.rows && typeof tf.rows.return === 'function') {
        try {
          await tf.rows.return();
        } catch {
          /* ignore */
        }
      }
    }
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
    try {
      rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      /* ignore */
    }
    materialized.cleanup();
  }
}
